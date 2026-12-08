// ==UserScript==
// @name         Guias de Depósito Judicial (BB) – RP Pag
// @namespace    https://mmatheusandre98.github.io/guias-deposito-judicial/
// @version      1.1.0
// @description  Acha no SharePoint RP Pag as PDs sem guia, emite a "nova parcela de primeiro depósito" no site do BB e sobe a guia renomeada para a pasta do ano.
// @author       Matheus André dos Santos Mendonça (ID 51612119)
// @match        https://rioprevidenciarjgovbr.sharepoint.com/sites/RPPag/*
// @match        https://www63.bb.com.br/portalbb/djo/*
// @match        https://depositojudicial.apps.bb.com.br/*
// @require      https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js
// @require      https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js
// @grant        GM_getValue
// @grant        GM_setValue
// @grant        GM_addValueChangeListener
// @grant        unsafeWindow
// @run-at       document-start
// @noframes
// @updateURL    https://mmatheusandre98.github.io/guias-deposito-judicial/guias-deposito.user.js
// @downloadURL  https://mmatheusandre98.github.io/guias-deposito-judicial/guias-deposito.user.js
// ==/UserScript==

/* Fluxo
   1. SharePoint (painel "Guias BB"): varre a pasta base (padrão RP PENSÃO), acha PD sem Guia da mesma
      competência, lê o ID e o tipo de justiça na guia mãe (PDF "GUIA - ..." na pasta do processo).
   2. Para cada PD da fila grava um "job" no armazenamento do Tampermonkey e a aba do BB executa:
      IdDeposito -> tipo + "Nova parcela de primeiro depósito" -> ID da guia mãe -> CAPTCHA (usuário)
      -> formulário (valor, Outros, Fundo Único, Jurídica, CNPJ, observação) -> Gerar.
   3. A janela da guia (depositojudicial.apps.bb.com.br) captura o PDF e devolve ao SharePoint,
      que sobe o arquivo "<nome da PD> - Guia.pdf" na mesma pasta do ano da PD (nunca sobrescreve). */

(function () {
  'use strict';

  var VERSAO = '1.1.0';
  var NOME_ABA_BB = 'gdj_bb';   // só a aba do BB aberta pelo painel é automatizada
  var ATIVOS = ['bb_inicio', 'bb_id', 'bb_captcha', 'bb_form', 'bb_conferir', 'bb_popup'];
  var SP_HOST = 'rioprevidenciarjgovbr.sharepoint.com';
  var SITE = '/sites/RPPag';
  var BASE_PADRAO = SITE + '/Shared Documents/Jurídico/Relatório 821/Controle/Por Processo Judicial/RP PENSÃO';
  var BB_INICIO = 'https://www63.bb.com.br/portalbb/djo/id/IdDeposito,802,0,0,2,0,1.bbx';
  var DEPOSITANTE = { nome: 'FUNDO UNICO DE PREVIDENCIA SOC', cnpj: '03066219000181' };

  var K_JOB = 'gdj_job', K_RES = 'gdj_result', K_IDS = 'gdj_ids', K_CFG = 'gdj_cfg';

  function cfg() {
    var c = GM_getValue(K_CFG, {}) || {};
    return {
      base: c.base || BASE_PADRAO,
      acento: c.acento === true,          // observação com acento (padrão: sem acento, testado)
      autoGerar: c.autoGerar === true,    // clicar em Gerar sozinho (precisa liberar pop-ups)
      baixar: c.baixar !== false          // baixar cópia no computador
    };
  }
  function salvaCfg(c) { GM_setValue(K_CFG, c); }
  function getJob() { return GM_getValue(K_JOB, null); }
  function setJob(j) { j.ts = Date.now(); GM_setValue(K_JOB, j); }
  function patchJob(id, campos) {
    var j = getJob();
    if (!j || j.id !== id) return null;
    for (var k in campos) j[k] = campos[k];
    setJob(j);
    return j;
  }
  function sleep(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }
  function quandoPronto(fn) {
    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', fn);
    else fn();
  }
  function digitos(s) { return String(s || '').replace(/\D/g, ''); }
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }

  function ab2b64(buf) {
    var b = new Uint8Array(buf), s = '';
    for (var i = 0; i < b.length; i += 0x8000) s += String.fromCharCode.apply(null, b.subarray(i, i + 0x8000));
    return btoa(s);
  }
  function b642u8(b64) {
    var s = atob(b64), u = new Uint8Array(s.length);
    for (var i = 0; i < s.length; i++) u[i] = s.charCodeAt(i);
    return u;
  }
  function ehPdf(buf) {
    if (!buf || buf.byteLength < 5) return false;
    var b = new Uint8Array(buf, 0, 5);
    return String.fromCharCode.apply(null, b) === '%PDF-';
  }
  // caracteres que quebram o caminho na REST do SharePoint
  function encPath(s) { return String(s).replace(/'/g, "''").replace(/%/g, '%25').replace(/#/g, '%23').replace(/\?/g, '%3F'); }

  // Texto de um PDF com o pdf.js (o "worker" roda na própria página: os sites não deixam carregar worker de fora)
  async function textoPdf(buf) {
    var lib = (typeof pdfjsLib !== 'undefined') ? pdfjsLib : globalThis.pdfjsLib;
    if (!lib) throw new Error('pdf.js não carregou');
    if (typeof pdfjsWorker !== 'undefined' && !globalThis.pdfjsWorker) globalThis.pdfjsWorker = pdfjsWorker;
    var doc = await lib.getDocument({ data: new Uint8Array(buf.slice(0)), isEvalSupported: false, disableFontFace: true }).promise;
    var txt = '';
    for (var p = 1; p <= Math.min(doc.numPages, 3); p++) {
      var tc = await (await doc.getPage(p)).getTextContent();
      txt += tc.items.map(function (x) { return x.str; }).join(' ') + '\n';
    }
    try { doc.destroy(); } catch (e) {}
    return txt;
  }

  // Faixa de aviso usada nas páginas do BB
  function faixa(html, cor) {
    var f = document.getElementById('gdj_faixa');
    if (!f) {
      f = document.createElement('div');
      f.id = 'gdj_faixa';
      f.style.cssText = 'position:fixed;left:0;right:0;top:0;z-index:2147483647;padding:12px 16px;font:600 15px Segoe UI,Arial,sans-serif;color:#fff;box-shadow:0 3px 12px rgba(0,0,0,.3);text-align:center';
      (document.body || document.documentElement).appendChild(f);
    }
    f.style.background = cor || '#0b5cad';
    f.innerHTML = html;
  }


  /* =========================================================================================
     BB – portal de depósito judicial (www63)
     ========================================================================================= */
  function bbPortal() {
    // Segurança: só mexe na aba aberta pelo painel. Outras abas do BB que você usar na mão ficam quietas.
    if (window.name !== NOME_ABA_BB) return;
    var path = location.pathname;
    var pagina = /IdDeposito/i.test(path) ? 'inicio'
      : /novaParcelaGerarBoleto/i.test(path) ? 'formulario'
      : /novaParcela/i.test(path) ? 'id'
      : 'outra';

    GM_addValueChangeListener(K_JOB, function (k, velho, novo, remoto) {
      if (!remoto || !novo) return;
      if (novo.status === 'bb_inicio' && (!velho || velho.id !== novo.id)) {
        // novo job: na tela inicial já começa; em qualquer outra tela, volta para o início
        if (pagina === 'inicio') passoInicio(novo);
        else location.href = BB_INICIO;
      } else if (novo.status === 'cancelado') {
        faixa('Emissão parada pelo painel do SharePoint.', '#5f6b7a');
      }
    });

    var job = getJob();
    if (pagina === 'formulario' && job && job.status === 'bb_popup') return vigiarRecusa(job);
    if (pagina === 'inicio' && job && job.status === 'bb_id') {
      // clicou em Continuar e o BB voltou para a tela inicial (sessão expirada ou erro do site)
      var t = textoErroPagina();
      return erroJob(job, 'O BB voltou para a tela inicial' + (t ? ': ' + t : '') + '. Tente emitir de novo.');
    }
    if (!job || ['bb_inicio', 'bb_id', 'bb_captcha', 'bb_form', 'bb_conferir'].indexOf(job.status) < 0) {
      if (pagina === 'inicio') esperarJobInicio();
      return;
    }
    if (pagina === 'inicio') return passoInicio(job);
    if (pagina === 'id') return passoId(job);
    if (pagina === 'formulario') return passoFormulario(job);
  }

  async function esperarJobInicio() {
    // A aba pode ter sido aberta pelo painel um pouco antes do job existir.
    for (var i = 0; i < 300; i++) {
      var j = getJob();
      if (j && j.status === 'bb_inicio') return passoInicio(j);
      await sleep(1000);
    }
  }

  // Depois do Gerar: se a página voltar com mensagem de erro do BB (e nenhuma janela abrir), avisa o painel.
  async function vigiarRecusa(job) {
    await sleep(4000);
    var j = getJob();
    if (!j || j.id !== job.id || j.status !== 'bb_popup') return;
    var t = textoErroPagina();
    if (t) {
      patchJob(job.id, { status: 'erro', msg: 'O BB recusou ao gerar: ' + t });
      faixa('Guias BB – o BB recusou: ' + esc(t), '#a4262c');
    }
  }

  var iniciados = {};
  async function passoInicio(job) {
    if (job.status !== 'bb_inicio' || iniciados[job.id]) return;
    iniciados[job.id] = true;
    var it = job.item;
    faixa('Guias BB: ' + esc(it.titulo) + ' – escolhendo ' + (it.tipo === 'T' ? 'Trabalhista' : it.tipo === 'F' ? 'Federal' : 'Estadual') + ' / Nova parcela…');
    var radio = document.querySelector('input[type=radio][name$=":justica"][value="' + it.tipo + '"]');
    var sel = document.querySelector('select[id$=":optTipoCadastramento"]');
    var btn = document.querySelector('input[type=submit][id$=":btnContinuar"]');
    if (!radio || !sel || !btn) return erroJob(job, 'Tela inicial do BB mudou: não achei os campos.');
    radio.click();
    sel.value = '6';
    sel.dispatchEvent(new Event('change', { bubbles: true }));
    if (sel.value !== '6') return erroJob(job, 'Não consegui escolher "Nova parcela de primeiro depósito".');
    patchJob(job.id, { status: 'bb_id', msg: 'Abrindo tela do ID' });
    await sleep(300);
    btn.click();
  }

  async function passoId(job) {
    var aviso = '';
    if (job.status === 'bb_form') {
      // Voltou para a tela do ID depois do Continuar: o BB recusou (captcha vencido ou ID errado).
      var txt = textoErroPagina();
      var tent = (job.tentativas || 0) + 1;
      if (tent >= 2) {
        erroJob(job, 'O BB não aceitou o ID ' + job.item.idMae + (txt ? ': ' + txt : '.') + ' Confira o ID e a Justiça.');
        return;
      }
      job = patchJob(job.id, { status: 'bb_id', tentativas: tent, msg: 'Nova tentativa' }) || job;
      aviso = '<br><small>O BB devolveu: ' + esc(txt || 'sem mensagem') + ' – tentando de novo (captcha pode ter vencido).</small>';
    }
    if (job.status !== 'bb_id' && job.status !== 'bb_captcha') return;
    var campo = document.querySelector('input[id$=":identificadorAnterior"]');
    var btn = document.querySelector('input[type=submit][id$=":btnContinuar"]');
    if (!campo || !btn) return erroJob(job, 'Tela do ID mudou: não achei o campo.');
    campo.value = job.item.idMae;
    campo.dispatchEvent(new Event('change', { bubbles: true }));
    patchJob(job.id, { status: 'bb_captcha', msg: 'Aguardando o captcha' });
    faixa('Guias BB: ' + esc(job.item.titulo) + '<br>Resolva o <u>captcha</u> ("Não sou um robô"). O script continua sozinho.' + aviso, '#8a6d00');
    var cap = document.querySelector('iframe[src*="recaptcha"]');
    if (cap) cap.scrollIntoView({ block: 'center' });
    while (true) {
      await sleep(700);
      var j = getJob();
      if (!j || j.id !== job.id || j.status !== 'bb_captcha') return;
      var r = document.getElementById('g-recaptcha-response');
      if (r && r.value) break;
    }
    patchJob(job.id, { status: 'bb_form', msg: 'Captcha ok' });
    faixa('Captcha ok – abrindo o formulário…');
    campo.value = job.item.idMae;
    btn.click();
  }

  function textoErroPagina() {
    // mensagens do JSF/RichFaces ficam em listas de mensagens; ignora rodapé/menus do site
    var area = document.querySelector('form') || document.body;
    var cands = area.querySelectorAll('.rich-messages, .rich-message, .mensagem, .erro, .error, [class*="msg" i], [class*="erro" i], [class*="error" i], ul li, span[style*="red" i], font[color]');
    for (var i = 0; i < cands.length; i++) {
      var t = (cands[i].innerText || cands[i].textContent || '').trim();
      if (t && t.length < 300 && /inv[aá]lid|n[aã]o (foi|é|e|existe|encontr|localiz|permit)|erro|obrigat|incorret|captcha|expir/i.test(t)) return t;
    }
    return '';
  }

  function erroJob(job, msg) {
    patchJob(job.id, { status: 'erro', msg: msg });
    faixa('Guias BB – ' + esc(msg), '#a4262c');
  }

  function campo(sufixo) { return document.querySelector('[id$=":' + sufixo + '"]'); }
  function preenche(el, v) {
    el.focus();
    el.value = v;
    el.dispatchEvent(new Event('input', { bubbles: true }));
    el.dispatchEvent(new Event('change', { bubbles: true }));
    el.dispatchEvent(new Event('blur', { bubbles: true }));
  }
  async function escolhe(sufixo, v) {
    var el = campo(sufixo);
    if (!el) throw new Error('campo ' + sufixo + ' não encontrado');
    if (el.value === v) return;
    el.value = v;
    el.dispatchEvent(new Event('change', { bubbles: true })); // dispara o AJAX (A4J) da página
    await esperaAjax();
  }
  function esperaAjax() {
    // O A4J (AJAX da página) redesenha parte do formulário depois do "change".
    // Espera a página parar de mudar por 500 ms (no máximo 4 s).
    return new Promise(function (resolve) {
      var ultimo = Date.now(), mudou = false, inicio = Date.now();
      var obs = new MutationObserver(function () { mudou = true; ultimo = Date.now(); });
      obs.observe(document.body, { childList: true, subtree: true, attributes: true });
      var t = setInterval(function () {
        var agora = Date.now();
        if ((mudou && agora - ultimo > 500) || (!mudou && agora - inicio > 1500) || agora - inicio > 4000) {
          clearInterval(t); obs.disconnect(); resolve();
        }
      }, 100);
    });
  }
  function campoDoc() {
    return document.querySelector('input[id^="formulario:"][id*="cnpj" i]') ||
      document.querySelector('input[id^="formulario:"][id*="cpf" i]');
  }

  async function passoFormulario(job) {
    if (job.status === 'bb_conferir') return esperarGerar(job);
    if (job.status !== 'bb_form') return;
    var it = job.item;
    var texto = (document.body.innerText || '') + ' ' + (document.body.textContent || '');
    // Trava de segurança: o processo da tela tem que ser o da PD.
    if (it.proc && digitos(texto).indexOf(digitos(it.proc)) < 0) {
      return erroJob(job, 'O processo desta tela não é o ' + it.proc + '. Nada foi gerado.');
    }
    faixa('Guias BB: ' + esc(it.titulo) + ' – preenchendo o formulário…');
    try {
      var g = campo('numeroGuia'); if (g) preenche(g, '');
      preenche(campo('valorGuia'), it.valorBB);
      await escolhe('cmbDepositante', '3');      // Outros
      await escolhe('cmbTipoPessoaDep', '2');    // Jurídica
      var nome = campo('nomeDepositante');
      preenche(nome, DEPOSITANTE.nome);
      var doc = campoDoc();
      if (!doc) throw new Error('campo do CNPJ não encontrado');
      preenche(doc, DEPOSITANTE.cnpj);
      preenche(campo('observacao'), it.obs);
      await sleep(300);
      // confere (o A4J pode ter apagado algo)
      if (campo('valorGuia').value !== it.valorBB) preenche(campo('valorGuia'), it.valorBB);
      if (campo('nomeDepositante').value !== DEPOSITANTE.nome) preenche(campo('nomeDepositante'), DEPOSITANTE.nome);
      if (digitos(campoDoc().value) !== DEPOSITANTE.cnpj) preenche(campoDoc(), DEPOSITANTE.cnpj);
      if (campo('observacao').value !== it.obs) preenche(campo('observacao'), it.obs);
    } catch (e) {
      return erroJob(job, 'Erro ao preencher o formulário: ' + e.message);
    }
    var j = patchJob(job.id, { status: 'bb_conferir', msg: 'Formulário preenchido' });
    esperarGerar(j || job);
  }

  function esperarGerar(job) {
    var btn = document.querySelector('input[type=submit][id$=":btnGerarID"]');
    if (!btn) return erroJob(job, 'Botão Gerar não encontrado.');
    btn.style.outline = '4px solid #ffb900';
    btn.style.outlineOffset = '3px';
    btn.scrollIntoView({ block: 'center' });
    btn.addEventListener('click', function () {
      patchJob(job.id, { status: 'bb_popup', msg: 'Gerando a guia' });
      faixa('Gerando a guia… a janela do BB vai abrir e o PDF vai para o SharePoint.');
    }, true);
    if (cfg().autoGerar) {
      faixa('Guias BB: ' + esc(job.item.titulo) + ' – clicando em Gerar…');
      setTimeout(function () { btn.click(); }, 800);
    } else {
      faixa('Guias BB: ' + esc(job.item.titulo) + ' – R$ ' + esc(job.item.valor) + '<br>Confira e clique em <u>Gerar</u> (botão marcado em amarelo).', '#107c10');
    }
  }

  /* =========================================================================================
     Janela da guia (depositojudicial.apps.bb.com.br) – captura o PDF
     ========================================================================================= */
  function janelaGuia() {
    var feito = false;
    var w = unsafeWindow;

    var filaPdf = Promise.resolve();
    // os PDFs encontrados são conferidos um de cada vez (um que não seja a guia não bloqueia o próximo)
    function entregar(buf) {
      if (feito || !buf || !ehPdf(buf)) return filaPdf;
      var copiaFila = buf.slice(0);
      filaPdf = filaPdf.then(function () { return entregarUm(copiaFila); }).catch(function () {});
      return filaPdf;
    }
    async function entregarUm(buf) {
      if (feito) return;
      var job = getJob();
      // só aceita se esta janela nasceu de um Gerar feito pelo painel nos últimos minutos
      if (!job || ['bb_popup', 'bb_conferir'].indexOf(job.status) < 0 || Date.now() - job.ts > 5 * 60e3) return;
      var copia = buf.slice(0);
      // confere se o PDF é desta PD (processo e valor) antes de mandar para o SharePoint
      var okProc = true, okValor = true;
      try {
        var t = await textoPdf(copia);
        if (job.item.proc) okProc = digitos(t).indexOf(digitos(job.item.proc)) >= 0;
        okValor = t.indexOf(job.item.valor) >= 0 || t.indexOf(job.item.valorBB) >= 0 ||
          digitos(t).indexOf(digitos(job.item.valor)) >= 0;
      } catch (e) { /* sem como ler o texto: segue com o PDF mesmo */ }
      if (!okProc || !okValor) {
        return; // não é a guia desta PD (pode ser outro PDF da página); continua procurando
      }
      feito = true;
      GM_setValue(K_RES, { jobId: job.id, b64: ab2b64(copia), ts: Date.now() });
      patchJob(job.id, { status: 'pdf_ok', msg: 'PDF capturado' });
      quandoPronto(function () {
        faixa('Guia capturada e enviada ao SharePoint ✔ Esta janela fecha sozinha.', '#107c10');
        setTimeout(function () { try { window.close(); } catch (e) {} }, 2500);
      });
    }

    // Só age se houver um Gerar recente do painel (não mexe em janelas do BB abertas na mão)
    var j0 = getJob();
    if (!j0 || ['bb_popup', 'bb_conferir'].indexOf(j0.status) < 0 || Date.now() - j0.ts > 5 * 60e3) return;

    // 1) intercepta fetch / XHR da página
    var fetchOrig = w.fetch;
    try {
      w.fetch = function () {
        var p = fetchOrig.apply(this, arguments);
        p.then(function (resp) {
          try {
            var ct = resp.headers.get('content-type') || '';
            if (/pdf|octet|json|text/i.test(ct)) resp.clone().arrayBuffer().then(analisa).catch(function () {});
          } catch (e) {}
        }).catch(function () {});
        return p;
      };
      var XO = w.XMLHttpRequest.prototype;
      var sendOrig = XO.send;
      XO.send = function () {
        var x = this;
        x.addEventListener('load', function () {
          try {
            var r = x.response;
            if (r instanceof ArrayBuffer) analisa(r);
            else if (r && r.arrayBuffer) r.arrayBuffer().then(analisa);
            else if (typeof r === 'string') analisaTexto(r);
            else if (r && typeof r === 'object') analisaTexto(JSON.stringify(r));
          } catch (e) {}
        });
        return sendOrig.apply(this, arguments);
      };
    } catch (e) {}

    function analisa(buf) {
      if (ehPdf(buf)) return entregar(buf);
      if (buf.byteLength > 2000 && buf.byteLength < 20e6) return analisaTexto(new TextDecoder('latin1').decode(buf));
    }
    function analisaTexto(t) {
      var m = /JVBERi0[A-Za-z0-9+/=\\]{500,}/.exec(t || '');
      if (!m) return;
      try { return entregar(b642u8(m[0].replace(/\\\//g, '/').replace(/\\/g, '')).buffer); } catch (e) {}
    }

    // 2) procura o PDF embutido na página (iframe/embed/object/link blob:)
    quandoPronto(async function () {
      faixa('Guias BB: procurando o PDF da guia…');
      var vistos = {};
      for (var i = 0; i < 60 && !feito; i++) {
        var els = document.querySelectorAll('iframe[src], embed[src], object[data], a[href^="blob:"], a[href^="data:application/pdf"], a[download]');
        for (var k = 0; k < els.length && !feito; k++) {
          var u = els[k].src || els[k].data || els[k].href;
          if (!u || vistos[u] || !/^(blob:|data:application\/pdf|https?:.*\.pdf)/i.test(u)) continue;
          vistos[u] = 1;
          try { await analisa(await (await fetch(u)).arrayBuffer()); } catch (e) {
            try { await analisa(await (await fetchOrig.call(w, u)).arrayBuffer()); } catch (e2) {}
          }
        }
        await sleep(1000);
      }
      await filaPdf;
      if (!feito) {
        var job = getJob();
        if (job && job.status === 'bb_popup') patchJob(job.id, { status: 'erro_pdf', msg: 'A guia foi gerada, mas não consegui pegar o PDF. Baixe a guia na janela do BB e use o 📎 desta linha.' });
        faixa('Não consegui pegar o PDF automaticamente. Baixe a guia (ícone ⬇) e, no painel do SharePoint, use o 📎 da linha para anexar.', '#a4262c');
      }
    });
  }

  /* =========================================================================================
     SharePoint – painel
     ========================================================================================= */
  function sharepoint() {
    if (window.top !== window.self) return;
    var TAB = Math.random().toString(36).slice(2);
    var linhas = [];          // pendências encontradas
    var rodando = false, parar = false;

    var css = '#gdj_fab{position:fixed;right:18px;bottom:18px;z-index:2147483000;background:#0b5cad;color:#fff;border:0;border-radius:24px;padding:11px 18px;font:600 14px Segoe UI,Arial,sans-serif;box-shadow:0 4px 14px rgba(0,0,0,.3);cursor:pointer}' +
      '#gdj_ov{position:fixed;inset:0;z-index:2147483001;background:rgba(0,0,0,.45);display:flex;align-items:center;justify-content:center;font:13px Segoe UI,Arial,sans-serif;color:#222}' +
      '#gdj_box{background:#fff;border-radius:8px;width:1100px;max-width:96vw;height:90vh;display:flex;flex-direction:column;box-shadow:0 8px 30px rgba(0,0,0,.4);overflow:hidden}' +
      '#gdj_head{padding:12px 14px;background:#0b5cad;color:#fff;display:flex;align-items:center;gap:10px}#gdj_head b{flex:1;font-size:15px}' +
      '#gdj_head button{background:#fff;color:#0b5cad;border:0;border-radius:4px;padding:4px 10px;cursor:pointer}' +
      '#gdj_bar{padding:10px 14px;border-bottom:1px solid #eee;display:flex;gap:10px;align-items:center;flex-wrap:wrap}' +
      '#gdj_bar select,#gdj_bar input[type=text]{padding:5px;border:1px solid #bbb;border-radius:4px}' +
      '#gdj_body{flex:1;overflow:auto;padding:0 14px}' +
      '#gdj_tab{width:100%;border-collapse:collapse}#gdj_tab th{position:sticky;top:0;background:#f4f7fb;text-align:left;padding:7px 5px;border-bottom:1px solid #d9e3ef;z-index:1}' +
      '#gdj_tab td{border-bottom:1px solid #eee;padding:6px 5px;vertical-align:middle}#gdj_tab tr.off td{color:#999}' +
      '#gdj_tab input.id{width:150px;font:12px Consolas,monospace;padding:3px;border:1px solid #ccc;border-radius:3px}' +
      '.gdj_ok{color:#107c10;font-weight:600}.gdj_er{color:#a4262c;font-weight:600}.gdj_an{color:#8a6d00;font-weight:600}' +
      '#gdj_foot{padding:10px 14px;border-top:1px solid #eee;display:flex;gap:8px;align-items:center}#gdj_foot span{flex:1;color:#555}' +
      '.gdj_btn{padding:7px 14px;border-radius:4px;border:1px solid #0b5cad;background:#0b5cad;color:#fff;cursor:pointer}.gdj_btn.sec{background:#fff;color:#0b5cad}.gdj_btn:disabled{opacity:.5;cursor:default}' +
      '.gdj_clip{cursor:pointer;border:0;background:none;font-size:15px}' +
      '#gdj_cfg{display:none;padding:10px 14px;background:#f8fafc;border-bottom:1px solid #eee;line-height:2}#gdj_cfg input[type=text]{width:100%}';
    var st = document.createElement('style'); st.textContent = css; document.head.appendChild(st);

    var fab = document.createElement('button');
    fab.id = 'gdj_fab'; fab.textContent = '🏦 Guias BB';
    fab.onclick = abrir;
    document.body.appendChild(fab);

    // status vindo do BB
    GM_addValueChangeListener(K_JOB, function (k, v, novo) {
      if (!novo || !novo.item) return;
      var l = linhas.find(function (x) { return x.chave === novo.item.chave; });
      if (!l) return;
      var mapa = { bb_inicio: 'Abrindo o BB…', bb_id: 'Abrindo o BB…', bb_captcha: '⏳ Resolva o captcha no BB', bb_form: 'Preenchendo…', bb_conferir: cfg().autoGerar ? 'Gerando…' : '👉 Clique em Gerar no BB', bb_popup: 'Gerando a guia…', pdf_ok: 'Enviando ao SharePoint…' };
      if (mapa[novo.status]) status(l, mapa[novo.status], 'an');
      if (novo.status === 'erro' || novo.status === 'erro_pdf') status(l, novo.msg, 'er');
    });

    function $(id) { return document.getElementById(id); }

    function abrir() {
      if ($('gdj_ov')) { $('gdj_ov').style.display = 'flex'; return; }
      var c = cfg();
      var ov = document.createElement('div'); ov.id = 'gdj_ov';
      ov.innerHTML = '<div id="gdj_box"><div id="gdj_head"><b>Guias de depósito judicial – BB (v' + VERSAO + ')</b>' +
        '<button id="gdj_btnCfg">⚙ Opções</button><button id="gdj_fechar">Fechar</button></div>' +
        '<div id="gdj_cfg">Pasta onde procurar:<br><input type="text" id="gdj_base"><br>' +
        '<label><input type="checkbox" id="gdj_auto"> Clicar em <b>Gerar</b> sozinho (é preciso permitir pop-ups de www63.bb.com.br)</label><br>' +
        '<label><input type="checkbox" id="gdj_baixar"> Baixar também uma cópia no computador</label><br>' +
        '<label><input type="checkbox" id="gdj_acento"> Observação com acento ("Retenção … competência")</label></div>' +
        '<div id="gdj_bar"><button class="gdj_btn" id="gdj_buscar">🔎 Buscar PDs sem guia</button>' +
        'Competência: <select id="gdj_comp"><option value="">—</option></select>' +
        '<input type="text" id="gdj_filtro" placeholder="Filtrar por nome ou processo" style="width:240px">' +
        '<label><input type="checkbox" id="gdj_todos"> marcar todas</label></div>' +
        '<div id="gdj_body"><p style="color:#666;padding:20px 0">Clique em <b>Buscar PDs sem guia</b>. A busca lê todas as pastas de processo (leva uns 30 segundos).</p></div>' +
        '<div id="gdj_foot"><span id="gdj_info"></span>' +
        '<button class="gdj_btn sec" id="gdj_parar" disabled>■ Parar</button>' +
        '<button class="gdj_btn" id="gdj_emitir" disabled>▶ Emitir selecionadas</button></div></div>';
      document.body.appendChild(ov);
      $('gdj_base').value = c.base; $('gdj_auto').checked = c.autoGerar; $('gdj_baixar').checked = c.baixar; $('gdj_acento').checked = c.acento;
      ['gdj_base', 'gdj_auto', 'gdj_baixar', 'gdj_acento'].forEach(function (id) {
        $(id).onchange = function () {
          salvaCfg({ base: $('gdj_base').value.trim() || BASE_PADRAO, autoGerar: $('gdj_auto').checked, baixar: $('gdj_baixar').checked, acento: $('gdj_acento').checked });
        };
      });
      $('gdj_btnCfg').onclick = function () { var e = $('gdj_cfg'); e.style.display = e.style.display === 'block' ? 'none' : 'block'; };
      $('gdj_fechar').onclick = function () {
        if (rodando && !confirm('A emissão está em andamento. Esconder o painel? (continua rodando)')) return;
        ov.style.display = 'none';
      };
      $('gdj_buscar').onclick = buscar;
      $('gdj_comp').onchange = desenhar;
      $('gdj_filtro').oninput = desenhar;
      $('gdj_todos').onchange = function () {
        visiveis().forEach(function (l) { if (l.podeEmitir()) l.sel = $('gdj_todos').checked; });
        desenhar();
      };
      $('gdj_emitir').onclick = emitir;
      $('gdj_parar').onclick = function () {
        parar = true;
        var j = getJob(); if (j && j.owner === TAB) patchJob(j.id, { status: 'cancelado', msg: 'Parado' });
      };
    }

    function info(t) { $('gdj_info').textContent = t; }

    /* ---------- REST do SharePoint ---------- */
    var H = { Accept: 'application/json;odata=nometadata' };
    async function api(url) {
      for (var t = 0; t < 4; t++) {
        var r = await fetch(SITE + '/_api/' + url, { headers: H, credentials: 'include' });
        if (r.ok) return (await r.json());
        if (r.status === 429 || r.status === 503) { await sleep(2000 * (t + 1)); continue; }
        throw new Error('SharePoint ' + r.status);
      }
      throw new Error('SharePoint ocupado (429)');
    }
    async function filhos(folderId) {
      var j = await api("web/GetFolderById('" + folderId + "')?$expand=Folders,Files&$select=Folders/Name,Folders/UniqueId,Files/Name,Files/UniqueId");
      return { pastas: j.Folders || [], arqs: j.Files || [] };
    }
    // executa "tarefa" para cada item da fila (que pode crescer), com no máximo "n" ao mesmo tempo
    function emParalelo(fila, n, tarefa) {
      return new Promise(function (resolve, reject) {
        var ativos = 0, falhou = false;
        function puxa() {
          if (falhou) return;
          if (!fila.length && !ativos) return resolve();
          while (fila.length && ativos < n) {
            var item = fila.shift(); ativos++;
            Promise.resolve().then(function () { return tarefa(item); }).then(function () {
              ativos--; puxa();
            }, function (e) { falhou = true; reject(e); });
          }
        }
        puxa();
      });
    }
    async function arquivosDe(folderId) {
      return (await api("web/GetFolderById('" + folderId + "')/Files?$select=Name,UniqueId&$top=5000")).value;
    }
    async function baixarArquivo(fileId) {
      var r = await fetch(SITE + "/_api/web/GetFileById('" + fileId + "')/$value", { credentials: 'include' });
      if (!r.ok) throw new Error('download ' + r.status);
      return r.arrayBuffer();
    }
    async function digest() {
      var r = await fetch(SITE + '/_api/contextinfo', { method: 'POST', headers: H, credentials: 'include' });
      return (await r.json()).FormDigestValue;
    }
    async function subir(folderId, nome, bytes) {
      var d = await digest();
      var url = SITE + "/_api/web/GetFolderById('" + folderId + "')/Files/AddUsingPath(decodedurl='" + encodeURIComponent(nome.replace(/'/g, "''")) + "',overwrite=false)";
      var r = await fetch(url, { method: 'POST', headers: { Accept: H.Accept, 'X-RequestDigest': d }, body: bytes, credentials: 'include' });
      if (!r.ok) {
        var t = await r.text();
        if (/exist|já existe/i.test(t)) throw new Error('já existe um arquivo com esse nome na pasta');
        throw new Error('upload ' + r.status);
      }
    }

    /* ---------- leitura dos nomes ---------- */
    // número CNJ: NNNNNNN-DD.AAAA.J.TR.OOOO (aceita "." no lugar do "-" e espaços, como aparece nas pastas)
    var RE_PROC = /(\d{7})\s*[-.]\s*(\d{2})\.(\d{4})[.\-](\d)\.(\d{1,2})\.(\d{4})/;
    function cauda(nome) {
      // parte depois do "(MM AAAA - R$ ...)" da guia mãe; ignora "(RP)", "(1)" etc. no fim
      var sem = nome.replace(/(\s*,?\s*\([^()]{0,6}\))+\s*(\.pdf)$/i, '$2');
      var i = sem.lastIndexOf(')');
      return i >= 0 ? sem.slice(i + 1) : sem;
    }
    function competencia(nome) {
      var m = /(\d{2})\s*[-\/]?\s*(\d{4})\s*-?\s*(?:R\$\s*)+([\d.]+,\d{2})/.exec(cauda(nome));
      return m ? { mm: m[1], aaaa: m[2], valor: m[3] } : null;
    }
    function ehPD(nome) { return /\d{4}PD\d{5}/i.test(cauda(nome)) && !/anulad|cancelad/i.test(nome) && /\.pdf$/i.test(nome); }
    function ehGuia(nome) { return /guia/i.test(cauda(nome)); }
    function nomeGuia(pd) {
      return pd.replace(/\s*-?\s*\d{4}PD\d{5}[^.()]*?(\s*\(RP\))?\s*\.pdf$/i, function (m, rp) { return ' - Guia' + (rp ? ' (RP)' : '') + '.pdf'; });
    }
    function tipoPorProcesso(proc) {
      var m = RE_PROC.exec(proc || ''); if (!m) return '';
      return m[4] === '5' ? 'T' : m[4] === '8' ? 'E' : m[4] === '4' ? 'F' : '';
    }
    function obs(c) {
      return (cfg().acento ? 'Retenção na Folha de Pagto competência ' : 'Retencao na Folha de Pagto competencia ') + c.mm + ' ' + c.aaaa;
    }

    /* ---------- leitura da guia mãe (pdf.js) ---------- */
    async function lerMae(fileId) {
      var cache = GM_getValue(K_IDS, {}) || {};
      if (cache[fileId] && cache[fileId].id) return cache[fileId];
      var txt = await textoPdf(await baixarArquivo(fileId));
      var m = /\bID(?:\s*Nr\.?)?\s*:?\s*(\d{15,19})\b/i.exec(txt);
      var tipo = /TRIBUNAL REGIONAL DO TRABALHO|TRT\s+\d|JUSTI[ÇC]A DO TRABALHO|VARA DO TRABALHO/i.test(txt) ? 'T'
        : /JUSTI[ÇC]A FEDERAL|TRIBUNAL REGIONAL FEDERAL|\bTRF\b|SE[ÇC][ÃA]O JUDICI[ÁA]RIA/i.test(txt) ? 'F'
        : /TRIBUNAL DE JUSTI[ÇC]A|JUSTI[ÇC]A DO ESTADO/i.test(txt) ? 'E' : '';
      var res = { id: m ? m[1] : '', tipo: tipo };
      if (res.id) { cache[fileId] = res; GM_setValue(K_IDS, cache); }
      return res;
    }

    /* ---------- busca ---------- */
    async function buscar() {
      if (rodando) return;
      var base = cfg().base;
      $('gdj_buscar').disabled = true;
      $('gdj_body').innerHTML = '<p style="padding:20px 0">Lendo as pastas…</p>';
      linhas = [];
      try {
        var raiz = await api("web/GetFolderByServerRelativePath(decodedurl='" + encPath(base) + "')?$select=UniqueId");
        var fila = [{ id: raiz.UniqueId, nome: base.split('/').pop() }];
        var casos = [], lidas = 0;
        // a fila cresce enquanto lê (subpastas "INÍCIO DO BLOQUEIO" etc.)
        await emParalelo(fila, 8, async function (f) {
          var c = await filhos(f.id); lidas++;
          info('Pastas lidas: ' + lidas + ' – processos achados: ' + casos.length);
          var anos = c.pastas.filter(function (p) { return /^\d{4}$/.test(p.Name); });
          if (anos.length) casos.push({ nome: f.nome, id: f.id, arqs: c.arqs, anos: anos });
          c.pastas.forEach(function (p) { if (!/^\d{4}$/.test(p.Name)) fila.push({ id: p.UniqueId, nome: p.Name }); });
        });
        var anosFila = [];
        casos.forEach(function (c) { c.anos.forEach(function (a) { anosFila.push(a); }); });
        var n = 0, total = anosFila.length;
        await emParalelo(anosFila, 8, async function (a) {
          a.arqs = await arquivosDe(a.UniqueId);
          info('Pastas de ano lidas: ' + (++n) + ' de ' + total);
        });
        casos.forEach(montarPendencias);
        linhas.sort(function (a, b) { return (b.comp.aaaa + b.comp.mm).localeCompare(a.comp.aaaa + a.comp.mm) || a.titulo.localeCompare(b.titulo); });
        preencheCompetencias();
        desenhar();
        info(linhas.length + (linhas.length === 1 ? ' PD sem guia' : ' PDs sem guia') + ' em ' + casos.length + (casos.length === 1 ? ' processo.' : ' processos.'));
      } catch (e) {
        $('gdj_body').innerHTML = '<p class="gdj_er" style="padding:20px 0">Erro na busca: ' + esc(e.message) + '</p>';
      }
      $('gdj_buscar').disabled = false;
    }

    function montarPendencias(c) {
      var procCaso = (RE_PROC.exec(c.nome) || [])[0] || '';
      var maes = c.arqs.filter(function (a) { return /^guia\b/i.test(a.Name) && /\.pdf$/i.test(a.Name) && !/comprovante/i.test(a.Name); });
      // se houver mais de uma, prefere a que tem o número do processo da pasta
      maes.sort(function (x, y) { return (digitos(y.Name).indexOf(digitos(procCaso)) >= 0) - (digitos(x.Name).indexOf(digitos(procCaso)) >= 0); });
      var mae = maes[0];
      var todos = [];
      c.anos.forEach(function (a) { (a.arqs || []).forEach(function (f) { todos.push({ f: f, ano: a }); }); });
      var guias = {};
      todos.forEach(function (x) { if (ehGuia(x.f.Name)) { var k = competencia(x.f.Name); if (k) guias[k.mm + k.aaaa] = 1; } });
      var procM = RE_PROC.exec(c.nome);
      todos.forEach(function (x) {
        if (!ehPD(x.f.Name)) return;
        var k = competencia(x.f.Name);
        if (!k || guias[k.mm + k.aaaa]) return;
        var proc = procM ? procM[0] : ((RE_PROC.exec(x.f.Name) || [])[0] || '');
        var mp = RE_PROC.exec(x.f.Name);
        var pessoa = (mp ? x.f.Name.slice(0, mp.index) : x.f.Name.split(' - ')[0]).replace(/[\s\-–]+$/, '').trim();
        linhas.push({
          chave: x.f.UniqueId, titulo: pessoa, proc: proc, comp: k, valor: k.valor,
          pd: x.f.Name, guia: nomeGuia(x.f.Name), anoId: x.ano.UniqueId, caso: c,
          maeId: mae ? mae.UniqueId : '', maeNome: mae ? mae.Name : '', idMae: '', tipo: tipoPorProcesso(proc), tipoManual: false,
          gerada: false, sel: false, st: '', stc: '',
          podeEmitir: function () { return !!this.maeId && this.stc !== 'ok'; }
        });
      });
    }

    function preencheCompetencias() {
      var cont = {};
      linhas.forEach(function (l) { var k = l.comp.mm + '/' + l.comp.aaaa; cont[k] = (cont[k] || 0) + 1; });
      var ks = Object.keys(cont).sort(function (a, b) { return (b.slice(3) + b.slice(0, 2)).localeCompare(a.slice(3) + a.slice(0, 2)); });
      var s = $('gdj_comp');
      s.innerHTML = '<option value="">Todas (' + linhas.length + ')</option>' + ks.map(function (k) { return '<option value="' + k + '">' + k + ' (' + cont[k] + ')</option>'; }).join('');
      if (ks.length) s.value = ks[0];
    }

    function visiveis() {
      var comp = $('gdj_comp').value, f = $('gdj_filtro').value.trim().toLowerCase();
      return linhas.filter(function (l) {
        if (comp && comp !== l.comp.mm + '/' + l.comp.aaaa) return false;
        if (f && (l.titulo + ' ' + l.proc + ' ' + l.pd).toLowerCase().indexOf(f) < 0) return false;
        return true;
      });
    }

    var TIPOS = { E: 'Estadual', T: 'Trabalhista', F: 'Federal' };
    function desenhar() {
      var vs = visiveis();
      if (!linhas.length) { $('gdj_body').innerHTML = '<p style="padding:20px 0">Nenhuma PD sem guia encontrada.</p>'; atualizaBotoes(); return; }
      var h = '<table id="gdj_tab"><tr><th></th><th>Nome / processo</th><th>Comp.</th><th>Valor</th><th>Justiça</th><th>ID da guia mãe</th><th>Situação</th><th></th></tr>';
      vs.forEach(function (l, i) {
        var off = !l.maeId;
        h += '<tr class="' + (off ? 'off' : '') + '" data-k="' + l.chave + '">' +
          '<td><input type="checkbox" class="sel" ' + (l.sel ? 'checked' : '') + (l.podeEmitir() && !rodando ? '' : ' disabled') + '></td>' +
          '<td title="' + esc(l.pd) + '"><b>' + esc(l.titulo) + '</b><br><small>' + esc(l.proc) + '</small></td>' +
          '<td>' + l.comp.mm + '/' + l.comp.aaaa + '</td><td style="white-space:nowrap">R$ ' + esc(l.valor) + '</td>' +
          '<td><select class="tipo" ' + (rodando ? 'disabled' : '') + '><option value="">?</option>' + ['E', 'T', 'F'].map(function (t) { return '<option value="' + t + '"' + (l.tipo === t ? ' selected' : '') + '>' + TIPOS[t] + '</option>'; }).join('') + '</select></td>' +
          '<td>' + (off ? '<span class="gdj_er">sem guia mãe</span>' : '<input class="id" placeholder="lido ao emitir" value="' + esc(l.idMae) + '"' + (rodando ? ' disabled' : '') + '>') + '</td>' +
          '<td class="st ' + (l.stc ? 'gdj_' + l.stc : '') + '">' + esc(l.st) + '</td>' +
          '<td><button class="gdj_clip" title="Anexar o PDF da guia manualmente (sobe com o nome certo)">📎</button></td></tr>';
      });
      h += '</table>';
      $('gdj_body').innerHTML = h;
      Array.prototype.forEach.call($('gdj_body').querySelectorAll('tr[data-k]'), function (tr) {
        var l = linhas.find(function (x) { return x.chave === tr.dataset.k; });
        tr.querySelector('.sel').onchange = function () { l.sel = this.checked; atualizaBotoes(); };
        tr.querySelector('.tipo').onchange = function () { l.tipo = this.value; l.tipoManual = true; };
        var idc = tr.querySelector('.id'); if (idc) idc.onchange = function () { l.idMae = digitos(this.value); };
        tr.querySelector('.gdj_clip').onclick = function () { anexarManual(l); };
      });
      atualizaBotoes();
    }
    function status(l, t, cls) {
      l.st = t; l.stc = cls || '';
      var tr = $('gdj_body') && $('gdj_body').querySelector('tr[data-k="' + l.chave + '"] .st');
      if (tr) { tr.textContent = t; tr.className = 'st ' + (cls ? 'gdj_' + cls : ''); }
    }
    function atualizaBotoes() {
      var n = linhas.filter(function (l) { return l.sel; }).length;
      $('gdj_emitir').disabled = rodando || !n;
      $('gdj_emitir').textContent = '▶ Emitir selecionadas' + (n ? ' (' + n + ')' : '');
      $('gdj_parar').disabled = !rodando;
      $('gdj_buscar').disabled = rodando;
    }

    /* ---------- verificação antes de emitir ---------- */
    async function aindaSemGuia(l) {
      for (var i = 0; i < l.caso.anos.length; i++) {
        var arqs = await arquivosDe(l.caso.anos[i].UniqueId);
        for (var k = 0; k < arqs.length; k++) {
          if (!ehGuia(arqs[k].Name)) continue;
          var c = competencia(arqs[k].Name);
          if (c && c.mm === l.comp.mm && c.aaaa === l.comp.aaaa) return false;
        }
      }
      return true;
    }

    function baixarLocal(nome, bytes) {
      var a = document.createElement('a');
      a.href = URL.createObjectURL(new Blob([bytes], { type: 'application/pdf' }));
      a.download = nome; document.body.appendChild(a); a.click();
      setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 10000);
    }

    // Sobe a guia. Se o upload falhar, a guia (já gerada no BB) é baixada no computador para não se perder.
    async function finalizar(l, bytes, manual) {
      var baixou = false;
      if (cfg().baixar && !manual) { baixarLocal(l.guia, bytes); baixou = true; }
      try {
        await subir(l.anoId, l.guia, bytes);
      } catch (e) {
        if (!baixou && !manual) baixarLocal(l.guia, bytes);
        l.gerada = true;
        throw new Error((manual ? '' : 'a guia foi gerada e baixada no computador, mas não subiu: ') + e.message + (manual ? '' : ' – use o 📎 para subir'));
      }
      l.sel = false; l.gerada = true;
      status(l, '✔ Guia salva no SharePoint', 'ok');
    }

    function anexarManual(l) {
      var inp = document.createElement('input'); inp.type = 'file'; inp.accept = '.pdf,application/pdf';
      inp.onchange = async function () {
        var f = inp.files[0]; if (!f) return;
        var buf = await f.arrayBuffer();
        if (!ehPdf(buf)) return alert('Esse arquivo não é um PDF.');
        if (!confirm('Subir "' + f.name + '" como\n\n' + l.guia + '\n\nna pasta ' + l.comp.aaaa + ' do processo?')) return;
        try { status(l, 'Enviando…', 'an'); await finalizar(l, new Uint8Array(buf), true); desenhar(); }
        catch (e) { status(l, 'Erro: ' + e.message, 'er'); }
      };
      inp.click();
    }

    /* ---------- emissão ---------- */
    function esperarResultado(job) {
      return new Promise(function (resolve) {
        var fim = false;
        function acabar(v) { if (!fim) { fim = true; clearInterval(t); resolve(v); } }
        var t = setInterval(function () {
          if (parar) return acabar({ erro: 'Parado' });
          var r = GM_getValue(K_RES, null);
          if (r && r.jobId === job.id) { GM_setValue(K_RES, null); return acabar({ b64: r.b64 }); }
          var j = getJob();
          if (!j || j.id !== job.id) return acabar({ erro: 'Outro painel assumiu a emissão' });
          if (j.status === 'erro' || j.status === 'cancelado') return acabar({ erro: j.msg || j.status });
          if (j.status === 'erro_pdf') return acabar({ erro: j.msg, gerada: true });
          // ninguém pegou o job: a aba do BB foi fechada ou o site não abriu
          if (j.status === 'bb_inicio' && Date.now() - j.ts > 90e3) {
            return acabar({ erro: 'A aba do BB não respondeu (foi fechada?). Clique em Emitir de novo.', abortar: true });
          }
          // clicou em Gerar e nada voltou em 2,5 min (janela fechada/bloqueada)
          if ((j.status === 'bb_popup' || j.status === 'pdf_ok') && Date.now() - j.ts > 150e3) {
            patchJob(job.id, { status: 'erro_pdf', msg: 'sem resposta' });
            return acabar({ erro: 'A guia pode ter sido gerada, mas o PDF não voltou (janela fechada ou pop-up bloqueado). Confira no BB; se gerou, baixe e use o 📎.', gerada: true });
          }
        }, 700);
      });
    }

    async function emitir() {
      var fila = linhas.filter(function (l) { return l.sel && l.podeEmitir(); });
      if (!fila.length) return;
      var jaGeradas = fila.filter(function (l) { return l.gerada; });
      if (jaGeradas.length && !confirm('Atenção: ' + jaGeradas.map(function (l) { return l.titulo + ' ' + l.comp.mm + '/' + l.comp.aaaa; }).join(', ') +
        '\n\npode já ter guia gerada no BB nesta sessão (o PDF não chegou ao SharePoint). Emitir de novo gera OUTRA guia.\n\nSe a guia já existe, cancele e use o 📎. Emitir mesmo assim?')) return;
      var j0 = getJob();
      if (j0 && j0.owner !== TAB && ATIVOS.indexOf(j0.status) >= 0 && Date.now() - j0.ts < 10 * 60e3) {
        if (!confirm('Parece haver outra emissão em andamento (em outra aba do SharePoint). Continuar mesmo assim?')) return;
      }
      GM_setValue(K_JOB, null);
      GM_setValue(K_RES, null);
      // Abre/reaproveita a aba do BB agora, ainda dentro do clique, para o navegador não bloquear.
      var aba = window.open(BB_INICIO, NOME_ABA_BB);
      if (!aba) return alert('O navegador bloqueou a abertura da aba do BB. Permita pop-ups deste site do SharePoint e clique de novo.');
      rodando = true; parar = false; desenhar();
      var ok = 0;
      for (var n = 0; n < fila.length && !parar; n++) {
        var l = fila[n];
        info('Emitindo ' + (n + 1) + ' de ' + fila.length + ' – ' + l.titulo + ' ' + l.comp.mm + '/' + l.comp.aaaa);
        try {
          status(l, 'Conferindo o SharePoint…', 'an');
          if (!(await aindaSemGuia(l))) { status(l, 'Já tem guia dessa competência (pulei)', 'ok'); l.sel = false; continue; }
          if (!l.idMae) {
            status(l, 'Lendo a guia mãe…', 'an');
            var m = await lerMae(l.maeId);
            l.idMae = m.id;
            if (m.tipo && !l.tipoManual) l.tipo = m.tipo;
            desenhar();
          }
          if (!l.idMae) { status(l, 'ID não encontrado na guia mãe – digite o ID na coluna e emita de novo', 'er'); continue; }
          if (!l.tipo) { desenhar(); status(l, 'Não sei se é Estadual ou Trabalhista – escolha na coluna Justiça e emita de novo', 'er'); continue; }
          var job = {
            id: Math.random().toString(36).slice(2), owner: TAB, status: 'bb_inicio', msg: '',
            item: {
              chave: l.chave, titulo: l.titulo + ' ' + l.comp.mm + '/' + l.comp.aaaa, proc: l.proc, tipo: l.tipo,
              idMae: l.idMae, valor: l.valor, valorBB: l.valor.replace(/\./g, ''), obs: obs(l.comp)
            }
          };
          GM_setValue(K_RES, null);
          setJob(job);
          status(l, 'Abrindo o BB…', 'an');
          var r = await esperarResultado(job);
          if (r.erro) { if (r.gerada) l.gerada = true; status(l, r.erro, 'er'); if (parar || r.abortar) break; continue; }
          status(l, 'Enviando ao SharePoint…', 'an');
          await finalizar(l, b642u8(r.b64));
          patchJob(job.id, { status: 'concluido', msg: 'ok' });
          ok++;
        } catch (e) {
          status(l, 'Erro: ' + e.message, 'er');
        }
      }
      var j = getJob(); if (j && j.owner === TAB && j.status !== 'concluido') patchJob(j.id, { status: 'cancelado', msg: 'Fim' });
      rodando = false; parar = false;
      info('Pronto: ' + ok + ' de ' + fila.length + ' guias salvas no SharePoint.');
      desenhar();
    }
  }

  /* ---------- início: decide o que fazer conforme o site (fica no fim para tudo acima já existir) ---------- */
  var host = location.hostname;
  if (host === SP_HOST) quandoPronto(sharepoint);
  else if (host === 'www63.bb.com.br') quandoPronto(bbPortal);
  else if (host === 'depositojudicial.apps.bb.com.br') janelaGuia();
})();
