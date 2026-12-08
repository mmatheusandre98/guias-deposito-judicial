// Guias de Deposito Judicial - botao da aba do BB ("Preencher BB")
// Pega a lista de guias com o painel do SharePoint (aba que abriu esta) e emite uma por uma,
// dentro de um quadro nesta mesma pagina:
// tela inicial (Estadual/Trabalhista + Nova parcela) -> ID da guia mae -> CAPTCHA (pessoa) ->
// formulario (valor, Outros, Fundo Unico, Juridica, CNPJ, observacao) -> Continuar (pessoa) ->
// comprovante -> Imprimir Guia -> PDF salvo com o nome da PD ("... - Guia.pdf") e enviado ao SharePoint -> proxima.
(function () {
  var SP_ORIGEM = 'https://rioprevidenciarjgovbr.sharepoint.com';
  var BB_INICIO = '/portalbb/djo/id/IdDeposito,802,0,0,2,0,1.bbx';
  var DEP = { nome: 'FUNDO UNICO DE PREVIDENCIA SOC', cnpj: '03066219000181', cnpjFmt: '03.066.219/0001-81' };
  if (location.hostname !== 'www63.bb.com.br') {
    alert('Use este botão na aba do BB (Depósito Judicial) que o painel do SharePoint abriu.');
    return;
  }
  if (window.__gdjBB) { window.__gdjBB.mostrar(); return; }

  function $(id) { return document.getElementById(id); }
  function sleep(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }
  function digitos(s) { return String(s || '').replace(/\D/g, ''); }
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }

  // ---------- tela ----------
  var css = '#gdjb_ov{position:fixed;inset:0;z-index:2147483000;background:#f4f7fb;display:flex;font:13px Segoe UI,Arial,sans-serif;color:#222}' +
    '#gdjb_esq{width:300px;flex:none;display:flex;flex-direction:column;border-right:1px solid #d9e3ef;background:#fff}' +
    '#gdjb_esq h3{margin:0;padding:12px 14px;background:#0b5cad;color:#fff;font-size:15px}' +
    '#gdjb_lista{flex:1;overflow:auto}#gdjb_lista div{padding:8px 12px;border-bottom:1px solid #eee}#gdjb_lista div.atual{background:#fff6e0}' +
    '#gdjb_lista small{display:block;font-weight:600}.gdjb_ok{color:#107c10}.gdjb_er{color:#a4262c}.gdjb_an{color:#8a6d00}.gdjb_fi{color:#777}' +
    '#gdjb_bts{padding:10px;display:flex;gap:6px;flex-wrap:wrap;border-top:1px solid #eee}#gdjb_bts button{padding:6px 10px;border-radius:4px;border:1px solid #0b5cad;background:#fff;color:#0b5cad;cursor:pointer}' +
    '#gdjb_dir{flex:1;display:flex;flex-direction:column;min-width:0}' +
    '#gdjb_faixa{padding:12px 16px;font-weight:600;font-size:15px;color:#fff;background:#0b5cad;text-align:center}' +
    '#gdjb_frame{flex:1;border:0;width:100%;background:#fff}';
  var st = document.createElement('style'); st.textContent = css; document.head.appendChild(st);
  var ov = document.createElement('div'); ov.id = 'gdjb_ov';
  ov.innerHTML = '<div id="gdjb_esq"><h3>Guias BB – fila</h3><div id="gdjb_lista"></div>' +
    '<div id="gdjb_bts"><button id="gdjb_pular">⏭ Pular esta</button><button id="gdjb_parar">■ Parar</button><button id="gdjb_sair">✖ Fechar</button></div></div>' +
    '<div id="gdjb_dir"><div id="gdjb_faixa">Buscando a lista de guias no SharePoint…</div><iframe id="gdjb_frame"></iframe></div>';
  document.body.appendChild(ov);
  window.__gdjBB = { mostrar: function () { ov.style.display = 'flex'; } };
  var frame = $('gdjb_frame');

  function faixa(html, cor) { $('gdjb_faixa').innerHTML = html; $('gdjb_faixa').style.background = cor || '#0b5cad'; }
  var AMARELO = '#8a6d00', VERDE = '#107c10', VERMELHO = '#a4262c';

  // ---------- conversa com o SharePoint ----------
  function avisar(it, msg, cls, extra) {
    if (!window.opener) return;
    var d = { gdj: 'status', k: it.k, msg: msg, cls: cls || 'an' };
    for (var x in extra || {}) d[x] = extra[x];
    try { window.opener.postMessage(d, SP_ORIGEM); } catch (e) {}
  }
  function pegarFila() {
    return new Promise(function (resolve) {
      var feito = false;
      function ok(f) { if (feito) return; feito = true; window.removeEventListener('message', ouvir); resolve(f); }
      function ouvir(ev) { if (ev.origin === SP_ORIGEM && ev.data && ev.data.gdj === 'fila') ok(ev.data); }
      window.addEventListener('message', ouvir);
      if (window.opener) { try { window.opener.postMessage({ gdj: 'pedirFila' }, SP_ORIGEM); } catch (e) {} }
      setTimeout(function () {
        if (feito) return;
        var txt = prompt('Não recebi a lista do SharePoint.\nNo painel do SharePoint, clique em "📋 Copiar lista" e cole aqui:');
        if (!txt) return ok(null);
        try { ok(JSON.parse(txt.replace(/^\s*GDJ:/, ''))); } catch (e) { alert('Texto inválido.'); ok(null); }
      }, 2500);
    });
  }

  // ---------- estado ----------
  var itens = [], atual = -1, parado = false, timerGerar = null;
  var NOMES = { fila: 'na fila', inicio: 'abrindo…', id: 'abrindo…', captcha: '⏳ resolva o captcha', form: 'preenchendo…', conferir: '👉 confira e clique em Continuar', enviado: 'enviando ao BB…', imprimindo: 'pegando a guia…', gerada: '✔ guia gerada', erro: 'erro', pulado: 'pulada' };
  function desenharLista() {
    $('gdjb_lista').innerHTML = itens.map(function (it, i) {
      var cls = it.estado === 'gerada' ? 'gdjb_ok' : it.estado === 'erro' ? 'gdjb_er' : it.estado === 'fila' || it.estado === 'pulado' ? 'gdjb_fi' : 'gdjb_an';
      return '<div class="' + (i === atual ? 'atual' : '') + '">' + esc(it.titulo) + ' – R$ ' + esc(it.valor) +
        '<small class="' + cls + '">' + esc(it.estado === 'erro' ? it.msg : NOMES[it.estado]) + '</small></div>';
    }).join('');
    var a = itens[atual];
    $('gdjb_pular').textContent = a && a.estado === 'gerada' ? '⏭ Próxima guia' : '⏭ Pular esta';
  }
  function mudar(it, estado, msg) {
    it.estado = estado; if (msg) it.msg = msg;
    desenharLista();
  }
  function proximo() {
    clearTimeout(timerGerar);
    if (parado) return;
    for (var i = 0; i < itens.length; i++) {
      if (itens[i].estado === 'fila') {
        atual = i; mudar(itens[i], 'inicio');
        faixa('Guia ' + (i + 1) + ' de ' + itens.length + ': ' + esc(itens[i].titulo) + ' – abrindo o BB…');
        frame.src = BB_INICIO;
        return;
      }
    }
    atual = -1; desenharLista();
    var n = itens.filter(function (x) { return x.estado === 'gerada'; }).length;
    faixa('Pronto: ' + n + ' guia(s) gerada(s). Se alguma guia não foi baixada sozinha, baixe-a na janela do BB e, no SharePoint, use "📥 Subir guias baixadas".', VERDE);
  }
  function erro(it, msg) {
    mudar(it, 'erro', msg);
    avisar(it, msg, 'er');
    faixa('Erro em ' + esc(it.titulo) + ': ' + esc(msg) + ' – seguindo para a próxima…', VERMELHO);
    setTimeout(proximo, 3500);
  }

  $('gdjb_pular').onclick = function () {
    var it = itens[atual]; if (!it) return;
    if (it.estado === 'gerada') return proximo();
    mudar(it, 'pulado'); avisar(it, 'Pulada no BB', 'an'); proximo();
  };
  $('gdjb_parar').onclick = function () { parado = true; clearTimeout(timerGerar); faixa('Parado. Clique no favorito de novo para recomeçar.', '#5f6b7a'); };
  $('gdjb_sair').onclick = function () { ov.style.display = 'none'; };

  // ---------- preenchimento dentro do quadro ----------
  function doc() { try { return frame.contentDocument; } catch (e) { return null; } }
  function campo(d, suf) { return d.querySelector('[id$=":' + suf + '"]'); }
  function preenche(el, v) {
    el.focus(); el.value = v;
    ['input', 'change', 'blur'].forEach(function (t) { el.dispatchEvent(new Event(t, { bubbles: true })); });
  }
  function esperaAjax(d) {
    // o site redesenha parte do formulario depois de escolher uma opcao; espera ele parar de mudar
    return new Promise(function (resolve) {
      var ultimo = Date.now(), mudou = false, ini = Date.now();
      var obs = new MutationObserver(function () { mudou = true; ultimo = Date.now(); });
      obs.observe(d.body, { childList: true, subtree: true, attributes: true });
      var t = setInterval(function () {
        var agora = Date.now();
        if ((mudou && agora - ultimo > 500) || (!mudou && agora - ini > 1500) || agora - ini > 4000) { clearInterval(t); obs.disconnect(); resolve(); }
      }, 100);
    });
  }
  async function escolhe(d, suf, v) {
    var el = campo(d, suf);
    if (!el) throw new Error('campo ' + suf + ' não encontrado');
    if (el.value === v) return;
    el.value = v; el.dispatchEvent(new Event('change', { bubbles: true }));
    await esperaAjax(d);
  }
  function campoDoc(d) { return d.querySelector('input[id*="cnpj" i]') || d.querySelector('input[id*="cpf" i]'); }
  // o BB exige o CNPJ com pontos, barra e traço (03.066.219/0001-81); se o campo for curto, vai só com números
  function cnpjPara(el) { return el.maxLength > 0 && el.maxLength < 18 ? DEP.cnpj : DEP.cnpjFmt; }
  function botaoContinuar(d) {
    var porId = d.querySelector('input[type=submit][id$=":btnGerarID"]');
    if (porId) return porId;
    var bs = Array.prototype.slice.call(d.querySelectorAll('input[type=submit], input[type=button], button'));
    return bs.filter(function (b) { var t = (b.value || b.textContent || '').trim(); return /continuar|gerar/i.test(t) && !/retornar|voltar|cancelar/i.test(t); })[0] || null;
  }
  function ehComprovante(d) {
    return /Comprovante de Pr[ée]-?Cadastramento/i.test(d.body.textContent || '') || !!botaoImprimirGuia(d);
  }
  function botaoImprimirGuia(d) {
    var bs = Array.prototype.slice.call(d.querySelectorAll('input[type=submit], input[type=button], button, a'));
    return bs.filter(function (b) { return /imprimir\s*guia/i.test((b.value || b.textContent || '').trim()); })[0] || null;
  }
  function textoErro(d) {
    var area = d.querySelector('form') || d.body;
    var cands = area.querySelectorAll('.rich-messages, .rich-message, .mensagem, .erro, .error, [class*="msg" i], [class*="erro" i], [class*="error" i], ul li, span[style*="red" i], font[color]');
    for (var i = 0; i < cands.length; i++) {
      var t = (cands[i].innerText || cands[i].textContent || '').trim();
      if (t && t.length < 300 && /inv[aá]lid|n[aã]o (foi|é|e|existe|encontr|localiz|permit)|erro|obrigat|incorret|captcha|expir/i.test(t)) return t;
    }
    return '';
  }

  frame.addEventListener('load', function () { aoCarregar().catch(function (e) { var it = itens[atual]; if (it) erro(it, 'Falha: ' + e.message); }); });

  async function aoCarregar() {
    var it = itens[atual]; if (!it || parado) return;
    var d = doc(); if (!d || !d.body) return;
    var path = frame.contentWindow.location.pathname;
    var pagina = /IdDeposito/i.test(path) ? 'inicio' : /novaParcelaGerarBoleto/i.test(path) ? 'formulario' : /novaParcela/i.test(path) ? 'id' : 'outra';

    // tela do comprovante (depois do Continuar): pega a guia
    if (ehComprovante(d)) {
      if (['enviado', 'conferir', 'form'].indexOf(it.estado) >= 0) return imprimirGuia(it, d);
      return;
    }
    if (it.estado === 'gerada' || it.estado === 'imprimindo') return;
    if (it.estado === 'enviado') {
      // clicou em Continuar mas voltou o formulario: o BB recusou algum campo; preenche de novo
      var tx = textoErro(d);
      it.tentForm = (it.tentForm || 0) + 1;
      if (pagina !== 'formulario' || it.tentForm >= 3) return erro(it, 'O BB recusou' + (tx ? ': ' + tx : '') + '.');
      it.avisoForm = tx; it.estado = 'form';
    }

    if (pagina === 'inicio') {
      if (it.estado === 'id') return erro(it, 'O BB voltou para a tela inicial' + (textoErro(d) ? ': ' + textoErro(d) : ''));
      if (it.estado !== 'inicio') return;
      var radio = d.querySelector('input[type=radio][name$=":justica"][value="' + it.tipo + '"]');
      var sel = d.querySelector('select[id$=":optTipoCadastramento"]');
      var btn = d.querySelector('input[type=submit][id$=":btnContinuar"]');
      if (!radio || !sel || !btn) return erro(it, 'A tela inicial do BB mudou.');
      radio.click(); sel.value = '6'; sel.dispatchEvent(new Event('change', { bubbles: true }));
      if (sel.value !== '6') return erro(it, 'Não consegui escolher "Nova parcela de primeiro depósito".');
      mudar(it, 'id'); avisar(it, 'Abrindo no BB…');
      await sleep(300); btn.click();
      return;
    }

    if (pagina === 'id') {
      var aviso = '';
      if (it.estado === 'form') {
        it.tent = (it.tent || 0) + 1;
        var t = textoErro(d);
        if (it.tent >= 2) return erro(it, 'O BB não aceitou o ID ' + it.idMae + (t ? ': ' + t : '') + '. Confira o ID e a Justiça.');
        aviso = '<br><small>O BB devolveu: ' + esc(t || 'sem mensagem') + ' – tente de novo (o captcha pode ter vencido).</small>';
        it.estado = 'id';
      }
      if (it.estado !== 'id') return;
      var cid = campo(d, 'identificadorAnterior'), bt = d.querySelector('input[type=submit][id$=":btnContinuar"]');
      if (!cid || !bt) return erro(it, 'A tela do ID mudou.');
      preenche(cid, it.idMae);
      mudar(it, 'captcha'); avisar(it, '⏳ Resolva o captcha no BB');
      faixa(esc(it.titulo) + ' – R$ ' + esc(it.valor) + '<br>Marque "Não sou um robô" no quadro abaixo. O resto segue sozinho.' + aviso, AMARELO);
      var cap = d.querySelector('iframe[src*="recaptcha"]'); if (cap) cap.scrollIntoView({ block: 'center' });
      var esta = atual;
      while (true) {
        await sleep(600);
        if (parado || atual !== esta || it.estado !== 'captcha' || doc() !== d) return;
        var r = d.getElementById('g-recaptcha-response');
        if (r && r.value) break;
      }
      mudar(it, 'form'); faixa('Captcha ok – abrindo o formulário…');
      cid.value = it.idMae; bt.click();
      return;
    }

    if (pagina === 'formulario') {
      if (it.estado !== 'form') return;
      var texto = (d.body.innerText || '') + ' ' + (d.body.textContent || '');
      if (it.proc && digitos(texto).indexOf(digitos(it.proc)) < 0) return erro(it, 'O processo da tela não é o ' + it.proc + '. Nada foi gerado.');
      faixa(esc(it.titulo) + ' – preenchendo…');
      try {
        var g = campo(d, 'numeroGuia'); if (g) preenche(g, '');
        preenche(campo(d, 'valorGuia'), it.valorBB);
        await escolhe(d, 'cmbDepositante', '3');
        await escolhe(d, 'cmbTipoPessoaDep', '2');
        preenche(campo(d, 'nomeDepositante'), DEP.nome);
        var cd = campoDoc(d); if (!cd) throw new Error('campo do CNPJ não encontrado');
        preenche(cd, cnpjPara(cd));
        preenche(campo(d, 'observacao'), it.obs);
        await sleep(300);
        if (campo(d, 'valorGuia').value !== it.valorBB) preenche(campo(d, 'valorGuia'), it.valorBB);
        if (campo(d, 'nomeDepositante').value !== DEP.nome) preenche(campo(d, 'nomeDepositante'), DEP.nome);
        if (digitos(campoDoc(d).value) !== DEP.cnpj) preenche(campoDoc(d), cnpjPara(campoDoc(d)));
        if (campo(d, 'observacao').value !== it.obs) preenche(campo(d, 'observacao'), it.obs);
      } catch (e) { return erro(it, 'Erro ao preencher: ' + e.message); }
      var cont = botaoContinuar(d);
      if (!cont) return erro(it, 'Botão Continuar não encontrado.');
      mudar(it, 'conferir'); avisar(it, '👉 Confira e clique em Continuar no BB');
      cont.style.outline = '4px solid #ffb900'; cont.style.outlineOffset = '3px';
      cont.scrollIntoView({ block: 'center' });
      faixa(esc(it.titulo) + ' – R$ ' + esc(it.valor) + '<br>Confira os dados e clique em <u>CONTINUAR</u> (botão contornado em amarelo).' +
        (it.avisoForm ? '<br><small>O BB tinha recusado: ' + esc(it.avisoForm) + ' – já corrigi.</small>' : ''), VERDE);
      cont.addEventListener('click', function () {
        if (it.estado !== 'conferir') return;
        mudar(it, 'enviado'); avisar(it, 'Enviado ao BB…');
        faixa('Enviando ao BB…');
      }, true);
    }
  }

  // ---------- comprovante: Imprimir Guia ----------
  // O BB abre a guia (PDF) numa janela nova. Antes de clicar, o script "escuta" como essa janela
  // seria aberta (window.open, formulario com target ou link com target) e busca o mesmo PDF daqui,
  // para salvar com o nome da PD. Se nao conseguir, deixa a janela abrir normalmente.
  var diag = [];
  function anota(s) { diag.push(new Date().toTimeString().slice(0, 8) + ' ' + s); }
  async function imprimirGuia(it, d) {
    mudar(it, 'imprimindo');
    avisar(it, 'Guia criada no BB – pegando o PDF…', 'an', { gerada: true });
    faixa('Guia criada no BB. Pegando o PDF da guia…', VERDE);
    diag = [];
    var btn = botaoImprimirGuia(d);
    if (!btn) { mudar(it, 'gerada'); anota('botao nao achado'); falhou(it, 'Não achei o botão "Imprimir Guia". Clique nele no quadro e baixe a guia pela setinha ⬇.'); return; }
    anota('botao: ' + btn.outerHTML.slice(0, 400));
    var bytes = null;
    try { bytes = await capturarClique(btn); } catch (e) { anota('erro: ' + e.message); }
    mudar(it, 'gerada');
    if (bytes) {
      salvarLocal(it, bytes);
      try { window.opener.postMessage({ gdj: 'pdf', k: it.k, bytes: bytes.slice(0) }, SP_ORIGEM); } catch (e) {}
      avisar(it, 'PDF recebido, enviando ao SharePoint…', 'an', { gerada: true });
      faixa('✔ Guia baixada como "' + esc(it.guia || 'Guia.pdf') + '" e enviada ao SharePoint. Indo para a próxima…', VERDE);
      setTimeout(function () { if (itens[atual] === it) proximo(); }, 3000);
    } else {
      avisar(it, 'Guia criada no BB – baixe o PDF na janela da guia e suba pelo 📥', 'an', { gerada: true });
      falhou(it, 'Guia criada, mas o BB não deixou o script pegar o PDF. Na janela da guia, clique na setinha ⬇ para baixar. Depois clique em "⏭ Próxima guia". No SharePoint, "📥 Subir guias baixadas" coloca o nome certo.');
    }
  }
  function falhou(it, msg) {
    faixa(esc(msg) + '<br><button id="gdjb_diag" style="margin-top:6px;padding:4px 10px;border-radius:4px;border:0;cursor:pointer">📋 Copiar diagnóstico (mande para o Claude)</button>', VERDE);
    var b = $('gdjb_diag');
    if (b) b.onclick = function () {
      var t = 'GDJ-DIAG v2.2\n' + diag.join('\n');
      try { navigator.clipboard.writeText(t).then(function () { b.textContent = '✔ Copiado'; }, function () { prompt('Copie:', t); }); } catch (e) { prompt('Copie:', t); }
    };
  }
  function ehPdfBuf(b) { return b && b.byteLength > 4 && String.fromCharCode.apply(null, new Uint8Array(b, 0, 5)) === '%PDF-'; }
  function alvoNovo(t) { t = (t || '').toLowerCase(); return !!t && t !== '_self' && t !== '_top' && t !== '_parent'; }
  // busca uma URL (GET ou POST) e devolve o PDF, olhando tambem dentro de HTML (embed/iframe/link)
  async function buscarPdf(url, opcoes, nivel) {
    var u = new URL(url, frame.contentWindow.location.href);
    var r;
    if (u.origin !== location.origin) {
      // outro site do BB: so da para ler se ele permitir (CORS); tenta com e sem login
      anota('outro site: ' + u.origin + u.pathname);
      try { r = await fetch(u.href, Object.assign({ credentials: 'include', mode: 'cors' }, opcoes || {})); }
      catch (e) { try { r = await fetch(u.href, Object.assign({ credentials: 'omit', mode: 'cors' }, opcoes || {})); } catch (e2) { anota('o navegador bloqueou a leitura (CORS)'); return null; } }
    } else r = await fetch(u.href, Object.assign({ credentials: 'include' }, opcoes || {}));
    var b = await r.arrayBuffer();
    anota((opcoes && opcoes.method || 'GET') + ' ' + u.pathname + ' -> ' + r.status + ' ' + (r.headers.get('content-type') || '') + ' ' + b.byteLength + 'b final=' + r.url);
    if (ehPdfBuf(b)) return b;
    if ((nivel || 0) >= 2) return null;
    var html = new TextDecoder('latin1').decode(b);
    var re = /(?:src|href|data|action)\s*=\s*["']([^"']+)["']|(?:window\.open|location(?:\.href)?\s*=|location\.replace)\s*\(?\s*["']([^"']+)["']/gi, m, vistos = {};
    while ((m = re.exec(html))) {
      var c = (m[1] || m[2] || '').replace(/&amp;/g, '&');
      if (!c || vistos[c] || /^(#|javascript:|mailto:|data:)/i.test(c) || /\.(css|js|png|gif|jpe?g|ico|svg)(\?|$)/i.test(c)) continue;
      vistos[c] = 1;
      if (!/pdf|guia|boleto|imprim|relat|report|download|arquivo|servlet|document/i.test(c)) continue;
      anota('dentro do HTML: ' + c.slice(0, 200));
      var x = await buscarPdf(new URL(c, r.url).href, null, (nivel || 0) + 1).catch(function (e) { anota('falha: ' + e.message); return null; });
      if (x) return x;
    }
    return null;
  }
  function entradas(form, extra) {
    var fd = new FormData(form), p = new URLSearchParams();
    fd.forEach(function (v, k) { if (typeof v === 'string') p.append(k, v); });
    (extra || []).forEach(function (kv) { p.append(kv[0], kv[1]); });
    return p;
  }
  function capturarClique(btn) {
    var w = frame.contentWindow, d = w.document, F = w.HTMLFormElement.prototype;
    var origOpen = w.open, origSubmit = F.submit, pedido = null, janela = null;
    return new Promise(function (fim) {
      var acabou = false;
      function restaura() { w.open = origOpen; F.submit = origSubmit; d.removeEventListener('submit', aoSubmit, true); d.removeEventListener('click', aoLink, true); }
      function termina(b) { if (acabou) return; acabou = true; restaura(); fim(b); }
      function tenta(p) {
        pedido = p;
        buscarPdf(p.url, p.opcoes).then(function (b) {
          if (b) { try { if (janela) janela.close(); } catch (e) {} return termina(b); }
          if (p.reenviar) { anota('reenviando para a janela normal'); try { p.reenviar(); } catch (e) {} }
          termina(null);
        }, function (e) { anota('falha: ' + e.message); if (p.reenviar) try { p.reenviar(); } catch (e2) {} termina(null); });
      }
      // 1) window.open(url)
      w.open = function (u) {
        anota('window.open: ' + (u || '(vazio)'));
        janela = origOpen.apply(this, arguments);
        if (u && !pedido) tenta({ url: String(u) });
        return janela;
      };
      // 2) formulario enviado para outra janela (JSF commandLink/commandButton com target)
      function deForm(form, extra) {
        var alvo = (extra && extra.alvo) || form.getAttribute('target') || '';
        if (!alvoNovo(alvo)) return null;
        var body = entradas(form, extra && extra.kv), acao = form.action, met = (form.method || 'post').toUpperCase();
        anota('formulario para "' + alvo + '": ' + met + ' ' + acao + ' campos=' + Array.from(body.keys()).join(','));
        return {
          url: met === 'GET' ? acao + (acao.indexOf('?') < 0 ? '?' : '&') + body : acao,
          opcoes: met === 'GET' ? null : { method: 'POST', body: body, headers: { 'Content-Type': 'application/x-www-form-urlencoded' } },
          reenviar: function () {
            var f2 = d.createElement('form'); f2.method = met; f2.action = acao; f2.target = '_blank'; f2.style.display = 'none';
            body.forEach(function (v, k) { var i = d.createElement('input'); i.type = 'hidden'; i.name = k; i.value = v; f2.appendChild(i); });
            d.body.appendChild(f2); origSubmit.call(f2); f2.remove();
          }
        };
      }
      F.submit = function () {
        var p = !pedido && deForm(this);
        if (p) return tenta(p);
        return origSubmit.apply(this, arguments);
      };
      function aoSubmit(ev) {
        var form = ev.target, sub = ev.submitter;
        var alvo = (sub && sub.getAttribute('formtarget')) || '';
        var p = !pedido && deForm(form, { alvo: alvo, kv: sub && sub.name ? [[sub.name, sub.value || '']] : [] });
        if (p) { ev.preventDefault(); tenta(p); }
      }
      // 3) link com target=_blank
      function aoLink(ev) {
        var a = ev.target.closest && ev.target.closest('a[href]');
        if (!a || pedido) return;
        var h = a.getAttribute('href') || '';
        if (!alvoNovo(a.getAttribute('target')) || /^(#|javascript:)/i.test(h)) return;
        anota('link: ' + h);
        ev.preventDefault();
        tenta({ url: a.href, reenviar: function () { origOpen.call(w, a.href, '_blank'); } });
      }
      d.addEventListener('submit', aoSubmit, true);
      d.addEventListener('click', aoLink, true);
      btn.click();
      // se nada foi pego em 6 s, desiste (a janela do BB abre normalmente)
      setTimeout(function () { if (!pedido) { anota('nada interceptado em 6s'); termina(null); } }, 6000);
      setTimeout(function () { anota('tempo esgotado'); termina(null); }, 45000);
    });
  }
  function salvarLocal(it, bytes) {
    var a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([bytes], { type: 'application/pdf' }));
    a.download = it.guia || ('Guia ' + it.titulo.replace(/\//g, '-') + '.pdf');
    document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 10000);
  }

  // ---------- começa ----------
  pegarFila().then(function (f) {
    if (!f || !f.itens || !f.itens.length) { faixa('Nenhuma guia na lista. Volte ao SharePoint, marque as PDs e clique em "▶ Emitir selecionadas".', VERMELHO); return; }
    itens = f.itens.map(function (x) { var y = {}; for (var k in x) y[k] = x[k]; y.estado = 'fila'; return y; });
    desenharLista();
    proximo();
  });
})();
