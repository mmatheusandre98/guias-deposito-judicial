// Guias de Deposito Judicial - botao da aba da CAIXA ("Preencher CAIXA")
// Roda direto na pagina novodepositojudicial.caixa.gov.br (o site e de uma pagina so, entao o script
// continua vivo entre as etapas). Pega a lista com o painel do SharePoint e, para cada PD:
// numero do processo -> "Nao sou um robo" (pessoa) -> Consultar -> Depositos Judiciais ou Recursais ->
// Garantia de Juizo -> formulario (Outros, CNPJ, telefone, vencimento +30 dias, valor, observacao) ->
// Continuar -> "Li e concordo" + Confirmar (pessoa) -> o PDF do boleto vem na resposta da CAIXA ->
// salvo com o nome da PD ("... - Guia.pdf") e enviado ao SharePoint -> proxima.
(function () {
  var VERSAO = '1.3.1';
  var SP_ORIGEM = 'https://rioprevidenciarjgovbr.sharepoint.com';
  var DEP = { cnpj: '03066219000181', tel: '21385033500' };
  if (location.hostname !== 'novodepositojudicial.caixa.gov.br') {
    alert('Use este botão na aba do Depósito Judicial da CAIXA (novodepositojudicial.caixa.gov.br) que o painel do SharePoint abriu.');
    return;
  }
  if (window.__gdjCX) { window.__gdjCX.mostrar(); return; }

  function $(id) { return document.getElementById(id); }
  function sleep(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }
  function digitos(s) { return String(s || '').replace(/\D/g, ''); }
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
  function visivel(e) { return !!(e && (e.offsetParent || e.getClientRects().length)); }
  function texto(e) { return (e && (e.innerText || e.textContent) || '').replace(/\s+/g, ' ').trim(); }
  function procFmt(p) {
    var d = digitos(p);
    if (d.length !== 20) return p;
    return d.slice(0, 7) + '-' + d.slice(7, 9) + '.' + d.slice(9, 13) + '.' + d.slice(13, 14) + '.' + d.slice(14, 16) + '.' + d.slice(16);
  }
  function vencimento() {
    var d = new Date(); d.setDate(d.getDate() + 30);
    return ('0' + d.getDate()).slice(-2) + '/' + ('0' + (d.getMonth() + 1)).slice(-2) + '/' + d.getFullYear();
  }

  // ---------- painel (canto da tela, sem cobrir o formulario) ----------
  var css = '#gdjc_box{position:fixed;right:12px;bottom:12px;width:350px;max-height:70vh;z-index:2147483000;background:#fff;border-radius:8px;box-shadow:0 6px 24px rgba(0,0,0,.35);display:flex;flex-direction:column;font:13px Segoe UI,Arial,sans-serif;color:#222;overflow:hidden}' +
    '#gdjc_head{background:#005ca9;color:#fff;padding:8px 12px;display:flex;align-items:center;gap:8px}#gdjc_head b{flex:1}' +
    '#gdjc_head button{background:#fff;color:#005ca9;border:0;border-radius:4px;padding:2px 8px;cursor:pointer}' +
    '#gdjc_faixa{padding:10px 12px;font-weight:600;color:#fff;background:#005ca9;line-height:1.35}' +
    '#gdjc_lista{flex:1;overflow:auto;max-height:30vh}#gdjc_lista div{padding:6px 12px;border-bottom:1px solid #eee}#gdjc_lista div.atual{background:#fff6e0}' +
    '#gdjc_lista small{display:block;font-weight:600}.gdjc_ok{color:#107c10}.gdjc_er{color:#a4262c}.gdjc_an{color:#8a6d00}.gdjc_fi{color:#777}' +
    '#gdjc_bts{padding:8px;display:flex;gap:6px;flex-wrap:wrap;border-top:1px solid #eee}#gdjc_bts button{padding:5px 9px;border-radius:4px;border:1px solid #005ca9;background:#fff;color:#005ca9;cursor:pointer}' +
    '#gdjc_box.min #gdjc_lista,#gdjc_box.min #gdjc_bts{display:none}' +
    '.gdjc_alvo{outline:4px solid #f39200 !important;outline-offset:3px}';
  var st = document.createElement('style'); st.textContent = css; document.head.appendChild(st);
  var box = document.createElement('div'); box.id = 'gdjc_box';
  box.innerHTML = '<div id="gdjc_head"><b>Guias CAIXA (v' + VERSAO + ')</b><button id="gdjc_min">_</button></div>' +
    '<div id="gdjc_faixa">Buscando a lista de guias no SharePoint…</div><div id="gdjc_lista"></div>' +
    '<div id="gdjc_bts"><button id="gdjc_pular">⏭ Pular esta</button><button id="gdjc_parar">■ Parar</button><button id="gdjc_sair">✖ Fechar</button></div>';
  document.body.appendChild(box);
  window.__gdjCX = { mostrar: function () { box.style.display = 'flex'; } };
  $('gdjc_min').onclick = function () { box.classList.toggle('min'); };

  var AZUL = '#005ca9', AMARELO = '#8a6d00', VERDE = '#107c10', VERMELHO = '#a4262c';
  function faixa(html, cor) { $('gdjc_faixa').innerHTML = html; $('gdjc_faixa').style.background = cor || AZUL; }
  function marcar(el) {
    if (el && el.classList.contains('gdjc_alvo')) return; // ja marcado: nao rola a tela de novo
    Array.prototype.forEach.call(document.querySelectorAll('.gdjc_alvo'), function (x) { x.classList.remove('gdjc_alvo'); });
    if (el) { el.classList.add('gdjc_alvo'); try { el.scrollIntoView({ block: 'center' }); } catch (e) {} }
  }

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
      if (window.opener) { try { window.opener.postMessage({ gdj: 'pedirFila', banco: 'CAIXA' }, SP_ORIGEM); } catch (e) {} }
      setTimeout(function () {
        if (feito) return;
        var salvo = null;
        try { salvo = JSON.parse(sessionStorage.getItem('gdjcx_fila') || 'null'); } catch (e) {}
        if (salvo && salvo.itens && confirm('Continuar a lista que estava em andamento nesta aba (' + salvo.itens.length + ' guias)?')) return ok(salvo);
        var txt = prompt('Não recebi a lista do SharePoint.\nNo painel do SharePoint, clique em "📋 Copiar lista" e cole aqui:');
        if (!txt) return ok(null);
        try { ok(JSON.parse(txt.replace(/^\s*GDJ:/, ''))); } catch (e) { alert('Texto inválido.'); ok(null); }
      }, 2500);
    });
  }

  // ---------- estado ----------
  var itens = [], atual = -1, parado = false;
  var NOMES = { fila: 'na fila', inicio: 'abrindo…', captcha: '⏳ marque "Não sou um robô"', consultando: 'consultando o processo…', natureza: 'escolhendo a natureza…', conta: '👉 escolha a conta', form: 'preenchendo…', conferir: '👉 confira, marque "Li e concordo" e Confirmar', enviado: 'gerando a guia…', gerada: '✔ guia gerada', erro: 'erro', pulado: 'pulada' };
  function guardar() { try { sessionStorage.setItem('gdjcx_fila', JSON.stringify({ gdj: 'fila', itens: itens, atual: atual })); } catch (e) {} }
  function desenharLista() {
    $('gdjc_lista').innerHTML = itens.map(function (it, i) {
      var cls = it.estado === 'gerada' ? 'gdjc_ok' : it.estado === 'erro' ? 'gdjc_er' : it.estado === 'fila' || it.estado === 'pulado' ? 'gdjc_fi' : 'gdjc_an';
      return '<div class="' + (i === atual ? 'atual' : '') + '">' + esc(it.titulo) + ' – R$ ' + esc(it.valor) +
        '<small class="' + cls + '">' + esc(it.estado === 'erro' ? it.msg : NOMES[it.estado] || it.estado) + '</small></div>';
    }).join('');
    var a = itens[atual];
    $('gdjc_pular').textContent = a && a.estado === 'gerada' ? '⏭ Próxima guia' : '⏭ Pular esta';
    guardar();
  }
  function mudar(it, estado, msg) { it.estado = estado; if (msg) it.msg = msg; desenharLista(); }
  function erro(it, msg) {
    mudar(it, 'erro', msg); avisar(it, msg, 'er'); marcar(null);
    faixa(esc(it.titulo) + ': ' + esc(msg) + '<br><small>Corrija na tela e continue, ou clique em "⏭ Pular esta".</small>', VERMELHO);
  }

  // ---------- campos do site (Angular) ----------
  function evento(el, tipo) { el.dispatchEvent(new Event(tipo, { bubbles: true })); }
  function porTexto(sel, re) {
    return Array.prototype.slice.call(document.querySelectorAll(sel)).filter(function (e) { return visivel(e) && re.test(texto(e)); });
  }
  function botao(re) { return porTexto('button, a.btn, input[type=submit]', re)[0] || null; }
  function preencher(el, v) { el.focus(); el.value = v; evento(el, 'input'); evento(el, 'change'); }
  function teclar(el, ch) {
    ['keydown', 'keypress', 'keyup'].forEach(function (t) {
      var ev = new KeyboardEvent(t, { key: ch, bubbles: true, cancelable: true }), c = ch === 'Backspace' ? 8 : ch.charCodeAt(0);
      ['keyCode', 'which', 'charCode'].forEach(function (p) { Object.defineProperty(ev, p, { get: function () { return c; } }); });
      el.dispatchEvent(ev);
    });
  }
  // o campo de valor usa uma mascara de moeda que so aceita teclas
  async function digitarValor(el, valor) {
    el.focus();
    for (var i = 0; i < 15; i++) teclar(el, 'Backspace');
    if (el.value) { el.value = ''; evento(el, 'input'); }
    digitos(valor).split('').forEach(function (ch) { teclar(el, ch); });
    el.dispatchEvent(new FocusEvent('blur'));
    await sleep(150);
  }
  // o CNPJ so "pega" se entrar no campo, digitar e sair (ai a CAIXA busca o nome)
  async function preencherCnpj() {
    var e = $('in-cpf'); if (!e) return false;
    e.dispatchEvent(new FocusEvent('focus')); e.dispatchEvent(new FocusEvent('focusin', { bubbles: true }));
    await sleep(150);
    e.value = DEP.cnpj; evento(e, 'input');
    await sleep(150);
    e.dispatchEvent(new FocusEvent('blur')); e.dispatchEvent(new FocusEvent('focusout', { bubbles: true }));
    for (var i = 0; i < 30; i++) { await sleep(300); if (cnpjOk()) return true; }
    var b = $('btnSubmitDepositante'); if (b) { b.click(); for (var j = 0; j < 20; j++) { await sleep(300); if (cnpjOk()) return true; } }
    return cnpjOk();
  }
  function cnpjOk() {
    var e = $('in-cpf');
    return !!(e && e.value && /0001-81$/.test(e.value) && !e.classList.contains('ng-invalid') && /FUND/i.test(texto(document.body)));
  }

  // ---------- captura do PDF: a resposta da CAIXA traz o boleto em base64 ----------
  var XO = XMLHttpRequest.prototype.open, XS = XMLHttpRequest.prototype.send;
  XMLHttpRequest.prototype.open = function (m, u) { this.__gdjUrl = String(u || ''); return XO.apply(this, arguments); };
  XMLHttpRequest.prototype.send = function () {
    var x = this;
    if (/interno\/deposito\/id/.test(x.__gdjUrl)) {
      if (itens[atual]) itens[atual].postEnviado = true; // o pedido de gerar a guia saiu
      x.addEventListener('loadend', function () { respostaDeposito(x); });
    }
    return XS.apply(this, arguments);
  };
  function respostaDeposito(x) {
    var it = itens[atual]; if (!it) return;
    if (x.status === 403 || x.status === 401) {
      // sessao vencida: a CAIXA recusou e NAO gerou a guia; ela mesma vai recarregar a pagina
      it.estado = 'fila'; it.postEnviado = false; it.msg = '';
      try { guardar(); } catch (e) {}
      avisar(it, 'A sessão da CAIXA venceu no Confirmar – nada foi gerado; clique de novo em "▶ Preencher CAIXA"', 'er');
      faixa('A sessão da CAIXA venceu antes do Confirmar. <b>Nada foi gerado.</b> A página vai recarregar: clique de novo em "▶ Preencher CAIXA" para refazer esta guia.', VERMELHO);
      return;
    }
    var j = null;
    try { j = typeof x.response === 'object' && x.response ? x.response : JSON.parse(x.responseText); } catch (e) {}
    var ret = j && j.retorno;
    if (!j || x.status !== 200 || (!j.id && !j.boleto) || (ret && ret.nuRetorno != null && Number(ret.nuRetorno) !== 1)) {
      var msg = j && ((ret && (ret.deDetalheMensagem || ret.deMensagem)) || j.deMensagem || j.message || j.mensagem) || ('a CAIXA respondeu ' + x.status);
      return erro(it, 'A CAIXA não gerou a guia: ' + String(msg).slice(0, 200));
    }
    var b64 = j.boleto || j.guiaDepositoJudicial || '';
    it.idDeposito = j.id || '';
    if (!b64) {
      mudar(it, 'gerada'); avisar(it, 'Guia criada na CAIXA (ID ' + it.idDeposito + ') – baixe em "Ver boleto bancário" e suba pelo 📎', 'an', { gerada: true });
      faixa('Guia criada (ID ' + esc(it.idDeposito) + '), mas o PDF não veio. Clique em "Ver boleto bancário", baixe, e depois "⏭ Próxima guia".', VERDE);
      return;
    }
    var bin = atob(b64), u8 = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
    mudar(it, 'gerada');
    salvarLocal(it, u8);
    try { window.opener.postMessage({ gdj: 'pdf', k: it.k, bytes: u8.buffer.slice(0) }, SP_ORIGEM); } catch (e) {}
    avisar(it, 'Guia criada na CAIXA (ID ' + it.idDeposito + ') – enviando ao SharePoint…', 'an', { gerada: true });
    faixa('✔ Guia baixada como "' + esc(it.guia) + '" e enviada ao SharePoint. Indo para a próxima…', VERDE);
    setTimeout(function () { if (itens[atual] === it) proximo(); }, 3500);
  }
  function salvarLocal(it, u8) {
    var a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([u8], { type: 'application/pdf' }));
    a.download = it.guia || ('Guia ' + it.titulo.replace(/\//g, '-') + '.pdf');
    document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 10000);
  }

  // ---------- passo a passo ----------
  var ocupado = false;
  async function passo() {
    if (parado || ocupado) return;
    var it = itens[atual];
    if (!it || ['gerada', 'pulado'].indexOf(it.estado) >= 0) return;
    ocupado = true;
    try { await passoDe(it); } catch (e) { erro(it, 'Erro no script: ' + e.message); }
    ocupado = false;
  }
  async function passoDe(it) {
    // 1) tela inicial: numero do processo + "Nao sou um robo"
    var inProc = $('in-processo');
    if (inProc && visivel(inProc)) {
      if (it.estado === 'erro') return;
      if (digitos(inProc.value) !== digitos(it.proc)) { preencher(inProc, procFmt(it.proc)); inProc.blur(); }
      var robo = document.querySelector('input[type=checkbox][formcontrolname="challenge"], input[type=checkbox][name="challenge"], #challenge');
      var consultar = botao(/Consultar Processo/i);
      if (robo && !robo.checked) {
        if (it.estado !== 'captcha') { mudar(it, 'captcha'); avisar(it, 'Aguardando "Não sou um robô" na CAIXA'); }
        marcar(robo.parentElement || robo);
        faixa(esc(it.titulo) + ' – R$ ' + esc(it.valor) + '<br>Marque <u>"Não sou um robô"</u> (contornado em laranja). O script clica em Consultar.', AMARELO);
        return;
      }
      if (consultar && !consultar.disabled && it.estado !== 'consultando') {
        mudar(it, 'consultando'); marcar(null); faixa('Consultando o processo ' + esc(procFmt(it.proc)) + '…');
        it.consultouEm = Date.now();
        consultar.click();
      }
      return;
    }
    // 2) natureza: Depositos Judiciais ou Recursais / finalidade: Garantia de Juizo
    var modalGar = botao(/^Garantia de Ju[íi]zo$/i);
    if (modalGar) { mudar(it, 'natureza'); modalGar.click(); await sleep(800); return; }
    if (/Qual a natureza do dep[óo]sito/i.test(texto(document.body))) {
      var nat = porTexto('h1,h2,h3,h4,h5,a,button,div.card,div[role=button]', /^Dep[óo]sitos Judiciais ou Recursais$/i)[0];
      if (nat && it.estado !== 'natureza') { mudar(it, 'natureza'); faixa('Escolhendo "Depósitos Judiciais ou Recursais"…'); nat.click(); await sleep(1000); return; }
      if (!nat) faixa('Escolha a natureza do depósito na tela (Depósitos Judiciais ou Recursais).', AMARELO);
      return;
    }
    // 3) mais de uma conta para o processo: a pessoa escolhe
    if (/localizad[ao]s? as seguintes contas/i.test(texto(document.body)) && !$('selectDepositante')) {
      if (it.estado !== 'conta') { mudar(it, 'conta'); avisar(it, 'Escolha a conta judicial na CAIXA'); }
      faixa('O processo tem mais de uma conta. Escolha a conta usada nas guias anteriores' +
        (it.conta ? ': <b>' + esc(it.conta.ag + '.' + it.conta.op + '.' + it.conta.nu + '-' + it.conta.dv) + '</b>' : '') +
        (it.doc ? ' (n.º do documento da guia mãe: ' + esc(it.doc) + ')' : '') + ' e continue.', AMARELO);
      return;
    }
    // 4) confirmacao: "Li e concordo" + Confirmar (pessoa)
    var lido = $('lido-concordado');
    if (lido && visivel(lido)) {
      if (!cnpjOk()) { faixa('Completando o CNPJ do depositante…'); await preencherCnpj(); }
      var conf = botao(/^Confirmar$/i);
      if (it.estado !== 'conferir' && it.estado !== 'enviado') {
        mudar(it, 'conferir'); avisar(it, '👉 Confira e confirme na CAIXA');
        if (conf) conf.addEventListener('click', function () { if (it.estado === 'conferir') { mudar(it, 'enviado'); faixa('Gerando a guia na CAIXA…'); } });
      }
      if (it.estado === 'conferir') {
        marcar(lido.checked ? conf : (lido.parentElement || lido));
        faixa(esc(it.titulo) + ' – R$ ' + esc(it.valor) + '<br>Confira os dados, marque <u>"Li e concordo"</u> e clique em <u>CONFIRMAR</u>.', VERDE);
      }
      return;
    }
    // 5) formulario do deposito (so em deposito em continuacao: nunca abre conta nova)
    var selDep = $('selectDepositante');
    if (selDep && visivel(selDep)) {
      if (it.estado === 'form' || it.estado === 'erro' || it.estado === 'conferir' || it.estado === 'enviado') return;
      var corpo = texto(document.body);
      if (!/continuacao/i.test(location.pathname)) return erro(it, 'A CAIXA não achou conta judicial deste processo (a tela é de primeiro depósito, que abriria conta nova). Nada foi preenchido.');
      if (digitos(corpo).indexOf(digitos(it.proc)) < 0) return erro(it, 'O processo da tela não é o ' + it.proc + '. Nada foi preenchido.');
      mudar(it, 'form'); faixa('Preenchendo os dados da guia…'); marcar(null);
      var conta = (/Ag[êe]ncia\s+(\d+)\s+Op\.?\s*(\d+)\s+Conta\s+(\d+)-(\d)/i.exec(corpo) || null);
      var contaTela = conta ? conta[0] : '';
      var divergente = false;
      if (conta && it.conta) {
        divergente = Number(conta[1]) !== Number(it.conta.ag) || Number(conta[3]) !== Number(it.conta.nu) || conta[4] !== String(it.conta.dv);
      }
      if (selDep.value !== 'Outros') { selDep.value = 'Outros'; evento(selDep, 'change'); await sleep(700); }
      var tel = $('in-telefone'), venc = $('in-vencimento'), val = $('in-valor'), obs = $('in-observacao');
      if (!tel || !venc || !val) return erro(it, 'Não achei os campos do formulário da CAIXA.');
      preencher(tel, DEP.tel);
      preencher(venc, vencimento()); venc.blur();
      await digitarValor(val, it.valor);
      if (obs) preencher(obs, it.obs);
      await sleep(300);
      if (!(await preencherCnpj())) return erro(it, 'A CAIXA não aceitou o CNPJ do depositante. Preencha 03.066.219/0001-81 e clique na lupa.');
      await sleep(500);
      // confere o que ficou nos campos antes de seguir
      if (digitos(val.value) !== digitos(it.valor)) return erro(it, 'O valor ficou ' + val.value + ' em vez de ' + it.valor + '. Corrija o valor e clique em Continuar.');
      if (digitos(tel.value) !== DEP.tel) return erro(it, 'O telefone não ficou certo. Corrija para (21) 3850-33500 e clique em Continuar.');
      var cont = botao(/^Continuar$/i);
      if (!cont || cont.disabled) {
        var ruins = Array.prototype.slice.call(document.querySelectorAll('.ng-invalid[id]')).filter(visivel).map(function (e) { return e.id.replace('in-', ''); });
        return erro(it, 'Faltou algum dado no formulário' + (ruins.length ? ' (' + ruins.join(', ') + ')' : '') + '.');
      }
      if (divergente) {
        // conta diferente da ultima guia do processo: preenche, mas nao segue sozinho
        marcar(cont);
        avisar(it, 'Conta da CAIXA diferente da última guia – confira', 'er');
        faixa('Atenção: a CAIXA mostra ' + esc(contaTela) + ', mas a última guia deste processo foi na conta ' + esc(it.conta.ag + '.' + it.conta.op + '.' + it.conta.nu + '-' + it.conta.dv) +
          '.<br>Confira. Se estiver certo, clique em Continuar na tela; senão, "⏭ Pular esta".', VERMELHO);
        return;
      }
      faixa('Dados preenchidos (' + esc(contaTela || 'conta do processo') + '). Indo para a confirmação…');
      cont.click();
      await sleep(1500);
      return;
    }
    // 6) pagina do boleto sem o PDF capturado (ex.: confirmou antes de abrir o script)
    if (/Seu ID de Dep[óo]sito foi gerado/i.test(texto(document.body)) && it.estado !== 'gerada') {
      if (it.estado === 'enviado') return; // a resposta ainda esta chegando
      faixa('Esta guia já foi gerada. Clique em "Ver boleto bancário", baixe e depois em "⏭ Próxima guia".', AMARELO);
      return;
    }
    // 7) a CAIXA jogou para a pagina inicial (sessao vencida): recomeca esta guia
    var foraDoFluxo = !/^\/judicial/.test(location.pathname);
    if (foraDoFluxo && it.estado !== 'fila' && it.estado !== 'erro') {
      if (!it.casaDesde) { it.casaDesde = Date.now(); return; }
      if (Date.now() - it.casaDesde < 2500) return;
      it.casaDesde = 0;
      if (it.postEnviado) {
        return erro(it, 'A CAIXA voltou para a página inicial depois do Confirmar, sem mostrar a guia. Antes de emitir de novo, confira em "Guias e Comprovantes" se a guia deste processo saiu; depois clique em "⏭ Pular esta".');
      }
      it.voltas = (it.voltas || 0) + 1;
      if (it.voltas > 3) return erro(it, 'A CAIXA voltou para a página inicial várias vezes. Feche a aba, abra de novo pelo SharePoint e tente outra vez.');
      mudar(it, 'inicio'); avisar(it, 'A CAIXA voltou para o início (sessão vencida) – recomeçando');
      faixa('A CAIXA voltou para a página inicial (a sessão dela venceu). Nada foi gerado nesta guia. Recomeçando: marque "Não sou um robô" de novo.', AMARELO);
      irParaInicio();
      return;
    }
    it.casaDesde = 0;
    // consulta sem resposta: provavelmente erro do processo na tela
    if (it.estado === 'consultando' && Date.now() - (it.consultouEm || 0) > 15000) {
      var msgErro = texto(document.querySelector('.modal.show, .alert, .toast, .msg-erro'));
      if (location.pathname === '/judicial') return erro(it, 'A consulta do processo não avançou' + (msgErro ? ': ' + msgErro.slice(0, 160) : '.'));
      faixa('Siga na tela da CAIXA até o formulário do depósito (conta, depositante, valor). O script preenche quando ele aparecer.', AMARELO);
    }
  }

  // ---------- navegacao entre guias ----------
  // A sessao do "Nao sou um robo" da CAIXA vence depois de alguns minutos e, se vencer na hora do
  // Confirmar, o site da CAIXA da "Sessao expirada" e volta para o inicio. Por isso cada guia comeca
  // com uma sessao nova (a pessoa marca "Nao sou um robo" em toda guia, como no BB).
  function irPara(caminho) {
    try { history.pushState(null, '', caminho); window.dispatchEvent(new PopStateEvent('popstate', { state: null })); } catch (e) { location.href = caminho; }
  }
  function irParaInicio() {
    try { sessionStorage.removeItem('sessionid'); sessionStorage.removeItem('challenge'); } catch (e) {}
    if (location.pathname === '/judicial') { irPara('/deposito'); setTimeout(function () { irPara('/judicial'); }, 600); }
    else irPara('/judicial');
  }
  function proximo() {
    var a = itens[atual];
    if (a && ['gerada', 'erro', 'pulado'].indexOf(a.estado) < 0) { mudar(a, 'pulado'); avisar(a, 'Pulada', 'fi'); }
    atual++;
    while (itens[atual] && itens[atual].estado === 'gerada') atual++;
    marcar(null);
    if (atual >= itens.length) {
      desenharLista();
      var n = itens.filter(function (x) { return x.estado === 'gerada'; }).length;
      faixa('Pronto: ' + n + ' guia(s) gerada(s) na CAIXA. Confira no painel do SharePoint.', VERDE);
      try { sessionStorage.removeItem('gdjcx_fila'); } catch (e) {}
      return;
    }
    var it = itens[atual];
    mudar(it, 'inicio'); avisar(it, 'Abrindo na CAIXA…');
    faixa('Abrindo: ' + esc(it.titulo) + '…');
    irParaInicio();
  }
  $('gdjc_pular').onclick = function () { parado = false; proximo(); };
  $('gdjc_parar').onclick = function () { parado = !parado; this.textContent = parado ? '▶ Continuar' : '■ Parar'; faixa(parado ? 'Parado. Clique em "▶ Continuar" para seguir.' : 'Continuando…', parado ? AMARELO : AZUL); };
  $('gdjc_sair').onclick = function () { parado = true; box.style.display = 'none'; };

  (async function () {
    var f = await pegarFila();
    if (!f || !f.itens || !f.itens.length) { faixa('Nenhuma guia da CAIXA para emitir.', VERMELHO); return; }
    // junta com o que ja foi feito nesta aba (ex.: depois de um F5 a lista do SharePoint vem inteira de novo)
    var feito = {};
    try { (JSON.parse(sessionStorage.getItem('gdjcx_fila') || 'null') || { itens: [] }).itens.forEach(function (x) { if (x.k && ['gerada', 'enviado'].indexOf(x.estado) >= 0) feito[x.k] = x; }); } catch (e) {}
    f.itens.forEach(function (x) { var y = feito[x.k]; if (y && !x.estado) { x.estado = y.estado; x.idDeposito = y.idDeposito; } });
    itens = f.itens.map(function (x) {
      // guia que ficou "gerando" quando a pagina caiu: pode ter saido na CAIXA; nao refaz sozinho
      if (x.estado === 'enviado') { x.estado = 'pulado'; x.msg = ''; x.conferir = true; }
      else if (['gerada', 'pulado'].indexOf(x.estado) < 0) x.estado = 'fila';
      return x;
    });
    var duvida = itens.filter(function (x) { return x.conferir; });
    if (duvida.length) alert('Atenção: ' + duvida.map(function (x) { return x.titulo; }).join(', ') + '\n\nficou "gerando a guia" quando a página da CAIXA caiu. Pulei para não gerar guia repetida.\nConfira em "Guias e Comprovantes" da CAIXA se ela saiu; se não saiu, emita de novo pelo SharePoint.');
    atual = -1;
    desenharLista();
    proximo();
    setInterval(passo, 700);
  })();
})();
