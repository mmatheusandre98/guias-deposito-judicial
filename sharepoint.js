// Guias de Deposito Judicial - botao do SharePoint ("Guia"), para guias do BB e da CAIXA
// 1. Acha as PDs sem guia (pasta base, padrao RP PENSAO) e le o ID / tipo de justica na guia mae.
// 2. Abre a aba do BB; o botao "Preencher BB" (na aba do BB) pede a fila para este painel.
// 3. Recebe o andamento e, se der, o PDF da guia; tambem sobe as guias baixadas, com o nome certo.
// Nunca sobrescreve arquivo no SharePoint.
(function () {
  var HOST = 'rioprevidenciarjgovbr.sharepoint.com';
  var BB_ORIGEM = 'https://www63.bb.com.br';
  var BB_INICIO = BB_ORIGEM + '/portalbb/djo/id/IdDeposito,802,0,0,2,0,1.bbx';
  var CX_ORIGEM = 'https://novodepositojudicial.caixa.gov.br';
  var CX_INICIO = CX_ORIGEM + '/judicial';
  var SITE = '/sites/RPPag';
  var BASE_PADRAO = SITE + '/Shared Documents/Jurídico/Relatório 821/Controle/Por Processo Judicial/RP PENSÃO';
  var VERSAO = '2.9.0';
  if (location.hostname !== HOST) {
    alert('Abra o SharePoint RP Pag (' + HOST + '), com seu login, e clique no botão de novo.');
    return;
  }
  if (window.__gdjSP) { window.__gdjSP.abrir(); return; }

  // ---------- utilidades ----------
  function $(id) { return document.getElementById(id); }
  function sleep(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }
  function digitos(s) { return String(s || '').replace(/\D/g, ''); }
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
  function lerLS(k, d) { try { var v = localStorage.getItem(k); return v ? JSON.parse(v) : d; } catch (e) { return d; } }
  function gravarLS(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} }
  function cfg() {
    var c = lerLS('gdj_cfg', {}) || {};
    return { base: c.base || BASE_PADRAO, acento: c.acento === true, enviar: c.enviar !== false };
  }
  function ehPdf(u8) { return u8 && u8.length > 4 && String.fromCharCode(u8[0], u8[1], u8[2], u8[3], u8[4]) === '%PDF-'; }
  function encPath(s) { return String(s).replace(/'/g, "''").replace(/%/g, '%25').replace(/#/g, '%23').replace(/\?/g, '%3F'); }

  // Texto de PDFs simples (como as guias do BB): descompacta os conteudos e junta os textos (...)
  function a85(s) {
    s = s.replace(/\s/g, '').replace(/^<~/, '').replace(/~>[\s\S]*$/, '');
    var r = [], g = [], n;
    for (var i = 0; i < s.length; i++) {
      if (s[i] === 'z' && !g.length) { r.push(0, 0, 0, 0); continue; }
      g.push(s.charCodeAt(i) - 33);
      if (g.length === 5) { n = (((g[0] * 85 + g[1]) * 85 + g[2]) * 85 + g[3]) * 85 + g[4]; r.push(n >>> 24 & 255, n >>> 16 & 255, n >>> 8 & 255, n & 255); g = []; }
    }
    if (g.length) { var k = g.length; while (g.length < 5) g.push(84); n = (((g[0] * 85 + g[1]) * 85 + g[2]) * 85 + g[3]) * 85 + g[4]; r.push.apply(r, [n >>> 24 & 255, n >>> 16 & 255, n >>> 8 & 255, n & 255].slice(0, k - 1)); }
    return new Uint8Array(r);
  }
  function u8str(u8) { var s = ''; for (var i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000)); return s; }
  // descompacta com o descompactador do proprio navegador (aproveita o que sair mesmo se o fim vier com sobra)
  async function inflar(u8) {
    var ds = new DecompressionStream('deflate'), w = ds.writable.getWriter(), r = ds.readable.getReader(), partes = [], tam = 0;
    w.write(u8).catch(function () {}); w.close().catch(function () {});
    function lerComPrazo() { return Promise.race([r.read(), sleep(5000).then(function () { throw new Error('prazo'); })]); }
    try { while (true) { var x = await lerComPrazo(); if (x.done) break; partes.push(x.value); tam += x.value.length; } } catch (e) { try { r.cancel(); } catch (e2) {} }
    var out = new Uint8Array(tam), p = 0;
    partes.forEach(function (c) { out.set(c, p); p += c.length; });
    return out;
  }
  async function textoPdf(u8) {
    var bin = u8str(u8), out = [], pos = 0;
    while (true) {
      var s = bin.indexOf('stream', pos); if (s < 0) break;
      if (bin.slice(s - 3, s) === 'end') { pos = s + 6; continue; }
      var ini = s + 6; if (bin[ini] === '\r') ini++; if (bin[ini] === '\n') ini++;
      var fim = bin.indexOf('endstream', ini); if (fim < 0) break;
      var dic = bin.slice(Math.max(0, bin.lastIndexOf('obj', s)), s);
      pos = fim + 9;
      if (/\/Subtype\s*\/Image|\/FontFile|\/Length1/.test(dic)) continue;
      var dados = u8.subarray(ini, fim), txt;
      if (/ASCII85Decode/.test(dic)) dados = a85(bin.slice(ini, fim));
      txt = /FlateDecode/.test(dic) ? u8str(await inflar(dados)) : u8str(dados);
      var re = /\((?:\\[\s\S]|[^\\)])*\)/g, m, linha = [];
      while ((m = re.exec(txt))) {
        linha.push(m[0].slice(1, -1).replace(/\\([0-7]{1,3}|[\s\S])/g, function (x, c) {
          if (/^[0-7]/.test(c)) return String.fromCharCode(parseInt(c, 8));
          return { n: '\n', r: '\r', t: '\t', b: '\b', f: '\f' }[c] || c;
        }));
      }
      out.push(linha.join(' '));
    }
    return out.join('\n');
  }

  // ---------- REST do SharePoint (usa o login que ja esta aberto) ----------
  var H = { Accept: 'application/json;odata=nometadata' };
  async function api(url) {
    for (var t = 0; t < 7; t++) {
      var r = await fetch(SITE + '/_api/' + url, { headers: H, credentials: 'include' });
      if (r.ok) return r.json();
      // SharePoint ocupado/limitando (comum em buscas grandes): espera (o tempo que ele pedir) e tenta de novo
      if ([406, 429, 500, 502, 503, 504].indexOf(r.status) >= 0) {
        var ra = parseInt(r.headers.get('Retry-After') || '0', 10);
        await sleep(ra > 0 ? Math.min(ra, 60) * 1000 : [2, 4, 8, 12, 16, 20, 20][t] * 1000 + Math.random() * 1000);
        continue;
      }
      throw new Error('SharePoint respondeu ' + r.status);
    }
    throw new Error('SharePoint ocupado, tente de novo');
  }
  async function filhos(id) {
    var j = await api("web/GetFolderById('" + id + "')?$expand=Folders,Files&$select=Folders/Name,Folders/UniqueId,Folders/ServerRelativeUrl,Files/Name,Files/UniqueId");
    return { pastas: j.Folders || [], arqs: j.Files || [] };
  }
  async function arquivosDe(id) { return (await api("web/GetFolderById('" + id + "')/Files?$select=Name,UniqueId&$top=5000")).value; }
  async function baixarArquivo(id) {
    var r = await fetch(SITE + "/_api/web/GetFileById('" + id + "')/$value", { credentials: 'include' });
    if (!r.ok) throw new Error('download ' + r.status);
    return new Uint8Array(await r.arrayBuffer());
  }
  async function subir(pastaId, nome, bytes) {
    var rd = await fetch(SITE + '/_api/contextinfo', { method: 'POST', headers: H, credentials: 'include' });
    var dig = (await rd.json()).FormDigestValue;
    var url = SITE + "/_api/web/GetFolderById('" + pastaId + "')/Files/AddUsingPath(decodedurl='" + encodeURIComponent(nome.replace(/'/g, "''")) + "',overwrite=false)";
    var r = await fetch(url, { method: 'POST', headers: { Accept: H.Accept, 'X-RequestDigest': dig }, body: bytes, credentials: 'include' });
    if (!r.ok) {
      var t = await r.text();
      if (/exist|já existe/i.test(t)) throw new Error('já existe um arquivo "' + nome + '" na pasta (nada foi substituído)');
      throw new Error('upload ' + r.status);
    }
    var j = await r.json().catch(function () { return {}; });
    return j.ServerRelativeUrl || '';
  }
  // links para abrir no SharePoint
  function linkPasta(p) {
    if (!p) return '';
    var lib = p.split('/').slice(0, 4).join('/');
    return location.origin + lib + '/Forms/AllItems.aspx?id=' + encodeURIComponent(p);
  }
  function linkArquivo(p) { return p ? location.origin + p.split('/').map(encodeURIComponent).join('/') + '?web=1' : ''; }
  // envia a guia para a pasta do ano da PD e guarda o registro com os links
  var enviadas = [];
  async function salvarGuia(l, u8) {
    var arq = await subir(l.anoId, l.guia, u8);
    var pasta = arq ? arq.slice(0, arq.lastIndexOf('/')) : l.anoUrl;
    l.sel = false; l.gerada = true; l.arqUrl = arq || ''; l.pastaUrl = pasta;
    enviadas.push({ titulo: l.titulo, proc: l.proc, comp: l.comp.mm + '/' + l.comp.aaaa, valor: l.valor, nome: l.guia, pasta: pasta, arq: arq });
    status(l, '✔ Guia salva no SharePoint', 'ok');
    atualizaEnviadas();
  }
  function atualizaEnviadas() {
    var b = $('gdj_verEnv'); if (!b) return;
    b.style.display = enviadas.length ? '' : 'none';
    b.textContent = '📑 Guias enviadas (' + enviadas.length + ')';
  }
  function mostrarEnviadas() {
    if (!enviadas.length) return;
    var h = '<h4><span>📑 Guias enviadas ao SharePoint nesta sessão</span></h4><table id="gdj_env"><tr><th>Processo</th><th>Comp.</th><th>Valor</th><th>Guia criada</th><th>Pasta</th></tr>';
    enviadas.forEach(function (e) {
      h += '<tr><td><b>' + esc(e.titulo) + '</b><br><small>' + esc(e.proc) + '</small></td><td>' + e.comp + '</td><td style="white-space:nowrap">R$ ' + esc(e.valor) + '</td>' +
        '<td>' + (e.arq ? '<a href="' + esc(linkArquivo(e.arq)) + '" target="_blank">📄 ' + esc(e.nome) + '</a>' : esc(e.nome)) + '</td>' +
        '<td>' + (e.pasta ? '<a href="' + esc(linkPasta(e.pasta)) + '" target="_blank">📂 ' + esc(e.pasta.split('/').slice(-2).join(' / ')) + '</a>' : '') + '</td></tr>';
    });
    h += '</table><p style="margin:6px 0 0"><button class="gdj_btn sec" id="gdj_copEnv">📋 Copiar lista com os links</button> <button class="gdj_btn sec" id="gdj_fecEnv">Fechar</button></p>';
    $('gdj_envBox').innerHTML = '<div class="gdj_caixa">' + h + '</div>';
    $('gdj_fecEnv').onclick = function () { $('gdj_envBox').innerHTML = ''; };
    $('gdj_copEnv').onclick = function () {
      var txt = enviadas.map(function (e) { return e.titulo + ' – ' + e.proc + ' – ' + e.comp + ' – R$ ' + e.valor + '\nGuia: ' + linkArquivo(e.arq) + '\nPasta: ' + linkPasta(e.pasta); }).join('\n\n');
      var bt = this;
      try { navigator.clipboard.writeText(txt).then(function () { bt.textContent = '✔ Copiado'; }, function () { prompt('Copie:', txt); }); } catch (e) { prompt('Copie:', txt); }
    };
    $('gdj_body').scrollTop = 0;
  }
  function emParalelo(fila, n, tarefa) {
    return new Promise(function (resolve, reject) {
      var ativos = 0, falhou = false;
      function puxa() {
        if (falhou) return;
        if (!fila.length && !ativos) return resolve();
        while (fila.length && ativos < n) {
          ativos++;
          (function (item) {
            Promise.resolve().then(function () { return tarefa(item); }).then(function () { ativos--; puxa(); }, function (e) { falhou = true; reject(e); });
          })(fila.shift());
        }
      }
      puxa();
    });
  }

  // ---------- leitura dos nomes ----------
  var RE_PROC = /(\d{7})\s*[-.]\s*(\d{2})\.(\d{4})[.\-](\d)\.(\d{1,2})\.(\d{4})/;
  function cauda(nome) {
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
  // Plano B quando o texto do PDF nao da para ler: pergunta a busca do proprio SharePoint
  // (ela le o PDF por dentro) se a guia tem o codigo da CAIXA (104-0)
  async function maeEhCaixaPelaBusca(fileId) {
    try {
      var f = await api("web/GetFileById('" + fileId + "')?$select=Name,ServerRelativeUrl");
      // busca pelo nome (o endereco inteiro deixaria a URL comprida demais) e confere o caminho
      var q = "'\"104-0\" filename:\"" + f.Name.replace(/\.pdf$/i, '').replace(/["']/g, ' ').slice(0, 120) + "\"'";
      var j = await api("search/query?querytext=" + encodeURIComponent(q) + "&rowlimit=20&selectproperties='Path'");
      var rows = ((((j.PrimaryQueryResult || {}).RelevantResults || {}).Table || {}).Rows || []);
      return rows.some(function (r) {
        var c = (r.Cells || []).filter(function (x) { return x.Key === 'Path'; })[0];
        try { return c && decodeURIComponent(c.Value).slice(-f.ServerRelativeUrl.length) === f.ServerRelativeUrl; } catch (e) { return false; }
      });
    } catch (e) { return false; }
  }
  async function lerMae(fileId) {
    var cache = lerLS('gdj_ids3', {}) || {};
    if (cache[fileId] && (cache[fileId].id || cache[fileId].caixa)) return cache[fileId];
    var txt = await textoPdf(await baixarArquivo(fileId));
    var m = /\bID(?:\s*Nr\.?)?\s*:?\s*(\d{15,19})\b/i.exec(txt);
    // guia da CAIXA tambem tem "ID" (para TED), entao o banco vem antes do ID
    var bb = /\b001-9\b|BANCO DO BRASIL/i.test(txt);
    var caixa = /\b104-0\b|CAIXA ECON/i.test(txt) && !(bb && m);
    if (!m && !caixa && !bb) caixa = await maeEhCaixaPelaBusca(fileId);
    var tipo = /TRIBUNAL REGIONAL DO TRABALHO|TRT\s+\d|JUSTI[ÇC]A DO TRABALHO|VARA DO TRABALHO/i.test(txt) ? 'T'
      : /JUSTI[ÇC]A FEDERAL|TRIBUNAL REGIONAL FEDERAL|\bTRF\b|SE[ÇC][ÃA]O JUDICI[ÁA]RIA/i.test(txt) ? 'F'
      : /TRIBUNAL DE JUSTI[ÇC]A|JUSTI[ÇC]A DO ESTADO/i.test(txt) ? 'E' : '';
    var res = { id: m && !caixa ? m[1] : '', tipo: tipo, caixa: caixa };
    if (res.id || res.caixa) { cache[fileId] = res; gravarLS('gdj_ids3', cache); }
    return res;
  }

  // ---------- painel ----------
  var linhas = [], fila = null, filaCX = null, preparando = false;
  var css = '#gdj_ov{position:fixed;inset:0;z-index:2147483000;background:rgba(0,0,0,.45);display:flex;align-items:center;justify-content:center;font:13px Segoe UI,Arial,sans-serif;color:#222}' +
    '#gdj_box{background:#fff;border-radius:10px;width:1180px;max-width:97vw;height:92vh;display:flex;flex-direction:column;box-shadow:0 8px 30px rgba(0,0,0,.4);overflow:hidden}' +
    '#gdj_head{padding:10px 16px;background:#0b5cad;color:#fff;display:flex;align-items:center;gap:10px}#gdj_head b{flex:1;font-size:15px}#gdj_head small{opacity:.8;font-weight:400}' +
    '#gdj_head button{background:#fff;color:#0b5cad;border:0;border-radius:4px;padding:4px 10px;cursor:pointer}' +
    '#gdj_cfg{display:none;padding:10px 16px;background:#f8fafc;border-bottom:1px solid #e3e8ef;line-height:2}#gdj_cfg input[type=text]{width:100%;padding:4px;border:1px solid #bbb;border-radius:4px}' +
    '.gdj_sec{padding:8px 16px;border-bottom:1px solid #eef1f5;display:flex;gap:8px;align-items:center;flex-wrap:wrap}' +
    '.gdj_sec .rot{font-size:11px;font-weight:700;color:#6b7a8c;text-transform:uppercase;letter-spacing:.04em;min-width:62px}' +
    '.gdj_sec select,.gdj_sec input[type=text]{padding:5px 6px;border:1px solid #c5ced9;border-radius:4px;background:#fff}' +
    '.gdj_sep{width:1px;align-self:stretch;background:#e3e8ef;margin:0 4px}' +
    '#gdj_resumo{display:flex;gap:6px;flex-wrap:wrap;flex:1}.gdj_chip{padding:3px 9px;border-radius:12px;background:#f0f3f7;color:#3d4a5c;font-size:12px;white-space:nowrap;border:1px solid transparent}' +
    '#gdj_resumo .gdj_chip{cursor:pointer}#gdj_resumo .gdj_chip:hover{border-color:#0b5cad}#gdj_resumo .gdj_chip.ativo{border-color:#0b5cad;box-shadow:0 0 0 2px #0b5cad inset;font-weight:700}' +
    '.gdj_chip b{font-weight:700}.gdj_chip.ok{background:#e6f4e6;color:#0e5c0e}.gdj_chip.an{background:#fff4d6;color:#7a5c00}.gdj_chip.er{background:#fde7e9;color:#8e1f27}.gdj_chip.bb{background:#fff7cc;color:#5c4a00}.gdj_chip.cx{background:#e3f0fb;color:#00477f}' +
    '#gdj_body{flex:1;overflow:auto;padding:0 16px 10px}' +
    '#gdj_tab{width:100%;border-collapse:collapse}#gdj_tab th{position:sticky;top:0;background:#f4f7fb;text-align:left;padding:7px 6px;border-bottom:1px solid #d9e3ef;z-index:1;font-size:12px;color:#3d4a5c}' +
    '#gdj_tab td{border-bottom:1px solid #eef1f5;padding:6px;vertical-align:middle}#gdj_tab tr.off td{color:#999}' +
    '#gdj_tab tr.g-feita td{background:#f5fbf5}#gdj_tab tr.g-andamento td{background:#fffcf0}#gdj_tab tr.g-erro td{background:#fff7f7}#gdj_tab tr.g-semmae td{background:#fafafa}' +
    '#gdj_tab select{padding:2px;border:1px solid #c5ced9;border-radius:3px;font-size:12px}' +
    '#gdj_tab input.id{width:150px;font:12px Consolas,monospace;padding:3px;border:1px solid #ccc;border-radius:3px}' +
    '.gdj_bk{display:inline-block;padding:1px 7px;border-radius:9px;font-size:11px;font-weight:700}.gdj_bk.BB{background:#ffe680;color:#4a3b00}.gdj_bk.CAIXA{background:#005ca9;color:#fff}' +
    '.gdj_ok{color:#107c10;font-weight:600}.gdj_er{color:#a4262c;font-weight:600}.gdj_an{color:#8a6d00;font-weight:600}' +
    '#gdj_foot{padding:10px 16px;border-top:1px solid #e3e8ef;display:flex;gap:8px;align-items:center;flex-wrap:wrap;background:#fafbfd}#gdj_foot #gdj_info{flex:1;color:#555;min-width:220px}' +
    '.gdj_btn{padding:7px 14px;border-radius:4px;border:1px solid #0b5cad;background:#0b5cad;color:#fff;cursor:pointer;white-space:nowrap}.gdj_btn.sec{background:#fff;color:#0b5cad}.gdj_btn.cx{background:#005ca9;border-color:#005ca9}.gdj_btn.bb{background:#fcfc30;border-color:#c9b800;color:#2a2a7a;font-weight:600}.gdj_btn:disabled{opacity:.45;cursor:default}' +
    '.gdj_clip{cursor:pointer;border:0;background:none;font-size:15px}' +
    '.gdj_caixa{margin:10px 0;border:1px solid #d9e3ef;border-radius:8px;padding:10px 12px;background:#f8fbff}.gdj_caixa h4{margin:0 0 8px;font-size:14px;display:flex;align-items:center;gap:8px}.gdj_caixa h4 span{flex:1}' +
    '#gdj_drop{border:2px dashed #0b5cad;border-radius:8px;padding:16px;text-align:center;color:#0b5cad;cursor:pointer;background:#fff}#gdj_drop.over{background:#e8f1fb}' +
    '#gdj_up{width:100%;border-collapse:collapse;margin-bottom:10px}#gdj_up td,#gdj_up th{border-bottom:1px solid #eee;padding:5px;text-align:left}#gdj_up select{max-width:520px}' +
    '#gdj_env{width:100%;border-collapse:collapse;margin-bottom:6px}#gdj_env td,#gdj_env th{border-bottom:1px solid #eee;padding:5px;text-align:left;vertical-align:top}#gdj_env a,#gdj_tab a{color:#0b5cad}';
  var st = document.createElement('style'); st.textContent = css; document.head.appendChild(st);
  var ov = document.createElement('div'); ov.id = 'gdj_ov';
  ov.innerHTML = '<div id="gdj_box"><div id="gdj_head"><b>Guias de depósito judicial <small>· BB e CAIXA · v' + VERSAO + '</small></b>' +
    '<button id="gdj_btnCfg" title="Pasta onde procurar, observação, envio ao SharePoint">⚙ Opções</button><button id="gdj_fechar">✕ Fechar</button></div>' +
    '<div id="gdj_cfg">Pasta onde procurar (ex.: RP PENSÃO, SEEDUC…):<br><input type="text" id="gdj_base"><br>' +
    '<label><input type="checkbox" id="gdj_acento"> Observação com acento ("Retenção … competência")</label><br>' +
    '<label><input type="checkbox" id="gdj_enviar"> Enviar cada guia emitida para a pasta do ano do processo (ao lado da PD)</label></div>' +
    // 1) buscar
    '<div class="gdj_sec"><span class="rot">1 · Buscar</span>' +
    '<button class="gdj_btn" id="gdj_buscar" title="Lê todas as pastas de processo da pasta das Opções">🔎 Buscar PDs sem guia</button>' +
    '<button class="gdj_btn sec" id="gdj_buscarAqui" title="Procura só na pasta que está aberta no SharePoint (e nas subpastas dela)">📂 Só na pasta aberta</button>' +
    '<button class="gdj_btn sec" id="gdj_buscarTodas" title="Procura em todos os processos da secretaria da pasta aberta no SharePoint (RP PENSÃO, SEEDUC…), mesmo que você esteja dentro de um processo">🗂 Secretaria aberta</button>' +
    '<span class="gdj_sep"></span>' +
    '<button class="gdj_btn sec" id="gdj_identificar" disabled title="Lê as guias mães das linhas da tela para mostrar se cada uma é BB ou CAIXA">🏦 Identificar bancos</button>' +
    '<button class="gdj_btn sec" id="gdj_subirBtn" title="Escolha os PDFs que você baixou do banco: cada um vai para a pasta certa, com o nome certo">📥 Subir guias baixadas</button></div>' +
    // 2) filtrar
    '<div class="gdj_sec"><span class="rot">2 · Filtrar</span>' +
    '<span id="gdj_fsecW" style="display:none">Secretaria <select id="gdj_fsec"></select></span>' +
    'Competência <select id="gdj_comp"><option value="">—</option></select>' +
    'Banco <select id="gdj_fbanco"><option value="">Todos</option><option value="BB">BB</option><option value="CAIXA">CAIXA</option><option value="?">Não identificado</option></select>' +
    'Mostrar <select id="gdj_fsit"><option value="abertas">Pendentes e em andamento</option><option value="">Todas</option><option value="pendente">Só pendentes</option><option value="andamento">Só em andamento</option><option value="feita">Só concluídas</option><option value="erro">Só com problema</option><option value="semmae">Só sem guia mãe</option></select>' +
    '<input type="text" id="gdj_filtro" placeholder="Nome ou processo" style="width:190px"></div>' +
    // 3) resumo + marcar
    '<div class="gdj_sec"><span class="rot">3 · Marcar</span><label title="Marca/desmarca as linhas visíveis que podem ser emitidas"><input type="checkbox" id="gdj_todos"> todas as da tela</label>' +
    '<span class="gdj_sep"></span><div id="gdj_resumo"></div></div>' +
    '<div id="gdj_body"><div id="gdj_upBox" class="gdj_caixa" style="display:none"><h4><span>📥 Subir guias baixadas</span><button class="gdj_btn sec" id="gdj_upFechar">Fechar</button></h4>' +
    '<div id="gdj_drop">Clique aqui para escolher os PDFs das guias que você baixou do banco<br>ou arraste os arquivos para cá</div><div id="gdj_upArea"></div></div>' +
    '<div id="gdj_envBox"></div>' +
    '<div id="gdj_lista"><p style="color:#666;padding:20px 0">Clique em <b>🔎 Buscar PDs sem guia</b> para ler todas as pastas de processo (uns 30 segundos), ou em <b>📂 Só na pasta aberta</b> para procurar só na pasta aberta no SharePoint.</p></div></div>' +
    '<div id="gdj_foot"><span id="gdj_info"></span>' +
    '<button class="gdj_btn sec" id="gdj_verEnv" style="display:none" title="Links de todas as guias enviadas ao SharePoint nesta sessão">📑 Guias enviadas (0)</button>' +
    '<button class="gdj_btn sec" id="gdj_copiar" disabled title="Use se a aba do banco não receber a lista sozinha">📋 Copiar lista</button>' +
    '<button class="gdj_btn cx" id="gdj_abrirCX" style="display:none" title="Abre o site da CAIXA para emitir as guias da fila da CAIXA">🟦 Abrir CAIXA</button>' +
    '<button class="gdj_btn" id="gdj_emitir" disabled title="Prepara as linhas marcadas e abre o site do banco">▶ Emitir selecionadas</button>' +
    '<button class="gdj_btn bb" id="gdj_emitirBB" style="display:none" title="Prepara só as marcadas do BB e abre o site do BB">▶ Emitir BB</button>' +
    '<button class="gdj_btn cx" id="gdj_emitirCX" style="display:none" title="Prepara só as marcadas da CAIXA e abre o site de depósito judicial da CAIXA">▶ Emitir CAIXA</button></div></div>' +
    '<input type="file" id="gdj_arq" multiple accept=".pdf,application/pdf" style="display:none">';
  document.body.appendChild(ov);
  var c0 = cfg();
  $('gdj_base').value = c0.base; $('gdj_acento').checked = c0.acento; $('gdj_enviar').checked = c0.enviar;
  $('gdj_base').onchange = $('gdj_acento').onchange = $('gdj_enviar').onchange = function () {
    gravarLS('gdj_cfg', { base: $('gdj_base').value.trim() || BASE_PADRAO, acento: $('gdj_acento').checked, enviar: $('gdj_enviar').checked });
  };
  $('gdj_btnCfg').onclick = function () { var e = $('gdj_cfg'); e.style.display = e.style.display === 'block' ? 'none' : 'block'; };
  $('gdj_fechar').onclick = function () { ov.style.display = 'none'; };
  $('gdj_buscar').onclick = function () { buscar(); };
  $('gdj_buscarTodas').onclick = function () {
    var s = secretariaAberta();
    if (!s) { alert('Abra no SharePoint a pasta da secretaria (ex.: RP PENSÃO ou SEEDUC), ou qualquer pasta dentro dela, e clique de novo.\n\n(Para buscar na pasta das Opções, use "🔎 Buscar PDs sem guia".)'); return; }
    buscar(s);
  };
  $('gdj_buscarAqui').onclick = function () {
    var p = pastaAberta();
    if (!p) { alert('Não consegui ver qual pasta está aberta.\nAbra a pasta do processo no SharePoint (na biblioteca de documentos) e clique de novo.'); return; }
    buscar(p);
  };
  $('gdj_comp').onchange = $('gdj_fbanco').onchange = $('gdj_fsit').onchange = $('gdj_fsec').onchange = desenhar;
  $('gdj_filtro').oninput = desenhar;
  $('gdj_todos').onchange = function () { var v = this.checked; visiveis().forEach(function (l) { if (l.podeEmitir() && grupo(l) !== 'feita') l.sel = v; }); desenhar(); };
  $('gdj_emitir').onclick = function () { emitir(''); };
  $('gdj_emitirBB').onclick = function () { emitir('BB'); };
  $('gdj_emitirCX').onclick = function () { emitir('CAIXA'); };
  $('gdj_copiar').onclick = copiarLista;
  $('gdj_identificar').onclick = function () { identificarBancos(false); };
  $('gdj_abrirCX').onclick = function () {
    var w = window.open(CX_INICIO, 'gdj_cx');
    if (!w) alert('O navegador bloqueou a aba da CAIXA. Permita pop-ups do SharePoint e clique de novo.');
    else info('Na aba da CAIXA, clique no favorito "▶ Preencher CAIXA".');
  };
  $('gdj_subirBtn').onclick = function () { var b = $('gdj_upBox'); b.style.display = b.style.display === 'block' ? 'none' : 'block'; if (b.style.display === 'block') $('gdj_body').scrollTop = 0; };
  $('gdj_upFechar').onclick = function () { envios = []; $('gdj_upArea').innerHTML = ''; $('gdj_upBox').style.display = 'none'; };
  $('gdj_verEnv').onclick = function () { mostrarEnviadas(); };
  $('gdj_drop').onclick = function () { $('gdj_arq').click(); };
  $('gdj_arq').onchange = function () { receberArquivos(this.files); this.value = ''; };
  ['dragover', 'dragenter'].forEach(function (ev) { $('gdj_drop').addEventListener(ev, function (e) { e.preventDefault(); this.classList.add('over'); }); });
  $('gdj_drop').addEventListener('dragleave', function () { this.classList.remove('over'); });
  $('gdj_drop').addEventListener('drop', function (e) { e.preventDefault(); this.classList.remove('over'); receberArquivos(e.dataTransfer.files); });
  window.__gdjSP = { abrir: function () { ov.style.display = 'flex'; }, lerMae: lerMae }; // lerMae: para conferir uma guia mae pelo console

  function info(t) { $('gdj_info').textContent = t; }

  // ---------- busca ----------
  // pasta aberta na tela: o SharePoint guarda o caminho em ?id= (moderno) ou ?RootFolder= (classico)
  function pastaAberta() {
    var q = new URLSearchParams(location.search), p = q.get('id') || q.get('RootFolder') || '';
    if (!p) {
      // biblioteca aberta direto pelo endereço da pasta, sem ?id=
      var m = /^(.*?)\/(Forms\/[^\/]+\.aspx)?$/.exec(decodeURIComponent(location.pathname));
      if (m && /Shared Documents|Documentos Compartilhados/i.test(m[1]) && !/\.aspx$/i.test(m[1])) p = m[1];
    }
    p = p.replace(/\/+$/, '');
    if (!p || p.indexOf(SITE + '/') !== 0) return null;
    // se estiver dentro de uma pasta de ano (2025, 2026…), o processo é a pasta de cima
    if (/\/\d{4}$/.test(p)) p = p.replace(/\/\d{4}$/, '');
    return p;
  }
  // secretaria da pasta aberta: ".../Por Processo Judicial/RP PENSÃO" (ou SEEDUC…), mesmo estando
  // dentro de um processo ou de uma pasta de ano dessa secretaria
  function secretariaAberta() {
    var p = pastaAberta();
    var m = p && /^(.*\/Por Processo Judicial\/[^\/]+)/i.exec(p);
    return m ? m[1] : null;
  }
  // secretaria = primeira pasta depois de "Por Processo Judicial"
  function secDe(caminho) {
    var m = /\/Por Processo Judicial\/([^\/]+)/i.exec(caminho || '');
    return m ? m[1] : '';
  }
  async function buscar(pasta, todas) {
    var base = pasta || cfg().base;
    $('gdj_buscar').disabled = $('gdj_buscarAqui').disabled = $('gdj_buscarTodas').disabled = true;
    $('gdj_lista').innerHTML = '<p style="padding:20px 0">Lendo as pastas…' + (todas ? ' (todas as secretarias: pode levar alguns minutos)' : '') + '</p>';
    linhas = [];
    try {
      var raiz = await api("web/GetFolderByServerRelativePath(decodedurl='" + encPath(base) + "')?$select=UniqueId");
      var filaP = [{ id: raiz.UniqueId, nome: base.split('/').pop(), sec: todas ? '' : (secDe(base + '/') || base.split('/').pop()) }], casos = [], lidas = 0;
      if (pasta) info('Procurando só em: ' + base.split('/').slice(-2).join(' / '));
      var falhas = 0;
      await emParalelo(filaP, todas ? 6 : 8, async function (f) {
        var c;
        try { c = await filhos(f.id); } catch (e) { falhas++; return; }
        lidas++;
        info('Pastas lidas: ' + lidas + ' – processos achados: ' + casos.length);
        var anos = c.pastas.filter(function (p) { return /^\d{4}$/.test(p.Name); });
        if (anos.length) casos.push({ nome: f.nome, id: f.id, arqs: c.arqs, anos: anos, sec: f.sec || f.nome });
        c.pastas.forEach(function (p) { if (!/^\d{4}$/.test(p.Name)) filaP.push({ id: p.UniqueId, nome: p.Name, sec: f.sec || p.Name }); });
      });
      var anosF = [];
      casos.forEach(function (c) { c.anos.forEach(function (a) { anosF.push(a); }); });
      var n = 0, total = anosF.length;
      await emParalelo(anosF, todas ? 4 : 6, async function (a) {
        try { a.arqs = await arquivosDe(a.UniqueId); } catch (e) { a.arqs = []; a.falhou = true; falhas++; }
        info('Pastas de ano lidas: ' + (++n) + ' de ' + total);
      });
      // processo com pasta de ano que nao deu para ler: nao lista (evita mostrar PD que ja tem guia)
      casos = casos.filter(function (c) { return !c.anos.some(function (a) { return a.falhou; }); });
      casos.forEach(montarPendencias);
      linhas.sort(function (a, b) { return (b.comp.aaaa + b.comp.mm).localeCompare(a.comp.aaaa + a.comp.mm) || a.titulo.localeCompare(b.titulo); });
      preencheCompetencias();
      desenhar();
      var nSec = {}; linhas.forEach(function (l) { nSec[l.sec] = (nSec[l.sec] || 0) + 1; });
      info(linhas.length + (linhas.length === 1 ? ' PD sem guia' : ' PDs sem guia') + ' em ' + casos.length + (casos.length === 1 ? ' processo' : ' processos') +
        (todas ? ' – ' + Object.keys(nSec).sort().map(function (s) { return s + ': ' + nSec[s]; }).join(' · ') : pasta ? ' (em "' + base.split('/').pop() + '").' : '.') +
        (falhas ? ' ⚠ ' + falhas + ' pasta(s) não responderam (SharePoint ocupado) e ficaram de fora – busque de novo depois.' : ''));
      if (pasta && !casos.length) $('gdj_lista').innerHTML = '<p style="padding:20px 0">Esta pasta não tem pastas de ano (2025, 2026…). Abra a pasta de um processo (ou uma pasta acima dele) e clique de novo em <b>📂 Só nesta pasta</b>.</p>';
    } catch (e) {
      $('gdj_lista').innerHTML = '<p class="gdj_er" style="padding:20px 0">Erro na busca: ' + esc(e.message) + (/404/.test(e.message) && pasta ? ' (não achei a pasta aberta: ' + esc(base) + ')' : '') + '</p>';
    }
    $('gdj_buscar').disabled = $('gdj_buscarAqui').disabled = $('gdj_buscarTodas').disabled = false;
    // ja mostra quais sao BB e quais sao CAIXA (le as guias maes em segundo plano)
    resumoBusca = $('gdj_info').textContent;
    if (linhas.length) identificarBancos(true);
  }
  var resumoBusca = '';

  function montarPendencias(c) {
    var procCaso = (RE_PROC.exec(c.nome) || [])[0] || '';
    var maes = c.arqs.filter(function (a) { return /^guia\b/i.test(a.Name) && /\.pdf$/i.test(a.Name) && !/comprovante/i.test(a.Name); });
    maes.sort(function (x, y) { return (digitos(y.Name).indexOf(digitos(procCaso)) >= 0) - (digitos(x.Name).indexOf(digitos(procCaso)) >= 0); });
    var mae = maes[0], todos = [], guias = {};
    c.anos.forEach(function (a) { (a.arqs || []).forEach(function (f) { todos.push({ f: f, ano: a }); }); });
    todos.forEach(function (x) { if (ehGuia(x.f.Name)) { var k = competencia(x.f.Name); if (k) guias[k.mm + k.aaaa] = 1; } });
    todos.forEach(function (x) {
      if (!ehPD(x.f.Name)) return;
      var k = competencia(x.f.Name);
      if (!k || guias[k.mm + k.aaaa]) return;
      var proc = procCaso || ((RE_PROC.exec(x.f.Name) || [])[0] || '');
      var mp = RE_PROC.exec(x.f.Name);
      var pessoa = (mp ? x.f.Name.slice(0, mp.index) : x.f.Name.split(' - ')[0]).replace(/[\s\-–]+$/, '').trim();
      linhas.push({
        chave: x.f.UniqueId, titulo: pessoa, proc: proc, comp: k, valor: k.valor,
        pd: x.f.Name, guia: nomeGuia(x.f.Name), anoId: x.ano.UniqueId, anoUrl: x.ano.ServerRelativeUrl || '', caso: c, sec: c.sec || '',
        maeId: mae ? mae.UniqueId : '', idMae: '', tipo: tipoPorProcesso(proc), tipoManual: false,
        gerada: false, sel: false, st: '', stc: '',
        podeEmitir: function () { return !!this.maeId && this.stc !== 'ok'; }
      });
    });
  }

  function preencheCompetencias() {
    var cont = {};
    linhas.forEach(function (l) { var k = l.comp.mm + '/' + l.comp.aaaa; cont[k] = (cont[k] || 0) + 1; });
    var ks = Object.keys(cont).sort(function (a, b) { return (b.slice(3) + b.slice(0, 2)).localeCompare(a.slice(3) + a.slice(0, 2)); });
    $('gdj_comp').innerHTML = '<option value="">Todas (' + linhas.length + ')</option>' + ks.map(function (k) { return '<option value="' + k + '">' + k + ' (' + cont[k] + ')</option>'; }).join('');
    $('gdj_comp').value = '';
    var secs = {}; linhas.forEach(function (l) { secs[l.sec] = (secs[l.sec] || 0) + 1; });
    var ss = Object.keys(secs).sort();
    $('gdj_fsec').innerHTML = '<option value="">Todas</option>' + ss.map(function (s) { return '<option value="' + esc(s) + '">' + esc(s) + ' (' + secs[s] + ')</option>'; }).join('');
    $('gdj_fsecW').style.display = ss.length > 1 ? '' : 'none';
  }
  // situacao da linha: feita (guia no SharePoint), andamento (na fila / no banco), erro, pendente
  function grupo(l) {
    if (l.arqUrl || l.stc === 'ok') return 'feita';
    if (!l.maeId) return 'semmae';
    if (l.stc === 'er') return 'erro';
    if (l.stc === 'an' || l.gerada) return 'andamento';
    return 'pendente';
  }
  function filtroBase(l) {
    var comp = $('gdj_comp').value, f = $('gdj_filtro').value.trim().toLowerCase(), sec = $('gdj_fsec').value;
    if (sec && l.sec !== sec) return false;
    if (comp && comp !== l.comp.mm + '/' + l.comp.aaaa) return false;
    if (f && (l.titulo + ' ' + l.proc + ' ' + l.pd).toLowerCase().indexOf(f) < 0) return false;
    return true;
  }
  function visiveis() {
    var fb = $('gdj_fbanco').value, fs = $('gdj_fsit').value;
    return linhas.filter(function (l) {
      if (!filtroBase(l)) return false;
      if (fb && (fb === '?' ? !!bancoDe(l) : bancoDe(l) !== fb)) return false;
      var g = grupo(l);
      if (fs === 'abertas' && (g === 'feita' || g === 'semmae')) return false; // sem guia mae: so pela etiqueta
      if (fs && fs !== 'abertas' && g !== fs) return false;
      return true;
    });
  }
  // resumo clicavel: cada etiqueta filtra a tabela (clicar de novo tira o filtro)
  function desenharResumo() {
    var base = linhas.filter(filtroBase), c = { pendente: 0, andamento: 0, feita: 0, erro: 0, semmae: 0, BB: 0, CAIXA: 0, nid: 0 };
    base.forEach(function (l) { c[grupo(l)]++; var b = bancoDe(l); if (b) c[b]++; else if (l.maeId) c.nid++; });
    var fs = $('gdj_fsit').value, fb = $('gdj_fbanco').value;
    function chip(cls, f, v, txt, tit) {
      var ativo = f === 'tudo' ? (fs === '' && !fb) : f === 'sit' ? fs === v : fb === v;
      return '<span class="gdj_chip ' + cls + (ativo ? ' ativo' : '') + '" data-f="' + f + '" data-v="' + v + '" title="' + (tit || 'Clique para mostrar só estas') + '">' + txt + '</span>';
    }
    $('gdj_resumo').innerHTML = !linhas.length ? '' :
      chip('', 'tudo', '', '<b>' + base.length + '</b> PDs', 'Mostrar todas') +
      chip('', 'sit', 'pendente', c.pendente + ' pendentes') +
      (c.andamento ? chip('an', 'sit', 'andamento', c.andamento + ' em andamento') : '') +
      (c.feita ? chip('ok', 'sit', 'feita', c.feita + ' concluídas') : '') +
      (c.erro ? chip('er', 'sit', 'erro', c.erro + ' com problema') : '') +
      (c.semmae ? chip('', 'sit', 'semmae', c.semmae + ' sem guia mãe', 'PDs de processos sem o arquivo "GUIA - …" na pasta: não dá para emitir') : '') +
      chip('bb', 'banco', 'BB', 'BB ' + c.BB) + chip('cx', 'banco', 'CAIXA', 'CAIXA ' + c.CAIXA) +
      (c.nid ? chip('', 'banco', '?', c.nid + (identificando ? ' identificando banco…' : ' sem banco identificado')) : '');
    Array.prototype.forEach.call($('gdj_resumo').querySelectorAll('.gdj_chip'), function (el) {
      el.onclick = function () {
        var f = el.dataset.f, v = el.dataset.v;
        if (f === 'tudo') { $('gdj_fsit').value = ''; $('gdj_fbanco').value = ''; }
        else if (f === 'sit') $('gdj_fsit').value = $('gdj_fsit').value === v ? 'abertas' : v;
        else $('gdj_fbanco').value = $('gdj_fbanco').value === v ? '' : v;
        desenhar();
      };
    });
  }
  var TIPOS = { E: 'Estadual', T: 'Trabalhista', F: 'Federal' };
  function desenhar() {
    desenharResumo();
    if (!linhas.length) { $('gdj_lista').innerHTML = '<p style="padding:20px 0">Nenhuma PD sem guia encontrada.</p>'; atualizaBotoes(); return; }
    var vis = visiveis();
    if (!vis.length) { $('gdj_lista').innerHTML = '<p style="padding:20px 0;color:#666">Nenhuma PD com esses filtros.</p>'; atualizaBotoes(); return; }
    var variasSec = $('gdj_fsecW').style.display !== 'none';
    var h = '<table id="gdj_tab"><tr><th></th><th>Nome / processo</th><th>Comp.</th><th>Valor</th><th>Banco</th><th>Justiça (BB)</th><th>ID da guia mãe / conta</th><th>Situação</th><th></th></tr>';
    vis.forEach(function (l) {
      var off = !l.maeId, b = bancoDe(l), g = grupo(l);
      h += '<tr class="g-' + g + (off ? ' off' : '') + '" data-k="' + l.chave + '">' +
        '<td><input type="checkbox" class="sel" ' + (l.sel ? 'checked' : '') + (l.podeEmitir() && !preparando ? '' : ' disabled') + '></td>' +
        '<td title="' + esc(l.pd) + '"><b>' + esc(l.titulo) + '</b><br><small>' + esc(l.proc) + '</small>' +
        (l.anoUrl ? ' <small><a href="' + esc(linkPasta(l.anoUrl)) + '" target="_blank" title="Pasta onde a guia vai ser salva">📂 ' + l.comp.aaaa + '</a></small>' : '') +
        (variasSec && l.sec ? ' <small class="gdj_chip" style="padding:0 6px">' + esc(l.sec) + '</small>' : '') + '</td>' +
        '<td>' + l.comp.mm + '/' + l.comp.aaaa + '</td><td style="white-space:nowrap">R$ ' + esc(l.valor) + '</td>' +
        '<td>' + (b ? '<span class="gdj_bk ' + b + '">' + b + '</span> ' : '') +
        '<select class="banco" title="Banco da guia mãe. Auto = o painel lê na guia mãe; troque se ele errar.">' + [['', 'Auto'], ['BB', 'BB'], ['CAIXA', 'CAIXA']].map(function (o) { return '<option value="' + o[0] + '"' + ((l.bancoManual || '') === o[0] ? ' selected' : '') + '>' + o[1] + '</option>'; }).join('') + '</select></td>' +
        '<td>' + (b === 'CAIXA' ? '<small style="color:#999">—</small>' : '<select class="tipo"><option value="">?</option>' + ['E', 'T', 'F'].map(function (t) { return '<option value="' + t + '"' + (l.tipo === t ? ' selected' : '') + '>' + TIPOS[t] + '</option>'; }).join('') + '</select>') + '</td>' +
        '<td>' + (off ? '<span class="gdj_er">sem guia mãe na pasta</span>' : b === 'CAIXA' ? '<small title="A CAIXA acha a conta pelo número do processo; o script confere com a conta da última guia">' + (l.contaRef ? 'conta ' + esc(fmtConta(l.contaRef)) : 'conta pelo processo') + '</small>' : '<input class="id" placeholder="lido ao emitir" value="' + esc(l.idMae) + '">') + '</td>' +
        '<td class="st ' + (l.stc ? 'gdj_' + l.stc : '') + '">' + htmlStatus(l) + '</td>' +
        '<td><button class="gdj_clip" title="Subir o PDF desta guia (já sai com o nome certo)">📎</button></td></tr>';
    });
    $('gdj_lista').innerHTML = h + '</table>';
    Array.prototype.forEach.call($('gdj_lista').querySelectorAll('tr[data-k]'), function (tr) {
      var l = porChave(tr.dataset.k);
      tr.querySelector('.sel').onchange = function () { l.sel = this.checked; atualizaBotoes(); };
      var tp = tr.querySelector('.tipo'); if (tp) tp.onchange = function () { l.tipo = this.value; l.tipoManual = true; };
      tr.querySelector('.banco').onchange = function () { l.bancoManual = this.value; desenhar(); };
      var idc = tr.querySelector('.id'); if (idc) idc.onchange = function () { l.idMae = digitos(this.value); };
      tr.querySelector('.gdj_clip').onclick = function () { anexarUm(l); };
    });
    atualizaBotoes();
  }
  function bancoDe(l) { return l.bancoManual || l.banco || ''; }
  function fmtConta(c) { return c ? c.ag + '.' + c.op + '.' + c.nu + '-' + c.dv : ''; }
  function porChave(k) { for (var i = 0; i < linhas.length; i++) if (linhas[i].chave === k) return linhas[i]; return null; }
  function htmlStatus(l) {
    var h = esc(l.st);
    if (l.arqUrl) h += '<br><small><a href="' + esc(linkArquivo(l.arqUrl)) + '" target="_blank">📄 abrir guia</a> · <a href="' + esc(linkPasta(l.pastaUrl)) + '" target="_blank">📂 abrir pasta</a></small>';
    return h;
  }
  var timerResumo = null;
  function status(l, t, cls) {
    l.st = t; l.stc = cls || '';
    var tr = $('gdj_lista').querySelector('tr[data-k="' + l.chave + '"]');
    if (tr) {
      var td = tr.querySelector('.st');
      td.innerHTML = htmlStatus(l); td.className = 'st ' + (cls ? 'gdj_' + cls : '');
      tr.className = 'g-' + grupo(l) + (l.maeId ? '' : ' off');
    }
    clearTimeout(timerResumo); timerResumo = setTimeout(function () { desenharResumo(); atualizaBotoes(); }, 200);
  }
  function atualizaBotoes() {
    var marc = linhas.filter(function (l) { return l.sel; }), n = marc.length;
    var nBB = marc.filter(function (l) { return bancoDe(l) === 'BB'; }).length, nCX = marc.filter(function (l) { return bancoDe(l) === 'CAIXA'; }).length;
    // um botao por banco; o geral so aparece se nada marcado ou se tem marcada sem banco identificado
    $('gdj_emitirBB').style.display = nBB ? '' : 'none'; $('gdj_emitirBB').disabled = preparando; $('gdj_emitirBB').textContent = '▶ Emitir BB (' + nBB + ')';
    $('gdj_emitirCX').style.display = nCX ? '' : 'none'; $('gdj_emitirCX').disabled = preparando; $('gdj_emitirCX').textContent = '▶ Emitir CAIXA (' + nCX + ')';
    var nOutras = n - nBB - nCX;
    $('gdj_emitir').style.display = !n || nOutras ? '' : 'none';
    $('gdj_emitir').disabled = preparando || !n;
    $('gdj_emitir').textContent = nOutras && nOutras < n ? '▶ Emitir todas (' + n + ')' : '▶ Emitir selecionadas' + (n ? ' (' + n + ')' : '');
    $('gdj_copiar').disabled = !fila && !filaCX;
    var cxFaltam = filaCX ? filaCX.itens.filter(function (x) { var l = porChave(x.k); return !(l && (l.gerada || l.arqUrl)); }).length : 0;
    $('gdj_abrirCX').style.display = filaCX ? '' : 'none';
    if (filaCX) $('gdj_abrirCX').textContent = '🟦 Abrir CAIXA (' + cxFaltam + (cxFaltam === 1 ? ' guia' : ' guias') + ')';
    $('gdj_buscar').disabled = $('gdj_buscarAqui').disabled = $('gdj_buscarTodas').disabled = preparando;
    $('gdj_identificar').disabled = preparando || identificando || !linhas.some(function (l) { return l.maeId && !l.banco; });
  }
  // le as guias maes das linhas da tela para mostrar o banco antes de emitir
  var identificando = false, rodadaBanco = 0;
  // automatico = logo depois da busca, para todas as linhas (sem precisar clicar)
  async function identificarBancos(automatico) {
    if (identificando && automatico !== true) return;
    var minha = ++rodadaBanco; // uma busca nova cancela a leitura anterior
    var alvo = (automatico === true ? linhas : visiveis()).filter(function (l) { return l.maeId && !l.banco; });
    if (!alvo.length) return;
    identificando = true; atualizaBotoes(); desenharResumo();
    var n = 0, fila2 = alvo.slice(), ultimo = Date.now();
    try {
      await emParalelo(fila2, 4, async function (l) {
        if (minha !== rodadaBanco) return;
        try {
          var m = await lerMae(l.maeId);
          l.banco = m.caixa ? 'CAIXA' : 'BB';
          if (!l.idMae && !m.caixa) l.idMae = m.id;
          if (m.tipo && !l.tipoManual) l.tipo = m.tipo;
          if (!m.caixa && !m.id) status(l, 'ID não encontrado na guia mãe – digite o ID (ou escolha o banco)', 'er');
        } catch (e) { status(l, 'Não consegui ler a guia mãe: ' + e.message, 'er'); }
        info('Identificando o banco de cada guia mãe (BB ou CAIXA): ' + (++n) + ' de ' + alvo.length + '…');
        // atualiza a tela aos poucos para os BB/CAIXA irem aparecendo
        if (Date.now() - ultimo > 1500) { ultimo = Date.now(); desenhar(); }
      });
    } catch (e) {}
    if (minha !== rodadaBanco) return;
    identificando = false;
    desenhar();
    var nb = linhas.filter(function (l) { return bancoDe(l) === 'BB'; }).length, nc = linhas.filter(function (l) { return bancoDe(l) === 'CAIXA'; }).length;
    info((automatico === true && resumoBusca ? resumoBusca.replace(/\.$/, '') + ' · ' : '') + nb + ' BB e ' + nc + ' CAIXA. Clique nas etiquetas (BB, CAIXA, pendentes…) para filtrar.');
  }

  // ---------- emitir: prepara a lista e abre a aba do BB ----------
  async function aindaSemGuia(l) {
    l.guiasAnteriores = [];
    for (var i = 0; i < l.caso.anos.length; i++) {
      var arqs = await arquivosDe(l.caso.anos[i].UniqueId);
      for (var k = 0; k < arqs.length; k++) {
        if (!ehGuia(arqs[k].Name)) continue;
        var c = competencia(arqs[k].Name);
        if (c && c.mm === l.comp.mm && c.aaaa === l.comp.aaaa) return false;
        if (c) l.guiasAnteriores.push({ id: arqs[k].UniqueId, chave: c.aaaa + c.mm });
      }
    }
    return true;
  }
  // Conta judicial usada na guia mensal mais recente do processo (CAIXA): a tela da CAIXA tem que mostrar a mesma.
  // (A guia mae pode ser de outra conta, entao a referencia e a ultima guia mensal.)
  async function contaUltimaGuia(l) {
    var gs = (l.guiasAnteriores || []).slice().sort(function (a, b) { return b.chave.localeCompare(a.chave); }).slice(0, 2);
    for (var i = 0; i < gs.length; i++) {
      try {
        var txt = await textoPdf(await baixarArquivo(gs[i].id));
        var mc = /txtConta\s+(\d{4})\.(\d{3})\.(\d{8})-(\d)/.exec(txt) || /CONTA\s*:?\s*(\d{4})\.(\d{3})\.(\d{8})-(\d)/i.exec(txt);
        if (mc) return { ag: mc[1], op: mc[2], nu: mc[3], dv: mc[4] };
      } catch (e) {}
    }
    return null;
  }
  var abaBB = null;
  // banco = 'BB' ou 'CAIXA' (so as marcadas desse banco) ou '' (todas as marcadas)
  async function emitir(banco) {
    var sel = linhas.filter(function (l) { return l.sel && l.podeEmitir() && (!banco || bancoDe(l) === banco); });
    if (!sel.length) return;
    var jaGeradas = sel.filter(function (l) { return l.gerada; });
    if (jaGeradas.length && !confirm('Atenção: ' + jaGeradas.map(function (l) { return l.titulo + ' ' + l.comp.mm + '/' + l.comp.aaaa; }).join(', ') +
      '\n\njá teve guia gerada no banco agora há pouco. Emitir de novo gera OUTRA guia.\nSe a guia já existe, cancele e suba o PDF pelo 📎. Emitir mesmo assim?')) return;
    // abre a aba agora, ainda no clique (senão o navegador bloqueia)
    abaBB = window.open('about:blank', banco === 'CAIXA' ? 'gdj_cx' : 'gdj_bb');
    if (!abaBB) { alert('O navegador bloqueou a aba do banco. Permita pop-ups do SharePoint e clique de novo.'); return; }
    try { abaBB.document.title = 'Preparando…'; abaBB.document.body.innerHTML = '<p style="font:16px Segoe UI,Arial;padding:30px">Preparando a lista de guias no SharePoint… esta aba vai abrir o site do banco sozinha.</p>'; } catch (e) {}
    preparando = true; desenhar();
    var itens = [], itensCX = [];
    for (var i = 0; i < sel.length; i++) {
      var l = sel[i];
      info('Preparando ' + (i + 1) + ' de ' + sel.length + ' – ' + l.titulo);
      try {
        status(l, 'Conferindo o SharePoint…', 'an');
        if (!(await aindaSemGuia(l))) { status(l, 'Já tem guia dessa competência (pulei)', 'ok'); l.sel = false; continue; }
        var precisaLer = !l.banco || (bancoDe(l) === 'BB' && !l.idMae);
        if (precisaLer && !(l.bancoManual === 'BB' && l.idMae)) {
          status(l, 'Lendo a guia mãe…', 'an');
          var m = await lerMae(l.maeId);
          l.banco = m.caixa ? 'CAIXA' : 'BB';
          if (!l.idMae && !m.caixa) l.idMae = m.id;
          if (m.tipo && !l.tipoManual) l.tipo = m.tipo;
        }
        if (banco && bancoDe(l) !== banco) { status(l, 'É do ' + bancoDe(l) + ' – use o botão "▶ Emitir ' + bancoDe(l) + '"', ''); continue; }
        if (bancoDe(l) === 'BB' && !l.idMae) { status(l, 'ID não encontrado na guia mãe – digite o ID (ou escolha o banco) e emita de novo', 'er'); continue; }
        if (bancoDe(l) === 'CAIXA') {
          if (!digitos(l.proc) || digitos(l.proc).length !== 20) { status(l, 'Número do processo incompleto no nome da pasta/PD – corrija e busque de novo', 'er'); continue; }
          status(l, 'Lendo a conta da última guia…', 'an');
          l.contaRef = await contaUltimaGuia(l);
          itensCX.push({ k: l.chave, guia: l.guia, titulo: l.titulo + ' ' + l.comp.mm + '/' + l.comp.aaaa, proc: l.proc, valor: l.valor, obs: obs(l.comp), conta: l.contaRef || null });
          status(l, 'Na fila da CAIXA', 'an'); l.sel = false;
          continue;
        }
        if (!l.tipo) { status(l, 'Escolha Estadual ou Trabalhista e emita de novo', 'er'); continue; }
        itens.push({ k: l.chave, guia: l.guia, titulo: l.titulo + ' ' + l.comp.mm + '/' + l.comp.aaaa, proc: l.proc, tipo: l.tipo, idMae: l.idMae, valor: l.valor, valorBB: l.valor.replace(/\./g, ''), obs: obs(l.comp) });
        status(l, 'Na fila do BB', 'an'); l.sel = false;
      } catch (e) { status(l, 'Erro: ' + e.message, 'er'); }
    }
    preparando = false;
    filaCX = itensCX.length ? { gdj: 'fila', v: 2, banco: 'CAIXA', itens: itensCX } : null;
    fila = itens.length ? { gdj: 'fila', v: 2, itens: itens } : null;
    if (!fila && !filaCX) { try { abaBB.close(); } catch (e) {} desenhar(); info('Nenhuma guia para emitir.'); return; }
    if (fila) {
      try { abaBB.name = 'gdj_bb'; } catch (e) {}
      abaBB.location.href = BB_INICIO;
    } else {
      // so CAIXA: a mesma aba vai para o site da CAIXA
      try { abaBB.name = 'gdj_cx'; } catch (e) {}
      abaBB.location.href = CX_INICIO;
    }
    desenhar();
    info((fila ? itens.length + ' na fila do BB (clique em "▶ Preencher BB" na aba do BB). ' : '') +
      (filaCX ? itensCX.length + ' na fila da CAIXA (' + (fila ? 'clique em "🟦 Abrir CAIXA" e depois ' : 'na aba da CAIXA, ') + 'clique em "▶ Preencher CAIXA").' : ''));
  }
  function copiarLista() {
    var f = fila && filaCX ? (confirm('Copiar a lista do BB?\n\nOK = BB    Cancelar = CAIXA') ? fila : filaCX) : (fila || filaCX);
    if (!f) return;
    var txt = 'GDJ:' + JSON.stringify(f);
    navigator.clipboard.writeText(txt).then(function () { alert('Lista copiada. Na aba do ' + (f === filaCX ? 'site da CAIXA, clique em "▶ Preencher CAIXA"' : 'BB, clique em "▶ Preencher BB"') + ' e cole quando pedir.'); },
      function () { prompt('Copie o texto abaixo (Ctrl+C):', txt); });
  }

  // ---------- conversa com a aba do BB ----------
  window.addEventListener('message', function (ev) {
    if ((ev.origin !== BB_ORIGEM && ev.origin !== CX_ORIGEM) || !ev.data || typeof ev.data !== 'object') return;
    var d = ev.data;
    if (d.gdj === 'pedirFila') {
      var f = ev.origin === CX_ORIGEM ? filaCX : fila;
      if (f) ev.source.postMessage(f, ev.origin);
      return;
    }
    var l = d.k ? porChave(d.k) : null;
    if (d.gdj === 'status' && l) {
      if (d.gerada) l.gerada = true;
      if (l.arqUrl || l.subindo) return; // a guia ja esta indo/foi para o SharePoint: nao apaga o "✔"
      status(l, String(d.msg || '').slice(0, 300), /^(ok|er|an|fi)$/.test(d.cls) ? d.cls : 'an');
    }
    if (d.gdj === 'pdf' && l && d.bytes) {
      var u8 = new Uint8Array(d.bytes);
      if (!ehPdf(u8) || l.arqUrl || l.subindo) return; // nao sobe duas vezes
      if (!cfg().enviar) { l.sel = false; l.gerada = true; status(l, '✔ Guia gerada e baixada (envio ao SharePoint desligado)', 'ok'); return; }
      l.gerada = true; l.subindo = true;
      status(l, 'Enviando ao SharePoint…', 'an');
      salvarGuia(l, u8).then(function () { l.subindo = false; },
        function (e) { l.subindo = false; status(l, 'Guia gerada, mas não subiu: ' + e.message + ' – use o 📎', 'er'); });
    }
  });

  // ---------- subir guias baixadas ----------
  function baixarLocal(nome, bytes) {
    var a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([bytes], { type: 'application/pdf' }));
    a.download = nome; document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 10000);
  }
  function anexarUm(l) {
    var inp = document.createElement('input'); inp.type = 'file'; inp.accept = '.pdf,application/pdf';
    inp.onchange = async function () {
      var f = inp.files[0]; if (!f) return;
      var u8 = new Uint8Array(await f.arrayBuffer());
      if (!ehPdf(u8)) return alert('Esse arquivo não é um PDF.');
      if (!confirm('Subir "' + f.name + '" como\n\n' + l.guia + '\n\nna pasta ' + l.comp.aaaa + ' do processo?')) return;
      try { status(l, 'Enviando…', 'an'); await salvarGuia(l, u8); desenhar(); }
      catch (e) { status(l, 'Erro: ' + e.message, 'er'); }
    };
    inp.click();
  }

  // Cada PDF baixado do BB e ligado a PD pelo processo e pelo valor escritos na guia.
  // Se o texto nao der para ler, usa a ordem em que as guias foram geradas.
  var envios = [];
  function normNome(n) { return String(n || '').replace(/\.pdf$/i, '').replace(/\s*\(\d+\)\s*$/, '').replace(/\s+/g, ' ').trim().toLowerCase(); }
  async function receberArquivos(files) {
    files = Array.prototype.slice.call(files || []).filter(function (f) { return /\.pdf$/i.test(f.name) || f.type === 'application/pdf'; });
    if (!files.length) return;
    if (!linhas.length) { alert('Primeiro clique em "Buscar PDs sem guia".'); return; }
    files.sort(function (a, b) { return a.lastModified - b.lastModified; });
    var pendentes = linhas.filter(function (l) { return l.stc !== 'ok'; });
    var usadas = {};
    envios = [];
    for (var i = 0; i < files.length; i++) {
      var u8 = new Uint8Array(await files[i].arrayBuffer());
      var txt = '', dig = '';
      try { txt = await textoPdf(u8); dig = digitos(txt); } catch (e) {}
      var achou = null;
      // 1) arquivo ja salvo com o nome certo (o BB copia o nome; o navegador pode acrescentar " (1)")
      var nArq = normNome(files[i].name);
      achou = pendentes.filter(function (l) { return !usadas[l.chave] && normNome(l.guia) === nArq; })[0] || null;
      if (!achou && dig.length > 20) {
        achou = pendentes.filter(function (l) { return !usadas[l.chave] && l.proc && dig.indexOf(digitos(l.proc)) >= 0 && dig.indexOf(digitos(l.valor)) >= 0; });
        achou = achou.length === 1 ? achou[0] : (achou.filter(function (l) { return l.gerada; })[0] || achou[0] || null);
      }
      var pela = achou ? (normNome(files[i].name) === normNome(achou.guia) ? 'nome' : 'texto') : '';
      if (!achou) {
        var geradas = pendentes.filter(function (l) { return l.gerada && !usadas[l.chave]; });
        if (geradas.length) { achou = geradas[0]; pela = 'ordem'; }
      }
      if (achou) usadas[achou.chave] = 1;
      envios.push({ arq: files[i], u8: u8, l: achou, pela: pela, ok: ehPdf(u8) });
    }
    desenharEnvios(pendentes);
  }
  function desenharEnvios(pendentes) {
    var ops = '<option value="">— escolha a PD —</option>' + pendentes.map(function (l) { return '<option value="' + l.chave + '">' + esc(l.titulo + ' ' + l.comp.mm + '/' + l.comp.aaaa + ' – R$ ' + l.valor) + '</option>'; }).join('');
    var h = '<table id="gdj_up"><tr><th>Arquivo baixado</th><th>Vai para a PD</th><th></th></tr>';
    envios.forEach(function (e, i) {
      h += '<tr><td>' + esc(e.arq.name) + (e.ok ? '' : ' <span class="gdj_er">(não é PDF)</span>') + '</td><td><select data-i="' + i + '">' + ops + '</select>' +
        (e.pela === 'ordem' ? ' <span class="gdj_an" title="Não deu para ler o texto do PDF; foi pela ordem em que as guias foram geradas">confira</span>' : '') + '</td><td class="upst" data-i="' + i + '"></td></tr>';
    });
    h += '</table><label style="display:block;margin:0 0 8px"><input type="checkbox" id="gdj_copiaLocal" checked> Baixar também uma cópia de cada guia com o nome certo (… - Guia.pdf)</label><button class="gdj_btn" id="gdj_enviarUp">⬆ Enviar ' + envios.length + (envios.length === 1 ? ' guia' : ' guias') + ' ao SharePoint</button> <button class="gdj_btn sec" id="gdj_cancUp">Cancelar</button>';
    $('gdj_upArea').innerHTML = h;
    Array.prototype.forEach.call($('gdj_upArea').querySelectorAll('select[data-i]'), function (s) {
      var e = envios[+s.dataset.i];
      if (e.l) s.value = e.l.chave;
      s.onchange = function () { e.l = porChave(this.value); e.pela = 'mão'; };
    });
    $('gdj_cancUp').onclick = function () { envios = []; $('gdj_upArea').innerHTML = ''; $('gdj_upBox').style.display = 'none'; };
    $('gdj_enviarUp').onclick = enviarTodos;
  }
  async function enviarTodos() {
    var vistos = {};
    for (var i = 0; i < envios.length; i++) {
      var e = envios[i];
      if (!e.l) continue;
      if (vistos[e.l.chave]) { alert('Duas guias estão indo para a mesma PD (' + e.l.titulo + '). Corrija antes de enviar.'); return; }
      vistos[e.l.chave] = 1;
    }
    $('gdj_enviarUp').disabled = true;
    var copia = $('gdj_copiaLocal') && $('gdj_copiaLocal').checked;
    for (var j = 0; j < envios.length; j++) {
      var x = envios[j], td = $('gdj_upArea').querySelector('.upst[data-i="' + j + '"]');
      if (!x.l || !x.ok) { td.innerHTML = '<span class="gdj_an">pulado</span>'; continue; }
      td.innerHTML = 'enviando…';
      try {
        await salvarGuia(x.l, x.u8);
        if (copia) baixarLocal(x.l.guia, x.u8);
        td.innerHTML = '<span class="gdj_ok">✔ <a href="' + esc(linkArquivo(x.l.arqUrl)) + '" target="_blank">' + esc(x.l.guia.slice(-40)) + '</a> – <a href="' + esc(linkPasta(x.l.pastaUrl)) + '" target="_blank">📂 abrir pasta</a></span>';
      } catch (err) { td.innerHTML = '<span class="gdj_er">' + esc(err.message) + '</span>'; }
    }
    var okN = envios.filter(function (x) { return x.l && x.l.arqUrl; }).length;
    var b1 = $('gdj_enviarUp'); if (b1) b1.outerHTML = '<span class="gdj_ok">✔ Concluído: ' + okN + ' de ' + envios.length + ' enviada(s).</span>';
    var b2 = $('gdj_cancUp'); if (b2) { b2.textContent = 'Fechar'; }
    envios = [];
    desenhar();
    if (enviadas.length) info('Pronto. Clique em "📑 Guias enviadas" para ver os links de cada guia.');
  }
})();
