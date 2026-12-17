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
  var VERSAO = '3.15.0';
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
  // ---------- OCR de PDF "impresso" (ex.: guia mae da CAIXA salva pelo "Microsoft Print to PDF") ----------
  // O texto vira desenho: cada letra e um contorno. O OCR compara cada contorno com modelos das letras/numeros.
  // OCR de PDF "impresso" (texto virou desenho vetorial, ex.: Microsoft Print to PDF)
  function ocrCriar(TEMPL) {
    var GW = 12, GH = 16;
    // conteudo: textos dos content streams ja descompactados, na ordem
    function glifos(conteudos) {
      var res = [], pilha = [], ctm = [1, 0, 0, 1, 0, 0], nums = [], path = [], cur = null;
      function tr(x, y) { return [ctm[0] * x + ctm[2] * y + ctm[4], ctm[1] * x + ctm[3] * y + ctm[5]]; }
      conteudos.forEach(function (txt) {
        var re = /-?\d*\.?\d+(?:[eE][-+]?\d+)?|[A-Za-z*'"]+|\[|\]|<<|>>|\(|\)|\/[^\s\/\[\]()<>]+/g, m;
        while ((m = re.exec(txt))) {
          var t = m[0];
          if (/^-?\d*\.?\d+/.test(t)) { nums.push(parseFloat(t)); continue; }
          if (t === 'q') pilha.push(ctm.slice());
          else if (t === 'Q') ctm = pilha.pop() || [1, 0, 0, 1, 0, 0];
          else if (t === 'cm' && nums.length >= 6) {
            var n = nums.slice(-6), A = ctm;
            ctm = [n[0] * A[0] + n[1] * A[2], n[0] * A[1] + n[1] * A[3], n[2] * A[0] + n[3] * A[2], n[2] * A[1] + n[3] * A[3], n[4] * A[0] + n[5] * A[2] + A[4], n[4] * A[1] + n[5] * A[3] + A[5]];
          }
          else if (t === 'm' && nums.length >= 2) { cur = [['m', [tr(nums[nums.length - 2], nums[nums.length - 1])]]]; path.push(cur); }
          else if (t === 'l' && cur && nums.length >= 2) cur.push(['l', [tr(nums[nums.length - 2], nums[nums.length - 1])]]);
          else if ((t === 'c' || t === 'v' || t === 'y') && cur) {
            var k = t === 'c' ? 6 : 4, p = nums.slice(-k), ult = cur[cur.length - 1][1]; ult = ult[ult.length - 1];
            if (t === 'c') cur.push(['c', [tr(p[0], p[1]), tr(p[2], p[3]), tr(p[4], p[5])]]);
            else if (t === 'v') cur.push(['c', [ult, tr(p[0], p[1]), tr(p[2], p[3])]]);
            else cur.push(['c', [tr(p[0], p[1]), tr(p[2], p[3]), tr(p[2], p[3])]]);
          }
          else if (t === 're' && nums.length >= 4) {
            var r = nums.slice(-4);
            path.push([['m', [tr(r[0], r[1])]], ['l', [tr(r[0] + r[2], r[1])]], ['l', [tr(r[0] + r[2], r[1] + r[3])]], ['l', [tr(r[0], r[1] + r[3])]]]); cur = null;
          }
          else if (t === 'f' || t === 'F' || t === 'f*' || t === 'B' || t === 'B*' || t === 'b' || t === 'b*') {
            if (path.length) {
              var x0 = 1e9, y0 = 1e9, x1 = -1e9, y1 = -1e9;
              path.forEach(function (sp) { sp.forEach(function (op) { op[1].forEach(function (pt) { if (pt[0] < x0) x0 = pt[0]; if (pt[0] > x1) x1 = pt[0]; if (pt[1] < y0) y0 = pt[1]; if (pt[1] > y1) y1 = pt[1]; }); }); });
              if (x1 - x0 < 14 && y1 - y0 < 14 && x1 - x0 > 0.05 && y1 - y0 > 0.05) res.push({ bb: [x0, y0, x1, y1], path: path });
            }
            path = []; cur = null;
          }
          else if (t === 'n' || t === 'S' || t === 's') { path = []; cur = null; }
          if (!/^-?\d/.test(t)) nums = [];
        }
      });
      return res;
    }
    // rasteriza o glifo numa grade 12x16 (regra nonzero, 4x4 amostras por pixel)
    function rasterizar(g) {
      var x0 = g.bb[0], y0 = g.bb[1], w = Math.max(g.bb[2] - x0, 0.01), h = Math.max(g.bb[3] - y0, 0.01), ed = [];
      g.path.forEach(function (sp) {
        var pts = [];
        sp.forEach(function (op) {
          if (op[0] !== 'c') { pts.push(op[1][0]); return; }
          var a = pts[pts.length - 1] || op[1][0], b = op[1][0], c = op[1][1], d = op[1][2];
          for (var s = 1; s <= 8; s++) {
            var u = s / 8, v = 1 - u;
            pts.push([v * v * v * a[0] + 3 * v * v * u * b[0] + 3 * v * u * u * c[0] + u * u * u * d[0], v * v * v * a[1] + 3 * v * v * u * b[1] + 3 * v * u * u * c[1] + u * u * u * d[1]]);
          }
        });
        for (var i = 0; i < pts.length; i++) {
          var p = pts[i], q = pts[(i + 1) % pts.length];
          // y da grade cresce para baixo (topo do glifo = linha 0)
          ed.push([(p[0] - x0) / w * GW, (y0 + h - p[1]) / h * GH, (q[0] - x0) / w * GW, (y0 + h - q[1]) / h * GH]);
        }
      });
      var bits = new Array(GW * GH);
      for (var py = 0; py < GH; py++) for (var px = 0; px < GW; px++) {
        var cob = 0;
        for (var sy = 0; sy < 4; sy++) for (var sx = 0; sx < 4; sx++) {
          var X = px + (sx + 0.5) / 4, Y = py + (sy + 0.5) / 4, wn = 0;
          for (var e = 0; e < ed.length; e++) {
            var E = ed[e];
            if (E[1] <= Y) { if (E[3] > Y && (E[2] - E[0]) * (Y - E[1]) - (X - E[0]) * (E[3] - E[1]) > 0) wn++; }
            else if (E[3] <= Y && (E[2] - E[0]) * (Y - E[1]) - (X - E[0]) * (E[3] - E[1]) < 0) wn--;
          }
          if (wn !== 0) cob++;
        }
        bits[py * GW + px] = cob >= 7 ? 1 : 0;
      }
      return bits;
    }
    var tpl = null;
    function prepTpl() {
      if (tpl) return tpl;
      tpl = TEMPL.map(function (t) {
        var b = [], h = t[2];
        for (var i = 0; i < h.length; i++) { var v = parseInt(h[i], 16); b.push(v >> 3 & 1, v >> 2 & 1, v >> 1 & 1, v & 1); }
        return { c: t[0], asp: t[1], bits: b.slice(0, GW * GH) };
      });
      return tpl;
    }
    function classificar(g) {
      var bits = rasterizar(g), asp = (g.bb[2] - g.bb[0]) / Math.max(g.bb[3] - g.bb[1], 0.01), melhor = null, md = 1e9;
      prepTpl().forEach(function (t) {
        var d = 0; for (var i = 0; i < bits.length; i++) if (bits[i] !== t.bits[i]) d++;
        d += 40 * Math.abs(Math.log((asp + 0.05) / (t.asp + 0.05)));
        if (d < md) { md = d; melhor = t.c; }
      });
      return { c: melhor, d: md, bits: bits, asp: asp };
    }
    // texto em linhas (de cima para baixo), com espacos pelas distancias
    function texto(conteudos) {
      var gs = glifos(conteudos);
      if (gs.length < 20) return '';
      gs.forEach(function (g) { g.cls = classificar(g); g.h = g.bb[3] - g.bb[1]; });
      var hs = gs.map(function (g) { return g.h; }).sort(function (a, b) { return a - b; }), hMed = hs[Math.floor(hs.length / 2)] || 5;
      gs.sort(function (a, b) { return b.bb[1] - a.bb[1]; });
      var linhas = [];
      gs.forEach(function (g) {
        var base = g.bb[1], L = linhas.filter(function (l) { return Math.abs(l.base - base) < hMed * 0.45; })[0];
        if (L) L.gs.push(g); else linhas.push({ base: base, gs: [g] });
      });
      linhas.sort(function (a, b) { return b.base - a.base; });
      return linhas.map(function (L) {
        L.gs.sort(function (a, b) { return a.bb[0] - b.bb[0]; });
        var s = '', ant = null;
        L.gs.forEach(function (g) {
          if (ant && g.bb[0] - ant.bb[2] > Math.max(hMed, ant.h) * 0.45) s += ' ';
          s += g.cls.c; ant = g;
        });
        // em palavra MAIUSCULA, "l" e "I" (o OCR confunde)
        return s.replace(/[A-Za-z]+/g, function (w) { return /[A-Z].*[A-Z]/.test(w) && !/[a-km-z]/.test(w) ? w.replace(/l/g, 'I') : w; });
      }).join('\n');
    }
    return { glifos: glifos, rasterizar: rasterizar, classificar: classificar, texto: texto };
  }

  var TEMPL_OCR = [["C",0.898,"0f83fe706603c00c00c00c00c00c00c0060360378e3fc0f8"],["C",0.883,"0781fc3fe7cf707700e00e00e00e00e06e0ef1e7fc7f81f0"],["C",0.834,"0f81fe3fe70ff07e00e00e00e00e00e06f0770f7fe3fc0f8"],["C",0.854,"1f83fc70e606c02c00c00c00c00c00c03c0360670e3fc1f0"],["C",0.854,"0f81fc30e607e03c00c00c00c00c00c026036073063fc0f8"],["A",0.965,"0600700f00f009019819810830c3fc3fc606606606c03c03"],["A",0.948,"01c03c03c03e07e06e0ee0c61c61863fe3ff3ff707607e07"],["A",1.022,"0e00f00f01f01f81f819839c39c39c7fc7fe7fe606e07e07"],["A",0.98,"0600700f00f009019819819830c30c3fc7fe606606c03c03"],["A",0.915,"0600e00f00b01b019819831830c3fc3fc60e606406c03c03"],["I",0.138,"ffffffffffffffffffffffffffffffffffffffffffffffff"],["I",0.414,"03f07e07e07e0fc0fc1f81f81f83f03f03e07e07e0fc0fc0"],["I",0.213,"ffffffffffffffffffffffffffffffffffffffffffffffff"],["I",0.414,"03f03f07e07e07c0fc0fc1f81f81f83f03f07e07e07e0fc0"],["X",0.912,"60660630c30c1980f00f00600f00f019819c30c706606c03"],["X",0.935,"60770630c18c1980f00f00600f00f019819830c70e606e07"],["X",0.894,"60770630c18c1980f00f00600700f01d819c30c70e606c03"],["X",0.913,"60770630c38c1980d80f00600f00f019818c30c706606c03"],["E",0.79,"ffffffc00c00c00c00e00ffeffec00c00c00c00c00ffffff"],["E",0.966,"1ff3ff3ff3803803003fe7fe7fc700700600600ffcffcffc"],["E",0.761,"fffffffffe00e00e00ffeffeffee00e00e00e00fffffffff"],["E",0.744,"ffffffe00e00e00e00e00ffeffee00e00e00e00e00ffffff"],["E",0.756,"ffffffc00c00c00c00ffeffeffec00c00c00c00c00ffffff"],["O",0.949,"1f83fc70e606c03c03c03c03c03c03c03c0360670e3fc1f0"],["O",0.95,"0f81fc3fe78f707607e07e07e07e07e06e0ef1c7fc3f81e0"],["O",0.938,"1f03fc7fc70ee0fe07e07e07e07e07e07e0f70e7fe3fc1f0"],["O",0.938,"0f83fc7fe70e707e07e07e07e07e07e07f0770e7fe3fc0f8"],["O",0.933,"0781fc3fe78f707e07e07e07e07c07e07e0ee1e7fc7f83f0"],["N",0.825,"e03e03f03f03d83cc3cc3c63c63c33c33c1bc1fc0fc07c07"],["N",1.017,"3873873c73c73c67e67ee76e76e67e67c63ce3ce3ce1cc1c"],["N",0.805,"f07f07f87f87fc7fc7fe7ef7e77e7fe3fe3fe1fe0fe0fe07"],["N",0.782,"c03e03f03f03f83dc3cc3ce3c73c33c3bc1bc0fc0fc07c03"],["N",0.805,"e07f07f07f87fc7fc7fe7ee7ef7e77e3fe3fe1fe1fe0fe0f"],["M",0.965,"c03e07e07e07f0ff0fd0bd9bd9bd9bc93cf3cf3c63c63c63"],["M",1.172,"38738f38f38f78f79e69e69e6f66f66f6eeececceccccccc"],["M",0.978,"f0ff0ff0ff8ff9ff9ff9ff9bfdbffbef3ef3ef3ef3ef3e63"],["M",0.978,"f0ff0ff0ff1ff9ff9ff9fd9fdbfdffcf7cf7cf7cf7cf7c67"],["M",1,"e03e07e07f07f07f0fd0fd8bd9bc9bcd3cd3c73c73c63c63"],["F",0.72,"ffffffc00c00c00c00c00ffefffffec00c00c00c00c00c00"],["F",0.703,"ffffffe00e00e00e00e00ffeffce00e00e00e00e00e00e00"],["F",0.686,"ffffffe00e00e00e00e00e00ffffffe00e00e00e00e00e00"],["F",0.666,"ffffffc00c00c00c00e00ffeffec00c00c00c00c00c00c00"],["F",0.686,"ffffffc00c00c00c00c00c00ffffffc00c00c00c00c00c00"],["D",0.877,"ff0ffcc0ec06c07c03c03c03c03c03c03c06c0ec1cff8ff0"],["D",0.967,"1fc3fe3fe38738730730770770770770660e61effcff8ff0"],["D",0.848,"ff8ffcffee0ee0fe07e07e07e07e07e07e07e0effeffcff8"],["D",0.877,"ff0ff8c1cc0ec06c03c03c03c03c03c03c03c06c0effcff8"],["D",0.948,"3f83fc3fe38e38730770770770770760760ee1effcff8ff0"],["R",0.877,"ff8ffcc06c07c07c06c06ffeffcc38c18c1cc0cc0ec06c07"],["R",0.983,"1fe3ff3ff38738730730f7fe7fc7f8738618e1ce1ce0ee0e"],["R",0.913,"ff8ffcffee0ee0ee0ee1effcff8ff0e38e3ce1ce1ee0ee0f"],["R",0.854,"ff8ffcc0ec06c06c06c06c0effcff0c18c18c0cc0ec06c03"],["R",0.881,"ff8ffcc0cc06c06c06c0cff8ff0c70c38c18c0cc0ec06c07"],["L",0.632,"c00c00c00c00c00c00c00c00c00c00c00c00c00c00ffffff"],["L",0.759,"1e01c01c03c03c03c0380380780780780700700ffffffffe"],["L",0.696,"f00f00f00f00f00f00f00f00f00f00f00f00f00fffffffff"],["L",0.652,"e00e00e00e00e00e00e00e00e00e00e00e00e00e00ffffff"],["L",0.696,"e00e00e00e00e00e00e00e00e00e00e00e00e00fffffffff"],["1",0.62,"0e03e0760c60060060060060060060060060060060ffffff"],["1",0.38,"00f01f0ff7fffdfe1f01f01f01f01f01f01f01f01f01f01f"],["1",0.552,"00f01f07e3fe7fefbcc7c07c07c0780f80f80f00f01f01e0"],["1",0.45,"01f03f0ff3ffffffbfc3f03f03f03f03f03f03f03f03f03f"],["1",0.359,"00700f07f1fffcfc0f00f00f00f00f00f00f00f00f00f00f"],["0",0.67,"1f83fc70ee06e07c07c03c03c03c03c07e0760670e3fc1f8"],["0",0.712,"0780fe1fe3cf78f70f70ff0ff0ff0ef0ef1ef1c7f87f03e0"],["0",0.634,"1f03fc7fe71ef0ff0ff0ff0ff0ff0ff0ff0f70e7fe3fc1f8"],["0",0.637,"0f83fc70e606e07e07e07e07e07e07e07e07e0670e79c1f8"],["0",0.639,"1f83fc70e607e03e03e03e03e03e03e03e0360770e3fc0f8"],["4",0.729,"01c03c03c06c0ec0cc18c30c70c60ce1cfff01c00c00c00c"],["4",0.742,"00700f01f03e07e07e0ee1de39c79cffffffffe038038038"],["4",0.715,"01c03c07c07c0fc1fc1dc39c71cf1cfffffffff01c01c01c"],["4",0.697,"0180180380780f80d8198318618618ffffff01c018018018"],["4",0.703,"00c01c03c07c0fc0dc19c31c71ce1cffffff01c01c01c01c"],["-",3,"ffffffffffffffffffffffffffffffffffffffffffffffff"],["-",2.278,"7ff7ff7ff7ff7ff7ff7ff7fe7feffeffeffeffeffeffeffe"],["-",2.429,"ffffffffffffffffffffffffffffffffffffffffffffffff"],["-",2.182,"7ff7ff7ff7ff7ff7ffffffffffffffffeffeffeffeffeffe"],["e",0.822,"1f83fc78e706e07e03e03ffffffe00e00e0260778e3fe1f8"],["e",1.097,"07006006006046276effffff1f80f01f01f819839c38c108"],["e",0.909,"0f81fe3fe7cf787f07f07ffffffffee00f0ef1e7fc3f81f0"],["e",0.875,"0f01f83fc70ee06c07fffffffffc00c00e0760e79e3fc1f8"],["e",0.854,"1f83fc70e606c07c03ffffffc00c00c00e0060670e3fc1f8"],["d",0.594,"0030030030033f37ff607e07c03c03c03c07e0760f7ff3f3"],["d",0.848,"00700700700e1ee3fe7fe71ee1ce1ce1ce1ce3cf787f83f8"],["d",0.637,"0070070070071f73ff70f607e07e07e07e07e077073df1ff"],["d",0.605,"0070070070071f771f60fe07e07c07c07c07e07e0f7fb3e3"],["d",0.618,"0030030030031f33ff70f607e03c03c03e036077073ff0f9"],["/",0.351,"00700e00e01c01c0380780700f00e01e01c03c0780780f00"],["/",0.617,"00700e00e01c0180380700700e00e01c0180380700700e00"],["/",0.375,"00f00e01e01c0380380700700e01e01c0380380700700e00"],["/",0.388,"00f00e01e01c03c0380780f00f01e01c03c0380780700f00"],["/",0.376,"00700e00e01c01c0380780700e00e01c01c0380780700f00"],["B",0.794,"ff8ffcc0ec06c06c0effcff8ffec07c03c03c03c07ffeffc"],["B",0.948,"1fc3fe3ff38738738739e7fc7fe7fe70760760effeffcff8"],["B",0.848,"ff8ffcffee0ee0ee0effcffcffee0fe07e07e0fffeffeffc"],["B",0.745,"ff0ffcc0ec06c06c06c1cffcffec07c07c07c07c06ffeff8"],["B",0.931,"3fe3fe3ff3873873077fe7fc7fe70e707607e0effeffcff8"],["n",0.776,"c7cdfefcff07e07e07c07c07c07c07c07c07c07c07c07c07"],["n",1.046,"39e3be3ff3ef3c738778770f70e70e70e70ef0ef1ee1ce1c"],["n",0.778,"c7ccfed07e07e03e03e03e03e03e03e03e03e03e03e03e03"],["n",0.776,"efeffef07e07e07e07e07e07e07e07e07e07e07e07e07e07"],["n",0.778,"cfcdfef0ff07e03e03c03c03c03c03c03c03c03c03c03c03"],["i",0.36,"07f0ff1f01f0ffffff1f01f01f01f01f01f01f01f01f01f0"],["i",0.106,"fffffffff000ffffffffffffffffffffffffffffffffffff"],["i",0.414,"03f03f07e00007c0fc0fc1f81f83f83f03f07e07e07e0fc0"],["i",0.143,"ffffff000000ffffffffffffffffffffffffffffffffffff"],["i",0.36,"07f0fd0f00f0ffffff0f00f00f00f00f00f00f00f00f00f0"],["c",0.751,"0f83fe78e707e03e00c00c00c00e00e00e0370778e3fc0f8"],["c",0.932,"0781fe3fe7cf78f707f00f00f00f00f0ef1ef3c7fc7f81f0"],["c",0.83,"0f83fc79ef0ee07c00c00c00c00c00c07e0760770e3fc1f8"],["c",0.815,"1f83fc70e606e06e00e00e00e00e00e00e0760670e3fc1f8"],["c",0.909,"0fc1fe3fe7cf787f00f00f00e00e00e0ef1efbe7fc3f81e0"],["r",0.443,"f0ff3ff7dfe0fc0f80f80f80f80f80f80f80f80f80f80f80"],["r",0.837,"1ef1df3fe3fe3f03e03c03c0780780780780780f00f00f00"],["r",0.528,"e3eeffffefc0f00f00f00e00e00e00e00e00e00e00e00e00"],["r",0.474,"f1ff3ffff7e0780780700700700700700700700700700700"],["r",0.444,"f3ff7fffcf80f80f80f00f00f00f00f00f00f00f00f00f00"],["o",0.857,"1f83fc78e706e07e07e07e07e07e07e07e0770678e3fc1f8"],["o",1,"0f81fc3fe78f70ff07f07e07e0fe0fe0ef1efbc7fc3f81f0"],["o",0.875,"0f01fc3fe70ee07e03c03c03c03c03e03e0770778e3fc1f0"],["o",0.854,"1f83fc70ee06e07c03c03c03c03c03c03e07e0670e7fc1f8"],["o",0.916,"1f03f879c70ee06e07c03c03c03c03e07e0770e70e3fc1f8"],["g",0.604,"1e33ff60fe07e07e07e07e07e0770f3f70070077073fe1f8"],["g",0.594,"3f379f60fe07c03c03c03c03e0760f7fb1e300360779e3fc"],["g",0.628,"1f33ff707607c03c03c03e07e0770f3ff0e3007e067fe3fc"],["g",0.58,"3f37ff60fe07c07c03c03c07e07f0f7fb0030076067fe1f8"],["g",0.614,"1f33ff707607e03e03e03e0360779f3ff0034036073fe1f8"],["a",0.893,"1f03f871c60c00c00c1fc7fc70ce0cc0cc0cc1ce3e7ef3c3"],["a",0.887,"07c1fe3ff3cf38700707f3ff7fff8ff0ef1ef1effe7fe3ce"],["a",0.844,"1f83fe70ee07e0700701f3ff7f7f07c07c07e0ff3f7f73e3"],["a",0.877,"1f83fc7fe60ee0600601e1fe7f6f06e06c0ec0ee1e7f63e3"],["a",0.875,"1f83fc3fe70660700701f1ff7fff07e07e07e0fe1f7ff3e3"],["t",0.393,"0f00f00f0fff3f01f01f01f01f01f01f01f01f01f01ff07f"],["t",0.438,"00c03c0f81f8fffffeffe3e03e07e07e07c0fc0fe0ff87f8"],["t",0.357,"0201e01e01e0ffeffe1e01e01e01e01e01e01e01f01fe07f"],["t",0.395,"0c01c01c0ffeffe1c01c01c01c01c01c01c01c01e01ff0ff"],["t",0.394,"0e01e01e0ffeffe3e03e03e03e03e03e03e03e03e01ff0ff"],["P",0.794,"ff8ffec07c07c03c03c07c0effeff8c00c00c00c00c00c00"],["P",0.931,"3fe3fe3ff38738738770f7fe7fc7f8700700e00e00e00e00"],["P",0.738,"ff8ffec07c07c03c03c07ffeffcff0c00c00c00c00c00c00"],["P",0.761,"ffcffec07c03c03c03c07c1effcfc0c00c00c00c00c00c00"],["P",0.742,"ff8ffec06c03c03c03c03c07ffeff8c00c00c00c00c00c00"],["J",0.601,"03f03f007007007007007007007007007207e0778e7fc1f8"],["J",0.78,"00700f00f00e00e00e00e01e01c01c01ce3ce38ff8ff07e0"],["J",0.531,"007007007007007007007007007007007e07e07e0f7fe3f8"],["J",0.572,"07f03f007007007007007007007007007007e077077fe1fc"],["J",0.536,"007007007007007007007007007007007e07e0ff1e7fc3f0"],["u",0.776,"c03c03c03c03c03c03c03c03c03c03c07c07e07f0f7fb3f3"],["u",1.046,"38738f78f70f70e70e70e70ef1ef1ee1ce3cf7cffc7dc79c"],["u",0.817,"e07e07e07e07e07e07e07e07e07e07e07e07e0f73f7f71e3"],["u",0.776,"c07c07c07c07c07c07c07c07c07c07c07e07e0ffff7f33e3"],["u",0.778,"e03e03e03e03e03e03e03e03e03e03e07e07e0f7ff7fb3e3"],["m",1.293,"9cebdfcf3c63c63c63863863863863863863863863863863"],["m",1.581,"2e67ef7ff773773673663667667667e66e66e66c66ce6ce6"],["m",1.296,"9cefdfeffc73c63c61c61c61c61c61c61c61c61c61c61c61"],["m",1.325,"98cfdefffc63c63c63c63c63c63c63c63c63c63c63c63c63"],["m",1.323,"98efdfeffc63c63c61c61861861861861861861861861861"],["s",0.815,"1fc3fe706606e007003e01fc0fe00f007003c036073fe1f8"],["s",0.979,"07c1fe3ff38f3843c03f83fc1fe07e01ef0ef1e7fe3f81f0"],["s",0.802,"1f87fc71ee0ee06e007e03f81fe01e007c07e0770e7fe1f8"],["s",0.78,"1f83fe70ee07e00f007803f80fe01f007007c07f0f7fe3fc"],["s",0.778,"3fc7fe607e03e00f007e03fc0fe00f007403e03f077fe1f8"],["V",0.943,"c03c0360660660630c30c30c1181981980b00f00f0060060"],["V",0.949,"e07e06e0ee0e61c61c7387387307707607e03e03c03c0380"],["V",0.913,"c03e0360660660630430c30c1881981980900d00f0060060"],["V",0.941,"c03c0340260660620430c30c1081981980900f00f0060060"],["l",0.14,"ffffffffffffffffffffffffffffffffffffffffffffffff"],["l",0.397,"03f03e07e07e0fc0fc0fc1f81f83f03f03f07e07e07c0fc0"],["(",0.296,"01e0781f03c0780780f80f80f80f807807803c00f007801e"],["(",0.284,"01e0f81e03c0780f00f00f00f00f00f007803c01f007801e"],["(",0.279,"01e0781f03c0780780f00f00f00f00f807803c01e007801e"],["(",0.278,"01e0781f03e07c0780f80f80f80f807807c03e00f007801e"],["T",0.8,"ffffff060060060060060060060060060060060060060060"],["T",0.828,"ffffffffe0e00e00e01e01c01c01c01c03c03c0380380380"],["T",0.783,"fffffffff0f00f00f00f00f00f00f00f00f00f00f00f00f0"],["p",0.604,"cfcffee07e07e07c03c03e07e07f0edfecf8c00c00c00c00"],["p",0.831,"19c1fe3ff3c738738738778778e7de7fc778700e00e00e00"],["p",0.638,"cf8ffcf0ee06c07c07c07c07e07e0effcef8e00e00e00e00"],["p",0.611,"efcf9ee07e07e07e07e07e07e07e06ffcef8e00e00e00e00"],["p",0.618,"df8fbcf0ee07c07c07c07c07e07e0effcdf8c00c00c00c00"],[":",0.161,"fffffffff000000000000000000000000000000fffffffff"],[":",0.475,"07f07f07e0fe0000000000000000000000007f07f07f0fe0"],[":",0.185,"fffffffff000000000000000000000000000ffffffffffff"],[":",0.185,"ffffffffffff000000000000000000000000000fffffffff"],[":",0.202,"fffffffff000000000000000000000000000000fffffffff"],[")",0.277,"7801e00f803c01e01f00f00f00f00f01f01e03c0f81e0780"],[")",0.304,"7c01e007803c01e01e00f00f00f00f01e01e03c0781f07c0"],[")",0.278,"7801e00f007c03e01e00f00f00f00f01e03e07c0f81e0780"],["b",0.622,"e00e00e00e00e78ffef06e07e07e07e07e07e07f06f9eef8"],["b",0.78,"1c01c01c03c03fc3fe3cf38778770770770f78effeefce70"],["b",0.595,"c00c00c00c00cfcffee07e07c03c03c03c03e07f0effec7c"],["b",0.618,"c00c00c00c00df8ffcf0ee07c07c03c03c07e07e0effc9f8"],["b",0.616,"e00e00e00e00ef8ffcf0ee07e03e03e03e03e07e0effccf8"],["S",0.806,"1f83fe6066026007007c01f807e007003003e037077fe1f8"],["S",0.835,"0fc1fe3fe3873873c03e01f80fc03ec0ee0ee1effc7f81f0"],["S",0.771,"1f87fc7fef0fe0ff807f03fc1ff01f607e07f077ff7fe1f8"],["S",0.75,"0f03fc70ee07e036007c03f807e00f803c03e037063fc1f8"],["S",0.771,"1f83fc70e6064066007c03f807e00e007c03c036077fe1fc"],["v",0.964,"e07e0760660670e30c30c39c39c1981981f80f00f00f0060"],["v",0.914,"e07e0760660e70e30c31c39c1981b81f80f00f00f00f0060"],["v",0.915,"c03e0760660670e30c30c30c39c1981981980f00f00f00f0"],["v",0.912,"e07e0760670670e30c38c39c1981d81d80f00f00f00f0060"],["U",0.827,"c03c03c03c03c03c03c03c03c03c03c03c03e0760e3fc1f8"],["U",0.933,"30770770770670e70e60ee0ee0ee0ce1ce1ce3cff87f03e0"],["U",0.766,"c03c03c03c03c03c03c03c03c03c03c03c03e07f067fe1f8"],["U",0.915,"30770770770770670ee0ee0ee0ee0ee0ce1ce1cff87f83e0"],["8",0.66,"1f87de606e07e0760639e1f870ee07c03c03e07e077fe1f8"],["8",0.695,"0fc1fe3ff38738738f1fe3fc7fcf0ef0ee0ef1effc7fc3f0"],["8",0.648,"1f87fc79ef0ef0e71e3fc3fc7fef0ff0ff0ff0f7fe7fe1f8"],["8",0.652,"1f83fc70e60660670e3fc3fc70ee07e03e03e0770e3fc1f8"],["8",0.637,"1f83fc70ee06e0660e3fc3f879ee07c07c07e07e077de1f8"],["7",0.654,"ffffff00600e01c0180380300700600e00e00c01c01c01c0"],["7",0.702,"ffffffffe01c0380780f00e01e01c03c0380780700700f00"],["7",0.677,"fffffffff01e03c0380780700f00e01e01e01c03c03c03c0"],["7",0.653,"ffffff00e01c0180380700600e00c01c01c0180180380380"],["7",0.668,"ffffff00e00c01c0380380700600e00c01c01c01c0180180"],["2",0.652,"1f87fee06e0700700700e00c0380701e0380700e00ffffff"],["2",0.724,"0fc1fe3ff3c738700f00e01e03c0780f01e03c07fe7feffc"],["2",0.668,"1f83fc70e60760300300700e01c0380f01c03807007fffff"],["2",0.681,"1fc3fe7ff70f70700f00f01e03c0f81f03e07c07ffffffff"],["2",0.647,"1fc7fe707e0760300700600e01c0700e01c0780e00ffffff"],["6",0.659,"1f83dc706600e00e70dfcf0ee07c07c03e0760770e3fe0f8"],["6",0.678,"07c1fe3ff3877807f0ffcfdef0ef0ee0ee1ef1e7fc7f83f0"],["6",0.662,"0f83fc7fe78ef00f00ffcffef8ff0ff07f0778f7fe3fc1f8"],["6",0.64,"0f83fe70e607e00c00cfcf9ef07e03e03e036077063fe1f8"],["6",0.653,"0f83fc30e607600e20dfcffee06e07e07e0760770e3fc0f8"],[",",0.44,"fffffffffffffffffffff07f07e07e0fc0fc1fc3f83f07e0"],[",",0.436,"3ff3ff3ff3ff3ff3ff01f03f03f03f07f0fe3fc7f83e0180"],[",",0.374,"ffffffffffffffffff03f03f03f07f07f0fe3f8ff07e0300"],[",",0.374,"fffffffffffffffffffff03f03f07f07f0ff0fe1fc3f87f0"],[",",0.436,"fffffffffffffffffffff01f03f03f07f0fe3fc7f83e0180"],["9",0.645,"1f83fc60ee06e07c07e07e0771f3f300700640e61c7f81f0"],["9",0.695,"0f81fc3fe78f70770770f70f7ff3ff0fe01ef1cffc7f83e0"],["9",0.648,"1f87fc7fef1ef0ff0ff0ff1f7ff3ff00f00ff1e7fe3fc1f0"],["9",0.639,"1f87dc706e07e07e07e07e077ff3fb0e300760760e7fc1f0"],["9",0.667,"1f839c706e07c07c07e0760779f3f3007007e0660e3fc1f0"],["5",0.682,"7fe7fe6006006006007fc7fe607007003003e0770e7fc1f8"],["5",0.724,"1ff1ff1fe3c03803f83fc79e00e00e00ee0ef1cffc7f83f0"],["5",0.657,"3fe3fe7fe7807007f87fefbe60f00f00fe0ff0f7fe3fc1f8"],["5",0.643,"3fe3fe3007006006f87fee0e007003003c03e0770e3fc1f8"],["5",0.666,"3fe3fe3007006006707fc70e607007007407e07e0e7fc1f8"],["Z",0.802,"7ff7ff00600c01c0180300700e00c0180380700600ffffff"],["Z",0.897,"3ff3ff3ff01e01c03c0780f00e01e03c0380780ffeffeffe"],["Z",0.8,"7fe7fe00c00c0180300700600c01c0180300600600ffffff"],[".",0.875,"ffffffffffffffffffffffffffffffffffffffffffffffff"],[".",1.266,"3ff3ff3ff3ff3fe3fe7fe7fe7fe7fe7fc7fcffcffcffcffc"],[".",1.175,"3ff3ff7ff7ff7ff7fe7fe7fe7fe7fe7feffeffeffeffcffc"],[".",1.273,"3ff3ff3ff3ff3ff3ff7fe7fe7fe7fe7fe7feffeffeffeffc"],[".",1.273,"3ff7ff7ff7ff7fe7fe7fe7fe7fe7feffcffcffcffcffcffc"],["3",0.659,"1f87fe606e0700700601c0f80fc00e007003e07f077fe1f8"],["3",0.662,"1f83fc7fef1e01e01e07c0fc01e00f00ff0ff0f7fe3fc1f0"],["3",0.654,"1f03fc70e60e40e00e01c07c01e007007407e0760e3fc1f8"],["3",0.646,"1f87bc60ee0600600e03c0fc00e007007c03e07e067fc3f8"],["3",0.668,"1f83fc60ee0600600600e0f80fc006007007e076063fc1f8"],["h",0.583,"e00e00e00e00efcfdee07e07e07e07e07e07e07e07e07e07"],["G",0.938,"0f83fc70e603c00c00c00c00c3fc1fc03c036037073fe0f8"],["G",0.95,"0781fc3fe387707600e00e3ee3ee3ee0ee0ee0e7fe7fc3f0"],["G",0.933,"0fc1fe3fe707707e00e00e3ee3fc3ee06e0ee0e7fe3fc1f0"],["G",0.896,"0f81fc30e603603c00c00c00c1fc1fc03e036037073fe0fc"],["G",0.896,"0f83fc706606603c00c00c00c3fc1fc03c036033071fe0f8"],["H",0.805,"c03c03c03c03c03c03c07ffffffc03c03c03c03c03c03c03"],["H",0.783,"c03c03c03c03c03c03ffffffc03c03c03c03c03c03c03c03"],["w",1.501,"c67c67ce6ce6ce6ceedecdecfbc7bc738738738738730630"],["w",1.423,"c63c63c634624726f66f66f669629439c39c39c39c39c198"],["w",1.393,"c63c63c63c624724f26f66f669669429439c39c39c39c308"]];
  var ocrPdf = null;
  function ocr() { return ocrPdf || (ocrPdf = ocrCriar(TEMPL_OCR)); }

  async function textoPdf(u8) {
    var bin = u8str(u8), out = [], pos = 0, conteudos = [];
    while (true) {
      var s = bin.indexOf('stream', pos); if (s < 0) break;
      if (bin.slice(s - 3, s) === 'end') { pos = s + 6; continue; }
      var ini = s + 6; if (bin[ini] === '\r') ini++; if (bin[ini] === '\n') ini++;
      var fim = bin.indexOf('endstream', ini); if (fim < 0) break;
      var dic = bin.slice(Math.max(0, bin.lastIndexOf('obj', s)), s);
      pos = fim + 9;
      if (/\/Subtype\s*\/Image|\/FontFile|\/Length1/.test(dic)) continue;
      // tira a quebra de linha antes do "endstream": o Chrome descarta o fim do texto se sobrar lixo depois dos dados
      var fimD = fim, lenD = /\/Length\s+(\d+)(?!\s+\d+\s+R)/.exec(dic);
      if (lenD && ini + (+lenD[1]) <= fim) fimD = ini + (+lenD[1]);
      else while (fimD > ini && /[\r\n ]/.test(bin[fimD - 1])) fimD--;
      var dados = u8.subarray(ini, fimD), txt;
      if (/ASCII85Decode/.test(dic)) dados = a85(bin.slice(ini, fimD));
      txt = /FlateDecode/.test(dic) ? u8str(await inflar(dados)) : u8str(dados);
      conteudos.push(txt);
      var re = /\((?:\\[\s\S]|[^\\)])*\)/g, m, linha = [];
      while ((m = re.exec(txt))) {
        linha.push(m[0].slice(1, -1).replace(/\\([0-7]{1,3}|[\s\S])/g, function (x, c) {
          if (/^[0-7]/.test(c)) return String.fromCharCode(parseInt(c, 8));
          return { n: '\n', r: '\r', t: '\t', b: '\b', f: '\f' }[c] || c;
        }));
      }
      out.push(linha.join(' '));
    }
    var texto = out.join('\n');
    // sem texto de verdade: tenta ler os contornos das letras
    if (texto.replace(/[^A-Za-z0-9]/g, '').length < 40 && conteudos.length) {
      try { var o = ocr().texto(conteudos); if (o) return o; } catch (e) {}
    }
    return texto;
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
    ultimoUpload = j;
    return j.ServerRelativeUrl || '';
  }
  var ultimoUpload = null;
  // a pasta de destino e mesmo a da PD? (a PD tem que estar nela)
  async function conferirPasta(l) {
    var arqs = await arquivosDe(l.anoId);
    if (!arqs.some(function (f) { return String(f.UniqueId).toLowerCase() === String(l.chave).toLowerCase(); }))
      throw new Error('a pasta de destino não é a da PD de ' + l.titulo + ' (a PD não está nela) – nada foi enviado');
  }
  // links para abrir no SharePoint
  // links sem espaco nem parenteses (o Teams/Outlook cortam o link nesses caracteres)
  function encLink(s) { return encodeURIComponent(s).replace(/[()'!*]/g, function (c) { return '%' + c.charCodeAt(0).toString(16).toUpperCase(); }); }
  function linkPasta(p) {
    if (!p) return '';
    var lib = p.split('/').slice(0, 4).map(encLink).join('/');
    return location.origin + lib + '/Forms/AllItems.aspx?id=' + encLink(p);
  }
  function linkArquivo(p) { return p ? location.origin + p.split('/').map(encLink).join('/') + '?web=1' : ''; }
  // envia a guia para a pasta do ano da PD e guarda o registro com os links
  var enviadas = [];
  // opts.forcar: a pessoa ja viu a diferenca e confirmou
  async function salvarGuia(l, u8, opts) {
    if (!(opts && opts.forcar)) {
      var cf = await conferirPdf(l, u8);
      if (cf.prob.length) throw new Error('a guia não bate com a PD (' + cf.prob.join('; ') + ') – nada foi enviado');
    }
    await conferirPasta(l);
    if (l.substitui && !l.substitui.feito) {
      // a guia nova ja foi conferida (processo e valor certos): a errada sai e a certa entra no lugar.
      // Se a errada e de outra pessoa e a pasta dela ainda nao tem guia do mes, ela vai para la; senao, Lixeira.
      var dst = l.substitui.destino;
      if (dst) {
        try {
          if (vagaLivre(await arquivosDe(dst.a.UniqueId), dst)) {
            await subir(dst.a.UniqueId, nomeGuia(dst.f.Name), await baixarArquivo(l.substitui.id));
            l.substitui.movidaPara = pessoaDe(dst.f.Name);
          }
        } catch (e) {}
      }
      await lixeira(l.substitui.id);
      l.substitui.feito = true;
    }
    var arq;
    try { ultimoUpload = null; arq = await subir(l.anoId, l.guia, u8); }
    catch (e) { if (l.substitui) e.message += ' (a guia errada já foi para a Lixeira do SharePoint)'; throw e; }
    var pasta = arq ? arq.slice(0, arq.lastIndexOf('/')) : l.anoUrl;
    // conferencia depois de subir: o arquivo ficou na pasta da PD e e igual ao que foi enviado
    var posProb = '';
    if (l.anoUrl && pasta && pasta.toLowerCase() !== l.anoUrl.toLowerCase()) posProb = 'o arquivo foi parar em outra pasta (' + pasta.split('/').slice(-2).join(' / ') + ')';
    else if (ultimoUpload && ultimoUpload.UniqueId) {
      try { var volta = await baixarArquivo(ultimoUpload.UniqueId); if (volta.length !== u8.length) posProb = 'o arquivo no SharePoint ficou diferente do enviado'; } catch (e) {}
    }
    l.sel = false; l.gerada = true; l.arqUrl = arq || ''; l.pastaUrl = pasta;
    enviadas.push({ titulo: l.titulo, proc: l.proc, comp: l.comp.mm + '/' + l.comp.aaaa, valor: l.valor, nome: l.guia, pasta: pasta, arq: arq });
    registrar('subiu', l, { arq: arq || '', pasta: pasta, obs: l.substitui ? 'substituiu a guia errada' + (l.substitui.movidaPara ? ' (foi para a pasta de ' + l.substitui.movidaPara + ')' : ' (foi para a Lixeira)') : '' });
    if (posProb) { status(l, '⚠ Guia enviada, mas a conferência depois do envio falhou: ' + posProb + ' – abra e confira', 'er'); atualizaEnviadas(); return; }
    status(l, '✔ Guia salva e conferida na pasta da PD' + (l.substitui ? ' (substituiu a errada' + (l.substitui.movidaPara ? ', que foi para a pasta de ' + l.substitui.movidaPara : ', que foi para a Lixeira') + ')' : ''), 'ok');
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
  // numero da PD com as variacoes que aparecem: 2026PD05362, 2026PD5362, 2026PD005362, 2026 PD 05362, 206PD05362
  var RE_PD = /(?:20\d{2}|(?<!\d)2\d{2})[\s.\-_]*PD[\s.\-_]*\d{4,6}(?!\d)/i;
  var RE_GUIA = /\bgu(ia|ai)s?(?![a-z])/i, RE_VINC = /v[iíìî]nc[a-zíìîúû]*[^a-z\d]{0,4}\d(?!\d)|\d\s*[ºª°]?\s*v[iíìî]nc[a-zíìîúû]*/i;
  // parte do nome depois do processo e do que esta entre parenteses: "11 2026 - Vinc 1 - R$ 599,19 - 2026PD14072"
  function cauda(nome) {
    var s = String(nome).normalize('NFC').replace(/\.pdf$/i, '').replace(/[\u2013\u2014]/g, '-'), m = RE_PROC.exec(s);
    var t = (m ? s.slice(m.index + m[0].length) : s).replace(/\(?\s*\bRP\s*\)/gi, ' ');
    function marca(x) { return RE_PD.test(x) || RE_GUIA.test(x) || /compro/i.test(x); }
    // "(06 2025 - R$ 9.000,00)" do processo: o que interessa vem depois dele
    var gr = /^[\s\S]*\([^()]*(?:\d{4}|,\d{2})[^()]*\)/.exec(t), fim = gr ? t.slice(gr[0].length) : ''; if (gr && /20\d{2}/.test(fim) && marca(fim)) t = fim;
    for (var i = 0; i < 3; i++) t = t.replace(/\([^()]*\)/g, ' ');
    // parentese solto: so corta se a PD/Guia continuar no que sobra
    var c = t.replace(/^.*\)/, ' '); if (c !== t && (marca(c) || !marca(t))) t = c;
    c = t.replace(/\([^()]*$/, ' '); if (marca(c) || !marca(t)) t = c;
    return t.replace(/[()]/g, ' ').replace(/\s+/g, ' ');
  }
  // vinculo (1, 2, 3…), em qualquer lugar do nome
  function vincDe(nome) { var m = RE_VINC.exec(String(nome).normalize('NFC')); return m ? digitos(m[0]) : ''; }
  function competencia(nome) {
    var t = cauda(nome).replace(RE_PD, ' ').replace(new RegExp(RE_VINC.source, 'gi'), ' ');
    var mc = /(?:^|\D)(0[1-9]|1[0-3])\s*[-\/.]?\s*(20\d{2})(?!\d)/.exec(t); if (!mc) return null;
    var resto = t.slice(mc.index + mc[0].length), V = '(?<![\\d.,])(\\d{1,3}(?:\\.\\d{3})+|\\d+)(?:,(\\d{1,2})\\d?|\\.(\\d{1,2}))(?![.,]?\\d)';
    var mv = new RegExp('R\\$\\s*' + V).exec(resto) || new RegExp(V).exec(resto); if (!mv) return null;
    return { mm: mc[1], aaaa: mc[2], valor: mv[1].replace(/\./g, '').replace(/\B(?=(\d{3})+(?!\d))/g, '.') + ',' + ((mv[2] || mv[3]) + '0').slice(0, 2), vinc: vincDe(nome) };
  }
  function ehPD(nome) { var t = cauda(nome); return RE_PD.test(t) && !/compro/i.test(t) && !RE_GUIA.test(t) && !/anulad|cancelad/i.test(nome) && /\.pdf$/i.test(nome); }
  function ehGuia(nome) { return RE_GUIA.test(cauda(nome)); }
  // nome da guia = nome da PD trocando o numero dela por "Guia". O vinculo e o (RP) continuam no nome.
  function nomeGuia(pd) {
    var s = String(pd).normalize('NFC').replace(/\.pdf$/i, ''), m = RE_PD.exec(s);
    if (!m) return s + ' - Guia.pdf';
    var antes = s.slice(0, m.index).replace(/[\s\-\u2013]+$/, ''), depois = s.slice(m.index + m[0].length);
    var rp = /\(\s*RP\b|\bRP\s*\)/i.test(depois), v = RE_VINC.exec(depois);
    if (!competencia(antes + '.pdf') && competencia(pd)) antes += ' ' + depois.replace(/\(?\s*RP\s*\)/i, '').replace(/^[\s\-]+|[\s\-]+$/g, '');
    else if (v) antes += ' - ' + v[0].trim();
    return antes + ' - Guia' + (rp ? ' (RP)' : '') + '.pdf';
  }
  // a guia (nome e competencia lida nele) e desta PD? Com vinculo, cada vinculo tem a sua guia no mes.
  function guiaDaPD(nomeG, kg, k, esperado) {
    if (normNome(nomeG) === normNome(esperado)) return true;
    if (!kg || kg.mm !== k.mm || kg.aaaa !== k.aaaa) return false;
    if (kg.vinc && k.vinc) return kg.vinc === k.vinc;
    if (kg.vinc || k.vinc) return digitos(kg.valor) === digitos(k.valor);
    return true;
  }
  function tit(l) { return l.titulo + (l.vinc ? ' (Vinc ' + l.vinc + ')' : ''); }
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
    var cache = lerLS('gdj_ids5', {}) || {};
    if (cache[fileId] && (cache[fileId].id || cache[fileId].caixa)) return cache[fileId];
    var txt = await textoPdf(await baixarArquivo(fileId));
    // ID do BB; em guia "impressa" (lida por OCR) o "I" pode sair torto: aceita tambem "...D Nr. <18 digitos>" e um numero 08 + 16 digitos
    var m = /\b[I1l]D(?:\s*Nr\.?)?\s*:?\s*(\d{15,19})\b/i.exec(txt) || /D\s*Nr\.?\s*:?\s*(\d{18})\b/.exec(txt) || /\b(08\d{16})\b/.exec(txt);
    // guia da CAIXA tambem tem "ID" (para TED), entao o banco vem antes do ID
    var bb = /\b001-9\b|BANCO DO BRASIL/i.test(txt);
    var caixa = /\b104-0\b|CAIXA ECON/i.test(txt) && !(bb && m);
    if (!m && !caixa && !bb) caixa = await maeEhCaixaPelaBusca(fileId);
    var tipo = /TRIBUNAL REGIONAL DO TRABALHO|TRT\s+\d|JUSTI[ÇC]A DO TRABALHO|VARA DO TRABALHO/i.test(txt) ? 'T'
      : /JUSTI[ÇC]A FEDERAL|TRIBUNAL REGIONAL FEDERAL|\bTRF\b|SE[ÇC][ÃA]O JUDICI[ÁA]RIA/i.test(txt) ? 'F'
      : /TRIBUNAL DE JUSTI[ÇC]A|JUSTI[ÇC]A DO ESTADO/i.test(txt) ? 'E' : '';
    var procs = [];
    (txt.match(/\d{7}\s*-\s*\d{2}\s*\.\s*\d{4}\s*\.\s*\d\s*\.\s*\d{2}\s*\.\s*\d{4}|\d{4}\.\d{3}\.\d{6}-\d|\b\d{20}\b/g) || []).forEach(function (x) { x = digitos(x); if (procs.indexOf(x) < 0 && procs.length < 6) procs.push(x); });
    var res = { id: m && !caixa ? m[1] : '', tipo: tipo, caixa: caixa, procs: procs };
    if (caixa) {
      // conta e n. do documento (ID para TED) escritos na guia mae da CAIXA
      var mc = /txtConta\s+(\d{4})\.(\d{3})\.(\d{8})-(\d)/.exec(txt) || /CONTA\s*:?\s*(\d{4})\.(\d{3})\.(\d{8})-(\d)/i.exec(txt);
      if (mc) res.conta = { ag: mc[1], op: mc[2], nu: mc[3], dv: mc[4] };
      var md = /txtTedJudicialId\s+(\d{15,20})/.exec(txt) || /\b[lI1]D\s*:\s*(\d{15,20})/.exec(txt);
      if (md) res.doc = md[1];
    }
    if (res.id || res.caixa) { cache[fileId] = res; gravarLS('gdj_ids5', cache); }
    return res;
  }

  // ---------- conteudo das guias (para conferir se a guia e mesmo daquela PD) ----------
  function valorDeCentavos(s) {
    var n = parseInt(s, 10); if (!(n > 0)) return '';
    var r = String(n); while (r.length < 3) r = '0' + r;
    return r.slice(0, -2).replace(/\B(?=(\d{3})+(?!\d))/g, '.') + ',' + r.slice(-2);
  }
  // le processo, valor, ID e nomes escritos na guia (BB ou CAIXA)
  function infoGuia(txt) {
    var g = { banco: '', proc: '', procTxt: '', valor: '', id: '', conta: '', partes: '', legivel: false };
    var t = String(txt || '').replace(/\s+/g, ' ');
    var mb = /Processo:\s*(.+?)\s+-\s+ID\s*(\d{15,19})/i.exec(t);
    if (mb) {
      g.banco = 'BB'; g.procTxt = mb[1].trim(); g.id = mb[2];
      var pt = /^(.*?)\bProcesso:/i.exec(t); g.partes = pt ? pt[1].slice(-250) : '';
    } else if (/txtProcesso|txtConta/.test(t)) {
      g.banco = 'CAIXA';
      var mc = /txtProcesso\s+([\d.\-]+)/.exec(t); g.procTxt = mc ? mc[1] : '';
      var ct = /txtConta\s+(\S+)/.exec(t); g.conta = ct ? ct[1] : '';
      var ti = /txtTedJudicialId\s+(\d+)/.exec(t); g.id = ti ? ti[1] : '';
    } else if (/CAIXA\s*ECON|\b104.?0\b/.test(t) && /PROCESSO\s*:/.test(t)) {
      // guia da CAIXA lida por OCR (PDF impresso)
      g.banco = 'CAIXA';
      var mo = /PROCESSO\s*:\s*([\d.\-]+)/.exec(t); g.procTxt = mo ? mo[1] : '';
      var co = /CONTA\s*:\s*([\d.\-]+)/.exec(t); g.conta = co ? co[1] : '';
      var io = /\b[lI1]D\s*:\s*(\d{15,20})/.exec(t); g.id = io ? io[1] : '';
    }
    g.proc = digitos(g.procTxt);
    // valor: fim da linha digitavel (BB) ou do codigo de barras de 47 digitos (CAIXA)
    var ld = /\b\d{5}\.\d{5} \d{5}\.\d{6} \d{5}\.\d{6} \d (\d{14})\b/.exec(t), cb = /\b(\d{47})\b/.exec(t);
    if (ld) g.valor = valorDeCentavos(ld[1].slice(4)); else if (cb) g.valor = valorDeCentavos(cb[1].slice(37));
    if (!g.valor) { var vr = /R\$\s+([\d.]+,\d{2})\s+GUIA/i.exec(t); if (vr) g.valor = vr[1]; }
    g.legivel = !!(g.proc && g.valor);
    return g;
  }
  function semAcento(s) { return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase(); }
  var PREP = { DE: 1, DA: 1, DO: 1, DOS: 1, DAS: 1, VINC: 1 };
  // o nome da pessoa aparece na guia (Reclamante/Reclamado/Autor)? null = nao da para saber
  function nomeBate(pessoa, partes) {
    var p = semAcento(partes), tk = semAcento(pessoa).split(/[^A-Z]+/).filter(function (w) { return w.length >= 3 && !PREP[w]; });
    if (!tk.length || !p) return null;
    return tk.filter(function (w) { return p.indexOf(w) >= 0; }).length >= Math.min(2, tk.length);
  }
  // o processo da guia e o da pasta? (aceita o numero antigo do TJ se ele estiver no nome da pasta/PD ou na guia mae)
  function procBate(g, ctx) {
    if (!g.proc) return null;
    if (g.proc.length === 20 && g.proc === digitos(ctx.proc)) return true;
    var onde = (ctx.nomes || []).map(digitos).join(' ') + ' ' + (ctx.maeProcs || []).join(' ');
    return g.proc.length >= 10 && onde.indexOf(g.proc) >= 0;
  }
  function ctxDe(l) { return { proc: l.proc, nomes: [l.caso ? l.caso.nome : '', l.pd], maeProcs: l.maeProcs }; }
  // diferencas entre a guia e a PD (vazio = tudo certo)
  function problemasGuia(l, g) {
    if (!g.legivel) return ['não consegui ler o processo e o valor no PDF'];
    var pr = [];
    if (digitos(g.valor) !== digitos(l.valor)) pr.push('valor na guia R$ ' + g.valor + ', na PD R$ ' + l.valor);
    if (procBate(g, ctxDe(l)) === false) pr.push('processo na guia ' + g.procTxt + (nomeBate(l.titulo, g.partes) ? ' (mesmo nome)' : ' – parece ser de OUTRA PESSOA'));
    if (g.banco && bancoDe(l) && g.banco !== bancoDe(l)) pr.push('guia do ' + g.banco + ', a PD é do ' + bancoDe(l));
    return pr;
  }
  async function procsDaMae(l) {
    if (l.maeProcs || !l.maeId) return;
    try { l.maeProcs = (await lerMae(l.maeId)).procs || []; } catch (e) { l.maeProcs = []; }
  }
  async function conferirPdf(l, u8) {
    var g; try { g = infoGuia(await textoPdf(u8)); } catch (e) { g = infoGuia(''); }
    if (g.legivel && procBate(g, ctxDe(l)) === false) await procsDaMae(l);
    return { g: g, prob: problemasGuia(l, g) };
  }
  function resumoGuia(g) {
    if (!g || !g.legivel) return '<span class="gdj_an">não deu para ler o PDF</span>';
    return 'Proc. ' + esc(g.procTxt) + ' · R$ ' + esc(g.valor) + (g.id ? ' · ID ' + esc(g.id) : '') + (g.conta ? ' · conta ' + esc(g.conta) : '') +
      (g.partes ? '<br><small style="color:#666">' + esc(g.partes.slice(0, 90)) + '</small>' : '');
  }

  // ---------- painel ----------
  var linhas = [], fila = null, filaCX = null, preparando = false, ultimosCasos = [];
  var css = '#gdj_ov{position:fixed;inset:0;z-index:2147483000;background:rgba(15,25,40,.45);display:flex;align-items:center;justify-content:center;font:13px "Segoe UI",Arial,sans-serif;color:#1f2a37}' +
    '#gdj_box{background:#f5f7fa;border-radius:12px;width:1200px;max-width:97vw;height:92vh;display:flex;flex-direction:column;box-shadow:0 12px 40px rgba(0,0,0,.35);overflow:hidden;transition:width .15s,height .15s}' +
    '#gdj_head{padding:8px 12px 8px 16px;background:linear-gradient(90deg,#0a4f96,#0b5cad 60%,#1570c9);color:#fff;display:flex;align-items:center;gap:8px;user-select:none;flex:none}' +
    '#gdj_head b{flex:1;font-size:15px;letter-spacing:.01em}#gdj_head small{opacity:.8;font-weight:400}' +
    '#gdj_head button{background:rgba(255,255,255,.14);color:#fff;border:1px solid rgba(255,255,255,.35);border-radius:6px;padding:3px 10px;cursor:pointer;font-size:12px}#gdj_head button:hover{background:rgba(255,255,255,.28)}' +
    '#gdj_head .jan{width:30px;padding:3px 0;text-align:center;font-size:13px}#gdj_head #gdj_fechar:hover{background:#c42b1c;border-color:#c42b1c}' +
    // minimizado: vira uma barra no canto e libera o SharePoint para usar
    '#gdj_ov.min{background:none;pointer-events:none;align-items:flex-end;justify-content:flex-end}' +
    '#gdj_ov.min #gdj_box{pointer-events:auto;width:430px;height:auto;margin:0 18px 18px 0;border-radius:10px}' +
    '#gdj_ov.min #gdj_box>*:not(#gdj_head):not(#gdj_foot){display:none}#gdj_ov.min #gdj_foot button{display:none!important}#gdj_ov.min #gdj_foot{padding:6px 12px;font-size:12px}' +
    '#gdj_ov.min #gdj_head small,#gdj_ov.min #gdj_btnCfg{display:none}' +
    // maximizado: tela inteira
    '#gdj_ov.max #gdj_box{width:100vw;max-width:100vw;height:100vh;border-radius:0}' +
    '#gdj_cfg{display:none;padding:10px 16px;background:#fff;border-bottom:1px solid #e3e8ef;line-height:2;flex:none}#gdj_cfg input[type=text]{width:100%;padding:5px;border:1px solid #c5ced9;border-radius:6px}' +
    '#gdj_topo{flex:none;padding:8px 12px 2px;display:flex;flex-direction:column;gap:6px}' +
    '.gdj_sec{padding:7px 12px;background:#fff;border:1px solid #e1e7ef;border-radius:9px;display:flex;gap:6px 8px;align-items:center;flex-wrap:wrap;box-shadow:0 1px 2px rgba(16,24,40,.04)}' +
    '.gdj_sec .rot{font-size:10.5px;font-weight:700;color:#0b5cad;background:#e8f1fb;border-radius:10px;padding:3px 9px;text-transform:uppercase;letter-spacing:.05em;white-space:nowrap}' +
    '.gdj_sec .grp{font-size:11px;color:#8593a3;margin-left:2px}' +
    '.gdj_sec select,.gdj_sec input[type=text]{padding:4px 6px;border:1px solid #c5ced9;border-radius:6px;background:#fff;font-size:12.5px}' +
    '.gdj_sep{width:1px;align-self:stretch;background:#e3e8ef;margin:0 4px}' +
    '#gdj_resumo{display:flex;gap:6px;flex-wrap:wrap;flex:1}.gdj_chip{padding:3px 9px;border-radius:12px;background:#f0f3f7;color:#3d4a5c;font-size:12px;white-space:nowrap;border:1px solid transparent}' +
    '#gdj_resumo .gdj_chip{cursor:pointer}#gdj_resumo .gdj_chip:hover{border-color:#0b5cad}#gdj_resumo .gdj_chip.ativo{border-color:#0b5cad;box-shadow:0 0 0 2px #0b5cad inset;font-weight:700}' +
    '.gdj_chip b{font-weight:700}.gdj_chip.ok{background:#e6f4e6;color:#0e5c0e}.gdj_chip.an{background:#fff4d6;color:#7a5c00}.gdj_chip.er{background:#fde7e9;color:#8e1f27}.gdj_chip.bb{background:#fff7cc;color:#5c4a00}.gdj_chip.cx{background:#e3f0fb;color:#00477f}' +
    '#gdj_body{flex:1;overflow:auto;margin:6px 12px 8px;padding:0 10px 8px;background:#fff;border:1px solid #e1e7ef;border-radius:9px}' +
    '#gdj_tab{width:100%;border-collapse:collapse}#gdj_tab tr:hover td{background:#f3f8fe}#gdj_tab th{position:sticky;top:0;background:#fff;text-align:left;padding:7px 6px;border-bottom:1px solid #d9e3ef;z-index:1;font-size:12px;color:#3d4a5c}' +
    '#gdj_tab td{border-bottom:1px solid #eef1f5;padding:6px;vertical-align:middle}#gdj_tab tr.off td{color:#999}' +
    '#gdj_tab tr.g-feita td{background:#f5fbf5}#gdj_tab tr.g-andamento td{background:#fffcf0}#gdj_tab tr.g-erro td{background:#fff7f7}#gdj_tab tr.g-semmae td{background:#fafafa}' +
    '#gdj_tab select{padding:2px;border:1px solid #c5ced9;border-radius:3px;font-size:12px}' +
    '#gdj_tab input.id{width:150px;font:12px Consolas,monospace;padding:3px;border:1px solid #ccc;border-radius:3px}' +
    '.gdj_bk{display:inline-block;padding:1px 7px;border-radius:9px;font-size:11px;font-weight:700}.gdj_bk.BB{background:#ffe680;color:#4a3b00}.gdj_bk.CAIXA{background:#005ca9;color:#fff}' +
    '.gdj_ok{color:#107c10;font-weight:600}.gdj_er{color:#a4262c;font-weight:600}.gdj_an{color:#8a6d00;font-weight:600}' +
    '#gdj_foot{flex:none;padding:8px 14px;border-top:1px solid #e1e7ef;display:flex;gap:8px;align-items:center;flex-wrap:wrap;background:#fff}#gdj_foot #gdj_info{flex:1;color:#4a5868;min-width:220px}' +
    '.gdj_btn{padding:7px 14px;border-radius:6px;border:1px solid #0b5cad;background:#0b5cad;color:#fff;cursor:pointer;white-space:nowrap;font-size:13px;transition:background .1s,box-shadow .1s}.gdj_btn:not(:disabled):hover{box-shadow:0 1px 4px rgba(11,92,173,.35);filter:brightness(1.05)}.gdj_btn.sec{background:#fff;color:#0b5cad}.gdj_btn.sec:not(:disabled):hover{background:#eef5fd}' +
    '.gdj_btn.pq{padding:4px 9px;font-size:12px;border-radius:6px}.gdj_btn.cx{background:#005ca9;border-color:#005ca9}.gdj_btn.bb{background:#fcfc30;border-color:#c9b800;color:#2a2a7a;font-weight:600}.gdj_btn:disabled{opacity:.45;cursor:default}' +
    '.gdj_clip{cursor:pointer;border:0;background:none;font-size:15px}' +
    '.gdj_caixa{margin:10px 0;border:1px solid #d9e3ef;border-radius:8px;padding:10px 12px;background:#f8fbff}.gdj_caixa h4{margin:0 0 8px;font-size:14px;display:flex;align-items:center;gap:8px}.gdj_caixa h4 span{flex:1}' +
    '#gdj_drop{border:2px dashed #0b5cad;border-radius:8px;padding:16px;text-align:center;color:#0b5cad;cursor:pointer;background:#fff}#gdj_drop.over{background:#e8f1fb}' +
    '#gdj_up{width:100%;border-collapse:collapse;margin-bottom:10px}#gdj_up td,#gdj_up th{border-bottom:1px solid #eee;padding:5px;text-align:left}#gdj_up select{max-width:520px}' +
    '#gdj_env{width:100%;border-collapse:collapse;margin-bottom:6px}#gdj_env td,#gdj_env th{border-bottom:1px solid #eee;padding:5px;text-align:left;vertical-align:top}#gdj_env a,#gdj_tab a{color:#0b5cad}';
  var st = document.createElement('style'); st.textContent = css; document.head.appendChild(st);
  var ov = document.createElement('div'); ov.id = 'gdj_ov';
  ov.innerHTML = '<div id="gdj_box"><div id="gdj_head"><b>Guias de depósito judicial <small>· BB e CAIXA · v' + VERSAO + '</small></b>' +
    '<button id="gdj_btnCfg" title="Pasta onde procurar, observação, envio ao SharePoint">⚙ Opções</button>' +
    '<button id="gdj_min" class="jan" title="Minimizar (vira uma barrinha no canto; dá para usar o SharePoint)">—</button>' +
    '<button id="gdj_max" class="jan" title="Tela inteira / tamanho normal (ou dois cliques na barra azul)">▢</button>' +
    '<button id="gdj_fechar" class="jan" title="Fechar (os dados continuam; clique no favorito para abrir de novo)">✕</button></div>' +
    '<div id="gdj_cfg">Pasta onde procurar (ex.: RP PENSÃO, SEEDUC…):<br><input type="text" id="gdj_base"><br>' +
    '<label><input type="checkbox" id="gdj_acento"> Observação com acento ("Retenção … competência")</label><br>' +
    '<label><input type="checkbox" id="gdj_enviar"> Enviar cada guia emitida para a pasta do ano do processo (ao lado da PD)</label></div>' +
    // 1) buscar
"<div id=\"gdj_topo\">" +
    '<div class="gdj_sec"><span class="rot">1 · Buscar</span>' +
    '<button class="gdj_btn pq" id="gdj_buscar" title="Lê todas as pastas de processo da pasta das Opções">🔎 Buscar PDs sem guia</button>' +
    '<button class="gdj_btn sec pq" id="gdj_buscarAqui" title="Procura só na pasta que está aberta no SharePoint (e nas subpastas dela)">📂 Só na pasta aberta</button>' +
    '<button class="gdj_btn sec pq" id="gdj_buscarTodas" title="Procura em todos os processos da secretaria da pasta aberta no SharePoint (RP PENSÃO, SEEDUC…), mesmo que você esteja dentro de um processo">🗂 Secretaria aberta</button>' +
    '<span class="gdj_sep"></span><span class="grp">Ferramentas</span>' +
    '<button class="gdj_btn sec pq" id="gdj_identificar" disabled title="Lê as guias mães das linhas da tela para mostrar se cada uma é BB ou CAIXA">🏦 Identificar bancos</button>' +
    '<button class="gdj_btn sec pq" id="gdj_subirBtn" title="Escolha os PDFs que você baixou do banco: cada um vai para a pasta certa, com o nome certo">📥 Subir guias baixadas</button>' +
    '<button class="gdj_btn sec pq" id="gdj_hist" title="Guias emitidas no banco e guias que subiram para o SharePoint">🕘 Histórico</button>' +
    '<button class="gdj_btn sec pq" id="gdj_conferir" title="Abre cada guia do ano nas pastas da última busca e confere se o processo, o nome e o valor escritos nela batem com a PD">✅ Conferir guias</button></div>' +
    // 2) filtrar
    '<div class="gdj_sec"><span class="rot">2 · Filtrar</span>' +
    '<span id="gdj_fsecW" style="display:none">Secretaria <select id="gdj_fsec"></select></span>' +
    'Competência <select id="gdj_comp"><option value="">—</option></select>' +
    'Banco <select id="gdj_fbanco"><option value="">Todos</option><option value="BB">BB</option><option value="CAIXA">CAIXA</option><option value="?">Não identificado</option></select>' +
    'Mostrar <select id="gdj_fsit"><option value="abertas">Pendentes e em andamento</option><option value="">Todas</option><option value="pendente">Só pendentes</option><option value="andamento">Só em andamento</option><option value="feita">Só concluídas</option><option value="erro">Só com problema</option><option value="semmae">Só sem guia mãe</option></select>' +
    '<input type="text" id="gdj_filtro" placeholder="Nome ou processo" style="width:190px"></div>' +
    // 3) resumo + marcar
    '<div class="gdj_sec"><span class="rot">3 · Marcar</span><label title="Marca/desmarca as linhas visíveis que podem ser emitidas"><input type="checkbox" id="gdj_todos"> todas as da tela</label>' +
    '<span class="gdj_sep"></span><div id="gdj_resumo"></div></div></div>' +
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
  // tamanho da janela: normal / tela inteira / minimizada (guarda a escolha de tela inteira)
  function tamanho(modo) {
    ov.classList.toggle('min', modo === 'min');
    ov.classList.toggle('max', modo === 'max');
    $('gdj_min').textContent = modo === 'min' ? '▴' : '—';
    $('gdj_min').title = modo === 'min' ? 'Restaurar' : 'Minimizar (vira uma barrinha no canto; dá para usar o SharePoint)';
    $('gdj_max').textContent = modo === 'max' ? '❐' : '▢';
    if (modo !== 'min') gravarLS('gdj_tam', modo);
  }
  var tamAntes = lerLS('gdj_tam', 'normal') || 'normal';
  tamanho(tamAntes);
  $('gdj_min').onclick = function () { if (ov.classList.contains('min')) tamanho(lerLS('gdj_tam', 'normal') || 'normal'); else tamanho('min'); };
  $('gdj_max').onclick = function () { tamanho(ov.classList.contains('max') ? 'normal' : 'max'); };
  $('gdj_head').ondblclick = function (ev) { if (ev.target.tagName === 'BUTTON') return; if (ov.classList.contains('min')) tamanho(lerLS('gdj_tam', 'normal') || 'normal'); else $('gdj_max').onclick(); };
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
  $('gdj_conferir').onclick = function () { conferirGuias(); };
  $('gdj_hist').onclick = function () { mostrarHistorico(); };
  $('gdj_drop').onclick = function () { $('gdj_arq').click(); };
  $('gdj_arq').onchange = function () { receberArquivos(this.files); this.value = ''; };
  ['dragover', 'dragenter'].forEach(function (ev) { $('gdj_drop').addEventListener(ev, function (e) { e.preventDefault(); this.classList.add('over'); }); });
  $('gdj_drop').addEventListener('dragleave', function () { this.classList.remove('over'); });
  $('gdj_drop').addEventListener('drop', function (e) { e.preventDefault(); this.classList.remove('over'); receberArquivos(e.dataTransfer.files); });
  window.__gdjSP = { abrir: function () { ov.style.display = 'flex'; if (ov.classList.contains('min')) tamanho(lerLS('gdj_tam', 'normal') || 'normal'); }, lerMae: lerMae }; // lerMae: para conferir uma guia mae pelo console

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
    linhas = []; ultimosCasos = [];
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
      ultimosCasos = casos;
      naoLidas = [];
      casos.forEach(montarPendencias);
      linhas.sort(function (a, b) { return (b.comp.aaaa + b.comp.mm).localeCompare(a.comp.aaaa + a.comp.mm) || a.titulo.localeCompare(b.titulo); });
      preencheCompetencias();
      desenhar();
      var nSec = {}; linhas.forEach(function (l) { nSec[l.sec] = (nSec[l.sec] || 0) + 1; });
      info(linhas.length + (linhas.length === 1 ? ' PD sem guia' : ' PDs sem guia') + ' em ' + casos.length + (casos.length === 1 ? ' processo' : ' processos') +
        (todas ? ' – ' + Object.keys(nSec).sort().map(function (s) { return s + ': ' + nSec[s]; }).join(' · ') : pasta ? ' (em "' + base.split('/').pop() + '").' : '.') +
        (naoLidas.length ? ' ⚠ ' + naoLidas.length + ' PD(s) sem mês ou valor legível no nome, confira: ' + naoLidas.slice(0, 3).map(function (n) { return '…' + n.slice(-45); }).join(' | ') + '.' : '') +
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
  var resumoBusca = '', naoLidas = [];

  function procDoCaso(c) { return (RE_PROC.exec(c.nome) || [])[0] || ''; }
  function maeDoCaso(c) {
    var procCaso = procDoCaso(c);
    var maes = c.arqs.filter(function (a) { return /^guia\b/i.test(a.Name) && /\.pdf$/i.test(a.Name) && !/comprovante/i.test(a.Name); });
    maes.sort(function (x, y) { return (digitos(y.Name).indexOf(digitos(procCaso)) >= 0) - (digitos(x.Name).indexOf(digitos(procCaso)) >= 0); });
    return maes[0] || null;
  }
  function pessoaDe(nome) {
    var mp = RE_PROC.exec(nome);
    return (mp ? nome.slice(0, mp.index) : nome.split(' - ')[0]).replace(/[\s\-–]+$/, '').trim();
  }
  function montarPendencias(c) {
    var procCaso = procDoCaso(c);
    var mae = maeDoCaso(c), todos = [], guias = [];
    c.anos.forEach(function (a) { (a.arqs || []).forEach(function (f) { todos.push({ f: f, ano: a }); }); });
    todos.forEach(function (x) { if (ehGuia(x.f.Name)) { var k = competencia(x.f.Name); guias.push({ n: x.f.Name, k: k }); } });
    todos.forEach(function (x) {
      var k = competencia(x.f.Name);
      if (!ehPD(x.f.Name)) return;
      if (!k) { naoLidas.push(x.f.Name); return; } // avisa em vez de esconder
      var esp = nomeGuia(x.f.Name);
      if (guias.some(function (g) { return guiaDaPD(g.n, g.k, k, esp); })) return;
      linhas.push(novaLinha(c, x.f, x.ano, k, mae));
    });
  }
  function novaLinha(c, f, ano, k, mae) {
    var proc = procDoCaso(c) || ((RE_PROC.exec(f.Name) || [])[0] || '');
    return {
      chave: f.UniqueId, titulo: pessoaDe(f.Name), proc: proc, comp: k, vinc: k.vinc, valor: k.valor,
      pd: f.Name, guia: nomeGuia(f.Name), anoId: ano.UniqueId, anoUrl: ano.ServerRelativeUrl || '', caso: c, sec: c.sec || '',
      maeId: mae ? mae.UniqueId : '', idMae: '', tipo: tipoPorProcesso(proc), tipoManual: false,
      gerada: false, sel: false, st: '', stc: '',
      podeEmitir: function () { return !!this.maeId && this.stc !== 'ok'; }
    };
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
    if (f && (tit(l) + ' ' + l.proc + ' ' + l.pd).toLowerCase().indexOf(f) < 0) return false;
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
        '<td title="' + esc(l.pd) + '"><b>' + esc(tit(l)) + '</b><br><small>' + esc(l.proc) + '</small>' +
        (l.anoUrl ? ' <small><a href="' + esc(linkPasta(l.anoUrl)) + '" target="_blank" title="Pasta onde a guia vai ser salva">📂 ' + l.comp.aaaa + '</a></small>' : '') +
        (variasSec && l.sec ? ' <small class="gdj_chip" style="padding:0 6px">' + esc(l.sec) + '</small>' : '') + '</td>' +
        '<td>' + l.comp.mm + '/' + l.comp.aaaa + '</td><td style="white-space:nowrap">R$ ' + esc(l.valor) + '</td>' +
        '<td>' + (b ? '<span class="gdj_bk ' + b + '">' + b + '</span> ' : '') +
        '<select class="banco" title="Banco da guia mãe. Auto = o painel lê na guia mãe; troque se ele errar.">' + [['', 'Auto'], ['BB', 'BB'], ['CAIXA', 'CAIXA']].map(function (o) { return '<option value="' + o[0] + '"' + ((l.bancoManual || '') === o[0] ? ' selected' : '') + '>' + o[1] + '</option>'; }).join('') + '</select></td>' +
        '<td>' + (b === 'CAIXA' ? '<small style="color:#999">—</small>' : '<select class="tipo"><option value="">?</option>' + ['E', 'T', 'F'].map(function (t) { return '<option value="' + t + '"' + (l.tipo === t ? ' selected' : '') + '>' + TIPOS[t] + '</option>'; }).join('') + '</select>') + '</td>' +
        '<td>' + (off ? '<span class="gdj_er">sem guia mãe na pasta</span>' : b === 'CAIXA' ? '<small title="A CAIXA acha a conta pelo número do processo; o script confere com a conta da última guia">' + (l.contaRef ? 'conta ' + esc(fmtConta(l.contaRef)) : l.contaMae ? 'conta ' + esc(fmtConta(l.contaMae)) + ' (guia mãe)' : 'conta pelo processo') + (l.docMae ? '<br>doc. ' + esc(l.docMae) : '') + '</small>' : '<input class="id" placeholder="lido ao emitir" value="' + esc(l.idMae) + '">') + '</td>' +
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
    var h = (l.substitui && !l.arqUrl ? '<span class="gdj_an">🔁 Reemissão – substitui a guia errada</span>' + (l.st ? '<br>' : '') : '') + esc(l.st);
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
    $('gdj_conferir').disabled = preparando || conferindo;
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
          l.banco = m.caixa ? 'CAIXA' : 'BB'; l.maeProcs = m.procs || []; if (m.conta) l.contaMae = m.conta; if (m.doc) l.docMae = m.doc;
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
        if (l.substitui) {
          // reemissao: a guia errada nao conta; so para se ja entrou outra guia com o nome/valor desta PD
          if (arqs[k].UniqueId === l.substitui.id) continue;
          if (normNome(arqs[k].Name) === normNome(l.guia) || (c && guiaDaPD(arqs[k].Name, c, l.comp, l.guia) && digitos(c.valor) === digitos(l.valor))) return false;
          if (c) l.guiasAnteriores.push({ id: arqs[k].UniqueId, chave: c.aaaa + c.mm });
          continue;
        }
        if (guiaDaPD(arqs[k].Name, c, l.comp, l.guia)) return false;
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
    if (jaGeradas.length && !confirm('Atenção: ' + jaGeradas.map(function (l) { return tit(l) + ' ' + l.comp.mm + '/' + l.comp.aaaa; }).join(', ') +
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
          l.banco = m.caixa ? 'CAIXA' : 'BB'; if (m.conta) l.contaMae = m.conta; if (m.doc) l.docMae = m.doc;
          if (!l.idMae && !m.caixa) l.idMae = m.id;
          if (m.tipo && !l.tipoManual) l.tipo = m.tipo;
        }
        if (banco && bancoDe(l) !== banco) { status(l, 'É do ' + bancoDe(l) + ' – use o botão "▶ Emitir ' + bancoDe(l) + '"', ''); continue; }
        if (bancoDe(l) === 'BB' && !l.idMae) { status(l, 'ID não encontrado na guia mãe – digite o ID (ou escolha o banco) e emita de novo', 'er'); continue; }
        if (bancoDe(l) === 'CAIXA') {
          if (!digitos(l.proc) || digitos(l.proc).length !== 20) { status(l, 'Número do processo incompleto no nome da pasta/PD – corrija e busque de novo', 'er'); continue; }
          status(l, 'Lendo a conta da última guia…', 'an');
          // conta de referencia: a da ultima guia mensal; se ainda nao tem guia mensal, a da guia mae
          l.contaRef = await contaUltimaGuia(l) || l.contaMae || null;
          itensCX.push({ k: l.chave, guia: l.guia, titulo: tit(l) + ' ' + l.comp.mm + '/' + l.comp.aaaa, proc: l.proc, valor: l.valor, obs: obs(l.comp), conta: l.contaRef || null, doc: l.docMae || '' });
          status(l, 'Na fila da CAIXA', 'an'); l.sel = false;
          continue;
        }
        if (!l.tipo) { status(l, 'Escolha Estadual ou Trabalhista e emita de novo', 'er'); continue; }
        itens.push({ k: l.chave, guia: l.guia, titulo: tit(l) + ' ' + l.comp.mm + '/' + l.comp.aaaa, proc: l.proc, tipo: l.tipo, idMae: l.idMae, valor: l.valor, valorBB: l.valor.replace(/\./g, ''), obs: obs(l.comp) });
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
      if (d.gerada && !l.histEmitida) { l.histEmitida = true; registrar('emitida', l, { idGuia: (Array.isArray(d.idsNovos) && d.idsNovos[0]) ? digitos(d.idsNovos[0]) : '', banco: ev.origin === CX_ORIGEM ? 'CAIXA' : 'BB' }); }
      if (d.gerada) l.gerada = true;
      if (Array.isArray(d.idsNovos)) l.idsNovos = d.idsNovos.map(digitos).filter(function (x) { return x.length >= 15 && x.length <= 20; }).slice(0, 6);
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
        function (e) { l.subindo = false; status(l, 'Guia gerada, mas não subiu: ' + e.message + ' – confira e use o 📎', 'er'); });
    }
  });

  // ---------- historico ----------
  // Fica guardado neste computador (neste navegador). "Subiram – todos os colegas" busca no proprio SharePoint.
  var HIST_MAX = 3000;
  function registrarObj(e) {
    e.t = e.t || Date.now();
    var h = lerLS('gdj_hist', []) || [];
    h.push(e); if (h.length > HIST_MAX) h = h.slice(-HIST_MAX);
    gravarLS('gdj_hist', h);
  }
  function registrar(tipo, l, extra) {
    var e = { tipo: tipo, banco: bancoDe(l) || '', pessoa: l.titulo, comp: l.comp.mm + '/' + l.comp.aaaa, valor: l.valor, proc: l.proc, sec: l.sec || '', guia: l.guia, pasta: l.anoUrl || '' };
    for (var k in extra || {}) if (extra[k] !== undefined && extra[k] !== '') e[k] = extra[k];
    registrarObj(e);
  }
  var TIPOS_HIST = { emitida: '🏦 Emitida no banco', subiu: '📥 Subiu para o SharePoint', corrigida: '↪ Movida para a pasta certa', excluida: '🗑 Excluída (Lixeira)' };
  function raizProcessos() {
    var b = pastaAberta() || cfg().base, m = /^(.*\/Por Processo Judicial)/i.exec(b);
    return m ? m[1] : SITE + '/Shared Documents';
  }
  async function subiramNoSharePoint(desde) {
    var q = 'Guia filetype:pdf path:"' + location.origin + raizProcessos() + '"' + (desde ? ' LastModifiedTime>=' + desde.toISOString().slice(0, 10) : '');
    var out = [];
    for (var s = 0; s < 1000; s += 200) {
      var j = await api("search/query?querytext=" + encodeURIComponent("'" + q.replace(/'/g, "''") + "'") + "&rowlimit=200&startrow=" + s + "&trimduplicates=false&selectproperties='Path,Author,Created,LastModifiedTime'&sortlist='Created:descending'");
      var rows = ((((j.PrimaryQueryResult || {}).RelevantResults || {}).Table || {}).Rows || []);
      rows.forEach(function (r) {
        var o = {}; (r.Cells || []).forEach(function (c) { o[c.Key] = c.Value; });
        var url; try { url = decodeURIComponent(o.Path).replace(location.origin, ''); } catch (e) { return; }
        var nome = url.split('/').pop();
        if (!ehGuia(nome) || /comprovante/i.test(nome) || !/\/\d{4}\/[^\/]+$/.test(url)) return;
        var k = competencia(nome), quando = new Date(o.Created || o.LastModifiedTime);
        if (desde && quando < desde) return;
        out.push({ t: quando.getTime(), tipo: 'subiu', pessoa: pessoaDe(nome), comp: k ? k.mm + '/' + k.aaaa : '', valor: k ? k.valor : '', quem: o.Author || '', arq: url, pasta: url.slice(0, url.lastIndexOf('/')), sec: secDe(url) });
      });
      if (rows.length < 200) break;
    }
    return out;
  }
  async function mostrarHistorico() {
    var h = '<h4><span>🕘 Histórico</span><button class="gdj_btn sec" id="gdj_fecHist">Fechar</button></h4>' +
      '<p style="margin:0 0 6px">Mostrar <select id="gdj_hVer">' +
      '<option value="emitida">Guias emitidas no banco</option>' +
      '<option value="subiu">Guias que subiram para o SharePoint (por mim, neste computador)</option>' +
      '<option value="sp">Guias que subiram para o SharePoint – todos os colegas</option>' +
      '<option value="corr">Correções e exclusões</option>' +
      '<option value="">Tudo (neste computador)</option></select> ' +
      'Período <select id="gdj_hPer"><option value="0">Hoje</option><option value="7">Últimos 7 dias</option><option value="30" selected>Últimos 30 dias</option><option value="">Tudo</option></select> ' +
      '<input type="text" id="gdj_hTxt" placeholder="Nome ou mês (ex.: 10/2026)" style="width:180px"> ' +
      '</p><p style="margin:0 0 6px"><label><input type="checkbox" id="gdj_hTodas"> marcar todas da tela</label> ' +
      '<button class="gdj_btn sec pq" id="gdj_hCopiarSel" disabled>📋 Copiar as marcadas</button> ' +
      '<button class="gdj_btn sec pq" id="gdj_hCopiar">📋 Copiar a lista toda</button></p>' +
      '<div id="gdj_hArea"></div><p style="margin:4px 0 0;color:#777"><small>"Emitidas" e "por mim" ficam guardados neste computador/navegador (a partir da versão 3.7.0). "Todos os colegas" busca no SharePoint (arquivo recém-enviado pode levar alguns minutos para aparecer na busca).</small></p>';
    $('gdj_envBox').innerHTML = '<div class="gdj_caixa">' + h + '</div>';
    $('gdj_body').scrollTop = 0;
    $('gdj_fecHist').onclick = function () { $('gdj_envBox').innerHTML = ''; };
    var lista = [], cacheSP = {}, pedido = 0, atual = [];
    async function carregar() {
      var meu = ++pedido; // so a ultima escolha vale (a busca anterior pode terminar depois)
      var ver = $('gdj_hVer').value, per = $('gdj_hPer').value, desde = null;
      if (per !== '') { desde = new Date(); desde.setHours(0, 0, 0, 0); desde.setDate(desde.getDate() - (+per)); }
      if (ver === 'sp') {
        $('gdj_hArea').innerHTML = '<p>Buscando no SharePoint…</p>';
        var r;
        try { r = cacheSP[per] || (cacheSP[per] = await subiramNoSharePoint(desde)); }
        catch (e) { if (meu === pedido) $('gdj_hArea').innerHTML = '<p class="gdj_er">Erro na busca: ' + esc(e.message) + '</p>'; return; }
        if (meu !== pedido) return;
        lista = r;
      } else {
        lista = (lerLS('gdj_hist', []) || []).filter(function (e) {
          if (desde && e.t < desde.getTime()) return false;
          return !ver || (ver === 'corr' ? e.tipo === 'corrigida' || e.tipo === 'excluida' : e.tipo === ver);
        });
      }
      desenharHist();
    }
    function filtrada() {
      var f = semAcento($('gdj_hTxt').value.trim());
      return lista.filter(function (e) { return !f || semAcento(e.pessoa + ' ' + e.comp + ' ' + (e.proc || '') + ' ' + (e.quem || '') + ' ' + (e.sec || '')).indexOf(f) >= 0; })
        .sort(function (a, b) { return b.t - a.t; });
    }
    function quando(t) { var d = new Date(t); return d.toLocaleDateString('pt-BR') + ' ' + d.toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' }); }
    function desenharHist() {
      var v = filtrada(), ver = $('gdj_hVer').value;
      atual = v.slice(0, 1000); $('gdj_hTodas').checked = false;
      if (!v.length) { $('gdj_hArea').innerHTML = '<p style="color:#666">Nada neste período.</p>'; contaSel(); return; }
      var hh = '<p style="margin:0 0 4px"><b>' + v.length + '</b> registro(s)</p><table id="gdj_up"><tr><th></th><th>Quando</th>' + (ver ? '' : '<th>O quê</th>') + '<th>Pessoa</th><th>Comp.</th><th>Valor</th>' +
        (ver === 'sp' ? '<th>Quem subiu</th>' : '<th>Banco</th>') + '<th>Links</th><th>Obs.</th></tr>';
      atual.forEach(function (e, i) {
        hh += '<tr><td><input type="checkbox" class="hSel" data-i="' + i + '"></td><td style="white-space:nowrap">' + quando(e.t) + '</td>' + (ver ? '' : '<td>' + esc(TIPOS_HIST[e.tipo] || e.tipo) + '</td>') +
          '<td><b>' + esc(e.pessoa) + '</b>' + (e.sec ? '<br><small style="color:#777">' + esc(e.sec) + '</small>' : '') + '</td><td>' + esc(e.comp) + '</td><td style="white-space:nowrap">R$ ' + esc(e.valor) + '</td>' +
          '<td>' + esc(ver === 'sp' ? e.quem : (e.banco || '')) + '</td>' +
          '<td style="white-space:nowrap">' + (e.arq ? '<a href="' + esc(linkArquivo(e.arq)) + '" target="_blank">📄 guia</a> ' : '') + (e.pasta ? '<a href="' + esc(linkPasta(e.pasta)) + '" target="_blank">📂 pasta</a>' : '') + '</td>' +
          '<td><small>' + esc((e.idGuia ? 'ID ' + e.idGuia + ' ' : '') + (e.obs || '')) + '</small></td></tr>';
      });
      $('gdj_hArea').innerHTML = hh + '</table>';
      Array.prototype.forEach.call($('gdj_hArea').querySelectorAll('input.hSel'), function (c) { c.onchange = contaSel; });
      contaSel();
    }
    function marcadasHist() { return Array.prototype.slice.call($('gdj_hArea').querySelectorAll('input.hSel')).filter(function (c) { return c.checked; }).map(function (c) { return atual[+c.dataset.i]; }); }
    function contaSel() {
      var n = marcadasHist().length;
      $('gdj_hCopiarSel').disabled = !n;
      $('gdj_hCopiarSel').textContent = '📋 Copiar as marcadas' + (n ? ' (' + n + ')' : '');
    }
    $('gdj_hTodas').onchange = function () { var v = this.checked; Array.prototype.forEach.call($('gdj_hArea').querySelectorAll('input.hSel'), function (c) { c.checked = v; }); contaSel(); };
    $('gdj_hVer').onchange = $('gdj_hPer').onchange = carregar;
    $('gdj_hTxt').oninput = desenharHist;
    $('gdj_hCopiar').onclick = function () { copiarHist(filtrada(), this, '📋 Copiar a lista toda'); };
    $('gdj_hCopiarSel').onclick = function () { copiarHist(marcadasHist(), this, ''); };
    function copiarHist(v, bt, rotulo) {
      if (!v.length) return;
      var tit = 'Histórico – ' + $('gdj_hVer').selectedOptions[0].textContent + ' – ' + $('gdj_hPer').selectedOptions[0].textContent + ' – ' + v.length + ' registro(s)';
      var txt = [tit, ''], html = ['<p><b>' + esc(tit) + '</b></p>'];
      v.forEach(function (e, i) {
        var cab = (i + 1) + '. ' + e.pessoa + ' – ' + e.comp + ' – R$ ' + e.valor;
        var det = quando(e.t) + ' · ' + (TIPOS_HIST[e.tipo] || e.tipo) + (e.quem ? ' · por ' + e.quem : '') + (e.banco ? ' · ' + e.banco : '') + (e.obs ? ' · ' + e.obs : '');
        var lg = e.arq ? linkArquivo(e.arq) : '', lp = e.pasta ? linkPasta(e.pasta) : '';
        txt.push(cab, det); if (lg) txt.push('Abrir guia: ' + lg); if (lp) txt.push('Abrir pasta: ' + lp); txt.push('');
        html.push('<p><b>' + esc(cab) + '</b><br>' + esc(det) + '<br>' + (lg ? '<a href="' + esc(lg) + '">📄 Abrir guia</a> &nbsp;·&nbsp; ' : '') + (lp ? '<a href="' + esc(lp) + '">📂 Abrir pasta</a>' : '') + '</p>');
      });
      var plano = txt.join('\n').trim(), rico = html.join('');
      function ok() { bt.textContent = '✔ Copiado – cole no Teams'; setTimeout(function () { if (rotulo) bt.textContent = rotulo; else contaSel(); }, 2500); }
      try {
        if (window.ClipboardItem) navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob([rico], { type: 'text/html' }), 'text/plain': new Blob([plano], { type: 'text/plain' }) })]).then(ok, function () { navigator.clipboard.writeText(plano).then(ok, function () { prompt('Copie:', plano); }); });
        else navigator.clipboard.writeText(plano).then(ok, function () { prompt('Copie:', plano); });
      } catch (e) { prompt('Copie:', plano); }
    }
    carregar();
  }


  // ---------- conferir guias ja salvas nas pastas ----------
  var conferindo = false;
  function arqUrl(a, nome) { return (a.ServerRelativeUrl || '') + '/' + nome; }
  async function lixeira(fileId) {
    var rd = await fetch(SITE + '/_api/contextinfo', { method: 'POST', headers: H, credentials: 'include' });
    var dig = (await rd.json()).FormDigestValue;
    var r = await fetch(SITE + "/_api/web/GetFileById('" + fileId + "')/recycle()", { method: 'POST', headers: { Accept: H.Accept, 'X-RequestDigest': dig }, credentials: 'include' });
    if (!r.ok) throw new Error('lixeira ' + r.status);
  }
  async function conferirGuias() {
    if (conferindo) return;
    if (!ultimosCasos.length) { alert('Primeiro faça uma busca (🗂 Secretaria aberta, 📂 Só na pasta aberta ou 🔎 Buscar). A conferência olha as pastas dessa busca.'); return; }
    var hoje = new Date(), anoMin = hoje.getFullYear() - (hoje.getMonth() === 0 ? 1 : 0);
    // le de novo as pastas do ano (podem ter entrado guias depois da busca)
    conferindo = true; atualizaBotoes();
    var anosRel = [], nr = 0;
    ultimosCasos.forEach(function (c) { c.anos.forEach(function (a) { if (+a.Name >= anoMin) anosRel.push(a); }); });
    try {
      await emParalelo(anosRel.slice(), 6, async function (a) {
        try { a.arqs = await arquivosDe(a.UniqueId); } catch (e) {}
        info('Atualizando as pastas: ' + (++nr) + ' de ' + anosRel.length + '…');
      });
    } catch (e) {}
    conferindo = false; atualizaBotoes();
    var guias = [], pds = [];
    ultimosCasos.forEach(function (c) {
      c.anos.forEach(function (a) {
        (a.arqs || []).forEach(function (f) {
          if (!/\.pdf$/i.test(f.Name)) return;
          var k = competencia(f.Name);
          if (ehPD(f.Name)) { if (k) pds.push({ f: f, a: a, c: c, k: k }); }
          else if (ehGuia(f.Name) && !/comprovante/i.test(f.Name) && +a.Name >= anoMin) guias.push({ f: f, a: a, c: c, k: k });
        });
      });
    });
    if (!guias.length) { alert('Não achei guias de ' + anoMin + ' nas pastas da última busca.'); return; }
    if (!confirm('Conferir ' + guias.length + ' guias de ' + anoMin + (anoMin < hoje.getFullYear() ? ' e ' + hoje.getFullYear() : '') + ' nas pastas da última busca?\n\nO painel abre cada PDF e confere se o processo, o nome e o valor escritos na guia batem com a pasta e com o nome do arquivo. Leva uns ' + Math.max(10, Math.round(guias.length / 8)) + ' segundos. Nada é alterado.')) return;
    conferindo = true; atualizaBotoes();
    var maeCache = {}, n = 0, porId = {};
    async function maeProcsDoCaso(c) {
      if (maeCache[c.id]) return maeCache[c.id];
      var m = maeDoCaso(c), r = [];
      if (m) { try { r = (await lerMae(m.UniqueId)).procs || []; } catch (e) {} }
      return (maeCache[c.id] = r);
    }
    try {
      await emParalelo(guias.slice(), 6, async function (x) {
        try {
          x.g = infoGuia(await textoPdf(await baixarArquivo(x.f.UniqueId)));
          var ctx = { proc: procDoCaso(x.c), nomes: [x.c.nome, x.f.Name] };
          x.okProc = procBate(x.g, ctx);
          if (x.okProc === false) { ctx.maeProcs = await maeProcsDoCaso(x.c); x.okProc = procBate(x.g, ctx); }
          x.okNome = nomeBate(pessoaDe(x.f.Name), x.g.partes);
          x.okValor = x.g.valor && x.k ? digitos(x.g.valor) === digitos(x.k.valor) : null;
          if (x.g.id) (porId[x.g.id] = porId[x.g.id] || []).push(x);
        } catch (e) { x.erro = e.message; }
        info('Conferindo as guias: ' + (++n) + ' de ' + guias.length + '…');
      });
    } catch (e) {}
    // classifica
    var probs = [];
    guias.forEach(function (x) {
      x.tipo = x.erro ? 'erro' : !x.g.legivel ? 'ilegivel' : x.okProc === false && x.okNome !== true ? 'outra' : x.okValor === false ? 'valor' : x.okProc === false ? 'proc' : '';
      if (!x.tipo && x.g.id && porId[x.g.id].length > 1) x.tipo = 'dup';
    });
    guias.forEach(function (x) {
      // guia certa que tem uma copia perdida na pasta de outra pessoa: a certa esta ok
      if (x.tipo === 'dup' && porId[x.g.id].every(function (y) { return y === x || y.tipo === 'outra'; })) x.tipo = '';
    });
    guias.forEach(function (x) {
      // copia perdida de uma guia que ja esta certa na pasta da dona: basta tirar a copia
      if (x.tipo === 'outra' && x.g.id) x.copiaDe = porId[x.g.id].filter(function (y) { return y !== x && !y.tipo; })[0] || null;
      if (x.tipo) probs.push(x);
    });
    // para guia trocada: acha a PD de quem ela e (processo + valor escritos na guia)
    for (var i = 0; i < probs.length; i++) {
      var x = probs[i]; if ((x.tipo !== 'outra' && x.tipo !== 'valor') || x.copiaDe) continue;
      var cand = [];
      for (var j = 0; j < pds.length; j++) {
        var p = pds[j];
        if (digitos(p.k.valor) !== digitos(x.g.valor)) continue;
        var ctx2 = { proc: procDoCaso(p.c), nomes: [p.c.nome, p.f.Name] };
        var b = procBate(x.g, ctx2);
        if (b === false) { ctx2.maeProcs = await maeProcsDoCaso(p.c); b = procBate(x.g, ctx2); }
        if (b) cand.push(p);
      }
      // mesmo mes do arquivo trocado primeiro
      cand.sort(function (u, v) { return ((v.k.mm + v.k.aaaa) === (x.k ? x.k.mm + x.k.aaaa : '')) - ((u.k.mm + u.k.aaaa) === (x.k ? x.k.mm + x.k.aaaa : '')); });
      x.destino = cand[0] || null; x.destinoDuvida = cand.length > 1 && x.k && cand[1].k.mm + cand[1].k.aaaa === cand[0].k.mm + cand[0].k.aaaa;
    }
    conferindo = false; atualizaBotoes();
    mostrarConferencia(guias.length, probs, anoMin);
  }
  var NOMES_PROB = { outra: ['er', '⛔ Guia de outra pessoa/processo'], valor: ['er', '⛔ Valor da guia diferente do da PD'], proc: ['an', '⚠ Processo diferente (mesmo nome)'], dup: ['an', '⚠ Mesma guia (mesmo ID) em mais de uma pasta'], ilegivel: ['', 'não conferida'], erro: ['an', '⚠ Não consegui abrir'] };
  function mostrarConferencia(total, todos, anoMin) {
    // PDF que e imagem (escaneado) ou GRU federal: nao da para conferir; vai num resumo a parte
    var ileg = todos.filter(function (x) { return x.tipo === 'ilegivel'; });
    var probs = todos.filter(function (x) { return x.tipo !== 'ilegivel'; });
    var graves = probs.filter(function (x) { return NOMES_PROB[x.tipo][0] === 'er'; }).length;
    var moviveis = probs.filter(function (x) { return x.tipo === 'outra' && (x.copiaDe || (x.destino && !x.destinoDuvida)); });
    // guia com valor errado (ou de alguem que nao achei): emitir de novo a da PD da pasta e trocar
    var reemitir = probs.filter(function (x) { return (x.tipo === 'valor' || (x.tipo === 'outra' && !x.copiaDe && !x.destino)) && pdDaGuia(x); });
    var h = '<h4><span>✅ Conferência das guias de ' + anoMin + '+ : ' + (total - ileg.length) + ' conferidas – ' +
      (probs.length ? (graves ? '<span class="gdj_er">' + graves + ' com erro</span>' : '<span class="gdj_ok">nenhum erro</span>') + (probs.length - graves ? ', <span class="gdj_an">' + (probs.length - graves) + ' para olhar</span>' : '') : '<span class="gdj_ok">tudo certo ✔</span>') + '</span>' +
      '<button class="gdj_btn sec" id="gdj_fecConf">Fechar</button></h4>';
    if (ileg.length) h += '<details style="margin:0 0 8px"><summary style="cursor:pointer;color:#555">' + ileg.length + ' guia(s) não puderam ser conferidas (PDF escaneado/imagem ou GRU da Justiça Federal) – clique para ver</summary><ul style="margin:4px 0">' +
      ileg.map(function (x) { return '<li><a href="' + esc(linkArquivo(arqUrl(x.a, x.f.Name))) + '" target="_blank">' + esc(x.f.Name.slice(-90)) + '</a></li>'; }).join('') + '</ul></details>';
    if (probs.length) {
      probs.sort(function (a, b) { return (NOMES_PROB[a.tipo][0] === 'er' ? 0 : 1) - (NOMES_PROB[b.tipo][0] === 'er' ? 0 : 1) || a.f.Name.localeCompare(b.f.Name); });
      var contTipo = {}; probs.forEach(function (x) { contTipo[x.tipo] = (contTipo[x.tipo] || 0) + 1; });
      h += '<p style="margin:0 0 6px">Problema <select id="gdj_confFiltro"><option value="">Todos (' + probs.length + ')</option>' +
        ['outra', 'valor', 'dup', 'proc', 'erro'].filter(function (k) { return contTipo[k]; }).map(function (k) { return '<option value="' + k + '">' + NOMES_PROB[k][1] + ' (' + contTipo[k] + ')</option>'; }).join('') +
        '</select></p>';
      h += '<p style="margin:0 0 6px"><label><input type="checkbox" id="gdj_confTodas"> marcar todas da tela</label> ' +
        '<button class="gdj_btn sec" id="gdj_confErros">Marcar só as com erro (⛔)</button> ' +
        '<button class="gdj_btn" id="gdj_confCopiar" disabled title="Copia as linhas marcadas (problema, o que fazer e links) para colar no Teams – não apaga nada">📋 Copiar as marcadas (sem excluir)</button> ' +
        '<button class="gdj_btn sec" id="gdj_confReemitir" disabled title="Para cada guia marcada (de outra pessoa ou com valor errado): emite a guia certa da PD desta pasta; quando a nova subir, a errada sai da pasta">🔁 Reemitir as marcadas</button> ' +
        '<button class="gdj_btn sec" id="gdj_confExcluir" disabled title="Manda para a Lixeira do SharePoint as guias marcadas que são de outra pessoa/processo ou com valor diferente do da PD">🗑 Excluir as marcadas</button> ' +
        '<button class="gdj_btn sec" id="gdj_confCopiarExc" style="display:none" title="Copia, de todas as guias excluídas agora, o problema e o link da pasta, para mandar a quem vai verificar e emitir a correta">📋 Copiar as excluídas</button></p>';
      h += '<table id="gdj_up"><tr><th></th><th>Arquivo na pasta</th><th>Problema</th><th>O que está escrito na guia</th><th>De quem é</th></tr>';
      probs.forEach(function (x, i) {
        x.linhaConf = i;
        var url = arqUrl(x.a, x.f.Name), np = NOMES_PROB[x.tipo];
        h += '<tr data-c="' + i + '"><td style="white-space:nowrap"><input type="checkbox" class="confSel" data-i="' + i + '"> <button class="gdj_clip confUm" data-i="' + i + '" title="Copiar só esta (sem excluir)">📋</button></td><td><a href="' + esc(linkArquivo(url)) + '" target="_blank">📄 ' + esc(x.f.Name.slice(-95)) + '</a><br><a href="' + esc(linkPasta(x.a.ServerRelativeUrl)) + '" target="_blank"><small>📂 abrir pasta</small></a></td>' +
          '<td><span class="gdj_' + np[0] + '">' + np[1] + '</span>' + (x.tipo === 'valor' ? '<br><small>arquivo diz R$ ' + esc(x.k.valor) + '</small>' : '') + '</td>' +
          '<td>' + (x.g ? resumoGuia(x.g) : esc(x.erro || '')) + '</td>' +
          '<td class="dest">' + (x.copiaDe ? '<small>É uma <b>cópia</b>: a guia certa já está na pasta de <b>' + esc(pessoaDe(x.copiaDe.f.Name)) + '</b>. Esta cópia pode ir para a Lixeira.</small>' : x.destino ? '<b>' + esc(pessoaDe(x.destino.f.Name)) + '</b> ' + x.destino.k.mm + '/' + x.destino.k.aaaa + (x.destinoDuvida ? ' <span class="gdj_an">(confira o mês)</span>' : '') +
            '<br><a href="' + esc(linkPasta(x.destino.a.ServerRelativeUrl)) + '" target="_blank"><small>📂 pasta certa</small></a>' :
            x.tipo === 'valor' ? '<small>Nenhuma PD com esse valor: a guia foi emitida com valor errado – não pague; use 🔁 Reemitir abaixo</small>' : x.tipo === 'outra' ? '<small>Não achei a PD dona desta guia nas pastas da busca</small>' : '') + '</td></tr>';
      });
      h += '</table>';
      if (reemitir.length) h += '<p style="margin:0 0 6px"><button class="gdj_btn" id="gdj_reemitir">🔁 Reemitir do jeito certo as ' + reemitir.length + ' guias erradas</button> ' +
        '<small style="color:#555">Põe as PDs delas na lista, já marcadas. Emita pelo ▶ Emitir BB/CAIXA como sempre; quando a guia nova (conferida) subir, a errada vai para a Lixeira do SharePoint e a certa fica no lugar.</small></p>';
      if (moviveis.length) h += '<p style="margin:0 0 6px"><button class="gdj_btn" id="gdj_corrigir">↪ Corrigir as ' + moviveis.length + ' guias trocadas</button> ' +
        '<small style="color:#555">Cada guia vai para a pasta da PD dona dela, com o nome certo (cópia de guia que já está no lugar certo só sai); o arquivo errado vai para a Lixeira do SharePoint (dá para restaurar). Só mexe onde a pasta certa ainda não tem guia daquele mês.</small></p>';
    }
    $('gdj_envBox').innerHTML = '<div class="gdj_caixa">' + h + '</div>';
    $('gdj_fecConf').onclick = function () { $('gdj_envBox').innerHTML = ''; };
    if ($('gdj_corrigir')) $('gdj_corrigir').onclick = function () { corrigirTrocadas(moviveis, this); };
    if ($('gdj_reemitir')) $('gdj_reemitir').onclick = function () { prepararReemissao(reemitir, this); };
    if (probs.length) ligarCopiaConferencia(probs);
    $('gdj_body').scrollTop = 0;
    info(graves ? 'Conferência: ' + graves + ' guia(s) com erro. Veja a lista no topo.' : 'Conferência: nenhum erro' + (probs.length ? ' (' + probs.length + ' para olhar).' : '.'));
  }
  // marcar linhas da conferencia e copiar os links (para mandar no Teams/e-mail)
  function ligarCopiaConferencia(probs) {
    var caixas = function () { return Array.prototype.slice.call($('gdj_envBox').querySelectorAll('input.confSel')); };
    // so as linhas que aparecem com o filtro de problema
    var visiveisConf = function () { return caixas().filter(function (c) { return c.closest('tr').style.display !== 'none'; }); };
    $('gdj_confFiltro').onchange = function () {
      var f = this.value;
      caixas().forEach(function (c) {
        var mostra = !f || probs[+c.dataset.i].tipo === f;
        c.closest('tr').style.display = mostra ? '' : 'none';
        if (!mostra) c.checked = false; // escondida nao vai junto na copia/reemissao
      });
      $('gdj_confTodas').checked = false; atualiza();
    };
    function atualiza() {
      var n = caixas().filter(function (c) { return c.checked; }).length;
      $('gdj_confCopiar').disabled = !n;
      $('gdj_confCopiar').textContent = '📋 Copiar as marcadas (sem excluir)' + (n ? ' (' + n + ')' : '');
      var nx = probs.filter(function (x) { return x.excluida; }).length;
      $('gdj_confCopiarExc').style.display = nx ? '' : 'none';
      $('gdj_confCopiarExc').textContent = '📋 Copiar as excluídas (' + nx + ') – problema e link da pasta';
      var ne = marcadasExcluir().length;
      $('gdj_confExcluir').disabled = !ne;
      $('gdj_confExcluir').textContent = '🗑 Excluir as marcadas' + (ne ? ' (' + ne + ')' : '');
      var nr = marcadasReemitir().length;
      $('gdj_confReemitir').disabled = !nr;
      $('gdj_confReemitir').textContent = '🔁 Reemitir as marcadas' + (nr ? ' (' + nr + ')' : '');
    }
    function marcadasReemitir() {
      return caixas().filter(function (c) { return c.checked; }).map(function (c) { return probs[+c.dataset.i]; })
        .filter(function (x) { return (x.tipo === 'outra' || x.tipo === 'valor') && pdDaGuia(x); });
    }
    function marcadasExcluir() {
      return caixas().filter(function (c) { return c.checked; }).map(function (c) { return probs[+c.dataset.i]; })
        .filter(function (x) { return (x.tipo === 'outra' || x.tipo === 'valor') && !x.excluida; });
    }
    $('gdj_confExcluir').onclick = async function () {
      var lista = marcadasExcluir(); if (!lista.length) return;
      var nomes = lista.map(function (x) {
        if (x.tipo === 'valor') return '• ' + x.f.Name.slice(-90) + '\n    (valor errado: guia de R$ ' + (x.g ? x.g.valor : '?') + ', PD de R$ ' + (x.k ? x.k.valor : '?') + ' – não pague; a PD volta a ficar pendente para emitir de novo)';
        return '• ' + x.f.Name.slice(-90) + (x.copiaDe ? '\n    (cópia: a certa continua na pasta de ' + pessoaDe(x.copiaDe.f.Name) + ')' :
          x.destino ? '\n    ⚠ esta guia é de ' + pessoaDe(x.destino.f.Name) + ' ' + x.destino.k.mm + '/' + x.destino.k.aaaa + ' – se excluir, a pasta dela fica sem esta guia (para mover, use ↪ Corrigir)' : '');
      });
      if (!confirm('Excluir ' + lista.length + ' guia(s) errada(s)?\n\n' + nomes.join('\n') +
        '\n\nElas vão para a Lixeira do SharePoint (dá para restaurar por lá). A PD desta pasta volta a aparecer como pendente na próxima busca.')) return;
      var bt = this, ok = 0; bt.disabled = true;
      for (var i = 0; i < lista.length; i++) {
        var x = lista[i], tr = $('gdj_envBox').querySelector('tr[data-c="' + x.linhaConf + '"]');
        try {
          await lixeira(x.f.UniqueId); x.excluida = true; ok++;
          registrarObj({ tipo: 'excluida', pessoa: pessoaDe(x.f.Name), comp: x.k ? x.k.mm + '/' + x.k.aaaa : '', valor: x.k ? x.k.valor : '', pasta: x.a.ServerRelativeUrl, sec: secDe(x.a.ServerRelativeUrl), obs: NOMES_PROB[x.tipo][1].replace(/^[⛔⚠]+ ?/, '') + (x.g && x.g.legivel ? ' – na guia: processo ' + x.g.procTxt + ', R$ ' + x.g.valor : '') });
          if (tr) { tr.style.opacity = '.5'; tr.querySelector('td.dest').innerHTML += '<br><span class="gdj_ok">🗑 excluída (Lixeira)</span>'; tr.querySelector('input.confSel').checked = false; }
        } catch (e) { if (tr) tr.querySelector('td.dest').innerHTML += '<br><span class="gdj_er">não excluí: ' + esc(e.message) + '</span>'; }
        info('Excluindo: ' + (i + 1) + ' de ' + lista.length + '…');
      }
      atualiza();
      info(ok + ' de ' + lista.length + ' guia(s) excluída(s) (estão na Lixeira do SharePoint). Faça a busca de novo para ver as PDs que ficaram pendentes.');
    };
    $('gdj_confReemitir').onclick = function () {
      var lista = marcadasReemitir(); if (!lista.length) return;
      var nomes = lista.map(function (x) { return '• ' + pessoaDe(x.f.Name) + (x.k ? ' ' + x.k.mm + '/' + x.k.aaaa : '') + (x.copiaDe ? ' (cópia: vai para a Lixeira)' : x.tipo === 'outra' && x.destino ? ' (a errada é de ' + pessoaDe(x.destino.f.Name) + ': vai para a pasta dela, se estiver livre)' : ' (a errada vai para a Lixeira)'); });
      if (!confirm('Reemitir a guia certa destas PDs?\n\n' + nomes.join('\n') + '\n\nAs PDs entram na lista já marcadas. Emita pelo ▶ Emitir BB/CAIXA e suba pelo 📥. A guia errada só sai da pasta quando a nova (conferida) subir.')) return;
      prepararReemissao(lista, this);
    };
    caixas().forEach(function (c) { c.onchange = atualiza; });
    $('gdj_confTodas').onchange = function () { var v = this.checked; visiveisConf().forEach(function (c) { c.checked = v; }); atualiza(); };
    $('gdj_confErros').onclick = function () {
      caixas().forEach(function (c) { c.checked = false; });
      visiveisConf().forEach(function (c) { c.checked = NOMES_PROB[probs[+c.dataset.i].tipo][0] === 'er'; });
      $('gdj_confTodas').checked = false; atualiza();
    };
    $('gdj_confCopiar').onclick = function () {
      copiarConf(caixas().filter(function (c) { return c.checked; }).map(function (c) { return probs[+c.dataset.i]; }), this, '');
    };
    Array.prototype.forEach.call($('gdj_envBox').querySelectorAll('button.confUm'), function (b) {
      b.onclick = function () { copiarConf([probs[+b.dataset.i]], b, ''); };
    });
    $('gdj_confCopiarExc').onclick = function () {
      copiarConf(probs.filter(function (x) { return x.excluida; }), this, 'Guias excluídas para verificar e corrigir');
    };
    function copiarConf(marc, bt, titulo) {
      var sec = marc.length ? secDe(marc[0].a.ServerRelativeUrl) : '';
      var hoje = new Date().toLocaleDateString('pt-BR');
      var tit = (titulo || 'Conferência de guias') + (sec ? ' – ' + sec : '') + ' – ' + hoje + ' – ' + marc.length + (marc.length === 1 ? ' guia' : ' guias');
      var txt = [tit, ''], html = ['<p><b>' + esc(tit) + '</b></p>'];
      marc.forEach(function (x, i) {
        var g = x.g || {}, comp = x.k ? x.k.mm + '/' + x.k.aaaa : '';
        var cab = (i + 1) + '. ' + pessoaDe(x.f.Name) + (comp ? ' – ' + comp : '');
        var prob = NOMES_PROB[x.tipo][1];
        var det = [];
        if (x.tipo === 'valor') det.push('Valor da PD: R$ ' + x.k.valor + '  |  Valor na guia: R$ ' + g.valor);
        else if (g.legivel && x.k) det.push('Valor: R$ ' + g.valor);
        if (g.legivel) det.push('Processo na guia: ' + g.procTxt + (g.id ? '  |  ID da guia: ' + g.id : ''));
        if (x.copiaDe) det.push('É uma cópia: a guia certa já está na pasta de ' + pessoaDe(x.copiaDe.f.Name));
        else if (x.destino) det.push('Esta guia é de: ' + pessoaDe(x.destino.f.Name) + ' – ' + x.destino.k.mm + '/' + x.destino.k.aaaa);
        if (x.excluida) det.push('Situação: a guia errada foi EXCLUÍDA (está na Lixeira do SharePoint). A pasta ficou sem guia deste mês – verificar e emitir a correta.');
        else det.push('O que fazer: ' + ({
          outra: x.copiaDe ? 'é só uma cópia – pode excluir esta' : x.destino ? 'mover para a pasta certa e emitir a guia certa desta PD' : 'conferir de quem é a guia e emitir a guia certa desta PD',
          valor: 'NÃO PAGAR esta guia; emitir de novo com o valor da PD',
          proc: 'conferir se o processo da guia é o certo para esta PD (é da mesma pessoa, mas outro número)',
          dup: 'a mesma guia está em mais de uma pasta – conferir qual é a certa',
          erro: 'abrir a guia e conferir à mão'
        }[x.tipo] || 'conferir'));
        var lg = x.excluida ? '' : linkArquivo(arqUrl(x.a, x.f.Name)), lp = linkPasta(x.a.ServerRelativeUrl), lc = x.destino && !x.copiaDe ? linkPasta(x.destino.a.ServerRelativeUrl) : '';
        // texto simples: cada link sozinho na linha, sem espacos
        txt.push(cab, prob);
        det.forEach(function (d) { txt.push(d); });
        if (lg) txt.push('Abrir guia: ' + lg);
        txt.push('Abrir pasta: ' + lp);
        if (lc) txt.push('Pasta certa: ' + lc);
        txt.push('');
        // texto formatado (Teams/Outlook): links curtos clicaveis
        html.push('<p><b>' + esc(cab) + '</b><br>' + esc(prob) + (det.length ? '<br>' + det.map(esc).join('<br>') : '') +
          '<br>' + (lg ? '<a href="' + esc(lg) + '">📄 Abrir guia</a> &nbsp;·&nbsp; ' : '') + '<a href="' + esc(lp) + '">📂 Abrir pasta</a>' +
          (lc ? ' &nbsp;·&nbsp; <a href="' + esc(lc) + '">📂 Pasta certa</a>' : '') + '</p>');
      });
      var plano = txt.join('\n').trim(), rico = html.join('');
      function ok() {
        if (bt.classList.contains('confUm')) { bt.textContent = '✔'; setTimeout(function () { bt.textContent = '📋'; }, 2000); return; }
        bt.textContent = '✔ Copiado – cole no Teams ou no e-mail'; setTimeout(atualiza, 3000);
      }
      try {
        if (window.ClipboardItem) {
          navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob([rico], { type: 'text/html' }), 'text/plain': new Blob([plano], { type: 'text/plain' }) })])
            .then(ok, function () { navigator.clipboard.writeText(plano).then(ok, function () { prompt('Copie:', plano); }); });
        } else navigator.clipboard.writeText(plano).then(ok, function () { prompt('Copie:', plano); });
      } catch (e) { prompt('Copie:', plano); }
    }
  }
  // a pasta da PD d ainda nao tem guia daquele mes/valor?
  function vagaLivre(arqs, d) {
    var alvo = nomeGuia(d.f.Name).toLowerCase();
    return !arqs.some(function (f) {
      if (f.Name.toLowerCase() === alvo) return true;
      var k = ehGuia(f.Name) ? competencia(f.Name) : null;
      return k && guiaDaPD(f.Name, k, d.k, nomeGuia(d.f.Name)) && digitos(k.valor) === digitos(d.k.valor);
    });
  }
  // PD da pasta a que o arquivo de guia pertence (mesmo nome "... - Guia", ou mesmo mes e valor do nome)
  function pdDaGuia(x) {
    if (!x.k || !x.c) return null;
    var cand = [];
    x.c.anos.forEach(function (a) {
      (a.arqs || []).forEach(function (f) {
        if (!ehPD(f.Name)) return;
        var k = competencia(f.Name);
        if (k && guiaDaPD(x.f.Name, x.k, k, nomeGuia(f.Name))) cand.push({ f: f, a: a, k: k });
      });
    });
    return cand.filter(function (p) { return normNome(nomeGuia(p.f.Name)) === normNome(x.f.Name); })[0] ||
      cand.filter(function (p) { return digitos(p.k.valor) === digitos(x.k.valor); })[0] || null;
  }
  function prepararReemissao(lista, bt) {
    var n = 0;
    lista.forEach(function (x) {
      var p = pdDaGuia(x); if (!p) return;
      var l = porChave(p.f.UniqueId);
      if (!l) { l = novaLinha(x.c, p.f, p.a, p.k, maeDoCaso(x.c)); linhas.push(l); }
      l.substitui = { id: x.f.UniqueId, nome: x.f.Name, destino: x.tipo === 'outra' && !x.copiaDe ? x.destino : null };
      l.st = ''; l.stc = ''; l.gerada = false; l.arqUrl = '';
      l.sel = l.podeEmitir(); n++;
    });
    preencheCompetencias();
    $('gdj_fsit').value = 'abertas'; $('gdj_fbanco').value = ''; $('gdj_filtro').value = '';
    desenhar();
    if (linhas.some(function (l) { return l.maeId && !l.banco; })) identificarBancos(false);
    if (bt.id === 'gdj_confReemitir') bt.textContent = '✔ ' + n + ' PD(s) na lista – emita lá embaixo';
    else bt.outerHTML = '<span class="gdj_ok">✔ ' + n + ' PD(s) postas na lista e marcadas (🔁 Reemissão). Emita pelo ▶ Emitir BB / ▶ Emitir CAIXA lá embaixo.</span>';
    info(n + ' PD(s) para reemitir estão marcadas na lista. Clique em ▶ Emitir BB / ▶ Emitir CAIXA. Não paguem as guias erradas.');
  }
  // move as guias trocadas para a PD certa. Vai em rodadas: quando uma sai da pasta errada,
  // a vaga dela libera a proxima da "fila" (troca em cadeia).
  async function corrigirTrocadas(lista, bt) {
    if (!confirm('Corrigir ' + lista.length + ' guia(s) trocada(s)?\n\nCada guia é copiada para a pasta da PD dona dela, com o nome certo, e o arquivo errado vai para a Lixeira do SharePoint (dá para restaurar).' +
      (lista.some(function (x) { return x.copiaDe; }) ? '\nCópias de guias que já estão no lugar certo só vão para a Lixeira.' : ''))) return;
    bt.disabled = true;
    var feitas = 0, faltam = lista.slice(), progresso = true;
    while (faltam.length && progresso) {
      progresso = false;
      for (var i = 0; i < faltam.length; i++) {
        var x = faltam[i], d = x.destino;
        try {
          if (x.copiaDe) {
            await lixeira(x.f.UniqueId);
            x.movida = true; feitas++; progresso = true; faltam.splice(i, 1); i--;
            registrarObj({ tipo: 'excluida', pessoa: pessoaDe(x.f.Name), comp: x.k ? x.k.mm + '/' + x.k.aaaa : '', valor: x.k ? x.k.valor : '', pasta: x.a.ServerRelativeUrl, sec: secDe(x.a.ServerRelativeUrl), obs: 'cópia de guia que já estava certa na pasta de ' + pessoaDe(x.copiaDe.f.Name) });
            continue;
          }
          var arqs = await arquivosDe(d.a.UniqueId);
          if (!vagaLivre(arqs, d)) continue;
          var u8 = await baixarArquivo(x.f.UniqueId);
          await subir(d.a.UniqueId, nomeGuia(d.f.Name), u8);
          await lixeira(x.f.UniqueId);
          x.movida = true; feitas++; progresso = true;
          faltam.splice(i, 1); i--;
          registrarObj({ tipo: 'corrigida', pessoa: pessoaDe(d.f.Name), comp: d.k.mm + '/' + d.k.aaaa, valor: d.k.valor, arq: arqUrl(d.a, nomeGuia(d.f.Name)), pasta: d.a.ServerRelativeUrl, sec: secDe(d.a.ServerRelativeUrl), obs: 'estava na pasta de ' + pessoaDe(x.f.Name) });
          info('Guias postas no lugar certo: ' + feitas + ' de ' + lista.length + '…');
        } catch (e) { x.erroMov = e.message; }
      }
    }
    lista.forEach(function (x) {
      var tr = $('gdj_envBox').querySelector('tr[data-c="' + x.linhaConf + '"]');
      if (!tr) return;
      tr.querySelector('td.dest').innerHTML += '<br>' + (x.movida ? '<span class="gdj_ok">✔ ' + (x.copiaDe ? 'cópia foi para a Lixeira' : 'movida para a pasta certa') + '</span>' : '<span class="gdj_er">não movida' + (x.erroMov ? ': ' + esc(x.erroMov) : ' – a pasta certa já tem guia desse mês') + '</span>');
    });
    bt.outerHTML = '<span class="gdj_ok">✔ ' + feitas + ' de ' + lista.length + ' guia(s) corrigidas.</span>' + (feitas < lista.length ? ' <span class="gdj_an">As outras precisam ser vistas à mão.</span>' : '');
    info('Correção: ' + feitas + ' de ' + lista.length + ' guia(s) postas no lugar certo. Faça a busca de novo para atualizar a lista.');
  }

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
      var cf = await conferirPdf(l, u8);
      if (cf.prob.length) {
        if (!confirm('⚠ ATENÇÃO: esta guia NÃO bate com a PD de ' + tit(l) + ' ' + l.comp.mm + '/' + l.comp.aaaa + ':\n\n- ' + cf.prob.join('\n- ') +
          '\n\nNa guia: processo ' + (cf.g.procTxt || '?') + ', R$ ' + (cf.g.valor || '?') + '\n\nSubir mesmo assim?')) return;
      } else if (!confirm('Subir "' + f.name + '" como\n\n' + l.guia + '\n\nna pasta ' + l.comp.aaaa + ' do processo?\n\n✔ Conferido: processo e valor da guia batem com a PD.')) return;
      try { status(l, 'Enviando…', 'an'); await salvarGuia(l, u8, { forcar: true }); desenhar(); }
      catch (e) { status(l, 'Erro: ' + e.message, 'er'); }
    };
    inp.click();
  }

  // Cada PDF baixado e ligado a PD pelo que esta ESCRITO na guia (processo + valor, e o ID quando o BB mostrou).
  // O nome do arquivo so desempata (ex.: mesmo processo e mesmo valor em meses diferentes).
  // Nunca liga "pela ordem": guia que nao bate com nenhuma PD fica para a pessoa escolher.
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
    $('gdj_upArea').innerHTML = '<p>Lendo os PDFs…</p>';
    for (var i = 0; i < files.length; i++) {
      var u8 = new Uint8Array(await files[i].arrayBuffer()), g;
      try { g = infoGuia(await textoPdf(u8)); } catch (e) { g = infoGuia(''); }
      var nArq = normNome(files[i].name), achou = null, pela = '', aviso = '';
      if (g.legivel) {
        var cands = pendentes.filter(function (l) { return !usadas[l.chave] && digitos(l.valor) === digitos(g.valor); });
        var ok = [];
        for (var c = 0; c < cands.length; c++) {
          var b = procBate(g, ctxDe(cands[c]));
          if (b === false) { await procsDaMae(cands[c]); b = procBate(g, ctxDe(cands[c])); }
          if (b) ok.push(cands[c]);
        }
        var porId = g.id ? ok.filter(function (l) { return (l.idsNovos || []).indexOf(g.id) >= 0; }) : [];
        var porNome = ok.filter(function (l) { return normNome(l.guia) === nArq; });
        if (porId.length) { achou = porId[0]; pela = 'ID'; }
        else if (porNome.length) { achou = porNome[0]; pela = 'conteúdo'; }
        else if (ok.length === 1) { achou = ok[0]; pela = 'conteúdo'; }
        else if (ok.length > 1) {
          ok.sort(function (x, y) { return (y.gerada - x.gerada) || (x.comp.aaaa + x.comp.mm).localeCompare(y.comp.aaaa + y.comp.mm); });
          achou = ok[0]; pela = 'confira'; aviso = 'mesmo processo e valor em ' + ok.length + ' meses – confira o mês';
        } else aviso = 'não bate com nenhuma PD da lista (processo ' + g.procTxt + ', R$ ' + g.valor + ')';
      } else {
        // PDF sem texto legivel: so pelo nome exato, e marcado para conferir
        achou = pendentes.filter(function (l) { return !usadas[l.chave] && normNome(l.guia) === nArq; })[0] || null;
        pela = achou ? 'confira' : ''; aviso = 'não deu para ler o PDF' + (achou ? ' – ligado só pelo nome do arquivo, confira' : ' – escolha a PD');
      }
      if (achou) usadas[achou.chave] = 1;
      envios.push({ arq: files[i], u8: u8, l: achou, pela: pela, g: g, aviso: aviso, ok: ehPdf(u8) });
    }
    desenharEnvios(pendentes);
  }
  function desenharEnvios(pendentes) {
    var ops = '<option value="">— escolha a PD —</option>' + pendentes.map(function (l) { return '<option value="' + l.chave + '">' + esc(tit(l) + ' ' + l.comp.mm + '/' + l.comp.aaaa + ' – R$ ' + l.valor) + '</option>'; }).join('');
    var h = '<table id="gdj_up"><tr><th>Arquivo baixado</th><th>O que está escrito na guia</th><th>Vai para a PD</th><th></th></tr>';
    envios.forEach(function (e, i) {
      h += '<tr><td>' + esc(e.arq.name) + (e.ok ? '' : ' <span class="gdj_er">(não é PDF)</span>') + '</td><td>' + resumoGuia(e.g) + '</td><td><select data-i="' + i + '">' + ops + '</select>' +
        '<div class="dst" data-i="' + i + '">' + htmlDestino(e) + '</div>' +
        (e.aviso ? '<span class="' + (e.l ? 'gdj_an' : 'gdj_er') + '">' + esc(e.aviso) + '</span>' : '') + '</td><td class="upst" data-i="' + i + '"></td></tr>';
    });
    h += '</table><label style="display:block;margin:0 0 8px"><input type="checkbox" id="gdj_copiaLocal" checked> Baixar também uma cópia de cada guia com o nome certo (… - Guia.pdf)</label><button class="gdj_btn" id="gdj_enviarUp">⬆ Enviar ' + envios.length + (envios.length === 1 ? ' guia' : ' guias') + ' ao SharePoint</button> <button class="gdj_btn sec" id="gdj_cancUp">Cancelar</button>';
    $('gdj_upArea').innerHTML = h;
    Array.prototype.forEach.call($('gdj_upArea').querySelectorAll('select[data-i]'), function (s) {
      var e = envios[+s.dataset.i];
      if (e.l) s.value = e.l.chave;
      s.onchange = function () { e.l = porChave(this.value); e.pela = 'mão'; $('gdj_upArea').querySelector('.dst[data-i="' + s.dataset.i + '"]').innerHTML = htmlDestino(e); };
    });
    $('gdj_cancUp').onclick = function () { envios = []; $('gdj_upArea').innerHTML = ''; $('gdj_upBox').style.display = 'none'; };
    $('gdj_enviarUp').onclick = enviarTodos;
  }
  // mostra para qual pasta vai e o que confere (processo, valor, nome) entre a guia e a PD escolhida
  function htmlDestino(e) {
    if (!e.l) return '';
    var l = e.l, g = e.g || {}, pr = g.legivel ? procBate(g, ctxDe(l)) : null, vl = g.legivel ? digitos(g.valor) === digitos(l.valor) : null, nm = g.legivel ? nomeBate(l.titulo, g.partes) : null;
    function m(v, txt) { return v === true ? '<span class="gdj_ok">✔ ' + txt + '</span>' : v === false ? '<span class="gdj_er">✖ ' + txt + '</span>' : '<span style="color:#999">? ' + txt + '</span>'; }
    var casoNome = l.caso ? l.caso.nome : '';
    return '<small>' + m(pr, 'processo') + ' · ' + m(vl, 'valor') + ' · ' + (nm === true ? m(true, 'nome') : '<span style="color:#999" title="Guias do TJ trazem o nome do autor, não da pessoa">nome não aparece na guia</span>') +
      '<br>📂 Vai para: <a href="' + esc(linkPasta(l.anoUrl)) + '" target="_blank">' + esc((casoNome.length > 70 ? '…' + casoNome.slice(-70) : casoNome) + ' / ' + l.comp.aaaa) + '</a>' +
      '<br>📄 Nome: ' + esc(l.guia.length > 80 ? '…' + l.guia.slice(-80) : l.guia) + '</small><br>';
  }
  async function enviarTodos() {
    var vistos = {};
    for (var i = 0; i < envios.length; i++) {
      var e = envios[i];
      if (!e.l) continue;
      if (vistos[e.l.chave]) { alert('Duas guias estão indo para a mesma PD (' + e.l.titulo + '). Corrija antes de enviar.'); return; }
      vistos[e.l.chave] = 1;
    }
    // escolhida a mao (ou duvidosa) e o conteudo nao bate: mostra e pede confirmacao
    var duvidas = [];
    for (var k = 0; k < envios.length; k++) {
      var y = envios[k]; if (!y.l || !y.ok) continue;
      if (y.g.legivel && procBate(y.g, ctxDe(y.l)) === false) await procsDaMae(y.l);
      y.prob = problemasGuia(y.l, y.g);
      if (y.prob.length) duvidas.push('• ' + y.arq.name + ' → ' + tit(y.l) + ' ' + y.l.comp.mm + '/' + y.l.comp.aaaa + ':\n   ' + y.prob.join('; '));
    }
    if (duvidas.length && !confirm('⚠ ATENÇÃO: ' + duvidas.length + ' guia(s) NÃO batem com a PD escolhida:\n\n' + duvidas.join('\n') +
      '\n\nOK = enviar mesmo assim    Cancelar = voltar e corrigir')) return;
    // resumo final: cada guia e a pasta para onde vai
    var resumo = envios.filter(function (y) { return y.l && y.ok; }).map(function (y) {
      return '• ' + tit(y.l) + ' ' + y.l.comp.mm + '/' + y.l.comp.aaaa + ' – R$ ' + y.l.valor + (y.g && y.g.legivel ? ' (guia: proc. ' + y.g.procTxt + ')' : '') +
        '\n   → pasta ' + (y.l.caso ? y.l.caso.nome.slice(0, 60) : '') + ' / ' + y.l.comp.aaaa;
    });
    if (!resumo.length) return;
    if (!confirm('Confira os destinos antes de enviar (' + resumo.length + '):\n\n' + resumo.join('\n') +
      '\n\nAntes de cada envio o painel confere de novo se a pasta é a da PD; depois de enviar, confere se o arquivo ficou lá.')) return;
    $('gdj_enviarUp').disabled = true;
    var copia = $('gdj_copiaLocal') && $('gdj_copiaLocal').checked;
    for (var j = 0; j < envios.length; j++) {
      var x = envios[j], td = $('gdj_upArea').querySelector('.upst[data-i="' + j + '"]');
      if (!x.l || !x.ok) { td.innerHTML = '<span class="gdj_an">pulado</span>'; continue; }
      td.innerHTML = 'enviando…';
      try {
        await salvarGuia(x.l, x.u8, { forcar: true });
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
