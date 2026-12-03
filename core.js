/* Núcleo de padronização: funções puras, sem dependência do Excel.
   Usado pelo task pane (navegador) e pelos testes (Node). */
(function (root) {
  "use strict";

  var DEFAULT_FIELDS = [
    { campo: "Exportador", sinonimos: "exportador, shipper, seller, vendedor, razão social exportador, fornecedor, supplier, exporter", direcao: "auto" },
    { campo: "Importador", sinonimos: "importador, consignee, buyer, comprador, razão social importador, cliente, importer, sold to", direcao: "auto" },
    { campo: "Nº Invoice", sinonimos: "invoice no, invoice number, nº invoice, numero da invoice, número da fatura, factura n, factura no, invoice, fatura", direcao: "auto" },
    { campo: "Data", sinonimos: "data, date, data de emissão, fecha, invoice date, issue date", direcao: "auto" },
    { campo: "Incoterm", sinonimos: "incoterm, incoterms, condição de venda, terms of delivery, trade terms", direcao: "auto" },
    { campo: "País de origem", sinonimos: "país de origem, country of origin, origin, pais de origen, origem", direcao: "auto" },
    { campo: "Porto de embarque", sinonimos: "porto de embarque, port of loading, pol, puerto de embarque, loading port, from port", direcao: "auto" },
    { campo: "Porto de destino", sinonimos: "porto de destino, port of discharge, pod, port of destination, puerto de destino, destino", direcao: "auto" },
    { campo: "Moeda", sinonimos: "moeda, currency, moneda, divisa", direcao: "auto" },
    { campo: "Valor total", sinonimos: "valor total, total amount, total value, importe total, total fob, total", direcao: "auto" },
    { campo: "Peso bruto (kg)", sinonimos: "peso bruto, gross weight, g w, gw, peso bruto kg, gross weight kg", direcao: "auto" },
    { campo: "Peso líquido (kg)", sinonimos: "peso líquido, net weight, n w, nw, peso neto, peso liquido kg, net weight kg", direcao: "auto" },
    { campo: "NCM / HS Code", sinonimos: "ncm, hs code, sh, código ncm, codigo arancelario, hts, h s code, tariff code", direcao: "auto" },
    { campo: "Qtd. volumes", sinonimos: "volumes, quantidade de volumes, packages, no of packages, bultos, cartons, qtd volumes, total packages", direcao: "auto" }
  ];

  function normalize(s) {
    if (s === null || s === undefined) return "";
    return String(s)
      .normalize("NFD").replace(/[\u0300-\u036f]/g, "")
      .toLowerCase()
      .replace(/\bn\s*[º°o]\s*\.?(?=\s|$)/g, "n ")   // "Nº", "N°", "No." -> "n"
      .replace(/[º°ª]/g, " ")
      .replace(/[^a-z0-9]+/g, " ")
      .replace(/\s+/g, " ")
      .trim();
  }

  function levenshtein(a, b) {
    if (a === b) return 0;
    var m = a.length, n = b.length;
    if (!m) return n; if (!n) return m;
    var prev = new Array(n + 1), cur = new Array(n + 1), i, j;
    for (j = 0; j <= n; j++) prev[j] = j;
    for (i = 1; i <= m; i++) {
      cur[0] = i;
      for (j = 1; j <= n; j++) {
        var cost = a.charCodeAt(i - 1) === b.charCodeAt(j - 1) ? 0 : 1;
        cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + cost);
      }
      var t = prev; prev = cur; cur = t;
    }
    return prev[n];
  }

  function parseSynonyms(text) {
    var seen = {}, out = [];
    String(text || "").split(/[,;\n]/).forEach(function (s) {
      var n = normalize(s);
      if (n && !seen[n]) { seen[n] = 1; out.push(n); }
    });
    return out;
  }

  /* Pontua quão bem o texto de uma célula (normalizado) corresponde a um sinônimo. */
  function scoreLabel(t, s) {
    if (!t || !s) return 0;
    if (t === s) return 1;
    var tw = t.split(" "), sw = s.split(" ");
    var padded = " " + t + " ";
    if (padded.indexOf(" " + s + " ") >= 0 && tw.length <= sw.length + 3) {
      return t.indexOf(s) === 0 ? 0.92 : 0.85;
    }
    if (s.length >= 5) {
      var tol = s.length >= 12 ? 2 : 1;
      if (levenshtein(t, s) <= tol) return 0.75;
      // compara só o início da célula, com o mesmo nº de palavras do sinônimo
      if (tw.length > sw.length && tw.length <= sw.length + 3) {
        var head = tw.slice(0, sw.length).join(" ");
        if (levenshtein(head, s) <= tol) return 0.7;
      }
    }
    return 0;
  }

  function splitInline(raw) {
    if (typeof raw !== "string") return null;
    var i = raw.indexOf(":");
    if (i <= 0) return null;
    var label = raw.slice(0, i), value = raw.slice(i + 1).trim();
    if (!value) return { label: label, value: null };
    return { label: label, value: value };
  }

  function isEmpty(v) { return v === null || v === undefined || (typeof v === "string" && v.trim() === ""); }

  function colName(c) {
    var s = ""; c = c + 1;
    while (c > 0) { var m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); }
    return s;
  }
  function addr(r, c, r0, c0) { return colName(c + (c0 || 0)) + (r + 1 + (r0 || 0)); }

  /* Extrai os campos de uma matriz de valores.
     values: matriz 2D (como range.values); formats: matriz paralela de numberFormat (opcional)
     r0/c0: deslocamento da usedRange dentro da aba (para endereços corretos). */
  function extract(values, fields, opts) {
    opts = opts || {};
    var formats = opts.formats || null, r0 = opts.rowOffset || 0, c0 = opts.colOffset || 0;
    var fieldSyn = fields.map(function (f) { return parseSynonyms(f.sinonimos + "," + f.campo); });
    var rows = values.length, cols = rows ? values[0].length : 0;

    // 1) Candidatos: cada célula de texto vs. cada campo
    var cells = [], candidates = [];
    for (var r = 0; r < rows; r++) {
      for (var c = 0; c < cols; c++) {
        var raw = values[r][c];
        if (typeof raw !== "string" || !raw.trim()) continue;
        var inl = splitInline(raw);
        var t = normalize(inl ? inl.label : raw);
        if (!t || t.length > 60 || /^[0-9]/.test(t)) continue; // rótulos não começam com número
        var cell = { r: r, c: c, t: t, inline: inl ? inl.value : null, best: 0 };
        cells.push(cell);
        for (var f = 0; f < fields.length; f++) {
          var best = 0, bestSyn = null;
          for (var k = 0; k < fieldSyn[f].length; k++) {
            var sc = scoreLabel(t, fieldSyn[f][k]);
            if (sc > best) { best = sc; bestSyn = fieldSyn[f][k]; }
          }
          if (best > 0) {
            candidates.push({ f: f, cell: cell, score: best, syn: bestSyn });
            if (best > cell.best) cell.best = best;
          }
        }
      }
    }
    var labelAt = {};
    cells.forEach(function (x) { if (x.best >= 0.7) labelAt[x.r + "," + x.c] = true; });

    function isLabel(r, c) { return !!labelAt[r + "," + c]; }

    function look(cell, dir) {
      var dr = dir === "abaixo" ? 1 : 0, dc = dir === "abaixo" ? 0 : 1;
      var max = dir === "abaixo" ? 3 : 4;
      for (var i = 1; i <= max; i++) {
        var rr = cell.r + dr * i, cc = cell.c + dc * i;
        if (rr >= rows || cc >= cols) return null;
        var v = values[rr][cc];
        if (isEmpty(v)) continue;
        if (isLabel(rr, cc)) return null; // bateu em outro rótulo: valor não está nessa direção
        return { r: rr, c: cc, value: v, format: formats ? formats[rr][cc] : null };
      }
      return null;
    }

    function valueFor(cell, dir) {
      if (cell.inline !== null && cell.inline !== undefined) {
        return { r: cell.r, c: cell.c, value: cell.inline, format: null, method: "mesma célula" };
      }
      var order = dir === "direita" ? ["direita"] : dir === "abaixo" ? ["abaixo"] : ["direita", "abaixo"];
      for (var i = 0; i < order.length; i++) {
        var v = look(cell, order[i]);
        if (v) { v.method = order[i]; return v; }
      }
      return null;
    }

    // 2) Atribuição gulosa: maior pontuação primeiro; cada célula serve a um campo só
    candidates.sort(function (a, b) {
      return b.score - a.score || a.cell.r - b.cell.r || a.cell.c - b.cell.c;
    });
    var usedCell = {}, results = fields.map(function (fd) {
      return { campo: fd.campo, status: "nao_encontrado", value: null };
    });
    candidates.forEach(function (cd) {
      var res = results[cd.f];
      if (res.status !== "nao_encontrado") return;
      var key = cd.cell.r + "," + cd.cell.c;
      if (usedCell[key]) return;
      var v = valueFor(cd.cell, fields[cd.f].direcao || "auto");
      if (!v) return;
      usedCell[key] = true;
      results[cd.f] = {
        campo: fields[cd.f].campo,
        status: cd.score >= 0.85 ? "ok" : "revisar",
        score: cd.score,
        rotulo: values[cd.cell.r][cd.cell.c],
        sinonimo: cd.syn,
        celulaRotulo: addr(cd.cell.r, cd.cell.c, r0, c0),
        celulaValor: addr(v.r, v.c, r0, c0),
        metodo: v.method,
        value: v.value,
        format: v.format
      };
    });
    return results;
  }

  var api = {
    DEFAULT_FIELDS: DEFAULT_FIELDS, normalize: normalize, levenshtein: levenshtein,
    parseSynonyms: parseSynonyms, scoreLabel: scoreLabel, extract: extract, colName: colName
  };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.Padronizador = api;
})(typeof self !== "undefined" ? self : this);
