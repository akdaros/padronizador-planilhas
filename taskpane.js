/* global Office, Excel, Padronizador, Exemplos */
(function () {
  "use strict";
  var OUT = "Padronizado", LOG = "Log_Padronizacao", KEY = "padronizador.campos.v1";
  var SAIDAS = [OUT, LOG];
  var P = Padronizador;
  var state = { fields: loadFields(), selected: {}, sheets: [], inExcel: false, lastIssues: [] };

  function $(id) { return document.getElementById(id); }
  function el(tag, cls, text) { var e = document.createElement(tag); if (cls) e.className = cls; if (text !== undefined) e.textContent = text; return e; }

  // ---------- Mapa de campos (persistência local) ----------
  function loadFields() {
    try { var s = JSON.parse(localStorage.getItem(KEY)); if (Array.isArray(s) && s.length) return s; } catch (e) { /* ignora */ }
    return JSON.parse(JSON.stringify(P.DEFAULT_FIELDS));
  }
  function saveFields() { try { localStorage.setItem(KEY, JSON.stringify(state.fields)); } catch (e) { /* ignora */ } }

  function renderFields() {
    var box = $("field-list"); box.innerHTML = "";
    state.fields.forEach(function (f, i) {
      var card = el("div", "campo");
      var top = el("div", "campo-topo");
      var name = el("input"); name.value = f.campo; name.setAttribute("aria-label", "Nome do campo padronizado");
      name.addEventListener("input", function () { f.campo = name.value; saveFields(); });
      var del = el("button", "btn-remover", "×"); del.setAttribute("aria-label", "Remover campo " + f.campo);
      del.addEventListener("click", function () { state.fields.splice(i, 1); saveFields(); renderFields(); });
      top.appendChild(name); top.appendChild(del); card.appendChild(top);

      var lb = el("label", null, "Sinônimos procurados (separados por vírgula)"); card.appendChild(lb);
      var ta = el("textarea"); ta.value = f.sinonimos;
      ta.addEventListener("input", function () { f.sinonimos = ta.value; saveFields(); });
      card.appendChild(ta);

      card.appendChild(el("label", null, "Onde está o valor"));
      var seg = el("div", "segmento");
      [["auto", "Auto"], ["direita", "À direita"], ["abaixo", "Abaixo"]].forEach(function (o) {
        var b = el("button", (f.direcao || "auto") === o[0] ? "sel" : "", o[1]);
        b.addEventListener("click", function () { f.direcao = o[0]; saveFields(); renderFields(); });
        seg.appendChild(b);
      });
      card.appendChild(seg);
      box.appendChild(card);
    });
  }

  // ---------- Avisos ----------
  function aviso(msg, tipo) {
    var a = $("aviso"); a.textContent = msg; a.className = "aviso " + (tipo || "");
    if (tipo === "sucesso") setTimeout(function () { a.classList.add("escondido"); }, 5000);
  }
  function semAviso() { $("aviso").className = "aviso escondido"; }
  function ocupado(btn, on, texto) {
    if (on) { btn.dataset.txt = btn.textContent; btn.textContent = texto || "Processando…"; btn.disabled = true; }
    else { btn.textContent = btn.dataset.txt || btn.textContent; btn.disabled = false; }
  }
  function erro(e) { console.error(e); aviso("Algo deu errado: " + (e && e.message ? e.message : e), "erro"); }

  // ---------- Lista de abas ----------
  function refreshSheets() {
    if (!state.inExcel) { renderSheets(); return Promise.resolve(); }
    return Excel.run(function (ctx) {
      var ws = ctx.workbook.worksheets; ws.load("items/name");
      return ctx.sync().then(function () {
        var names = ws.items.map(function (w) { return w.name; }).filter(function (n) { return SAIDAS.indexOf(n) < 0; });
        // checa quais abas têm conteúdo
        var used = names.map(function (n) { var r = ctx.workbook.worksheets.getItem(n).getUsedRangeOrNullObject(true); r.load("address"); return r; });
        return ctx.sync().then(function () {
          state.sheets = names.filter(function (n, i) { return !used[i].isNullObject; });
          var sel = {};
          state.sheets.forEach(function (n) { sel[n] = state.selected.hasOwnProperty(n) ? state.selected[n] : true; });
          state.selected = sel;
          renderSheets();
        });
      });
    }).catch(erro);
  }

  function renderSheets() {
    var box = $("sheet-list"); box.innerHTML = "";
    if (!state.sheets.length) {
      box.appendChild(el("div", "vazio", state.inExcel ? "Nenhuma aba com dados. Crie as planilhas de exemplo abaixo." : "Abra este painel dentro do Excel para listar as abas."));
    }
    state.sheets.forEach(function (n) {
      var b = el("button", "chip-aba" + (state.selected[n] ? " sel" : ""));
      b.setAttribute("aria-pressed", state.selected[n] ? "true" : "false");
      var m = el("span", "marca", state.selected[n] ? "✓" : ""); b.appendChild(m); b.appendChild(el("span", null, n));
      b.addEventListener("click", function () { state.selected[n] = !state.selected[n]; renderSheets(); });
      box.appendChild(b);
    });
    $("btn-samples").classList.toggle("escondido", state.sheets.length >= 3 && state.sheets.some(function (n) { return /^Fornecedor_/.test(n); }));
  }

  // ---------- Planilhas de exemplo ----------
  function criarExemplos() {
    var btn = $("btn-samples"); ocupado(btn, true, "Criando…"); semAviso();
    Excel.run(function (ctx) {
      var ws = ctx.workbook.worksheets; ws.load("items/name");
      return ctx.sync().then(function () {
        var existentes = ws.items.map(function (w) { return w.name; });
        Exemplos.SAMPLES.forEach(function (s) { if (existentes.indexOf(s.nome) >= 0) ws.getItem(s.nome).delete(); });
        return ctx.sync();
      }).then(function () {
        var first = null;
        Exemplos.SAMPLES.forEach(function (s) {
          var sh = ws.add(s.nome); if (!first) first = sh;
          var m = Exemplos.toMatrix(s);
          var rng = sh.getRangeByIndexes(0, 0, m.values.length, m.values[0].length);
          rng.numberFormat = m.formats;
          rng.values = m.values;
          m.cells.forEach(function (c) { if (c.b) sh.getCell(c.r, c.c).format.font.bold = true; });
          sh.getRange("A1").format.font.size = 14;
          Object.keys(s.larguras).forEach(function (col) { sh.getRange(col + ":" + col).format.columnWidth = s.larguras[col] * 6.5; });
        });
        first.activate();
        return ctx.sync();
      });
    }).then(function () {
      Exemplos.SAMPLES.forEach(function (s) { state.selected[s.nome] = true; });
      return refreshSheets();
    }).then(function () { aviso("Pronto: 3 faturas de fornecedores com layouts diferentes.", "sucesso"); })
      .catch(erro).then(function () { ocupado(btn, false); });
  }

  // ---------- Padronização ----------
  function padronizar() {
    var nomes = state.sheets.filter(function (n) { return state.selected[n]; });
    if (!nomes.length) { aviso("Selecione pelo menos uma aba de entrada.", "erro"); return; }
    var fields = state.fields.filter(function (f) { return f.campo && f.campo.trim(); });
    if (!fields.length) { aviso("O mapa de campos está vazio.", "erro"); return; }
    var btn = $("btn-run"); ocupado(btn, true, "Padronizando…"); semAviso();

    Excel.run(function (ctx) {
      var wb = ctx.workbook;
      var ranges = nomes.map(function (n) {
        var r = wb.worksheets.getItem(n).getUsedRange(true);
        r.load("values,numberFormat,rowIndex,columnIndex"); return r;
      });
      return ctx.sync().then(function () {
        var results = ranges.map(function (r, i) {
          return { aba: nomes[i], campos: P.extract(r.values, fields, { formats: r.numberFormat, rowOffset: r.rowIndex, colOffset: r.columnIndex }) };
        });
        // recria as abas de saída
        var antigas = SAIDAS.map(function (n) { var s = wb.worksheets.getItemOrNullObject(n); s.load("isNullObject"); return s; });
        return ctx.sync().then(function () {
          antigas.forEach(function (s) { if (!s.isNullObject) s.delete(); });
          return ctx.sync();
        }).then(function () { return escreverSaida(ctx, fields, results); });
      });
    }).then(function (resumo) {
      mostrarResultado(resumo);
      aviso("Tabela padronizada criada na aba “" + OUT + "”.", "sucesso");
    }).catch(erro).then(function () { ocupado(btn, false); });
  }

  function escreverSaida(ctx, fields, results) {
    var wb = ctx.workbook;
    var out = wb.worksheets.add(OUT), log = wb.worksheets.add(LOG);
    var head = ["Aba de origem"].concat(fields.map(function (f) { return f.campo; })).concat(["Itens a conferir"]);
    var nC = head.length, nR = results.length;
    var resumo = { ok: 0, rev: 0, miss: 0, issues: [] };

    var vals = [head], fmts = [head.map(function () { return "@"; })];
    results.forEach(function (res) {
      var row = [res.aba], fr = ["@"], pend = 0;
      res.campos.forEach(function (c) {
        if (c.status === "nao_encontrado") { row.push(""); fr.push("General"); resumo.miss++; pend++; resumo.issues.push({ tipo: "falta", aba: res.aba, campo: c.campo }); }
        else {
          row.push(c.value); fr.push(c.format && c.format !== "General" ? c.format : (typeof c.value === "string" ? "@" : "General"));
          if (c.status === "revisar") { resumo.rev++; pend++; resumo.issues.push({ tipo: "revisar", aba: res.aba, campo: c.campo, celula: c.celulaRotulo, rotulo: c.rotulo, valor: c.value }); }
          else resumo.ok++;
        }
      });
      row.push(pend); fr.push("0");
      vals.push(row); fmts.push(fr);
    });
    var rng = out.getRangeByIndexes(0, 0, nR + 1, nC);
    rng.numberFormat = fmts; rng.values = vals;
    var h = out.getRangeByIndexes(0, 0, 1, nC);
    h.format.fill.color = "#217346"; h.format.font.color = "#FFFFFF"; h.format.font.bold = true; h.format.wrapText = true;
    h.format.rowHeight = 34; h.format.verticalAlignment = "Center";
    out.getRangeByIndexes(1, 0, nR, 1).format.font.bold = true;
    results.forEach(function (res, i) {
      res.campos.forEach(function (c, j) {
        var cell = out.getCell(i + 1, j + 1);
        if (c.status === "nao_encontrado") { cell.format.fill.color = "#FFF2CC"; cell.values = [["(não encontrado)"]]; cell.format.font.color = "#9C6500"; cell.format.font.italic = true; }
        else if (c.status === "revisar") { cell.format.fill.color = "#FDE9D9"; cell.format.font.color = "#C55A11"; }
      });
    });
    var borda = rng.format.borders;
    ["InsideHorizontal", "InsideVertical", "EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight"].forEach(function (b) { borda.getItem(b).color = "#D0D7DE"; });
    // legenda
    var leg = out.getRangeByIndexes(nR + 2, 0, 3, 2);
    leg.values = [["Legenda", ""], ["", "Conferir: rótulo encontrado por semelhança (erro de digitação ou variação)"], ["", "Não encontrado: nenhum rótulo correspondente na aba de origem"]];
    out.getCell(nR + 2, 0).format.font.bold = true;
    out.getCell(nR + 3, 0).format.fill.color = "#FDE9D9";
    out.getCell(nR + 4, 0).format.fill.color = "#FFF2CC";
    out.freezePanes.freezeRows(1);
    out.getRangeByIndexes(0, 0, nR + 1, nC).format.columnWidth = 110;
    out.getRangeByIndexes(0, 0, 1, 1).format.columnWidth = 150;

    // log
    var lh = ["Aba", "Campo", "Status", "Rótulo encontrado", "Célula do rótulo", "Célula do valor", "Método", "Confiança", "Valor"];
    var lv = [lh];
    results.forEach(function (res) {
      res.campos.forEach(function (c) {
        var st = c.status === "ok" ? "OK" : c.status === "revisar" ? "Conferir" : "Não encontrado";
        lv.push([res.aba, c.campo, st, c.rotulo || "", c.celulaRotulo || "", c.celulaValor || "", c.metodo || "", c.score ? Math.round(c.score * 100) + "%" : "", c.value === null || c.value === undefined ? "" : String(c.value)]);
      });
    });
    var lr = log.getRangeByIndexes(0, 0, lv.length, lh.length);
    lr.numberFormat = lv.map(function (r) { return r.map(function () { return "@"; }); });
    lr.values = lv;
    var lhr = log.getRangeByIndexes(0, 0, 1, lh.length);
    lhr.format.fill.color = "#1F4E79"; lhr.format.font.color = "#FFFFFF"; lhr.format.font.bold = true;
    lv.forEach(function (r, i) {
      if (i === 0) return;
      if (r[2] === "Conferir") log.getRangeByIndexes(i, 0, 1, lh.length).format.fill.color = "#FDE9D9";
      if (r[2] === "Não encontrado") log.getRangeByIndexes(i, 0, 1, lh.length).format.fill.color = "#FFF2CC";
    });
    log.freezePanes.freezeRows(1);
    lr.format.autofitColumns();

    out.activate();
    out.getRange("A1").select();
    return ctx.sync().then(function () { return resumo; });
  }

  function mostrarResultado(r) {
    $("results").classList.remove("escondido");
    $("n-ok").textContent = r.ok; $("n-rev").textContent = r.rev; $("n-miss").textContent = r.miss;
    var ul = $("issues"); ul.innerHTML = "";
    if (!r.issues.length) { var li0 = el("li"); li0.appendChild(el("div", "tudo-ok", "Todos os campos foram encontrados com segurança.")); ul.appendChild(li0); }
    r.issues.forEach(function (it) {
      var li = el("li"), b = el("button");
      b.appendChild(el("span", "tag " + it.tipo, it.tipo === "falta" ? "Não achado" : "Conferir"));
      var t = el("span"); t.appendChild(document.createTextNode(it.campo));
      t.appendChild(el("small", null, it.tipo === "falta" ? it.aba : it.aba + " · " + it.celula + " · rótulo “" + it.rotulo + "” → " + it.valor));
      b.appendChild(t);
      b.addEventListener("click", function () { irPara(it.aba, it.celula); });
      li.appendChild(b); ul.appendChild(li);
    });
    $("results").scrollIntoView({ behavior: "smooth", block: "start" });
  }

  function irPara(aba, celula) {
    Excel.run(function (ctx) {
      var s = ctx.workbook.worksheets.getItem(aba); s.activate();
      s.getRange(celula || "A1").select();
      return ctx.sync();
    }).catch(erro);
  }

  // ---------- Inicialização ----------
  function trocarAba(qual) {
    var run = qual === "run";
    $("tab-run").classList.toggle("ativa", run); $("tab-map").classList.toggle("ativa", !run);
    $("tab-run").setAttribute("aria-selected", run); $("tab-map").setAttribute("aria-selected", !run);
    $("pane-run").classList.toggle("escondido", !run); $("pane-map").classList.toggle("escondido", run);
    if (!run) renderFields();
  }

  function iniciar(info) {
    state.inExcel = !!(info && info.host === Office.HostType.Excel);
    $("tab-run").addEventListener("click", function () { trocarAba("run"); });
    $("tab-map").addEventListener("click", function () { trocarAba("map"); });
    $("btn-refresh").addEventListener("click", refreshSheets);
    $("btn-samples").addEventListener("click", criarExemplos);
    $("btn-run").addEventListener("click", padronizar);
    $("btn-goto-out").addEventListener("click", function () { irPara(OUT, "A1"); });
    $("btn-add").addEventListener("click", function () {
      state.fields.push({ campo: "Novo campo", sinonimos: "", direcao: "auto" }); saveFields(); renderFields();
      window.scrollTo(0, document.body.scrollHeight);
    });
    $("btn-reset").addEventListener("click", function () {
      state.fields = JSON.parse(JSON.stringify(P.DEFAULT_FIELDS)); saveFields(); renderFields(); aviso("Mapa de campos restaurado.", "sucesso");
    });
    if (!state.inExcel) {
      aviso("Este painel funciona dentro do Excel. Carregue o manifesto em Suplementos > Meus suplementos.");
      $("btn-run").disabled = true; $("btn-samples").disabled = true;
    }
    refreshSheets();
  }

  if (typeof Office !== "undefined" && Office.onReady) Office.onReady(iniciar);
  else document.addEventListener("DOMContentLoaded", function () { iniciar(null); });
})();
