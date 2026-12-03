/* global Office, Excel, Padronizador, Exemplos, Mapas */
(function () {
  "use strict";
  var OUT = "Padronizado", LOG = "Log_Padronizacao";
  var SAIDAS = [OUT, LOG];
  var P = Padronizador;
  var state = { mapa: JSON.parse(JSON.stringify(Mapas.PRESETS[0])), fields: null, selected: {}, sheets: [], inExcel: false };
  state.fields = state.mapa.campos;

  function $(id) { return document.getElementById(id); }
  function el(tag, cls, text) { var e = document.createElement(tag); if (cls) e.className = cls; if (text !== undefined) e.textContent = text; return e; }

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
        var names = ws.items.map(function (w) { return w.name; }).filter(function (n) { return SAIDAS.indexOf(n) < 0 && n.indexOf("Mapa - ") !== 0; });
        // checa quais abas têm conteúdo
        var used = names.map(function (n) { var r = ctx.workbook.worksheets.getItem(n).getUsedRangeOrNullObject(true); r.load("address"); return r; });
        return ctx.sync().then(function () {
          state.sheets = names.filter(function (n, i) { return !used[i].isNullObject; });
          var sel = {};
          state.sheets.forEach(function (n) { sel[n] = state.selected.hasOwnProperty(n) ? state.selected[n] : true; });
          state.selected = sel;
          renderSheets();
          if ($("man-sheet")) preencherAbasManual();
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
    out.getRangeByIndexes(1, 0, nR, nC).format.autofitColumns();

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

  // ---------- Seleção manual (modo guiado) ----------
  var man = { sheet: null, atual: 0, entradas: {}, ativo: false, ultima: null };
  var ROTULO_ORIGEM = { celula: "célula", manual: "digitado", auto: "sugerido" };

  function camposValidos() { return state.fields.filter(function (f) { return f.campo && f.campo.trim(); }); }

  function preencherAbasManual() {
    var sel = $("man-sheet"), atual = man.sheet;
    sel.innerHTML = "";
    state.sheets.forEach(function (n) { var o = el("option", null, n); o.value = n; sel.appendChild(o); });
    if (atual && state.sheets.indexOf(atual) >= 0) sel.value = atual;
    man.sheet = sel.value || null;
  }

  function formatarValor(v) {
    if (v === null || v === undefined || v === "") return "";
    return String(v);
  }

  function proximoVazio(depois) {
    var fs = camposValidos();
    for (var k = 1; k <= fs.length; k++) {
      var i = (depois + k) % fs.length;
      if (!man.entradas[i]) return i;
    }
    return Math.min(depois + 1, fs.length - 1);
  }

  function renderManual() {
    var box = $("man-list"); box.innerHTML = "";
    camposValidos().forEach(function (f, i) {
      var e = man.entradas[i], item = el("div", "man-item" + (i === man.atual ? " atual" : ""));
      var cab = el("button", "man-cab");
      var nome = el("span", "nome", f.campo);
      nome.appendChild(el("span", "val", e ? (e.endereco ? e.endereco + " · " : "") + formatarValor(e.valor) : (i === man.atual ? "Toque na célula ou digite abaixo" : "—")));
      cab.appendChild(nome);
      if (e) cab.appendChild(el("span", "tag " + e.origem, ROTULO_ORIGEM[e.origem]));
      cab.addEventListener("click", function () { man.atual = i; man.ultima = null; renderManual(); });
      item.appendChild(cab);
      if (i === man.atual) {
        var ed = el("div", "man-edit");
        var inp = el("input"); inp.placeholder = "Digitar valor"; inp.value = e && e.origem === "manual" ? formatarValor(e.valor) : "";
        var ok = el("button", null, "OK"), lim = el("button", null, "Limpar");
        function confirmar() {
          var v = inp.value.trim();
          if (v) man.entradas[i] = { valor: v, endereco: null, origem: "manual" };
          man.atual = proximoVazio(i); renderManual();
        }
        inp.addEventListener("keydown", function (ev) { if (ev.key === "Enter") confirmar(); });
        ok.addEventListener("click", confirmar);
        lim.addEventListener("click", function () { delete man.entradas[i]; renderManual(); });
        ed.appendChild(inp); ed.appendChild(ok); ed.appendChild(lim);
        item.appendChild(ed);
      }
      box.appendChild(item);
    });
    var at = box.querySelector(".man-item.atual");
    if (at && at.scrollIntoView) at.scrollIntoView({ behavior: "smooth", block: "center" });
  }

  function aoSelecionar() {
    if (!man.ativo || !$("man-capture").checked) return;
    Excel.run(function (ctx) {
      var r = ctx.workbook.getSelectedRange();
      r.load("address,values,numberFormat");
      return ctx.sync().then(function () {
        var partes = r.address.split("!"), aba = partes[0].replace(/^'|'$/g, "").replace(/''/g, "'");
        if (SAIDAS.indexOf(aba) >= 0) return;
        var celula = partes[1].split(":")[0].replace(/\$/g, "");
        var chave = aba + "!" + celula;
        if (chave === man.ultima) return; // o Excel pode disparar o evento mais de uma vez para o mesmo toque
        man.ultima = chave;
        var v = r.values[0][0];
        if (v === "" || v === null) { aviso("A célula " + celula + " está vazia. Toque na célula que tem o valor.", "erro"); return; }
        semAviso();
        var fs = camposValidos(); if (!fs.length) return;
        man.entradas[man.atual] = { valor: v, formato: r.numberFormat[0][0], endereco: (aba !== man.sheet ? aba + "!" : "") + celula, origem: "celula" };
        man.atual = proximoVazio(man.atual);
        renderManual();
      });
    }).catch(erro);
  }

  function sugerirManual() {
    if (!man.sheet) { aviso("Nenhuma aba com dados.", "erro"); return; }
    var btn = $("man-auto"); ocupado(btn, true, "Procurando…");
    var fs = camposValidos();
    Excel.run(function (ctx) {
      var r = ctx.workbook.worksheets.getItem(man.sheet).getUsedRange(true);
      r.load("values,numberFormat,rowIndex,columnIndex");
      return ctx.sync().then(function () {
        var res = P.extract(r.values, fs, { formats: r.numberFormat, rowOffset: r.rowIndex, colOffset: r.columnIndex });
        var n = 0;
        res.forEach(function (c, i) {
          if (c.status !== "nao_encontrado" && !(man.entradas[i] && man.entradas[i].origem !== "auto")) {
            man.entradas[i] = { valor: c.value, formato: c.format, endereco: c.celulaValor, origem: "auto" }; n++;
          }
        });
        man.atual = proximoVazio(-1);
        renderManual();
        aviso(n + " de " + fs.length + " campos sugeridos. Confira e complete os que faltam tocando nas células.", "sucesso");
      });
    }).catch(erro).then(function () { ocupado(btn, false); });
  }

  function gravarManual() {
    var fs = camposValidos();
    if (!man.sheet) { aviso("Escolha a aba de origem.", "erro"); return; }
    if (!Object.keys(man.entradas).length) { aviso("Nenhum campo preenchido ainda.", "erro"); return; }
    var btn = $("man-save"); ocupado(btn, true, "Gravando…");
    Excel.run(function (ctx) {
      var wb = ctx.workbook, out = wb.worksheets.getItemOrNullObject(OUT);
      out.load("isNullObject");
      return ctx.sync().then(function () {
        if (out.isNullObject) {
          out = wb.worksheets.add(OUT);
          var head = ["Aba de origem"].concat(fs.map(function (f) { return f.campo; })).concat(["Itens a conferir"]);
          var h = out.getRangeByIndexes(0, 0, 1, head.length);
          h.values = [head];
          h.format.fill.color = "#217346"; h.format.font.color = "#FFFFFF"; h.format.font.bold = true; h.format.wrapText = true;
          out.freezePanes.freezeRows(1);
        }
        var usada = out.getUsedRange(true); usada.load("values");
        return ctx.sync().then(function () {
          var vals = usada.values, head = vals[0];
          var linha = -1, legenda = -1;
          for (var r = 1; r < vals.length; r++) {
            if (vals[r][0] === man.sheet) linha = r;
            if (vals[r][0] === "Legenda" && legenda < 0) legenda = r;
          }
          if (linha < 0) {
            if (legenda >= 0) {
              linha = legenda - 1;
              out.getRangeByIndexes(linha, 0, 1, head.length).insert("Down");
            } else linha = vals.length;
          }
          var faltando = 0;
          out.getCell(linha, 0).values = [[man.sheet]];
          out.getCell(linha, 0).format.font.bold = true;
          fs.forEach(function (f, i) {
            var col = head.indexOf(f.campo); if (col < 0) return;
            var cell = out.getCell(linha, col), e = man.entradas[i];
            if (!e) {
              faltando++;
              cell.values = [["(não encontrado)"]]; cell.format.fill.color = "#FFF2CC"; cell.format.font.color = "#9C6500"; cell.format.font.italic = true;
              return;
            }
            cell.numberFormat = [[e.formato && e.formato !== "General" ? e.formato : (typeof e.valor === "string" ? "@" : "General")]];
            cell.values = [[e.valor]];
            cell.format.font.italic = false; cell.format.font.color = "#1B1B1B";
            cell.format.fill.color = e.origem === "auto" ? "#FFFFFF" : "#DDEBF7";
          });
          var colConf = head.indexOf("Itens a conferir");
          if (colConf >= 0) out.getCell(linha, colConf).values = [[faltando]];
          out.activate(); out.getCell(linha, 0).select();
          return ctx.sync();
        });
      });
    }).then(function () {
      aviso("Linha de “" + man.sheet + "” gravada na aba Padronizado. Células em azul vieram da seleção manual.", "sucesso");
    }).catch(erro).then(function () { ocupado(btn, false); });
  }

  // ---------- Mapa do arquivo (fica salvo dentro da pasta de trabalho) ----------
  var LIB = "padronizador.biblioteca.v1", PESSOA = "padronizador.pessoa.v1", DOCKEY = "padronizador.mapa";
  function clone(o) { return JSON.parse(JSON.stringify(o)); }
  function mapaPadrao() { return clone(Mapas.PRESETS[0]); }
  function carregarMapaDoc() {
    try { var m = Office.context.document.settings.get(DOCKEY); if (m && Array.isArray(m.campos)) return m; } catch (e) { /* fora do Excel */ }
    return null;
  }
  var timerSalvar = null;
  function saveFields() {
    if (!state.inExcel) return;
    clearTimeout(timerSalvar);
    timerSalvar = setTimeout(function () {
      try {
        Office.context.document.settings.set(DOCKEY, clone(state.mapa));
        Office.context.document.settings.saveAsync(function (r) { if (r.status !== "succeeded") console.warn(r.error); });
      } catch (e) { console.error(e); }
    }, 400);
  }
  function definirMapa(m) {
    state.mapa = clone(m); state.fields = state.mapa.campos;
    man.entradas = {}; man.atual = 0;
    saveFields(); renderMapaInfo(); renderFields(); renderDestino();
  }
  function biblioteca() { try { var b = JSON.parse(localStorage.getItem(LIB)); return Array.isArray(b) ? b : []; } catch (e) { return []; } }
  function salvarBiblioteca(b) { try { localStorage.setItem(LIB, JSON.stringify(b)); } catch (e) { /* ignora */ } }

  function renderMapaInfo() {
    $("mapa-nome").value = state.mapa.nome || "";
    $("mapa-destino").value = state.mapa.destino || "";
    var sel = $("mapa-trocar"); sel.innerHTML = "";
    var o0 = el("option", null, "— escolher outro mapa —"); o0.value = ""; sel.appendChild(o0);
    var g1 = document.createElement("optgroup"); g1.label = "Mapas prontos";
    Mapas.PRESETS.forEach(function (m) { var o = el("option", null, m.nome); o.value = m.id; g1.appendChild(o); });
    sel.appendChild(g1);
    if (state.mapasArquivo && state.mapasArquivo.length) {
      var g3 = document.createElement("optgroup"); g3.label = "Mapas deste arquivo (abas)";
      state.mapasArquivo.forEach(function (m) { var o = el("option", null, m.nome); o.value = m.id; g3.appendChild(o); });
      sel.appendChild(g3);
    }
    var lib = biblioteca();
    if (lib.length) {
      var g2 = document.createElement("optgroup"); g2.label = "Meus mapas";
      lib.forEach(function (m) { var o = el("option", null, m.nome); o.value = m.id; g2.appendChild(o); });
      sel.appendChild(g2);
    }
    $("mapa-excluir").classList.toggle("escondido", !lib.some(function (m) { return m.id === state.mapa.id; }));
  }

  function trocarMapa() {
    var id = $("mapa-trocar").value; if (!id) return;
    var m = Mapas.PRESETS.concat(state.mapasArquivo || [], biblioteca()).filter(function (x) { return x.id === id; })[0];
    if (!m) return;
    definirMapa(m);
    aviso("Este arquivo agora usa o mapa “" + m.nome + "”.", "sucesso");
  }

  function salvarNaBiblioteca() {
    var lib = biblioteca(), m = clone(state.mapa);
    if (!m.nome || !m.nome.trim()) { aviso("Dê um nome ao mapa antes de salvar.", "erro"); return; }
    var i = -1;
    lib.forEach(function (x, k) { if (x.id === m.id) i = k; });
    if (i < 0) { m.id = "meu-" + Date.now(); lib.push(m); } else lib[i] = m;
    salvarBiblioteca(lib);
    state.mapa.id = m.id; saveFields(); renderMapaInfo();
    aviso("Mapa “" + m.nome + "” salvo em Meus mapas (neste navegador).", "sucesso");
  }

  function novoMapa() {
    definirMapa({ id: "novo-" + Date.now(), nome: "Novo mapa", destino: "", campos: [{ campo: "Novo campo", sinonimos: "", direcao: "auto" }] });
    aviso("Mapa novo criado. Renomeie, adicione os campos e salve em Meus mapas.", "sucesso");
  }

  function excluirDaBiblioteca() {
    var lib = biblioteca().filter(function (x) { return x.id !== state.mapa.id; });
    salvarBiblioteca(lib); renderMapaInfo();
    aviso("Mapa removido de Meus mapas. Este arquivo continua com uma cópia dele.", "sucesso");
  }

  // ----- Entrada/saída de arquivos (.json) -----
  function nomeArquivo(s) { return String(s || "mapa").normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/[^A-Za-z0-9]+/g, "_").replace(/^_|_$/g, ""); }
  function baixar(nome, texto) {
    try {
      var a = document.createElement("a");
      a.href = URL.createObjectURL(new Blob([texto], { type: "application/json" }));
      a.download = nome; document.body.appendChild(a); a.click();
      setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 2000);
    } catch (e) { console.warn(e); }
  }
  function copiar(ta) {
    ta.select();
    try { if (navigator.clipboard) navigator.clipboard.writeText(ta.value).catch(function () { document.execCommand("copy"); }); else document.execCommand("copy"); } catch (e) { /* ignora */ }
  }
  /* Painel genérico de entrada/saída: modo "saida" (mostra texto + baixar/copiar) ou "entrada" (colar ou escolher arquivo) */
  function abrirIO(pref, modo, texto, aoImportar, nomeDownload) {
    var box = $(pref + "-io"), ta = $(pref + "-json"), a1 = $(pref + "-acao1"), a2 = $(pref + "-acao2"), fi = $(pref + "-file");
    box.classList.remove("escondido");
    a1.onclick = a2.onclick = fi.onchange = null;
    if (modo === "saida") {
      ta.value = texto; ta.readOnly = true;
      a1.textContent = "Baixar arquivo .json"; a2.textContent = "Copiar texto";
      a1.onclick = function () { baixar(nomeDownload, texto); aviso("Se o download não começar, use “Copiar texto” e salve num arquivo .json.", ""); };
      a2.onclick = function () { copiar(ta); aviso("Texto copiado.", "sucesso"); };
      baixar(nomeDownload, texto);
    } else {
      ta.value = ""; ta.readOnly = false; ta.placeholder = "Cole aqui o conteúdo do arquivo .json";
      a1.textContent = "Importar texto colado"; a2.textContent = "Escolher arquivo(s)";
      a1.onclick = function () { aoImportar([ta.value]); };
      a2.onclick = function () { fi.value = ""; fi.click(); };
      fi.onchange = function () {
        var files = Array.prototype.slice.call(fi.files || []);
        Promise.all(files.map(function (f) { return f.text(); })).then(aoImportar).catch(erro);
      };
    }
    box.scrollIntoView({ behavior: "smooth", block: "nearest" });
  }
  function lerJSONs(textos) {
    var out = [];
    textos.forEach(function (t) {
      if (!t || !t.trim()) return;
      var v = JSON.parse(t);
      (Array.isArray(v) ? v : [v]).forEach(function (x) { out.push(x); });
    });
    return out;
  }

  function exportarMapa() {
    var pacote = { tipo: "padronizador-mapa", versao: 1, mapa: clone(state.mapa) };
    abrirIO("mapa", "saida", JSON.stringify(pacote, null, 2), null, "mapa_" + nomeArquivo(state.mapa.nome) + ".json");
  }
  function importarMapa() {
    abrirIO("mapa", "entrada", "", function (textos) {
      try {
        var itens = lerJSONs(textos); if (!itens.length) { aviso("Nada para importar.", "erro"); return; }
        var lib = biblioteca(), ultimo = null;
        itens.forEach(function (x) {
          var m = x.mapa || x;
          if (!m || !Array.isArray(m.campos)) throw new Error("o arquivo não é um mapa do Padronizador");
          m = clone(m); m.id = "meu-" + Date.now() + "-" + lib.length; lib.push(m); ultimo = m;
        });
        salvarBiblioteca(lib); definirMapa(ultimo);
        $("mapa-io").classList.add("escondido");
        aviso(itens.length > 1 ? itens.length + " mapas importados. Este arquivo usa “" + ultimo.nome + "”." : "Mapa “" + ultimo.nome + "” importado e aplicado a este arquivo.", "sucesso");
      } catch (e) { aviso("Não consegui importar: " + e.message, "erro"); }
    });
  }

  // ---------- Compartilhar resultado (pacote sem login) ----------
  function renderDestino() {
    var d = (state.mapa.destino || "").trim();
    $("destino-info").textContent = d ? "Destino do mapa “" + state.mapa.nome + "”: " + d : "O mapa “" + state.mapa.nome + "” ainda não tem arquivo de destino (defina em Mapa de campos).";
    $("res-abrir").classList.toggle("escondido", !/^https?:\/\//i.test(d));
  }

  function lerPadronizado(ctx) {
    var s = ctx.workbook.worksheets.getItemOrNullObject(OUT); s.load("isNullObject");
    return ctx.sync().then(function () {
      if (s.isNullObject) return null;
      var r = s.getUsedRange(true); r.load("values,numberFormat");
      return ctx.sync().then(function () { return { sheet: s, values: r.values, formats: r.numberFormat }; });
    });
  }

  function exportarResultado() {
    var pessoa = $("pessoa").value.trim();
    if (!pessoa) { aviso("Preencha “Seu nome” para a equipe saber de quem são as linhas.", "erro"); $("pessoa").focus(); return; }
    Excel.run(function (ctx) {
      return lerPadronizado(ctx).then(function (p) {
        if (!p) throw new Error("ainda não existe a aba Padronizado. Rode a padronização primeiro.");
        var head = p.values[0], linhas = [], formatos = [];
        for (var r = 1; r < p.values.length; r++) {
          var a = p.values[r][0];
          if (a === "" || a === "Legenda") break;
          linhas.push(p.values[r]); formatos.push(p.formats[r]);
        }
        var pacote = { tipo: "padronizador-resultado", versao: 1, mapa: state.mapa.nome, destino: state.mapa.destino || "", pessoa: pessoa, gerado: new Date().toISOString(), colunas: head, linhas: linhas, formatos: formatos };
        var data = new Date().toISOString().slice(0, 10);
        abrirIO("res", "saida", JSON.stringify(pacote), null, "resultado_" + nomeArquivo(state.mapa.nome) + "_" + nomeArquivo(pessoa) + "_" + data + ".json");
        aviso(linhas.length + " linha(s) exportada(s). Abra o arquivo de destino e use “Importar resultados da equipe”.", "sucesso");
      });
    }).catch(erro);
  }

  function importarResultados() {
    abrirIO("res", "entrada", "", function (textos) {
      var pacotes;
      try { pacotes = lerJSONs(textos).filter(function (x) { return x && x.tipo === "padronizador-resultado"; }); }
      catch (e) { aviso("Não consegui ler: " + e.message, "erro"); return; }
      if (!pacotes.length) { aviso("Nenhum resultado do Padronizador encontrado nesse conteúdo.", "erro"); return; }
      Excel.run(function (ctx) {
        return lerPadronizado(ctx).then(function (p) {
          var wb = ctx.workbook, sheet, head, vals, criada = false;
          if (!p) {
            sheet = wb.worksheets.add(OUT); criada = true;
            head = ["Responsável"].concat(pacotes[0].colunas); vals = [head];
          } else { sheet = p.sheet; vals = p.values; head = vals[0].slice(); }
          if (head.indexOf("Responsável") < 0) head.push("Responsável");
          pacotes.forEach(function (pk) { pk.colunas.forEach(function (c) { if (head.indexOf(c) < 0) head.push(c); }); });
          var iResp = head.indexOf("Responsável"), iAba = head.indexOf("Aba de origem");
          // linhas de dados existentes (para trocar em vez de duplicar)
          var fim = 1; while (fim < vals.length && vals[fim][0] !== "" && vals[fim][0] !== "Legenda") fim++;
          var chaves = {};
          for (var r = 1; r < fim; r++) chaves[(vals[r][iResp] || "") + "|" + (iAba >= 0 ? vals[r][iAba] : r)] = r;
          var proxima = fim, novas = 0, trocadas = 0, temLegenda = fim < vals.length && vals[fim][0] === "Legenda";
          var escrever = [];
          pacotes.forEach(function (pk) {
            var jAba = pk.colunas.indexOf("Aba de origem");
            pk.linhas.forEach(function (lin, k) {
              var row = head.map(function () { return ""; }), fmt = head.map(function () { return "General"; });
              pk.colunas.forEach(function (c, j) { var t = head.indexOf(c); row[t] = lin[j]; fmt[t] = (pk.formatos && pk.formatos[k] && pk.formatos[k][j]) || "General"; });
              row[iResp] = pk.pessoa; fmt[iResp] = "@";
              var chave = pk.pessoa + "|" + (jAba >= 0 ? lin[jAba] : k);
              var alvo = chaves[chave];
              if (alvo === undefined) { alvo = proxima++; chaves[chave] = alvo; novas++; } else trocadas++;
              escrever.push({ r: alvo, row: row, fmt: fmt });
            });
          });
          if (temLegenda && novas) sheet.getRangeByIndexes(fim - 1, 0, novas, head.length).insert("Down");
          var h = sheet.getRangeByIndexes(0, 0, 1, head.length);
          h.values = [head]; h.format.fill.color = "#217346"; h.format.font.color = "#FFFFFF"; h.format.font.bold = true; h.format.wrapText = true;
          escrever.forEach(function (w) {
            var rg = sheet.getRangeByIndexes(w.r, 0, 1, head.length);
            rg.numberFormat = [w.fmt]; rg.values = [w.row];
            w.row.forEach(function (v, c) {
              if (v === "(não encontrado)") { var cel = sheet.getCell(w.r, c); cel.format.fill.color = "#FFF2CC"; cel.format.font.color = "#9C6500"; }
            });
          });
          if (criada) sheet.freezePanes.freezeRows(1);
          sheet.getRangeByIndexes(1, 0, Math.max(proxima - 1, 1), head.length).format.autofitColumns();
          sheet.activate();
          return ctx.sync().then(function () {
            $("res-io").classList.add("escondido");
            var pessoas = pacotes.map(function (x) { return x.pessoa; }).filter(function (v, i, a) { return a.indexOf(v) === i; });
            aviso("Importado de " + pessoas.join(", ") + ": " + novas + " linha(s) nova(s), " + trocadas + " atualizada(s) na aba Padronizado.", "sucesso");
          });
        });
      }).catch(erro);
    });
  }

  var timerAbas = null;
  function agendarRefresh() {
    clearTimeout(timerAbas);
    timerAbas = setTimeout(function () { refreshSheets(); }, 300);
  }

  // ---------- Planilha de mapas (um mapa por aba "Mapa - Nome") ----------
  var MARCA = "Mapa do Padronizador", PREFIXO = "Mapa - ";
  state.mapasArquivo = []; state.planilha = null;
  function carregarXLSX() {
    if (window.XLSX) return Promise.resolve(window.XLSX);
    return new Promise(function (res, rej) {
      var s = document.createElement("script"); s.src = "vendor/xlsx.mini.min.js";
      s.onload = function () { res(window.XLSX); };
      s.onerror = function () { rej(new Error("não consegui carregar o leitor de planilhas")); };
      document.head.appendChild(s);
    });
  }
  function nomeAbaMapa(nome) { return (PREFIXO + String(nome || "sem nome").replace(/[\[\]:*?\/\\]/g, " ")).slice(0, 31).trim(); }
  function mapaParaLinhas(m) {
    var L = [[MARCA, "", ""], ["Nome", m.nome || "", ""], ["Arquivo de destino", m.destino || "", ""], ["", "", ""], ["Campo", "Sinônimos", "Onde está o valor"]];
    m.campos.forEach(function (f) { if (f.campo) L.push([f.campo, f.sinonimos || "", f.direcao || "auto"]); });
    return L;
  }
  function linhasParaMapa(L, origem) {
    if (!L || !L.length || String((L[0] || [])[0]).trim() !== MARCA) return null;
    var m = { id: "plan-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6), nome: String((L[1] || [])[1] || origem || "Mapa"), destino: String((L[2] || [])[1] || ""), campos: [] };
    for (var r = 5; r < L.length; r++) {
      var c = L[r] || []; if (!c[0]) continue;
      var d = String(c[2] || "auto").toLowerCase().replace("à ", "").trim();
      m.campos.push({ campo: String(c[0]), sinonimos: String(c[1] || ""), direcao: ["auto", "direita", "abaixo"].indexOf(d) >= 0 ? d : "auto" });
    }
    return m.campos.length ? m : null;
  }

  /* mapas guardados como abas no próprio arquivo aberto (ex.: quando a planilha de mapas está aberta) */
  function lerMapasDoArquivo() {
    if (!state.inExcel) return Promise.resolve([]);
    return Excel.run(function (ctx) {
      var ws = ctx.workbook.worksheets; ws.load("items/name");
      return ctx.sync().then(function () {
        var abas = ws.items.filter(function (w) { return w.name.indexOf(PREFIXO) === 0; });
        var rgs = abas.map(function (w) { var r = w.getUsedRange(true); r.load("values"); return r; });
        return ctx.sync().then(function () {
          state.mapasArquivo = rgs.map(function (r, i) { var m = linhasParaMapa(r.values, abas[i].name); if (m) m.id = "aba-" + abas[i].name; return m; }).filter(Boolean);
          renderMapaInfo();
          return state.mapasArquivo;
        });
      });
    }).catch(function (e) { console.warn(e); return []; });
  }

  function gravarAbaNesteArquivo() {
    var nome = nomeAbaMapa(state.mapa.nome), L = mapaParaLinhas(state.mapa);
    Excel.run(function (ctx) {
      var antiga = ctx.workbook.worksheets.getItemOrNullObject(nome); antiga.load("isNullObject");
      return ctx.sync().then(function () {
        if (!antiga.isNullObject) antiga.delete();
        var s = ctx.workbook.worksheets.add(nome);
        var rg = s.getRangeByIndexes(0, 0, L.length, 3);
        rg.numberFormat = L.map(function (r) { return r.map(function () { return "@"; }); });
        rg.values = L;
        s.getRange("A1").format.font.bold = true; s.getRange("A1").format.font.size = 14;
        s.getRange("A2:A3").format.font.bold = true;
        var h = s.getRange("A5:C5"); h.format.fill.color = "#217346"; h.format.font.color = "#FFFFFF"; h.format.font.bold = true;
        s.getRange("A:A").format.columnWidth = 140; s.getRange("B:B").format.columnWidth = 380; s.getRange("C:C").format.columnWidth = 120;
        if (L.length > 5) s.getRangeByIndexes(5, 1, L.length - 5, 1).format.wrapText = true;
        return ctx.sync();
      });
    }).then(function () {
      aviso("Mapa gravado na aba “" + nome + "” deste arquivo. Ela pode ser editada direto no Excel.", "sucesso");
      return lerMapasDoArquivo();
    }).catch(erro);
  }

  function renderPlanilha() {
    var box = $("plan-lista"); box.innerHTML = "";
    var p = state.planilha;
    $("plan-info").textContent = p ? "Planilha aberta: " + p.nome + " (" + p.mapas.length + " mapa" + (p.mapas.length === 1 ? "" : "s") + ")" : "";
    if (!p) return;
    if (!p.mapas.length) { box.appendChild(el("div", "vazio", "Nenhuma aba de mapa encontrada nesse arquivo.")); return; }
    p.mapas.forEach(function (m) {
      var b = el("button", "chip-aba");
      b.appendChild(el("span", "marca", "↧"));
      var t = el("span"); t.appendChild(document.createTextNode(m.nome));
      t.appendChild(el("small", "val", " · " + m.campos.length + " campos"));
      b.appendChild(t);
      b.addEventListener("click", function () { definirMapa(m); aviso("Este arquivo agora usa o mapa “" + m.nome + "” da planilha " + p.nome + ".", "sucesso"); });
      box.appendChild(b);
    });
  }

  var acaoArquivo = null;
  function escolherPlanilha(acao) { acaoArquivo = acao; var fi = $("plan-file"); fi.value = ""; fi.click(); }
  function aoEscolherPlanilha() {
    var f = ($("plan-file").files || [])[0]; if (!f) return;
    Promise.all([carregarXLSX(), f.arrayBuffer()]).then(function (r) {
      var X = r[0], wb = X.read(r[1], { type: "array" });
      var mapas = [];
      wb.SheetNames.forEach(function (n) {
        var m = linhasParaMapa(X.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: "", raw: false }), n);
        if (m) mapas.push(m);
      });
      state.planilha = { nome: f.name, wb: wb, mapas: mapas };
      renderPlanilha();
      if (acaoArquivo === "salvar") salvarNaPlanilha();
      else aviso(mapas.length + " mapa(s) encontrado(s) em " + f.name + ". Toque num deles para usar neste arquivo.", "sucesso");
    }).catch(erro);
  }

  function baixarBinario(nome, dados) {
    try {
      var a = document.createElement("a");
      a.href = URL.createObjectURL(new Blob([dados], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
      a.download = nome; document.body.appendChild(a); a.click();
      setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 2000);
    } catch (e) { console.warn(e); }
  }

  function salvarNaPlanilha(nova) {
    if (!state.planilha && !nova) { escolherPlanilha("salvar"); return; }
    carregarXLSX().then(function (X) {
      var p = state.planilha;
      if (nova || !p) { p = state.planilha = { nome: "Mapas_Padronizador.xlsx", wb: X.utils.book_new(), mapas: [] }; }
      var nome = nomeAbaMapa(state.mapa.nome), ws = X.utils.aoa_to_sheet(mapaParaLinhas(state.mapa));
      ws["!cols"] = [{ wch: 22 }, { wch: 60 }, { wch: 18 }];
      if (p.wb.SheetNames.indexOf(nome) >= 0) p.wb.Sheets[nome] = ws; else X.utils.book_append_sheet(p.wb, ws, nome);
      var m = clone(state.mapa);
      p.mapas = p.mapas.filter(function (x) { return x.nome !== m.nome; }).concat([m]);
      baixarBinario(p.nome, X.write(p.wb, { type: "array", bookType: "xlsx" }));
      renderPlanilha();
      aviso("Baixei “" + p.nome + "” com a aba “" + nome + "”. Substitua o arquivo da equipe por ele (no OneDrive ou na pasta compartilhada).", "sucesso");
    }).catch(erro);
  }

  // ---------- Inicialização ----------
  function trocarAba(qual) {
    ["run", "map", "man"].forEach(function (k) {
      $("tab-" + k).classList.toggle("ativa", k === qual); $("tab-" + k).setAttribute("aria-selected", k === qual);
      $("pane-" + k).classList.toggle("escondido", k !== qual);
    });
    man.ativo = qual === "man";
    if (qual === "map") { renderFields(); lerMapasDoArquivo(); }
    if (qual === "man") { refreshSheets().then(function () { preencherAbasManual(); renderManual(); }); }
  }

  function iniciar(info) {
    state.inExcel = !!(info && info.host === Office.HostType.Excel);
    $("tab-run").addEventListener("click", function () { trocarAba("run"); });
    $("tab-map").addEventListener("click", function () { trocarAba("map"); });
    $("tab-man").addEventListener("click", function () { trocarAba("man"); });
    $("man-sheet").addEventListener("change", function () { man.sheet = $("man-sheet").value; man.entradas = {}; man.atual = 0; renderManual(); });
    $("man-auto").addEventListener("click", sugerirManual);
    $("man-save").addEventListener("click", gravarManual);
    $("man-clear").addEventListener("click", function () { man.entradas = {}; man.atual = 0; renderManual(); });
    if (state.inExcel && Office.context && Office.context.document && Office.context.document.addHandlerAsync) {
      Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, aoSelecionar);
    }
    $("btn-refresh").addEventListener("click", refreshSheets);
    $("btn-samples").addEventListener("click", criarExemplos);
    $("btn-run").addEventListener("click", padronizar);
    $("btn-goto-out").addEventListener("click", function () { irPara(OUT, "A1"); });
    $("btn-add").addEventListener("click", function () {
      state.fields.push({ campo: "Novo campo", sinonimos: "", direcao: "auto" }); saveFields(); renderFields();
      window.scrollTo(0, document.body.scrollHeight);
    });
    // mapas
    if (state.inExcel) { var md = carregarMapaDoc(); if (md) { state.mapa = md; state.fields = md.campos; } }
    renderMapaInfo(); renderDestino();
    $("mapa-nome").addEventListener("input", function () { state.mapa.nome = $("mapa-nome").value; saveFields(); renderDestino(); });
    $("mapa-destino").addEventListener("input", function () { state.mapa.destino = $("mapa-destino").value.trim(); saveFields(); renderDestino(); });
    $("mapa-trocar").addEventListener("change", trocarMapa);
    $("mapa-salvar").addEventListener("click", salvarNaBiblioteca);
    $("mapa-novo").addEventListener("click", novoMapa);
    $("mapa-excluir").addEventListener("click", excluirDaBiblioteca);
    $("mapa-exportar").addEventListener("click", exportarMapa);
    $("mapa-importar").addEventListener("click", importarMapa);
    $("plan-carregar").addEventListener("click", function () { escolherPlanilha("listar"); });
    $("plan-file").addEventListener("change", aoEscolherPlanilha);
    $("plan-salvar").addEventListener("click", function () { salvarNaPlanilha(false); });
    $("plan-nova").addEventListener("click", function () { salvarNaPlanilha(true); });
    $("plan-aba").addEventListener("click", gravarAbaNesteArquivo);
    // compartilhar
    try { $("pessoa").value = localStorage.getItem(PESSOA) || ""; } catch (e) { /* ignora */ }
    $("pessoa").addEventListener("input", function () { try { localStorage.setItem(PESSOA, $("pessoa").value.trim()); } catch (e) { /* ignora */ } });
    $("res-exportar").addEventListener("click", exportarResultado);
    $("res-importar").addEventListener("click", importarResultados);
    $("res-abrir").addEventListener("click", function () { window.open(state.mapa.destino, "_blank"); });
    $("man-refresh").addEventListener("click", function () { refreshSheets(); });
    // atualiza a lista de abas sozinho quando abas são criadas, apagadas ou trocadas
    if (state.inExcel) {
      Excel.run(function (ctx) {
        var ws = ctx.workbook.worksheets;
        ws.onAdded.add(agendarRefresh); ws.onDeleted.add(agendarRefresh); ws.onActivated.add(agendarRefresh);
        return ctx.sync();
      }).catch(function (e) { console.warn("eventos de abas indisponíveis", e); });
    }
    if (!state.inExcel) {
      aviso("Este painel funciona dentro do Excel. Carregue o manifesto em Suplementos > Meus suplementos.");
      $("btn-run").disabled = true; $("btn-samples").disabled = true; $("res-exportar").disabled = true; $("res-importar").disabled = true;
    }
    refreshSheets();
  }

  if (typeof Office !== "undefined" && Office.onReady) Office.onReady(iniciar);
  else document.addEventListener("DOMContentLoaded", function () { iniciar(null); });
})();
