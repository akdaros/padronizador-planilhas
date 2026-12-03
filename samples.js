/* Três "faturas comerciais" fictícias, cada fornecedor com um layout diferente.
   Formato: { nome, celulas: [[endereço, valor, formato?, negrito?]] } */
(function (root) {
  "use strict";
  function serial(y, m, d) { return (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000; }
  var DATA = "dd/mm/yyyy", NUM2 = "#,##0.00", NUM1 = "#,##0.0", INT = "#,##0";
  var IMPORTADOR = "Comercial Atlântico Importação Ltda.";

  var SAMPLES = [
    { // Layout 1: inglês, rótulo à esquerda e valor à direita, com tabela de itens no meio
      nome: "Fornecedor_A_China",
      larguras: { A: 22, B: 38, C: 12, D: 20, E: 18 },
      celulas: [
        ["A1", "COMMERCIAL INVOICE", null, true],
        ["A3", "Shipper:", null, true], ["B3", "Shenzhen Brightway Electronics Co., Ltd."],
        ["A4", "Consignee:", null, true], ["B4", IMPORTADOR],
        ["A5", "Invoice No.", null, true], ["B5", "SBE-2026-0457"],
        ["A6", "Date", null, true], ["B6", serial(2026, 11, 14), DATA],
        ["A8", "Port of Loading", null, true], ["B8", "Shenzhen, CN"],
        ["D8", "Port of Discharge", null, true], ["E8", "Santos, BR"],
        ["A9", "Incoterms", null, true], ["B9", "FOB"],
        ["D9", "Country of Origin", null, true], ["E9", "China"],
        ["A10", "Currency", null, true], ["B10", "USD"],
        ["A12", "Item", null, true], ["B12", "Description", null, true], ["C12", "Qty", null, true], ["D12", "Unit Price", null, true], ["E12", "Subtotal", null, true],
        ["A13", 1], ["B13", "Wi-Fi router AX3000"], ["C13", 1200, INT], ["D13", 28.5, NUM2], ["E13", 34200, NUM2],
        ["A14", 2], ["B14", "Mesh access point"], ["C14", 600, INT], ["D14", 24.25, NUM2], ["E14", 14550, NUM2],
        ["D16", "Total Amount", null, true], ["E16", 48750, NUM2],
        ["A18", "Gross Weight (kg)", null, true], ["B18", 2340.5, NUM1],
        ["A19", "Net Weight (kg)", null, true], ["B19", 2105, NUM1],
        ["A20", "Packages", null, true], ["B20", "156 cartons"],
        ["A21", "HS Code", null, true], ["B21", "8517.62.77"]
      ]
    },
    { // Layout 2: português, formulário em grade com rótulo em cima e valor embaixo
      nome: "Fornecedor_B_Portugal",
      larguras: { A: 30, B: 4, C: 34, D: 4, E: 22, F: 4, G: 22 },
      celulas: [
        ["A1", "FATURA COMERCIAL", null, true],
        ["A3", "Exportador", null, true], ["C3", "Importador", null, true], ["E3", "Nº da Fatura", null, true], ["G3", "Data de Emissão", null, true],
        ["A4", "Cortiça Lusitana S.A."], ["C4", IMPORTADOR], ["E4", "PT-88213"], ["G4", serial(2026, 11, 20), DATA],
        ["A6", "Condição de Venda", null, true], ["C6", "Origem", null, true], ["E6", "Porto de Embarque", null, true], ["G6", "Porto de Destino", null, true],
        ["A7", "CIF"], ["C7", "Portugal"], ["E7", "Leixões, PT"], ["G7", "Santos, BR"],
        ["A9", "Moeda", null, true], ["C9", "Valor Total", null, true], ["E9", "Peso Bruto (kg)", null, true], ["G9", "Peso Líquido (kg)", null, true],
        ["A10", "EUR"], ["C10", 31200, NUM2], ["E10", 8400, NUM1], ["G10", 7950, NUM1],
        ["A12", "NCM", null, true], ["C12", "Quantidade de Volumes", null, true],
        ["A13", "4504.10.00"], ["C13", 42, INT]
      ]
    },
    { // Layout 3: espanhol, rótulo e valor na mesma célula ("Rótulo: valor"), colunas puladas e erros de digitação
      nome: "Fornecedor_C_Mexico",
      larguras: { A: 46, B: 4, C: 26 },
      celulas: [
        ["A1", "FACTURA COMERCIAL", null, true],
        ["A3", "Vendedor: Agroindustrias del Bajío S.A. de C.V."],
        ["A4", "Comprador: " + IMPORTADOR],
        ["A6", "Factura N°", null, true], ["C6", "MX-F-10392"],
        ["A7", "Fecha", null, true], ["C7", serial(2026, 11, 25), DATA],
        ["A8", "Incotems", null, true], ["C8", "DAP"],
        ["A9", "Pais de orijen", null, true], ["C9", "México"],
        ["A10", "Puerto de embarque: Manzanillo, MX"],
        ["A11", "Puerto de destino: Paranaguá, BR"],
        ["A13", "Moneda", null, true], ["C13", "USD"],
        ["A14", "Importe total", null, true], ["C14", 22870.4, NUM2],
        ["A15", "Peso bruto", null, true], ["C15", 18500, NUM1],
        ["A16", "Peso neto", null, true], ["C16", 18000, NUM1],
        ["A17", "Bultos", null, true], ["C17", "720 sacos"]
      ]
    }
  ];

  /* Converte a lista de células numa matriz (para testes e para escrever no Excel). */
  function toMatrix(sample) {
    var maxR = 0, maxC = 0, parsed = sample.celulas.map(function (x) {
      var m = /^([A-Z]+)(\d+)$/.exec(x[0]), c = 0;
      for (var i = 0; i < m[1].length; i++) c = c * 26 + (m[1].charCodeAt(i) - 64);
      var r = +m[2] - 1; c = c - 1;
      if (r > maxR) maxR = r; if (c > maxC) maxC = c;
      return { r: r, c: c, v: x[1], f: x[2] || null, b: !!x[3] };
    });
    var values = [], formats = [];
    for (var r = 0; r <= maxR; r++) {
      values.push([]); formats.push([]);
      for (var c = 0; c <= maxC; c++) { values[r].push(""); formats[r].push("General"); }
    }
    parsed.forEach(function (p) { values[p.r][p.c] = p.v; if (p.f) formats[p.r][p.c] = p.f; });
    return { values: values, formats: formats, cells: parsed };
  }

  var api = { SAMPLES: SAMPLES, toMatrix: toMatrix };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.Exemplos = api;
})(typeof self !== "undefined" ? self : this);
