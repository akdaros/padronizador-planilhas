/* Mapas prontos. Cada mapa: { id, nome, destino, campos: [{ campo, sinonimos, direcao }] } */
(function (root) {
  "use strict";
  function f(campo, sinonimos, direcao) { return { campo: campo, sinonimos: sinonimos, direcao: direcao || "auto" }; }

  var PRESETS = [
    {
      id: "pre-invoice", nome: "Comex – Commercial Invoice", destino: "",
      campos: (root.Padronizador ? root.Padronizador.DEFAULT_FIELDS : []).map(function (x) { return f(x.campo, x.sinonimos, x.direcao); })
    },
    {
      id: "pre-packing", nome: "Comex – Packing List", destino: "",
      campos: [
        f("Exportador", "exportador, shipper, seller, vendedor, supplier, exporter"),
        f("Importador", "importador, consignee, buyer, comprador, importer"),
        f("Nº Packing List", "packing list no, packing list n, nº packing list, pl no, lista de empaque n"),
        f("Nº Invoice", "invoice no, invoice number, ref invoice, factura n, nº invoice"),
        f("Data", "data, date, fecha, issue date"),
        f("Qtd. volumes", "volumes, packages, total packages, cartons, bultos, qtd volumes"),
        f("Tipo de embalagem", "tipo de embalagem, packing type, type of packing, embalaje, package type"),
        f("Peso bruto (kg)", "peso bruto, gross weight, g w, gw"),
        f("Peso líquido (kg)", "peso liquido, net weight, n w, nw, peso neto"),
        f("Cubagem (m³)", "cubagem, volume m3, measurement, cbm, cubic meters, medidas"),
        f("Marcas", "marcas, marks, shipping marks, marcas y numeros"),
        f("Porto de embarque", "porto de embarque, port of loading, pol, puerto de embarque"),
        f("Porto de destino", "porto de destino, port of discharge, pod, puerto de destino")
      ]
    },
    {
      id: "pre-bl", nome: "Frete – Booking / BL", destino: "",
      campos: [
        f("Nº BL", "bl no, b l no, bill of lading, nº bl, conhecimento de embarque, bl number"),
        f("Nº Booking", "booking no, booking number, booking, reserva"),
        f("Armador", "armador, carrier, shipping line, naviera, liner"),
        f("Navio", "navio, vessel, ship, buque, vessel name"),
        f("Viagem", "viagem, voyage, voy, viaje"),
        f("Shipper", "shipper, embarcador, exportador"),
        f("Consignee", "consignee, consignatario, importador"),
        f("Notify", "notify, notify party, notificar"),
        f("Porto de embarque", "porto de embarque, port of loading, pol"),
        f("Porto de destino", "porto de destino, port of discharge, pod"),
        f("ETD", "etd, data de embarque, departure date, sailing date"),
        f("ETA", "eta, previsao de chegada, arrival date"),
        f("Container", "container, container no, conteiner, cntr no, contenedor")
      ]
    },
    {
      id: "pre-fornecedor", nome: "Cadastro de fornecedor", destino: "",
      campos: [
        f("Razão social", "razao social, company name, empresa, nombre, legal name, supplier name"),
        f("CNPJ / Tax ID", "cnpj, tax id, vat, rfc, nif, tax number"),
        f("País", "pais, country, país"),
        f("Endereço", "endereco, address, direccion"),
        f("Contato", "contato, contact, contact person, contacto"),
        f("E-mail", "e mail, email, correo"),
        f("Telefone", "telefone, phone, tel, telefono"),
        f("Banco", "banco, bank, bank name"),
        f("SWIFT", "swift, swift code, bic"),
        f("IBAN / Conta", "iban, conta, account, account number, cuenta")
      ]
    }
  ];

  var api = { PRESETS: PRESETS };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.Mapas = api;
})(typeof self !== "undefined" ? self : this);
