/*
 * etl.js — leitura e transformação da planilha (equivalente a ler_e_transformar() do app.R)
 * Funciona no navegador (window.FungicidasETL) e no Node (module.exports), para testes.
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.FungicidasETL = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  var CHOICES_DOENCA = [
    "Ferrugem-asiática",
    "Mancha-alvo",
    "DFC",
    "Oídio",
    "Mofo-branco",
    "Podridão de grãos"
  ];
  var CHOICES_CLASSES = ["F", "R", "B", "MB", "E"];
  var ORDEM_EFICACIA = ["E", "MB", "B", "R", "F"];

  var COLUNAS = {
    moa: "MOA",
    ingrediente_ativo: "Ingrediente ativo (%)",
    nome_comercial: "Nome comercial",
    nome: "Nome",
    dose_reg: "Dose Registrada (kg ou L/ha)",
    dose_av: "Dose avaliada (kg ou L/ha)"
  };

  // stringr::str_squish
  function squish(s) {
    return String(s).replace(/\s+/g, " ").trim();
  }

  // valor de célula -> texto (como o readxl faz numa coluna de texto) ou null
  function celulaTexto(v) {
    if (v === null || v === undefined) return null;
    if (typeof v === "number") return String(Number(v.toPrecision(15)));
    if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
    if (v instanceof Date) return v.toISOString().slice(0, 10);
    var s = squish(v);
    return s === "" ? null : s;
  }

  // formatar_dose_pt: ponto decimal entre dígitos -> vírgula
  function formatarDosePt(x) {
    if (x === null) return null;
    var s = squish(String(x).replace(/(\d)\.(?=\d)/g, "$1,"));
    return s === "" ? null : s;
  }

  // norm_key: minúsculas, sem acentos (Latin-ASCII), espaços normalizados
  function normKey(x) {
    if (x === null) return null;
    return squish(
      x.toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "")
    );
  }

  function primeiro(arr) {
    for (var i = 0; i < arr.length; i++) if (arr[i] !== null) return arr[i];
    return null;
  }

  function unicos(arr) {
    var out = [];
    arr.forEach(function (v) {
      if (v !== null && out.indexOf(v) === -1) out.push(v);
    });
    return out;
  }

  function escolherAba(sheetNames) {
    var p = sheetNames.filter(function (n) { return /^P[áa]gina1$/.test(n); });
    return p.length ? p[0] : sheetNames[0];
  }

  /**
   * Recebe o workbook do SheetJS e o objeto XLSX.
   * Devolve { dados: [...linhas longas...], doencas: [...doenças presentes...] }
   */
  function lerETransformar(wb, XLSX) {
    var aba = escolherAba(wb.SheetNames);
    var ws = wb.Sheets[aba];
    var matriz = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: false });
    if (!matriz.length) return { dados: [], doencas: [] };

    var cab = matriz[0].map(function (h) { return h === null ? "" : squish(h); });
    var idx = function (nome) { return cab.indexOf(nome); };

    var doencas = CHOICES_DOENCA.filter(function (d) { return cab.indexOf(d) !== -1; });

    // linhas -> objetos; remove linhas totalmente vazias (janitor::remove_empty("rows"))
    var df = [];
    for (var r = 1; r < matriz.length; r++) {
      var linha = matriz[r] || [];
      var vazia = true;
      for (var c = 0; c < linha.length; c++) {
        if (celulaTexto(linha[c]) !== null) { vazia = false; break; }
      }
      if (vazia) continue;

      var get = function (nome) {
        var i = idx(nome);
        return i === -1 ? null : celulaTexto(linha[i]);
      };
      var o = {
        moa: get(COLUNAS.moa),
        ingrediente_ativo: get(COLUNAS.ingrediente_ativo),
        nome_comercial: get(COLUNAS.nome_comercial),
        nome: get(COLUNAS.nome),
        dose_reg: formatarDosePt(get(COLUNAS.dose_reg)),
        dose_av: formatarDosePt(get(COLUNAS.dose_av)),
        classes: {}
      };
      // ingrediente + (Grupo MOA)
      if (o.moa !== null) {
        o.ingrediente_ativo = (o.ingrediente_ativo === null ? "NA" : o.ingrediente_ativo) +
          " (Grupo " + o.moa + ")";
      }
      var k = normKey(o.nome);
      if (k === null) k = normKey(o.nome_comercial);
      o.chave_prod = k;
      doencas.forEach(function (d) { o.classes[d] = get(d); });
      df.push(o);
    }

    // metadados por produto
    var grupos = new Map();
    df.forEach(function (o) {
      if (!grupos.has(o.chave_prod)) grupos.set(o.chave_prod, []);
      grupos.get(o.chave_prod).push(o);
    });
    var meta = new Map();
    grupos.forEach(function (linhas, chave) {
      var col = function (n) { return linhas.map(function (l) { return l[n]; }); };
      meta.set(chave, {
        ingrediente_ativo: unicos(col("ingrediente_ativo")).join(" + "),
        nome_comercial: primeiro(col("nome_comercial")),
        moa: primeiro(col("moa")),
        dose_reg: primeiro(col("dose_reg")),
        dose_av: primeiro(col("dose_av"))
      });
    });

    // formato longo: uma linha por doença x produto x classe
    var vistos = new Set();
    var dados = [];
    df.forEach(function (o) {
      doencas.forEach(function (d) {
        var cl = o.classes[d];
        cl = cl === null ? "" : squish(cl.replace(/\s+/g, " ").replace(/–/g, "-"));
        cl.split(/\s*-\s*/).forEach(function (parte) {
          var p = squish(parte).toUpperCase();
          var classe = p === "" ? null : p;
          if (classe !== null && CHOICES_CLASSES.indexOf(classe) === -1) return;
          var chaveDistinta = JSON.stringify([d, o.chave_prod, classe]);
          if (vistos.has(chaveDistinta)) return;
          vistos.add(chaveDistinta);
          var m = meta.get(o.chave_prod);
          dados.push({
            doenca: d,
            chave_prod: o.chave_prod,
            classificacao: classe,
            ingrediente_ativo: m.ingrediente_ativo === "" ? null : m.ingrediente_ativo,
            nome_comercial: m.nome_comercial,
            moa: m.moa,
            dose_reg: m.dose_reg,
            dose_av: m.dose_av
          });
        });
      });
    });

    return { dados: dados, doencas: doencas };
  }

  /**
   * Equivalente a dados_filtrados(): filtra e agrupa por produto.
   * filtros = { doenca, busca, classes: [...], tipo: "quimico" | "biologico" }
   */
  function filtrar(dados, filtros) {
    var df = dados;
    if (filtros.doenca) df = df.filter(function (x) { return x.doenca === filtros.doenca; });

    var q = (filtros.busca || "").trim().toLowerCase();
    if (q) {
      df = df.filter(function (x) {
        return (x.nome_comercial || "").toLowerCase().indexOf(q) !== -1 ||
          (x.ingrediente_ativo || "").toLowerCase().indexOf(q) !== -1;
      });
    }

    if (!filtros.classes || filtros.classes.length === 0) return [];
    df = df.filter(function (x) {
      return x.classificacao !== null && filtros.classes.indexOf(x.classificacao) !== -1;
    });

    var ehBio = function (x) { return x.moa !== null && /BM 02/i.test(x.moa); };
    if (filtros.tipo === "biologico") df = df.filter(ehBio);
    else df = df.filter(function (x) { return !ehBio(x); });

    var grupos = new Map();
    df.forEach(function (x) {
      var k = JSON.stringify([x.doenca, x.chave_prod]);
      if (!grupos.has(k)) grupos.set(k, []);
      grupos.get(k).push(x);
    });

    var out = [];
    grupos.forEach(function (linhas) {
      var col = function (n) { return linhas.map(function (l) { return l[n]; }); };
      var classes = unicos(col("classificacao"));
      var ranks = classes.map(function (c) { return ORDEM_EFICACIA.indexOf(c); })
        .filter(function (i) { return i !== -1; });
      out.push({
        doenca: linhas[0].doenca,
        chave_prod: linhas[0].chave_prod,
        classes: classes,
        best_rank: ranks.length ? Math.min.apply(null, ranks) : Infinity,
        nome_comercial: primeiro(col("nome_comercial")),
        ingrediente_ativo: primeiro(col("ingrediente_ativo")),
        moa: primeiro(col("moa")),
        dose_reg: primeiro(col("dose_reg")),
        dose_av: primeiro(col("dose_av"))
      });
    });

    out.sort(function (a, b) {
      if (a.best_rank !== b.best_rank) return a.best_rank - b.best_rank;
      var na = a.nome_comercial, nb = b.nome_comercial;
      if (na === nb) return 0;
      if (na === null) return 1;
      if (nb === null) return -1;
      return na < nb ? -1 : 1;
    });
    return out;
  }

  return {
    CHOICES_DOENCA: CHOICES_DOENCA,
    CHOICES_CLASSES: CHOICES_CLASSES,
    ORDEM_EFICACIA: ORDEM_EFICACIA,
    lerETransformar: lerETransformar,
    filtrar: filtrar
  };
});
