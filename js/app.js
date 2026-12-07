/* app.js — interface (equivalente à UI e ao server do app.R) */
(function () {
  "use strict";

  var ARQUIVO = "dados3.xlsx";
  var ETL = window.FungicidasETL;

  var CORES = {
    F: "#d9534f",
    R: "#f0ad4e",
    B: "#5cb85c",
    MB: "#2e7d32",
    E: "#0275d8",
    NR: "#6c757d",
    SI: "#6f42c1"
  };

  var estado = { dados: [], doencas: [] };

  var el = {
    doenca: document.getElementById("doenca"),
    tipo: document.getElementsByName("tipo_produto"),
    busca: document.getElementById("busca"),
    classes: document.getElementById("classes"),
    mensagemBio: document.getElementById("mensagem_biologico"),
    status: document.getElementById("status"),
    cards: document.getElementById("cards"),
    carregar: document.getElementById("carregar-manual"),
    arquivo: document.getElementById("arquivo")
  };

  function esc(s) {
    return String(s)
      .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;").replace(/'/g, "&#39;");
  }

  function tipoSelecionado() {
    for (var i = 0; i < el.tipo.length; i++) if (el.tipo[i].checked) return el.tipo[i].value;
    return "quimico";
  }

  function classesSelecionadas() {
    return Array.prototype.slice
      .call(el.classes.querySelectorAll("input:checked"))
      .map(function (i) { return i.value; });
  }

  var NOMES_CLASSE = { F: "Fraca", R: "Razoável", B: "Boa", MB: "Muito boa", E: "Excelente" };

  function montarFiltrosFixos() {
    el.classes.innerHTML = ETL.CHOICES_CLASSES.map(function (c) {
      return '<span class="chip" style="--c:' + CORES[c] + '">' +
        '<input type="checkbox" id="cl_' + c + '" value="' + c + '" checked>' +
        '<label for="cl_' + c + '" title="' + NOMES_CLASSE[c] + '">' + badge(c) + NOMES_CLASSE[c] + "</label></span>";
    }).join("");
  }

  function montarSelectDoenca() {
    el.doenca.innerHTML = estado.doencas.map(function (d) {
      return '<option value="' + esc(d) + '">' + esc(d) + "</option>";
    }).join("");
  }

  function badge(cl) {
    var cor = CORES[cl] || "#0d6efd";
    return '<span class="badge-eficacia" style="--c:' + cor + '" title="' + esc(NOMES_CLASSE[cl] || cl) + '">' + esc(cl) + "</span>";
  }

  function cardView(row) {
    var partes = [];
    if (row.ingrediente_ativo !== null) {
      var ias = row.ingrediente_ativo.split(/\s*\+\s*/).filter(Boolean);
      partes.push('<p class="rot-sec">I.A.(s)</p><ul class="ias">' +
        ias.map(function (ia) { return "<li>" + esc(ia) + "</li>"; }).join("") + "</ul>");
    }
    var doses = [];
    if (row.dose_reg !== null) {
      doses.push("<div><dt>Dose registrada</dt><dd>" + esc(row.dose_reg) + " <small>kg ou L/ha</small></dd></div>");
    }
    if (row.dose_av !== null) {
      doses.push("<div><dt>Dose avaliada</dt><dd>" + esc(row.dose_av) + " <small>kg ou L/ha</small></dd></div>");
    }
    if (doses.length) partes.push('<dl class="doses">' + doses.join("") + "</dl>");

    return '<article class="produto">' +
      '<div class="produto-cab"><div><h3>' +
      esc(row.nome_comercial === null ? "NA" : row.nome_comercial) + "</h3>" +
      '<p class="doenca">' + esc(row.doenca) + "</p></div>" +
      '<div class="badges">' + row.classes.map(badge).join("") + "</div></div>" +
      partes.join("") + "</article>";
  }

  function render() {
    var doenca = el.doenca.value;
    var tipo = tipoSelecionado();

    // aviso de Mofo-branco + biológico
    el.mensagemBio.innerHTML = (doenca === "Mofo-branco" && tipo === "biologico")
      ? '<p class="aviso-bio" role="alert"><strong>Atenção: </strong>' +
        "a eficácia dos produtos biológicos para Mofo-branco foi baseada na germinação de escleródios.</p>"
      : "";

    var df = ETL.filtrar(estado.dados, {
      doenca: doenca,
      busca: el.busca.value,
      classes: classesSelecionadas(),
      tipo: tipo
    });

    var total = estado.dados.length;
    el.status.innerHTML = total === 0
      ? '<span class="erro">Arquivo não encontrado ou sem dados válidos.</span>'
      : "Exibindo <strong>" + df.length + "</strong> de " + total + " registros";

    el.cards.innerHTML = df.length === 0
      ? '<p class="vazio">Nenhum resultado para os filtros atuais.</p>'
      : df.map(cardView).join("");
  }

  function carregarWorkbook(buffer) {
    var wb = XLSX.read(buffer, { type: "array" });
    var res = ETL.lerETransformar(wb, XLSX);
    estado.dados = res.dados;
    estado.doencas = res.doencas;
    montarSelectDoenca();
    render();
  }

  function falhaCarregamento(err) {
    console.error(err);
    estado.dados = [];
    render();
    el.carregar.hidden = false;
  }

  // tema claro / escuro (salvo no navegador)
  var btnTema = document.getElementById("tema");
  function atualizarBotaoTema() {
    var escuro = document.documentElement.getAttribute("data-tema") === "escuro";
    btnTema.querySelector(".tema-txt").textContent = escuro ? "Tema claro" : "Tema escuro";
    btnTema.setAttribute("aria-pressed", escuro ? "true" : "false");
  }
  btnTema.addEventListener("click", function () {
    var novo = document.documentElement.getAttribute("data-tema") === "escuro" ? "claro" : "escuro";
    document.documentElement.setAttribute("data-tema", novo);
    try { localStorage.setItem("tema", novo); } catch (e) {}
    atualizarBotaoTema();
  });
  atualizarBotaoTema();

  // eventos
  el.doenca.addEventListener("change", render);
  el.busca.addEventListener("input", render);
  el.classes.addEventListener("change", render);
  for (var i = 0; i < el.tipo.length; i++) el.tipo[i].addEventListener("change", render);
  el.arquivo.addEventListener("change", function () {
    var f = el.arquivo.files[0];
    if (!f) return;
    f.arrayBuffer().then(function (buf) {
      carregarWorkbook(buf);
      el.carregar.hidden = true;
    }).catch(falhaCarregamento);
  });

  montarFiltrosFixos();
  el.cards.innerHTML = '<p class="vazio">Carregando dados…</p>';

  fetch(ARQUIVO, { cache: "no-cache" })
    .then(function (r) {
      if (!r.ok) throw new Error("HTTP " + r.status);
      return r.arrayBuffer();
    })
    .then(carregarWorkbook)
    .catch(falhaCarregamento);
})();
