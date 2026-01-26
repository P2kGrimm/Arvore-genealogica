// file: web/app.js
/* global d3, XLSX */

const URLS_DADOS = ["./data/passaros.json", "../data/passaros.json", "/data/passaros.json"];
const CHAVE_LOCALSTORAGE = "edicoes_passaros_v1";

const seletorEspecie = document.getElementById("seletorEspecie");
const seletorPai = document.getElementById("seletorPai");
const seletorMae = document.getElementById("seletorMae");
const botaoEditarPai = document.getElementById("botaoEditarPai");
const botaoEditarMae = document.getElementById("botaoEditarMae");

const entradaNomeFilhote = document.getElementById("entradaNomeFilhote");
const controleProfundidade = document.getElementById("controleProfundidade");
const checkboxPreencherDesconhecidos = document.getElementById("checkboxPreencherDesconhecidos");

const botaoGerar = document.getElementById("botaoGerar");
const botaoCentralizar = document.getElementById("botaoCentralizar");

const areaArvore = document.getElementById("areaArvore");
const conteudoDetalhes = document.getElementById("conteudoDetalhes");

const botaoEditar = document.getElementById("botaoEditar");
const botaoSalvar = document.getElementById("botaoSalvar");
const botaoCancelar = document.getElementById("botaoCancelar");
const botaoReverterEdicoes = document.getElementById("botaoReverterEdicoes");

const seletorTipoExportacao = document.getElementById("seletorTipoExportacao");
const botaoExportar = document.getElementById("botaoExportar");

const formularioEdicao = document.getElementById("formularioEdicao");
const edicaoId = document.getElementById("edicaoId");
const edicaoNome = document.getElementById("edicaoNome");
const edicaoSexo = document.getElementById("edicaoSexo");
const edicaoEspecie = document.getElementById("edicaoEspecie");
const edicaoRaca = document.getElementById("edicaoRaca");
const edicaoDataNascimento = document.getElementById("edicaoDataNascimento");
const edicaoTags = document.getElementById("edicaoTags");
const edicaoLeilao = document.getElementById("edicaoLeilao");
const edicaoNotas = document.getElementById("edicaoNotas");

/* Mobile UI */
const botaoAlternarDetalhes = document.getElementById("botaoAlternarDetalhes");
const botaoFecharDetalhes = document.getElementById("botaoFecharDetalhes");
const overlayDetalhes = document.getElementById("overlayDetalhes");
const botaoGerarMobile = document.getElementById("botaoGerarMobile");
const botaoCentralizarMobile = document.getElementById("botaoCentralizarMobile");
const botaoDetalhesMobile = document.getElementById("botaoDetalhesMobile");
const elementoBarraMobile = document.getElementById("barraAcoesMobile");

/* ====== (B) medir layout real + (A) gaveta sem cobrir barra ====== */

const elementoCabecalho = document.querySelector(".cabecalho");
const elementoRodape = document.querySelector(".rodape");

let layoutAtualizacaoAgendada = false;

function medirAlturaElemento(elemento) {
  if (!elemento) return 0;
  const ret = elemento.getBoundingClientRect();
  return Number.isFinite(ret.height) ? ret.height : 0;
}

function barraMobileEstaVisivel() {
  if (!elementoBarraMobile) return false;
  const estilo = window.getComputedStyle(elementoBarraMobile);
  return estilo.display !== "none" && estilo.visibility !== "hidden" && estilo.opacity !== "0";
}

function atualizarVariaveisGavetaDetalhes() {
  const root = document.documentElement;

  const alturaViewport =
    window.visualViewport && Number.isFinite(window.visualViewport.height)
      ? window.visualViewport.height
      : window.innerHeight;

  const alturaBarra = barraMobileEstaVisivel() ? medirAlturaElemento(elementoBarraMobile) : 0;

  const margemInferior = alturaBarra > 0 ? 12 : 0;
  const margemSuperior = 16;

  const bottomPx = Math.max(0, Math.ceil(alturaBarra + margemInferior));
  const maxAlturaPx = Math.max(240, Math.floor(alturaViewport - bottomPx - margemSuperior));

  root.style.setProperty("--gaveta-bottom", `${bottomPx}px`);
  root.style.setProperty("--gaveta-max-altura", `${maxAlturaPx}px`);
}

function atualizarVariaveisLayout() {
  const root = document.documentElement;

  const alturaCabecalho = medirAlturaElemento(elementoCabecalho);
  const alturaRodape = medirAlturaElemento(elementoRodape);
  const alturaBarraMobile = barraMobileEstaVisivel() ? medirAlturaElemento(elementoBarraMobile) : 0;

  root.style.setProperty("--altura-cabecalho", `${Math.ceil(alturaCabecalho)}px`);
  root.style.setProperty("--altura-rodape", `${Math.ceil(alturaRodape)}px`);
  root.style.setProperty("--altura-barra-mobile", `${Math.ceil(alturaBarraMobile)}px`);

  atualizarVariaveisGavetaDetalhes();
}

function agendarAtualizacaoLayout() {
  if (layoutAtualizacaoAgendada) return;
  layoutAtualizacaoAgendada = true;

  requestAnimationFrame(() => {
    layoutAtualizacaoAgendada = false;
    atualizarVariaveisLayout();
  });
}

function registrarObservadoresDeLayout() {
  agendarAtualizacaoLayout();

  if (typeof ResizeObserver !== "undefined") {
    const ro = new ResizeObserver(() => agendarAtualizacaoLayout());
    if (elementoCabecalho) ro.observe(elementoCabecalho);
    if (elementoRodape) ro.observe(elementoRodape);
    if (elementoBarraMobile) ro.observe(elementoBarraMobile);
  }

  window.addEventListener("resize", () => agendarAtualizacaoLayout(), { passive: true });
  window.addEventListener("orientationchange", () => agendarAtualizacaoLayout(), { passive: true });

  if (window.visualViewport) {
    window.visualViewport.addEventListener("resize", () => agendarAtualizacaoLayout(), { passive: true });
    window.visualViewport.addEventListener("scroll", () => agendarAtualizacaoLayout(), { passive: true });
  }
}

/* ====== App ====== */

const estado = {
  passarosPorId: new Map(),
  listaPassaros: [],
  especieSelecionada: null,
  idPaiSelecionado: null,
  idMaeSelecionada: null,
  profundidade: 8,
  preencherDesconhecidos: true,

  svg: null,
  grupoZoom: null,
  zoom: null,
  dimensoes: { largura: 800, altura: 600 },

  ultimaRaiz: null,
  noSelecionado: null,
  modoEdicao: false,

  edicoes: {},
};

function sexoParaClasse(sexo) {
  if (sexo === "M") return "macho";
  if (sexo === "F") return "femea";
  return "desconhecido";
}

function textoSexo(sexo) {
  if (sexo === "M") return "Macho";
  if (sexo === "F") return "Fêmea";
  return "N/I";
}

function criarOpcaoSelect(valor, texto) {
  const opcao = document.createElement("option");
  opcao.value = valor;
  opcao.textContent = texto;
  return opcao;
}

function ordenarPorNome(a, b) {
  return (a.nome || "").localeCompare(b.nome || "", "pt-BR", { sensitivity: "base" });
}

function escapeHtml(texto) {
  return String(texto)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}

function baixarArquivo(blob, nomeArquivo) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = nomeArquivo;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

async function buscarJsonComFallback(urls) {
  const erros = [];
  for (const url of urls) {
    try {
      const resposta = await fetch(url, { cache: "no-store" });
      if (!resposta.ok) {
        erros.push(`${url} -> HTTP ${resposta.status}`);
        continue;
      }
      return { url, json: await resposta.json() };
    } catch (e) {
      erros.push(`${url} -> ${String(e)}`);
    }
  }
  throw new Error(`Falha ao carregar dados. Tentativas: ${erros.join(" | ")}`);
}

function carregarEdicoesLocal() {
  try {
    const bruto = localStorage.getItem(CHAVE_LOCALSTORAGE);
    estado.edicoes = bruto ? JSON.parse(bruto) : {};
  } catch {
    estado.edicoes = {};
  }
}

function salvarEdicoesLocal() {
  localStorage.setItem(CHAVE_LOCALSTORAGE, JSON.stringify(estado.edicoes));
}

function aplicarEdicoesNaLista(lista) {
  return lista.map((p) => {
    const patch = estado.edicoes[p.id];
    return patch ? { ...p, ...patch } : p;
  });
}

async function carregarDados() {
  carregarEdicoesLocal();

  const resultado = await buscarJsonComFallback(URLS_DADOS);
  const dados = resultado.json;

  if (!dados || !Array.isArray(dados.passaros)) {
    throw new Error(`JSON inválido em ${resultado.url}: esperado { passaros: [] }`);
  }

  const listaBase = dados.passaros.slice().sort(ordenarPorNome);
  const listaComEdicoes = aplicarEdicoesNaLista(listaBase);

  estado.listaPassaros = listaComEdicoes;
  estado.passarosPorId = new Map(estado.listaPassaros.map((p) => [p.id, p]));

  preencherEspecies();
  aplicarFiltroEspecie();
  agendarAtualizacaoLayout();
}

function obterEspeciesUnicas() {
  const especies = new Set();
  for (const p of estado.listaPassaros) {
    if (p.especie) especies.add(p.especie);
  }
  return Array.from(especies).sort((a, b) => a.localeCompare(b, "pt-BR"));
}

function preencherEspecies(especiePreferida = null) {
  const especies = obterEspeciesUnicas();
  seletorEspecie.innerHTML = "";
  for (const e of especies) seletorEspecie.appendChild(criarOpcaoSelect(e, e));

  const especieAtualUI = especiePreferida ?? seletorEspecie.value ?? null;

  if (especieAtualUI && especies.includes(especieAtualUI)) {
    estado.especieSelecionada = especieAtualUI;
  } else if (estado.especieSelecionada && especies.includes(estado.especieSelecionada)) {
    // mantém
  } else {
    estado.especieSelecionada = especies[0] ?? null;
  }

  if (estado.especieSelecionada) seletorEspecie.value = estado.especieSelecionada;
  agendarAtualizacaoLayout();
}

function candidatosPorEspecie() {
  const especie = estado.especieSelecionada;
  return estado.listaPassaros.filter((p) => (especie ? p.especie === especie : true));
}

function setDetalhesAberto(abrir) {
  const aberto = Boolean(abrir);
  document.body.classList.toggle("detalhes-aberto", aberto);

  if (overlayDetalhes) overlayDetalhes.setAttribute("aria-hidden", String(!aberto));
  if (botaoAlternarDetalhes) botaoAlternarDetalhes.setAttribute("aria-expanded", String(aberto));
  if (botaoDetalhesMobile) botaoDetalhesMobile.setAttribute("aria-expanded", String(aberto));

  agendarAtualizacaoLayout();
}

function alternarDetalhes() {
  setDetalhesAberto(!document.body.classList.contains("detalhes-aberto"));
}

function mostrarAvisoPaiMaeIncompleto() {
  if (!conteudoDetalhes) return;
  conteudoDetalhes.innerHTML =
    "<div style='opacity:.85'>⚠️ Esta espécie não tem Macho e Fêmea suficientes. " +
    "Escolha outra espécie ou ajuste os registros.</div>";
}

function atualizarEstadoBotoesGerar() {
  const faltaPaiOuMae = !(estado.idPaiSelecionado && estado.idMaeSelecionada);
  if (botaoGerar) botaoGerar.disabled = faltaPaiOuMae;
  if (botaoGerarMobile) botaoGerarMobile.disabled = faltaPaiOuMae;
  if (faltaPaiOuMae) mostrarAvisoPaiMaeIncompleto();
}

function preencherPaiMae() {
  const candidatos = candidatosPorEspecie();
  const pais = candidatos.filter((p) => p.sexo === "M").sort(ordenarPorNome);
  const maes = candidatos.filter((p) => p.sexo === "F").sort(ordenarPorNome);

  seletorPai.innerHTML = "";
  seletorMae.innerHTML = "";

  if (pais.length === 0) {
    seletorPai.appendChild(criarOpcaoSelect("", "(Sem machos cadastrados nesta espécie)"));
  } else {
    for (const p of pais) {
      const rotulo = `${p.nome} (${p.id})${p.raca ? " • " + p.raca : ""}`;
      seletorPai.appendChild(criarOpcaoSelect(p.id, rotulo));
    }
  }

  if (maes.length === 0) {
    seletorMae.appendChild(criarOpcaoSelect("", "(Sem fêmeas cadastradas nesta espécie)"));
  } else {
    for (const p of maes) {
      const rotulo = `${p.nome} (${p.id})${p.raca ? " • " + p.raca : ""}`;
      seletorMae.appendChild(criarOpcaoSelect(p.id, rotulo));
    }
  }

  const paiAtual = estado.idPaiSelecionado;
  const maeAtual = estado.idMaeSelecionada;

  if (paiAtual && pais.some((p) => p.id === paiAtual)) {
    estado.idPaiSelecionado = paiAtual;
    seletorPai.value = paiAtual;
  } else {
    estado.idPaiSelecionado = pais[0]?.id ?? null;
    seletorPai.value = estado.idPaiSelecionado ?? "";
  }

  if (maeAtual && maes.some((p) => p.id === maeAtual)) {
    estado.idMaeSelecionada = maeAtual;
    seletorMae.value = maeAtual;
  } else {
    estado.idMaeSelecionada = maes[0]?.id ?? null;
    seletorMae.value = estado.idMaeSelecionada ?? "";
  }

  atualizarEstadoBotoesGerar();
  agendarAtualizacaoLayout();
}

function aplicarFiltroEspecie() {
  preencherPaiMae();
  limparSelecao();
}

/* -------- Edição: abrir por ID (Pai/Mãe) -------- */

function criarNoFakeDoPassaro(idPassaro) {
  const p = estado.passarosPorId.get(idPassaro);
  if (!p) return null;

  return {
    data: {
      id: p.id,
      nome: p.nome,
      sexo: p.sexo,
      especie: p.especie || null,
      raca: p.raca || null,
      data_nascimento: p.data_nascimento || null,
      foto_url: p.foto_url || null,
      tags: p.tags || [],
      notas: p.notas || null,
      leilao: p.leilao || null,
      filhos: [],
      colapsado: false,
      oculto: false,
      virtual: false,
    },
    parent: null,
  };
}

function abrirEdicaoPorId(idPassaro) {
  const noFake = criarNoFakeDoPassaro(idPassaro);
  if (!noFake) {
    alert("Não foi possível carregar este pássaro para edição.");
    return;
  }
  selecionarNo(noFake);
  abrirEdicao();
  if (window.matchMedia && window.matchMedia("(max-width: 900px)").matches) {
    setDetalhesAberto(true);
  }
}

/* -------- Árvore: desconhecidos / montagem -------- */

function criarNoDesconhecido(idPaiOuMae, sexo, profundidadeRestante) {
  const nome =
    sexo === "M" ? "Desconhecido (Pai)" : sexo === "F" ? "Desconhecida (Mãe)" : "Desconhecido";

  const no = {
    id: `DESCONHECIDO_${idPaiOuMae}_${sexo}_${profundidadeRestante}`,
    nome,
    sexo,
    especie: estado.especieSelecionada || null,
    raca: null,
    data_nascimento: null,
    foto_url: null,
    tags: ["desconhecido"],
    notas: "Ancestral gerado automaticamente (sem cadastro).",
    leilao: null,
    filhos: [],
    colapsado: false,
    oculto: false,
    virtual: true,
  };

  if (profundidadeRestante <= 0) return no;

  if (estado.preencherDesconhecidos) {
    no.filhos = [
      criarNoDesconhecido(no.id, "M", profundidadeRestante - 1),
      criarNoDesconhecido(no.id, "F", profundidadeRestante - 1),
    ];
  }

  return no;
}

function montarNoPassaro(idPassaro, profundidadeRestante) {
  const passaro = estado.passarosPorId.get(idPassaro);
  if (!passaro) {
    return estado.preencherDesconhecidos ? criarNoDesconhecido(idPassaro, "U", profundidadeRestante) : null;
  }

  const no = {
    id: passaro.id,
    nome: passaro.nome,
    sexo: passaro.sexo,
    especie: passaro.especie || null,
    raca: passaro.raca || null,
    data_nascimento: passaro.data_nascimento || null,
    foto_url: passaro.foto_url || null,
    tags: passaro.tags || [],
    notas: passaro.notas || null,
    leilao: passaro.leilao || null,
    filhos: [],
    colapsado: false,
    oculto: false,
    virtual: false,
  };

  if (profundidadeRestante <= 0) return no;

  const filhos = [];

  if (passaro.id_pai) {
    const pai = montarNoPassaro(passaro.id_pai, profundidadeRestante - 1);
    if (pai) filhos.push(pai);
  } else if (estado.preencherDesconhecidos) {
    filhos.push(criarNoDesconhecido(passaro.id, "M", profundidadeRestante - 1));
  }

  if (passaro.id_mae) {
    const mae = montarNoPassaro(passaro.id_mae, profundidadeRestante - 1);
    if (mae) filhos.push(mae);
  } else if (estado.preencherDesconhecidos) {
    filhos.push(criarNoDesconhecido(passaro.id, "F", profundidadeRestante - 1));
  }

  no.filhos = filhos;
  return no;
}

function montarRaizOcultaComFilhotes() {
  const idPai = estado.idPaiSelecionado || seletorPai.value || null;
  const idMae = estado.idMaeSelecionada || seletorMae.value || null;

  const especie = estado.especieSelecionada || null;
  const nomeBase = (entradaNomeFilhote.value || "").trim() || "Filhote";

  const noPai = idPai ? montarNoPassaro(idPai, estado.profundidade - 1) : null;
  const noMae = idMae ? montarNoPassaro(idMae, estado.profundidade - 1) : null;

  const filhoteMacho = {
    id: "FILHOTE_VIRTUAL_M",
    nome: `${nomeBase} (M)`,
    sexo: "M",
    especie,
    raca: null,
    data_nascimento: null,
    foto_url: null,
    tags: ["gerado"],
    notas: "Filhote virtual (Macho) gerado a partir do Pai/Mãe selecionados.",
    leilao: null,
    filhos: [noPai, noMae].filter(Boolean),
    colapsado: false,
    oculto: false,
    virtual: true,
  };

  const filhoteFemea = {
    id: "FILHOTE_VIRTUAL_F",
    nome: `${nomeBase} (F)`,
    sexo: "F",
    especie,
    raca: null,
    data_nascimento: null,
    foto_url: null,
    tags: ["gerado"],
    notas: "Filhote virtual (Fêmea) gerado a partir do Pai/Mãe selecionados.",
    leilao: null,
    filhos: [noPai, noMae].filter(Boolean),
    colapsado: false,
    oculto: false,
    virtual: true,
  };

  return {
    id: "RAIZ_OCULTA",
    nome: "",
    sexo: "U",
    especie,
    raca: null,
    data_nascimento: null,
    foto_url: null,
    tags: [],
    notas: null,
    leilao: null,
    filhos: [filhoteMacho, filhoteFemea],
    colapsado: false,
    oculto: true,
    virtual: true,
  };
}

/* -------- Zoom fit -------- */

function inicializarSVG() {
  areaArvore.innerHTML = "";

  const retangulo = areaArvore.getBoundingClientRect();
  estado.dimensoes = {
    largura: Math.max(600, Math.floor(retangulo.width)),
    altura: Math.max(500, Math.floor(retangulo.height)),
  };

  const svg = d3.select(areaArvore).append("svg").attr("viewBox", `0 0 ${estado.dimensoes.largura} ${estado.dimensoes.altura}`);

  const grupoZoom = svg.append("g");

  const zoom = d3
    .zoom()
    .scaleExtent([0.05, 4.0])
    .on("zoom", (evento) => {
      grupoZoom.attr("transform", evento.transform);
    });

  svg.call(zoom);

  estado.svg = svg;
  estado.grupoZoom = grupoZoom;
  estado.zoom = zoom;
}

function ajustarZoomParaConteudo({ margem = 40, animacaoMs = 250 } = {}) {
  if (!estado.svg || !estado.zoom || !estado.grupoZoom) return;

  const grupoNode = estado.grupoZoom.node();
  if (!grupoNode) return;

  let bbox;
  try {
    bbox = grupoNode.getBBox();
  } catch {
    return;
  }
  if (!bbox || bbox.width <= 0 || bbox.height <= 0) return;

  const largura = estado.dimensoes.largura;
  const altura = estado.dimensoes.altura;

  const escalaX = (largura - margem * 2) / bbox.width;
  const escalaY = (altura - margem * 2) / bbox.height;
  let escala = Math.min(escalaX, escalaY);

  const [minEscala, maxEscala] = estado.zoom.scaleExtent();
  escala = Math.max(minEscala, Math.min(maxEscala, escala));

  const tx = (largura - bbox.width * escala) / 2 - bbox.x * escala;
  const ty = (altura - bbox.height * escala) / 2 - bbox.y * escala;

  const transform = d3.zoomIdentity.translate(tx, ty).scale(escala);
  estado.svg.transition().duration(animacaoMs).call(estado.zoom.transform, transform);
}

function centralizar() {
  ajustarZoomParaConteudo({ margem: 60, animacaoMs: 250 });
}

/* -------- Detalhes / Edição -------- */

function renderizarDetalhes(dados) {
  const linhas = [];
  linhas.push(`<div><strong>${escapeHtml(dados.nome)}</strong> <span style="opacity:.75">(${escapeHtml(dados.id)})</span></div>`);
  linhas.push(`<div>Sexo: ${escapeHtml(textoSexo(dados.sexo))}</div>`);
  if (dados.especie) linhas.push(`<div>Espécie: ${escapeHtml(dados.especie)}</div>`);
  if (dados.raca) linhas.push(`<div>Raça/Linha: ${escapeHtml(dados.raca)}</div>`);
  if (dados.data_nascimento) linhas.push(`<div>Nascimento: ${escapeHtml(dados.data_nascimento)}</div>`);
  if (dados.tags?.length) linhas.push(`<div>Tags: ${escapeHtml(dados.tags.join(", "))}</div>`);
  if (dados.leilao) linhas.push(`<div>Leilão: ${escapeHtml(JSON.stringify(dados.leilao))}</div>`);
  if (dados.notas) linhas.push(`<div>Notas: ${escapeHtml(dados.notas)}</div>`);
  return linhas.join("");
}

function podeEditarNo(no) {
  if (!no?.data) return false;
  if (no.data.oculto) return false;
  if (no.data.virtual) return false;
  if (String(no.data.id || "").startsWith("DESCONHECIDO_")) return false;
  return true;
}

function limparSelecao() {
  estado.noSelecionado = null;
  estado.modoEdicao = false;

  if (conteudoDetalhes) conteudoDetalhes.textContent = "Clique em um card.";
  if (formularioEdicao) formularioEdicao.style.display = "none";

  if (botaoEditar) botaoEditar.disabled = true;
  if (botaoSalvar) botaoSalvar.disabled = true;
  if (botaoCancelar) botaoCancelar.disabled = true;
}

function selecionarNo(no) {
  estado.noSelecionado = no;
  estado.modoEdicao = false;

  const dados = no?.data;
  if (!dados || dados.oculto) {
    limparSelecao();
    return;
  }

  if (conteudoDetalhes) conteudoDetalhes.innerHTML = renderizarDetalhes(dados);
  if (formularioEdicao) formularioEdicao.style.display = "none";

  const editavel = podeEditarNo(no);
  if (botaoEditar) botaoEditar.disabled = !editavel;
  if (botaoSalvar) botaoSalvar.disabled = true;
  if (botaoCancelar) botaoCancelar.disabled = true;

  if (window.matchMedia && window.matchMedia("(max-width: 900px)").matches) {
    setDetalhesAberto(true);
  }
}

function abrirEdicao() {
  const no = estado.noSelecionado;
  if (!podeEditarNo(no)) return;

  const p = estado.passarosPorId.get(no.data.id);
  if (!p) return;

  estado.modoEdicao = true;

  edicaoId.value = p.id;
  edicaoNome.value = p.nome ?? "";
  edicaoSexo.value = p.sexo ?? "U";
  edicaoEspecie.value = p.especie ?? "";
  edicaoRaca.value = p.raca ?? "";
  edicaoDataNascimento.value = p.data_nascimento ?? "";
  edicaoTags.value = Array.isArray(p.tags) ? p.tags.join(", ") : "";
  edicaoNotas.value = p.notas ?? "";
  edicaoLeilao.value = p.leilao ? JSON.stringify(p.leilao) : "";

  formularioEdicao.style.display = "grid";
  botaoSalvar.disabled = false;
  botaoCancelar.disabled = false;
}

function cancelarEdicao() {
  estado.modoEdicao = false;
  formularioEdicao.style.display = "none";
  botaoSalvar.disabled = true;
  botaoCancelar.disabled = true;
}

function salvarEdicao() {
  const no = estado.noSelecionado;
  if (!podeEditarNo(no)) return;

  const id = edicaoId.value;
  const atual = estado.passarosPorId.get(id);
  if (!atual) return;

  const especieUIAntes = seletorEspecie?.value || estado.especieSelecionada || null;

  let leilao = null;
  const leilaoBruto = (edicaoLeilao.value || "").trim();
  if (leilaoBruto) {
    try {
      leilao = JSON.parse(leilaoBruto);
    } catch {
      alert("Campo Leilão: JSON inválido.");
      return;
    }
  }

  const especieEditada = (edicaoEspecie.value || "").trim();
  const racaEditada = (edicaoRaca.value || "").trim();

  const patch = {
    nome: (edicaoNome.value || "").trim() || atual.nome,
    sexo: edicaoSexo.value || atual.sexo,
    especie: especieEditada ? especieEditada : (atual.especie ?? null),
    raca: racaEditada ? racaEditada : (atual.raca ?? null),
    data_nascimento: (edicaoDataNascimento.value || "").trim() || null,
    tags: (edicaoTags.value || "").split(",").map((t) => t.trim()).filter(Boolean),
    notas: (edicaoNotas.value || "").trim() || null,
    leilao,
  };

  estado.edicoes[id] = patch;
  salvarEdicoesLocal();

  const novaLista = aplicarEdicoesNaLista(estado.listaPassaros).sort(ordenarPorNome);
  estado.listaPassaros = novaLista;
  estado.passarosPorId = new Map(estado.listaPassaros.map((p) => [p.id, p]));

  preencherEspecies(especieUIAntes);
  if (estado.especieSelecionada) seletorEspecie.value = estado.especieSelecionada;

  aplicarFiltroEspecie();
  gerar();

  cancelarEdicao();
  alert("Salvo no navegador (localStorage).");
}

function reverterEdicoes() {
  const ok = confirm("Isso vai apagar as edições locais (localStorage). Continuar?");
  if (!ok) return;

  estado.edicoes = {};
  salvarEdicoesLocal();
  alert("Edições locais removidas. Recarregue a página para voltar ao JSON original.");
}

/* -------- Parentesco (Pai/Mãe/Avós) -------- */

function obterRotuloParentesco(noHierarquia) {
  const p = noHierarquia?.parent;
  if (!p?.data) return "";

  const ehFilhote = p.data.id === "FILHOTE_VIRTUAL_M" || p.data.id === "FILHOTE_VIRTUAL_F";
  if (ehFilhote) {
    if (noHierarquia.data.sexo === "M") return "Pai";
    if (noHierarquia.data.sexo === "F") return "Mãe";
    return "Genitor(a)";
  }

  const pp = p.parent;
  const pEhFilhote = pp?.data && (pp.data.id === "FILHOTE_VIRTUAL_M" || pp.data.id === "FILHOTE_VIRTUAL_F");
  if (pEhFilhote) {
    const lado = p.data.sexo === "M" ? "paterno" : p.data.sexo === "F" ? "materno" : "do genitor";
    if (noHierarquia.data.sexo === "M") return `Avô ${lado}`;
    if (noHierarquia.data.sexo === "F") return `Avó ${lado}`;
    return `Avós ${lado}`;
  }

  return "";
}

/* -------- Desenho -------- */

function desenhar(raizObjeto) {
  inicializarSVG();

  const nodeSizeX = 90;
  const nodeSizeY = estado.profundidade >= 12 ? 175 : 210;

  const raizHierarquia = d3.hierarchy(raizObjeto, (d) => (d.colapsado ? null : d.filhos));
  const layout = d3.tree().nodeSize([nodeSizeX, nodeSizeY]);
  layout(raizHierarquia);

  const nos = raizHierarquia.descendants();
  const ligacoes = raizHierarquia.links();

  const nosVisiveis = nos.filter((d) => !d.data.oculto);
  const minYVisivel = d3.min(nosVisiveis, (d) => d.y) ?? 0;
  for (const n of nos) n.y -= minYVisivel;

  const geradorLigacao = d3.linkHorizontal().x((d) => d.y).y((d) => d.x);

  const ligacoesVisiveis = ligacoes.filter((l) => !l.source.data.oculto && !l.target.data.oculto);

  estado.grupoZoom
    .append("g")
    .selectAll("path")
    .data(ligacoesVisiveis)
    .join("path")
    .attr("class", "ligacao")
    .attr("d", (lig) =>
      geradorLigacao({
        source: { x: lig.source.x, y: lig.source.y },
        target: { x: lig.target.x, y: lig.target.y },
      })
    );

  const grupoNos = estado.grupoZoom
    .append("g")
    .selectAll("g")
    .data(nosVisiveis)
    .join("g")
    .attr("class", (d) => `no ${sexoParaClasse(d.data.sexo)}`)
    .attr("transform", (d) => `translate(${d.y}, ${d.x})`)
    .style("cursor", "pointer")
    .on("click", (evento, d) => {
      evento.stopPropagation();
      selecionarNo(d);
    });

  const larguraCard = 220;
  const alturaCard = 72;
  const alturaFaixa = 10;

  grupoNos
    .append("rect")
    .attr("class", "card")
    .attr("x", 0)
    .attr("y", -alturaCard / 2)
    .attr("width", larguraCard)
    .attr("height", alturaCard)
    .attr("rx", 12)
    .attr("ry", 12);

  grupoNos
    .append("rect")
    .attr("class", "faixa")
    .attr("x", 0)
    .attr("y", -alturaCard / 2)
    .attr("width", larguraCard)
    .attr("height", alturaFaixa)
    .attr("rx", 12)
    .attr("ry", 12);

  grupoNos.append("text").attr("x", 12).attr("y", -14).text((d) => d.data.nome);

  grupoNos
    .append("text")
    .attr("class", "texto-secundario")
    .attr("x", 12)
    .attr("y", 6)
    .text((d) => {
      const partes = [];
      if (d.data.raca) partes.push(d.data.raca);
      partes.push(d.data.id);
      return partes.join(" • ");
    });

  grupoNos
    .append("text")
    .attr("class", "texto-parentesco")
    .attr("x", 12)
    .attr("y", 26)
    .text((d) => obterRotuloParentesco(d));

  const nosComFilhos = grupoNos.filter((d) => (d.data.filhos?.length ?? 0) > 0);

  const botao = nosComFilhos
    .append("g")
    .attr("class", "botao-toggle")
    .attr("transform", `translate(${larguraCard - 18}, 0)`)
    .on("click", (evento, d) => {
      evento.stopPropagation();
      d.data.colapsado = !d.data.colapsado;
      if (estado.ultimaRaiz) desenhar(estado.ultimaRaiz);
    });

  botao.append("circle").attr("r", 12);
  botao
    .append("text")
    .attr("text-anchor", "middle")
    .attr("dy", "0.35em")
    .text((d) => (d.data.colapsado ? "+" : "–"));

  estado.svg.on("click", () => limparSelecao());

  ajustarZoomParaConteudo({ margem: 60, animacaoMs: 250 });
}

/* -------- Gerar -------- */

function gerar() {
  estado.idPaiSelecionado = seletorPai.value || null;
  estado.idMaeSelecionada = seletorMae.value || null;

  estado.profundidade = Math.min(20, Math.max(2, Number(controleProfundidade.value || 8)));
  estado.preencherDesconhecidos = Boolean(checkboxPreencherDesconhecidos.checked);

  atualizarEstadoBotoesGerar();

  if (!(estado.idPaiSelecionado && estado.idMaeSelecionada)) {
    areaArvore.innerHTML = `<div style="padding:16px;color:#fff">Erro: Selecione Pai e Mãe.</div>`;
    return;
  }

  const raiz = montarRaizOcultaComFilhotes();
  estado.ultimaRaiz = raiz;

  limparSelecao();
  desenhar(raiz);
  agendarAtualizacaoLayout();
}

/* -------- Exportações -------- */

function exportarComoJson() {
  const objeto = { passaros: estado.listaPassaros.slice().sort(ordenarPorNome) };
  const texto = JSON.stringify(objeto, null, 2);
  baixarArquivo(new Blob([texto], { type: "application/json" }), "passaros_export.json");
}

function exportarComoExcel() {
  if (typeof XLSX === "undefined") {
    alert("Exportar Excel: biblioteca XLSX não carregada. Verifique a CDN no index.html.");
    return;
  }

  const linhas = estado.listaPassaros
    .slice()
    .sort(ordenarPorNome)
    .map((p) => ({
      ID: p.id ?? "",
      Nome: p.nome ?? "",
      Sexo: p.sexo ?? "",
      Espécie: p.especie ?? "",
      "Raça/Linha": p.raca ?? "",
      Nascimento: p.data_nascimento ?? "",
      "ID Pai": p.id_pai ?? "",
      "ID Mãe": p.id_mae ?? "",
      Tags: Array.isArray(p.tags) ? p.tags.join(", ") : "",
      Leilão: p.leilao ? JSON.stringify(p.leilao) : "",
      Notas: p.notas ?? "",
      FotoURL: p.foto_url ?? "",
    }));

  const planilha = XLSX.utils.json_to_sheet(linhas);
  const livro = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(livro, planilha, "Passaros");

  const arrayBuffer = XLSX.write(livro, { bookType: "xlsx", type: "array" });
  baixarArquivo(
    new Blob([arrayBuffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }),
    "passaros.xlsx"
  );
}

async function exportarComoPng() {
  const svg = areaArvore.querySelector("svg");
  if (!svg) {
    alert("Árvore não encontrada para exportar.");
    return;
  }

  let css = "";
  try {
    const resp = await fetch("./style.css", { cache: "no-store" });
    if (resp.ok) css = await resp.text();
  } catch {
    css = "";
  }

  const clone = svg.cloneNode(true);
  clone.setAttribute("xmlns", "http://www.w3.org/2000/svg");

  const style = document.createElementNS("http://www.w3.org/2000/svg", "style");
  style.textContent = css;
  clone.insertBefore(style, clone.firstChild);

  const viewBox = (clone.getAttribute("viewBox") || "0 0 1200 800").split(" ").map(Number);
  const largura = Math.max(1, Math.floor(viewBox[2] || 1200));
  const altura = Math.max(1, Math.floor(viewBox[3] || 800));
  clone.setAttribute("width", String(largura));
  clone.setAttribute("height", String(altura));

  const svgString = new XMLSerializer().serializeToString(clone);
  const svgBlob = new Blob([svgString], { type: "image/svg+xml;charset=utf-8" });
  const url = URL.createObjectURL(svgBlob);

  const img = new Image();
  img.decoding = "async";

  img.onload = () => {
    const escala = Math.max(1, Math.floor(window.devicePixelRatio || 1));
    const canvas = document.createElement("canvas");
    canvas.width = largura * escala;
    canvas.height = altura * escala;

    const ctx = canvas.getContext("2d");
    if (!ctx) {
      URL.revokeObjectURL(url);
      alert("Falha ao criar canvas.");
      return;
    }

    ctx.setTransform(escala, 0, 0, escala, 0, 0);
    ctx.drawImage(img, 0, 0, largura, altura);

    canvas.toBlob(
      (blob) => {
        URL.revokeObjectURL(url);
        if (!blob) {
          alert("Falha ao gerar PNG.");
          return;
        }
        baixarArquivo(blob, "arvore_genealogica.png");
      },
      "image/png",
      1.0
    );
  };

  img.onerror = () => {
    URL.revokeObjectURL(url);
    alert("Falha ao converter SVG em imagem.");
  };

  img.src = url;
}

async function exportar() {
  const tipo = seletorTipoExportacao?.value || "json";
  if (tipo === "json") exportarComoJson();
  else if (tipo === "xlsx") exportarComoExcel();
  else if (tipo === "png") await exportarComoPng();
  else exportarComoJson();
}

/* -------- Eventos -------- */

function registrarEventos() {
  seletorEspecie?.addEventListener("change", () => {
    estado.especieSelecionada = seletorEspecie.value || null;
    aplicarFiltroEspecie();
    gerar();
  });

  seletorPai?.addEventListener("change", () => {
    estado.idPaiSelecionado = seletorPai.value || null;
    atualizarEstadoBotoesGerar();
    gerar();
  });

  seletorMae?.addEventListener("change", () => {
    estado.idMaeSelecionada = seletorMae.value || null;
    atualizarEstadoBotoesGerar();
    gerar();
  });

  botaoEditarPai?.addEventListener("click", () => {
    const id = seletorPai?.value || estado.idPaiSelecionado;
    if (id) abrirEdicaoPorId(id);
  });

  botaoEditarMae?.addEventListener("click", () => {
    const id = seletorMae?.value || estado.idMaeSelecionada;
    if (id) abrirEdicaoPorId(id);
  });

  botaoGerar?.addEventListener("click", () => gerar());
  botaoCentralizar?.addEventListener("click", () => centralizar());

  checkboxPreencherDesconhecidos?.addEventListener("change", () => gerar());
  controleProfundidade?.addEventListener("change", () => gerar());

  botaoEditar?.addEventListener("click", () => abrirEdicao());
  botaoCancelar?.addEventListener("click", () => cancelarEdicao());
  botaoSalvar?.addEventListener("click", () => salvarEdicao());

  botaoExportar?.addEventListener("click", () => exportar());
  botaoReverterEdicoes?.addEventListener("click", () => reverterEdicoes());

  botaoGerarMobile?.addEventListener("click", () => gerar());
  botaoCentralizarMobile?.addEventListener("click", () => centralizar());
  botaoDetalhesMobile?.addEventListener("click", () => alternarDetalhes());

  botaoAlternarDetalhes?.addEventListener("click", () => alternarDetalhes());
  botaoFecharDetalhes?.addEventListener("click", () => setDetalhesAberto(false));
  overlayDetalhes?.addEventListener("click", () => setDetalhesAberto(false));

  window.addEventListener("keydown", (e) => {
    if (e.key === "Escape") setDetalhesAberto(false);
  });

  window.addEventListener("resize", () => {
    agendarAtualizacaoLayout();
    if (estado.ultimaRaiz) desenhar(estado.ultimaRaiz);
  });
}

/* -------- Init -------- */

(async function iniciar() {
  try {
    await carregarDados();
    registrarEventos();
    registrarObservadoresDeLayout();

    estado.preencherDesconhecidos = Boolean(checkboxPreencherDesconhecidos.checked);
    estado.profundidade = Number(controleProfundidade.value || 8);

    setDetalhesAberto(false);
    gerar();
  } catch (erro) {
    areaArvore.innerHTML = `<div style="padding:16px;color:#fff">Erro: ${escapeHtml(String(erro))}</div>`;
  }
})();
