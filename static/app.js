/* Conversor XML Promob / Start KNR — Frontend Web 100% Online */

const state = {
  meta: null,
  usuario: null,
  histEscopo: "todos",
  empStatusFiltro: "",
  empresasCache: [],
  cortecloudConfig: null,
  cortecloudContextoEnvio: null,
  arquivoXml: null,
  cantoLModulos: [],
  cantoLMargens: {}, // { nomeModulo: 0 | 50 | 100 }

  // Estado da tela de revisão
  revisao: {
    cliente: "",
    ambiente: "",
    nomeXml: "",
    colunas: [],
    dicas: {},
    limites: { comprimento: 2740, largura: 1840 },
    linhas: [], // [{ id, valores, delta_fundo, delta_cf, fundoAplicado, cfAplicado }]
    selecionadas: new Set(),
    ultimaExclusao: null,
    sortCol: null,
    sortAsc: true,
    filtro: "",
    fornecedoresCompativeis: [],
    fornecedoresSelecionados: new Set(),
    excedenteCursor: -1,
  },
};

const $ = (sel) => document.querySelector(sel);
const $$ = (sel) => Array.from(document.querySelectorAll(sel));

function showToast(msg, tipo = "info") {
  const container = $("#toast-container");
  const el = document.createElement("div");
  el.className = `toast ${tipo}`;
  el.textContent = msg;
  container.appendChild(el);
  setTimeout(() => el.remove(), 4200);
}

async function apiFetch(url, options = {}) {
  const resp = await fetch(url, {
    credentials: "same-origin",
    ...options,
  });
  if (resp.status === 401 && !url.includes("/api/auth/login")) {
    exibirLogin();
    throw new Error("Sessão expirada. Faça login novamente.");
  }
  return resp;
}

function escapeHtml(str) {
  return String(str ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

function formatarData(iso) {
  if (!iso) return "-";
  try {
    const d = new Date(iso.endsWith("Z") ? iso : iso + "Z");
    return d.toLocaleString("pt-BR", {
      day: "2-digit",
      month: "2-digit",
      year: "numeric",
      hour: "2-digit",
      minute: "2-digit",
    });
  } catch {
    return iso;
  }
}

function formatarMedida(v) {
  const n = Number(v);
  if (Number.isNaN(n)) return "-";
  return Number.isInteger(n) ? String(n) : n.toFixed(1);
}

// --- Inicialização & Autenticação -----------------------------------------

async function init() {
  try {
    const metaResp = await fetch("/api/meta");
    if (metaResp.ok) {
      state.meta = await metaResp.json();
      $$(".app-version").forEach((el) => (el.textContent = `v${state.meta.versao}`));
      preencherSelectFornecedores(state.meta.fornecedores || []);
    }
  } catch {
    // fallback silencioso
  }

  vincularEventos();

  try {
    const resp = await fetch("/api/auth/me", { credentials: "same-origin" });
    if (resp.ok) {
      const data = await resp.json();
      entrarNoApp(data.usuario);
      return;
    }
  } catch {
    // segue para login
  }
  exibirLogin();
}

function exibirLogin() {
  state.usuario = null;
  $("#app-shell").classList.add("hidden");
  $("#view-login").classList.remove("hidden");
  $("#auth-panel-register").classList.add("hidden");
  $("#auth-panel-login").classList.remove("hidden");
  $("#login-error").classList.add("hidden");
  $("#login-password").value = "";
  $("#login-username").focus();
}

function entrarNoApp(usuario) {
  state.usuario = usuario;
  $("#view-login").classList.add("hidden");
  $("#app-shell").classList.remove("hidden");

  const sufixo = usuario.is_superadmin
    ? " · Admin Geral"
    : usuario.empresa_nome
      ? ` · ${usuario.empresa_nome}${usuario.is_empresa_admin ? " (Gestor)" : ""}`
      : "";
  $("#user-badge").textContent = `${usuario.nome}${sufixo}`;

  const podeGerirUsuarios = Boolean(usuario.is_superadmin || usuario.is_empresa_admin);
  $("#nav-tab-empresas").classList.toggle("hidden", !usuario.is_superadmin);
  $("#nav-tab-admin").classList.toggle("hidden", !podeGerirUsuarios);
  $("#nav-tab-cortecloud").classList.toggle("hidden", !podeGerirUsuarios);
  carregarConfigCortecloud(true);

  if (usuario.is_superadmin) {
    $("#users-page-title").textContent = "Usuários do Sistema";
    $("#users-page-sub").textContent = "Gerencie usuários de todas as empresas ou crie novos administradores.";
    $("#field-new-user-empresa").classList.remove("hidden");
    $("#th-users-empresa").classList.remove("hidden");
    $("#hist-empresa-filtro").classList.remove("hidden");
    $("#th-hist-empresa").classList.remove("hidden");
    $("#new-user-admin-label").textContent = "Perfil Administrador (Gestor da Empresa ou Admin Geral)";
    carregarEmpresasAdmin(true);
  } else {
    $("#users-page-title").textContent = `Equipe — ${usuario.empresa_nome || "Minha Empresa"}`;
    $("#users-page-sub").textContent = "Adicione e gerencie os colaboradores da sua empresa com acesso ao sistema.";
    $("#field-new-user-empresa").classList.add("hidden");
    $("#th-users-empresa").classList.add("hidden");
    $("#hist-empresa-filtro").classList.add("hidden");
    $("#th-hist-empresa").classList.add("hidden");
    $("#new-user-admin-label").textContent = "Pode gerenciar usuários da empresa";
  }

  mudarAba("inicio");
  carregarHistorico();
}

function preencherSelectFornecedores(lista) {
  const sel = $("#cfg-fornecedor");
  sel.innerHTML = "";
  for (const f of lista) {
    const opt = document.createElement("option");
    opt.value = f;
    opt.textContent = f;
    sel.appendChild(opt);
  }
}

function mudarAba(nome) {
  $$(".nav-tab").forEach((b) => b.classList.toggle("active", b.dataset.tab === nome));
  $$(".tab-panel").forEach((s) => s.classList.add("hidden"));
  const alvo = $(`#tab-${nome}`);
  if (alvo) alvo.classList.remove("hidden");

  if (nome === "inicio") carregarHistorico();
  if (nome === "empresas" && state.usuario?.is_superadmin) carregarEmpresasAdmin();
  if (nome === "admin" && (state.usuario?.is_superadmin || state.usuario?.is_empresa_admin)) {
    carregarUsuariosAdmin();
  }
  if (nome === "cortecloud" && (state.usuario?.is_superadmin || state.usuario?.is_empresa_admin)) {
    carregarConfigCortecloud(false);
  }
}

// --- Eventos globais ------------------------------------------------------

function vincularEventos() {
  // Login
  $("#form-login").addEventListener("submit", async (e) => {
    e.preventDefault();
    const errBox = $("#login-error");
    errBox.classList.add("hidden");
    const btn = $("#btn-login");
    btn.disabled = true;
    btn.textContent = "Entrando...";
    try {
      const resp = await fetch("/api/auth/login", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        credentials: "same-origin",
        body: JSON.stringify({
          username: $("#login-username").value.trim(),
          password: $("#login-password").value,
        }),
      });
      const data = await resp.json().catch(() => ({}));
      if (!resp.ok) {
        errBox.textContent = data.detail || "Falha no login.";
        errBox.classList.remove("hidden");
        return;
      }
      entrarNoApp(data.usuario);
    } catch {
      errBox.textContent = "Não foi possível conectar ao servidor.";
      errBox.classList.remove("hidden");
    } finally {
      btn.disabled = false;
      btn.textContent = "Entrar";
    }
  });

  // Alternar Login <-> Cadastro de Empresa
  $("#btn-ir-cadastro").addEventListener("click", () => {
    $("#auth-panel-login").classList.add("hidden");
    $("#auth-panel-register").classList.remove("hidden");
    $("#register-error").classList.add("hidden");
    $("#register-success").classList.add("hidden");
    $("#form-register").reset();
    $("#reg-empresa").focus();
  });
  $("#btn-voltar-login").addEventListener("click", () => {
    $("#auth-panel-register").classList.add("hidden");
    $("#auth-panel-login").classList.remove("hidden");
    $("#login-error").classList.add("hidden");
    $("#login-username").focus();
  });

  $("#form-register").addEventListener("submit", async (e) => {
    e.preventDefault();
    const errBox = $("#register-error");
    const okBox = $("#register-success");
    errBox.classList.add("hidden");
    okBox.classList.add("hidden");
    const btn = $("#btn-register");
    btn.disabled = true;
    btn.textContent = "Enviando...";
    try {
      const emailReg = $("#reg-email").value.trim();
      const resp = await fetch("/api/auth/register", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          empresa_nome: $("#reg-empresa").value.trim(),
          cnpj: $("#reg-cnpj").value.trim(),
          telefone: $("#reg-telefone").value.trim(),
          email_contato: emailReg,
          nome_responsavel: $("#reg-responsavel").value.trim(),
          username: emailReg,
          password: $("#reg-password").value,
        }),
      });
      const data = await resp.json().catch(() => ({}));
      if (!resp.ok) {
        errBox.textContent = data.detail || "Erro ao enviar cadastro.";
        errBox.classList.remove("hidden");
        return;
      }
      $("#form-register").reset();
      okBox.textContent =
        data.mensagem ||
        "Cadastro enviado! Aguarde a aprovação do administrador para entrar.";
      okBox.classList.remove("hidden");
    } catch {
      errBox.textContent = "Não foi possível conectar ao servidor.";
      errBox.classList.remove("hidden");
    } finally {
      btn.disabled = false;
      btn.textContent = "Enviar Cadastro para Aprovação";
    }
  });

  // Filtro de status de empresas (Superadmin)
  $("#emp-filtro-status").addEventListener("click", (e) => {
    const btn = e.target.closest(".seg-btn");
    if (!btn) return;
    state.empStatusFiltro = btn.dataset.status;
    $$("#emp-filtro-status .seg-btn").forEach((b) =>
      b.classList.toggle("active", b === btn)
    );
    carregarEmpresasAdmin();
  });

  // Logout
  $("#btn-logout").addEventListener("click", async () => {
    await fetch("/api/auth/logout", { method: "POST", credentials: "same-origin" });
    exibirLogin();
  });

  // Navegação
  $$(".nav-tab").forEach((btn) =>
    btn.addEventListener("click", () => mudarAba(btn.dataset.tab))
  );
  $("#btn-ir-novo").addEventListener("click", () => mudarAba("novo"));

  // Alterar senha
  const abrirModalSenha = () => {
    $("#form-change-password").reset();
    $("#modal-password").classList.remove("hidden");
  };
  const fecharModalSenha = () => $("#modal-password").classList.add("hidden");
  $("#btn-open-password").addEventListener("click", abrirModalSenha);
  $("#btn-close-password").addEventListener("click", fecharModalSenha);
  $("#btn-cancel-password").addEventListener("click", fecharModalSenha);

  $("#form-change-password").addEventListener("submit", async (e) => {
    e.preventDefault();
    try {
      const resp = await apiFetch("/api/auth/change-password", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          senha_atual: $("#pwd-atual").value,
          nova_senha: $("#pwd-nova").value,
        }),
      });
      const data = await resp.json().catch(() => ({}));
      if (!resp.ok) {
        showToast(data.detail || "Erro ao alterar senha.", "error");
        return;
      }
      fecharModalSenha();
      showToast("Senha alterada com sucesso!", "success");
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  // Histórico
  $("#hist-escopo").addEventListener("click", (e) => {
    const btn = e.target.closest(".seg-btn");
    if (!btn) return;
    state.histEscopo = btn.dataset.escopo;
    $$("#hist-escopo .seg-btn").forEach((b) =>
      b.classList.toggle("active", b === btn)
    );
    carregarHistorico();
  });
  let buscaTimer = null;
  $("#hist-busca").addEventListener("input", () => {
    clearTimeout(buscaTimer);
    buscaTimer = setTimeout(carregarHistorico, 250);
  });
  $("#hist-empresa-filtro").addEventListener("change", carregarHistorico);
  $("#btn-hist-refresh").addEventListener("click", carregarHistorico);

  // Upload XML (drag & drop + input)
  const dropzone = $("#dropzone");
  const inputXml = $("#input-xml");
  inputXml.addEventListener("change", () => {
    if (inputXml.files && inputXml.files[0]) {
      selecionarArquivoXml(inputXml.files[0]);
    }
  });
  dropzone.addEventListener("dragover", (e) => {
    e.preventDefault();
    dropzone.classList.add("dragover");
  });
  dropzone.addEventListener("dragleave", () => dropzone.classList.remove("dragover"));
  dropzone.addEventListener("drop", (e) => {
    e.preventDefault();
    dropzone.classList.remove("dragover");
    const file = e.dataTransfer?.files?.[0];
    if (file) selecionarArquivoXml(file);
  });

  $("#btn-limpar-novo").addEventListener("click", limparNovoProjeto);
  $("#btn-processar").addEventListener("click", processarParaRevisao);
  $("#btn-voltar-config").addEventListener("click", () => {
    $("#step-revisao").classList.add("hidden");
    $("#step-config").classList.remove("hidden");
  });

  // Ferramentas de revisão
  $("#btn-prox-excedente").addEventListener("click", irParaProximaExcedente);
  $("#btn-excluir-sel").addEventListener("click", excluirSelecionadas);
  $("#btn-desfazer-exc").addEventListener("click", desfazerExclusao);
  $("#rev-filtro").addEventListener("input", (e) => {
    state.revisao.filtro = e.target.value.trim().toLowerCase();
    renderizarTabelaRevisao();
  });
  $("#chk-fundo-8mm").addEventListener("change", sincronizarAjustesRevisao);
  $("#chk-cf-menos-3mm").addEventListener("change", sincronizarAjustesRevisao);
  $("#btn-enviar-cortecloud").addEventListener("click", enviarParaCortecloud);
  $("#btn-exportar-excel").addEventListener("click", exportarExcel);

  // Modal Cortecloud
  $("#btn-close-cortecloud").addEventListener("click", () =>
    $("#modal-cortecloud").classList.add("hidden")
  );
  // Fechar modais ao clicar fora ou apertar ESC
  ["#modal-password", "#modal-cortecloud"].forEach((sel) => {
    const el = $(sel);
    el.addEventListener("click", (e) => {
      if (e.target === el) el.classList.add("hidden");
    });
  });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape") {
      $("#modal-password").classList.add("hidden");
      $("#modal-cortecloud").classList.add("hidden");
    }
  });
  $("#btn-cc-copiar").addEventListener("click", async () => {
    const tsv = $("#cc-tsv-preview").value;
    const copiou = await copiarTexto(tsv);
    showToast(
      copiou ? "Peças copiadas novamente!" : "Selecione o texto e pressione Ctrl+C.",
      copiou ? "success" : "error"
    );
  });
  $("#btn-cc-baixar-json").addEventListener("click", baixarJsonCortecloudAtual);
  $("#form-cc-direct").addEventListener("submit", executarEnvioDiretoCortecloud);
  $("#form-cc-config").addEventListener("submit", salvarConfigCortecloud);
  $("#btn-testar-cc").addEventListener("click", testarConexaoCortecloudUI);

  // Admin usuários
  $("#form-new-user").addEventListener("submit", criarUsuarioAdmin);
}

// --- Histórico ------------------------------------------------------------

async function carregarHistorico() {
  const tbody = $("#hist-tbody");
  const mostrarEmpresa = Boolean(state.usuario?.is_superadmin);
  const totalCols = mostrarEmpresa ? 8 : 7;
  const params = new URLSearchParams({
    escopo: state.histEscopo,
    busca: $("#hist-busca").value.trim(),
  });
  if (mostrarEmpresa) {
    const empSel = $("#hist-empresa-filtro").value;
    if (empSel !== "") params.set("empresa_id", empSel);
  }
  try {
    const resp = await apiFetch(`/api/historico?${params.toString()}`);
    const data = await resp.json();
    const projetos = data.projetos || [];
    if (!projetos.length) {
      tbody.innerHTML =
        `<tr><td colspan="${totalCols}" class="empty-cell">Nenhum projeto encontrado no histórico.</td></tr>`;
      return;
    }

    tbody.innerHTML = projetos
      .map((p) => {
        const podeExcluir =
          state.usuario?.is_superadmin ||
          state.usuario?.is_empresa_admin ||
          p.user_id === state.usuario?.id;
        return `
          <tr>
            ${mostrarEmpresa ? `<td><span class="pill pill-neutral">${escapeHtml(p.empresa_nome || "Admin Geral")}</span></td>` : ""}
            <td>
              <strong>${escapeHtml(p.cliente)}</strong>
              <div class="muted small">${escapeHtml(p.ambiente)}</div>
            </td>
            <td>${escapeHtml(p.nome_xml)}</td>
            <td>${escapeHtml((p.fornecedores || []).join(", "))}</td>
            <td>${p.total_pecas} pç (${p.total_linhas} linhas)</td>
            <td>${escapeHtml(p.usuario_nome || p.usuario_username)}</td>
            <td>${formatarData(p.created_at)}</td>
            <td class="text-right">
              <button class="btn btn-primary btn-sm" onclick="enviarHistoricoCortecloud(${p.id})" title="Copiar peças e abrir no Cortecloud">🚀 Cortecloud</button>
              <button class="btn btn-blue btn-sm" onclick="baixarHistorico(${p.id})">⬇️ Excel</button>
              ${
                podeExcluir
                  ? `<button class="btn btn-danger-outline btn-sm" onclick="excluirHistorico(${p.id})">🗑️</button>`
                  : ""
              }
            </td>
          </tr>
        `;
      })
      .join("");
  } catch (err) {
    tbody.innerHTML = `<tr><td colspan="${totalCols}" class="empty-cell">${escapeHtml(err.message)}</td></tr>`;
  }
}

window.baixarHistorico = async function (id) {
  try {
    const resp = await apiFetch(`/api/historico/${id}/download`);
    if (!resp.ok) {
      const d = await resp.json().catch(() => ({}));
      showToast(d.detail || "Erro ao baixar arquivo.", "error");
      return;
    }
    await salvarBlobDeResposta(resp, `projeto_${id}.xlsx`);
    showToast("Download iniciado!", "success");
  } catch (err) {
    showToast(err.message, "error");
  }
};

window.excluirHistorico = async function (id) {
  if (!confirm("Remover este projeto do histórico?")) return;
  try {
    const resp = await apiFetch(`/api/historico/${id}`, { method: "DELETE" });
    if (!resp.ok) {
      const d = await resp.json().catch(() => ({}));
      showToast(d.detail || "Erro ao excluir projeto.", "error");
      return;
    }
    showToast("Projeto removido do histórico.", "success");
    carregarHistorico();
  } catch (err) {
    showToast(err.message, "error");
  }
};

// --- Novo Projeto (Upload & Canto L) --------------------------------------

function limparNovoProjeto() {
  state.arquivoXml = null;
  state.cantoLModulos = [];
  state.cantoLMargens = {};
  $("#input-xml").value = "";
  $("#cfg-cliente").value = "";
  $("#cfg-ambiente").value = "";
  $("#cfg-agrupar").checked = false;
  $("#dropzone").classList.remove("loaded");
  $("#dropzone-title").textContent =
    "Clique para selecionar ou arraste o arquivo XML aqui";
  $("#dropzone-sub").textContent =
    "Suporta arquivos .xml exportados do Promob / Start KNR";
  $("#canto-l-section").classList.add("hidden");
  $("#canto-l-list").innerHTML = "";
  $("#btn-processar").disabled = true;
}

async function selecionarArquivoXml(file) {
  state.arquivoXml = file;
  $("#dropzone").classList.add("loaded");
  $("#dropzone-title").textContent = `📄 ${file.name}`;
  $("#dropzone-sub").textContent = "Analisando XML...";
  $("#btn-processar").disabled = true;

  const form = new FormData();
  form.append("arquivo", file);

  try {
    const resp = await apiFetch("/api/xml/analisar", {
      method: "POST",
      body: form,
    });
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok) {
      showToast(data.detail || "Arquivo XML inválido.", "error");
      limparNovoProjeto();
      return;
    }

    if (data.cliente && !$("#cfg-cliente").value.trim()) {
      $("#cfg-cliente").value = data.cliente;
    }
    if (data.ambiente && !$("#cfg-ambiente").value.trim()) {
      $("#cfg-ambiente").value = data.ambiente;
    }

    state.cantoLModulos = data.modulos_canto_l || [];
    state.cantoLMargens = {};
    renderizarCantoL();

    $("#dropzone-sub").textContent = `XML carregado (${(file.size / 1024).toFixed(1)} KB) — clique ou arraste outro para trocar`;
    $("#btn-processar").disabled = false;
  } catch (err) {
    showToast(err.message, "error");
    limparNovoProjeto();
  }
}

function renderizarCantoL() {
  const sec = $("#canto-l-section");
  const list = $("#canto-l-list");
  if (!state.cantoLModulos.length) {
    sec.classList.add("hidden");
    list.innerHTML = "";
    return;
  }

  const opcoes = [0, ...(state.meta?.opcoes_margem_canto_l || [50, 100])];
  list.innerHTML = "";

  for (const mod of state.cantoLModulos) {
    state.cantoLMargens[mod.nome] = 0;
    const item = document.createElement("div");
    item.className = "canto-l-item";

    const info = document.createElement("div");
    info.innerHTML = `
      <strong>${escapeHtml(mod.nome)}</strong>
      <div class="muted small">Medida do módulo: ${formatarMedida(mod.comprimento)} x ${formatarMedida(mod.largura)} mm</div>
    `;

    const seg = document.createElement("div");
    seg.className = "segmented";
    for (const mm of opcoes) {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = `seg-btn ${mm === 0 ? "active" : ""}`;
      btn.textContent = mm === 0 ? "Medida Original" : `+${mm}mm`;
      btn.addEventListener("click", () => {
        state.cantoLMargens[mod.nome] = mm;
        seg.querySelectorAll(".seg-btn").forEach((b) => b.classList.remove("active"));
        btn.classList.add("active");
      });
      seg.appendChild(btn);
    }

    item.appendChild(info);
    item.appendChild(seg);
    list.appendChild(item);
  }
  sec.classList.remove("hidden");
}

async function processarParaRevisao() {
  const cliente = $("#cfg-cliente").value.trim();
  const ambiente = $("#cfg-ambiente").value.trim();
  if (!state.arquivoXml) {
    showToast("Selecione um arquivo XML primeiro.", "error");
    return;
  }
  if (!cliente || !ambiente) {
    showToast("Preencha o Cliente e o Ambiente antes de continuar.", "error");
    return;
  }

  const btn = $("#btn-processar");
  btn.disabled = true;
  btn.textContent = "⏳ Processando XML...";

  const margensFiltradas = {};
  for (const [nome, mm] of Object.entries(state.cantoLMargens)) {
    if (mm > 0) margensFiltradas[nome] = mm;
  }

  const form = new FormData();
  form.append("arquivo", state.arquivoXml);
  form.append("cliente", cliente);
  form.append("ambiente", ambiente);
  form.append("fornecedor", $("#cfg-fornecedor").value);
  form.append("agrupar", $("#cfg-agrupar").checked ? "true" : "false");
  form.append("modulos_terceirizados", JSON.stringify(margensFiltradas));

  try {
    const resp = await apiFetch("/api/xml/processar", {
      method: "POST",
      body: form,
    });
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok) {
      showToast(data.detail || "Erro ao processar XML.", "error");
      return;
    }
    iniciarTelaRevisao(data);
  } catch (err) {
    showToast(err.message, "error");
  } finally {
    btn.disabled = false;
    btn.textContent = "Revisar Peças e Exportar ➔";
  }
}

// --- Tela de Revisão Interativa -------------------------------------------

function iniciarTelaRevisao(data) {
  const rev = state.revisao;
  rev.cliente = data.cliente;
  rev.ambiente = data.ambiente;
  rev.nomeXml = data.nome_xml;
  rev.colunas = data.colunas;
  rev.dicas = data.dicas_colunas || {};
  rev.limites = data.limites || { comprimento: 2740, largura: 1840 };
  rev.linhas = (data.linhas || []).map((l) => ({
    ...l,
    fundoAplicado: false,
    cfAplicado: false,
  }));
  rev.selecionadas = new Set();
  rev.ultimaExclusao = null;
  rev.sortCol = null;
  rev.sortAsc = true;
  rev.filtro = "";
  rev.excedenteCursor = -1;
  rev.fornecedoresCompativeis = data.fornecedores_compativeis || [data.fornecedor_inicial];
  rev.fornecedoresSelecionados = new Set([data.fornecedor_inicial]);

  $("#rev-cliente").textContent = rev.cliente;
  $("#rev-ambiente").textContent = rev.ambiente;
  $("#rev-xml").textContent = rev.nomeXml;
  $("#rev-filtro").value = "";
  $("#chk-fundo-8mm").checked = false;
  $("#chk-cf-menos-3mm").checked = false;
  $("#btn-desfazer-exc").disabled = true;

  renderizarChipsFornecedores();
  renderizarTabelaRevisao();

  $("#step-config").classList.add("hidden");
  $("#step-revisao").classList.remove("hidden");
}

function colunasDimensoes() {
  const cols = state.revisao.colunas;
  const colComp = cols.includes("COMP\n2750") ? "COMP\n2750" : "Comprimento";
  const colLarg = cols.includes("LARG\n1840") ? "LARG\n1840" : "Largura";
  return [colComp, colLarg];
}

function colunaQuantidade() {
  return state.revisao.colunas.includes("QUANT") ? "QUANT" : "Quantidade";
}

function linhaEhExcedente(linha) {
  const [colComp, colLarg] = colunasDimensoes();
  const c = Number(linha.valores[colComp] || 0);
  const l = Number(linha.valores[colLarg] || 0);
  return c > state.revisao.limites.comprimento || l > state.revisao.limites.largura;
}

function linhasVisiveis() {
  const rev = state.revisao;
  if (!rev.filtro) return rev.linhas;
  return rev.linhas.filter((l) =>
    rev.colunas.some((c) =>
      String(l.valores[c] ?? "").toLowerCase().includes(rev.filtro)
    )
  );
}

function renderizarTabelaRevisao() {
  const rev = state.revisao;
  const thead = $("#rev-thead");
  const tbody = $("#rev-tbody");
  const visiveis = linhasVisiveis();

  const todasMarcadas =
    visiveis.length > 0 && visiveis.every((l) => rev.selecionadas.has(l.id));

  // Cabeçalho
  let thHtml = `<tr><th style="width:38px;"><input id="chk-sel-all" type="checkbox" ${todasMarcadas ? "checked" : ""} title="Marcar ou desmarcar todas as linhas" /></th>`;
  for (const col of rev.colunas) {
    const dica = rev.dicas[col] || "Clique para ordenar";
    const label = col.replaceAll("\n", " ");
    const seta =
      rev.sortCol === col ? (rev.sortAsc ? " ▲" : " ▼") : "";
    thHtml += `<th class="sortable" data-col="${escapeHtml(col)}" title="${escapeHtml(label + ": " + dica)}">${escapeHtml(label)}${seta}</th>`;
  }
  thHtml += "</tr>";
  thead.innerHTML = thHtml;

  $("#chk-sel-all").addEventListener("change", (e) => {
    if (e.target.checked) {
      visiveis.forEach((l) => rev.selecionadas.add(l.id));
    } else {
      visiveis.forEach((l) => rev.selecionadas.delete(l.id));
    }
    renderizarTabelaRevisao();
  });

  thead.querySelectorAll("th.sortable").forEach((th) => {
    th.addEventListener("click", () => ordenarRevisao(th.dataset.col));
  });

  // Corpo
  let totalExcedentes = 0;
  tbody.innerHTML = "";

  if (!visiveis.length) {
    tbody.innerHTML = `<tr><td colspan="${rev.colunas.length + 1}" class="empty-cell">Nenhuma peça exibida.</td></tr>`;
  } else {
    for (const linha of visiveis) {
      const exc = linhaEhExcedente(linha);
      if (exc) totalExcedentes++;
      const tr = document.createElement("tr");
      tr.dataset.rowId = String(linha.id);
      if (exc) tr.classList.add("row-excedente");

      const tdChk = document.createElement("td");
      const chk = document.createElement("input");
      chk.type = "checkbox";
      chk.checked = rev.selecionadas.has(linha.id);
      chk.addEventListener("change", () => {
        if (chk.checked) rev.selecionadas.add(linha.id);
        else rev.selecionadas.delete(linha.id);
        atualizarContadoresRevisao();
      });
      tdChk.appendChild(chk);
      tr.appendChild(tdChk);

      for (const col of rev.colunas) {
        const td = document.createElement("td");
        td.className = "cell-editable";
        td.textContent = linha.valores[col] ?? "";
        td.addEventListener("dblclick", () => iniciarEdicaoCelula(td, linha, col));
        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    }
  }

  const alerta = $("#rev-alerta-excedentes");
  if (totalExcedentes > 0) {
    alerta.textContent = `⚠️ ATENÇÃO: Há ${totalExcedentes} peça(s) destacada(s) em vermelho que ultrapassam o tamanho máximo da chapa (${Math.trunc(rev.limites.comprimento)}x${Math.trunc(rev.limites.largura)}mm)!`;
    alerta.classList.remove("hidden");
  } else {
    alerta.classList.add("hidden");
  }

  atualizarContadoresRevisao();
}

function atualizarContadoresRevisao() {
  const rev = state.revisao;
  const colQtd = colunaQuantidade();
  let totalPecas = 0;
  let totalSelPecas = 0;

  for (const l of rev.linhas) {
    const q = parseInt(l.valores[colQtd], 10) || 0;
    totalPecas += q;
    if (rev.selecionadas.has(l.id)) totalSelPecas += q;
  }

  $("#rev-total-pecas").textContent = `📦 Total: ${totalPecas} peça(s) · ${rev.linhas.length} linha(s)`;

  const badgeSel = $("#rev-selecionadas");
  if (rev.selecionadas.size > 0) {
    badgeSel.textContent = `☑️ Selecionadas: ${rev.selecionadas.size} linha(s) / ${totalSelPecas} peça(s)`;
    badgeSel.classList.remove("hidden");
  } else {
    badgeSel.classList.add("hidden");
  }
  $("#btn-excluir-sel").disabled = rev.selecionadas.size === 0;
}

function ordenarRevisao(col) {
  const rev = state.revisao;
  if (rev.sortCol === col) rev.sortAsc = !rev.sortAsc;
  else {
    rev.sortCol = col;
    rev.sortAsc = true;
  }
  const dir = rev.sortAsc ? 1 : -1;
  rev.linhas.sort((a, b) => {
    const va = a.valores[col];
    const vb = b.valores[col];
    const na = Number(va);
    const nb = Number(vb);
    if (!Number.isNaN(na) && !Number.isNaN(nb) && va !== "" && vb !== "") {
      return (na - nb) * dir;
    }
    return String(va ?? "").localeCompare(String(vb ?? ""), "pt-BR", { sensitivity: "base" }) * dir;
  });
  renderizarTabelaRevisao();
}

function iniciarEdicaoCelula(td, linha, col) {
  if (td.querySelector("input")) return;
  const valorOriginal = linha.valores[col] ?? "";
  const eraNumero = typeof valorOriginal === "number";

  const input = document.createElement("input");
  input.type = "text";
  input.className = "cell-input";
  input.value = String(valorOriginal);
  td.textContent = "";
  td.appendChild(input);
  input.focus();
  input.select();

  let finalizado = false;
  const salvar = () => {
    if (finalizado) return;
    finalizado = true;
    const texto = input.value.trim();
    if (texto === "" && eraNumero) {
      renderizarTabelaRevisao();
      return;
    }
    if (eraNumero) {
      const num = Number(texto.replace(",", "."));
      if (Number.isNaN(num)) {
        showToast(`'${texto}' não é um número válido para '${col}'.`, "error");
        renderizarTabelaRevisao();
        return;
      }
      linha.valores[col] = Number.isInteger(valorOriginal) && Number.isInteger(num) ? num : num;
    } else {
      linha.valores[col] = texto;
    }
    renderizarTabelaRevisao();
  };

  input.addEventListener("keydown", (e) => {
    if (e.key === "Enter") salvar();
    if (e.key === "Escape") {
      finalizado = true;
      renderizarTabelaRevisao();
    }
  });
  input.addEventListener("blur", salvar);
}

function irParaProximaExcedente() {
  const excedentes = $$("#rev-tbody tr.row-excedente");
  if (!excedentes.length) {
    showToast("Não há peças que ultrapassem o tamanho máximo da chapa.", "info");
    return;
  }
  $$("#rev-tbody tr.row-highlight").forEach((r) => r.classList.remove("row-highlight"));
  state.revisao.excedenteCursor = (state.revisao.excedenteCursor + 1) % excedentes.length;
  const alvo = excedentes[state.revisao.excedenteCursor];
  alvo.classList.add("row-highlight");
  alvo.scrollIntoView({ behavior: "smooth", block: "center" });
}

function excluirSelecionadas() {
  const rev = state.revisao;
  if (!rev.selecionadas.size) return;
  if (!confirm(`Excluir ${rev.selecionadas.size} peça(s) selecionada(s) da exportação?`)) {
    return;
  }
  rev.ultimaExclusao = rev.linhas.filter((l) => rev.selecionadas.has(l.id));
  rev.linhas = rev.linhas.filter((l) => !rev.selecionadas.has(l.id));
  rev.selecionadas.clear();
  $("#btn-desfazer-exc").disabled = false;
  renderizarTabelaRevisao();
}

function desfazerExclusao() {
  const rev = state.revisao;
  if (!rev.ultimaExclusao || !rev.ultimaExclusao.length) return;
  rev.linhas = [...rev.linhas, ...rev.ultimaExclusao].sort((a, b) => a.id - b.id);
  rev.ultimaExclusao = null;
  $("#btn-desfazer-exc").disabled = true;
  sincronizarAjustesRevisao();
}

function somarDimensoes(linha, dComp, dLarg) {
  const [colComp, colLarg] = colunasDimensoes();
  if (dComp) {
    const novo = Math.round((Number(linha.valores[colComp] || 0) + dComp) * 10000) / 10000;
    linha.valores[colComp] = novo;
  }
  if (dLarg) {
    const novo = Math.round((Number(linha.valores[colLarg] || 0) + dLarg) * 10000) / 10000;
    linha.valores[colLarg] = novo;
  }
}

function sincronizarAjustesRevisao() {
  const fundoAtivo = $("#chk-fundo-8mm").checked;
  const cfAtivo = $("#chk-cf-menos-3mm").checked;

  for (const linha of state.revisao.linhas) {
    const [dfC, dfL] = linha.delta_fundo || [0, 0];
    if (dfC || dfL) {
      if (fundoAtivo && !linha.fundoAplicado) {
        somarDimensoes(linha, dfC, dfL);
        linha.fundoAplicado = true;
      } else if (!fundoAtivo && linha.fundoAplicado) {
        somarDimensoes(linha, -dfC, -dfL);
        linha.fundoAplicado = false;
      }
    }

    const [cfC, cfL] = linha.delta_cf || [0, 0];
    if (cfC || cfL) {
      if (cfAtivo && !linha.cfAplicado) {
        somarDimensoes(linha, cfC, cfL);
        linha.cfAplicado = true;
      } else if (!cfAtivo && linha.cfAplicado) {
        somarDimensoes(linha, -cfC, -cfL);
        linha.cfAplicado = false;
      }
    }
  }
  renderizarTabelaRevisao();
}

function renderizarChipsFornecedores() {
  const rev = state.revisao;
  const container = $("#rev-chips-fornecedores");
  container.innerHTML = "";
  for (const forn of rev.fornecedoresCompativeis) {
    const chip = document.createElement("button");
    chip.type = "button";
    chip.className = `chip ${rev.fornecedoresSelecionados.has(forn) ? "selected" : ""}`;
    chip.textContent = forn;
    chip.addEventListener("click", () => {
      if (rev.fornecedoresSelecionados.has(forn)) {
        rev.fornecedoresSelecionados.delete(forn);
      } else {
        rev.fornecedoresSelecionados.add(forn);
      }
      chip.classList.toggle("selected", rev.fornecedoresSelecionados.has(forn));
    });
    container.appendChild(chip);
  }
}

async function salvarBlobDeResposta(resp, fallbackName) {
  const blob = await resp.blob();
  const xFile = resp.headers.get("X-Filename");
  const filename = xFile ? decodeURIComponent(xFile) : fallbackName;
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

async function copiarTexto(texto) {
  try {
    if (navigator.clipboard && window.isSecureContext) {
      await navigator.clipboard.writeText(texto);
      return true;
    }
  } catch {
    // fallback abaixo
  }
  try {
    const ta = document.createElement("textarea");
    ta.value = texto;
    ta.style.position = "fixed";
    ta.style.opacity = "0";
    document.body.appendChild(ta);
    ta.focus();
    ta.select();
    const ok = document.execCommand("copy");
    ta.remove();
    return ok;
  } catch {
    return false;
  }
}

async function abrirModalCortecloud(data, contextoEnvio = null) {
  state.cortecloudContextoEnvio = contextoEnvio;
  state.cortecloudProjetoId = data.projeto_id || null;
  const tsv = data.tsv || "";
  $("#cc-tsv-preview").value = tsv;
  $("#btn-cc-abrir").href = data.url_cortecloud || "https://cortecloud.com.br";

  const cfg = state.cortecloudConfig;
  const podeEnviarApi = Boolean(cfg && cfg.configurado && contextoEnvio);
  $("#cc-api-section").classList.toggle("hidden", !podeEnviarApi);
  $("#cc-api-not-configured").classList.toggle("hidden", podeEnviarApi || !contextoEnvio);
  $("#cc-direct-result").classList.add("hidden");

  if (podeEnviarApi) {
    $("#cc-send-pedido").value = "";
    $("#cc-send-carp-code").value = cfg.default_carpenter_code || "";
    $("#cc-send-carp-name").value = cfg.default_carpenter_name || "";
    $("#cc-send-carp-email").value = cfg.default_carpenter_email || "";
  }

  const copiou = await copiarTexto(tsv);
  const statusEl = $("#cc-status-msg");
  if (copiou) {
    statusEl.className = "alert alert-success";
    statusEl.textContent = `✅ ${data.total_pecas} peça(s) (${data.total_linhas} linhas) prontas e copiadas!`;
  } else {
    statusEl.className = "alert alert-error";
    statusEl.textContent = "⚠️ Clique em 'Copiar novamente' abaixo antes de colar no Cortecloud.";
  }
  $("#modal-cortecloud").classList.remove("hidden");
}

async function carregarConfigCortecloud(silencioso = false) {
  try {
    const resp = await apiFetch("/api/cortecloud/config");
    if (!resp.ok) return;
    const data = await resp.json();
    const cfg = data.config || {};
    state.cortecloudConfig = cfg;
    if (silencioso) return;

    $("#cc-cfg-ambiente").value = cfg.ambiente || "producao";
    $("#cc-cfg-company").value = cfg.company_internal_code || "";
    $("#cc-cfg-apikey").value = cfg.api_key || "";
    $("#cc-cfg-secret").value = "";
    $("#cc-secret-status").textContent = cfg.tem_secret_key ? "(chave já salva)" : "(não configurada)";
    $("#cc-cfg-prod").value = cfg.production_internal_code || "";
    $("#cc-cfg-carp-code").value = cfg.default_carpenter_code || "";
    $("#cc-cfg-carp-name").value = cfg.default_carpenter_name || "";
    $("#cc-cfg-carp-email").value = cfg.default_carpenter_email || "";

    const mapa = cfg.mapa_materiais || {};
    $("#cc-cfg-mapa").value = Object.entries(mapa)
      .map(([k, v]) => `${k} = ${v}`)
      .join("\n");
  } catch {
    // silencioso
  }
}

function parseMapaMateriaisTexto(texto) {
  const mapa = {};
  for (const linha of (texto || "").split(/\r?\n/)) {
    const idx = linha.indexOf("=");
    if (idx <= 0) continue;
    const k = linha.slice(0, idx).trim();
    const v = linha.slice(idx + 1).trim();
    if (k && v) mapa[k] = v;
  }
  return mapa;
}

async function salvarConfigCortecloud(e) {
  e.preventDefault();
  try {
    const resp = await apiFetch("/api/cortecloud/config", {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        ambiente: $("#cc-cfg-ambiente").value,
        company_internal_code: $("#cc-cfg-company").value.trim(),
        api_key: $("#cc-cfg-apikey").value.trim(),
        secret_key: $("#cc-cfg-secret").value.trim(),
        production_internal_code: $("#cc-cfg-prod").value.trim(),
        default_carpenter_code: $("#cc-cfg-carp-code").value.trim(),
        default_carpenter_name: $("#cc-cfg-carp-name").value.trim(),
        default_carpenter_email: $("#cc-cfg-carp-email").value.trim(),
        mapa_materiais: parseMapaMateriaisTexto($("#cc-cfg-mapa").value),
      }),
    });
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok) {
      showToast(data.detail || "Erro ao salvar configuração.", "error");
      return;
    }
    state.cortecloudConfig = data.config;
    $("#cc-cfg-secret").value = "";
    $("#cc-secret-status").textContent = data.config?.tem_secret_key ? "(chave já salva)" : "(não configurada)";
    showToast("Configuração do Cortecloud salva!", "success");
  } catch (err) {
    showToast(err.message, "error");
  }
}

async function testarConexaoCortecloudUI() {
  const btn = $("#btn-testar-cc");
  btn.disabled = true;
  btn.textContent = "⏳ Testando...";
  try {
    const resp = await apiFetch("/api/cortecloud/testar", { method: "POST" });
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok) {
      showToast(data.detail || "Falha ao autenticar no Cortecloud.", "error");
      return;
    }
    showToast(data.mensagem || "Conexão HMAC OK!", "success");
  } catch (err) {
    showToast(err.message, "error");
  } finally {
    btn.disabled = false;
    btn.textContent = "🔌 Testar Conexão HMAC";
  }
}

async function executarEnvioDiretoCortecloud(e) {
  e.preventDefault();
  const ctx = state.cortecloudContextoEnvio;
  if (!ctx) return;

  const btn = $("#btn-cc-enviar-api");
  const resBox = $("#cc-direct-result");
  resBox.classList.add("hidden");
  btn.disabled = true;
  btn.textContent = "⏳ Enviando para Cortecloud...";

  try {
    const resp = await apiFetch("/api/cortecloud/enviar-servico", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        cliente: ctx.cliente,
        ambiente: ctx.ambiente,
        nome_xml: ctx.nome_xml,
        colunas: ctx.colunas,
        linhas: ctx.linhas,
        service_internal_code: $("#cc-send-pedido").value.trim(),
        carpenter_internal_code: $("#cc-send-carp-code").value.trim(),
        carpenter_name: $("#cc-send-carp-name").value.trim(),
        carpenter_email: $("#cc-send-carp-email").value.trim(),
      }),
    });
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok) {
      resBox.className = "alert alert-error";
      resBox.textContent = data.detail || "Erro ao enviar serviço para a API do Cortecloud.";
      resBox.classList.remove("hidden");
      return;
    }
    resBox.className = "alert alert-success";
    resBox.textContent = `🎉 Serviço enviado com sucesso ao Cortecloud! ID do serviço: #${data.cortecloud_service_id ?? "confirmado"}`;
    resBox.classList.remove("hidden");
    showToast(`Serviço #${data.cortecloud_service_id} criado no Cortecloud!`, "success");
  } catch (err) {
    resBox.className = "alert alert-error";
    resBox.textContent = err.message;
    resBox.classList.remove("hidden");
  } finally {
    btn.disabled = false;
    btn.textContent = "⚡ Enviar Direto pela API Cortecloud";
  }
}

async function baixarJsonCortecloudAtual() {
  const projId = state.cortecloudProjetoId;
  if (!projId) {
    showToast("Nenhum projeto carregado para exportar JSON.", "error");
    return;
  }
  try {
    const resp = await apiFetch(`/api/historico/${projId}/cortecloud-json`);
    if (!resp.ok) {
      const d = await resp.json().catch(() => ({}));
      showToast(d.detail || "Erro ao gerar JSON do Cortecloud.", "error");
      return;
    }
    await salvarBlobDeResposta(resp, `cortecloud_${projId}.json`);
    showToast("Arquivo .json oficial do Cortecloud baixado!", "success");
  } catch (err) {
    showToast(err.message, "error");
  }
}

async function enviarParaCortecloud() {
  const rev = state.revisao;
  if (!rev.linhas.length) {
    showToast("Mantenha pelo menos uma peça antes de enviar.", "error");
    return;
  }
  const fornecedores = Array.from(rev.fornecedoresSelecionados);
  const btn = $("#btn-enviar-cortecloud");
  btn.disabled = true;
  btn.textContent = "⏳ Preparando...";

  const contexto = {
    cliente: rev.cliente,
    ambiente: rev.ambiente,
    nome_xml: rev.nomeXml,
    colunas: rev.colunas,
    linhas: rev.linhas.map((l) => l.valores),
  };

  try {
    const resp = await apiFetch("/api/cortecloud/preparar", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        ...contexto,
        fornecedores: fornecedores.length ? fornecedores : ["Cortecloud"],
      }),
    });
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok) {
      showToast(data.detail || "Erro ao preparar dados para o Cortecloud.", "error");
      return;
    }
    await abrirModalCortecloud(data, contexto);
  } catch (err) {
    showToast(err.message, "error");
  } finally {
    btn.disabled = false;
    btn.textContent = "🚀 Enviar para Cortecloud";
  }
}

window.enviarHistoricoCortecloud = async function (id) {
  try {
    const resp = await apiFetch(`/api/historico/${id}/cortecloud`);
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok) {
      showToast(data.detail || "Erro ao preparar projeto para o Cortecloud.", "error");
      return;
    }
    await abrirModalCortecloud(data);
  } catch (err) {
    showToast(err.message, "error");
  }
};

async function exportarExcel() {
  const rev = state.revisao;
  if (!rev.linhas.length) {
    showToast("Mantenha pelo menos uma peça antes de exportar.", "error");
    return;
  }
  const fornecedores = Array.from(rev.fornecedoresSelecionados);
  if (!fornecedores.length) {
    showToast("Selecione ao menos uma fábrica em 'Exportar para:'.", "error");
    return;
  }

  const btn = $("#btn-exportar-excel");
  btn.disabled = true;
  btn.textContent = "⏳ Gerando Excel...";

  try {
    const resp = await apiFetch("/api/exportar", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        cliente: rev.cliente,
        ambiente: rev.ambiente,
        nome_xml: rev.nomeXml,
        fornecedores,
        colunas: rev.colunas,
        linhas: rev.linhas.map((l) => l.valores),
      }),
    });
    if (!resp.ok) {
      const d = await resp.json().catch(() => ({}));
      showToast(d.detail || "Erro ao exportar Excel.", "error");
      return;
    }

    await salvarBlobDeResposta(resp, "plano_de_corte.xlsx");
    showToast("Excel exportado e salvo no histórico do servidor!", "success");
    $("#step-revisao").classList.add("hidden");
    $("#step-config").classList.remove("hidden");
    limparNovoProjeto();
    mudarAba("inicio");
  } catch (err) {
    showToast(err.message, "error");
  } finally {
    btn.disabled = false;
    btn.textContent = "💾 Exportar e Baixar Excel";
  }
}

// --- Administração de Empresas (Superadmin) -------------------------------

function badgeStatusEmpresa(st) {
  if (st === "aprovada") return '<span class="pill pill-ok">Aprovada</span>';
  if (st === "pendente") return '<span class="pill pill-warn">⏳ Pendente</span>';
  if (st === "suspensa") return '<span class="pill pill-off">Suspensa</span>';
  if (st === "rejeitada") return '<span class="pill pill-off">Recusada</span>';
  return `<span class="pill pill-neutral">${escapeHtml(st)}</span>`;
}

async function carregarEmpresasAdmin(apenasBadge = false) {
  try {
    const params = new URLSearchParams();
    if (!apenasBadge && state.empStatusFiltro) {
      params.set("status_filtro", state.empStatusFiltro);
    }
    const resp = await apiFetch(`/api/admin/empresas?${params.toString()}`);
    const data = await resp.json();
    const empresas = data.empresas || [];
    const pendentes = data.pendentes || 0;

    const badge = $("#badge-pendentes");
    if (pendentes > 0) {
      badge.textContent = String(pendentes);
      badge.classList.remove("hidden");
    } else {
      badge.classList.add("hidden");
    }

    if (!state.empStatusFiltro) {
      state.empresasCache = empresas;
      preencherSelectEmpresas(empresas);
    }

    if (apenasBadge) return;

    const tbody = $("#admin-empresas-tbody");
    if (!empresas.length) {
      tbody.innerHTML =
        '<tr><td colspan="6" class="empty-cell">Nenhuma empresa encontrada.</td></tr>';
      return;
    }

    tbody.innerHTML = empresas
      .map((emp) => {
        let acoes = `<button class="btn btn-blue btn-sm" onclick="verHistoricoEmpresa(${emp.id})" title="Ver histórico desta empresa">📋 Histórico</button> `;
        if (emp.status === "pendente") {
          acoes += `<button class="btn btn-primary btn-sm" onclick="alterarStatusEmpresa(${emp.id}, 'aprovada')">✅ Aprovar</button> `;
          acoes += `<button class="btn btn-danger-outline btn-sm" onclick="alterarStatusEmpresa(${emp.id}, 'rejeitada')">❌ Recusar</button> `;
        } else if (emp.status === "aprovada") {
          acoes += `<button class="btn btn-warn-outline btn-sm" onclick="alterarStatusEmpresa(${emp.id}, 'suspensa')">⏸️ Suspender</button> `;
        } else {
          acoes += `<button class="btn btn-primary btn-sm" onclick="alterarStatusEmpresa(${emp.id}, 'aprovada')">✅ Aprovar</button> `;
        }
        acoes += `<button class="btn btn-danger-outline btn-sm" onclick="excluirEmpresaAdmin(${emp.id}, '${escapeHtml(emp.nome)}')" title="Excluir empresa">🗑️</button>`;

        const contato = [emp.email_contato, emp.telefone].filter(Boolean).join(" · ") || "-";
        return `
          <tr>
            <td>
              <strong>${escapeHtml(emp.nome)}</strong>
              ${emp.cnpj ? `<div class="muted small">CNPJ: ${escapeHtml(emp.cnpj)}</div>` : ""}
            </td>
            <td>
              ${escapeHtml(emp.responsavel_nome || "-")}
              <div class="muted small">${escapeHtml(emp.responsavel_username || "")}</div>
            </td>
            <td>${escapeHtml(contato)}</td>
            <td>${emp.total_usuarios} usuário(s) · ${emp.total_projetos} projeto(s)</td>
            <td>${badgeStatusEmpresa(emp.status)}</td>
            <td class="text-right">${acoes}</td>
          </tr>
        `;
      })
      .join("");
  } catch (err) {
    if (!apenasBadge) {
      $("#admin-empresas-tbody").innerHTML = `<tr><td colspan="6" class="empty-cell">${escapeHtml(err.message)}</td></tr>`;
    }
  }
}

function preencherSelectEmpresas(empresas) {
  const sel = $("#new-user-empresa");
  if (sel) {
    const atual = sel.value;
    sel.innerHTML = '<option value="">Sem empresa (Admin Geral)</option>';
    for (const emp of empresas) {
      const opt = document.createElement("option");
      opt.value = String(emp.id);
      opt.textContent = `${emp.nome} (${emp.status})`;
      sel.appendChild(opt);
    }
    sel.value = atual;
  }

  const selHist = $("#hist-empresa-filtro");
  if (selHist) {
    const atualHist = selHist.value;
    selHist.innerHTML =
      '<option value="">🏢 Todas as empresas</option><option value="0">Admin Geral</option>';
    for (const emp of empresas) {
      const opt = document.createElement("option");
      opt.value = String(emp.id);
      opt.textContent = `${emp.nome} (${emp.total_projetos})`;
      selHist.appendChild(opt);
    }
    selHist.value = atualHist;
  }
}

window.verHistoricoEmpresa = function (empresaId) {
  const selHist = $("#hist-empresa-filtro");
  if (selHist) selHist.value = String(empresaId);
  state.histEscopo = "todos";
  $$("#hist-escopo .seg-btn").forEach((b) =>
    b.classList.toggle("active", b.dataset.escopo === "todos")
  );
  mudarAba("inicio");
};

window.alterarStatusEmpresa = async function (id, novoStatus) {
  try {
    const resp = await apiFetch(`/api/admin/empresas/${id}`, {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ status: novoStatus }),
    });
    const d = await resp.json().catch(() => ({}));
    if (!resp.ok) {
      showToast(d.detail || "Erro ao atualizar empresa.", "error");
      return;
    }
    const msgs = {
      aprovada: "Empresa aprovada! Ela já pode acessar o sistema.",
      rejeitada: "Cadastro da empresa recusado.",
      suspensa: "Acesso da empresa suspenso.",
    };
    showToast(msgs[novoStatus] || "Status atualizado.", "success");
    carregarEmpresasAdmin();
  } catch (err) {
    showToast(err.message, "error");
  }
};

window.excluirEmpresaAdmin = async function (id, nome) {
  if (!confirm(`Excluir permanentemente a empresa '${nome}', seus usuários e histórico?`)) return;
  try {
    const resp = await apiFetch(`/api/admin/empresas/${id}`, { method: "DELETE" });
    if (!resp.ok) {
      const d = await resp.json().catch(() => ({}));
      showToast(d.detail || "Erro ao excluir empresa.", "error");
      return;
    }
    showToast(`Empresa '${nome}' excluída.`, "success");
    carregarEmpresasAdmin();
  } catch (err) {
    showToast(err.message, "error");
  }
};

// --- Administração de Usuários (Empresa Admin + Superadmin) ---------------

function rotuloPerfil(u) {
  if (u.is_superadmin) return "Admin Geral";
  if (u.is_empresa_admin) return "Gestor da Empresa";
  return "Usuário";
}

async function carregarUsuariosAdmin() {
  const tbody = $("#admin-users-tbody");
  const mostrarColEmpresa = Boolean(state.usuario?.is_superadmin);
  if (mostrarColEmpresa && !state.empresasCache.length) {
    await carregarEmpresasAdmin(true);
  }
  try {
    const resp = await apiFetch("/api/empresa/users");
    const data = await resp.json();
    const usuarios = data.usuarios || [];
    tbody.innerHTML = usuarios
      .map((u) => {
        const ehProprio = u.id === state.usuario?.id;
        return `
          <tr>
            <td><strong>${escapeHtml(u.nome)}</strong></td>
            <td>${escapeHtml(u.username)}</td>
            ${mostrarColEmpresa ? `<td>${escapeHtml(u.empresa_nome || "Admin Geral")}</td>` : ""}
            <td>${rotuloPerfil(u)}</td>
            <td><span class="pill ${u.ativo ? "pill-ok" : "pill-off"}">${u.ativo ? "Ativo" : "Inativo"}</span></td>
            <td class="text-right">
              <button class="btn btn-outline btn-sm" onclick="resetarSenhaUsuario(${u.id}, '${escapeHtml(u.username)}')">🔑 Senha</button>
              ${
                ehProprio
                  ? ""
                  : `<button class="btn btn-outline btn-sm" onclick="alternarAtivoUsuario(${u.id}, ${!u.ativo})">${u.ativo ? "Desativar" : "Ativar"}</button>
                     <button class="btn btn-danger-outline btn-sm" onclick="excluirUsuarioAdmin(${u.id}, '${escapeHtml(u.username)}')">🗑️</button>`
              }
            </td>
          </tr>
        `;
      })
      .join("");
  } catch (err) {
    tbody.innerHTML = `<tr><td colspan="${mostrarColEmpresa ? 6 : 5}" class="empty-cell">${escapeHtml(err.message)}</td></tr>`;
  }
}

async function criarUsuarioAdmin(e) {
  e.preventDefault();
  const payload = {
    nome: $("#new-user-nome").value.trim(),
    username: $("#new-user-login").value.trim(),
    password: $("#new-user-pass").value,
    is_admin: $("#new-user-admin").checked,
  };
  if (state.usuario?.is_superadmin) {
    const empVal = $("#new-user-empresa").value;
    if (empVal) payload.empresa_id = parseInt(empVal, 10);
  }
  try {
    const resp = await apiFetch("/api/empresa/users", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok) {
      showToast(data.detail || "Erro ao criar usuário.", "error");
      return;
    }
    $("#form-new-user").reset();
    showToast(`Usuário '${data.usuario.username}' criado!`, "success");
    carregarUsuariosAdmin();
  } catch (err) {
    showToast(err.message, "error");
  }
}

window.alternarAtivoUsuario = async function (id, novoAtivo) {
  try {
    const resp = await apiFetch(`/api/empresa/users/${id}`, {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ ativo: novoAtivo }),
    });
    if (!resp.ok) {
      const d = await resp.json().catch(() => ({}));
      showToast(d.detail || "Erro ao atualizar usuário.", "error");
      return;
    }
    showToast("Status atualizado.", "success");
    carregarUsuariosAdmin();
  } catch (err) {
    showToast(err.message, "error");
  }
};

window.resetarSenhaUsuario = async function (id, username) {
  const nova = prompt(`Digite a nova senha para '${username}' (mínimo 8 caracteres):`);
  if (!nova) return;
  if (nova.trim().length < 8) {
    showToast("A senha deve ter no mínimo 8 caracteres.", "error");
    return;
  }
  try {
    const resp = await apiFetch(`/api/empresa/users/${id}`, {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ password: nova.trim() }),
    });
    if (!resp.ok) {
      const d = await resp.json().catch(() => ({}));
      showToast(d.detail || "Erro ao alterar senha.", "error");
      return;
    }
    showToast(`Senha de '${username}' atualizada!`, "success");
  } catch (err) {
    showToast(err.message, "error");
  }
};

window.excluirUsuarioAdmin = async function (id, username) {
  if (!confirm(`Excluir permanentemente o usuário '${username}' e seus projetos?`)) return;
  try {
    const resp = await apiFetch(`/api/empresa/users/${id}`, { method: "DELETE" });
    if (!resp.ok) {
      const d = await resp.json().catch(() => ({}));
      showToast(d.detail || "Erro ao excluir usuário.", "error");
      return;
    }
    showToast(`Usuário '${username}' excluído.`, "success");
    carregarUsuariosAdmin();
  } catch (err) {
    showToast(err.message, "error");
  }
};

document.addEventListener("DOMContentLoaded", init);
