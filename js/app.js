"use strict";

// ============================================================
// 1. ELEMENTOS DA PÁGINA
// ============================================================

const campoBusca = document.querySelector("#campo-busca");
const filtroSituacao = document.querySelector("#filtro-situacao");
const filtroLocal = document.querySelector("#filtro-local");
const filtroResponsavel = document.querySelector("#filtro-responsavel");
const filtroSupervisor = document.querySelector("#filtro-supervisor");

const corpoFerramentas = document.querySelector("#corpo-ferramentas");
const cartoesResumo = document.querySelector("#cartoes-resumo");
const resultadoBusca = document.querySelector("#resultado-busca");
const legendaTabela = document.querySelector("#legenda-tabela");

// Elementos responsáveis pela paginação.
const itensPorPagina = document.querySelector("#itens-por-pagina");
const botaoPrimeira = document.querySelector("#pagina-primeira");
const botaoAnterior = document.querySelector("#pagina-anterior");
const botaoProxima = document.querySelector("#pagina-proxima");
const botaoUltima = document.querySelector("#pagina-ultima");
const informacaoPaginacao = document.querySelector("#informacao-paginacao");
const botaoExportar = document.querySelector("#botao-exportar");

// Armazena todos os registros recebidos da API.
let ferramentas = [];

// Controla a navegação da tabela.
let paginaAtual = 1;
let quantidadePorPagina = 10;

// ============================================================
// 2. FUNÇÕES AUXILIARES
// ============================================================

// Converte valores para texto e evita erros com campos vazios.
function obterTexto(valor) {
  return String(valor ?? "").trim();
}

// Normaliza textos para comparações.
function normalizar(texto) {
  return obterTexto(texto)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLocaleUpperCase("pt-BR");
}

// Protege o HTML contra caracteres especiais presentes na planilha.
function escaparHTML(valor) {
  return obterTexto(valor).replace(/[&<>"']/g, caractere => {
    const entidades = {
      "&": "&amp;",
      "<": "&lt;",
      ">": "&gt;",
      '"': "&quot;",
      "'": "&#39;"
    };

    return entidades[caractere];
  });
}

// Formata números no padrão brasileiro.
function formatarNumero(numero) {
  return Number(numero || 0).toLocaleString("pt-BR");
}

// Verifica se uma ferramenta possui patrimônio válido.
// Campo vazio e hífen representam ausência de patrimônio.
function possuiPatrimonio(ferramenta) {
  const patrimonio = obterTexto(ferramenta.patrimonio);

  return patrimonio !== "" && patrimonio !== "-";
}

// Retorna uma situação legível, inclusive quando não informada.
function obterSituacao(ferramenta) {
  return obterTexto(ferramenta.situacao) || "NÃO INFORMADA";
}

// Classifica visualmente as situações conhecidas.
function obterClasseSituacao(situacao) {
  const texto = normalizar(situacao);

  if (texto.includes("DISPON")) return "situacao--disponivel";
  if (texto.includes("CAMPO")) return "situacao--campo";
  if (texto.includes("MANUT")) return "situacao--manutencao";

  return "situacao--outra";
}

// ============================================================
// 3. CARREGAMENTO DOS DADOS DA API
// ============================================================

async function carregarFerramentas() {
  try {
    resultadoBusca.textContent = "Carregando inventário...";

    const resposta = await fetch("/api/ferramentas", {
      cache: "no-store"
    });

    if (!resposta.ok) {
      throw new Error(`Erro HTTP ${resposta.status}`);
    }

    const dados = await resposta.json();

    if (!Array.isArray(dados.ferramentas)) {
      throw new Error("A API não retornou uma lista válida de ferramentas.");
    }

    ferramentas = dados.ferramentas;
    paginaAtual = 1;

    // Libera a exportação após o carregamento do inventário.
     if (botaoExportar) {
      botaoExportar.disabled = window.usuarioAtual?.perfil !== "admin";
    }

    // Atualiza os componentes do dashboard.
    atualizarResumo(dados);
    preencherFiltros();
    atualizarTabela();

    if (legendaTabela) {
      legendaTabela.textContent =
        "Dados carregados diretamente da planilha Excel.";
    }

  } catch (erro) {
    console.error("Erro ao carregar ferramentas:", erro);

    if (botaoExportar) botaoExportar.disabled = true;

    cartoesResumo.innerHTML = `
      <article class="cartao cartao--erro">
        <p class="cartao__titulo">Falha ao carregar os dados</p>
        <strong class="cartao__numero">!</strong>
        <p class="cartao__descricao">Verifique o servidor e a API.</p>
      </article>
    `;

    corpoFerramentas.innerHTML = `
      <tr>
        <td colspan="8">Não foi possível carregar as ferramentas.</td>
      </tr>
    `;

    resultadoBusca.textContent = "Erro ao consultar o inventário.";

    atualizarControlesPaginacao(0, 0);
  }
}

// ============================================================
// 4. INDICADORES DO DASHBOARD
// ============================================================

function atualizarResumo(dados) {
  const total = ferramentas.length;

  const comPatrimonio = ferramentas.filter(possuiPatrimonio).length;
  const semPatrimonio = total - comPatrimonio;

  // Agrupa as ferramentas de acordo com a situação da planilha.
  const agrupamento = new Map();

  ferramentas.forEach(ferramenta => {
    const situacao = obterSituacao(ferramenta);
    const chave = normalizar(situacao);

    if (!agrupamento.has(chave)) {
      agrupamento.set(chave, {
        nome: situacao,
        quantidade: 0
      });
    }

    agrupamento.get(chave).quantidade++;
  });

  // Indicadores gerais.
  let html = `
    <article class="cartao">
      <p class="cartao__titulo">Total de ferramentas</p>
      <strong class="cartao__numero">${formatarNumero(total)}</strong>
      <p class="cartao__descricao">Registros encontrados na planilha</p>
    </article>

    <article class="cartao">
      <p class="cartao__titulo">Com patrimônio</p>
      <strong class="cartao__numero">${formatarNumero(comPatrimonio)}</strong>
      <p class="cartao__descricao">Ferramentas identificadas</p>
    </article>

    <article class="cartao">
      <p class="cartao__titulo">Sem patrimônio</p>
      <strong class="cartao__numero">${formatarNumero(semPatrimonio)}</strong>
      <p class="cartao__descricao">Sem identificação patrimonial</p>
    </article>
  `;

  // Indicadores por situação.
  for (const grupo of agrupamento.values()) {
    html += `
      <article class="cartao">
        <p class="cartao__titulo">${escaparHTML(grupo.nome)}</p>
        <strong class="cartao__numero">
          ${formatarNumero(grupo.quantidade)}
        </strong>
        <p class="cartao__descricao">Ferramentas nesta situação</p>
      </article>
    `;
  }

  cartoesResumo.innerHTML = html;
}

// ============================================================
// 5. PREENCHIMENTO AUTOMÁTICO DOS FILTROS
// ============================================================

function preencherFiltros() {
  preencherSelect(
    filtroSituacao,
    ferramentas.map(f => obterSituacao(f)),
    "Todas"
  );

  preencherSelect(
    filtroLocal,
    ferramentas.map(f => obterTexto(f.local) || "NÃO INFORMADO"),
    "Todos"
  );

  preencherSelect(
    filtroResponsavel,
    ferramentas.map(f => obterTexto(f.responsavel) || "NÃO INFORMADO"),
    "Todos"
  );

    if (filtroSupervisor) {
    preencherSelect(
      filtroSupervisor,
      ferramentas.map(f => obterTexto(f.supervisor) || "NÃO INFORMADO"),
      "Todos os supervisores"
    );
  }
}

// Cria opções sem duplicar valores.
function preencherSelect(elemento, valores, textoPadrao) {
  const selecionado = elemento.value;

  const valoresUnicos = [...new Map(
    valores.map(valor => [normalizar(valor), valor])
  ).values()].sort((a, b) => a.localeCompare(b, "pt-BR"));

  elemento.innerHTML = `
    <option value="">${textoPadrao}</option>
    ${valoresUnicos.map(valor => `
      <option value="${escaparHTML(valor)}">
        ${escaparHTML(valor)}
      </option>
    `).join("")}
  `;

  // Mantém a seleção anterior, se ainda existir.
  if (valoresUnicos.some(valor => valor === selecionado)) {
    elemento.value = selecionado;
  }
}

// ============================================================
// 6. PESQUISA E FILTROS
// ============================================================

function atualizarTabela() {
  // Reinicia a paginação quando a pesquisa ou algum filtro muda.
  paginaAtual = 1;

  // Usa a mesma filtragem da navegação e da exportação.
  renderizarTabela(obterFerramentasFiltradas());
}

// ============================================================
// 7. RENDERIZAÇÃO DA TABELA COM PAGINAÇÃO
// ============================================================

function renderizarTabela(lista) {
  const totalEncontrado = lista.length;

  const totalPaginas = Math.ceil(totalEncontrado / quantidadePorPagina);

  if (totalPaginas === 0) {
    paginaAtual = 1;
  } else if (paginaAtual > totalPaginas) {
    paginaAtual = totalPaginas;
  }

  const indiceInicial = (paginaAtual - 1) * quantidadePorPagina;
  const indiceFinal = Math.min(
    indiceInicial + quantidadePorPagina,
    totalEncontrado
  );

  const ferramentasDaPagina = lista.slice(indiceInicial, indiceFinal);

  if (ferramentasDaPagina.length === 0) {
    corpoFerramentas.innerHTML = `
      <tr>
        <td colspan="8">Nenhuma ferramenta encontrada.</td>
      </tr>
    `;
  } else {
        const ehAdmin = window.usuarioAtual?.perfil === "admin";

    corpoFerramentas.innerHTML = ferramentasDaPagina.map(ferramenta => {
      const situacao = obterSituacao(ferramenta);
      const classe = obterClasseSituacao(situacao);
      const itemEscapado = escaparHTML(ferramenta.item);

      return `
        <tr>
          <td>${itemEscapado}</td>
          <td>${escaparHTML(ferramenta.patrimonio || "-")}</td>
          <td>${escaparHTML(ferramenta.descricao)}</td>
          <td>
            <span class="situacao ${classe}">
              ${escaparHTML(situacao)}
            </span>
          </td>
          <td>${escaparHTML(ferramenta.local || "-")}</td>
          <td>${escaparHTML(ferramenta.responsavel || "-")}</td>
          <td>${escaparHTML(ferramenta.supervisor || "-")}</td>
          <td class="acoes-celula">
            <button
              type="button"
              class="btn-tabela btn-tabela--editar"
              data-acao="editar"
              data-item="${itemEscapado}"
            >
              Editar
            </button>
            ${ehAdmin ? `
              <button
                type="button"
                class="btn-tabela btn-tabela--excluir"
                data-acao="excluir"
                data-item="${itemEscapado}"
              >
                Excluir
              </button>
            ` : ""}
          </td>
        </tr>
      `;
    }).join("");
  }

  if (totalEncontrado === 0) {
    resultadoBusca.textContent = "Nenhuma ferramenta encontrada.";
  } else {
    resultadoBusca.textContent =
      `Exibindo ${formatarNumero(indiceInicial + 1)}–${formatarNumero(indiceFinal)} de ${formatarNumero(totalEncontrado)} ferramentas encontradas.`;
  }

  atualizarControlesPaginacao(totalPaginas, totalEncontrado);
}

// ============================================================
// 8. CONTROLES DA PAGINAÇÃO
// ============================================================

function atualizarControlesPaginacao(totalPaginas, totalEncontrado) {
  const possuiResultados = totalEncontrado > 0;

  // Exibe a página atual e o total de páginas.
  informacaoPaginacao.textContent =
    `Página ${paginaAtual} de ${Math.max(totalPaginas, 1)}`;

  // Desabilita os botões quando não há páginas ou quando
  // o usuário já está no início ou no fim da navegação.
  botaoPrimeira.disabled = !possuiResultados || paginaAtual === 1;
  botaoAnterior.disabled = !possuiResultados || paginaAtual === 1;

  botaoProxima.disabled =
    !possuiResultados || paginaAtual >= totalPaginas;

  botaoUltima.disabled =
    !possuiResultados || paginaAtual >= totalPaginas;
}

// ============================================================
// 9. EVENTOS DOS FILTROS E DA PAGINAÇÃO
// ============================================================

// Atualiza a pesquisa quando o usuário digita.
campoBusca.addEventListener("input", atualizarTabela);

// Atualiza a pesquisa quando um filtro é alterado.
filtroSituacao.addEventListener("change", atualizarTabela);
filtroLocal.addEventListener("change", atualizarTabela);
filtroResponsavel.addEventListener("change", atualizarTabela);
filtroSupervisor?.addEventListener("change", atualizarTabela);

// Altera a quantidade de registros exibidos por página.
itensPorPagina.addEventListener("change", () => {
  quantidadePorPagina = Number(itensPorPagina.value);
  paginaAtual = 1;

  atualizarTabela();
});

// Navega para a primeira página.
botaoPrimeira.addEventListener("click", () => {
  paginaAtual = 1;
  atualizarTabelaSemReiniciarPagina();
});

// Navega para a página anterior.
botaoAnterior.addEventListener("click", () => {
  if (paginaAtual > 1) {
    paginaAtual--;
    atualizarTabelaSemReiniciarPagina();
  }
});

// Navega para a próxima página.
botaoProxima.addEventListener("click", () => {
  paginaAtual++;
  atualizarTabelaSemReiniciarPagina();
});

// Navega para a última página.
botaoUltima.addEventListener("click", () => {
  const totalEncontrado = obterFerramentasFiltradas().length;

  paginaAtual = Math.max(
    Math.ceil(totalEncontrado / quantidadePorPagina),
    1
  );

  atualizarTabelaSemReiniciarPagina();
});

// ============================================================
// 10. NAVEGAÇÃO SEM REINICIAR A PÁGINA ATUAL
// ============================================================

// Retorna os registros que correspondem aos filtros atuais.
// Essa função é usada pela navegação para não voltar à página 1.

function obterFerramentasFiltradas() {
  const termo = normalizar(campoBusca.value);

  const situacaoSelecionada = normalizar(filtroSituacao.value);
  const localSelecionado = normalizar(filtroLocal.value);
  const responsavelSelecionado = normalizar(filtroResponsavel.value);
  const supervisorSelecionado = normalizar(filtroSupervisor?.value);

  // Identifica se a pesquisa contém somente números.
  const pesquisaNumerica = /^\d+$/.test(termo);

  return ferramentas.filter(ferramenta => {
    const patrimonio = normalizar(ferramenta.patrimonio);

    let correspondeBusca;

    if (termo === "") {
      correspondeBusca = true;

    } else if (pesquisaNumerica) {
      // Pesquisa numérica: considera exclusivamente o patrimônio.
      // Não pesquisa item, descrição ou outros campos.
      correspondeBusca = patrimonio === termo;

    } else {
      // Pesquisa textual: procura nos campos disponíveis.
      const textoCompleto = normalizar([
        ferramenta.item,
        ferramenta.patrimonio,
        ferramenta.descricao,
        ferramenta.ordemCompra,
        ferramenta.situacao,
        ferramenta.local,
        ferramenta.responsavel,
        ferramenta.supervisor
      ].join(" "));

      correspondeBusca = textoCompleto.includes(termo);
    }

    const correspondeSituacao =
      !situacaoSelecionada ||
      normalizar(obterSituacao(ferramenta)) === situacaoSelecionada;

    const correspondeLocal =
      !localSelecionado ||
      normalizar(obterTexto(ferramenta.local) || "NÃO INFORMADO") === localSelecionado;

    const correspondeResponsavel =
      !responsavelSelecionado ||
      normalizar(obterTexto(ferramenta.responsavel) || "NÃO INFORMADO") === responsavelSelecionado;

    const correspondeSupervisor =
      !supervisorSelecionado ||
      normalizar(obterTexto(ferramenta.supervisor) || "NÃO INFORMADO") === supervisorSelecionado;


    return (
      correspondeBusca &&
      correspondeSituacao &&
      correspondeLocal &&
      correspondeResponsavel &&
      correspondeSupervisor
    );
  });
}

// ============================================================
// 11. EXPORTAÇÃO DO INVENTÁRIO PARA EXCEL
// ============================================================

async function exportarExcel() {
  if (window.usuarioAtual?.perfil !== "admin") {
    return;
  }
  
  try {
    // Recupera todos os registros que atendem à pesquisa e aos filtros.
    // A paginação não é aplicada aqui: o relatório inclui todas as páginas.
    const registros = obterFerramentasFiltradas();

    if (registros.length === 0) {
      alert("Não existem ferramentas para exportar com os filtros atuais.");
      return;
    }

    // ExcelJS é carregado pelo HTML antes deste arquivo JavaScript.
    if (typeof ExcelJS === "undefined") {
      throw new Error(
        "A biblioteca ExcelJS não foi carregada. Verifique a conexão com a internet e a inclusão do script no index.html."
      );
    }

    const workbook = new ExcelJS.Workbook();

    workbook.creator = "Sistema de Almoxarifado";
    workbook.subject = "Relatório de ferramentas cadastradas";
    workbook.title = "Inventário de Ferramentas";
    workbook.created = new Date();

    const worksheet = workbook.addWorksheet("Inventário", {
      views: [{ state: "frozen", ySplit: 1 }]
    });

    // Define as colunas que serão incluídas no relatório.
    worksheet.columns = [
      { header: "Item", key: "item", width: 12 },
      { header: "Patrimônio", key: "patrimonio", width: 18 },
      { header: "Descrição", key: "descricao", width: 42 },
      { header: "Ordem de Compra", key: "ordemCompra", width: 20 },
      { header: "Situação", key: "situacao", width: 22 },
      { header: "Local", key: "local", width: 28 },
      { header: "Responsável", key: "responsavel", width: 30 },
      { header: "Supervisor", key: "supervisor", width: 30 }
    ];

    // Mantém patrimônios como texto para preservar zeros à esquerda e hífens.
    registros.forEach(ferramenta => {
      worksheet.addRow({
        item: obterTexto(ferramenta.item),
        patrimonio: obterTexto(ferramenta.patrimonio) || "-",
        descricao: obterTexto(ferramenta.descricao),
        ordemCompra: obterTexto(ferramenta.ordemCompra),
        situacao: obterSituacao(ferramenta),
        local: obterTexto(ferramenta.local) || "-",
        responsavel: obterTexto(ferramenta.responsavel) || "-",
        supervisor: obterTexto(ferramenta.supervisor) || "-"
      });
    });

    // Formata o cabeçalho do relatório.
    const cabecalho = worksheet.getRow(1);

    cabecalho.font = {
      bold: true,
      color: { argb: "FFFFFFFF" }
    };

    cabecalho.fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FF176B45" }
    };

    cabecalho.alignment = {
      vertical: "middle",
      horizontal: "center"
    };

    cabecalho.height = 25;

    // Ativa os filtros no cabeçalho e mantém a primeira linha fixa.
    worksheet.autoFilter = {
      from: "A1",
      to: "H1"
    };

    // Alinha os dados verticalmente e permite quebra de linha nas descrições.
    worksheet.eachRow((linha, numeroLinha) => {
      if (numeroLinha > 1) {
        linha.alignment = {
          vertical: "middle",
          wrapText: true
        };
      }
    });

    const conteudo = await workbook.xlsx.writeBuffer();

    const arquivo = new Blob([conteudo], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    });

    // Gera um nome único com data e horário locais.
    const agora = new Date();

    const data = agora.toLocaleDateString("pt-BR").replace(/\//g, "-");

    const horario = agora.toTimeString().slice(0, 8).replace(/:/g, "-");

    const nomeArquivo = `inventario-ferramentas-${data}-${horario}.xlsx`;

    // Inicia o download do arquivo gerado.
    const url = URL.createObjectURL(arquivo);

    const link = document.createElement("a");

    link.href = url;
    link.download = nomeArquivo;

    document.body.appendChild(link);

    link.click();
    link.remove();

    // Libera a URL temporária após o navegador iniciar o download.
    setTimeout(() => URL.revokeObjectURL(url), 1000);

    console.info(`${registros.length} ferramentas exportadas para ${nomeArquivo}.`);

  } catch (erro) {
    console.error("Erro ao exportar Excel:", erro);

    alert(
      "Não foi possível gerar o relatório Excel. Verifique a conexão com a internet e o console do navegador."
    );
  }
}

// Registra o evento do botão, caso ele exista no HTML.
if (botaoExportar) {
  botaoExportar.addEventListener("click", exportarExcel);
  botaoExportar.disabled = true;
}

// Atualiza a tabela preservando a página escolhida na navegação.
function atualizarTabelaSemReiniciarPagina() {
  renderizarTabela(obterFerramentasFiltradas());
}

// ============================================================
// 13. AUTENTICAÇÃO E ÁREA ADMINISTRATIVA
// ============================================================

const telaLogin = document.querySelector("#tela-login");
const conteudoSistema = document.querySelector("#conteudo-sistema");
const formLogin = document.querySelector("#form-login");
const loginErro = document.querySelector("#login-erro");
const btnEntrar = document.querySelector("#btn-entrar");

const nomeUsuarioLogado = document.querySelector("#nome-usuario-logado");
const badgePerfilUsuario = document.querySelector("#badge-perfil-usuario");
const btnAbrirAdmin = document.querySelector("#btn-abrir-admin");
const btnSair = document.querySelector("#btn-sair");

const modalAdmin = document.querySelector("#modal-admin");
const btnFecharAdmin = document.querySelector("#btn-fechar-admin");
const formNovoUsuario = document.querySelector("#form-novo-usuario");
const adminFeedback = document.querySelector("#admin-feedback");
const listaUsuarios = document.querySelector("#lista-usuarios");

function exibirSistemaParaUsuario(usuario) {
  window.usuarioAtual = usuario;
  telaLogin.hidden = true;
  conteudoSistema.hidden = false;
  nomeUsuarioLogado.textContent = usuario.login;
  badgePerfilUsuario.textContent = usuario.perfil;

  btnAbrirAdmin.hidden = usuario.perfil !== "admin";
  // Expõe a função para ser chamada somente após a validação de login pelo login.js
  atualizarPermissoesInterface(usuario);
  carregarFerramentas();
}

function exibirTelaLogin() {
  conteudoSistema.hidden = true;
  telaLogin.hidden = false;
  loginErro.hidden = true;
  formLogin.reset();
}

async function verificarSessao() {
  try {
    const resposta = await fetch("/api/sessao", { cache: "no-store" });

    if (!resposta.ok) {
      exibirTelaLogin();
      return;
    }

    const usuario = await resposta.json();
    exibirSistemaParaUsuario(usuario);
  } catch {
    exibirTelaLogin();
  }
}

formLogin.addEventListener("submit", async evento => {
  evento.preventDefault();
  loginErro.hidden = true;
  btnEntrar.disabled = true;

  const login = document.querySelector("#login-usuario").value.trim();
  const senha = document.querySelector("#login-senha").value;

  try {
    const resposta = await fetch("/api/login", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ login, senha })
    });

    const dados = await resposta.json();

    if (!resposta.ok) {
      loginErro.textContent = dados.erro || "Não foi possível entrar.";
      loginErro.hidden = false;
      return;
    }

    exibirSistemaParaUsuario(dados);
  } catch {
    loginErro.textContent = "Erro de conexão com o servidor.";
    loginErro.hidden = false;
  } finally {
    btnEntrar.disabled = false;
  }
});

btnSair.addEventListener("click", async () => {
  await fetch("/api/logout", { method: "POST" });
  exibirTelaLogin();
});

async function carregarListaUsuarios() {
  listaUsuarios.innerHTML = "<li>Carregando...</li>";

  try {
    const resposta = await fetch("/api/admin/usuarios", { cache: "no-store" });
    if (!resposta.ok) throw new Error();

    const { usuarios } = await resposta.json();

    listaUsuarios.innerHTML = usuarios
      .map(
        u => `
        <li>
          <span>${escaparHTML(u.login)}</span>
          <strong>${escaparHTML(u.perfil)}</strong>
        </li>
      `
      )
      .join("");
  } catch {
    listaUsuarios.innerHTML = "<li>Erro ao carregar usuários.</li>";
  }
}

btnAbrirAdmin.addEventListener("click", () => {
  adminFeedback.hidden = true;
  modalAdmin.showModal();
  carregarListaUsuarios();
});

btnFecharAdmin.addEventListener("click", () => {
  modalAdmin.close();
});

formNovoUsuario.addEventListener("submit", async evento => {
  evento.preventDefault();
  adminFeedback.hidden = true;

  const login = document.querySelector("#novo-login").value.trim();
  const senha = document.querySelector("#nova-senha").value;
  const perfil = document.querySelector("#novo-perfil").value;

  try {
    const resposta = await fetch("/api/admin/usuarios", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ login, senha, perfil })
    });

    const dados = await resposta.json();

    if (!resposta.ok) {
      adminFeedback.textContent = dados.erro || "Erro ao criar usuário.";
      adminFeedback.style.color = "#b42318";
      adminFeedback.hidden = false;
      return;
    }

    adminFeedback.textContent = "Usuário criado com sucesso.";
    adminFeedback.style.color = "#176b45";
    adminFeedback.hidden = false;
    formNovoUsuario.reset();
    carregarListaUsuarios();
  } catch {
    adminFeedback.textContent = "Erro de conexão ao criar usuário.";
    adminFeedback.style.color = "#b42318";
    adminFeedback.hidden = false;
  }
});

// Inicializa verificando se já existe sessão ativa.
verificarSessao();

// ============================================================
// 12. EDIÇÃO, CRIAÇÃO E EXCLUSÃO DE FERRAMENTAS
// ============================================================

const btnNovaFerramenta = document.querySelector("#btn-nova-ferramenta");
const modalFerramenta = document.querySelector("#modal-ferramenta");
const modalFerramentaTitulo = document.querySelector("#modal-ferramenta-titulo");
const btnFecharFerramenta = document.querySelector("#btn-fechar-ferramenta");
const formFerramenta = document.querySelector("#form-ferramenta");
const grupoAdminCampos = document.querySelector("#grupo-admin-campos");
const ferramentaFeedback = document.querySelector("#ferramenta-feedback");
const btnSalvarFerramenta = document.querySelector("#btn-salvar-ferramenta");

const inputItem = document.querySelector("#ferramenta-item");
const inputPatrimonio = document.querySelector("#ferramenta-patrimonio");
const inputSituacao = document.querySelector("#ferramenta-situacao");
const inputLocal = document.querySelector("#ferramenta-local");
const inputResponsavel = document.querySelector("#ferramenta-responsavel");
const inputDescricao = document.querySelector("#ferramenta-descricao");
const inputOrdemCompra = document.querySelector("#ferramenta-ordem-compra");
const inputSupervisor = document.querySelector("#ferramenta-supervisor");
const listaLocaisPadrao = document.querySelector("#lista-locais-padrao");
const listaResponsaveisPadrao = document.querySelector("#lista-responsaveis-padrao");
const listaSupervisoresPadrao = document.querySelector("#lista-supervisores-padrao");


const LOCAIS_PADRAO = [
  "Almoxarifado Central",
  "Oficina",
  "Obra",
  "Manutenção Externa"
];

const RESPONSAVEIS_PADRAO = [
  "Almoxarifado"
];

const SUPERVISORES_PADRAO = [];

let modoModalFerramenta = "editar";
let itemEmEdicao = "";

function atualizarPermissoesInterface(usuario) {
  const ehAdmin = usuario?.perfil === "admin";
  if (btnNovaFerramenta) {
    btnNovaFerramenta.hidden = !ehAdmin;
  }

  if (botaoExportar) {
    botaoExportar.hidden = !ehAdmin;
  }
}

let opcoesLocais = [];
let opcoesResponsaveis = [];
let opcoesSupervisores = [];

function extrairOpcoesUnicas(valoresPadrao, extrairValor) {
  const mapaValores = new Map();

  [...valoresPadrao, ...ferramentas.map(extrairValor)].forEach(valor => {
    const texto = obterTexto(valor);
    if (!texto || texto === "-") return;

    const chave = normalizar(texto);
    if (!mapaValores.has(chave)) {
      mapaValores.set(chave, texto);
    }
  });

  return [...mapaValores.values()].sort((a, b) =>
    a.localeCompare(b, "pt-BR")
  );
}

function preencherDatalistsModal() {
  opcoesLocais = extrairOpcoesUnicas(LOCAIS_PADRAO, f => f.local);
  opcoesResponsaveis = extrairOpcoesUnicas(RESPONSAVEIS_PADRAO, f => f.responsavel);
  opcoesSupervisores = extrairOpcoesUnicas(SUPERVISORES_PADRAO, f => f.supervisor);
}

function configurarCombobox(input, listaEl, obterOpcoes) {
  if (!input || !listaEl) return;

  let indiceAtivo = -1;

  function fecharLista() {
    listaEl.hidden = true;
    indiceAtivo = -1;
  }

  function renderizarOpcoes(filtrar = true) {
    const opcoes = obterOpcoes();
    const termo = filtrar ? normalizar(input.value) : "";

    const filtradas = termo
      ? opcoes.filter(op => normalizar(op).includes(termo))
      : opcoes;

    if (filtradas.length === 0) {
      const textoDigitado = obterTexto(input.value);
      listaEl.innerHTML = textoDigitado
        ? `<li class="combobox__vazio">Novo valor: "${escaparHTML(textoDigitado)}"</li>`
        : `<li class="combobox__vazio">Nenhuma opção cadastrada</li>`;
    } else {
      listaEl.innerHTML = filtradas
        .map(
          (opcao, idx) =>
            `<li class="combobox__item" data-index="${idx}" data-valor="${escaparHTML(opcao)}">${escaparHTML(opcao)}</li>`
        )
        .join("");
    }

    indiceAtivo = -1;
    listaEl.hidden = false;
  }

  input.addEventListener("focus", () => renderizarOpcoes(false));
  input.addEventListener("click", () => renderizarOpcoes(false));
  input.addEventListener("input", () => renderizarOpcoes(true));

  input.addEventListener("keydown", evento => {
    if (listaEl.hidden) return;

    const itens = [...listaEl.querySelectorAll(".combobox__item")];
    if (itens.length === 0) return;

    if (evento.key === "ArrowDown") {
      evento.preventDefault();
      indiceAtivo = (indiceAtivo + 1) % itens.length;
    } else if (evento.key === "ArrowUp") {
      evento.preventDefault();
      indiceAtivo = (indiceAtivo - 1 + itens.length) % itens.length;
    } else if (evento.key === "Enter" && indiceAtivo >= 0) {
      evento.preventDefault();
      input.value = itens[indiceAtivo].dataset.valor;
      fecharLista();
      return;
    } else if (evento.key === "Escape" || evento.key === "Tab") {
      fecharLista();
      return;
    } else {
      return;
    }

    itens.forEach((item, idx) => {
      item.classList.toggle("combobox__item--ativo", idx === indiceAtivo);
    });
    itens[indiceAtivo]?.scrollIntoView({ block: "nearest" });
  });

  // mousedown dispara antes do blur, garantindo que o clique selecione a opção.
  listaEl.addEventListener("mousedown", evento => {
    const item = evento.target.closest(".combobox__item");
    if (!item) return;

    evento.preventDefault();
    input.value = item.dataset.valor;
    fecharLista();
  });

  input.addEventListener("blur", () => {
    setTimeout(fecharLista, 120);
  });
}

configurarCombobox(inputLocal, listaLocaisPadrao, () => opcoesLocais);
configurarCombobox(inputResponsavel, listaResponsaveisPadrao, () => opcoesResponsaveis);
configurarCombobox(inputSupervisor, listaSupervisoresPadrao, () => opcoesSupervisores);

function selecionarSituacaoNoModal(situacaoAtual) {
  // Remove opção temporária de edição anterior, se existir.
  inputSituacao.querySelector('option[data-temporaria="true"]')?.remove();

  const texto = obterTexto(situacaoAtual);
  if (!texto) {
    inputSituacao.value = "";
    return;
  }

  const chave = normalizar(texto);
  const opcaoExistente = [...inputSituacao.options].find(
    opt => opt.value && normalizar(opt.value) === chave
  );

  if (opcaoExistente) {
    inputSituacao.value = opcaoExistente.value;
  } else {
    // Preserva valores antigos da planilha caso ainda não estejam no padrão fixo.
    const opcaoExtra = document.createElement("option");
    opcaoExtra.value = texto;
    opcaoExtra.textContent = texto;
    opcaoExtra.dataset.temporaria = "true";
    inputSituacao.appendChild(opcaoExtra);
    inputSituacao.value = texto;
  }
}

function obterProximoNumeroItem() {
  const numerosExistentes = new Set();

  ferramentas.forEach(ferramenta => {
    const numero = Number(String(ferramenta.item ?? "").trim());
    if (Number.isInteger(numero) && numero > 0) {
      numerosExistentes.add(numero);
    }
  });

  let proximo = 1;
  while (numerosExistentes.has(proximo)) {
    proximo += 1;
  }

  return String(proximo);
}


function itemJaExiste(numeroItem) {
  const valorLimpo = String(numeroItem ?? "").trim();
  if (!valorLimpo) return false;

  const numeroDigitado = Number(valorLimpo);

  return ferramentas.some(ferramenta => {
    const itemAtual = String(ferramenta.item ?? "").trim();
    if (!itemAtual) return false;

    if (Number.isInteger(numeroDigitado) && Number.isInteger(Number(itemAtual))) {
      return Number(itemAtual) === numeroDigitado;
    }

    return normalizar(itemAtual) === normalizar(valorLimpo);
  });
}

function patrimonioJaExiste(numeroPatrimonio) {
  const valorLimpo = String(numeroPatrimonio ?? "").trim();
  if (!valorLimpo || valorLimpo === "-") return false;

  const numeroDigitado = Number(valorLimpo);

  return ferramentas.some(ferramenta => {
    const patrimonioAtual = String(ferramenta.patrimonio ?? "").trim();
    if (!patrimonioAtual || patrimonioAtual === "-") return false;

    if (Number.isInteger(numeroDigitado) && Number.isInteger(Number(patrimonioAtual))) {
      return Number(patrimonioAtual) === numeroDigitado;
    }

    return normalizar(patrimonioAtual) === normalizar(valorLimpo);
  });
}

function validarDuplicidadeCriacao() {
  if (modoModalFerramenta !== "criar") return true;

  const itemDigitado = inputItem.value.trim();
  const patrimonioDigitado = inputPatrimonio.value.trim();

  if (itemJaExiste(itemDigitado)) {
    ferramentaFeedback.textContent = `O item "${itemDigitado}" já está cadastrado. Escolha outro número.`;
    ferramentaFeedback.style.color = "#b91c1c";
    ferramentaFeedback.hidden = false;
    btnSalvarFerramenta.disabled = true;
    return false;
  }

  if (patrimonioJaExiste(patrimonioDigitado)) {
    ferramentaFeedback.textContent = `O patrimônio "${patrimonioDigitado}" já está cadastrado em outra ferramenta.`;
    ferramentaFeedback.style.color = "#b91c1c";
    ferramentaFeedback.hidden = false;
    btnSalvarFerramenta.disabled = true;
    return false;
  }

  ferramentaFeedback.hidden = true;
  btnSalvarFerramenta.disabled = false;
  return true;
}

inputItem?.addEventListener("input", validarDuplicidadeCriacao);
inputPatrimonio?.addEventListener("input", validarDuplicidadeCriacao);

function abrirModalCriacao() {
  modoModalFerramenta = "criar";
  itemEmEdicao = "";
  modalFerramentaTitulo.textContent = "Nova Ferramenta";
  btnSalvarFerramenta.textContent = "Cadastrar Ferramenta";

  formFerramenta.reset();
  inputItem.value = obterProximoNumeroItem();
  inputItem.readOnly = false;
  btnSalvarFerramenta.disabled = false;
  grupoAdminCampos.hidden = false;
  ferramentaFeedback.hidden = true;

  preencherDatalistsModal();
  selecionarSituacaoNoModal("Disponível");

  modalFerramenta.showModal();
}

function abrirModalEdicao(item) {
  const ferramenta = ferramentas.find(f => obterTexto(f.item) === item);
  if (!ferramenta) return;

  const ehAdmin = window.usuarioAtual?.perfil === "admin";

  modoModalFerramenta = "editar";
  itemEmEdicao = item;
  modalFerramentaTitulo.textContent = `Editar Item ${item}`;
  btnSalvarFerramenta.textContent = "Salvar Alterações";
  btnSalvarFerramenta.disabled = false;

  inputItem.value = ferramenta.item || "";
  inputItem.readOnly = true;
  inputPatrimonio.value = ferramenta.patrimonio || "";
  preencherDatalistsModal();
  selecionarSituacaoNoModal(ferramenta.situacao);
  inputLocal.value = ferramenta.local || "";
  inputResponsavel.value = ferramenta.responsavel || "";
  inputSupervisor.value = ferramenta.supervisor || "";

  grupoAdminCampos.hidden = !ehAdmin;
  if (ehAdmin) {
    inputDescricao.value = ferramenta.descricao || "";
    inputOrdemCompra.value = ferramenta.ordemCompra || "";
    
  }

  ferramentaFeedback.hidden = true;
  modalFerramenta.showModal();
}

async function excluirFerramenta(item) {
  if (window.usuarioAtual?.perfil !== "admin") return;

  const confirmou = window.confirm(
    `Tem certeza que deseja excluir o item ${item}? Esta ação será registrada no histórico.`
  );
  if (!confirmou) return;

  try {
    const resposta = await fetch(
      `/api/ferramentas/${encodeURIComponent(item)}`,
      { method: "DELETE" }
    );

    const dados = await resposta.json();

    if (!resposta.ok) {
      alert(dados.erro || "Não foi possível excluir o item.");
      return;
    }

    await carregarFerramentas();
  } catch {
    alert("Erro de conexão ao tentar excluir o item.");
  }
}

btnNovaFerramenta?.addEventListener("click", abrirModalCriacao);
btnFecharFerramenta?.addEventListener("click", () => modalFerramenta.close());

corpoFerramentas.addEventListener("click", evento => {
  const botao = evento.target.closest("button[data-acao]");
  if (!botao) return;

  const acao = botao.dataset.acao;
  const item = botao.dataset.item;

  if (acao === "editar") {
    abrirModalEdicao(item);
  } else if (acao === "excluir") {
    excluirFerramenta(item);
  }
});

formFerramenta?.addEventListener("submit", async evento => {
  evento.preventDefault();
  ferramentaFeedback.hidden = true;

  if (modoModalFerramenta === "criar") {
    const itemDigitado = inputItem.value.trim();

    if (!itemDigitado) {
      ferramentaFeedback.textContent = "Informe o número do item.";
      ferramentaFeedback.style.color = "#b91c1c";
      ferramentaFeedback.hidden = false;
      inputItem.focus();
      return;
    }

    if (!validarDuplicidadeCriacao()) {
      if (patrimonioJaExiste(inputPatrimonio.value.trim())) {
        inputPatrimonio.focus();
      } else {
        inputItem.focus();
      }
      return;
    }
  }

  btnSalvarFerramenta.disabled = true;
  btnSalvarFerramenta.textContent = "Salvando...";
  // ... restante da função igual

  const ehAdmin = window.usuarioAtual?.perfil === "admin";

  const payload = {
    patrimonio: inputPatrimonio.value.trim(),
    situacao: inputSituacao.value.trim(),
    local: inputLocal.value.trim(),
    responsavel: inputResponsavel.value.trim(),
    supervisor: inputSupervisor.value.trim()
  };

  if (ehAdmin) {
    payload.descricao = inputDescricao.value.trim();
    payload.ordemCompra = inputOrdemCompra.value.trim();
  }

  try {
    let url = `/api/ferramentas/${encodeURIComponent(itemEmEdicao)}`;
    let method = "PATCH";

    if (modoModalFerramenta === "criar") {
      url = "/api/ferramentas";
      method = "POST";
      payload.item = inputItem.value.trim();
    }

    const resposta = await fetch(url, {
      method,
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload)
    });

    const dados = await resposta.json();

    if (!resposta.ok) {
      ferramentaFeedback.textContent = dados.erro || "Erro ao salvar.";
      ferramentaFeedback.style.color = "#b91c1c";
      ferramentaFeedback.hidden = false;
      return;
    }

    modalFerramenta.close();
    await carregarFerramentas();
  } catch {
    ferramentaFeedback.textContent = "Erro de conexão ao salvar.";
    ferramentaFeedback.style.color = "#b91c1c";
    ferramentaFeedback.hidden = false;
  } finally {
    btnSalvarFerramenta.disabled = false;
    btnSalvarFerramenta.textContent =
      modoModalFerramenta === "criar"
        ? "Cadastrar Ferramenta"
        : "Salvar Alterações";
  }
});

window.carregarFerramentas = carregarFerramentas;
window.atualizarPermissoesInterface = atualizarPermissoesInterface;