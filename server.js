// ============================================================
// 1. IMPORTAÇÕES
// ============================================================

// Recursos nativos do Node.js.
import { createServer } from "node:http";
import { readFile } from "node:fs/promises";
import { fileURLToPath } from "node:url";
import { extname, relative, resolve, sep } from "node:path";

// Biblioteca para leitura e escrita de arquivos Excel.
import ExcelJS from "exceljs";

// Autenticação, sessões e permissões.
import {
  criarSessao,
  obterSessao,
  encerrarSessao,
  lerCookie,
  montarCookieSessao,
  verificarSenha,
  camposNaoPermitidos
} from "./lib/autenticacao.js";

// ============================================================
// 2. CONFIGURAÇÕES DO SERVIDOR
// ============================================================

// Diretório principal do projeto.
const diretorioProjeto = resolve(
  fileURLToPath(new URL(".", import.meta.url))
);

// Porta definida pelo ambiente de hospedagem.
const porta = Number(process.env.PORT || 3000);

// Configurações do Supabase.
const supabaseUrl = process.env.SUPABASE_URL?.replace(/\/+$/, "");
const supabaseSecretKey = process.env.SUPABASE_SECRET_KEY;
const supabaseBucket = process.env.SUPABASE_BUCKET;
const supabaseArquivo = process.env.SUPABASE_FILE;

// Verifica quantas configurações do Supabase foram informadas.
const configuracoesSupabase = [
  supabaseUrl,
  supabaseSecretKey,
  supabaseBucket,
  supabaseArquivo
];

const quantidadeConfiguracoes = configuracoesSupabase.filter(Boolean).length;

// Se alguma variável foi informada, todas devem estar configuradas.
if (
  quantidadeConfiguracoes > 0 &&
  quantidadeConfiguracoes !== configuracoesSupabase.length
) {
  throw new Error(
    "Configuração incompleta do Supabase. Verifique as quatro variáveis de ambiente."
  );
}

// Define a origem dos dados.
const utilizarSupabase = quantidadeConfiguracoes === 4;

// Caminho local utilizado durante o desenvolvimento.
const caminhoPlanilhaLocal = process.env.PLANILHA_PATH
  ? resolve(process.env.PLANILHA_PATH)
  : resolve(diretorioProjeto, "..", "CONTROLE DE FERRAMENTAS.xlsx");

// Cache dos dados da planilha.
const TEMPO_CACHE = 5 * 60 * 1000;

let dadosCacheados = null;
let cacheExpiraEm = 0;
let leituraEmAndamento = null;

// Ativa diagnósticos detalhados somente quando solicitado.
const debugInventario = process.env.DEBUG_INVENTARIO === "true";

// Tipos de conteúdo dos arquivos estáticos.
const tiposDeConteudo = {
  ".css": "text/css; charset=utf-8",
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".svg": "image/svg+xml",
  ".ico": "image/x-icon"
};

// Somente estes caminhos são entregues como arquivos estáticos.
// server.js, lib/, scripts/, .env e demais arquivos do projeto ficam bloqueados.
const ARQUIVOS_PUBLICOS = new Set(["/index.html"]);
const PASTAS_PUBLICAS = ["/css/", "/js/", "/img/"];

// Limite de tentativas de login por IP.
const LIMITE_TENTATIVAS_LOGIN = 5;
const JANELA_TENTATIVAS_MS = 15 * 60 * 1000;
const tentativasLogin = new Map();

// Mapeamento das colunas da aba CONTROLE.
const COLUNAS_PLANILHA = {
  item: 1,
  patrimonio: 2,
  descricao: 3,
  ordemCompra: 4,
  situacao: 7,
  local: 8,
  responsavel: 9,
  supervisor: 10
};

const PRIMEIRA_LINHA_DADOS = 4;
const TIPO_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

console.log("--------------------------------------");
console.log("CONFIGURAÇÃO DO ALMOXARIFADO");
console.log("Armazenamento:", utilizarSupabase ? "Supabase Storage" : "Arquivo local");
console.log("Cache:", `${TEMPO_CACHE / 1000} segundos`);
console.log("Modo de diagnóstico:", debugInventario ? "Ativado" : "Desativado");

if (!utilizarSupabase) {
  console.log("Caminho local:", caminhoPlanilhaLocal);
}

console.log("--------------------------------------");

// ============================================================
// 3. RESPOSTAS JSON
// ============================================================

// Envia respostas padronizadas em JSON.
function responderJson(resposta, codigo, dados) {
  resposta.writeHead(codigo, {
    "Content-Type": "application/json; charset=utf-8",
    "Cache-Control": "no-store"
  });

  resposta.end(JSON.stringify(dados));
}

// Lê o corpo JSON da requisição com limite de tamanho.
async function lerJson(requisicao) {
  const partes = [];
  let tamanho = 0;

  for await (const trecho of requisicao) {
    tamanho += trecho.length;

    if (tamanho > 1_000_000) {
      throw Object.assign(new Error("Requisição muito grande."), { status: 413 });
    }

    partes.push(trecho);
  }

  const corpo = Buffer.concat(partes).toString("utf8");

  try {
    return corpo ? JSON.parse(corpo) : {};
  } catch {
    throw Object.assign(new Error("JSON inválido."), { status: 400 });
  }
}

// ============================================================
// 4. CONVERSÃO DOS DADOS DA PLANILHA
// ============================================================

// Converte o conteúdo de uma célula em texto.
function converterParaTexto(linha, coluna) {
  const valor = linha.getCell(coluna).text;

  return valor === null || valor === undefined
    ? ""
    : String(valor).trim();
}

// ============================================================
// 5. SUPABASE STORAGE (DOWNLOAD E UPLOAD)
// ============================================================

// Baixa a planilha de um bucket privado do Supabase.
async function baixarPlanilhaSupabase() {
  console.log("Iniciando download da planilha no Supabase...");

  const bucketCodificado = encodeURIComponent(supabaseBucket);

  const arquivoCodificado = supabaseArquivo
    .split("/")
    .map(parte => encodeURIComponent(parte))
    .join("/");

  const urlArquivo =
    `${supabaseUrl}/storage/v1/object/${bucketCodificado}/${arquivoCodificado}`;

  const resposta = await fetch(urlArquivo, {
    method: "GET",
    headers: {
      "apikey": supabaseSecretKey,
      "Authorization": `Bearer ${supabaseSecretKey}`
    },
    signal: AbortSignal.timeout(30000)
  });

  if (!resposta.ok) {
    const detalheErro = (await resposta.text()).slice(0, 500);

    console.error("Falha no download do Supabase:", resposta.status, detalheErro);

    throw new Error(
      `Não foi possível baixar a planilha do Supabase. HTTP ${resposta.status}.`
    );
  }

  const arquivo = Buffer.from(await resposta.arrayBuffer());

  if (arquivo.length === 0) {
    throw new Error("O arquivo recebido do Supabase está vazio.");
  }

  console.log("Download concluído com sucesso.");
  console.log("Tamanho do arquivo:", arquivo.length, "bytes");

  return arquivo;
}

// Envia (ou substitui) um arquivo no bucket do Supabase.
async function enviarArquivoSupabase(caminho, conteudo) {
  const caminhoCodificado = caminho
    .split("/")
    .map(encodeURIComponent)
    .join("/");

  const resposta = await fetch(
    `${supabaseUrl}/storage/v1/object/${encodeURIComponent(supabaseBucket)}/${caminhoCodificado}`,
    {
      method: "POST",
      headers: {
        "apikey": supabaseSecretKey,
        "Authorization": `Bearer ${supabaseSecretKey}`,
        "Content-Type": TIPO_XLSX,
        "x-upsert": "true"
      },
      body: conteudo,
      signal: AbortSignal.timeout(60000)
    }
  );

  if (!resposta.ok) {
    throw new Error(`Falha ao enviar ${caminho} ao Supabase. HTTP ${resposta.status}.`);
  }
}

// Busca o usuário na tabela usuarios do Supabase.
async function buscarUsuario(login) {
  const endereco =
    `${supabaseUrl}/rest/v1/usuarios` +
    `?login=eq.${encodeURIComponent(login)}` +
    `&select=login,senha_hash,perfil,ativo&limit=1`;

  const resposta = await fetch(endereco, {
    headers: {
      "apikey": supabaseSecretKey,
      "Authorization": `Bearer ${supabaseSecretKey}`
    },
    signal: AbortSignal.timeout(10000)
  });

  if (!resposta.ok) {
    throw new Error(`Falha ao consultar usuários. HTTP ${resposta.status}.`);
  }

  const [usuario] = await resposta.json();

  return usuario ?? null;
}

// ============================================================
// 6. CARREGAMENTO DO EXCEL
// ============================================================

// Carrega a planilha na memória.
async function carregarWorkbook() {
  const workbook = new ExcelJS.Workbook();

  if (utilizarSupabase) {
    const arquivo = await baixarPlanilhaSupabase();
    await workbook.xlsx.load(arquivo);
  } else {
    console.log("Lendo planilha local:", caminhoPlanilhaLocal);
    await workbook.xlsx.readFile(caminhoPlanilhaLocal);
  }

  return workbook;
}

// ============================================================
// 7. DIAGNÓSTICO OPCIONAL DO INVENTÁRIO
// ============================================================

// Executa análises detalhadas somente quando DEBUG_INVENTARIO=true.
function diagnosticarInventario(worksheet) {
  console.log("\n========== DIAGNÓSTICO DO INVENTÁRIO ==========");

  const ocorrencias = new Map();
  let registrosIdentificados = 0;

  for (let numeroLinha = PRIMEIRA_LINHA_DADOS; numeroLinha <= worksheet.rowCount; numeroLinha++) {
    const linha = worksheet.getRow(numeroLinha);

    const item = converterParaTexto(linha, 1);
    const patrimonio = converterParaTexto(linha, 2);
    const descricao = converterParaTexto(linha, 3);

    if (item || patrimonio || descricao) {
      registrosIdentificados++;
    }

    if (!/^\d+$/.test(item)) {
      continue;
    }

    const numero = Number(item);

    if (!ocorrencias.has(numero)) {
      ocorrencias.set(numero, []);
    }

    ocorrencias.get(numero).push({ linha: numeroLinha, patrimonio, descricao });
  }

  const itensAusentes = [];

  for (let numero = 1; numero <= 898; numero++) {
    if (!ocorrencias.has(numero)) {
      itensAusentes.push(numero);
    }
  }

  const duplicados = [];

  for (const [numero, registros] of ocorrencias) {
    if (registros.length > 1) {
      duplicados.push({ numero, registros });
    }
  }

  console.log("Registros identificados:", registrosIdentificados);
  console.log("Itens numéricos distintos:", ocorrencias.size);
  console.log("Itens ausentes:", itensAusentes);
  console.log("Itens duplicados:", duplicados);
  console.log("================================================\n");
}

// ============================================================
// 8. LEITURA E ORGANIZAÇÃO DAS FERRAMENTAS
// ============================================================

// Interpreta a planilha e organiza os registros da API.
async function lerFerramentasDaPlanilha() {
  console.log("Iniciando leitura da planilha com ExcelJS...");

  const workbook = await carregarWorkbook();
  const worksheet = workbook.getWorksheet("CONTROLE");

  if (!worksheet) {
    throw new Error("A aba CONTROLE não foi encontrada na planilha.");
  }

  console.log("Total de linhas:", worksheet.rowCount);
  console.log("Linhas efetivamente preenchidas:", worksheet.actualRowCount);

  if (debugInventario) {
    diagnosticarInventario(worksheet);
  }

  const ferramentas = [];

  worksheet.eachRow({ includeEmpty: false }, (linha, numeroLinha) => {
    if (numeroLinha < PRIMEIRA_LINHA_DADOS) {
      return;
    }

    const item = converterParaTexto(linha, COLUNAS_PLANILHA.item);
    const patrimonio = converterParaTexto(linha, COLUNAS_PLANILHA.patrimonio);
    const descricao = converterParaTexto(linha, COLUNAS_PLANILHA.descricao);

    if (!item && !patrimonio && !descricao) {
      return;
    }

    ferramentas.push({
      item,
      patrimonio,
      descricao,
      ordemCompra: converterParaTexto(linha, COLUNAS_PLANILHA.ordemCompra),
      situacao: converterParaTexto(linha, COLUNAS_PLANILHA.situacao),
      local: converterParaTexto(linha, COLUNAS_PLANILHA.local),
      responsavel: converterParaTexto(linha, COLUNAS_PLANILHA.responsavel),
      supervisor: converterParaTexto(linha, COLUNAS_PLANILHA.supervisor)
    });
  });

  const comPatrimonio = ferramentas.filter(ferramenta => {
    const patrimonio = ferramenta.patrimonio.trim();
    return patrimonio !== "" && patrimonio !== "-";
  }).length;

  const semPatrimonio = ferramentas.length - comPatrimonio;

  console.log("--------------------------------------");
  console.log("LEITURA DA PLANILHA CONCLUÍDA");
  console.log("Total de ferramentas:", ferramentas.length);
  console.log("Com patrimônio:", comPatrimonio);
  console.log("Sem patrimônio:", semPatrimonio);
  console.log("--------------------------------------");

  return {
    total: ferramentas.length,
    comPatrimonio,
    semPatrimonio,
    ferramentas
  };
}

// ============================================================
// 9. CACHE DA PLANILHA
// ============================================================

// Evita baixar e interpretar a planilha em todas as requisições.
async function obterDadosFerramentas() {
  if (dadosCacheados && Date.now() < cacheExpiraEm) {
    console.log("Utilizando dados do cache.");
    return dadosCacheados;
  }

  if (leituraEmAndamento) {
    return leituraEmAndamento;
  }

  leituraEmAndamento = (async () => {
    const dados = await lerFerramentasDaPlanilha();

    dadosCacheados = dados;
    cacheExpiraEm = Date.now() + TEMPO_CACHE;

    return dados;
  })();

  try {
    return await leituraEmAndamento;
  } catch (erro) {
    dadosCacheados = null;
    cacheExpiraEm = 0;
    throw erro;
  } finally {
    leituraEmAndamento = null;
  }
}

// ============================================================
// 10. GRAVAÇÃO NA PLANILHA
// ============================================================

// Uma gravação por vez, para não sobrescrever alterações simultâneas.
let filaGravacao = Promise.resolve();

function enfileirarGravacao(tarefa) {
  const execucao = filaGravacao.then(tarefa);
  filaGravacao = execucao.catch(() => {});

  return execucao;
}

// Localiza a linha de um item pelo número do patrimônio interno (coluna Item).
function localizarLinha(worksheet, item) {
  for (let numero = PRIMEIRA_LINHA_DADOS; numero <= worksheet.rowCount; numero++) {
    const linha = worksheet.getRow(numero);

    if (converterParaTexto(linha, COLUNAS_PLANILHA.item) === item) {
      return numero;
    }
  }

  return null;
}

// Retorna a primeira linha após o último registro preenchido.
function proximaLinhaLivre(worksheet) {
  for (let numero = worksheet.rowCount; numero >= PRIMEIRA_LINHA_DADOS; numero--) {
    const linha = worksheet.getRow(numero);

    const preenchida =
      converterParaTexto(linha, COLUNAS_PLANILHA.item) ||
      converterParaTexto(linha, COLUNAS_PLANILHA.patrimonio) ||
      converterParaTexto(linha, COLUNAS_PLANILHA.descricao);

    if (preenchida) {
      return numero + 1;
    }
  }

  return PRIMEIRA_LINHA_DADOS;
}

// Registra a operação aba HISTORICO, criando-a se não existir.
function registrarHistorico(workbook, registro) {
  let historico = workbook.getWorksheet("HISTORICO");

  if (!historico) {
    historico = workbook.addWorksheet("HISTORICO");
    historico.addRow(["Data", "Usuário", "Operação", "Item", "Alterações"]);
  }

  historico.addRow(registro);
}

// Aplica criar, editar ou excluir na aba CONTROLE e envia o arquivo de volta.
async function gravarNaPlanilha({ operacao, item, dados, login }) {
  if (!utilizarSupabase) {
    throw Object.assign(
      new Error("A gravação exige o armazenamento no Supabase Storage."),
      { status: 503 }
    );
  }

  return enfileirarGravacao(async () => {
    const original = await baixarPlanilhaSupabase();

    // Cópia de segurança antes de qualquer alteração.
    const carimbo = new Date().toISOString().replace(/[:.]/g, "-");
    await enviarArquivoSupabase(`backups/controle-ferramentas-${carimbo}.xlsx`, original);

    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(original);

    const worksheet = workbook.getWorksheet("CONTROLE");

    if (!worksheet) {
      throw new Error("A aba CONTROLE não foi encontrada na planilha.");
    }

    let numeroLinha;

    if (operacao === "criar") {
      if (localizarLinha(worksheet, item) !== null) {
        throw Object.assign(new Error("Já existe uma ferramenta com este item."), { status: 409 });
      }

      numeroLinha = proximaLinhaLivre(worksheet);
      worksheet.getRow(numeroLinha).getCell(COLUNAS_PLANILHA.item).value = item;
    } else {
      numeroLinha = localizarLinha(worksheet, item);

      if (numeroLinha === null) {
        throw Object.assign(new Error("Ferramenta não encontrada."), { status: 404 });
      }
    }

    const linha = worksheet.getRow(numeroLinha);

    if (operacao === "excluir") {
      // Limpa a linha em vez de removê-la, para não deslocar fórmulas.
      for (const coluna of Object.values(COLUNAS_PLANILHA)) {
        linha.getCell(coluna).value = null;
      }
    } else {
      for (const [campo, valor] of Object.entries(dados)) {
        const coluna = COLUNAS_PLANILHA[campo];

        if (coluna) {
          linha.getCell(coluna).value = String(valor ?? "").trim().slice(0, 200);
        }
      }
    }

    registrarHistorico(workbook, [
      new Date().toLocaleString("pt-BR", { timeZone: "America/Sao_Paulo" }),
      login,
      operacao,
      item,
      JSON.stringify(dados)
    ]);

    const conteudo = Buffer.from(await workbook.xlsx.writeBuffer());
    await enviarArquivoSupabase(supabaseArquivo, conteudo);

    // A próxima leitura deve refletir a alteração.
    dadosCacheados = null;
    cacheExpiraEm = 0;
  });
}

// ============================================================
// 11. LOGIN E SESSÃO
// ============================================================

// Retorna o usuário da sessão ou null.
function obterUsuarioDaRequisicao(requisicao) {
  return obterSessao(lerCookie(requisicao, "sid"));
}

// Identifica o IP de origem, considerando o proxy do Render.
function obterIp(requisicao) {
  const encaminhado = String(requisicao.headers["x-forwarded-for"] ?? "");

  return (
    encaminhado.split(",")[0].trim() ||
    requisicao.socket.remoteAddress ||
    "desconhecido"
  );
}

function loginBloqueado(ip) {
  const registro = tentativasLogin.get(ip);

  if (!registro) return false;

  if (Date.now() > registro.expiraEm) {
    tentativasLogin.delete(ip);
    return false;
  }

  return registro.falhas >= LIMITE_TENTATIVAS_LOGIN;
}

function registrarFalhaLogin(ip) {
  const agora = Date.now();
  const registro = tentativasLogin.get(ip);

  if (!registro || agora > registro.expiraEm) {
    tentativasLogin.set(ip, {
      falhas: 1,
      expiraEm: agora + JANELA_TENTATIVAS_MS
    });
  } else {
    registro.falhas++;
  }
}

// ============================================================
// 12. ENTREGA DOS ARQUIVOS ESTÁTICOS
// ============================================================

// Entrega somente os caminhos públicos do projeto.
async function enviarArquivo(caminhoRequisitado, resposta) {
  const caminhoArquivo = caminhoRequisitado === "/"
    ? "/index.html"
    : caminhoRequisitado;

  const caminhoCompleto = resolve(diretorioProjeto, `.${caminhoArquivo}`);

  // Impede acesso a arquivos fora do projeto (path traversal).
  if (!caminhoCompleto.startsWith(diretorioProjeto + sep)) {
    resposta.writeHead(403);
    resposta.end("Acesso negado.");
    return;
  }

  // Compara o caminho normalizado com a lista de arquivos públicos.
  const caminhoRelativo = "/" + relative(diretorioProjeto, caminhoCompleto).split(sep).join("/");

  const publico =
    ARQUIVOS_PUBLICOS.has(caminhoRelativo) ||
    PASTAS_PUBLICAS.some(pasta => caminhoRelativo.startsWith(pasta));

  if (!publico) {
    resposta.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
    resposta.end("Arquivo não encontrado.");
    return;
  }

  try {
    const conteudo = await readFile(caminhoCompleto);
    const extensao = extname(caminhoCompleto).toLowerCase();

    resposta.writeHead(200, {
      "Content-Type": tiposDeConteudo[extensao] || "application/octet-stream"
    });

    resposta.end(conteudo);
  } catch (erro) {
    if (erro.code === "ENOENT" || erro.code === "EISDIR") {
      resposta.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
      resposta.end("Arquivo não encontrado.");
      return;
    }

    console.error("Erro ao enviar arquivo:", erro);

    resposta.writeHead(500, { "Content-Type": "text/plain; charset=utf-8" });
    resposta.end("Erro interno ao carregar o arquivo.");
  }
}

// ============================================================
// 13. CRIAÇÃO DO SERVIDOR HTTP
// ============================================================

const servidor = createServer(async (requisicao, resposta) => {
  try {
    const url = new URL(
      requisicao.url,
      `http://${requisicao.headers.host || "localhost"}`
    );

    // --------------------------------------------------------
    // SAÚDE DO SERVIDOR
    // --------------------------------------------------------

    if (requisicao.method === "GET" && url.pathname === "/health") {
      return responderJson(resposta, 200, {
        status: "ok",
        armazenamento: utilizarSupabase ? "Supabase Storage" : "Local"
      });
    }

    // --------------------------------------------------------
    // AUTENTICAÇÃO
    // --------------------------------------------------------

    if (url.pathname === "/api/login" && requisicao.method === "POST") {
      const ip = obterIp(requisicao);

      if (loginBloqueado(ip)) {
        return responderJson(resposta, 429, {
          erro: "Muitas tentativas. Aguarde alguns minutos e tente novamente."
        });
      }

      const { login, senha } = await lerJson(requisicao);
      const usuario = await buscarUsuario(String(login ?? "").trim());

      if (
        !usuario ||
        !usuario.ativo ||
        !verificarSenha(String(senha ?? ""), usuario.senha_hash)
      ) {
        registrarFalhaLogin(ip);
        return responderJson(resposta, 401, { erro: "Login ou senha inválidos." });
      }

      tentativasLogin.delete(ip);

      const token = criarSessao({ login: usuario.login, perfil: usuario.perfil });
      resposta.setHeader("Set-Cookie", montarCookieSessao(token));

      return responderJson(resposta, 200, {
        login: usuario.login,
        perfil: usuario.perfil
      });
    }

    if (url.pathname === "/api/logout" && requisicao.method === "POST") {
      encerrarSessao(lerCookie(requisicao, "sid"));

      resposta.setHeader(
        "Set-Cookie",
        "sid=; HttpOnly; Secure; SameSite=Strict; Path=/; Max-Age=0"
      );

      return responderJson(resposta, 200, { ok: true });
    }

    if (url.pathname === "/api/sessao" && requisicao.method === "GET") {
      const usuario = obterUsuarioDaRequisicao(requisicao);

      if (!usuario) {
        return responderJson(resposta, 401, { erro: "Não autenticado." });
      }

      return responderJson(resposta, 200, usuario);
    }

    // --------------------------------------------------------
    // API DE FERRAMENTAS (todas exigem sessão)
    // --------------------------------------------------------

    const rotaFerramenta = url.pathname.match(/^\/api\/ferramentas(?:\/([^/]+))?$/);

    if (rotaFerramenta) {
      const usuario = obterUsuarioDaRequisicao(requisicao);

      if (!usuario) {
        return responderJson(resposta, 401, { erro: "Não autenticado." });
      }

      const itemUrl = rotaFerramenta[1] ? decodeURIComponent(rotaFerramenta[1]) : null;
      const metodo = requisicao.method;

      // Listagem: admin e editor.
      if (!itemUrl && metodo === "GET") {
        try {
          const resultado = await obterDadosFerramentas();
          return responderJson(resposta, 200, resultado);
        } catch (erro) {
          console.error("Erro ao ler planilha:", erro);

          return responderJson(resposta, 500, {
            erro: "Não foi possível carregar os dados do inventário."
          });
        }
      }

      // Criação: somente admin.
      if (!itemUrl && metodo === "POST") {
        if (usuario.perfil !== "admin") {
          return responderJson(resposta, 403, { erro: "Acesso restrito ao administrador." });
        }

        const { item, ...dados } = await lerJson(requisicao);
        const itemNovo = String(item ?? "").trim();

        if (!/^\d+$/.test(itemNovo)) {
          return responderJson(resposta, 400, { erro: "Informe um item numérico." });
        }

        const proibidos = camposNaoPermitidos("admin", dados);

        if (proibidos.length) {
          return responderJson(resposta, 403, {
            erro: `Campos não permitidos: ${proibidos.join(", ")}.`
          });
        }

        await gravarNaPlanilha({
          operacao: "criar",
          item: itemNovo,
          dados,
          login: usuario.login
        });

        return responderJson(resposta, 201, { ok: true });
      }

      // Edição: admin (todos os campos) e editor (situacao, local, responsavel).
      if (itemUrl && metodo === "PATCH") {
        const alteracoes = await lerJson(requisicao);

        if (Object.keys(alteracoes).length === 0) {
          return responderJson(resposta, 400, { erro: "Nenhum campo informado." });
        }

        const proibidos = camposNaoPermitidos(usuario.perfil, alteracoes);

        if (proibidos.length) {
          return responderJson(resposta, 403, {
            erro: `Seu perfil não pode alterar: ${proibidos.join(", ")}.`
          });
        }

        await gravarNaPlanilha({
          operacao: "editar",
          item: itemUrl,
          dados: alteracoes,
          login: usuario.login
        });

        return responderJson(resposta, 200, { ok: true });
      }

      // Exclusão: somente admin.
      if (itemUrl && metodo === "DELETE") {
        if (usuario.perfil !== "admin") {
          return responderJson(resposta, 403, { erro: "Acesso restrito ao administrador." });
        }

        await gravarNaPlanilha({
          operacao: "excluir",
          item: itemUrl,
          dados: {},
          login: usuario.login
        });

        return responderJson(resposta, 200, { ok: true });
      }

      return responderJson(resposta, 405, { erro: "Método não permitido." });
    }

    // --------------------------------------------------------
    // ARQUIVOS ESTÁTICOS
    // --------------------------------------------------------

    if (requisicao.method !== "GET") {
      resposta.writeHead(405, {
        "Content-Type": "text/plain; charset=utf-8",
        "Allow": "GET"
      });
      resposta.end("Método não permitido.");
      return;
    }

    const caminhoRequisitado = decodeURIComponent(url.pathname);
    await enviarArquivo(caminhoRequisitado, resposta);

  } catch (erro) {
    console.error("Erro no servidor:", erro);

    if (!resposta.headersSent) {
      responderJson(resposta, erro.status ?? 500, {
        erro: erro.status ? erro.message : "Erro interno do servidor."
      });
    } else {
      resposta.end();
    }
  }
});

// ============================================================
// 14. INICIALIZAÇÃO DO SERVIDOR
// ============================================================

servidor.listen(porta, "0.0.0.0", () => {
  console.log("--------------------------------------");
  console.log("Sistema de Almoxarifado iniciado!");
  console.log(`Servidor: http://localhost:${porta}`);
  console.log(`API: http://localhost:${porta}/api/ferramentas`);
  console.log(`Saúde: http://localhost:${porta}/health`);
  console.log("Armazenamento:", utilizarSupabase ? "Supabase" : "Local");
  console.log("--------------------------------------");
});