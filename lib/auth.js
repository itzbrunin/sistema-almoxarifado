import { createHmac, randomBytes, scryptSync, timingSafeEqual } from "node:crypto";

const SEGREDO_SESSAO = process.env.AUTH_SECRET || "troque-esta-chave-em-producao";
const DURACAO_SESSAO_SEGUNDOS = 60 * 60 * 8; // 8 horas

// Sessões revogadas antes da expiração (logout).
const sessoesRevogadas = new Set();

const CAMPOS_POR_PERFIL = {
  admin: new Set([
    "patrimonio",
    "descricao",
    "ordemCompra",
    "situacao",
    "local",
    "responsavel",
    "supervisor"
  ]),
  editor: new Set([
    "patrimonio", 
    "situacao", 
    "local", 
    "responsavel",
    "supervisor"
  ])
};

export function gerarHashSenha(senha) {
  const salt = randomBytes(16).toString("hex");
  const hash = scryptSync(String(senha), salt, 64).toString("hex");
  return `${salt}:${hash}`;
}

export function verificarSenha(senha, hashArmazenado) {
  const [salt, hashOriginal] = String(hashArmazenado || "").split(":");
  if (!salt || !hashOriginal) return false;

  const hashCalculado = scryptSync(String(senha), salt, 64);
  const bufferOriginal = Buffer.from(hashOriginal, "hex");

  if (hashCalculado.length !== bufferOriginal.length) return false;
  return timingSafeEqual(hashCalculado, bufferOriginal);
}

export function criarSessao({ login, perfil }) {
  const payload = {
    jti: randomBytes(12).toString("hex"),
    login,
    perfil,
    exp: Math.floor(Date.now() / 1000) + DURACAO_SESSAO_SEGUNDOS
  };

  const dadosBase64 = Buffer.from(JSON.stringify(payload)).toString("base64url");
  const assinatura = createHmac("sha256", SEGREDO_SESSAO)
    .update(dadosBase64)
    .digest("base64url");

  return `${dadosBase64}.${assinatura}`;
}

export function obterSessao(token) {
  if (!token || !token.includes(".") || sessoesRevogadas.has(token)) {
    return null;
  }

  const [dadosBase64, assinaturaRecebida] = token.split(".");
  const assinaturaEsperada = createHmac("sha256", SEGREDO_SESSAO)
    .update(dadosBase64)
    .digest("base64url");

  const bufRecebida = Buffer.from(assinaturaRecebida);
  const bufEsperada = Buffer.from(assinaturaEsperada);

  if (
    bufRecebida.length !== bufEsperada.length ||
    !timingSafeEqual(bufRecebida, bufEsperada)
  ) {
    return null;
  }

  try {
    const payload = JSON.parse(
      Buffer.from(dadosBase64, "base64url").toString("utf8")
    );
    if (payload.exp < Math.floor(Date.now() / 1000)) return null;

    return { login: payload.login, perfil: payload.perfil };
  } catch {
    return null;
  }
}

export function encerrarSessao(token) {
  if (token) {
    sessoesRevogadas.add(token);
  }
}

export function lerCookie(requisicao, nome) {
  const cookieHeader = requisicao.headers.cookie || "";
  for (const parte of cookieHeader.split(";")) {
    const [chave, ...resto] = parte.trim().split("=");
    if (chave === nome) {
      return decodeURIComponent(resto.join("="));
    }
  }
  return "";
}

export function montarCookieSessao(token) {
  const seguro = process.env.NODE_ENV === "production" ? "; Secure" : "";
  return `sid=${encodeURIComponent(token)}; HttpOnly${seguro}; SameSite=Strict; Path=/; Max-Age=${DURACAO_SESSAO_SEGUNDOS}`;
}

export function camposNaoPermitidos(perfil, dados) {
  const permitidos = CAMPOS_POR_PERFIL[perfil] || new Set();
  return Object.keys(dados).filter(campo => !permitidos.has(campo));
}