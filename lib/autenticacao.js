import { randomBytes, scryptSync, timingSafeEqual } from "node:crypto";

const DURACAO_SESSAO_MS = 8 * 60 * 60 * 1000;
const sessoes = new Map();

const CAMPOS_ADMIN = [
  "descricao",
  "patrimonio",
  "ordemCompra",
  "situacao",
  "local",
  "responsavel",
  "supervisor"
];

const CAMPOS_EDITOR = ["situacao", "local", "responsavel"];

export function gerarHashSenha(senha) {
  const sal = randomBytes(16).toString("hex");
  const hash = scryptSync(senha, sal, 64).toString("hex");

  return `scrypt$${sal}$${hash}`;
}

export function verificarSenha(senha, armazenado) {
  const [algoritmo, sal, hashEsperado] = String(armazenado ?? "").split("$");

  if (algoritmo !== "scrypt" || !sal || !hashEsperado) return false;

  const esperado = Buffer.from(hashEsperado, "hex");
  const calculado = scryptSync(senha, sal, esperado.length);

  return timingSafeEqual(calculado, esperado);
}

export function criarSessao(usuario) {
  const token = randomBytes(32).toString("hex");

  sessoes.set(token, {
    usuario,
    expiraEm: Date.now() + DURACAO_SESSAO_MS
  });

  return token;
}

export function obterSessao(token) {
  if (!token) return null;

  const sessao = sessoes.get(token);

  if (!sessao) return null;

  if (Date.now() > sessao.expiraEm) {
    sessoes.delete(token);
    return null;
  }

  return sessao.usuario;
}

export function encerrarSessao(token) {
  if (token) sessoes.delete(token);
}

export function lerCookie(requisicao, nome) {
  for (const par of (requisicao.headers.cookie ?? "").split(";")) {
    const [chave, ...resto] = par.trim().split("=");

    if (chave === nome) return resto.join("=");
  }

  return null;
}

export function montarCookieSessao(token) {
  const segundos = DURACAO_SESSAO_MS / 1000;

  return `sid=${token}; HttpOnly; Secure; SameSite=Strict; Path=/; Max-Age=${segundos}`;
}

export function camposEditaveis(perfil) {
  return perfil === "admin" ? CAMPOS_ADMIN : CAMPOS_EDITOR;
}

export function camposNaoPermitidos(perfil, dados) {
  const permitidos = camposEditaveis(perfil);

  return Object.keys(dados).filter(campo => !permitidos.includes(campo));
}