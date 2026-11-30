import { gerarHashSenha } from "../lib/autenticacao.js";

const [login, senha, perfil] = process.argv.slice(2);

if (!login || !senha || !["admin", "editor"].includes(perfil)) {
  console.error("Uso: node scripts/criar-usuario.js <login> <senha> <admin|editor>");
  process.exit(1);
}

const hash = gerarHashSenha(senha);

console.log(
  `insert into usuarios (login, senha_hash, perfil) values ('${login}', '${hash}', '${perfil}');`
);