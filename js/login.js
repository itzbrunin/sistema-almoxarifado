"use strict";

// Tela de login e controle de sessão.
// Deve ser carregado antes de js/app.js.

async function consultarSessao() {
  try {
    const resposta = await fetch("/api/sessao", { cache: "no-store" });

    if (!resposta.ok) return null;

    return await resposta.json();
  } catch {
    return null;
  }
}

function criarElemento(tag, atributos = {}, texto = "") {
  const elemento = document.createElement(tag);

  Object.entries(atributos).forEach(([chave, valor]) => {
    elemento.setAttribute(chave, valor);
  });

  if (texto) elemento.textContent = texto;

  return elemento;
}

function mostrarTelaLogin() {
  const sobreposicao = criarElemento("div", { id: "tela-login" });
  sobreposicao.style.cssText =
    "position:fixed;inset:0;background:rgba(15,23,42,.6);display:flex;" +
    "align-items:center;justify-content:center;z-index:9999;";

  const formulario = criarElemento("form", { id: "form-login" });
  formulario.style.cssText =
    "background:#fff;padding:2rem;border-radius:12px;width:min(360px,90vw);" +
    "display:flex;flex-direction:column;gap:.9rem;box-shadow:0 10px 30px rgba(0,0,0,.25);";

  const titulo = criarElemento("h2", {}, "Entrar no sistema");
  titulo.style.margin = "0";

  const rotuloLogin = criarElemento("label", {}, "Login");
  const campoLogin = criarElemento("input", {
    type: "text",
    name: "login",
    autocomplete: "username",
    required: "required"
  });

  const rotuloSenha = criarElemento("label", {}, "Senha");
  const campoSenha = criarElemento("input", {
    type: "password",
    name: "senha",
    autocomplete: "current-password",
    required: "required"
  });

  [rotuloLogin, rotuloSenha].forEach(rotulo => {
    rotulo.style.cssText = "display:flex;flex-direction:column;gap:.35rem;font-size:.9rem;";
  });

  [campoLogin, campoSenha].forEach(campo => {
    campo.style.cssText =
      "padding:.6rem;font-size:1rem;border:1px solid #cbd5e1;border-radius:8px;box-sizing:border-box;";
  });

  rotuloLogin.append(campoLogin);
  rotuloSenha.append(campoSenha);

  const mensagem = criarElemento("p", { role: "alert" });
  mensagem.style.cssText = "margin:0;color:#b91c1c;min-height:1.2em;font-size:.9rem;";

  const botao = criarElemento("button", { type: "submit" }, "Entrar");
  botao.style.cssText =
    "padding:.7rem;font-size:1rem;border:0;border-radius:8px;background:#176b45;color:#fff;cursor:pointer;";

  formulario.addEventListener("submit", async evento => {
    evento.preventDefault();

    mensagem.textContent = "";
    botao.disabled = true;
    botao.textContent = "Entrando...";

    try {
      const resposta = await fetch("/api/login", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          login: campoLogin.value,
          senha: campoSenha.value
        })
      });

      const dados = await resposta.json().catch(() => ({}));

      if (!resposta.ok) {
        mensagem.textContent = dados.erro || "Não foi possível entrar.";
        return;
      }

      window.location.reload();

    } catch {
      mensagem.textContent = "Falha de conexão com o servidor.";

    } finally {
      botao.disabled = false;
      botao.textContent = "Entrar";
    }
  });

  formulario.append(titulo, rotuloLogin, rotuloSenha, mensagem, botao);
  sobreposicao.append(formulario);
  document.body.append(sobreposicao);

  campoLogin.focus();
}

function adicionarBarraSessao(usuario) {
  const barra = criarElemento("div", { id: "barra-sessao" });
  barra.style.cssText =
    "position:fixed;top:12px;right:12px;display:flex;gap:.6rem;align-items:center;" +
    "z-index:9998;font-size:.9rem;";

  const informacao = criarElemento("span", {}, `${usuario.login} (${usuario.perfil})`);

  const botaoSair = criarElemento("button", { type: "button" }, "Sair");
  botaoSair.style.cssText =
    "padding:.4rem .8rem;border:1px solid #cbd5e1;border-radius:6px;background:#fff;cursor:pointer;";

  botaoSair.addEventListener("click", async () => {
    await fetch("/api/logout", { method: "POST" });
    window.location.reload();
  });

  barra.append(informacao, botaoSair);
  document.body.append(barra);
}

async function iniciarAutenticacao() {
  const usuario = await consultarSessao();

  if (!usuario) {
    mostrarTelaLogin();
    return;
  }

  // Disponibiliza o perfil para o app.js controlar os botões por permissão.
  window.usuarioAtual = usuario;
  adicionarBarraSessao(usuario);
}

iniciarAutenticacao();