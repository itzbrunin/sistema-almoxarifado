"use strict";

(() => {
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
  const buscaUsuarios = document.querySelector("#busca-usuarios");
  const usuariosInfoPagina = document.querySelector("#usuarios-info-pagina");
  const btnUsuariosAnterior = document.querySelector("#usuarios-anterior");
  const btnUsuariosProxima = document.querySelector("#usuarios-proxima");

  const USUARIOS_POR_PAGINA = 5;
  let todosUsuarios = [];
  let paginaUsuarios = 1;

  function escaparTexto(valor) {
    return String(valor ?? "").replace(/[&<>"']/g, caractere => {
      const mapa = {
        "&": "&amp;",
        "<": "&lt;",
        ">": "&gt;",
        '"': "&quot;",
        "'": "&#39;"
      };
      return mapa[caractere];
    });
  }

  function exibirSistemaParaUsuario(usuario) {
    telaLogin.hidden = true;
    conteudoSistema.hidden = false;

    nomeUsuarioLogado.textContent = usuario.login;
    badgePerfilUsuario.textContent = usuario.perfil;
    btnAbrirAdmin.hidden = usuario.perfil !== "admin";

    window.usuarioAtual = usuario;

    if (typeof window.atualizarPermissoesInterface === "function") {
      window.atualizarPermissoesInterface(usuario);
    }

    if (typeof window.carregarFerramentas === "function") {
      window.carregarFerramentas();
    }
  }

  function exibirTelaLogin() {
    window.usuarioAtual = null;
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
    btnEntrar.textContent = "Entrando...";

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
      btnEntrar.textContent = "Entrar";
    }
  });

  btnSair.addEventListener("click", async () => {
    await fetch("/api/logout", { method: "POST" });
    exibirTelaLogin();
  });

  function renderizarUsuarios() {
    const termo = (buscaUsuarios?.value || "").trim().toLowerCase();
    const filtrados = termo
      ? todosUsuarios.filter(u => u.login.toLowerCase().includes(termo))
      : todosUsuarios;

    const totalPaginas = Math.max(Math.ceil(filtrados.length / USUARIOS_POR_PAGINA), 1);
    if (paginaUsuarios > totalPaginas) {
      paginaUsuarios = totalPaginas;
    }

    const inicio = (paginaUsuarios - 1) * USUARIOS_POR_PAGINA;
    const fatia = filtrados.slice(inicio, inicio + USUARIOS_POR_PAGINA);

    if (fatia.length === 0) {
      listaUsuarios.innerHTML = "<li>Nenhum usuário encontrado.</li>";
    } else {
      listaUsuarios.innerHTML = fatia
        .map(
          u => `
          <li>
            <span>${escaparTexto(u.login)}</span>
            <strong>${escaparTexto(u.perfil)}</strong>
          </li>
        `
        )
        .join("");
    }

    usuariosInfoPagina.textContent = `Página ${paginaUsuarios} de ${totalPaginas} (${filtrados.length})`;
    btnUsuariosAnterior.disabled = paginaUsuarios <= 1;
    btnUsuariosProxima.disabled = paginaUsuarios >= totalPaginas;
  }

  async function carregarListaUsuarios() {
    listaUsuarios.innerHTML = "<li>Carregando...</li>";

    try {
      const resposta = await fetch("/api/admin/usuarios", { cache: "no-store" });
      if (!resposta.ok) throw new Error();

      const { usuarios } = await resposta.json();
      todosUsuarios = Array.isArray(usuarios) ? usuarios : [];
      paginaUsuarios = 1;
      renderizarUsuarios();
    } catch {
      listaUsuarios.innerHTML = "<li>Erro ao carregar usuários.</li>";
    }
  }

  buscaUsuarios?.addEventListener("input", () => {
    paginaUsuarios = 1;
    renderizarUsuarios();
  });

  btnUsuariosAnterior?.addEventListener("click", () => {
    if (paginaUsuarios > 1) {
      paginaUsuarios--;
      renderizarUsuarios();
    }
  });

  btnUsuariosProxima?.addEventListener("click", () => {
    paginaUsuarios++;
    renderizarUsuarios();
  });

  btnAbrirAdmin.addEventListener("click", () => {
    adminFeedback.hidden = true;
    if (buscaUsuarios) buscaUsuarios.value = "";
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
        adminFeedback.style.color = "#b91c1c";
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
      adminFeedback.style.color = "#b91c1c";
      adminFeedback.hidden = false;
    }
  });

  verificarSessao();
})();