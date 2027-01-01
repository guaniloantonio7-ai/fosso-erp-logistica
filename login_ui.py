import base64
import html
import os
import time
import streamlit as st
import streamlit.components.v1 as components


def _logo_data_uri(path: str | None) -> str:
    if not path or not os.path.exists(path):
        return ""
    ext = os.path.splitext(path)[1].lower().lstrip(".") or "png"
    mime = "image/jpeg" if ext in {"jpg", "jpeg"} else f"image/{ext}"
    with open(path, "rb") as f:
        b64 = base64.b64encode(f.read()).decode("ascii")
    return f"data:{mime};base64,{b64}"


def _ocultar_chrome_streamlit() -> None:
    st.markdown(
        """
        <style>
        [data-testid="stAppViewContainer"],
        [data-testid="stAppViewContainer"] > .main,
        .stApp,
        section.main {
            background-color: #005B29 !important;
            overflow: hidden !important;
        }
        [data-testid="stHeader"],
        [data-testid="stSidebar"],
        [data-testid="stToolbar"],
        [data-testid="stDecoration"],
        #MainMenu {
            display: none !important;
        }
        .block-container {
            padding: 0 !important;
            margin: 0 !important;
            max-width: 100% !important;
            height: 100vh !important;
        }
        div[data-testid="stIFrame"],
        div[data-testid="stIFrame"] > iframe,
        iframe {
            border: none !important;
            width: 100vw !important;
            height: 100vh !important;
            min-height: 100vh !important;
            display: block !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def render_auth_screen(logo_path: str | None, auth_mod, db_mod) -> None:
    _ocultar_chrome_streamlit()

    params = st.query_params
    accion = str(params.get("auth_action") or "").strip()
    vista = str(params.get("auth_view") or st.session_state.get("auth_vista") or "login").strip()

    if accion == "login":
        dni_in = str(params.get("dni") or "").strip()
        pass_in = str(params.get("pwd") or "")
        st.query_params.clear()
        ok, msg, usr = auth_mod.verificar_credenciales(dni_in, pass_in, db_module=db_mod)
        if ok and usr:
            st.session_state.usuario_autenticado = usr
            st.session_state.auth_vista = "bienvenida"
            st.session_state["auth_error"] = ""
            st.rerun()
        else:
            st.session_state["auth_error"] = msg or "Credenciales inválidas."
            st.session_state.auth_vista = "login"
            st.rerun()

    elif accion == "change_pwd":
        dni_chg = str(params.get("dni") or "").strip()
        pass_act = str(params.get("pwd_old") or "")
        pass_new = str(params.get("pwd_new") or "")
        st.query_params.clear()
        ok_chg, msg_chg = auth_mod.cambiar_password_usuario(dni_chg, pass_act, pass_new, db_module=db_mod)
        if ok_chg:
            st.session_state["auth_ok"] = msg_chg or "Contraseña actualizada."
            st.session_state["auth_error"] = ""
            st.session_state.auth_vista = "login"
        else:
            st.session_state["auth_error"] = msg_chg or "No se pudo cambiar la contraseña."
            st.session_state.auth_vista = "cambiar_pass"
        st.rerun()

    logo_uri = _logo_data_uri(logo_path)
    logo_img = (
        f'<img src="{logo_uri}" class="logo-img" alt="FOSSO"/>'
        if logo_uri
        else '<div class="logo-fallback">FOSSO</div>'
    )

    err_msg = html.escape(str(st.session_state.get("auth_error") or ""))
    ok_msg = html.escape(str(st.session_state.get("auth_ok") or ""))
    st.session_state["auth_error"] = ""
    st.session_state["auth_ok"] = ""

    if vista == "bienvenida":
        usr = st.session_state.get("usuario_autenticado") or {}
        nombre = html.escape(str(usr.get("nombre_saludo") or "Usuario"))
        body_html = f"""
            <div class="logo-wrap">{logo_img}</div>
            <div class="welcome-title">Bienvenid@: {nombre}</div>
            <div class="spinner"></div>
        """
    elif vista == "cambiar_pass":
        body_html = f"""
            <div class="logo-wrap">{logo_img}</div>
            <div class="title-erp">Enterprise Resource Planning</div>
            <form id="fossoForm" class="form-box" onsubmit="return enviarCambio(event);">
                <label class="lbl" for="dni">DNI:</label>
                <input id="dni" class="inp" type="text" required autocomplete="username" />

                <label class="lbl" for="pwdOld">CONTRASEÑA ACTUAL:</label>
                <input id="pwdOld" class="inp" type="password" required autocomplete="current-password" />

                <label class="lbl" for="pwdNew">NUEVA CONTRASEÑA:</label>
                <input id="pwdNew" class="inp" type="password" required autocomplete="new-password" />

                <button type="button" class="link-btn" onclick="irVista('login')">VOLVER A INICIAR SESIÓN</button>
                {f'<div class="msg-err">{err_msg}</div>' if err_msg else ''}
                <button type="submit" class="submit-btn">GUARDAR CAMBIOS</button>
            </form>
        """
    else:
        body_html = f"""
            <div class="logo-wrap">{logo_img}</div>
            <div class="title-erp">Enterprise Resource Planning</div>
            <form id="fossoForm" class="form-box" onsubmit="return enviarLogin(event);">
                <label class="lbl" for="dni">DNI:</label>
                <input id="dni" class="inp" type="text" required autocomplete="username" />

                <label class="lbl" for="pwd">CONTRASEÑA:</label>
                <input id="pwd" class="inp" type="password" required autocomplete="current-password" />

                <button type="button" class="link-btn" onclick="irVista('cambiar_pass')">CAMBIAR CONTRASEÑA</button>
                {f'<div class="msg-ok">{ok_msg}</div>' if ok_msg else ''}
                {f'<div class="msg-err">{err_msg}</div>' if err_msg else ''}
                <button type="submit" class="submit-btn">INGRESA AL ERP</button>
            </form>
        """

    html_doc = f"""
    <!DOCTYPE html>
    <html>
    <head>
      <meta charset="utf-8" />
      <link rel="preconnect" href="https://fonts.googleapis.com" />
      <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin />
      <link href="https://fonts.googleapis.com/css2?family=League+Spartan:wght@600;700;800&display=swap" rel="stylesheet" />
      <style>
        * {{ box-sizing: border-box; }}
        html, body {{
          margin: 0;
          padding: 0;
          width: 100%;
          min-height: 100vh;
          background: #005B29;
          display: flex;
          align-items: center;
          justify-content: center;
          font-family: 'League Spartan', sans-serif;
        }}
        .card {{
          width: 600px;
          max-width: calc(100vw - 40px);
          background: #FFFFFF;
          border-radius: 64px;
          padding: 46px 60px 54px 60px;
          box-shadow: 0 26px 52px rgba(0, 0, 0, 0.48);
          transform: translateY(10px);
        }}
        .logo-wrap {{
          display: flex;
          justify-content: center;
          align-items: center;
          margin-bottom: 10px;
        }}
        .logo-img {{
          width: 335px;
          max-width: 100%;
          height: auto;
          object-fit: contain;
          display: block;
        }}
        .logo-fallback {{
          font-size: 42px;
          font-weight: 800;
          color: #005B29;
        }}
        .title-erp {{
          text-align: center;
          color: #005B29;
          font-size: 40px;
          font-weight: 800;
          letter-spacing: -0.7px;
          line-height: 1.1;
          white-space: nowrap;
          margin: 10px 0 34px 0;
        }}
        .form-box {{
          width: 390px;
          max-width: 100%;
          margin: 0 auto;
        }}
        .lbl {{
          display: block;
          color: #005B29;
          font-size: 15px;
          font-weight: 700;
          text-transform: uppercase;
          margin: 14px 0 6px 4px;
        }}
        .inp {{
          width: 100%;
          height: 44px;
          border: 1.4px solid #222222;
          border-radius: 999px;
          padding: 0 18px;
          font-size: 15.5px;
          color: #111111;
          background: #FFFFFF;
          outline: none;
        }}
        .link-btn {{
          background: none;
          border: none;
          padding: 6px 0 0 4px;
          margin: 2px 0 24px 0;
          color: #B83A43;
          font-family: 'League Spartan', sans-serif;
          font-size: 11.5px;
          font-weight: 700;
          letter-spacing: 0.45px;
          text-transform: uppercase;
          cursor: pointer;
          display: block;
        }}
        .link-btn:hover {{ text-decoration: underline; }}
        .submit-btn {{
          width: 100%;
          height: 54px;
          border: none;
          border-radius: 999px;
          background: #C93B4B;
          color: #FFFFFF;
          font-family: 'League Spartan', sans-serif;
          font-size: 18px;
          font-weight: 700;
          letter-spacing: 0.5px;
          cursor: pointer;
        }}
        .submit-btn:hover {{ background: #A92E3C; }}
        .msg-err {{
          color: #B83A43;
          font-size: 13.5px;
          font-weight: 700;
          margin-bottom: 12px;
          text-align: center;
        }}
        .msg-ok {{
          color: #005B29;
          font-size: 13.5px;
          font-weight: 700;
          margin-bottom: 12px;
          text-align: center;
        }}
        .welcome-title {{
          text-align: center;
          color: #005B29;
          font-size: 32px;
          font-weight: 800;
          margin: 16px 0 18px 0;
        }}
        .spinner {{
          width: 34px;
          height: 34px;
          margin: 0 auto;
          border: 4px solid #E2E8F0;
          border-top: 4px solid #475569;
          border-radius: 50%;
          animation: spin 0.85s linear infinite;
        }}
        @keyframes spin {{
          to {{ transform: rotate(360deg); }}
        }}
        @media (max-width: 640px) {{
          .card {{
            padding: 36px 28px 42px 28px;
            border-radius: 44px;
          }}
          .title-erp {{
            font-size: 27px;
            white-space: normal;
          }}
        }}
      </style>
    </head>
    <body>
      <div class="card">{body_html}</div>
      <script>
        function navigateParent(urlObj) {{
          window.top.location.href = urlObj.toString();
        }}
        function irVista(vista) {{
          const u = new URL(window.top.location.href);
          u.searchParams.set("auth_view", vista);
          navigateParent(u);
        }}
        function enviarLogin(e) {{
          e.preventDefault();
          const u = new URL(window.top.location.href);
          u.searchParams.set("auth_action", "login");
          u.searchParams.set("dni", document.getElementById("dni").value.trim());
          u.searchParams.set("pwd", document.getElementById("pwd").value);
          navigateParent(u);
          return false;
        }}
        function enviarCambio(e) {{
          e.preventDefault();
          const u = new URL(window.top.location.href);
          u.searchParams.set("auth_action", "change_pwd");
          u.searchParams.set("dni", document.getElementById("dni").value.trim());
          u.searchParams.set("pwd_old", document.getElementById("pwdOld").value);
          u.searchParams.set("pwd_new", document.getElementById("pwdNew").value);
          navigateParent(u);
          return false;
        }}
      </script>
    </body>
    </html>
    """

    components.html(html_doc, height=920, scrolling=False)

    if vista == "bienvenida":
        time.sleep(1.2)
        st.session_state.entro_erp = True
        st.session_state.auth_vista = "login"
        st.query_params.clear()
        st.rerun()
