import base64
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


def _inyectar_estilos_login() -> None:
    # Carga League Spartan en el <head> del documento padre de forma segura (sin imprimir CSS)
    components.html(
        """
        <script>
        (function() {
            const doc = window.parent.document;
            if (!doc.getElementById("fosso-spartan-font")) {
                const pre1 = doc.createElement("link");
                pre1.rel = "preconnect";
                pre1.href = "https://fonts.googleapis.com";
                doc.head.appendChild(pre1);

                const pre2 = doc.createElement("link");
                pre2.rel = "preconnect";
                pre2.href = "https://fonts.gstatic.com";
                pre2.crossOrigin = "anonymous";
                doc.head.appendChild(pre2);

                const link = doc.createElement("link");
                link.id = "fosso-spartan-font";
                link.rel = "stylesheet";
                link.href = "https://fonts.googleapis.com/css2?family=League+Spartan:wght@600;700;800&display=swap";
                doc.head.appendChild(link);
            }
        })();
        </script>
        """,
        height=0,
        width=0,
    )

    st.markdown(
        """
        <style>
        [data-testid="stAppViewContainer"], .stApp, section.main {
            background-color: #005B29 !important;
        }
        [data-testid="stHeader"], [data-testid="stSidebar"], [data-testid="stToolbar"], #MainMenu {
            display: none !important;
        }
        .block-container {
            max-width: 100% !important;
            min-height: 100vh !important;
            padding-top: 2.2rem !important;
            padding-bottom: 2.2rem !important;
            display: flex !important;
            flex-direction: column !important;
            justify-content: center !important;
        }

        /* Ocultar el iframe auxiliar del font loader */
        div[data-testid="stIFrame"]:has(iframe[height="0"]) {
            display: none !important;
            height: 0 !important;
        }

        /* Tarjeta blanca central con radio alto y sombra suave */
        .st-key-fosso_login_card > div[data-testid="stVerticalBlockBorderWrapper"],
        .st-key-fosso_login_card [data-testid="stVerticalBlockBorderWrapper"] {
            background-color: #FFFFFF !important;
            border: none !important;
            border-radius: 56px !important;
            padding: 36px 52px 42px 52px !important;
            box-shadow: 0 22px 42px rgba(0, 0, 0, 0.45) !important;
        }

        .fosso-logo-box {
            display: flex;
            justify-content: center;
            align-items: center;
            margin-bottom: 6px;
        }
        .fosso-title-erp {
            font-family: 'League Spartan', sans-serif !important;
            color: #005B29 !important;
            font-size: 32px !important;
            font-weight: 800 !important;
            letter-spacing: -0.5px !important;
            text-align: center !important;
            line-height: 1.12 !important;
            margin: 6px 0 24px 0 !important;
        }

        /* Bloque interno angosto para DNI, CONTRASEÑA y link */
        .st-key-fosso_form_inner > div[data-testid="stVerticalBlockBorderWrapper"],
        .st-key-fosso_form_inner [data-testid="stVerticalBlockBorderWrapper"] {
            background: transparent !important;
            border: none !important;
            box-shadow: none !important;
            padding: 0 !important;
            max-width: 320px !important;
            margin: 0 auto !important;
        }

        .fosso-lbl {
            font-family: 'League Spartan', sans-serif !important;
            color: #005B29 !important;
            font-size: 13.5px !important;
            font-weight: 700 !important;
            text-transform: uppercase !important;
            margin: 10px 0 4px 2px !important;
            letter-spacing: 0.2px;
        }

        /* Inputs estilo cápsula */
        .st-key-fosso_login_card div[data-testid="stTextInput"] > div > div > input {
            border: 1.2px solid #222222 !important;
            border-radius: 999px !important;
            height: 36px !important;
            padding: 0 14px !important;
            font-size: 14px !important;
            background-color: #FFFFFF !important;
            color: #111111 !important;
        }

        /* Enlace rojo CAMBIAR CONTRASEÑA */
        .st-key-fosso_login_card div[data-testid="stButton"] > button[kind="secondary"] {
            background: transparent !important;
            border: none !important;
            box-shadow: none !important;
            color: #B83A43 !important;
            font-family: 'League Spartan', sans-serif !important;
            font-size: 10px !important;
            font-weight: 700 !important;
            letter-spacing: 0.4px !important;
            padding: 2px 0 12px 2px !important;
            min-height: 0 !important;
            height: auto !important;
            text-align: left !important;
        }
        .st-key-fosso_login_card div[data-testid="stButton"] > button[kind="secondary"]:hover {
            text-decoration: underline !important;
            background: transparent !important;
        }

        /* Botón principal rojo cápsula */
        .st-key-fosso_login_card div[data-testid="stButton"] > button[kind="primary"] {
            background-color: #C93B4B !important;
            color: #FFFFFF !important;
            border: none !important;
            border-radius: 999px !important;
            height: 46px !important;
            max-width: 320px !important;
            margin: 10px auto 0 auto !important;
            display: block !important;
            font-family: 'League Spartan', sans-serif !important;
            font-size: 16px !important;
            font-weight: 700 !important;
            letter-spacing: 0.4px !important;
        }
        .st-key-fosso_login_card div[data-testid="stButton"] > button[kind="primary"]:hover {
            background-color: #A92E3C !important;
        }

        /* Bienvenida */
        .fosso-welcome-title {
            font-family: 'League Spartan', sans-serif !important;
            color: #005B29 !important;
            font-size: 27px !important;
            font-weight: 800 !important;
            text-align: center !important;
            margin: 10px 0 14px 0 !important;
        }
        .fosso-spinner {
            width: 30px;
            height: 30px;
            margin: 0 auto;
            border: 4px solid #E2E8F0;
            border-top: 4px solid #475569;
            border-radius: 50%;
            animation: fosso-spin 0.85s linear infinite;
        }
        @keyframes fosso-spin {
            0% { transform: rotate(0deg); }
            100% { transform: rotate(360deg); }
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def render_auth_screen(logo_path: str | None, auth_mod, db_mod) -> None:
    _inyectar_estilos_login()

    vista = st.session_state.get("auth_vista", "login")
    logo_uri = _logo_data_uri(logo_path)
    logo_html = (
        f"<img src='{logo_uri}' style='max-width:265px;max-height:102px;object-fit:contain;' alt='FOSSO'/>"
        if logo_uri
        else "<div class='fosso-title-erp'>FOSSO</div>"
    )

    _, col_mid, _ = st.columns([1.25, 1.45, 1.25])
    with col_mid:
        if vista == "bienvenida":
            usr = st.session_state.get("usuario_autenticado") or {}
            nombre_saludo = usr.get("nombre_saludo") or "Usuario"
            iso_html = (
                f"<img src='{logo_uri}' style='width:82px;height:82px;object-fit:contain;' alt='FOSSO'/>"
                if logo_uri
                else ""
            )
            with st.container(border=True, key="fosso_login_card"):
                st.markdown(
                    f"<div class='fosso-logo-box'>{iso_html}</div>"
                    f"<div class='fosso-welcome-title'>Bienvenid@: {nombre_saludo}</div>"
                    f"<div class='fosso-spinner'></div>",
                    unsafe_allow_html=True,
                )
            time.sleep(1.2)
            st.session_state.entro_erp = True
            st.session_state.auth_vista = "login"
            st.rerun()

        elif vista == "cambiar_pass":
            with st.container(border=True, key="fosso_login_card"):
                st.markdown(
                    f"<div class='fosso-logo-box'>{logo_html}</div>"
                    f"<div class='fosso-title-erp'>Enterprise Resource Planning</div>",
                    unsafe_allow_html=True,
                )
                with st.container(border=False, key="fosso_form_inner"):
                    st.markdown("<div class='fosso-lbl'>DNI:</div>", unsafe_allow_html=True)
                    dni_chg = st.text_input("DNI cambio", label_visibility="collapsed", key="chg_dni")

                    st.markdown("<div class='fosso-lbl'>CONTRASEÑA ACTUAL:</div>", unsafe_allow_html=True)
                    pass_act = st.text_input("Contraseña actual", type="password", label_visibility="collapsed", key="chg_actual")

                    st.markdown("<div class='fosso-lbl'>NUEVA CONTRASEÑA:</div>", unsafe_allow_html=True)
                    pass_new = st.text_input("Nueva contraseña", type="password", label_visibility="collapsed", key="chg_nueva")

                    if st.button("← VOLVER A INICIAR SESIÓN", type="secondary", key="btn_volver_login"):
                        st.session_state.auth_vista = "login"
                        st.rerun()

                if st.button("GUARDAR CAMBIOS", type="primary", use_container_width=True, key="btn_guardar_pass"):
                    ok_chg, msg_chg = auth_mod.cambiar_password_usuario(dni_chg, pass_act, pass_new, db_module=db_mod)
                    if ok_chg:
                        st.success(msg_chg)
                        time.sleep(0.9)
                        st.session_state.auth_vista = "login"
                        st.rerun()
                    else:
                        st.error(msg_chg)

        else:
            with st.container(border=True, key="fosso_login_card"):
                st.markdown(
                    f"<div class='fosso-logo-box'>{logo_html}</div>"
                    f"<div class='fosso-title-erp'>Enterprise Resource Planning</div>",
                    unsafe_allow_html=True,
                )
                with st.container(border=False, key="fosso_form_inner"):
                    st.markdown("<div class='fosso-lbl'>DNI:</div>", unsafe_allow_html=True)
                    dni_in = st.text_input("DNI", label_visibility="collapsed", key="login_dni")

                    st.markdown("<div class='fosso-lbl'>CONTRASEÑA:</div>", unsafe_allow_html=True)
                    pass_in = st.text_input("CONTRASEÑA", type="password", label_visibility="collapsed", key="login_pass")

                    if st.button("CAMBIAR CONTRASEÑA", type="secondary", key="btn_ir_cambiar_pass"):
                        st.session_state.auth_vista = "cambiar_pass"
                        st.rerun()

                if st.button("INGRESA AL ERP", type="primary", use_container_width=True, key="btn_ingresar_erp"):
                    ok, msg, usr = auth_mod.verificar_credenciales(dni_in, pass_in, db_module=db_mod)
                    if ok and usr:
                        st.session_state.usuario_autenticado = usr
                        st.session_state.auth_vista = "bienvenida"
                        st.rerun()
                    else:
                        st.error(msg)
