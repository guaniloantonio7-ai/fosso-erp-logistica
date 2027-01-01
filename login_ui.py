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


def _cargar_fuente_spartan() -> None:
    components.html(
        """
        <script>
        (function() {
            const doc = window.parent.document;
            if (!doc.getElementById("fosso-spartan-font")) {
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


def _inyectar_css_auth() -> None:
    st.markdown(
        """
        <style>
        [data-testid="stAppViewContainer"],
        [data-testid="stAppViewContainer"] > .main,
        .stApp,
        section.main {
            background-color: #005B29 !important;
        }
        [data-testid="stHeader"],
        [data-testid="stSidebar"],
        [data-testid="stToolbar"],
        [data-testid="stDecoration"],
        #MainMenu {
            display: none !important;
        }
        .block-container {
            max-width: 760px !important;
            padding-top: 3.5rem !important;
            padding-bottom: 3.5rem !important;
            margin: 0 auto !important;
        }
        div[data-testid="stIFrame"]:has(iframe[height="0"]) {
            display: none !important;
            height: 0 !important;
        }

        /* Tarjeta blanca principal */
        div[data-testid="stVerticalBlockBorderWrapper"] {
            background-color: #FFFFFF !important;
            border: none !important;
            border-radius: 68px !important;
            padding: 46px 64px 54px 64px !important;
            box-shadow: 0 28px 56px rgba(0, 0, 0, 0.48) !important;
        }

        .fosso-logo-center {
            display: flex;
            justify-content: center;
            align-items: center;
            margin-bottom: 10px;
        }
        .fosso-logo-center img {
            width: 360px;
            max-width: 100%;
            height: auto;
            object-fit: contain;
        }
        .fosso-erp-heading {
            font-family: 'League Spartan', sans-serif !important;
            color: #005B29 !important;
            font-size: 42px !important;
            font-weight: 800 !important;
            text-align: center !important;
            letter-spacing: -0.6px !important;
            line-height: 1.12 !important;
            margin: 8px 0 28px 0 !important;
        }
        .fosso-input-label {
            font-family: 'League Spartan', sans-serif !important;
            color: #005B29 !important;
            font-size: 16px !important;
            font-weight: 700 !important;
            margin: 12px 0 6px 4px !important;
        }

        /* Inputs en cápsula */
        div[data-testid="stTextInput"] > div > div {
            border: 1.5px solid #222222 !important;
            border-radius: 999px !important;
            background-color: #FFFFFF !important;
            overflow: hidden !important;
        }
        div[data-testid="stTextInput"] input {
            background-color: #FFFFFF !important;
            color: #111111 !important;
            height: 46px !important;
            padding: 0 18px !important;
            font-size: 16px !important;
        }

        /* Enlace rojo CAMBIAR CONTRASEÑA */
        div[data-testid="stButton"] > button[kind="secondary"] {
            background: transparent !important;
            border: none !important;
            box-shadow: none !important;
            color: #B83A43 !important;
            font-family: 'League Spartan', sans-serif !important;
            font-size: 12px !important;
            font-weight: 700 !important;
            letter-spacing: 0.4px !important;
            padding: 2px 0 14px 4px !important;
            min-height: 0 !important;
            height: auto !important;
        }
        div[data-testid="stButton"] > button[kind="secondary"]:hover {
            text-decoration: underline !important;
            background: transparent !important;
        }

        /* Botón rojo principal */
        div[data-testid="stButton"] > button[kind="primary"] {
            background-color: #C93B4B !important;
            color: #FFFFFF !important;
            border: none !important;
            border-radius: 999px !important;
            height: 56px !important;
            margin-top: 10px !important;
            font-family: 'League Spartan', sans-serif !important;
            font-size: 18px !important;
            font-weight: 700 !important;
            letter-spacing: 0.5px !important;
        }
        div[data-testid="stButton"] > button[kind="primary"]:hover {
            background-color: #A92E3C !important;
        }

        .fosso-welcome-heading {
            font-family: 'League Spartan', sans-serif !important;
            color: #005B29 !important;
            font-size: 30px !important;
            font-weight: 800 !important;
            text-align: center !important;
            margin: 14px 0 18px 0 !important;
        }
        .fosso-spinner {
            width: 34px;
            height: 34px;
            margin: 0 auto;
            border: 4px solid #E2E8F0;
            border-top: 4px solid #475569;
            border-radius: 50%;
            animation: fosso-spin 0.85s linear infinite;
        }
        @keyframes fosso-spin {
            to { transform: rotate(360deg); }
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def render_auth_screen(logo_path: str | None, auth_mod, db_mod) -> None:
    _cargar_fuente_spartan()
    _inyectar_css_auth()

    vista = st.session_state.get("auth_vista", "login")
    logo_uri = _logo_data_uri(logo_path)
    logo_html = (
        f'<img src="{logo_uri}" alt="FOSSO"/>'
        if logo_uri
        else '<div class="fosso-erp-heading">FOSSO</div>'
    )

    _, col_card, _ = st.columns([0.12, 1.0, 0.12])
    with col_card:
        with st.container(border=True):
            st.markdown(f'<div class="fosso-logo-center">{logo_html}</div>', unsafe_allow_html=True)

            if vista == "bienvenida":
                usr = st.session_state.get("usuario_autenticado") or {}
                nombre = usr.get("nombre_saludo") or "ANTONIO GIOVANNI GUANILO GONZALES"
                st.markdown(
                    f'<div class="fosso-welcome-heading">Bienvenid@: {nombre}</div>'
                    '<div class="fosso-spinner"></div>',
                    unsafe_allow_html=True,
                )
                time.sleep(1.2)
                st.session_state.entro_erp = True
                st.session_state.auth_vista = "login"
                st.rerun()

            elif vista == "cambiar_pass":
                st.markdown('<div class="fosso-erp-heading">Enterprise Resource Planning</div>', unsafe_allow_html=True)

                st.markdown('<div class="fosso-input-label">DNI:</div>', unsafe_allow_html=True)
                dni_chg = st.text_input("DNI cambio", label_visibility="collapsed", key="chg_dni_native")

                st.markdown('<div class="fosso-input-label">Contraseña:</div>', unsafe_allow_html=True)
                pass_act = st.text_input("Contraseña actual", type="password", label_visibility="collapsed", key="chg_act_native")

                st.markdown('<div class="fosso-input-label">Ingresa la nueva contraseña:</div>', unsafe_allow_html=True)
                pass_new = st.text_input("Nueva contraseña", type="password", label_visibility="collapsed", key="chg_new_native")

                if st.button("VOLVER A INICIAR SESIÓN", type="secondary", key="btn_volver_login_native"):
                    st.session_state.auth_vista = "login"
                    st.rerun()

                if st.button("GUARDAR CAMBIOS", type="primary", use_container_width=True, key="btn_guardar_pass_native"):
                    ok_chg, msg_chg = auth_mod.cambiar_password_usuario(dni_chg, pass_act, pass_new, db_module=db_mod)
                    if ok_chg:
                        st.session_state["auth_ok_msg"] = msg_chg
                        st.session_state.auth_vista = "login"
                        st.rerun()
                    else:
                        st.error(msg_chg)

            else:
                st.markdown('<div class="fosso-erp-heading">Enterprise Resource Planning</div>', unsafe_allow_html=True)

                if st.session_state.get("auth_ok_msg"):
                    st.success(st.session_state.pop("auth_ok_msg"))

                st.markdown('<div class="fosso-input-label">DNI:</div>', unsafe_allow_html=True)
                dni_in = st.text_input("DNI", label_visibility="collapsed", key="login_dni_native")

                st.markdown('<div class="fosso-input-label">CONTRASEÑA:</div>', unsafe_allow_html=True)
                pass_in = st.text_input("CONTRASEÑA", type="password", label_visibility="collapsed", key="login_pass_native")

                if st.button("CAMBIAR CONTRASEÑA", type="secondary", key="btn_ir_cambiar_pass_native"):
                    st.session_state.auth_vista = "cambiar_pass"
                    st.rerun()

                if st.button("INGRESA AL ERP", type="primary", use_container_width=True, key="btn_ingresar_erp_native"):
                    ok, msg, usr = auth_mod.verificar_credenciales(dni_in, pass_in, db_module=db_mod)
                    if ok and usr:
                        st.session_state.usuario_autenticado = usr
                        st.session_state.auth_vista = "bienvenida"
                        st.rerun()
                    else:
                        st.error(msg)
