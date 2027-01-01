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


def _inyectar_estilos_y_puente() -> None:
    # 1. CSS base (sin depender de selectores frágiles de border=True)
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
            padding-top: 4.5rem !important;
            padding-bottom: 4.5rem !important;
            margin: 0 auto !important;
        }
        div[data-testid="stIFrame"]:has(iframe[height="0"]) {
            display: none !important;
            height: 0 !important;
        }

        /* Caja blanca real del login */
        .fosso-card-shell {
            background: #FFFFFF;
            border-radius: 76px;
            padding: 54px 72px 62px 72px;
            box-shadow: 0 28px 56px rgba(0, 0, 0, 0.5);
            width: 100%;
            max-width: 720px;
            margin: 0 auto;
        }
        .fosso-logo-wrap {
            display: flex;
            justify-content: center;
            align-items: center;
            margin-bottom: 12px;
        }
        .fosso-logo-wrap img {
            width: 410px;
            max-width: 100%;
            height: auto;
            object-fit: contain;
        }
        .fosso-title {
            font-family: 'League Spartan', sans-serif !important;
            color: #005B29 !important;
            font-size: 46px !important;
            font-weight: 800 !important;
            text-align: center !important;
            letter-spacing: -0.7px !important;
            line-height: 1.1 !important;
            margin: 10px 0 34px 0 !important;
        }
        .fosso-lbl {
            font-family: 'League Spartan', sans-serif !important;
            color: #005B29 !important;
            font-size: 17px !important;
            font-weight: 700 !important;
            margin: 14px 0 6px 4px !important;
        }

        /* Inputs en cápsula dentro del formulario */
        div[data-testid="stForm"] {
            border: none !important;
            padding: 0 !important;
            background: transparent !important;
        }
        div[data-testid="stTextInput"] > div > div {
            border: 1.5px solid #222222 !important;
            border-radius: 999px !important;
            background-color: #FFFFFF !important;
            overflow: hidden !important;
        }
        div[data-testid="stTextInput"] input {
            background-color: #FFFFFF !important;
            color: #111111 !important;
            height: 50px !important;
            padding: 0 20px !important;
            font-size: 17px !important;
        }

        /* Enlace rojo CAMBIAR CONTRASEÑA */
        div[data-testid="stButton"] > button[kind="secondary"],
        div[data-testid="stFormSubmitButton"] > button[kind="secondary"] {
            background: transparent !important;
            border: none !important;
            box-shadow: none !important;
            color: #B83A43 !important;
            font-family: 'League Spartan', sans-serif !important;
            font-size: 12.5px !important;
            font-weight: 700 !important;
            letter-spacing: 0.45px !important;
            padding: 4px 0 18px 4px !important;
            min-height: 0 !important;
            height: auto !important;
        }
        div[data-testid="stButton"] > button[kind="secondary"]:hover {
            text-decoration: underline !important;
            background: transparent !important;
        }

        /* Botón principal rojo cápsula */
        div[data-testid="stFormSubmitButton"] > button[kind="primary"],
        div[data-testid="stButton"] > button[kind="primary"] {
            background-color: #C93B4B !important;
            color: #FFFFFF !important;
            border: none !important;
            border-radius: 999px !important;
            height: 60px !important;
            margin-top: 8px !important;
            font-family: 'League Spartan', sans-serif !important;
            font-size: 19px !important;
            font-weight: 700 !important;
            letter-spacing: 0.5px !important;
        }
        div[data-testid="stFormSubmitButton"] > button[kind="primary"]:hover,
        div[data-testid="stButton"] > button[kind="primary"]:hover {
            background-color: #A92E3C !important;
        }

        .fosso-welcome {
            font-family: 'League Spartan', sans-serif !important;
            color: #005B29 !important;
            font-size: 32px !important;
            font-weight: 800 !important;
            text-align: center !important;
            margin: 16px 0 20px 0 !important;
        }
        .fosso-spinner {
            width: 36px;
            height: 36px;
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

    # 2. Carga League Spartan y pinta el fondo blanco del card sobre el bloque del form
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
            const estilizar = () => {
                const markers = doc.querySelectorAll('[data-fosso-card-marker="1"]');
                markers.forEach((m) => {
                    const block = m.closest('[data-testid="stVerticalBlock"]');
                    if (block && block.parentElement) {
                        const target = block.parentElement;
                        target.style.background = "#FFFFFF";
                        target.style.borderRadius = "76px";
                        target.style.padding = "54px 72px 62px 72px";
                        target.style.boxShadow = "0 28px 56px rgba(0, 0, 0, 0.5)";
                    }
                });
            };
            estilizar();
            const obs = new MutationObserver(estilizar);
            obs.observe(doc.body, { childList: true, subtree: true });
        })();
        </script>
        """,
        height=0,
        width=0,
    )


def render_auth_screen(logo_path: str | None, auth_mod, db_mod) -> None:
    _inyectar_estilos_y_puente()

    vista = st.session_state.get("auth_vista", "login")
    logo_uri = _logo_data_uri(logo_path)
    logo_html = (
        f'<img src="{logo_uri}" alt="FOSSO"/>'
        if logo_uri
        else '<div class="fosso-title">FOSSO</div>'
    )

    with st.container():
        st.markdown('<span data-fosso-card-marker="1" style="display:none;"></span>', unsafe_allow_html=True)
        st.markdown(f'<div class="fosso-logo-wrap">{logo_html}</div>', unsafe_allow_html=True)

        if vista == "bienvenida":
            usr = st.session_state.get("usuario_autenticado") or {}
            nombre = usr.get("nombre_saludo") or "ANTONIO GIOVANNI GUANILO GONZALES"
            st.markdown(
                f'<div class="fosso-welcome">Bienvenid@: {nombre}</div>'
                '<div class="fosso-spinner"></div>',
                unsafe_allow_html=True,
            )
            time.sleep(1.2)
            st.session_state.entro_erp = True
            st.session_state.auth_vista = "login"
            st.rerun()

        elif vista == "cambiar_pass":
            st.markdown('<div class="fosso-title">Enterprise Resource Planning</div>', unsafe_allow_html=True)
            with st.form("form_cambiar_pass_fosso", clear_on_submit=False):
                st.markdown('<div class="fosso-lbl">DNI:</div>', unsafe_allow_html=True)
                dni_chg = st.text_input("DNI cambio", label_visibility="collapsed")

                st.markdown('<div class="fosso-lbl">Contraseña:</div>', unsafe_allow_html=True)
                pass_act = st.text_input("Contraseña actual", type="password", label_visibility="collapsed")

                st.markdown('<div class="fosso-lbl">Ingresa la nueva contraseña:</div>', unsafe_allow_html=True)
                pass_new = st.text_input("Nueva contraseña", type="password", label_visibility="collapsed")

                submitted_chg = st.form_submit_button("GUARDAR CAMBIOS", type="primary", use_container_width=True)

            if st.button("VOLVER A INICIAR SESIÓN", type="secondary", key="btn_volver_login_fosso"):
                st.session_state.auth_vista = "login"
                st.rerun()

            if submitted_chg:
                ok_chg, msg_chg = auth_mod.cambiar_password_usuario(dni_chg, pass_act, pass_new, db_module=db_mod)
                if ok_chg:
                    st.session_state["auth_ok_msg"] = msg_chg
                    st.session_state.auth_vista = "login"
                    st.rerun()
                else:
                    st.error(msg_chg)

        else:
            st.markdown('<div class="fosso-title">Enterprise Resource Planning</div>', unsafe_allow_html=True)

            if st.session_state.get("auth_ok_msg"):
                st.success(st.session_state.pop("auth_ok_msg"))

            with st.form("form_login_fosso", clear_on_submit=False):
                st.markdown('<div class="fosso-lbl">DNI:</div>', unsafe_allow_html=True)
                dni_in = st.text_input("DNI", label_visibility="collapsed")

                st.markdown('<div class="fosso-lbl">CONTRASEÑA:</div>', unsafe_allow_html=True)
                pass_in = st.text_input("CONTRASEÑA", type="password", label_visibility="collapsed")

                submitted = st.form_submit_button("INGRESA AL ERP", type="primary", use_container_width=True)

            if st.button("CAMBIAR CONTRASEÑA", type="secondary", key="btn_ir_cambiar_pass_fosso"):
                st.session_state.auth_vista = "cambiar_pass"
                st.rerun()

            if submitted:
                ok, msg, usr = auth_mod.verificar_credenciales(dni_in, pass_in, db_module=db_mod)
                if ok and usr:
                    st.session_state.usuario_autenticado = usr
                    st.session_state.auth_vista = "bienvenida"
                    st.rerun()
                else:
                    st.error(msg)
