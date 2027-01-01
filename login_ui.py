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

            const marcarTarjeta = () => {
                const anchors = doc.querySelectorAll('[data-fosso-anchor="card"]');
                anchors.forEach((anchor) => {
                    let el = anchor.parentElement;
                    for (let i = 0; i < 8 && el; i++) {
                        const testId = el.getAttribute("data-testid") || "";
                        const cls = el.className || "";
                        if (
                            testId === "stVerticalBlockBorderWrapper" ||
                            cls.includes("stVerticalBlockBorderWrapper")
                        ) {
                            el.setAttribute("data-fosso-card", "1");
                            break;
                        }
                        el = el.parentElement;
                    }
                });
            };

            marcarTarjeta();
            const obs = new MutationObserver(marcarTarjeta);
            obs.observe(doc.body, { childList: true, subtree: true });
        })();
        </script>
        """,
        height=0,
        width=0,
    )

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
            max-width: 100% !important;
            min-height: 100vh !important;
            padding: 2rem 1rem !important;
            display: flex !important;
            flex-direction: column !important;
            justify-content: center !important;
        }
        div[data-testid="stIFrame"]:has(iframe[height="0"]) {
            display: none !important;
            height: 0 !important;
        }

        /* Tarjeta blanca central */
        [data-fosso-card="1"],
        div[data-testid="stVerticalBlockBorderWrapper"]:has([data-fosso-anchor="card"]) {
            background-color: #FFFFFF !important;
            border: none !important;
            border-radius: 56px !important;
            padding: 36px 52px 44px 52px !important;
            box-shadow: 0 22px 44px rgba(0, 0, 0, 0.45) !important;
            max-width: 490px !important;
            margin: 0 auto !important;
        }

        .fosso-logo-box {
            display: flex !important;
            justify-content: center !important;
            align-items: center !important;
            margin: 4px auto 8px auto !important;
        }
        .fosso-logo-box img {
            width: 250px !important;
            max-width: 100% !important;
            height: auto !important;
            object-fit: contain !important;
            display: block !important;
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

        .fosso-form-wrap {
            max-width: 320px !important;
            margin: 0 auto !important;
        }
        .fosso-lbl {
            font-family: 'League Spartan', sans-serif !important;
            color: #005B29 !important;
            font-size: 13.5px !important;
            font-weight: 700 !important;
            text-transform: uppercase !important;
            margin: 12px 0 5px 4px !important;
            letter-spacing: 0.2px;
        }

        /* Inputs estilo cápsula */
        [data-fosso-card="1"] div[data-testid="stTextInput"] > div > div {
            border: 1.2px solid #222222 !important;
            border-radius: 999px !important;
            background-color: #FFFFFF !important;
            overflow: hidden !important;
        }
        [data-fosso-card="1"] div[data-testid="stTextInput"] input {
            background-color: #FFFFFF !important;
            color: #111111 !important;
            height: 36px !important;
            padding: 0 14px !important;
            font-size: 14px !important;
        }

        /* Enlace rojo CAMBIAR CONTRASEÑA */
        [data-fosso-card="1"] div[data-testid="stButton"] > button[kind="secondary"] {
            background: transparent !important;
            border: none !important;
            box-shadow: none !important;
            color: #B83A43 !important;
            font-family: 'League Spartan', sans-serif !important;
            font-size: 10px !important;
            font-weight: 700 !important;
            letter-spacing: 0.4px !important;
            padding: 2px 0 14px 4px !important;
            min-height: 0 !important;
            height: auto !important;
        }
        [data-fosso-card="1"] div[data-testid="stButton"] > button[kind="secondary"]:hover {
            text-decoration: underline !important;
            background: transparent !important;
        }

        /* Botón principal rojo cápsula */
        [data-fosso-card="1"] div[data-testid="stButton"] > button[kind="primary"] {
            background-color: #C93B4B !important;
            color: #FFFFFF !important;
            border: none !important;
            border-radius: 999px !important;
            height: 46px !important;
            max-width: 320px !important;
            margin: 12px auto 0 auto !important;
            display: block !important;
            font-family: 'League Spartan', sans-serif !important;
            font-size: 16px !important;
            font-weight: 700 !important;
            letter-spacing: 0.4px !important;
        }
        [data-fosso-card="1"] div[data-testid="stButton"] > button[kind="primary"]:hover {
            background-color: #A92E3C !important;
        }

        .fosso-welcome-title {
            font-family: 'League Spartan', sans-serif !important;
            color: #005B29 !important;
            font-size: 27px !important;
            font-weight: 800 !important;
            text-align: center !important;
            margin: 12px 0 14px 0 !important;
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
        f"<img src='{logo_uri}' alt='FOSSO'/>"
        if logo_uri
        else "<div class='fosso-title-erp'>FOSSO</div>"
    )

    _, col_mid, _ = st.columns([1.0, 1.8, 1.0])
    with col_mid:
        if vista == "bienvenida":
            usr = st.session_state.get("usuario_autenticado") or {}
            nombre_saludo = usr.get("nombre_saludo") or "Usuario"
            with st.container(border=True):
                st.markdown(
                    "<span data-fosso-anchor='card' style='display:none;'></span>"
                    f"<div class='fosso-logo-box'>{logo_html}</div>"
                    f"<div class='fosso-welcome-title'>Bienvenid@: {nombre_saludo}</div>"
                    f"<div class='fosso-spinner'></div>",
                    unsafe_allow_html=True,
                )
            time.sleep(1.2)
            st.session_state.entro_erp = True
            st.session_state.auth_vista = "login"
            st.rerun()

        elif vista == "cambiar_pass":
            with st.container(border=True):
                st.markdown(
                    "<span data-fosso-anchor='card' style='display:none;'></span>"
                    f"<div class='fosso-logo-box'>{logo_html}</div>"
                    f"<div class='fosso-title-erp'>Enterprise Resource Planning</div>"
                    f"<div class='fosso-form-wrap'>"
                    f"<div class='fosso-lbl'>DNI:</div>",
                    unsafe_allow_html=True,
                )
                dni_chg = st.text_input("DNI cambio", label_visibility="collapsed", key="chg_dni")

                st.markdown("<div class='fosso-lbl'>CONTRASEÑA ACTUAL:</div>", unsafe_allow_html=True)
                pass_act = st.text_input("Contraseña actual", type="password", label_visibility="collapsed", key="chg_actual")

                st.markdown("<div class='fosso-lbl'>NUEVA CONTRASEÑA:</div>", unsafe_allow_html=True)
                pass_new = st.text_input("Nueva contraseña", type="password", label_visibility="collapsed", key="chg_nueva")

                if st.button("← VOLVER A INICIAR SESIÓN", type="secondary", key="btn_volver_login"):
                    st.session_state.auth_vista = "login"
                    st.rerun()
                st.markdown("</div>", unsafe_allow_html=True)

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
            with st.container(border=True):
                st.markdown(
                    "<span data-fosso-anchor='card' style='display:none;'></span>"
                    f"<div class='fosso-logo-box'>{logo_html}</div>"
                    f"<div class='fosso-title-erp'>Enterprise Resource Planning</div>"
                    f"<div class='fosso-form-wrap'>"
                    f"<div class='fosso-lbl'>DNI:</div>",
                    unsafe_allow_html=True,
                )
                dni_in = st.text_input("DNI", label_visibility="collapsed", key="login_dni")

                st.markdown("<div class='fosso-lbl'>CONTRASEÑA:</div>", unsafe_allow_html=True)
                pass_in = st.text_input("CONTRASEÑA", type="password", label_visibility="collapsed", key="login_pass")

                if st.button("CAMBIAR CONTRASEÑA", type="secondary", key="btn_ir_cambiar_pass"):
                    st.session_state.auth_vista = "cambiar_pass"
                    st.rerun()
                st.markdown("</div>", unsafe_allow_html=True)

                if st.button("INGRESA AL ERP", type="primary", use_container_width=True, key="btn_ingresar_erp"):
                    ok, msg, usr = auth_mod.verificar_credenciales(dni_in, pass_in, db_module=db_mod)
                    if ok and usr:
                        st.session_state.usuario_autenticado = usr
                        st.session_state.auth_vista = "bienvenida"
                        st.rerun()
                    else:
                        st.error(msg)
