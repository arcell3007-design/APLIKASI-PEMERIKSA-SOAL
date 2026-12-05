def tampilkan_halaman_login():
    st.markdown(
        """
        <style>
            @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

            html, body, [data-testid="stAppViewContainer"] {
                font-family: 'Plus Jakarta Sans', sans-serif !important;
                background:
                    radial-gradient(circle at 18% 35%, rgba(163, 230, 53, 0.22) 0%, transparent 28%),
                    radial-gradient(circle at 85% 78%, rgba(52, 211, 153, 0.24) 0%, transparent 32%),
                    linear-gradient(135deg, #067655 0%, #0E8A68 50%, #055E43 100%) !important;
            }

            [data-testid="stAppViewContainer"] p,
            [data-testid="stAppViewContainer"] label,
            [data-testid="stAppViewContainer"] div {
                color: #0F172A;
            }

            [data-testid="stHeader"],
            #MainMenu,
            section[data-testid="stSidebar"] {
                display: none !important;
            }

            .block-container {
                padding-top: 2.2rem !important;
                padding-bottom: 2.2rem !important;
                max-width: 1100px !important;
            }

            .judul-lupa {
                font-size: 26px !important;
                font-weight: 800 !important;
                color: #0F172A !important;
                margin: 0 0 6px 0 !important;
            }
            .subjudul-lupa {
                font-size: 14px !important;
                font-weight: 500 !important;
                color: #334155 !important;
                margin: 0 0 18px 0 !important;
            }
            .label-field {
                font-size: 13.5px !important;
                font-weight: 700 !important;
                color: #0F172A !important;
                margin-bottom: 6px !important;
            }
            .notif-terkirim {
                background-color: #FCE7F3 !important;
                border: 1px solid #FBCFE8 !important;
                color: #9D174D !important;
                border-radius: 8px !important;
                padding: 12px 14px !important;
                font-size: 13.5px !important;
                font-weight: 600 !important;
                margin-bottom: 16px !important;
                line-height: 1.5 !important;
            }

            div[data-testid="stVerticalBlockBorderWrapper"] {
                background-color: #FFFFFF !important;
                border-radius: 18px !important;
                padding: 24px 28px !important;
                box-shadow: 0 20px 45px rgba(0, 0, 0, 0.24) !important;
                border: 1px solid #E2E8F0 !important;
            }

            div[data-testid="stForm"] {
                background-color: #FFFFFF !important;
                border: none !important;
                padding: 0 !important;
                box-shadow: none !important;
            }

            div[data-testid="stForm"] input {
                background-color: #EEF4FF !important;
                color: #0F172A !important;
                border: 1.5px solid #94A3B8 !important;
                border-radius: 999px !important;
                padding: 11px 18px !important;
                font-size: 14px !important;
            }

            div[data-testid="stFormSubmitButton"] button {
                background-color: #15803D !important;
                color: #FFFFFF !important;
                font-weight: 700 !important;
                font-size: 15px !important;
                border-radius: 999px !important;
                padding: 11px 22px !important;
                border: none !important;
                margin-top: 8px !important;
            }

            div[data-testid="stButton"] > button {
                background-color: #FFFFFF !important;
                color: #15803D !important;
                font-weight: 700 !important;
                border: 1.5px solid #15803D !important;
                border-radius: 999px !important;
            }
        </style>
        """,
        unsafe_allow_html=True,
    )

    view = st.session_state["auth_view"]
    _, col_tengah, _ = st.columns([1.1, 1.45, 1.1])

    with col_tengah:
        if st.session_state.get("auth_banner_msg"):
            msg_b = st.session_state["auth_banner_msg"]
            st.session_state["auth_banner_msg"] = ""
            if msg_b.startswith("ERROR:"):
                st.error(msg_b.replace("ERROR:", "", 1))
            else:
                st.success(msg_b)

        with st.container(border=True):
            if view == "forgot":
                st.markdown('<div class="judul-lupa">Lupa Password?</div>', unsafe_allow_html=True)
                st.markdown('<div class="subjudul-lupa">Masukkan Email anda untuk reset password</div>', unsafe_allow_html=True)

                if st.session_state.get("reset_sent_msg"):
                    st.markdown(
                        f'<div class="notif-terkirim">{st.session_state["reset_sent_msg"]}</div>',
                        unsafe_allow_html=True,
                    )
                    if st.session_state.get("reset_sim_link"):
                        st.caption(f"Mode uji coba (SMTP belum diatur) · Tautan reset: {st.session_state['reset_sim_link']}")
                        if st.button("🔗 Buka Halaman Buat Password Baru Sekarang", use_container_width=True):
                            tok = st.session_state["reset_sim_link"].split("reset_token=")[-1]
                            st.query_params["reset_token"] = tok
                            st.rerun()

                with st.form("form_lupa_password_email"):
                    st.markdown('<div class="label-field">Email</div>', unsafe_allow_html=True)
                    email_in = st.text_input(
                        "Email",
                        placeholder="Masukkan Email",
                        label_visibility="collapsed",
                    )
                    klik_kirim = st.form_submit_button("Kirim", use_container_width=True)

                    if klik_kirim:
                        if not email_in.strip():
                            st.warning("Silakan masukkan alamat email Anda.")
                        else:
                            ok_r, msg_r, sim_link = buat_dan_kirim_link_reset(email_in)
                            if ok_r:
                                st.session_state["reset_sent_msg"] = msg_r
                                st.session_state["reset_sim_link"] = sim_link
                                st.rerun()
                            else:
                                st.session_state["reset_sent_msg"] = ""
                                st.session_state["reset_sim_link"] = ""
                                st.error(msg_r)

                if st.button("← Kembali Ke Halaman Login", use_container_width=True):
                    st.session_state["reset_sent_msg"] = ""
                    st.session_state["reset_sim_link"] = ""
                    st.session_state["auth_view"] = "login"
                    st.rerun()

            elif view == "new_password":
                st.markdown('<div class="judul-lupa">Buat Password Baru</div>', unsafe_allow_html=True)
                st.markdown(
                    '<div class="subjudul-lupa">Kami menerima permintaan reset password. Silakan masukkan password baru anda!</div>',
                    unsafe_allow_html=True,
                )

                with st.form("form_buat_password_baru"):
                    st.markdown('<div class="label-field">Email</div>', unsafe_allow_html=True)
                    st.text_input(
                        "Email",
                        value=st.session_state.get("active_reset_email", ""),
                        disabled=True,
                        label_visibility="collapsed",
                    )
                    st.markdown('<div class="label-field" style="margin-top:10px;">Password Baru</div>', unsafe_allow_html=True)
                    pass_baru = st.text_input(
                        "Password Baru",
                        type="password",
                        placeholder="Masukkan Password Baru",
                        label_visibility="collapsed",
                    )
                    st.markdown('<div class="label-field" style="margin-top:10px;">Konfirmasi Password</div>', unsafe_allow_html=True)
                    pass_konf = st.text_input(
                        "Konfirmasi Password",
                        type="password",
                        placeholder="Konfirmasi password",
                        label_visibility="collapsed",
                    )
                    klik_ubah = st.form_submit_button("Ubah Password", use_container_width=True)

                    if klik_ubah:
                        if pass_baru != pass_konf:
                            st.error("Password baru dan konfirmasi password tidak sama.")
                        else:
                            ok_s, msg_s, email_s = simpan_password_baru_by_token(
                                st.session_state.get("active_reset_token", ""),
                                pass_baru,
                            )
                            if ok_s:
                                st.session_state["active_reset_token"] = ""
                                st.session_state["active_reset_email"] = ""
                                st.session_state["reset_sent_msg"] = ""
                                st.session_state["reset_sim_link"] = ""
                                st.session_state["login_prefill_id"] = email_s
                                st.session_state["auth_banner_msg"] = msg_s
                                st.session_state["auth_view"] = "login"
                                st.rerun()
                            else:
                                st.error(msg_s)

                if st.button("← Kembali Ke Halaman Login", use_container_width=True):
                    st.session_state["active_reset_token"] = ""
                    st.session_state["active_reset_email"] = ""
                    st.session_state["auth_view"] = "login"
                    st.rerun()

            elif view == "register":
                st.markdown('<div class="judul-lupa">Daftar Akun Baru</div>', unsafe_allow_html=True)
                st.markdown('<div class="subjudul-lupa">Buat username, daftarkan email aktif, dan atur password</div>', unsafe_allow_html=True)

                if st.session_state.get("pending_konfirmasi_email"):
                    email_p = st.session_state["pending_konfirmasi_email"]
                    sim_p = st.session_state.get("pending_konfirmasi_sim", "")
                    st.info(f"Konfirmasi email untuk **{email_p}** agar akun aktif dan bisa digunakan.")
                    if sim_p:
                        kode_sim, link_sim = sim_p.split("|", 1)
                        st.caption(f"Kode konfirmasi uji coba: **{kode_sim}**")
                        if st.button("🔗 Klik Link Konfirmasi Email & Ke Halaman Login", use_container_width=True):
                            tok_k = link_sim.split("konfirmasi=")[-1]
                            st.query_params["konfirmasi"] = tok_k
                            st.rerun()

                    with st.form("form_konfirmasi_kode_daftar"):
                        kode_in = st.text_input("Kode Konfirmasi Email", placeholder="Masukkan 6 digit kode konfirmasi")
                        klik_konf = st.form_submit_button("Konfirmasi & Ke Halaman Login", use_container_width=True)
                        if klik_konf:
                            ok_c, msg_c, em_c = konfirmasi_akun_dengan_kode(kode_in)
                            if ok_c:
                                st.session_state["pending_konfirmasi_email"] = ""
                                st.session_state["pending_konfirmasi_sim"] = ""
                                st.session_state["login_prefill_id"] = em_c or email_p
                                st.session_state["auth_banner_msg"] = msg_c
                                st.session_state["auth_view"] = "login"
                                st.rerun()
                            else:
                                st.error(msg_c)
                else:
                    with st.form("form_daftar_akun_baru"):
                        st.markdown('<div class="label-field">Username</div>', unsafe_allow_html=True)
                        u_reg = st.text_input("Username", placeholder="Masukkan username", label_visibility="collapsed")
                        st.markdown('<div class="label-field" style="margin-top:8px;">Email</div>', unsafe_allow_html=True)
                        e_reg = st.text_input("Email", placeholder="Masukkan email aktif", label_visibility="collapsed")
                        st.markdown('<div class="label-field" style="margin-top:8px;">Password</div>', unsafe_allow_html=True)
                        p_reg = st.text_input("Password", type="password", placeholder="Minimal 6 karakter", label_visibility="collapsed")
                        st.markdown('<div class="label-field" style="margin-top:8px;">Konfirmasi Password</div>', unsafe_allow_html=True)
                        p_reg2 = st.text_input("Konfirmasi Password", type="password", placeholder="Ulangi password", label_visibility="collapsed")
                        klik_reg = st.form_submit_button("Daftar & Kirim Email Konfirmasi", use_container_width=True)

                        if klik_reg:
                            if not u_reg.strip() or not e_reg.strip() or not p_reg:
                                st.warning("Semua kolom pendaftaran wajib diisi.")
                            elif p_reg != p_reg2:
                                st.error("Konfirmasi password tidak sama.")
                            else:
                                ok_d, msg_d, sim_d = buat_akun_menunggu_konfirmasi(u_reg, e_reg, p_reg)
                                if ok_d:
                                    st.session_state["pending_konfirmasi_email"] = e_reg.strip().lower()
                                    st.session_state["pending_konfirmasi_sim"] = sim_d
                                    st.session_state["auth_banner_msg"] = msg_d
                                    st.rerun()
                                else:
                                    st.error(msg_d)

                if st.button("← Kembali Ke Halaman Login", use_container_width=True):
                    st.session_state["auth_view"] = "login"
                    st.rerun()

            else:
                st.markdown('<div class="judul-lupa">Masuk Ke Sistem</div>', unsafe_allow_html=True)
                st.markdown('<div class="subjudul-lupa">PONPES AR-RAHMAN DDI GALLA RAYA · Kec. Mandalle</div>', unsafe_allow_html=True)

                with st.form("form_login_utama"):
                    st.markdown('<div class="label-field">Username atau Email</div>', unsafe_allow_html=True)
                    id_login = st.text_input(
                        "Username atau Email",
                        value=st.session_state.get("login_prefill_id", ""),
                        placeholder="Masukkan username atau email",
                        label_visibility="collapsed",
                    )
                    st.markdown('<div class="label-field" style="margin-top:8px;">Password</div>', unsafe_allow_html=True)
                    pw_login = st.text_input(
                        "Password",
                        type="password",
                        placeholder="Masukkan password",
                        label_visibility="collapsed",
                    )
                    klik_login = st.form_submit_button("Masuk", use_container_width=True)

                    if klik_login:
                        ok_l, user_l, err_l = verifikasi_login_pengguna(id_login, pw_login)
                        if ok_l:
                            st.session_state["sudah_login"] = True
                            st.session_state["user_aktif"] = user_l
                            st.session_state["login_prefill_id"] = ""
                            st.rerun()
                        else:
                            st.error(err_l)

                c_lupa, c_daftar = st.columns(2)
                with c_lupa:
                    if st.button("Lupa Password?", use_container_width=True):
                        st.session_state["reset_sent_msg"] = ""
                        st.session_state["reset_sim_link"] = ""
                        st.session_state["auth_view"] = "forgot"
                        st.rerun()
                with c_daftar:
                    if st.button("Daftar Akun Baru", use_container_width=True):
                        st.session_state["auth_view"] = "register"
                        st.rerun()
