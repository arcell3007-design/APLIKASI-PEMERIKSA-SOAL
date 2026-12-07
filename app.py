st.markdown("---")
st.markdown("**🗂️ Arsip Rekapitulasi Tersimpan (Dapat Dibuka & Diunduh dari Mana Saja):**")
arsip_tersimpan = muat_arsip_rekap()

if "arsip_halaman" not in st.session_state:
    st.session_state["arsip_halaman"] = 1

with st.container(border=True):
    st.markdown(
        """
        <style>
            .st-key-arsip_header_row > div {
                background: linear-gradient(90deg, #067655 0%, #055E43 100%) !important;
                border-radius: 8px !important;
                padding: 8px 10px !important;
                margin-bottom: 4px !important;
            }
            .st-key-arsip_header_row p,
            .st-key-arsip_header_row div {
                color: #FFFFFF !important;
                -webkit-text-fill-color: #FFFFFF !important;
                font-weight: 700 !important;
                font-size: 12.5px !important;
            }
            .st-key-arsip_row_even > div {
                background-color: #FFFFFF !important;
                border-radius: 6px !important;
                padding: 4px 8px !important;
                margin-bottom: 3px !important;
            }
            .st-key-arsip_row_odd > div {
                background-color: #ECFDF5 !important;
                border-radius: 6px !important;
                padding: 4px 8px !important;
                margin-bottom: 3px !important;
            }
            .arsip-cell-txt {
                font-size: 13px !important;
                color: #0F172A !important;
                -webkit-text-fill-color: #0F172A !important;
                padding-top: 6px !important;
                white-space: nowrap;
                overflow: hidden;
                text-overflow: ellipsis;
            }
            .arsip-cell-num {
                font-size: 13px !important;
                font-weight: 600 !important;
                color: #0F172A !important;
                -webkit-text-fill-color: #0F172A !important;
                padding-top: 6px !important;
                text-align: center !important;
            }
        </style>
        """,
        unsafe_allow_html=True,
    )

    if arsip_tersimpan:
        top_c1, top_c2, top_c3 = st.columns([3.5, 1.3, 0.5])
        with top_c1:
            cari_arsip = st.text_input(
                "Cari arsip",
                placeholder="🔍 Search judul, kelas, tingkatan, atau periode...",
                label_visibility="collapsed",
                key="input_cari_arsip",
            )
        with top_c2:
            if st.button("↻ Muat Baru", use_container_width=True, key="btn_muat_ulang_arsip"):
                st.session_state["arsip_halaman"] = 1
                st.rerun()
        with top_c3:
            st.markdown("<div style='padding-top:6px;text-align:center;'>☰</div>", unsafe_allow_html=True)

        q_arsip = (cari_arsip or "").strip().lower()
        arsip_terfilter = []
        for idx_asli, item_a in enumerate(arsip_tersimpan):
            gab_teks = " ".join([
                str(item_a.get("disimpan_pada", "")),
                str(item_a.get("judul", "")),
                str(item_a.get("tingkatan", "")),
                str(item_a.get("kelas", "")),
                str(item_a.get("tahun_ajaran", "")),
                str(item_a.get("semester", "")),
            ]).lower()
            if not q_arsip or q_arsip in gab_teks:
                arsip_terfilter.append((idx_asli, item_a))

        per_hal = 8
        total_data = len(arsip_terfilter)
        total_hal = max(1, (total_data + per_hal - 1) // per_hal)
        hal_aktif = min(max(1, int(st.session_state.get("arsip_halaman", 1))), total_hal)
        st.session_state["arsip_halaman"] = hal_aktif

        awal_idx = (hal_aktif - 1) * per_hal
        akhir_idx = awal_idx + per_hal
        halaman_items = arsip_terfilter[awal_idx:akhir_idx]

        if halaman_items:
            with st.container(key="arsip_header_row"):
                h1, h2, h3, h4, h5, h6, h7 = st.columns([1.45, 2.55, 0.95, 1.05, 1.45, 0.95, 1.45])
                h1.markdown("Waktu Simpan")
                h2.markdown("Judul Rekap")
                h3.markdown("Tingkatan")
                h4.markdown("Kelas")
                h5.markdown("Periode")
                h6.markdown("Jumlah Peserta")
                h7.markdown("<div style='text-align:center;'>Aksi</div>", unsafe_allow_html=True)

            for pos_r, (idx_asli, a) in enumerate(halaman_items):
                ar_id = a.get("id", f"arsip_{idx_asli}")
                row_key = "arsip_row_even" if pos_r % 2 == 0 else "arsip_row_odd"
                periode_str = f"{a.get('tahun_ajaran', '')} {a.get('semester', '')}".strip()

                with st.container(key=row_key):
                    c1, c2, c3, c4, c5, c6, c7 = st.columns([1.45, 2.55, 0.95, 1.05, 1.45, 0.95, 1.45])
                    with c1:
                        st.markdown(f"<div class='arsip-cell-txt'>{a.get('disimpan_pada', '-')}</div>", unsafe_allow_html=True)
                    with c2:
                        st.markdown(f"<div class='arsip-cell-txt'>{a.get('judul', '-')}</div>", unsafe_allow_html=True)
                    with c3:
                        st.markdown(f"<div class='arsip-cell-txt'>{a.get('tingkatan', '-')}</div>", unsafe_allow_html=True)
                    with c4:
                        st.markdown(f"<div class='arsip-cell-txt'>{a.get('kelas', '-')}</div>", unsafe_allow_html=True)
                    with c5:
                        st.markdown(f"<div class='arsip-cell-txt'>{periode_str or '-'}</div>", unsafe_allow_html=True)
                    with c6:
                        st.markdown(f"<div class='arsip-cell-num'>{int(a.get('jumlah_peserta', 0))}</div>", unsafe_allow_html=True)
                    with c7:
                        b_dl, b_del = st.columns([1.45, 0.65])
                        with b_dl:
                            excel_ar_bytes = buat_excel_dari_arsip(a, kop_aktif)
                            if excel_ar_bytes:
                                st.download_button(
                                    label="⬇ Unduh",
                                    data=excel_ar_bytes,
                                    file_name=f"Arsip_{str(a.get('kelas', 'Rekap')).replace(' ', '_')}_{ar_id}.xlsx",
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                    key=f"dl_arsip_{ar_id}_{idx_asli}",
                                    use_container_width=True,
                                )
                            else:
                                st.caption("-")
                        with b_del:
                            if st.button("✕", key=f"del_arsip_{ar_id}_{idx_asli}", help="Hapus arsip ini", use_container_width=True):
                                hapus_arsip_rekap_by_id(ar_id)
                                st.rerun()

            st.markdown("<div style='height: 8px;'></div>", unsafe_allow_html=True)
            p_info, p_prev, p_num, p_next = st.columns([5.2, 1.2, 0.8, 1.2])
            with p_info:
                st.caption(f"Menampilkan {awal_idx + 1}–{min(akhir_idx, total_data)} dari {total_data} arsip")
            with p_prev:
                if st.button("Sebelumnya", disabled=(hal_aktif <= 1), use_container_width=True, key="arsip_prev"):
                    st.session_state["arsip_halaman"] = hal_aktif - 1
                    st.rerun()
            with p_num:
                st.markdown(f"<div style='text-align:center;padding-top:6px;font-weight:700;'>{hal_aktif} / {total_hal}</div>", unsafe_allow_html=True)
            with p_next:
                if st.button("Selanjutnya", disabled=(hal_aktif >= total_hal), use_container_width=True, key="arsip_next"):
                    st.session_state["arsip_halaman"] = hal_aktif + 1
                    st.rerun()
        else:
            st.info("Tidak ada arsip yang cocok dengan kata kunci pencarian.")

        st.markdown("---")
        b_arc1, b_arc2 = st.columns([1.4, 2.6])
        with b_arc1:
            st.download_button(
                label="💾 Backup Arsip JSON",
                data=json.dumps(arsip_tersimpan, indent=2, ensure_ascii=False).encode("utf-8"),
                file_name=f"arsip_rekap_{date.today().isoformat()}.json",
                mime="application/json",
            )
        with b_arc2:
            up_arsip_json = st.file_uploader("♻️ Pulihkan / Gabungkan File Arsip JSON:", type=["json"], key="restore_arsip_json")
            if up_arsip_json is not None:
                try:
                    data_ar_in = json.loads(up_arsip_json.getvalue().decode("utf-8"))
                    if isinstance(data_ar_in, list):
                        existing_ids = {x.get("id") for x in arsip_tersimpan}
                        for item_in in data_ar_in:
                            if isinstance(item_in, dict) and item_in.get("id") not in existing_ids:
                                arsip_tersimpan.append(item_in)
                                existing_ids.add(item_in.get("id"))
                        simpan_arsip_rekap(arsip_tersimpan)
                        st.success("Arsip JSON berhasil dipulihkan.")
                        st.rerun()
                    else:
                        st.error("Format file JSON arsip harus berupa daftar (list).")
                except Exception as err_ar:
                    st.error(f"Gagal memulihkan arsip JSON: {err_ar}")
    else:
        st.caption("Belum ada arsip rekapitulasi tersimpan. Setiap pemeriksaan atau penyimpanan rekap akan otomatis masuk ke daftar ini.")
