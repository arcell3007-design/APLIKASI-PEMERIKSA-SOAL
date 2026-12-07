def tampilkan_preview_pdf_6inch(pdf_bytes: bytes, judul_file: str = "Dokumen PDF") -> None:
    st.markdown(
        f"""
        <div style="font-size: 12px; font-weight: 700; color: #065F46; margin-top: 8px; margin-bottom: 6px;">
            Pratinjau PDF (~6 inci): {judul_file}
        </div>
        """,
        unsafe_allow_html=True,
    )

    thumbnails: list[bytes] = []
    halaman_hd: list[bytes] = []
    try:
        import pypdfium2 as pdfium  # type: ignore

        pdf_doc = pdfium.PdfDocument(io.BytesIO(pdf_bytes))
        for idx_p in range(len(pdf_doc)):
            page = pdf_doc[idx_p]

            thumb_img = page.render(scale=0.35).to_pil()
            buf_t = io.BytesIO()
            thumb_img.save(buf_t, format="PNG")
            thumbnails.append(buf_t.getvalue())

            hd_img = page.render(scale=1.6).to_pil()
            buf_h = io.BytesIO()
            hd_img.save(buf_h, format="PNG")
            halaman_hd.append(buf_h.getvalue())
    except Exception:
        thumbnails = []
        halaman_hd = []

    if not halaman_hd:
        teks_fallback = ekstrak_teks_pdf(pdf_bytes)
        if teks_fallback:
            st.text_area("Pratinjau Teks PDF:", value=teks_fallback[:3000], height=240, disabled=True)
        else:
            st.warning("Pratinjau visual tidak tersedia untuk PDF ini; file tetap diproses saat klik MULAI PERIKSA.")
        st.download_button(
            label=f"⬇️ Unduh {judul_file}",
            data=pdf_bytes,
            file_name=judul_file,
            mime="application/pdf",
            key=f"dl_pdf_fb_{judul_file}",
        )
        return

    key_hal_aktif = f"pdf_viewer_hal_{judul_file}"
    if key_hal_aktif not in st.session_state:
        st.session_state[key_hal_aktif] = 0
    total_hal = len(halaman_hd)
    hal_idx = max(0, min(int(st.session_state[key_hal_aktif]), total_hal - 1))
    st.session_state[key_hal_aktif] = hal_idx

    st.markdown(
        '<div style="max-width: 6in; border: 1.5px solid #94A3B8; border-radius: 10px; padding: 8px; background: #1E293B;">',
        unsafe_allow_html=True,
    )

    col_nav1, col_nav2, col_nav3, col_nav4 = st.columns([1.0, 1.4, 1.0, 1.4])
    with col_nav1:
        if st.button("◀", key=f"prev_pdf_{judul_file}", disabled=(hal_idx <= 0), use_container_width=True):
            st.session_state[key_hal_aktif] = hal_idx - 1
            st.rerun()
    with col_nav2:
        st.markdown(
            f"<div style='text-align:center; color:#FFFFFF; font-size:12px; font-weight:700; padding-top:6px;'>{hal_idx + 1} / {total_hal}</div>",
            unsafe_allow_html=True,
        )
    with col_nav3:
        if st.button("▶", key=f"next_pdf_{judul_file}", disabled=(hal_idx >= total_hal - 1), use_container_width=True):
            st.session_state[key_hal_aktif] = hal_idx + 1
            st.rerun()
    with col_nav4:
        skala_persen = st.selectbox(
            "Zoom",
            options=[75, 100, 125],
            index=1,
            format_func=lambda z: f"{z}%",
            key=f"zoom_pdf_{judul_file}",
            label_visibility="collapsed",
        )

    kol_thumb, kol_utama = st.columns([1.1, 3.2], gap="small")

    with kol_thumb:
        st.markdown(
            "<div style='max-height: 360px; overflow-y: auto; background: #334155; padding: 6px; border-radius: 8px;'>",
            unsafe_allow_html=True,
        )
        for idx_t, t_bytes in enumerate(thumbnails):
            st.image(t_bytes, use_container_width=True)
            label_t = f"• {idx_t + 1}" if idx_t == hal_idx else f"{idx_t + 1}"
            if st.button(
                label_t,
                key=f"thumb_btn_{judul_file}_{idx_t}",
                type="primary" if idx_t == hal_idx else "secondary",
                use_container_width=True,
            ):
                st.session_state[key_hal_aktif] = idx_t
                st.rerun()
        st.markdown("</div>", unsafe_allow_html=True)

    with kol_utama:
        lebar_px = int(576 * (int(skala_persen) / 100.0))
        lebar_px = max(240, min(lebar_px, 576))
        st.markdown(
            "<div style='max-height: 360px; overflow: auto; background: #475569; padding: 8px; border-radius: 8px; text-align: center;'>",
            unsafe_allow_html=True,
        )
        st.image(halaman_hd[hal_idx], width=lebar_px)
        st.markdown("</div>", unsafe_allow_html=True)

    st.markdown("</div>", unsafe_allow_html=True)

    st.download_button(
        label=f"⬇️ Unduh {judul_file}",
        data=pdf_bytes,
        file_name=judul_file,
        mime="application/pdf",
        key=f"dl_pdf_{judul_file}",
    )
