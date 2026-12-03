        if c2.button("Next ➜", type="primary", disabled=chosen.empty):
            ss.flow_pairs = [(int(r["Item"]), int(r["Qty this DN"])) for _, r in chosen.iterrows()]
            ss.flow_step = 3
            st.rerun()
        return

    # ---- step 3
    st.subheader("Delivery details")
    d = details_form("flow_d", h)
    lines = snapshot(items, ss.flow_pairs)
    st.metric("Total pieces", sum(l["qty"] for l in lines))
    saved_no = ss.get("flow_saved")
    b1, b2 = st.columns(2)
    if b1.button("⬅ Back"):
        ss.flow_step = 2
        st.rerun()
    if db:
        da = d["da_no"]
        bad = not re.fullmatch(r"[A-Za-z0-9_-]+", da or "")
        taken = (not bad) and os.path.exists(adv_path(da)) and saved_no != da
        if bad:
            st.info("Type the Delivery Advice # to save it.")
        if taken:
            st.error(f"{da} is already saved. Open it in **4. Saved Delivery Advices** to edit it.")
        if b2.button("💾 Save changes" if saved_no == da else "💾 Save Delivery Advice", type="primary",
                     disabled=bad or taken):
            save_advice(to_record(d, doc_id, lines))
            ss.flow_saved = da
            st.rerun()
        if saved_no == da and not bad:
            st.success(f"Saved as {da}. The quantities were taken out of the database.")
            st.download_button("📥 Download Delivery Advice PDF", advice_pdf(d, lines),
                               file_name=f"DELIVERY_ADVICE_{da}_{h['order_no']}.pdf",
                               mime="application/pdf", type="primary")
            if st.button("🆕 Make another Delivery Advice"):
                flow_reset()
                st.rerun()
    else:
        b2.download_button("📥 Download Delivery Advice PDF", advice_pdf(d, lines),
                           file_name=f"DELIVERY_ADVICE_{d['da_no'] or 'NEW'}_{h['order_no']}.pdf",
                           mime="application/pdf", type="primary")
        if st.button("🆕 Start again"):
            flow_reset()
            st.rerun()


# ---------------------------------------------------------------- 3: orders database
def upload_ui():
    st.write("Upload **Order Confirmation**, **Work Order** or **Delivery Note** PDFs of any customer "
             "(many at once is fine). The app reads every detail. Check it, fix anything wrong, then "
             "press **Save**.")
    ups = st.file_uploader("PDFs", type=["pdf"], accept_multiple_files=True, key="db_up")
    for up in ups or []:
        key = f"{up.name}_{up.size}"
        try:
            hdr, its = parse_order_pdf(up.getvalue())
        except Exception as e:
            st.error(f"{up.name}: could not read ({e}).")
            continue
        label = (f"{up.name}  -  {hdr['doc_type']}  |  Order {hdr['order_no'] or '?'}  |  "
                 f"{len(its)} items read")
        with st.expander(label, expanded=len(ups) == 1):
            if not hdr["order_no"] and not its:
                st.error("No text found in this PDF (maybe a scanned picture).")
                continue
            c1, c2, c3, c4 = st.columns(4)
            hdr["order_no"] = c1.text_input("Work order", hdr["order_no"], key=key + "o")
            hdr["pi_no"] = c2.text_input("PI no.", hdr["pi_no"], key=key + "p")
            hdr["dn_no"] = c3.text_input("Delivery note no.", hdr["dn_no"], key=key + "d")
            hdr["partial_no"] = c4.text_input("Partial no.", hdr["partial_no"], key=key + "pa")
            c5, c6, c7 = st.columns(3)
            hdr["customer"] = c5.text_input("Customer", hdr["customer"], key=key + "c")
            hdr["project"] = c6.text_input("Project", hdr["project"], key=key + "pr")
            hdr["destination"] = c7.text_input("Destination", hdr["destination"], key=key + "de")
            hdr["reference"] = st.text_input("Reference", hdr["reference"], key=key + "r")
            st.caption("Items (you can edit any cell, add or delete rows):")
            df_it = pd.DataFrame(its, columns=["item_no", "ref", "width", "height", "order_qty",
                                               "description"])
            ed = st.data_editor(df_it, num_rows="dynamic", hide_index=True, use_container_width=True,
                                key=key + "t")
            if st.button("💾 Save to database", key=key + "s", type="primary"):
                ed = ed.dropna(subset=["item_no", "width", "height"])
                final = [dict(item_no=int(r.item_no), ref=str(r.ref or ""), width=int(r.width),
                              height=int(r.height), order_qty=int(r.order_qty or 1),
                              description=str(r.description or "")) for r in ed.itertuples()]
                if not re.fullmatch(r"\d{8}", hdr["order_no"].strip()):
                    st.error("Work order must be 8 digits.")
                elif not final:
                    st.error("No items to save.")
                else:
                    hdr["order_no"] = hdr["order_no"].strip()
                    save_doc(hdr, final, up.getvalue())
                    ss.flash = f"{up.name} saved to the database."
                    st.rerun()


def page_database():
    st.subheader("Orders Database")
    idx = load_index()
    with st.expander("➕ Upload orders / delivery notes (PDF)", expanded=not idx):
        upload_ui()
    if not idx:
        st.info("The database is empty. Upload your first order above.")
        return
    dm = delivered_map()
    q = st.text_input("🔍 Search (order, PI, delivery note, customer, project)").strip().lower()
    docs = [r for r in idx if not q or q in " ".join(
        str(r.get(k, "")) for k in ("order_no", "pi_no", "dn_no", "partial_no", "customer", "project")).lower()]

    summary, item_rows = [], []
    for r in docs:
        h, its = get_doc(r)
        ordered = sum(i["order_qty"] for i in its)
        deliv = sum(dm.get((r["doc_id"], i["item_no"]), {}).get("qty", 0) for i in its)
        avail = sum(max(0, i["order_qty"] - dm.get((r["doc_id"], i["item_no"]), {}).get("qty", 0)) for i in its)
        summary.append({"Type": r["doc_type"], "Order": r["order_no"], "PI": r["pi_no"],
                        "Delivery Note": r["dn_no"], "Partial": r.get("partial_no", ""),
                        "Customer": r["customer"], "Project": r["project"], "Items": len(its),
                        "Ordered": ordered, "Delivered": deliv, "Available": avail})
        for i in its:
            e = dm.get((r["doc_id"], i["item_no"]), dict(qty=0, das={}))
            item_rows.append({"Order": r["order_no"], "Customer": r["customer"], "Item": i["item_no"],
                              "Ref": i["ref"], "Size (W x H)": f"{i['width']} x {i['height']}",
                              "Ordered": i["order_qty"], "Delivered": e["qty"],
                              "Available": max(0, i["order_qty"] - e["qty"]),
                              "In Delivery Advice": ", ".join(f"{k} ({v})" for k, v in e["das"].items()),
                              "_doc": r["doc_id"]})
    st.markdown("**All orders**")
    sdf = pd.DataFrame(summary)
    st.dataframe(sdf, hide_index=True, use_container_width=True)
    if summary:
        t1, t2, t3 = st.columns(3)
        t1.metric("Total ordered", int(sdf["Ordered"].sum()))
        t2.metric("In delivery advices", int(sdf["Delivered"].sum()))
        t3.metric("Available now", int(sdf["Available"].sum()))

    st.markdown("**Items**")
    labels = {r["doc_id"]: f"{r['order_no']} | {r['doc_type']} | {r['customer']}" for r in docs}
    pick = st.selectbox("Show items of", ["All orders above"] + list(labels),
                        format_func=lambda k: k if k == "All orders above" else labels[k])
    idf = pd.DataFrame(item_rows)
    if not idf.empty:
        if pick != "All orders above":
            idf = idf[idf["_doc"] == pick]
        only = st.checkbox("Only items that still have quantity available")
        if only:
            idf = idf[idf["Available"] > 0]
        st.dataframe(idf.drop(columns="_doc"), hide_index=True, use_container_width=True)

    with st.expander("🗑 Delete an order from the database"):
        victim = st.selectbox("Order to delete", list(labels), format_func=lambda k: labels[k], key="del_doc")
        st.caption("Delivery advices already saved for it stay in **4. Saved Delivery Advices**.")
        if st.checkbox("Yes, delete it") and st.button("Delete order"):
            delete_doc(victim)
            ss.flash = "Order deleted."
            st.rerun()


# ---------------------------------------------------------------- 4: saved delivery advices
def page_advices():
    st.subheader("Saved Delivery Advices")
    recs = load_advices()
    if not recs:
        st.info("No delivery advice saved yet. Make one in **1. Make Delivery Advice**.")
        return
    docs = {r["doc_id"]: r for r in load_index()}

    def hay(rec):
        d = docs.get(rec.get("doc_id"), {})
        return " ".join(str(x) for x in (rec["da_no"], rec["order_no"], d.get("pi_no", ""),
                                         d.get("dn_no", ""), d.get("partial_no", ""), rec["customer"],
                                         rec["project"], rec["truck"])).lower()

    q = st.text_input("🔍 Find", placeholder="Delivery Advice no. / Order no. / PI no. / "
                      "Delivery Note no. / customer").strip().lower()
    matches = [r for r in recs if all(w in hay(r) for w in q.split())] if q else recs
    if not matches:
        st.warning("Nothing found. Check the number and try again.")
        return
    shown = matches if q else matches[:5]
    st.dataframe(pd.DataFrame([{
        "Delivery Advice #": r["da_no"], "Date": r["date"], "Order": r["order_no"],
        "PI": docs.get(r.get("doc_id"), {}).get("pi_no", ""),
        "Delivery Note": docs.get(r.get("doc_id"), {}).get("dn_no", ""),
        "Customer": r["customer"], "Truck": r["truck"],
        "Pieces": sum(int(l["qty"]) for l in r["lines"])} for r in shown]),
        hide_index=True, use_container_width=True, height=int(min(36 * (len(shown) + 1) + 4, 220)))
    if not q and len(matches) > 5:
        st.caption(f"Showing the latest 5 of {len(matches)}. Type in **Find** to search the others.")

    st.markdown("**Open one to edit, download or delete**")
    nos = [r["da_no"] for r in matches]
