import streamlit as st
import pandas as pd
from datetime import datetime, date
from io import BytesIO
import os

st.set_page_config(page_title="样品库存管理", layout="wide")

SAMPLES_FILE = "samples.csv"
INBOUND_FILE = "inbound.csv"
STOCKTAKE_FILE = "stocktake.csv"

SAMPLE_COLS = ["样品编码", "样品名称", "规格", "类型", "包含样品", "保质期(天)", "预警数量(袋)", "备注"]
INBOUND_COLS = ["入库单号", "样品编码", "样品名称", "规格", "类型", "数量(袋)", "生产日期", "保质期(天)", "到期日期", "入库日期", "备注"]
STOCKTAKE_COLS = ["盘点单号", "盘点日期", "入库单号", "样品编码", "样品名称", "类型", "生产日期", "到期日期", "剩余数量(袋)", "备注"]


def ensure_cols(df, cols):
    df = df.copy()
    for c in cols:
        if c not in df.columns:
            df[c] = ""
    return df[cols].fillna("")


def load(path, cols):
    if os.path.exists(path):
        df = pd.read_csv(path, dtype=str)
        rename_map = {
            "数量": "数量(袋)", "剩余数量": "剩余数量(袋)", "预警数量": "预警数量(袋)",
            "保质期": "保质期(天)", "保质期（天）": "保质期(天)", "保质期天数": "保质期(天)",
            "编码": "样品编码", "名称": "样品名称"
        }
        df = df.rename(columns=rename_map)
        return ensure_cols(df, cols)
    return pd.DataFrame(columns=cols)


def save(df, path):
    df.to_csv(path, index=False)


for key, path, cols in [
    ("samples", SAMPLES_FILE, SAMPLE_COLS),
    ("inbound", INBOUND_FILE, INBOUND_COLS),
    ("stocktake", STOCKTAKE_FILE, STOCKTAKE_COLS),
]:
    if key not in st.session_state:
        st.session_state[key] = load(path, cols)

samples = ensure_cols(st.session_state.samples, SAMPLE_COLS)
inbound = ensure_cols(st.session_state.inbound, INBOUND_COLS)
stocktake = ensure_cols(st.session_state.stocktake, STOCKTAKE_COLS)

st.title("🧪 样品库存管理（单品 / 套装 / 成品分开）")


def parse_int(v, default=0):
    try:
        return int(float(str(v).strip()))
    except:
        return default


def parse_comp(comp_str):
    parts = [p.strip() for p in str(comp_str).split("+") if p.strip()]
    res = []
    for p in parts:
        if "×" in p:
            c, n = p.split("×", 1)
        elif "*" in p:
            c, n = p.split("*", 1)
        else:
            c, n = p, "1"
        res.append((c.strip(), parse_int(n, 1)))
    return res


def make_inbound_key(code, prod_date, in_date, qty):
    return f"{str(code).strip()}|{str(prod_date).strip()}|{str(in_date).strip()}|{int(qty)}"


def set_tree_html(samples_df, inbound_df):
    sdf = ensure_cols(samples_df, SAMPLE_COLS)
    indf = ensure_cols(inbound_df, INBOUND_COLS)
    set_samples = sdf[sdf["类型"].astype(str).str.strip() == "套装"]
    if set_samples.empty:
        return "<p>暂无套装</p>"
    html = ""
    for _, sr in set_samples.iterrows():
        html += f"<div style='margin-bottom:18px'><b>{sr['样品编码']} | {sr['样品名称']}</b>（套装）<ul>"
        comps = parse_comp(sr.get("包含样品", ""))
        if not comps:
            html += "<li>未填写包含样品</li>"
        for c, n in comps:
            m = sdf[sdf["样品编码"] == c]
            if m.empty:
                html += f"<li>{c} × {n}（目录未找到）</li>"
                continue
            r = m.iloc[0]
            html += f"<li>{c} | {r['样品名称']} | {r['规格']} × {n} 包"
            inb = indf[indf["样品编码"] == c].copy()
            if inb.empty:
                html += "<br><span style='color:gray'>暂无入库批次</span>"
            else:
                inb["到期日期"] = pd.to_datetime(inb["到期日期"], errors="coerce")
                inb = inb.sort_values("到期日期")
                html += "<ul>"
                for _, b in inb.iterrows():
                    prod = b.get("生产日期", "")
                    exp = b["到期日期"].strftime("%Y-%m-%d") if pd.notna(b["到期日期"]) else ""
                    qty = b.get("数量(袋)", "")
                    html += f"<li>生产日期：{prod} ｜ 到期：{exp} ｜ 入库：{qty} 袋</li>"
                html += "</ul>"
            html += "</li>"
        html += "</ul></div>"
    return html


def show_by_type(df, cols_show):
    df = ensure_cols(df, cols_show)
    for t in ["单品", "套装", "成品"]:
        sub = df[df["类型"].astype(str).str.strip() == t]
        st.markdown(f"**{t}**（{len(sub)} 条）")
        if sub.empty:
            st.caption("暂无")
        else:
            st.dataframe(sub[cols_show], use_container_width=True, hide_index=True)


# ===== 一键下载全部数据 =====
buffer_all = BytesIO()
with pd.ExcelWriter(buffer_all, engine="openpyxl") as writer:
    samples.to_excel(writer, index=False, sheet_name="样品目录")
    inbound.to_excel(writer, index=False, sheet_name="入库记录")
    stocktake.to_excel(writer, index=False, sheet_name="盘点记录")
buffer_all.seek(0)

st.download_button(
    label="⬇️ 一键下载全部数据（Excel）",
    data=buffer_all,
    file_name=f"样品数据备份_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    key="download_all"
)

tab1, tab2, tab3, tab4, tab5 = st.tabs(
    ["样品目录", "入库登记", "批量盘点", "库存与预警", "使用量统计"]
)

# ================= 样品目录 =================
with tab1:
    st.subheader("上传样品目录")
    st.caption("列名：样品编码、样品名称、规格、类型、包含样品、保质期(天)、预警数量(袋)、备注。上传会覆盖当前目录。")

    uploaded = st.file_uploader("选择样品目录文件", type=["csv", "xlsx"])
    if uploaded is not None:
        try:
            if uploaded.name.endswith(".csv"):
                df_up = pd.read_csv(uploaded, dtype=str)
            else:
                df_up = pd.read_excel(uploaded, dtype=str)
            df_up = df_up.rename(columns={
                "编码": "样品编码", "样品名": "样品名称", "名称": "样品名称",
                "保质期": "保质期(天)", "保质期天数": "保质期(天)", "保质期（天）": "保质期(天)",
                "预警数量": "预警数量(袋)", "预警": "预警数量(袋)",
                "包含": "包含样品", "组成": "包含样品"
            })
            df_up = ensure_cols(df_up, SAMPLE_COLS)
            st.success(f"读取成功，共 {len(df_up)} 条")
            show_by_type(df_up, SAMPLE_COLS)
            if st.button("确认导入并覆盖样品目录", type="primary"):
                st.session_state.samples = df_up
                save(df_up, SAMPLES_FILE)
                st.success("已导入")
                st.rerun()
        except Exception as e:
            st.error(f"读取失败：{e}")

    st.divider()
    st.subheader("从备份文件恢复全部数据")
    restore_file = st.file_uploader("上传备份 Excel（含 样品目录/入库记录/盘点记录 三个 sheet）", type=["xlsx"], key="restore_all")
    if restore_file is not None:
        try:
            xls = pd.read_excel(restore_file, sheet_name=None, dtype=str)
            if st.button("确认恢复", type="primary"):
                if "样品目录" in xls:
                    s = ensure_cols(xls["样品目录"], SAMPLE_COLS)
                    st.session_state.samples = s
                    save(s, SAMPLES_FILE)
                if "入库记录" in xls:
                    inb = xls["入库记录"].rename(columns={"数量": "数量(袋)"})
                    inb = ensure_cols(inb, INBOUND_COLS)
                    st.session_state.inbound = inb
                    save(inb, INBOUND_FILE)
                if "盘点记录" in xls:
                    stk = xls["盘点记录"].rename(columns={"剩余数量": "剩余数量(袋)"})
                    stk = ensure_cols(stk, STOCKTAKE_COLS)
                    st.session_state.stocktake = stk
                    save(stk, STOCKTAKE_FILE)
                st.success("已恢复全部数据")
                st.rerun()
        except Exception as e:
            st.error(f"恢复失败：{e}")

    st.divider()
    st.subheader("手动新增样品")
    with st.form("add_sample_form", clear_on_submit=True):
        c1, c2, c3 = st.columns(3)
        code = c1.text_input("样品编码*")
        name = c2.text_input("样品名称*")
        spec = c3.text_input("规格*", value="40g/袋")
        c4, c5, c6 = st.columns(3)
        typ = c4.selectbox("类型", ["单品", "成品", "套装"])
        days = c5.number_input("保质期(天)*", min_value=1, step=1, value=360)
        warn_qty = c6.number_input("预警数量(袋)", min_value=0, step=1, value=0)
        comp = st.text_input("包含样品（仅套装填，格式：编码×包数+编码×包数）")
        remark = st.text_input("备注")
        if st.form_submit_button("保存样品"):
            if not code or not name or not spec:
                st.error("编码、名称、规格必填")
            elif code in samples["样品编码"].values:
                st.error("编码已存在")
            else:
                new = pd.DataFrame([{
                    "样品编码": code, "样品名称": name, "规格": spec,
                    "类型": typ, "包含样品": comp if typ == "套装" else "",
                    "保质期(天)": int(days), "预警数量(袋)": int(warn_qty), "备注": remark
                }])
                samples = pd.concat([samples, new], ignore_index=True)
                st.session_state.samples = samples
                save(samples, SAMPLES_FILE)
                st.success(f"已添加：{name}")
                st.rerun()

    st.divider()
    st.subheader("当前样品目录（可直接编辑）")
    if samples.empty:
        st.info("还没有样品，先上传或手动添加")
    else:
        edited_samples = st.data_editor(
            samples,
            column_config={
                "样品编码": st.column_config.TextColumn(disabled=True),
                "样品名称": st.column_config.TextColumn(),
                "规格": st.column_config.TextColumn(),
                "类型": st.column_config.SelectboxColumn(options=["单品", "成品", "套装"]),
                "包含样品": st.column_config.TextColumn(help="套装填：编码×包数+编码×包数"),
                "保质期(天)": st.column_config.NumberColumn(min_value=1, step=1),
                "预警数量(袋)": st.column_config.NumberColumn(min_value=0, step=1),
                "备注": st.column_config.TextColumn(),
            },
            hide_index=True,
            use_container_width=True,
            key="sample_editor"
        )

        col_save, col_del = st.columns(2)
        with col_save:
            if st.button("保存修改", type="primary"):
                edited_samples = edited_samples.reset_index(drop=True)
                samples_r = samples.reset_index(drop=True)
                if len(edited_samples) == len(samples_r):
                    edited_samples["样品编码"] = samples_r["样品编码"].values
                    st.session_state.samples = edited_samples
                    save(edited_samples, SAMPLES_FILE)
                    st.success("已保存修改")
                    st.rerun()
                else:
                    st.error("表格行数变化了，请刷新页面后重新编辑保存")
        with col_del:
            del_opts = [f"{r['样品编码']} | {r['样品名称']} | {r['类型']}" for _, r in samples.iterrows()]
            del_sel = st.selectbox("选择要删除的样品", del_opts, key="del_sample")
            if st.button("删除该样品"):
                code_del = samples.iloc[del_opts.index(del_sel)]["样品编码"]
                samples = samples[samples["样品编码"] != code_del].reset_index(drop=True)
                st.session_state.samples = samples
                save(samples, SAMPLES_FILE)
                st.success(f"已删除编码 {code_del}")
                st.rerun()

        st.divider()
        show_by_type(samples, SAMPLE_COLS)

    st.divider()
    st.subheader("套装包含明细（树状）")
    st.markdown(set_tree_html(samples, inbound), unsafe_allow_html=True)

# ================= 入库 =================
with tab2:
    st.subheader("批量入库")
    if samples.empty:
        st.info("请先上传或添加样品目录")
    else:
        existing_keys = set(
            make_inbound_key(r["样品编码"], r["生产日期"], r["入库日期"], r["数量(袋)"])
            for _, r in inbound.iterrows() if str(r["样品编码"]).strip()
        )

        st.markdown("### 方式一：上传 Excel 批量入库")
        st.caption("Excel 列名：样品编码、生产日期、数量(袋)、入库日期、备注。重复记录会自动跳过。")
        up_in = st.file_uploader("选择入库 Excel/CSV", type=["xlsx", "csv"], key="inbound_upload")
        if up_in is not None:
            try:
                if up_in.name.endswith(".csv"):
                    df_in = pd.read_csv(up_in, dtype=str)
                else:
                    df_in = pd.read_excel(up_in, dtype=str)
                df_in = df_in.rename(columns={
                    "编码": "样品编码", "样品名": "样品名称",
                    "数量": "数量(袋)", "生产日期": "生产日期",
                    "入库日期": "入库日期", "备注": "备注"
                })
                for c in ["样品编码", "生产日期", "数量(袋)"]:
                    if c not in df_in.columns:
                        df_in[c] = ""
                if "入库日期" not in df_in.columns:
                    df_in["入库日期"] = str(date.today())
                if "备注" not in df_in.columns:
                    df_in["备注"] = ""
                df_in = df_in.fillna("")

                dup_flags = []
                for _, r in df_in.iterrows():
                    code_val = str(r["样品编码"]).strip()
                    qty = parse_int(r["数量(袋)"], 0)
                    prod_raw = pd.to_datetime(r["生产日期"], errors="coerce")
                    prod_str = prod_raw.strftime("%Y-%m-%d") if pd.notna(prod_raw) else str(r["生产日期"])
                    in_raw = pd.to_datetime(r["入库日期"], errors="coerce")
                    in_str = in_raw.strftime("%Y-%m-%d") if pd.notna(in_raw) else str(r["入库日期"])
                    k = make_inbound_key(code_val, prod_str, in_str, qty)
                    dup_flags.append("重复" if k in existing_keys else "新")
                df_in["状态"] = dup_flags

                st.success(f"读取成功，共 {len(df_in)} 条，其中重复 {sum(1 for x in dup_flags if x == '重复')} 条")
                st.dataframe(df_in, use_container_width=True, hide_index=True)

                if st.button("确认批量入库", type="primary"):
                    no_base = datetime.now().strftime("%Y%m%d%H%M%S")
                    recs = []
                    skipped_dup = 0
                    for i, (_, r) in enumerate(df_in.iterrows()):
                        if str(r.get("状态", "")) == "重复":
                            skipped_dup += 1
                            continue
                        code_val = str(r["样品编码"]).strip()
                        qty = parse_int(r["数量(袋)"], 0)
                        if not code_val or qty <= 0:
                            continue
                        match = samples[samples["样品编码"] == code_val]
                        if match.empty:
                            continue
                        srow = match.iloc[0]
                        days = parse_int(srow["保质期(天)"], 0)
                        if days <= 0:
                            continue
                        prod_d = pd.to_datetime(r["生产日期"], errors="coerce")
                        if pd.isna(prod_d):
                            continue
                        prod_d = prod_d.date()
                        expire_d = (pd.Timestamp(prod_d) + pd.Timedelta(days=days)).date()
                        in_date_val = pd.to_datetime(r["入库日期"], errors="coerce")
                        in_date_str = in_date_val.strftime("%Y-%m-%d") if pd.notna(in_date_val) else str(date.today())
                        recs.append({
                            "入库单号": f"IN{no_base}{i+1:03d}",
                            "样品编码": code_val,
                            "样品名称": srow["样品名称"],
                            "规格": srow["规格"],
                            "类型": srow["类型"],
                            "数量(袋)": qty,
                            "生产日期": str(prod_d),
                            "保质期(天)": days,
                            "到期日期": str(expire_d),
                            "入库日期": in_date_str,
                            "备注": r.get("备注", "")
                        })
                    if recs:
                        inbound = pd.concat([inbound, pd.DataFrame(recs)], ignore_index=True)
                        st.session_state.inbound = inbound
                        save(inbound, INBOUND_FILE)
                        st.success(f"批量入库成功，新增 {len(recs)} 条，跳过重复 {skipped_dup} 条")
                        st.rerun()
                    else:
                        st.warning(f"没有新增数据（跳过重复 {skipped_dup} 条）")
            except Exception as e:
                st.error(f"读取失败：{e}")

        st.divider()
        st.markdown("### 方式二：手动录入（60 行）")
        in_date = st.date_input("统一入库日期", value=date.today(), key="batch_in_date")
        base_rows = []
        for i in range(60):
            base_rows.append({
                "样品编码": "", "样品名称": "", "规格": "", "类型": "",
                "保质期(天)": "", "数量(袋)": 0, "生产日期": date.today(), "备注": ""
            })
        edit_in = pd.DataFrame(base_rows)
        code_display = [""] + [f"{r['样品编码']} | {r['样品名称']} | {r['类型']}" for _, r in samples.iterrows()]
        edited = st.data_editor(
            edit_in,
            column_config={
                "样品编码": st.column_config.SelectboxColumn(options=code_display, required=False),
                "样品名称": st.column_config.TextColumn(disabled=True),
                "规格": st.column_config.TextColumn(disabled=True),
                "类型": st.column_config.TextColumn(disabled=True),
                "保质期(天)": st.column_config.TextColumn(disabled=True),
                "数量(袋)": st.column_config.NumberColumn(min_value=0, step=1),
                "生产日期": st.column_config.DateColumn(),
            },
            hide_index=True,
            use_container_width=True,
            key="batch_in_editor"
        )

        for idx, r in edited.iterrows():
            code_raw = str(r["样品编码"]).strip()
            code_val = code_raw.split("|")[0].strip()
            if code_val:
                match = samples[samples["样品编码"] == code_val]
                if not match.empty:
                    edited.at[idx, "样品名称"] = match.iloc[0]["样品名称"]
                    edited.at[idx, "规格"] = match.iloc[0]["规格"]
                    edited.at[idx, "类型"] = match.iloc[0]["类型"]
                    edited.at[idx, "保质期(天)"] = match.iloc[0]["保质期(天)"]

        if st.button("提交手动入库", type="primary"):
            valid = edited[(edited["样品编码"].astype(str).str.strip() != "") & (edited["数量(袋)"].fillna(0) > 0)]
            if valid.empty:
                st.error("至少填一行有效样品和数量")
            else:
                no_base = datetime.now().strftime("%Y%m%d%H%M%S")
                recs = []
                skipped_dup = 0
                for i, (_, r) in enumerate(valid.iterrows()):
                    code_raw = str(r["样品编码"]).strip()
                    code_val = code_raw.split("|")[0].strip()
                    match = samples[samples["样品编码"] == code_val]
                    if match.empty:
                        continue
                    srow = match.iloc[0]
                    days = parse_int(srow["保质期(天)"], 0)
                    if days <= 0:
                        continue
                    prod_d = pd.to_datetime(r["生产日期"]).date()
                    qty = int(r["数量(袋)"])
                    k = make_inbound_key(code_val, str(prod_d), str(in_date), qty)
                    if k in existing_keys:
                        skipped_dup += 1
                        continue
                    expire_d = (pd.Timestamp(prod_d) + pd.Timedelta(days=days)).date()
                    recs.append({
                        "入库单号": f"IN{no_base}{i+1:03d}",
                        "样品编码": code_val,
                        "样品名称": srow["样品名称"],
                        "规格": srow["规格"],
                        "类型": srow["类型"],
                        "数量(袋)": qty,
                        "生产日期": str(prod_d),
                        "保质期(天)": days,
                        "到期日期": str(expire_d),
                        "入库日期": str(in_date),
                        "备注": r["备注"] if "备注" in r and r["备注"] else ""
                    })
                if recs:
                    inbound = pd.concat([inbound, pd.DataFrame(recs)], ignore_index=True)
                    st.session_state.inbound = inbound
                    save(inbound, INBOUND_FILE)
                    st.success(f"入库成功 {len(recs)} 条，跳过重复 {skipped_dup} 条")
                    st.rerun()
                else:
                    st.warning(f"全部为重复记录，跳过 {skipped_dup} 条")

        st.divider()
        st.subheader("入库记录（可修改/删除）")
        if not inbound.empty:
            edited_inb = st.data_editor(
                inbound,
                column_config={
                    "入库单号": st.column_config.TextColumn(disabled=True),
                    "样品编码": st.column_config.TextColumn(disabled=True),
                    "样品名称": st.column_config.TextColumn(disabled=True),
                    "规格": st.column_config.TextColumn(disabled=True),
                    "类型": st.column_config.TextColumn(disabled=True),
                    "保质期(天)": st.column_config.NumberColumn(disabled=True),
                    "到期日期": st.column_config.TextColumn(disabled=True),
                    "数量(袋)": st.column_config.NumberColumn(min_value=1, step=1),
                    "生产日期": st.column_config.TextColumn(),
                    "入库日期": st.column_config.TextColumn(),
                    "备注": st.column_config.TextColumn(),
                },
                hide_index=True,
                use_container_width=True,
                key="inbound_editor"
            )
            col_save_in, col_del_in = st.columns(2)
            with col_save_in:
                if st.button("保存入库修改", type="primary"):
                    st.session_state.inbound = edited_inb
                    save(edited_inb, INBOUND_FILE)
                    st.success("已保存入库修改")
                    st.rerun()
            with col_del_in:
                del_opts_in = [f"{r['入库单号']} | {r['样品名称']} | 生产{r['生产日期']} | {r['数量(袋)']}袋" for _, r in inbound.iterrows()]
                del_sel_in = st.selectbox("选择要删除的入库记录", del_opts_in, key="del_inbound")
                if st.button("删除该入库记录"):
                    idx_del = del_opts_in.index(del_sel_in)
                    inbound = inbound.drop(inbound.index[idx_del]).reset_index(drop=True)
                    st.session_state.inbound = inbound
                    save(inbound, INBOUND_FILE)
                    st.success("已删除该入库记录")
                    st.rerun()

            st.divider()
            for t in ["单品", "套装", "成品"]:
                sub = inbound[inbound["类型"].astype(str).str.strip() == t]
                st.markdown(f"**{t}**（{len(sub)} 条）")
                if sub.empty:
                    st.caption("暂无")
                else:
                    st.dataframe(sub, use_container_width=True, hide_index=True)
        else:
            st.info("暂无入库记录")

# ================= 批量盘点 =================
with tab3:
    st.subheader("批量盘点（支持上传 Excel 或手动录入）")
    if samples.empty:
        st.info("请先上传或添加样品目录")
    elif inbound.empty:
        st.info("还没有入库记录，先入库再盘点")
    else:
        st_date = st.date_input("统一盘点日期", value=date.today(), key="st_date")

        inb = inbound.copy()
        inb["生产日期"] = inb["生产日期"].astype(str)
        inb["到期日期"] = inb["到期日期"].astype(str)
        inb["数量(袋)"] = pd.to_numeric(inb["数量(袋)"], errors="coerce").fillna(0)

        last_remain = {}
        if not stocktake.empty:
            stk = stocktake.copy()
            stk["盘点日期"] = pd.to_datetime(stk["盘点日期"], errors="coerce")
            stk["剩余数量(袋)"] = pd.to_numeric(stk["剩余数量(袋)"], errors="coerce").fillna(0)
            stk = stk.sort_values("盘点日期")
            for ino, g in stk.groupby("入库单号"):
                last_remain[ino] = g.iloc[-1]["剩余数量(袋)"]

        st.markdown("### 方式一：上传盘点 Excel")
        st.caption("Excel 列名：入库单号、样品编码、剩余数量(袋)、盘点日期（可选）、备注。")
        up_st = st.file_uploader("选择盘点 Excel/CSV", type=["xlsx", "csv"], key="stocktake_upload")
        if up_st is not None:
            try:
                if up_st.name.endswith(".csv"):
                    df_st = pd.read_csv(up_st, dtype=str)
                else:
                    df_st = pd.read_excel(up_st, dtype=str)
                df_st = df_st.rename(columns={
                    "剩余数量": "剩余数量(袋)", "数量": "剩余数量(袋)",
                    "盘点日期": "盘点日期", "入库单号": "入库单号",
                    "样品编码": "样品编码", "备注": "备注"
                })
                for c in ["入库单号", "样品编码", "剩余数量(袋)"]:
                    if c not in df_st.columns:
                        df_st[c] = ""
                if "盘点日期" not in df_st.columns:
                    df_st["盘点日期"] = str(st_date)
                if "备注" not in df_st.columns:
                    df_st["备注"] = ""
                df_st = df_st.fillna("")
                st.success(f"读取成功，共 {len(df_st)} 条")
                st.dataframe(df_st, use_container_width=True, hide_index=True)

                if st.button("确认上传盘点", type="primary"):
                    no_base = "ST" + datetime.now().strftime("%Y%m%d%H%M%S")
                    recs = []
                    for i, (_, r) in enumerate(df_st.iterrows()):
                        ino = str(r["入库单号"]).strip()
                        code_val = str(r["样品编码"]).strip()
                        rem = parse_int(r["剩余数量(袋)"], -1)
                        if not ino or not code_val or rem < 0:
                            continue
                        match_in = inb[inb["入库单号"].astype(str) == ino]
                        if match_in.empty:
                            match_in = inb[inb["样品编码"].astype(str) == code_val]
                        if match_in.empty:
                            continue
                        irow = match_in.iloc[0]
                        st_d_val = pd.to_datetime(r["盘点日期"], errors="coerce")
                        st_d_str = st_d_val.strftime("%Y-%m-%d") if pd.notna(st_d_val) else str(st_date)
                        recs.append({
                            "盘点单号": f"{no_base}{i+1:03d}",
                            "盘点日期": st_d_str,
                            "入库单号": irow["入库单号"],
                            "样品编码": irow["样品编码"],
                            "样品名称": irow["样品名称"],
                            "类型": irow.get("类型", ""),
                            "生产日期": irow.get("生产日期", ""),
                            "到期日期": irow.get("到期日期", ""),
                            "剩余数量(袋)": rem,
                            "备注": r.get("备注", "")
                        })
                    if recs:
                        stocktake = pd.concat([stocktake, pd.DataFrame(recs)], ignore_index=True)
                        st.session_state.stocktake = stocktake
                        save(stocktake, STOCKTAKE_FILE)
                        st.success(f"盘点上传成功，共 {len(recs)} 条")
                        st.rerun()
                    else:
                        st.warning("没有有效盘点数据")
            except Exception as e:
                st.error(f"读取失败：{e}")

        st.divider()
        st.markdown("### 方式二：手动盘点（表格逐批次填）")
        rows = []
        for _, r in inb.iterrows():
            ino = r["入库单号"]
            rows.append({
                "入库单号": ino,
                "样品编码": r["样品编码"],
                "样品名称": r["样品名称"],
                "类型": r.get("类型", ""),
                "规格": r.get("规格", ""),
                "生产日期": r["生产日期"],
                "到期日期": r["到期日期"],
                "入库数量(袋)": int(r["数量(袋)"]),
                "上次剩余(袋)": last_remain.get(ino, "未盘过"),
                "本次剩余(袋)": None,
                "备注": ""
            })
        edit_df = pd.DataFrame(rows)

        edited = st.data_editor(
            edit_df,
            column_config={
                "入库单号": st.column_config.TextColumn(disabled=True),
                "样品编码": st.column_config.TextColumn(disabled=True),
                "样品名称": st.column_config.TextColumn(disabled=True),
                "类型": st.column_config.TextColumn(disabled=True),
                "规格": st.column_config.TextColumn(disabled=True),
                "生产日期": st.column_config.TextColumn(disabled=True),
                "到期日期": st.column_config.TextColumn(disabled=True),
                "入库数量(袋)": st.column_config.NumberColumn(disabled=True),
                "上次剩余(袋)": st.column_config.TextColumn(disabled=True),
                "本次剩余(袋)": st.column_config.NumberColumn(min_value=0, step=1),
            },
            hide_index=True,
            use_container_width=True,
            key="stocktake_editor_batch"
        )

        if st.button("提交手动盘点", type="primary"):
            filled = edited[edited["本次剩余(袋)"].notna()]
            if filled.empty:
                st.error("至少填一个批次的剩余数量")
            else:
                no = "ST" + datetime.now().strftime("%Y%m%d%H%M%S")
                recs = []
                for i, (_, r) in enumerate(filled.iterrows()):
                    recs.append({
                        "盘点单号": f"{no}{i+1:03d}",
                        "盘点日期": str(st_date),
                        "入库单号": r["入库单号"],
                        "样品编码": r["样品编码"],
                        "样品名称": r["样品名称"],
                        "类型": r["类型"],
                        "生产日期": r["生产日期"],
                        "到期日期": r["到期日期"],
                        "剩余数量(袋)": int(r["本次剩余(袋)"]),
                        "备注": r["备注"] if r["备注"] else ""
                    })
                stocktake = pd.concat([stocktake, pd.DataFrame(recs)], ignore_index=True)
                st.session_state.stocktake = stocktake
                save(stocktake, STOCKTAKE_FILE)
                st.success(f"盘点已提交，共 {len(recs)} 个批次")
                st.rerun()

        st.divider()
        st.subheader("盘点记录（可修改/删除）")
        if not stocktake.empty:
            edited_stk = st.data_editor(
                stocktake,
                column_config={
                    "盘点单号": st.column_config.TextColumn(disabled=True),
                    "入库单号": st.column_config.TextColumn(disabled=True),
                    "样品编码": st.column_config.TextColumn(disabled=True),
                    "样品名称": st.column_config.TextColumn(disabled=True),
                    "类型": st.column_config.TextColumn(disabled=True),
                    "生产日期": st.column_config.TextColumn(disabled=True),
                    "到期日期": st.column_config.TextColumn(disabled=True),
                    "剩余数量(袋)": st.column_config.NumberColumn(min_value=0, step=1),
                    "盘点日期": st.column_config.TextColumn(),
                    "备注": st.column_config.TextColumn(),
                },
                hide_index=True,
                use_container_width=True,
                key="stocktake_editor_record"
            )
            col_save_st, col_del_st = st.columns(2)
            with col_save_st:
                if st.button("保存盘点修改", type="primary"):
                    st.session_state.stocktake = edited_stk
                    save(edited_stk, STOCKTAKE_FILE)
                    st.success("已保存盘点修改")
                    st.rerun()
            with col_del_st:
                del_op
