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

if "msg" in st.session_state and st.session_state["msg"]:
    st.success(st.session_state["msg"])
    st.session_state["msg"] = ""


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

# ================= 1. 样品目录 =================
with tab1:
    st.subheader("上传样品目录")
    uploaded = st.file_uploader("选择样品目录文件", type=["csv", "xlsx"])
    if uploaded is not None:
        try:
            df_up = pd.read_csv(uploaded, dtype=str) if uploaded.name.endswith(".csv") else pd.read_excel(uploaded, dtype=str)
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
                st.session_state["msg"] = f"样品目录导入成功，共 {len(df_up)} 条"
                st.rerun()
        except Exception as e:
            st.error(f"读取失败：{e}")

    st.divider()
    st.subheader("从备份恢复全部数据")
    restore_file = st.file_uploader("上传备份 Excel", type=["xlsx"], key="restore_all")
    if restore_file is not None:
        try:
            xls = pd.read_excel(restore_file, sheet_name=None, dtype=str)
            if st.button("确认恢复", type="primary"):
                if "样品目录" in xls:
                    s = ensure_cols(xls["样品目录"], SAMPLE_COLS)
                    st.session_state.samples = s
                    save(s, SAMPLES_FILE)
                if "入库记录" in xls:
                    inb = ensure_cols(xls["入库记录"], INBOUND_COLS)
                    st.session_state.inbound = inb
                    save(inb, INBOUND_FILE)
                if "盘点记录" in xls:
                    stk = ensure_cols(xls["盘点记录"], STOCKTAKE_COLS)
                    st.session_state.stocktake = stk
                    save(stk, STOCKTAKE_FILE)
                st.session_state["msg"] = "已恢复全部数据"
                st.rerun()
        except Exception as e:
            st.error(f"恢复失败：{e}")

    st.divider()
    st.subheader("当前样品目录（可直接编辑）")
    if not samples.empty:
        edited_samples = st.data_editor(
            samples,
            column_config={
                "样品编码": st.column_config.TextColumn(disabled=True),
                "类型": st.column_config.SelectboxColumn(options=["单品", "成品", "套装"]),
                "保质期(天)": st.column_config.NumberColumn(min_value=1, step=1),
                "预警数量(袋)": st.column_config.NumberColumn(min_value=0, step=1),
            },
            hide_index=True, use_container_width=True, key="sample_editor"
        )
        col_save, col_del = st.columns(2)
        with col_save:
            if st.button("保存修改", type="primary"):
                if len(edited_samples) == len(samples):
                    edited_samples["样品编码"] = samples.reset_index(drop=True)["样品编码"].values
                    st.session_state.samples = edited_samples.reset_index(drop=True)
                    save(st.session_state.samples, SAMPLES_FILE)
                    st.session_state["msg"] = "样品目录修改已保存"
                    st.rerun()
                else:
                    st.error("行数变化，请刷新重试")
        with col_del:
            del_opts = [f"{r['样品编码']} | {r['样品名称']} | {r['类型']}" for _, r in samples.iterrows()]
            del_sel = st.selectbox("选择要删除的样品", del_opts, key="del_sample")
            if st.button("删除该样品"):
                code_del = samples.iloc[del_opts.index(del_sel)]["样品编码"]
                samples = samples[samples["样品编码"] != code_del].reset_index(drop=True)
                st.session_state.samples = samples
                save(samples, SAMPLES_FILE)
                st.session_state["msg"] = f"已删除样品 {code_del}"
                st.rerun()
        show_by_type(samples, SAMPLE_COLS)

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
        comp = st.text_input("包含样品（仅套装填，如 A001×2+A002×1）")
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
                st.session_state["msg"] = f"已新增样品：{name}"
                st.rerun()

    st.divider()
    st.subheader("套装包含明细（树状）")
    st.markdown(set_tree_html(samples, inbound), unsafe_allow_html=True)
# ================= 2. 入库 =================
with tab2:
    st.subheader("批量入库")
    if not samples.empty:
        existing_keys = set(
            make_inbound_key(r["样品编码"], r["生产日期"], r["入库日期"], r["数量(袋)"])
            for _, r in inbound.iterrows() if str(r["样品编码"]).strip()
        )

        st.markdown("### 方式一：上传 Excel 批量入库")
        up_in = st.file_uploader("选择入库 Excel/CSV", type=["xlsx", "csv"], key="inbound_upload")
        if up_in is not None:
            try:
                df_in = pd.read_csv(up_in, dtype=str) if up_in.name.endswith(".csv") else pd.read_excel(up_in, dtype=str)
                df_in = df_in.rename(columns={"编码": "样品编码", "数量": "数量(袋)"})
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
                    prod_str = pd.to_datetime(r["生产日期"], errors="coerce")
                    prod_str = prod_str.strftime("%Y-%m-%d") if pd.notna(prod_str) else str(r["生产日期"])
                    in_str = pd.to_datetime(r["入库日期"], errors="coerce")
                    in_str = in_str.strftime("%Y-%m-%d") if pd.notna(in_str) else str(r["入库日期"])
                    dup_flags.append("重复" if make_inbound_key(code_val, prod_str, in_str, qty) in existing_keys else "新")
                df_in["状态"] = dup_flags
                st.dataframe(df_in, use_container_width=True, hide_index=True)

                if st.button("确认批量入库", type="primary"):
                    no_base = datetime.now().strftime("%Y%m%d%H%M%S")
                    recs, skipped_dup = [], 0
                    for i, (_, r) in enumerate(df_in.iterrows()):
                        if str(r.get("状态", "")) == "重复":
                            skipped_dup += 1
                            continue
                        code_val = str(r["样品编码"]).strip()
                        qty = parse_int(r["数量(袋)"], 0)
                        match = samples[samples["样品编码"] == code_val]
                        if not code_val or qty <= 0 or match.empty:
                            continue
                        srow = match.iloc[0]
                        days = parse_int(srow["保质期(天)"], 0)
                        prod_d = pd.to_datetime(r["生产日期"], errors="coerce")
                        if days <= 0 or pd.isna(prod_d):
                            continue
                        prod_d = prod_d.date()
                        expire_d = (pd.Timestamp(prod_d) + pd.Timedelta(days=days)).date()
                        in_val = pd.to_datetime(r["入库日期"], errors="coerce")
                        in_str = in_val.strftime("%Y-%m-%d") if pd.notna(in_val) else str(date.today())
                        recs.append({
                            "入库单号": f"IN{no_base}{i+1:03d}", "样品编码": code_val,
                            "样品名称": srow["样品名称"], "规格": srow["规格"], "类型": srow["类型"],
                            "数量(袋)": qty, "生产日期": str(prod_d), "保质期(天)": days,
                            "到期日期": str(expire_d), "入库日期": in_str, "备注": r.get("备注", "")
                        })
                    if recs:
                        inbound = pd.concat([inbound, pd.DataFrame(recs)], ignore_index=True)
                        st.session_state.inbound = inbound
                        save(inbound, INBOUND_FILE)
                        st.session_state["msg"] = f"入库成功，新增 {len(recs)} 条，跳过重复 {skipped_dup} 条"
                        st.rerun()
                    else:
                        st.warning(f"无新增（跳过重复 {skipped_dup} 条）")
            except Exception as e:
                st.error(f"读取失败：{e}")

        st.divider()
        st.subheader("入库记录（可修改/删除）")
        if not inbound.empty:
            edited_inb = st.data_editor(
                inbound,
                column_config={
                    "入库单号": st.column_config.TextColumn(disabled=True),
                    "样品编码": st.column_config.TextColumn(disabled=True),
                    "样品名称": st.column_config.TextColumn(disabled=True),
                    "数量(袋)": st.column_config.NumberColumn(min_value=1, step=1),
                },
                hide_index=True, use_container_width=True, key="inbound_editor"
            )
            c1, c2 = st.columns(2)
            with c1:
                if st.button("保存入库修改", type="primary"):
                    st.session_state.inbound = edited_inb
                    save(edited_inb, INBOUND_FILE)
                    st.session_state["msg"] = "入库记录修改已保存"
                    st.rerun()
            with c2:
                del_opts_in = [f"{r['入库单号']} | {r['样品名称']} | {r['数量(袋)']}袋" for _, r in inbound.iterrows()]
                del_sel_in = st.selectbox("选择要删除的入库记录", del_opts_in, key="del_inbound")
                if st.button("删除该入库记录"):
                    inbound = inbound.drop(inbound.index[del_opts_in.index(del_sel_in)]).reset_index(drop=True)
                    st.session_state.inbound = inbound
                    save(inbound, INBOUND_FILE)
                    st.session_state["msg"] = "已删除该入库记录"
                    st.rerun()

        st.divider()
        st.markdown("### 方式二：手动录入（60 行）")
        in_date = st.date_input("统一入库日期", value=date.today(), key="batch_in_date")
        base_rows = [{"样品编码": "", "样品名称": "", "规格": "", "类型": "", "保质期(天)": "", "数量(袋)": 0, "生产日期": date.today(), "备注": ""} for _ in range(60)]
        code_display = [""] + [f"{r['样品编码']} | {r['样品名称']} | {r['类型']}" for _, r in samples.iterrows()]
        edited = st.data_editor(
            pd.DataFrame(base_rows),
            column_config={
                "样品编码": st.column_config.SelectboxColumn(options=code_display),
                "样品名称": st.column_config.TextColumn(disabled=True),
                "规格": st.column_config.TextColumn(disabled=True),
                "类型": st.column_config.TextColumn(disabled=True),
                "保质期(天)": st.column_config.TextColumn(disabled=True),
                "数量(袋)": st.column_config.NumberColumn(min_value=0, step=1),
                "生产日期": st.column_config.DateColumn(),
            },
            hide_index=True, use_container_width=True, key="batch_in_editor"
        )
        if st.button("提交手动入库", type="primary"):
            valid = edited[(edited["样品编码"].astype(str).str.strip() != "") & (edited["数量(袋)"].fillna(0) > 0)]
            no_base = datetime.now().strftime("%Y%m%d%H%M%S")
            recs, skipped_dup = [], 0
            for i, (_, r) in enumerate(valid.iterrows()):
                code_val = str(r["样品编码"]).split("|")[0].strip()
                match = samples[samples["样品编码"] == code_val]
                if match.empty:
                    continue
                srow = match.iloc[0]
                days = parse_int(srow["保质期(天)"], 0)
                prod_d = pd.to_datetime(r["生产日期"]).date()
                qty = int(r["数量(袋)"])
                if make_inbound_key(code_val, str(prod_d), str(in_date), qty) in existing_keys:
                    skipped_dup += 1
                    continue
                expire_d = (pd.Timestamp(prod_d) + pd.Timedelta(days=days)).date()
                recs.append({
                    "入库单号": f"IN{no_base}{i+1:03d}", "样品编码": code_val,
                    "样品名称": srow["样品名称"], "规格": srow["规格"], "类型": srow["类型"],
                    "数量(袋)": qty, "生产日期": str(prod_d), "保质期(天)": days,
                    "到期日期": str(expire_d), "入库日期": str(in_date), "备注": r["备注"] if "备注" in r else ""
                })
            if recs:
                inbound = pd.concat([inbound, pd.DataFrame(recs)], ignore_index=True)
                st.session_state.inbound = inbound
                save(inbound, INBOUND_FILE)
                st.session_state["msg"] = f"手动入库成功，新增 {len(recs)} 条，跳过重复 {skipped_dup} 条"
                st.rerun()
            else:
                st.warning(f"无新增（跳过重复 {skipped_dup} 条）")

# ================= 3. 批量盘点 =================
with tab3:
    st.subheader("已上传的盘点记录（可修改/删除）")
    if not stocktake.empty:
        edited_stk = st.data_editor(
            stocktake,
            column_config={
                "盘点单号": st.column_config.TextColumn(disabled=True),
                "入库单号": st.column_config.TextColumn(disabled=True),
                "样品编码": st.column_config.TextColumn(disabled=True),
                "样品名称": st.column_config.TextColumn(disabled=True),
                "剩余数量(袋)": st.column_config.NumberColumn(min_value=0, step=1),
            },
            hide_index=True, use_container_width=True, key="stocktake_editor_record"
        )
        c1, c2 = st.columns(2)
        with c1:
            if st.button("保存盘点修改", type="primary"):
                st.session_state.stocktake = edited_stk
                save(edited_stk, STOCKTAKE_FILE)
                st.session_state["msg"] = "盘点记录修改已保存"
                st.rerun()
        with c2:
            del_opts_st = [f"{r['盘点单号']} | {r['样品名称']} | 剩余{r['剩余数量(袋)']}袋" for _, r in stocktake.iterrows()]
            del_sel_st = st.selectbox("选择要删除的盘点记录", del_opts_st, key="del_stocktake")
            if st.button("删除该盘点记录"):
                stocktake = stocktake.drop(stocktake.index[del_opts_st.index(del_sel_st)]).reset_index(drop=True)
                st.session_state.stocktake = stocktake
                save(stocktake, STOCKTAKE_FILE)
                st.session_state["msg"] = "已删除该盘点记录"
                st.rerun()
    else:
        st.info("暂无盘点记录")

    st.divider()
    if samples.empty:
        st.info("请先上传或添加样品目录")
    elif inbound.empty:
        st.info("还没有入库记录，先入库再盘点")
    else:
        st_date = st.date_input("统一盘点日期", value=date.today(), key="st_date")
        inb = inbound.copy()
        inb["数量(袋)"] = pd.to_numeric(inb["数量(袋)"], errors="coerce").fillna(0)

        last_remain = {}
        if not stocktake.empty:
            stk_tmp = stocktake.copy()
            stk_tmp["剩余数量(袋)"] = pd.to_numeric(stk_tmp["剩余数量(袋)"], errors="coerce").fillna(0)
            stk_tmp = stk_tmp.sort_values("盘点日期")
            for ino, g in stk_tmp.groupby("入库单号"):
                last_remain[ino] = g.iloc[-1]["剩余数量(袋)"]

        st.markdown("### 方式一：上传盘点 Excel")
        st.caption("Excel 列名支持：入库单号、样品编码、剩余数量(袋)或数量(袋)、盘点日期（可选）、备注。")
        up_st = st.file_uploader("选择盘点 Excel/CSV", type=["xlsx", "csv"], key="stocktake_upload")
        if up_st is not None:
            try:
                df_st = pd.read_csv(up_st, dtype=str) if up_st.name.endswith(".csv") else pd.read_excel(up_st, dtype=str)
                df_st = df_st.rename(columns={
                    "剩余数量": "剩余数量(袋)", "数量": "剩余数量(袋)",
                    "生产日期": "生产日期", "到期日期": "到期日期"
                })
                for c in ["入库单号", "样品编码"]:
                    if c not in df_st.columns:
                        df_st[c] = ""
                if "盘点日期" not in df_st.columns:
                    df_st["盘点日期"] = str(st_date)
                if "备注" not in df_st.columns:
                    df_st["备注"] = ""
                df_st = df_st.fillna("")
                st.dataframe(df_st, use_container_width=True, hide_index=True)

                if st.button("确认上传盘点", type="primary"):
                    no_base = "ST" + datetime.now().strftime("%Y%m%d%H%M%S")
                    recs = []
                    rem_col = None
                    for cand in ["剩余数量(袋)", "剩余数量", "数量(袋)", "数量"]:
                        if cand in df_st.columns:
                            rem_col = cand
                            break
                    for i, (_, r) in enumerate(df_st.iterrows()):
                        ino = str(r.get("入库单号", "")).strip()
                        code_val = str(r.get("样品编码", "")).strip()
                        rem = parse_int(r.get(rem_col, -1), -1) if rem_col else -1
                        match_in = inb[inb["入库单号"].astype(str).str.strip() == ino] if ino else inb[inb["样品编码"].astype(str).str.strip() == code_val]
                        if match_in.empty or rem < 0:
                            continue
                        irow = match_in.iloc[0]
                        prod_val = str(r.get("生产日期", "")).strip() or str(irow.get("生产日期", ""))
                        exp_val = str(r.get("到期日期", "")).strip() or str(irow.get("到期日期", ""))
                        recs.append({
                            "盘点单号": f"{no_base}{i+1:03d}", "盘点日期": str(r.get("盘点日期", st_date)),
                            "入库单号": irow["入库单号"], "样品编码": irow["样品编码"],
                            "样品名称": irow["样品名称"], "类型": irow.get("类型", ""),
                            "生产日期": prod_val, "到期日期": exp_val,
                            "剩余数量(袋)": rem, "备注": r.get("备注", "")
                        })
                    if recs:
                        stocktake = pd.concat([stocktake, pd.DataFrame(recs)], ignore_index=True)
                        st.session_state.stocktake = stocktake
                        save(stocktake, STOCKTAKE_FILE)
                        st.session_state["msg"] = f"盘点上传成功，共 {len(recs)} 条"
                        st.rerun()
                    else:
                        st.warning("没有有效盘点数据（请检查入库单号或样品编码是否在入库记录中，且剩余数量不能为空）")
            except Exception as e:
                st.error(f"读取失败：{e}")

        st.divider()
        st.markdown("### 方式二：手动盘点")
        rows = [{
            "入库单号": r["入库单号"], "样品编码": r["样品编码"], "样品名称": r["样品名称"],
            "类型": r.get("类型", ""), "生产日期": r.get("生产日期", ""), "到期日期": r.get("到期日期", ""),
            "入库数量(袋)": int(r["数量(袋)"]), "上次剩余(袋)": last_remain.get(r["入库单号"], "未盘过"),
            "本次剩余(袋)": None, "备注": ""
        } for _, r in inb.iterrows()]

        edited = st.data_editor(
            pd.DataFrame(rows),
            column_config={
                "入库单号": st.column_config.TextColumn(disabled=True),
                "样品编码": st.column_config.TextColumn(disabled=True),
                "样品名称": st.column_config.TextColumn(disabled=True),
                "类型": st.column_config.TextColumn(disabled=True),
                "生产日期": st.column_config.TextColumn(disabled=True),
                "到期日期": st.column_config.TextColumn(disabled=True),
                "入库数量(袋)": st.column_config.NumberColumn(disabled=True),
                "上次剩余(袋)": st.column_config.TextColumn(disabled=True),
                "本次剩余(袋)": st.column_config.NumberColumn(min_value=0, step=1),
            },
            hide_index=True, use_container_width=True, key="stocktake_editor_batch"
        )
        if st.button("提交手动盘点", type="primary"):
            filled = edited[edited["本次剩余(袋)"].notna()]
            if not filled.empty:
                no = "ST" + datetime.now().strftime("%Y%m%d%H%M%S")
                recs = [{
                    "盘点单号": f"{no}{i+1:03d}", "盘点日期": str(st_date),
                    "入库单号": r["入库单号"], "样品编码": r["样品编码"], "样品名称": r["样品名称"],
                    "类型": r["类型"], "生产日期": r["生产日期"], "到期日期": r["到期日期"],
                    "剩余数量(袋)": int(r["本次剩余(袋)"]), "备注": r["备注"] if r["备注"] else ""
                } for i, (_, r) in enumerate(filled.iterrows())]
                stocktake = pd.concat([stocktake, pd.DataFrame(recs)], ignore_index=True)
                st.session_state.stocktake = stocktake
                save(stocktake, STOCKTAKE_FILE)
                st.session_state["msg"] = f"手动盘点成功，共 {len(recs)} 条"
                st.rerun()
# ================= 4. 库存与预警 =================
with tab4:
    type_map = dict(zip(samples["样品编码"].astype(str), samples["类型"].astype(str))) if not samples.empty else {}
    st.subheader("当前库存（按最近盘点批次汇总）")
    if not samples.empty and not stocktake.empty:
        stk = stocktake.copy()
        stk["剩余数量(袋)"] = pd.to_numeric(stk["剩余数量(袋)"], errors="coerce").fillna(0)
        latest = stk.sort_values("盘点日期").groupby("入库单号").tail(1)
        latest["类型"] = latest["样品编码"].astype(str).map(type_map).fillna("")
        for t in ["单品", "套装", "成品"]:
            sub = latest[latest["类型"] == t]
            st.markdown(f"**{t}**（{len(sub)} 条）")
            if not sub.empty:
                st.dataframe(sub[["样品编码", "样品名称", "类型", "生产日期", "到期日期", "剩余数量(袋)"]], use_container_width=True, hide_index=True)

        stock_sum = latest.groupby(["样品编码", "样品名称", "类型"], as_index=False)["剩余数量(袋)"].sum()
        warn_map = dict(zip(samples["样品编码"].astype(str), pd.to_numeric(samples["预警数量(袋)"], errors="coerce").fillna(0)))
        stock_sum["预警数量(袋)"] = stock_sum["样品编码"].astype(str).map(warn_map).fillna(0)
        low = stock_sum[stock_sum["剩余数量(袋)"] < stock_sum["预警数量(袋)"]]
        if not low.empty:
            st.error("⚠️ 低于预警数量：")
            st.dataframe(low, use_container_width=True, hide_index=True)

    st.divider()
    st.subheader("⚠️ 保质期预警（到期前 30 天）")
    if not inbound.empty:
        inb = inbound.copy()
        inb["到期日期"] = pd.to_datetime(inb["到期日期"], errors="coerce")
        inb["数量(袋)"] = pd.to_numeric(inb["数量(袋)"], errors="coerce").fillna(0)
        if "类型" not in inb.columns:
            inb["类型"] = ""
        inb["类型"] = inb["类型"].fillna("")
        inb["类型"] = inb["样品编码"].astype(str).map(type_map).fillna(inb["类型"])
        today = pd.Timestamp(date.today())
        inb["剩余天数"] = (inb["到期日期"] - today).dt.days
        warn = inb[(inb["剩余天数"] <= 30) & (inb["剩余天数"] >= 0)]
        for t in ["单品", "套装", "成品"]:
            sub = warn[warn["类型"].astype(str).str.strip() == t]
            if not sub.empty:
                st.markdown(f"**{t}** 30 天内到期")
                for _, r in sub.iterrows():
                    st.warning(f"【{r['样品名称']}】批次 {r['入库单号']} 生产 {r.get('生产日期','')} 到期 {r['到期日期'].strftime('%Y-%m-%d')} 剩 {int(r['剩余天数'])}天")

    st.divider()
    st.subheader("套装包含明细（树状）")
    st.markdown(set_tree_html(samples, inbound), unsafe_allow_html=True)

# ================= 5. 使用量统计 =================
with tab5:
    st.subheader("区间使用量（按批次相邻两次盘点）")
    if not stocktake.empty and not inbound.empty:
        type_map = dict(zip(samples["样品编码"].astype(str), samples["类型"].astype(str))) if not samples.empty else {}
        inb_prod_map = dict(zip(inbound["入库单号"].astype(str), inbound["生产日期"].astype(str)))
        inb_exp_map = dict(zip(inbound["入库单号"].astype(str), inbound["到期日期"].astype(str)))

        stk = stocktake.copy()
        stk["盘点日期"] = pd.to_datetime(stk["盘点日期"], errors="coerce")
        stk["剩余数量(袋)"] = pd.to_numeric(stk["剩余数量(袋)"], errors="coerce").fillna(0)

        records = []
        for (ino, code), g in stk.sort_values("盘点日期").groupby(["入库单号", "样品编码"]):
            g = g.reset_index(drop=True)
            for i in range(1, len(g)):
                prev, cur = g.iloc[i - 1], g.iloc[i]
                prod_val = str(cur.get("生产日期", "")).strip() or inb_prod_map.get(str(ino), "")
                exp_val = str(cur.get("到期日期", "")).strip() or inb_exp_map.get(str(ino), "")
                records.append({
                    "入库单号": ino, "样品编码": code, "样品名称": cur["样品名称"],
                    "类型": type_map.get(str(code), cur.get("类型", "")),
                    "生产日期": prod_val, "到期日期": exp_val,
                    "区间开始": prev["盘点日期"].strftime("%Y-%m-%d"),
                    "区间结束": cur["盘点日期"].strftime("%Y-%m-%d"),
                    "上月剩余": prev["剩余数量(袋)"], "本次剩余": cur["剩余数量(袋)"],
                    "使用量(袋)": prev["剩余数量(袋)"] - cur["剩余数量(袋)"]
                })
        if records:
            usage_df = pd.DataFrame(records)
            usage_df["月份"] = pd.to_datetime(usage_df["区间结束"]).dt.strftime("%Y-%m")
            st.dataframe(usage_df, use_container_width=True, hide_index=True)

            pivot = usage_df.pivot_table(index=["类型", "样品名称"], columns="月份", values="使用量(袋)", aggfunc="sum", fill_value=0)
            st.dataframe(pivot, use_container_width=True)

            buf = BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl") as writer:
                usage_df.to_excel(writer, index=False, sheet_name="使用量明细")
                pivot.to_excel(writer, sheet_name="月度汇总")
            buf.seek(0)
            st.download_button("下载使用量 Excel", buf, "样品使用量报表.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        else:
            st.info("至少需要同一批次两次盘点记录才能推算使用量。")
