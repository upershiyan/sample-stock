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
STOCKTAKE_COLS = ["盘点单号", "盘点日期", "样品编码", "样品名称", "类型", "剩余数量(袋)", "备注"]


def load(path, cols):
    if os.path.exists(path):
        df = pd.read_csv(path, dtype=str)
        for c in cols:
            if c not in df.columns:
                df[c] = ""
        return df[cols]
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

samples = st.session_state.samples
inbound = st.session_state.inbound
stocktake = st.session_state.stocktake

st.title("🧪 样品库存管理（单品 / 套装 / 成品分开）")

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


def set_tree_html(samples_df, inbound_df):
    set_samples = samples_df[samples_df["类型"].astype(str).str.strip() == "套装"]
    if set_samples.empty:
        return "<p>暂无套装</p>"
    html = ""
    for _, sr in set_samples.iterrows():
        html += f"<div style='margin-bottom:18px'><b>{sr['样品编码']} | {sr['样品名称']}</b>（套装）<ul>"
        comps = parse_comp(sr.get("包含样品", ""))
        if not comps:
            html += "<li>未填写包含样品</li>"
        for c, n in comps:
            m = samples_df[samples_df["样品编码"] == c]
            if m.empty:
                html += f"<li>{c} × {n}（目录未找到）</li>"
                continue
            r = m.iloc[0]
            html += f"<li>{c} | {r['样品名称']} | {r['规格']} × {n} 包"
            if inbound_df.empty:
                html += "<br><span style='color:gray'>暂无入库批次</span>"
            else:
                inb = inbound_df[inbound_df["样品编码"] == c].copy()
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
    for t in ["单品", "套装", "成品"]:
        sub = df[df["类型"].astype(str).str.strip() == t]
        st.markdown(f"**{t}**（{len(sub)} 条）")
        if sub.empty:
            st.caption("暂无")
        else:
            st.dataframe(sub[cols_show], use_container_width=True, hide_index=True)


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

            rename_map = {
                "编码": "样品编码", "样品名": "样品名称", "名称": "样品名称",
                "保质期": "保质期(天)", "保质期天数": "保质期(天)", "保质期（天）": "保质期(天)",
                "预警数量": "预警数量(袋)", "预警": "预警数量(袋)",
                "包含": "包含样品", "组成": "包含样品"
            }
            df_up = df_up.rename(columns=rename_map)
            for c in SAMPLE_COLS:
                if c not in df_up.columns:
                    df_up[c] = ""
            df_up = df_up[SAMPLE_COLS].fillna("")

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
                    s = xls["样品目录"].fillna("")
                    for c in SAMPLE_COLS:
                        if c not in s.columns:
                            s[c] = ""
                    s = s[SAMPLE_COLS]
                    st.session_state.samples = s
                    save(s, SAMPLES_FILE)
                if "入库记录" in xls:
                    inb = xls["入库记录"].fillna("")
                    for c in INBOUND_COLS:
                        if c not in inb.columns:
                            inb[c] = ""
                    inb = inb[INBOUND_COLS]
                    st.session_state.inbound = inb
                    save(inb, INBOUND_FILE)
                if "盘点记录" in xls:
                    stk = xls["盘点记录"].fillna("")
                    for c in STOCKTAKE_COLS:
                        if c not in stk.columns:
                            stk[c] = ""
                    stk = stk[STOCKTAKE_COLS]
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
        comp = st.text_input("包含样品（仅套装填，格式：编码×包数+编码×包数，如 A001×2+A002×1）")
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
                    "保质期(天)": int(days),
                    "预警数量(袋)": int(warn_qty), "备注": remark
                }])
                samples = pd.concat([samples, new], ignore_index=True)
                st.session_state.samples = samples
                save(samples, SAMPLES_FILE)
                st.success(f"已添加：{name}")
                st.rerun()

    st.divider()
    st.subheader("当前样品目录（按类型分开显示，可直接编辑）")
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
    st.subheader("批量入库（同一入库日期可连续录入多种样品）")
    if samples.empty:
        st.info("请先上传或添加样品目录")
    else:
        in_date = st.date_input("统一入库日期", value=date.today(), key="batch_in_date")
        st.caption("每行选编码、填数量、生产日期。可一次填多行，提交后全部按上面的入库日期记。")

        base_rows = []
        for i in range(5):
            base_rows.append({
                "样品编码": "",
                "样品名称": "",
                "规格": "",
                "类型": "",
                "保质期(天)": "",
                "数量(袋)": 0,
                "生产日期": date.today(),
                "备注": ""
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

        st.dataframe(edited[["样品编码", "样品名称", "规格", "类型", "保质期(天)"]], use_container_width=True, hide_index=True)

        if st.button("提交批量入库", type="primary"):
            valid = edited[(edited["样品编码"].astype(str).str.strip() != "") & (edited["数量(袋)"].fillna(0) > 0)]
            if valid.empty:
                st.error("至少填一行有效样品和数量")
            else:
                no_base = datetime.now().strftime("%Y%m%d%H%M%S")
                recs = []
                for i, (_, r) in enumerate(valid.iterrows()):
                    code_raw = str(r["样品编码"]).strip()
                    code_val = code_raw.split("|")[0].strip()
                    match = samples[samples["样品编码"] == code_val]
                    if match.empty:
                        continue
                    srow = match.iloc[0]
                    days = parse_int(srow["保质期(天)"], 0)
                    if days <= 0:
                        st.warning(f"{code_val} 保质期为空，跳过")
                        continue
                    prod_d = pd.to_datetime(r["生产日期"]).date()
                    expire_d = (pd.Timestamp(prod_d) + pd.Timedelta(days=days)).date()
                    recs.append({
                        "入库单号": f"IN{no_base}{i+1:02d}",
                        "样品编码": code_val,
                        "样品名称": srow["样品名称"],
                        "规格": srow["规格"],
                        "类型": srow["类型"],
                        "数量(袋)": int(r["数量(袋)"]),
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
                    st.success(f"批量入库成功，共 {len(recs)} 条")
                    st.rerun()

        st.divider()
        st.subheader("入库记录（按类型分开）")
        if not inbound.empty:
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
    st.subheader("批量盘点（可分批，只填部分样品）")
    if samples.empty:
        st.info("请先上传或添加样品目录")
    else:
        st_date = st.date_input("盘点日期", value=date.today(), key="st_date")

        last_remain = {}
        if not stocktake.empty:
            stk = stocktake.copy()
            stk["盘点日期"] = pd.to_datetime(stk["盘点日期"], errors="coerce")
            stk["剩余数量(袋)"] = pd.to_numeric(stk["剩余数量(袋)"], errors="coerce").fillna(0)
            stk = stk.sort_values("盘点日期")
            for code, g in stk.groupby("样品编码"):
                last_remain[code] = g.iloc[-1]["剩余数量(袋)"]

        rows = []
        for _, r in samples.iterrows():
            rows.append({
                "样品编码": r["样品编码"],
                "样品名称": r["样品名称"],
                "类型": r["类型"],
                "规格": r["规格"],
                "上次剩余(袋)": last_remain.get(r["样品编码"], "未盘过"),
                "本次剩余(袋)": None,
                "备注": ""
            })
        edit_df = pd.DataFrame(rows)

        edited = st.data_editor(
            edit_df,
            column_config={
                "样品编码": st.column_config.TextColumn(disabled=True),
                "样品名称": st.column_config.TextColumn(disabled=True),
                "类型": st.column_config.TextColumn(disabled=True),
                "规格": st.column_config.TextColumn(disabled=True),
                "上次剩余(袋)": st.column_config.TextColumn(disabled=True),
                "本次剩余(袋)": st.column_config.NumberColumn(min_value=0, step=1),
            },
            hide_index=True,
            use_container_width=True,
            key="stocktake_editor"
        )

        if st.button("提交盘点", type="primary"):
            filled = edited[edited["本次剩余(袋)"].notna()]
            if filled.empty:
                st.error("至少填一个样品的剩余数量")
            else:
                no = "ST" + datetime.now().strftime("%Y%m%d%H%M%S")
                recs = []
                for _, r in filled.iterrows():
                    recs.append({
                        "盘点单号": no,
                        "盘点日期": str(st_date),
                        "样品编码": r["样品编码"],
                        "样品名称": r["样品名称"],
                        "类型": r["类型"],
                        "剩余数量(袋)": int(r["本次剩余(袋)"]),
                        "备注": r["备注"] if r["备注"] else ""
                    })
                stocktake = pd.concat([stocktake, pd.DataFrame(recs)], ignore_index=True)
                st.session_state.stocktake = stocktake
                save(stocktake, STOCKTAKE_FILE)
                st.success(f"盘点已提交，共 {len(recs)} 个样品")
                st.rerun()

        st.divider()
        st.subheader("盘点记录（按类型分开）")
        if not stocktake.empty:
            for t in ["单品", "套装", "成品"]:
                sub = stocktake[stocktake["类型"].astype(str).str.strip() == t]
                st.markdown(f"**{t}**（{len(sub)} 条）")
                if sub.empty:
                    st.caption("暂无")
                else:
                    st.dataframe(sub, use_container_width=True, hide_index=True)

            st.subheader("删除盘点记录")
            del_opts = [
                f"{r['盘点单号']} | {r['盘点日期']} | {r['样品编码']} | {r['样品名称']} | {r['类型']} | 剩余{int(float(r['剩余数量(袋)']))}袋"
                for _, r in stocktake.iterrows()
            ]
            del_sel = st.selectbox("选择要删除的盘点记录", del_opts, key="del_stocktake")
            if st.button("删除该盘点记录"):
                idx_del = del_opts.index(del_sel)
                stocktake = stocktake.drop(stocktake.index[idx_del]).reset_index(drop=True)
                st.session_state.stocktake = stocktake
                save(stocktake, STOCKTAKE_FILE)
                st.success("已删除该盘点记录")
                st.rerun()
        else:
            st.info("暂无盘点记录")

        st.divider()
        st.subheader("套装包含明细（树状）")
        st.markdown(set_tree_html(samples, inbound), unsafe_allow_html=True)

# ================= 库存与预警 =================
with tab4:
    st.subheader("当前库存（以最近一次盘点为准，按类型分开）")
    if samples.empty or stocktake.empty:
        st.info("需要样品目录和至少一次盘点记录")
    else:
        stk = stocktake.copy()
        stk["盘点日期"] = pd.to_datetime(stk["盘点日期"], errors="coerce")
        stk["剩余数量(袋)"] = pd.to_numeric(stk["剩余数量(袋)"], errors="coerce").fillna(0)
        latest = stk.sort_values("盘点日期").groupby("样品编码").tail(1)
        latest = latest.merge(samples[["样品编码", "规格", "类型", "预警数量(袋)"]], on="样品编码", how="left")
        latest["预警数量(袋)"] = pd.to_numeric(latest["预警数量(袋)"], errors="coerce").fillna(0)

        cols_show = ["样品编码", "样品名称", "规格", "盘点日期", "剩余数量(袋)", "预警数量(袋)"]
        for t in ["单品", "套装", "成品"]:
            sub = latest[latest["类型"].astype(str).str.strip() == t]
            st.markdown(f"**{t}**（{len(sub)} 条）")
            if sub.empty:
                st.caption("暂无")
            else:
                st.dataframe(sub[cols_show].sort_values("样品编码"), use_container_width=True, hide_index=True)

        low = latest[latest["剩余数量(袋)"] < latest["预警数量(袋)"]]
        if not low.empty:
            st.error("⚠️ 以下样品低于预警数量：")
            for t in ["单品", "套装", "成品"]:
                sub = low[low["类型"].astype(str).str.strip() == t]
                if not sub.empty:
                    st.markdown(f"**{t}**")
                    st.dataframe(sub[["样品编码", "样品名称", "规格", "剩余数量(袋)", "预警数量(袋)"]],
                                 use_container_width=True, hide_index=True)
        else:
            st.success("库存均高于预警数量")

        st.divider()
        st.subheader("套装包含明细（树状）")
        st.markdown(set_tree_html(samples, inbound), unsafe_allow_html=True)

        st.divider()
        st.subheader("⚠️ 保质期预警（到期前 30 天，按类型分开）")
        if inbound.empty:
            st.info("暂无入库记录")
        else:
            inb = inbound.copy()
            inb["到期日期"] = pd.to_datetime(inb["到期日期"], errors="coerce")
            inb["数量(袋)"] = pd.to_numeric(inb["数量(袋)"], errors="coerce").fillna(0)
            today = pd.Timestamp(date.today())
            inb["剩余天数"] = (inb["到期日期"] - today).dt.days

            warn = inb[(inb["剩余天数"] <= 30) & (inb["剩余天数"] >= 0)]
            for t in ["单品", "套装", "成品"]:
                sub = warn[warn["类型"].astype(str).str.strip() == t]
                st.markdown(f"**{t}** 30 天内到期（{len(sub)} 条）")
                if sub.empty:
                    st.caption("暂无")
                else:
                    for _, r in sub.iterrows():
                        st.warning(
                            f"【{r['样品名称']}】批次 {r['入库单号']} 到期 {r['到期日期'].strftime('%Y-%m-%d')}，"
                            f"剩余 {int(r['剩余天数'])} 天，入库 {int(r['数量(袋)'])} 袋"
                        )

            expired = inb[inb["剩余天数"] < 0]
            if not expired.empty:
                st.error("已过期批次：")
                for t in ["单品", "套装", "成品"]:
                    sub = expired[expired["类型"].astype(str).str.strip() == t]
                    if not sub.empty:
                        st.markdown(f"**{t}**")
                        st.dataframe(sub[["样品名称", "入库单号", "到期日期", "数量(袋)"]],
                                     use_container_width=True, hide_index=True)

# ================= 使用量统计 =================
with tab5:
    st.subheader("区间使用量（按相邻两次盘点推算）")
    if stocktake.empty or inbound.empty:
        st.info("需要盘点记录和入库记录")
    else:
        stk = stocktake.copy()
        stk["盘点日期"] = pd.to_datetime(stk["盘点日期"], errors="coerce")
        stk["剩余数量(袋)"] = pd.to_numeric(stk["剩余数量(袋)"], errors="coerce").fillna(0)
        inb = inbound.copy()
        inb["入库日期"] = pd.to_datetime(inb["入库日期"], errors="coerce")
        inb["数量(袋)"] = pd.to_numeric(inb["数量(袋)"], errors="coerce").fillna(0)

        type_map = dict(zip(samples["样品编码"], samples["类型"]))

        records = []
        for code, g in stk.sort_values("盘点日期").groupby("样品编码"):
            g = g.sort_values("盘点日期").reset_index(drop=True)
            for i in range(1, len(g)):
                prev, cur = g.iloc[i - 1], g.iloc[i]
                d1, d2 = prev["盘点日期"], cur["盘点日期"]
                inb_mask = (inb["样品编码"] == code) & (inb["入库日期"] > d1) & (inb["入库日期"] <= d2)
                in_qty = inb.loc[inb_mask, "数量(袋)"].sum()
                usage = prev["剩余数量(袋)"] + in_qty - cur["剩余数量(袋)"]
                records.append({
                    "样品编码": code,
                    "样品名称": cur["样品名称"],
                    "类型": type_map.get(code, ""),
                    "区间开始": d1.strftime("%Y-%m-%d"),
                    "区间结束": d2.strftime("%Y-%m-%d"),
                    "上月剩余": prev["剩余数量(袋)"],
                    "区间入库": in_qty,
                    "本次剩余": cur["剩余数量(袋)"],
                    "使用量(袋)": usage
                })

        if not records:
            st.info("至少需要同一批样品两次盘点才能算使用量")
        else:
            usage_df = pd.DataFrame(records)
            usage_df["月份"] = pd.to_datetime(usage_df["区间结束"]).dt.strftime("%Y-%m")

            for t in ["单品", "套装", "成品"]:
                sub = usage_df[usage_df["类型"].astype(str).str.strip() == t]
                st.markdown(f"**{t}** 使用量（{len(sub)} 条）")
                if sub.empty:
                    st.caption("暂无")
                else:
                    st.dataframe(sub, use_container_width=True, hide_index=True)

            st.divider()
            st.subheader("按月份汇总（行=样品，列=月份）")
            pivot = usage_df.pivot_table(
                index=["类型", "样品名称"],
                columns="月份",
                values="使用量(袋)",
                aggfunc="sum",
                fill_value=0
            )
            st.dataframe(pivot, use_container_width=True)

            buffer = BytesIO()
            with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
                usage_df.to_excel(writer, index=False, sheet_name="使用量明细")
                pivot.to_excel(writer, sheet_name="月度汇总")
            buffer.seek(0)

            st.download_button(
                label="下载 Excel 报表",
                data=buffer,
                file_name="样品使用量报表.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

            st.divider()
            st.subheader("到期提醒邮件内容（复制后手动发送）")
            if inbound.empty:
                st.info("暂无入库记录")
            else:
                inb2 = inbound.copy()
                inb2["到期日期"] = pd.to_datetime(inb2["到期日期"], errors="coerce")
                today = pd.Timestamp(date.today())
                inb2["剩余天数"] = (inb2["到期日期"] - today).dt.days
                w = inb2[(inb2["剩余天数"] <= 30) & (inb2["剩余天数"] >= 0)]
                if w.empty:
                    st.success("暂无 30 天内到期的批次")
                else:
                    txt = "\n".join(
                        f"{r['类型']}｜{r['样品名称']} 批次{r['入库单号']} 到期{r['到期日期'].strftime('%Y-%m-%d')} 剩余{int(r['剩余天数'])}天 入库{int(r['数量(袋)'])}袋"
                        for _, r in w.iterrows()
                    )
                    st.code(txt)
                    st.caption("复制上面内容，粘贴到邮件里发送即可。")
