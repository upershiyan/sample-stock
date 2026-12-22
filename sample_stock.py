import streamlit as st
import pandas as pd
from datetime import datetime, date
from io import BytesIO
import os

st.set_page_config(page_title="样品库存管理", layout="wide")

SAMPLES_FILE = "samples.csv"
INBOUND_FILE = "inbound.csv"
STOCKTAKE_FILE = "stocktake.csv"

SAMPLE_COLS = ["样品编码", "样品名称", "规格", "类型", "保质期(天)", "备注"]
INBOUND_COLS = ["入库单号", "样品编码", "样品名称", "规格", "数量(袋)", "生产日期", "保质期(天)", "到期日期", "入库日期", "备注"]
STOCKTAKE_COLS = ["盘点单号", "盘点日期", "样品编码", "样品名称", "剩余数量(袋)", "备注"]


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

st.title("🧪 样品库存管理")

tab1, tab2, tab3, tab4, tab5 = st.tabs(
    ["样品目录", "入库登记", "批量盘点", "库存与预警", "使用量统计"]
)


def parse_days(v):
    try:
        return int(float(str(v).strip()))
    except:
        return 0


# ================= 样品目录 =================
with tab1:
    st.subheader("上传样品目录")
    st.caption("列名：样品编码、样品名称、规格、类型、保质期(天)、备注。套装单独一行，和单品一样填保质期。")

    uploaded = st.file_uploader("选择样品目录文件", type=["csv", "xlsx"])
    if uploaded is not None:
        try:
            if uploaded.name.endswith(".csv"):
                df_up = pd.read_csv(uploaded, dtype=str)
            else:
                df_up = pd.read_excel(uploaded, dtype=str)

            rename_map = {
                "编码": "样品编码", "样品名": "样品名称", "名称": "样品名称",
                "保质期": "保质期(天)", "保质期天数": "保质期(天)", "保质期（天）": "保质期(天)"
            }
            df_up = df_up.rename(columns=rename_map)
            for c in SAMPLE_COLS:
                if c not in df_up.columns:
                    df_up[c] = ""
            df_up = df_up[SAMPLE_COLS].fillna("")

            st.success(f"读取成功，共 {len(df_up)} 条")
            st.dataframe(df_up, use_container_width=True, hide_index=True)

            if st.button("确认导入并覆盖样品目录", type="primary"):
                st.session_state.samples = df_up
                save(df_up, SAMPLES_FILE)
                st.success("已导入")
                st.rerun()
        except Exception as e:
            st.error(f"读取失败：{e}")

    st.divider()
    st.subheader("当前样品目录")
    if samples.empty:
        st.info("还没有样品，先上传目录")
    else:
        st.dataframe(samples, use_container_width=True, hide_index=True)

# ================= 入库 =================
with tab2:
    st.subheader("入库登记（选编码自动带出信息）")
    if samples.empty:
        st.info("请先上传样品目录")
    else:
        code_opts = [f"{r['样品编码']} | {r['样品名称']} | {r['规格']} | {r['类型']}" for _, r in samples.iterrows()]
        sel = st.selectbox("选择样品编码", code_opts)
        row = samples.iloc[code_opts.index(sel)]

        code = row["样品编码"]
        name = row["样品名称"]
        spec = row["规格"]
        typ = row["类型"]
        days = parse_days(row["保质期(天)"])

        st.info(f"编码：{code}｜名称：{name}｜规格：{spec}｜类型：{typ}｜保质期：{days if days > 0 else '未填'}天")

        with st.form("inbound_form", clear_on_submit=True):
            c1, c2, c3 = st.columns(3)
            qty = c1.number_input("入库数量(袋)*", min_value=1, step=1)
            prod_date = c2.date_input("生产日期*", value=date.today())
            in_date = c3.date_input("入库日期*", value=date.today())

            if days > 0:
                expire_date = (pd.Timestamp(prod_date) + pd.Timedelta(days=int(days))).date()
                st.caption(f"预计到期日期：{expire_date}")
            else:
                st.warning("目录里该样品没填保质期天数，请先补目录。")
                expire_date = prod_date

            remark = st.text_input("备注")
            if st.form_submit_button("提交入库"):
                if days <= 0:
                    st.error("该样品保质期天数为空，无法计算到期日")
                else:
                    no = "IN" + datetime.now().strftime("%Y%m%d%H%M%S")
                    new = pd.DataFrame([{
                        "入库单号": no, "样品编码": code, "样品名称": name,
                        "规格": spec, "数量(袋)": int(qty), "生产日期": str(prod_date),
                        "保质期(天)": int(days), "到期日期": str(expire_date),
                        "入库日期": str(in_date), "备注": remark
                    }])
                    inbound = pd.concat([inbound, new], ignore_index=True)
                    st.session_state.inbound = inbound
                    save(inbound, INBOUND_FILE)
                    st.success(f"入库成功：{name}（{spec}）× {qty} 袋")
                    st.rerun()

        st.divider()
        st.subheader("入库记录")
        if not inbound.empty:
            st.dataframe(inbound, use_container_width=True, hide_index=True)
        else:
            st.info("暂无入库记录")

# ================= 批量盘点 =================
with tab3:
    st.subheader("批量盘点")
    if samples.empty:
        st.info("请先上传样品目录")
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
                        "剩余数量(袋)": int(r["本次剩余(袋)"]),
                        "备注": r["备注"] if r["备注"] else ""
                    })
                stocktake = pd.concat([stocktake, pd.DataFrame(recs)], ignore_index=True)
                st.session_state.stocktake = stocktake
                save(stocktake, STOCKTAKE_FILE)
                st.success(f"盘点已提交，共 {len(recs)} 个样品")
                st.rerun()

        st.divider()
        st.subheader("盘点记录")
        if not stocktake.empty:
            st.dataframe(stocktake, use_container_width=True, hide_index=True)
        else:
            st.info("暂无盘点记录")

# ================= 库存与预警 =================
with tab4:
    st.subheader("当前库存（以最近一次盘点为准）")
    if samples.empty or stocktake.empty:
        st.info("需要样品目录和至少一次盘点记录")
    else:
        stk = stocktake.copy()
        stk["盘点日期"] = pd.to_datetime(stk["盘点日期"], errors="coerce")
        stk["剩余数量(袋)"] = pd.to_numeric(stk["剩余数量(袋)"], errors="coerce").fillna(0)
        latest = stk.sort_values("盘点日期").groupby("样品编码").tail(1)
        latest = latest.merge(samples[["样品编码", "规格", "类型"]], on="样品编码", how="left")
        st.dataframe(
            latest[["样品编码", "样品名称", "规格", "类型", "盘点日期", "剩余数量(袋)"]]
            .sort_values("样品编码"),
            use_container_width=True, hide_index=True
        )

        st.divider()
        st.subheader("⚠️ 保质期预警（到期前 30 天）")
        if inbound.empty:
            st.info("暂无入库记录")
        else:
            inb = inbound.copy()
            inb["到期日期"] = pd.to_datetime(inb["到期日期"], errors="coerce")
            inb["数量(袋)"] = pd.to_numeric(inb["数量(袋)"], errors="coerce").fillna(0)
            today = pd.Timestamp(date.today())
            inb["剩余天数"] = (inb["到期日期"] - today).dt.days
            warn = inb[(inb["剩余天数"] <= 30) & (inb["剩余天数"] >= 0)]
            if warn.empty:
                st.success("暂无 30 天内到期的批次")
            else:
                for _, r in warn.iterrows():
                    st.warning(
                        f"【{r['样品名称']}】批次 {r['入库单号']} 到期 {r['到期日期'].strftime('%Y-%m-%d')}，"
                        f"剩余 {int(r['剩余天数'])} 天，入库 {int(r['数量(袋)'])} 袋"
                    )
            expired = inb[inb["剩余天数"] < 0]
            if not expired.empty:
                st.error("已过期批次：")
                st.dataframe(
                    expired[["样品名称", "入库单号", "到期日期", "数量(袋)"]],
                    use_container_width=True, hide_index=True
                )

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
            st.dataframe(usage_df, use_container_width=True, hide_index=True)

            st.divider()
            st.subheader("按月份汇总（行=样品，列=月份）")
            pivot = usage_df.pivot_table(
                index=["样品名称"],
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
                        f"{r['样品名称']} 批次{r['入库单号']} 到期{r['到期日期'].strftime('%Y-%m-%d')} 剩余{int(r['剩余天数'])}天 入库{int(r['数量(袋)'])}袋"
                        for _, r in w.iterrows()
                    )
                    st.code(txt)
                    st.caption("复制上面内容，粘贴到邮件里发送即可。")
