import io
import re
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Toxic Flow Detector", layout="wide")
st.title("Forex Toxic Flow Detector")
st.write("Upload one or more MT5 trade history files. The app will read only the Positions table and generate account-wise toxic flow analysis.")


def make_unique_columns(columns):
    counts = {}
    new_cols = []
    for col in columns:
        col_name = "" if pd.isna(col) else str(col).strip()
        if col_name == "":
            col_name = "Blank"

        if col_name in counts:
            counts[col_name] += 1
            new_cols.append(f"{col_name}_{counts[col_name]}")
        else:
            counts[col_name] = 1
            new_cols.append(col_name)
    return new_cols


def extract_account_number(raw_df):
    for i in range(len(raw_df)):
        row_vals = [str(x).strip() for x in raw_df.iloc[i].tolist() if pd.notna(x)]
        joined = " | ".join(row_vals)
        if "Account:" in joined:
            match = re.search(r"Account:\s*.*?(\d{4,})", joined)
            if match:
                return match.group(1)

            match = re.search(r"(\d{4,})", joined)
            if match:
                return match.group(1)
    return "Unknown"


def extract_positions_table(raw_df):
    positions_row = None

    for i in range(len(raw_df)):
        row_values = raw_df.iloc[i].astype(str).str.strip().str.lower().tolist()
        if any(v == "positions" for v in row_values):
            positions_row = i
            break

    if positions_row is None:
        raise ValueError("Could not find 'Positions' section in the uploaded file.")

    header_row = positions_row + 1
    raw_headers = raw_df.iloc[header_row].tolist()
    headers = make_unique_columns(raw_headers)

    data_start = header_row + 1
    df_pos = raw_df.iloc[data_start:].copy()
    df_pos.columns = headers

    stop_idx = None
    for i in range(len(df_pos)):
        row_vals = df_pos.iloc[i].astype(str).str.strip().str.lower().tolist()
        if any(v in ["orders", "deals"] for v in row_vals):
            stop_idx = i
            break

    if stop_idx is not None:
        df_pos = df_pos.iloc[:stop_idx]

    df_pos = df_pos.dropna(how="all").reset_index(drop=True)

    keep_cols = []
    for c in df_pos.columns:
        col_data = df_pos[c]
        if col_data.notna().sum() == 0:
            continue
        if str(c).lower().startswith("blank") and col_data.astype(str).str.strip().replace("None", "").eq("").all():
            continue
        keep_cols.append(c)

    df_pos = df_pos[keep_cols].copy()
    return df_pos


def to_excel_bytes(df_dict):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for sheet_name, sheet_df in df_dict.items():
            safe_sheet_name = str(sheet_name)[:31]
            sheet_df.to_excel(writer, index=False, sheet_name=safe_sheet_name)
    output.seek(0)
    return output.getvalue()


def analyze_account(df, account_number, open_col, close_col, profit_col, symbol_col, commission_col, swap_col, trade_limit):
    df = df.copy()

    df[open_col] = pd.to_datetime(df[open_col], errors="coerce")
    df[close_col] = pd.to_datetime(df[close_col], errors="coerce")
    df[profit_col] = pd.to_numeric(df[profit_col], errors="coerce")
    df[commission_col] = pd.to_numeric(df[commission_col], errors="coerce")
    df[swap_col] = pd.to_numeric(df[swap_col], errors="coerce")

    df = df.dropna(subset=[open_col, close_col, profit_col]).copy()
    df[commission_col] = df[commission_col].fillna(0)
    df[swap_col] = df[swap_col].fillna(0)

    if df.empty:
        raise ValueError(f"No valid position rows found after cleaning for account {account_number}.")

    df["holding_seconds"] = (df[close_col] - df[open_col]).dt.total_seconds()
    df = df[df["holding_seconds"] >= 0].copy()

    if df.empty:
        raise ValueError(f"No valid holding time rows found for account {account_number}.")

    df["trade_date"] = df[open_col].dt.date
    df["net_pnl"] = df[profit_col] + df[commission_col] + df[swap_col]

    short_trades = df[df["holding_seconds"] <= 180].copy()

    total_trades = len(df)
    short_count = len(short_trades)
    short_pct = (short_count / total_trades * 100) if total_trades > 0 else 0

    positive_short_profit = short_trades.loc[short_trades[profit_col] > 0, profit_col].sum()
    negative_short_profit = short_trades.loc[short_trades[profit_col] < 0, profit_col].sum()

    total_profit = df[profit_col].sum()
    total_commission = df[commission_col].sum()
    total_swap = df[swap_col].sum()
    overall_net_pnl = df["net_pnl"].sum()

    if overall_net_pnl > 0:
        overall_status = "Overall Profit"
    elif overall_net_pnl < 0:
        overall_status = "Overall Loss"
    else:
        overall_status = "Break-even"

    df_sorted = df.sort_values(by=open_col).copy()
    df_sorted["prev_close"] = df_sorted[close_col].shift(1)
    df_sorted["gap_seconds"] = (df_sorted[open_col] - df_sorted["prev_close"]).dt.total_seconds()

    quick_reentry = df_sorted[
        (df_sorted["gap_seconds"] >= 0) & (df_sorted["gap_seconds"] <= 5)
    ].copy()

    daily_counts = df.groupby("trade_date").size().reset_index(name="trade_count")
    above_limit = daily_counts[daily_counts["trade_count"] > trade_limit].copy()

    if short_pct >= 60:
        verdict = "Possible toxic flow"
    elif short_pct >= 30:
        verdict = "Needs review"
    else:
        verdict = "Relatively normal"

    summary_row = {
        "Account": account_number,
        "Total Trades": total_trades,
        "Trades <= 180 sec": short_count,
        "% Trades <= 180 sec": round(short_pct, 2),
        "Positive Profit (<=180 sec)": round(positive_short_profit, 2),
        "Negative Profit (<=180 sec)": round(negative_short_profit, 2),
        "Total Profit": round(total_profit, 2),
        "Total Commission": round(total_commission, 2),
        "Total Swap": round(total_swap, 2),
        "Overall Net P&L": round(overall_net_pnl, 2),
        "Overall Result": overall_status,
        "Close->Open <=5 sec Count": len(quick_reentry),
        f"Days > {trade_limit} Trades": len(above_limit),
        "Toxic Flow Verdict": verdict
    }

    summary_df = pd.DataFrame({
        "Metric": [
            "Total Trades",
            "Trades <= 180 sec",
            "% Trades <= 180 sec",
            "Positive Profit (<=180 sec)",
            "Negative Profit (<=180 sec)",
            "Total Profit",
            "Total Commission",
            "Total Swap",
            "Overall Net P&L (Profit + Commission + Swap)",
            "Overall Result",
            "Close -> Next Open within 5 sec",
            f"Dates with More Than {trade_limit} Trades",
            "Toxic Flow Verdict"
        ],
        "Value": [
            total_trades,
            short_count,
            f"{short_pct:.2f}%",
            round(positive_short_profit, 2),
            round(negative_short_profit, 2),
            round(total_profit, 2),
            round(total_commission, 2),
            round(total_swap, 2),
            round(overall_net_pnl, 2),
            overall_status,
            len(quick_reentry),
            len(above_limit),
            verdict
        ]
    })

    short_trades.insert(0, "Account", account_number)
    quick_reentry.insert(0, "Account", account_number)
    above_limit.insert(0, "Account", account_number)

    return {
        "account_number": account_number,
        "summary_row": summary_row,
        "summary_df": summary_df,
        "short_trades": short_trades,
        "quick_reentry": quick_reentry,
        "above_limit": above_limit,
    }


uploaded_files = st.file_uploader(
    "Upload Excel or CSV file(s)",
    type=["xlsx", "xls", "csv"],
    accept_multiple_files=True
)

trade_limit = st.number_input(
    "Show dates where client took more than this many trades in a day",
    min_value=1,
    value=80,
    step=1
)

if uploaded_files:
    parsed_files = []
    file_errors = []

    for uploaded_file in uploaded_files:
        try:
            if uploaded_file.name.endswith(".csv"):
                df_raw = pd.read_csv(uploaded_file, header=None)
                account_number = "Unknown"
            else:
                xls = pd.ExcelFile(uploaded_file)
                sheet_name = xls.sheet_names[0]
                df_raw = pd.read_excel(uploaded_file, sheet_name=sheet_name, header=None)
                account_number = extract_account_number(df_raw)

            df_positions = extract_positions_table(df_raw)

            parsed_files.append({
                "file_name": uploaded_file.name,
                "account_number": account_number,
                "df_raw": df_raw,
                "df_positions": df_positions
            })

        except Exception as e:
            file_errors.append(f"{uploaded_file.name}: {e}")

    if file_errors:
        st.error("Some files could not be processed:")
        for err in file_errors:
            st.write(f"- {err}")

    if parsed_files:
        sample_df = parsed_files[0]["df_positions"]
        cols = list(sample_df.columns)

        open_col_default = "Time" if "Time" in cols else cols[0]
        close_col_default = "Time_2" if "Time_2" in cols else cols[min(1, len(cols) - 1)]
        profit_col_default = "Profit" if "Profit" in cols else cols[0]
        symbol_col_default = "Symbol" if "Symbol" in cols else cols[0]
        commission_col_default = "Commission" if "Commission" in cols else cols[0]
        swap_col_default = "Swap" if "Swap" in cols else cols[0]

        st.subheader("Confirm Columns")
        c1, c2, c3 = st.columns(3)
        with c1:
            open_col = st.selectbox("Open Time Column", cols, index=cols.index(open_col_default))
            close_col = st.selectbox("Close Time Column", cols, index=cols.index(close_col_default))
        with c2:
            profit_col = st.selectbox("Profit Column", cols, index=cols.index(profit_col_default))
            symbol_col = st.selectbox("Symbol Column", cols, index=cols.index(symbol_col_default))
        with c3:
            commission_col = st.selectbox("Commission Column", cols, index=cols.index(commission_col_default))
            swap_col = st.selectbox("Swap Column", cols, index=cols.index(swap_col_default))

        if st.button("Run Analysis"):
            results = []
            analysis_errors = []

            for item in parsed_files:
                try:
                    result = analyze_account(
                        df=item["df_positions"],
                        account_number=item["account_number"],
                        open_col=open_col,
                        close_col=close_col,
                        profit_col=profit_col,
                        symbol_col=symbol_col,
                        commission_col=commission_col,
                        swap_col=swap_col,
                        trade_limit=trade_limit
                    )
                    results.append(result)
                except Exception as e:
                    analysis_errors.append(f'{item["file_name"]} / Account {item["account_number"]}: {e}')

            if analysis_errors:
                st.error("Some accounts could not be analyzed:")
                for err in analysis_errors:
                    st.write(f"- {err}")

            if results:
                st.markdown("## Combined Toxic Flow Summary")

                combined_summary_df = pd.DataFrame([r["summary_row"] for r in results])
                st.dataframe(combined_summary_df, use_container_width=True, hide_index=True)

                combined_short_trades = pd.concat(
                    [r["short_trades"] for r in results if not r["short_trades"].empty],
                    ignore_index=True
                ) if any(not r["short_trades"].empty for r in results) else pd.DataFrame()

                combined_quick_reentry = pd.concat(
                    [r["quick_reentry"] for r in results if not r["quick_reentry"].empty],
                    ignore_index=True
                ) if any(not r["quick_reentry"].empty for r in results) else pd.DataFrame()

                combined_above_limit = pd.concat(
                    [r["above_limit"] for r in results if not r["above_limit"].empty],
                    ignore_index=True
                ) if any(not r["above_limit"].empty for r in results) else pd.DataFrame()

                st.markdown("## Account-wise Results")

                for r in results:
                    with st.expander(f'Account {r["account_number"]}', expanded=False):
                        col1, col2 = st.columns(2)

                        with col1:
                            st.markdown("### Summary")
                            st.dataframe(r["summary_df"], use_container_width=True, hide_index=True)

                        with col2:
                            st.markdown("### Key Results")
                            metrics_df = pd.DataFrame([r["summary_row"]]).T.reset_index()
                            metrics_df.columns = ["Metric", "Value"]
                            st.dataframe(metrics_df, use_container_width=True, hide_index=True)

                        st.markdown("### Close -> Next Open within 5 sec")
                        if not r["quick_reentry"].empty:
                            st.dataframe(r["quick_reentry"], use_container_width=True, hide_index=True)
                        else:
                            st.info("No such cases found.")

                        st.markdown("### Scalping Trade Details (Trades <= 180 sec)")
                        if not r["short_trades"].empty:
                            st.dataframe(r["short_trades"], use_container_width=True, hide_index=True)
                        else:
                            st.info("No trades closed within 180 seconds.")

                        st.markdown(f"### Dates with More Than {trade_limit} Trades")
                        if not r["above_limit"].empty:
                            st.dataframe(r["above_limit"], use_container_width=True, hide_index=True)
                        else:
                            st.info(f"No dates found where trades were more than {trade_limit}.")

                excel_sheets = {
                    "Combined_Summary": combined_summary_df
                }

                if not combined_short_trades.empty:
                    excel_sheets["Scalping_Trades"] = combined_short_trades

                if not combined_quick_reentry.empty:
                    excel_sheets["Close_to_Open_5sec"] = combined_quick_reentry

                if not combined_above_limit.empty:
                    excel_sheets["Days_Above_Limit"] = combined_above_limit

                for r in results:
                    safe_acc = str(r["account_number"])[:20]
                    excel_sheets[f"Summary_{safe_acc}"] = r["summary_df"]

                st.markdown("## Download Reports")
                st.download_button(
                    label="Download Combined Analysis Report (Excel)",
                    data=to_excel_bytes(excel_sheets),
                    file_name="combined_toxic_flow_analysis.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
