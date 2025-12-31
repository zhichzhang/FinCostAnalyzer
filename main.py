import pandas as pd
import numpy as np
from pathlib import Path
import warnings

warnings.simplefilter("ignore", UserWarning)

INPUT_DIR = Path("assets/input")
OUTPUT_DIR = Path("output")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
SUMMARIES_DIR = OUTPUT_DIR / "summaries"
SUMMARIES_DIR.mkdir(parents=True, exist_ok=True)

SUMMARY_EXCEL_OUT = OUTPUT_DIR / "summary.xlsx"
SUMMARY_TXT_OUT = OUTPUT_DIR / "summary.txt"

construction_items = [
    "Construction Loan Interest",
    "Origination Fee",
    "Credit Enhancement/Application Fee",
    "Bond Premium",
    "Cost of Issuance",
    "Title & Recording",
    "Taxes",
    "Insurance",
    "Other"
]

permanent_items = [
    "Loan Origination Fee",
    "Credit Enhancement/Application Fee",
    "Title & Recording",
    "Taxes",
    "Insurance",
    "Other"
]

def clean_number(val):
    """Convert a string or number to float, stripping $ and commas."""
    try:
        return float(str(val).replace("$", "").replace(",", "").strip())
    except:
        return np.nan

def print_warning(msg):
    """Print a warning message in red."""
    RED = "\033[31m"
    RESET = "\033[0m"
    print(f"{RED}Warning: {msg}{RESET}")

def print_generated(msg):
    """Print a generated file notification in green."""
    GREEN = "\033[32m"
    RESET = "\033[0m"
    print(f"{GREEN}Generated: {msg}{RESET}")

def extract_section(df, start_kw):
    """Extract a section of the dataframe starting after a keyword."""
    matches = df[0].astype(str).str.contains(start_kw, case=False, na=False)
    if not matches.any():
        return pd.DataFrame()
    start_idx = matches.idxmax()
    return df.iloc[start_idx + 1 :, :]

def parse_sources_and_uses_budget_tab(df, start_kw, total_kw, expected_items=None):
    """Parse a budget section, returning items, reported/ calculated totals, reconcile flag, and missing items."""
    section = extract_section(df, start_kw)
    items = []
    reported_total = np.nan
    found_labels = []

    for _, row in section.iterrows():
        label = str(row[0]).strip()
        value = clean_number(row[1])
        if not label:
            continue
        if total_kw.lower() in label.lower():
            reported_total = value
            break
        if not np.isnan(value):
            items.append({"label": label, "value": value})
            found_labels.append(label.lower())

    calc_total = sum(i["value"] for i in items)
    reconcile_flag = (
        not np.isnan(reported_total) and np.isclose(calc_total, reported_total, rtol=1e-2)
    )

    missing_items = []
    if expected_items:
        for ei in expected_items:
            if ei.lower() != "other" and ei.lower() not in found_labels:
                missing_items.append(ei)

    return items, reported_total, calc_total, reconcile_flag, missing_items

def parse_application_tab(app_df):
    """Extract total units and total square footage from the Application sheet."""
    total_units, total_sf = np.nan, np.nan
    app_df = app_df.fillna("").astype(str)
    app_df.iloc[:, 3:31] = app_df.iloc[:, 3:31].ffill(axis=0)

    found_units = False
    for col_idx in range(3, 31):
        for row_idx, val in enumerate(app_df.iloc[:, col_idx]):
            if "total number of units" in val.lower() and "excluding managers" in val.lower():
                try:
                    total_units = clean_number(app_df.iloc[row_idx, 32])
                    found_units = True
                except:
                    total_units = np.nan
                break
        if found_units:
            break

    found_sf = False
    for col_idx in range(3, 31):
        for row_idx, val in enumerate(app_df.iloc[:, col_idx]):
            if "total square footage of all residential units" in val.lower() and "excluding managers" in val.lower():
                try:
                    total_sf = clean_number(app_df.iloc[row_idx, 32])
                    found_sf = True
                except:
                    total_sf = np.nan
                break
        if found_sf:
            break

    if np.isnan(total_units):
        print_warning("Total number of units not found.")
    if np.isnan(total_sf):
        print_warning("Total square footage of all residential units not found.")

    return total_units, total_sf

def get_financing_percent_of_hard_costs(su_df):
    """Extract total new construction costs from 'NEW CONSTRUCTION' section; return np.nan and flag if not found."""
    su_df = su_df.fillna("").astype(str)
    new_constr_match = su_df[0].str.contains("NEW CONSTRUCTION", case=False, na=False)
    if not new_constr_match.any():
        print_warning("NEW CONSTRUCTION section not found.")
        return np.nan, True

    start_idx = new_constr_match.idxmax()
    section_df = su_df.iloc[start_idx + 1 : , :].reset_index(drop=True)
    total_match = section_df[0].str.contains("Total New Construction Costs", case=False, na=False)
    if total_match.any():
        row_idx = total_match.idxmax()
        row = section_df.iloc[row_idx]
        for val in row[1:]:
            cleaned = clean_number(val)
            if not np.isnan(cleaned) and cleaned > 0:
                return cleaned, False

    print_warning(f"Total New Construction Costs not found or zero, fallback applied.")
    return np.nan, True

def process_application_excel(file_path):
    """Process a single Excel application file and return parsed results."""
    app_name = file_path.stem
    print("-" * 60)
    print(f"Processing: {file_path}")
    result = {"Application": app_name}

    try:
        su_df = pd.read_excel(file_path, sheet_name="Sources and Uses Budget", header=None).fillna("")
    except:
        print(f"{app_name}: Sources and Uses Budget missing")
        return None

    try:
        app_df = pd.read_excel(file_path, sheet_name="Application", header=None).fillna("")
    except:
        app_df = pd.DataFrame()

    ci_items, ci_rep, ci_calc, ci_ok, ci_missing = parse_sources_and_uses_budget_tab(
        su_df, "CONSTRUCTION INTEREST & FEES", "Total Construction Interest & Fees", expected_items=construction_items
    )

    pf_items, pf_rep, pf_calc, pf_ok, pf_missing = parse_sources_and_uses_budget_tab(
        su_df, "PERMANENT FINANCING", "Total Permanent Financing Costs", expected_items=permanent_items
    )

    total_units, total_sf = parse_application_tab(app_df)
    units_flag = np.isnan(total_units)
    sf_flag = np.isnan(total_sf)

    financing_percent_of_hard_costs, financing_percent_of_hard_costs_flag = get_financing_percent_of_hard_costs(su_df)
    financing_total = ci_rep + pf_rep if not np.isnan(ci_rep) and not np.isnan(pf_rep) else np.nan
    total_fallback_flag = financing_percent_of_hard_costs_flag or units_flag or sf_flag

    result.update({
        "CI_Total_Reported": ci_rep,
        "CI_Total_Calc": ci_calc,
        "CI_Reconcile": ci_ok,
        "CI_Missing_Items": ci_missing,
        "PF_Total_Reported": pf_rep,
        "PF_Total_Calc": pf_calc,
        "PF_Reconcile": pf_ok,
        "PF_Missing_Items": pf_missing,
        "Financing_Total": financing_total,
        "Financing_per_Unit": financing_total / total_units if total_units else np.nan,
        "Financing_per_SF": financing_total / total_sf if total_sf else np.nan,
        "Financing_pct_HardCost": financing_total / financing_percent_of_hard_costs if financing_percent_of_hard_costs else np.nan,
        "HardCost_Flag": financing_percent_of_hard_costs_flag,
        "CI_Items": ci_items,
        "PF_Items": pf_items,
        "Fallback_Flag": total_fallback_flag
    })
    print(f"Processed: {file_path}")
    return result

def write_summary(results):
    """Write per-application summaries to text files and combined summary to Excel and text."""
    rows = []
    with open(SUMMARY_TXT_OUT, "w", encoding="utf-8") as f_summary:
        f_summary.write("==== Combined Summary of All Applications ====\n\n")

    for r in results:
        flagged = (
            not r["CI_Reconcile"] or
            not r["PF_Reconcile"] or
            r["HardCost_Flag"] or
            bool(r["CI_Missing_Items"]) or
            bool(r["PF_Missing_Items"])
        )

        base = {
            "Application": r["Application"],
            "Flagged": "True" if flagged else "False",
            "Construction Interest & Fees Total": f"${r['CI_Total_Reported']:,.0f}" if r['CI_Total_Reported'] else "N/A",
            "Construction Interest & Fees Reconcile": "PASS" if r["CI_Reconcile"] else "FAIL",
            "Construction Interest & Fees Missing Items": ", ".join(r["CI_Missing_Items"]) if r["CI_Missing_Items"] else "Other",
            "Permanent Financing Total": f"${r['PF_Total_Reported']:,.0f}" if r['PF_Total_Reported'] else "N/A",
            "Permanent Financing Reconcile": "PASS" if r["PF_Reconcile"] else "FAIL",
            "Permanent Financing Missing Items": ", ".join(r["PF_Missing_Items"]) if r["PF_Missing_Items"] else "Other",
            "Combined Financing Costs": f"${r['Financing_Total']:,.0f}" if r['Financing_Total'] else "N/A",
            "Financing per Unit": f"${r['Financing_per_Unit']:,.2f}" if r['Financing_per_Unit'] else "N/A",
            "Financing per SF": f"${r['Financing_per_SF']:,.2f}" if r['Financing_per_SF'] else "N/A",
            "Financing Costs as a Percentage of Hard Costs": f"{r['Financing_pct_HardCost']:.2%}" if not np.isnan(r['Financing_pct_HardCost']) else "N/A",
            "Hard Costs Availability": "NO" if r["HardCost_Flag"] else "YES"
        }
        rows.append(base)

        APPLICATION_SUMMARY_OUT = SUMMARIES_DIR / f"{r['Application']}_summary.txt"

        with open(APPLICATION_SUMMARY_OUT, "w", encoding="utf-8") as f_txt, open(SUMMARY_TXT_OUT, "a", encoding="utf-8") as f_summary:
            for handle in (f_txt, f_summary):
                handle.write("=" * 60 + "\n")
                handle.write(f"Application: {r['Application']}\n")
                handle.write(f"Flagged: {flagged}\n")
                handle.write("-" * 60 + "\n")
            for title, items, rep, calc, ok, missing in [
                ("Construction Interest & Fees", r["CI_Items"], r["CI_Total_Reported"], r["CI_Total_Calc"], r["CI_Reconcile"], r["CI_Missing_Items"]),
                ("Permanent Financing", r["PF_Items"], r["PF_Total_Reported"], r["PF_Total_Calc"], r["PF_Reconcile"], r["PF_Missing_Items"])
            ]:
                for handle in (f_txt, f_summary):
                    handle.write(title + "\n" + "-" * 60 + "\n")
                    for i in items:
                        handle.write(f"{i['label']:<35} ${i['value']:>12,.0f}\n")
                    handle.write("-" * 60 + "\n")
                    handle.write(f"Reported Total: ${rep:,.0f}\n")
                    handle.write(f"Calculated Total: ${calc:,.0f}\n")
                    handle.write(f"Reconciliation Validation: {'PASS' if ok else 'FAIL'}\n")
                    handle.write(f"Missing Items: {', '.join(missing) if missing else 'N/A'}\n")
                    handle.write("-" * 60 + "\n")
            for handle in (f_txt, f_summary):
                handle.write(f"Combined Financing Costs: ${r['Financing_Total']:,.0f}\n")
                handle.write(f"Per Unit: ${r['Financing_per_Unit']:,.2f}\n")
                handle.write(f"Per SF: ${r['Financing_per_SF']:,.2f}\n")
                handle.write(f"Financing Costs as a Percentage of Hard Costs: {r['Financing_pct_HardCost']:.2%}" if not np.isnan(r['Financing_pct_HardCost']) else "Financing Costs as a Percentage of Hard Costs: N/A")
                handle.write("\n")
                handle.write(f"Hard Costs Availability: {'NO' if r['HardCost_Flag'] else 'YES'}\n")
                handle.write("=" * 60 + "\n\n")

        print_generated(f"{APPLICATION_SUMMARY_OUT}")

    pd.DataFrame(rows).to_excel(SUMMARY_EXCEL_OUT, index=False)
    print_generated(f"{SUMMARY_EXCEL_OUT}")
    print_generated(f"{SUMMARY_TXT_OUT}")

def main():
    """Process all Excel files in INPUT_DIR and write combined summaries."""
    results = []
    for file in INPUT_DIR.glob("*.xlsx"):
        r = process_application_excel(file)
        if r:
            results.append(r)
    write_summary(results)

if __name__ == "__main__":
    main()
