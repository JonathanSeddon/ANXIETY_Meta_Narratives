import json
import re
import pandas as pd
from openpyxl import load_workbook

CONFIG_PATH = "ANXIETY_keywords_v1.json"
INPUT_PATH = "SLR_Anxiety.xlsx"
OUTPUT_PATH = "ANXIETY_scored_history.xlsx"

def get_next_version(wb, base_name):
    nums = []
    for name in wb.sheetnames:
        if name.startswith(base_name + "_"):
            try:
                nums.append(int(name.split("_")[-1]))
            except ValueError:
                continue
    return max(nums) + 1 if nums else 1

def find_matches(text, patterns):
    return [m.group(0) for rx in patterns for m in rx.finditer(text)]

def check_proximity(text, set_a, set_b, window, sets):
    tokens = re.findall(r"\w+", text.lower())
    positions_a = [i for i, t in enumerate(tokens) if any(rx.search(t) for rx in sets[set_a])]
    positions_b = [i for i, t in enumerate(tokens) if any(rx.search(t) for rx in sets[set_b])]
    return any(abs(a - b) <= window for a in positions_a for b in positions_b)

def score_paper(title, abstract, sets, cfg):
    text = f"{title} {abstract}".strip()
    matched_keywords = []
    themes = [
        "IT", "Automation Anxiety",
        "Job/Task Displacement", "Deskilling",
        "Data/Information Risks", "IT Outsourcing", "IT Productivity Paradox"
    ]
    theme_map = {
        "Job/Task Displacement": "Anxiety_Displacement",
        "Deskilling": "Anxiety_Deskilling",
        "Data/Information Risks": "Anxiety_DataRisk",
        "IT Outsourcing": "Anxiety_Outsourcing",
        "IT Productivity Paradox": "Anxiety_ProductivityParadox"
    }
    if not find_matches(text, sets["IT"]):
        return {"IT": "No", "Automation Anxiety": "No", "Status": "Reject", "Score": -1, "Reason": "No IT terms"}
    if not find_matches(text, sets["Automation Anxiety"]):
        return {"IT": "Yes", "Automation Anxiety": "No", "Status": "Reject", "Score": -1, "Reason": "No Automation Anxiety"}
    score = 2
    results = {"IT": "Yes", "Automation Anxiety": "Yes"}
    for i, theme in enumerate(theme_map.keys(), start=1):
        hits = find_matches(text, sets[theme])
        prox_key = theme_map[theme]
        window = cfg["proximity_pairs"][prox_key]["window"]
        prox = check_proximity(text, "Automation Anxiety", theme, window, sets)
        results[theme] = "Yes" if hits else ""
        results[f"Prox{i}"] = "Yes" if prox else ""
        if prox:
            score += 1
        matched_keywords.extend(hits)
    status = "Ok" if score > 2 else "Check"
    results.update({
        "Status": status,
        "Score": score,
        "Matched Keywords": "; ".join(sorted(set(matched_keywords)))
    })
    return results

def pattern_stats(df, text_cols, regex_sets):
    stats = []
    for theme, patterns in regex_sets.items():
        for pat in patterns:
            rx = re.compile(pat, re.I | re.U)
            count = 0
            for _, row in df.iterrows():
                text = " ".join([str(row[col]) for col in text_cols if col in row and pd.notnull(row[col])])
                count += len(rx.findall(text))
            stats.append({"Pattern": pat, "Count": count})
    return pd.DataFrame(stats)

def add_review_columns_and_create_gold(output_path, results_version, gold_version):
    df = pd.read_excel(output_path, sheet_name=results_version)
    for col in ["CheckA", "CheckB", "Final"]:
        if col not in df.columns:
            df[col] = ""
    with pd.ExcelWriter(output_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
        df.to_excel(writer, sheet_name=results_version, index=False)
    gold_cols = ["#",
                 "Job/Task Displacement_Gold",
                 "Deskilling_Gold",
                 "Data/Information Risks_Gold",
                 "IT Outsourcing_Gold",
                 "IT Productivity Paradox_Gold",
                 "Triage_Gold"]
    gold_df = pd.DataFrame(columns=gold_cols)
    gold_df["#"] = df["#"]
    for col in gold_cols[1:]:
        gold_df[col] = ""
    with pd.ExcelWriter(output_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
        gold_df.to_excel(writer, sheet_name=gold_version, index=False)
    print(f"Added reviewer columns to {results_version} in {output_path}")

def process_excel(input_path, output_path, title_col="title", abstract_col="abstract"):
    with open(CONFIG_PATH, "r", encoding="utf-8") as f:
        cfg = json.load(f)
    sets = {name: [re.compile(p, re.I | re.U) for p in pats] for name, pats in cfg["regex_sets"].items()}
    df = pd.read_excel(input_path)
    cols_map = {c.lower(): c for c in df.columns}
    tcol = cols_map.get(title_col.lower(), title_col)
    acol = cols_map.get(abstract_col.lower(), abstract_col)
    output_cols = [
        "IT", "Automation Anxiety",
        "Job/Task Displacement", "Prox1",
        "Deskilling", "Prox2",
        "Data/Information Risks", "Prox3",
        "IT Outsourcing", "Prox4",
        "IT Productivity Paradox", "Prox5",
        "Matched Keywords", "Score", "Status", "Reason"
    ]
    for col in output_cols:
        if col not in df.columns:
            df[col] = ""
    for i, row in df.iterrows():
        title = str(row.get(tcol, "")).strip()
        abstract = str(row.get(acol, "")).strip()
        result = score_paper(title, abstract, sets, cfg)
        for k, v in result.items():
            if k in df.columns:
                df.at[i, k] = v
    theme_cols = [
        "IT", "Automation Anxiety",
        "Job/Task Displacement", "Prox1",
        "Deskilling", "Prox2",
        "Data/Information Risks", "Prox3",
        "IT Outsourcing", "Prox4",
        "IT Productivity Paradox", "Prox5"
    ]
    total_records = len(df)
    summary = []
    for col in theme_cols:
        sum_yes = (df[col] == "Yes").sum()
        pct = round(100 * sum_yes / total_records, 2) if total_records else 0
        summary.append({"Theme": col, "Sum": sum_yes, "% of Total": pct})
    status_ok = (df["Status"] == "Ok").sum()
    status_check = (df["Status"] == "Check").sum()
    status_reject = (df["Status"] == "Reject").sum()
    summary.extend([
        {"Theme": "Status Ok", "Sum": status_ok, "% of Total": round(100 * status_ok / total_records, 2)},
        {"Theme": "Status Check", "Sum": status_check, "% of Total": round(100 * status_check / total_records, 2)},
        {"Theme": "Status Reject", "Sum": status_reject, "% of Total": round(100 * status_reject / total_records, 2)},
        {"Theme": "Number of Records", "Sum": total_records, "% of Total": 100.0}
    ])
    for k, v in cfg["proximity_pairs"].items():
        summary.append({
            "Theme": f"Proximity: {k}",
            "Sum": f"window={v['window']}",
            "% of Total": ""
        })
    summary_df = pd.DataFrame(summary)
    pattern_stats_df = pattern_stats(df, [tcol, acol], cfg["regex_sets"])
    core_cols = [
        "#", "IT", "Automation Anxiety", "Job/Task Displacement", "Prox1",
        "Deskilling", "Prox2", "Data/Information Risks", "Prox3",
        "IT Outsourcing", "Prox4", "IT Productivity Paradox", "Prox5", "Status"
    ]
    if "#" not in df.columns:
        df.insert(0, "#", range(1, len(df) + 1))
    core_df = df[core_cols] if all(col in df.columns for col in core_cols) else df[[c for c in core_cols if c in df.columns]]
    try:
        wb = load_workbook(output_path)
    except Exception:
        wb = None
    if wb:
        results_ver = get_next_version(wb, "Results")
        theme_ver = get_next_version(wb, "Theme_Count")
        pattern_ver = get_next_version(wb, "Pattern_stats")
        core_ver = get_next_version(wb, "Core")
        with pd.ExcelWriter(output_path, engine='openpyxl', mode='a', if_sheet_exists='new') as writer:
            df.to_excel(writer, sheet_name=f"Results_{results_ver:03d}", index=False)
            summary_df.to_excel(writer, sheet_name=f"Theme_Count_{theme_ver:03d}", index=False)
            pattern_stats_df.to_excel(writer, sheet_name=f"Pattern_stats_{pattern_ver:03d}", index=False)
            core_df.to_excel(writer, sheet_name=f"Core_{core_ver:03d}", index=False)
        # Add reviewer columns and create GOLD sheet for this version
        add_review_columns_and_create_gold(output_path, results_version=f"Results_{results_ver:03d}", gold_version=f"GOLD_{results_ver:03d}")
    else:
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name="Results_001", index=False)
            summary_df.to_excel(writer, sheet_name="Theme_Count_001", index=False)
            pattern_stats_df.to_excel(writer, sheet_name="Pattern_stats_001", index=False)
            core_df.to_excel(writer, sheet_name="Core_001", index=False)
        add_review_columns_and_create_gold(output_path, results_version="Results_001", gold_version="GOLD_001")
    print(f"Processing complete. Output saved to: {output_path}")

if __name__ == "__main__":
    process_excel(INPUT_PATH, OUTPUT_PATH)