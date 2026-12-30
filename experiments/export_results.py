"""Export every result table as CSV files and one Excel workbook with descriptive column names.

Reads results/summary/*.csv and configs/; runs no experiment. The two development-run tables come from
the local build log docs/PROGRESS.md (not in git) or, without it, from their existing CSV files. "mean ± std" cells are split into two numeric columns. If the raw runs are present
(results/suite/, git-ignored), per-seed, per-round and shadow-scoring tables are exported as well.

Usage:  python experiments/export_results.py          (needs openpyxl: pip install -e ".[excel]")
Output: final_results/*.csv and final_results/all_results.xlsx
"""

from __future__ import annotations

import csv
import json
import math
import re
from pathlib import Path

import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

REPO = Path(__file__).resolve().parents[1]
SUMMARY = REPO / "results" / "summary"
SUITE = REPO / "results" / "suite"
OUT = REPO / "final_results"
NA = "not applicable"

DEFENCES = {
    "fedavg": "None (FedAvg)", "median": "Coordinate-wise median",
    "full": "Full-dimensional detector", "projected": "Projected detector (k=64)",
}
SCENARIOS = {"clean": "No attack", "attack": "Label-flip attack (8 Sybils, 7 to 1)"}
ATTACKERS = {
    "known_projection": "Knows projection matrix (key leaked)",
    "guessed_projection": "Guesses projection matrix (key secret)",
    "gaussian": "Gaussian noise (key secret)",
}
ACC, ASR = "Test Accuracy (rounds 11-20)", "Attack Success Rate (rounds 11-20)"
FPR, RECALL = "False Positive Rate", "Sybil Detection Recall"


def read(path: Path) -> list[dict]:
    with open(path, newline="", encoding="utf-8") as fh:
        return list(csv.DictReader(fh))


def num(text: str):
    try:
        value = float(text)
    except ValueError:
        return text
    if math.isnan(value):  # undefined, e.g. evasion norm in a run without evasion
        return NA
    return int(value) if re.fullmatch(r"-?\d+", text) else value


def mean_std(name: str, cell: str) -> dict:
    if "±" in cell:
        mean, std = (float(x) for x in cell.split("±"))
    else:
        mean = std = NA
    return {f"{name} - Mean": mean, f"{name} - Std Dev": std}


def detector(text: str) -> dict:
    k = re.search(r"k=(\d+)", text)
    return {"Detector": "Projected" if k else "Full-dimensional", "Projection Dimension k": int(k[1]) if k else NA}


def distortion() -> list[dict]:
    return [{
        "Projection Dimension k": "Full (no projection)" if r["k"] == "full" else int(r["k"]),
        "Mean Absolute Cosine Error": float(r["mean_abs_err"]),
        "95th Percentile Absolute Cosine Error (mean over rounds)": float(r["p95_abs_err"]),
        "Maximum Absolute Cosine Error (mean over rounds)": float(r["max_abs_err"]),
        "Mean Cosine Similarity: Sybil-Sybil": float(r["cos_sybil_sybil"]),
        "Mean Cosine Similarity: Honest-Honest": float(r["cos_honest_honest"]),
        "Mean Cosine Similarity: Sybil-Honest": float(r["cos_sybil_honest"]),
    } for r in read(SUMMARY / "e1_distortion.csv")]


def detection_vs_k() -> list[dict]:
    return [{
        **detector(r["detector"]), "Distance Threshold (tau)": float(r["tau"]),
        **mean_std("Detection F1 Score (attack)", r["F1 (attack)"]),
        **mean_std(f"{RECALL} (attack)", r["recall (attack)"]),
        **mean_std(f"{FPR} (attack)", r["FPR (attack)"]),
        **mean_std(f"{FPR} (no attack)", r["FPR (clean)"]),
    } for r in read(SUMMARY / "detection_vs_k.csv")]


def defences() -> list[dict]:
    return [{
        "Scenario": SCENARIOS[r["scenario"]], "Defence": DEFENCES[r["defence"]], "Number of Seeds": int(r["seeds"]),
        **mean_std(ACC, r["acc (r11-20)"]), **mean_std(ASR, r["ASR (r11-20)"]),
        # F1 has no meaning without Sybils
        **mean_std("Detection F1 Score", r["F1"] if r["scenario"] == "attack" else NA),
        **mean_std(FPR, r["FPR"]),
        "Skipped Rounds (total)": NA if r["skipped rounds"] == "—" else int(r["skipped rounds"]),
        **mean_std("Detector Time per Round (ms)", r["detector ms/round"]),
    } for r in read(SUMMARY / "e2_defences.csv")]


def label_skew() -> list[dict]:
    return [{
        "Dirichlet Alpha (smaller = more non-IID)": float(r["alpha"]), **detector(r["detector"]),
        "Distance Threshold (tau)": float(r["tau"]),
        **mean_std(f"{FPR} (no attack)", r["FPR (clean)"]), **mean_std(f"{FPR} (attack)", r["FPR (attack)"]),
        **mean_std("Detection F1 Score (attack)", r["F1 (attack)"]),
    } for r in read(SUMMARY / "e3_label_skew.csv")]


def evasion() -> list[dict]:
    return [{
        "Attacker Type": ATTACKERS[r["attacker"]],
        "Evasion Budget (perturbation norm / update norm)": float(r["budget"]), "Number of Seeds": int(r["seeds"]),
        **mean_std(f"Projected Detector {RECALL}", r["projected recall"]),
        **mean_std(f"Projected Detector {FPR}", r["projected FPR"]),
        **mean_std(f"Full-Dimensional Detector {RECALL}", r["full-dim recall (shadow)"].replace("see E2", NA)),
        **mean_std(ASR, r["ASR (r11-20)"]), **mean_std(ACC, r["acc (r11-20)"]),
    } for r in read(SUMMARY / "e6_evasion.csv")]


def runtime() -> list[dict]:
    varied = {"vary_n": "Number of clients", "vary_d": "Update dimension d", "vary_k": "Projection dimension k"}
    rows = []
    for r in read(SUMMARY / "e5_scalability.csv"):
        ms = {c: 1e3 * float(r[c]) for c in ("full_similarity", "gen_shake256", "gen_pcg64", "project",
                                            "projected_sim", "clustering", "projected_total_shake256")}
        rows.append({
            "Parameter Varied": varied[r["grid"]], "Number of Clients": int(r["n"]),
            "Update Dimension d": int(r["d"]), "Projection Dimension k": int(r["k"]),
            "Full-Dimensional Similarity Time (ms)": ms["full_similarity"],
            "SHAKE-256 Matrix Generation Time (ms)": ms["gen_shake256"],
            "PCG64 Matrix Generation Time (ms)": ms["gen_pcg64"],
            "Projection Time (ms)": ms["project"], "Projected Similarity Time (ms)": ms["projected_sim"],
            "Clustering Time (ms)": ms["clustering"],
            "Projected Total Time, excluding clustering (ms)": ms["projected_total_shake256"],
            "Speedup of Projected over Full-Dimensional (x)": ms["full_similarity"] / ms["projected_total_shake256"],
            "Stored Full-Dimensional Updates (MB)": int(r["stored_full_bytes"]) / 1e6,
            "Stored Projected Updates (MB)": int(r["stored_projected_bytes"]) / 1e6,
            "Projection Matrix Size (MB)": int(r["matrix_bytes"]) / 1e6,
        })
    return rows


def thresholds() -> list[dict]:
    text = (REPO / "configs" / "tuned_thresholds.yaml").read_text(encoding="utf-8")
    found = re.findall(r"#\s+(\w+): tau ([\d.]+), feasible \w+, F1 ([\d.]+), FPR attack ([\d.]+), FPR clean ([\d.]+)", text)
    if {n: float(t) for n, t, *_ in found} != yaml.safe_load(text):
        raise ValueError("tuned_thresholds.yaml: comments and values disagree")
    return [{
        **detector(n.replace("_k", " k=")), "Tuned Distance Threshold (tau)": float(t),
        "Detection F1 Score (attack, seed 0)": float(f1), f"{FPR} (attack, seed 0)": float(fa),
        f"{FPR} (no attack, seed 0)": float(fc),
    } for n, t, f1, fa, fc in found]


def configuration() -> list[dict]:
    default, attack = (yaml.safe_load((REPO / "configs" / f).read_text(encoding="utf-8"))
                       for f in ("default.yaml", "label_flip.yaml"))
    rows = []
    for section, values in default.items():
        for key, value in (values.items() if isinstance(values, dict) else [("", values)]):
            other = attack[section].get(key, value) if key else attack[section]
            show = lambda v: "none" if v == [] else v
            rows.append({"Section": section, "Parameter": key or section,
                         "Value (no-attack base config)": show(value), "Value (attack base config)": show(other)})
    return rows


def progress_table(name: str, first_header: str, columns: list[str]) -> list[dict]:
    """A Markdown table from docs/PROGRESS.md, found by its header row; else the already exported CSV."""
    log = REPO / "docs" / "PROGRESS.md"
    if not log.exists():
        with open(OUT / f"{name}.csv", newline="", encoding="utf-8-sig") as fh:
            return [{c: num(v) for c, v in row.items()} for row in csv.DictReader(fh)]
    lines = log.read_text(encoding="utf-8").splitlines()
    start = next(i for i, line in enumerate(lines) if line.startswith(first_header))
    rows = []
    for line in lines[start + 2:]:
        if not line.startswith("|"):
            break
        cells = [c.strip().replace("**", "") for c in line.strip("|").split("|")]
        rows.append(dict(zip(columns, map(num, cells), strict=True)))
    return rows


def attack_strength() -> list[dict]:
    return progress_table("09_dev_attack_strength", "| Sybils × images |", [
        "Sybils x Images per Sybil", "Total Clients", "Sybil Share of Training Samples", "Final Test Accuracy",
        "Attack Success Rate - Mean (rounds 11-20)", "Attack Success Rate - Min to Max (rounds 11-20)"])


def own_shard() -> list[dict]:
    return progress_table("10_dev_own_shard_attack", "| Split | Sybils |", [
        "Data Split", "Number of Sybils", "Source-Class Samples Held by Sybils (share)", "Final Test Accuracy",
        "Final Attack Success Rate", "Attack Success Rate over Rounds 1-20"])


def raw_runs() -> dict[str, tuple[str, list[dict]]]:
    """Per-seed, per-round and shadow tables from results/suite/; empty if the raw runs are absent."""
    runs, rounds, detection, similarity = [], [], [], []
    for path in sorted(SUITE.glob("*/*/meta.json")):
        meta = json.loads(path.read_text(encoding="utf-8"))
        if "summary" not in meta:
            continue
        s, cfg = meta["summary"], meta["config"]
        ident = {"Experiment Group": path.parents[1].name, "Run Name": path.parent.name, "Seed": cfg["seed"]}
        runs.append({
            **ident, "Attack": cfg["attack"]["type"], "Dirichlet Alpha": cfg["data"]["dirichlet_alpha"],
            "Aggregator": cfg["defence"]["aggregator"], "Detector": cfg["defence"]["detector"],
            "Distance Threshold (tau)": cfg["defence"]["distance_threshold"],
            "Evasion Type": cfg["attack"]["evasion"], "Evasion Budget": cfg["attack"]["evasion_budget"],
            ACC: s["last_half_mean_test_acc"], ASR: s["last_half_mean_asr"],
            "Final Test Accuracy": s["final_test_acc"], "Final Attack Success Rate": s["final_asr"],
            "True Positives": s["detection_totals"]["tp"], "False Positives": s["detection_totals"]["fp"],
            "False Negatives": s["detection_totals"]["fn"], "True Negatives": s["detection_totals"]["tn"],
            "Skipped Rounds": s["skipped_rounds"],
        })
        for name, rows in (("rounds.csv", rounds), ("shadow_detection.csv", detection),
                           ("shadow_similarity.csv", similarity)):
            if (path.parent / name).exists():
                rows += [{**ident, **{RAW_NAMES[c]: num(v) for c, v in r.items()}} for r in read(path.parent / name)]
    tables = {
        "11_per_seed_run_summary": ("One row per run (seed).", runs),
        "12_per_round_results": ("One row per run and round; round 0 is the untrained model.", rounds),
        "13_shadow_detection_per_round": ("Detection counts per round, detector, k and threshold.", detection),
        "14_shadow_similarity_per_round": ("Cosine similarity distortion per round and k (k = 0: full).", similarity),
    }
    return {name: t for name, t in tables.items() if t[1]}


RAW_NAMES = {
    "round": "Round", "test_acc": "Test Accuracy", "asr": "Attack Success Rate", "mean_train_loss": "Mean Training Loss",
    "clients_total": "Total Clients", "clients_aggregated": "Clients Aggregated",
    "rejected_non_finite": "Rejected Non-Finite Updates", "flagged": "Clients Flagged", "tp": "True Positives",
    "fp": "False Positives", "fn": "False Negatives", "tn": "True Negatives", "skipped": "Round Skipped (1 = yes)",
    "evasion_rel_norm": "Evasion Perturbation Relative Norm", "t_matrix": "Matrix Generation Time (s)",
    "t_detect_projection": "Projection Time (s)", "t_detect_similarity": "Similarity Time (s)",
    "t_detect_clustering": "Clustering Time (s)", "round_seconds": "Round Time (s)", "method": "Detector",
    "k": "Projection Dimension k", "tau": "Distance Threshold (tau)", "mean_abs_err": "Mean Absolute Cosine Error",
    "p95_abs_err": "95th Percentile Absolute Cosine Error", "max_abs_err": "Maximum Absolute Cosine Error",
    "cos_sybil_sybil": "Mean Cosine Similarity: Sybil-Sybil",
    "cos_honest_honest": "Mean Cosine Similarity: Honest-Honest",
    "cos_sybil_honest": "Mean Cosine Similarity: Sybil-Honest",
}


def tables() -> dict[str, tuple[str, list[dict]]]:
    return {
        "01_defence_comparison": (
            "E2, main result: accuracy, attack success and detection for each defence. Held-out seeds 1-3.", defences()),
        "02_evasion_attack": (
            "E6: Sybils perturb their updates to evade the projected detector (k=64). Seeds 1-2. Budget 0 is the same "
            "reference run for all three attackers.", evasion()),
        "03_cosine_distortion_vs_k": (
            "E1: error of projected against full cosine similarity. Seeds 1-3, attacked and unattacked FedAvg runs.", distortion()),
        "04_detection_vs_k": (
            "Detection quality against projection dimension, scored on undefended runs. Held-out seeds 1-3.", detection_vs_k()),
        "05_label_skew": ("E3: effect of client data heterogeneity on false positives. Seeds 1-2.", label_skew()),
        "06_runtime_and_storage": (
            "E5: synthetic benchmark, one CPU, 4 threads, median of 5 repeats.", runtime()),
        "07_tuned_thresholds": ("Detector thresholds and their validation scores. Tuned on seed 0 only.", thresholds()),
        "08_experiment_configuration": (
            "Base settings. Each experiment overrides the seed and, where relevant, the defence, alpha or evasion settings.",
            configuration()),
        "09_dev_attack_strength": (
            "Development runs, single seed (42), not held-out: how attack strength was chosen.", attack_strength()),
        "10_dev_own_shard_attack": (
            "Development runs, single seed (42), not held-out: early attack in which Sybils use their own data.", own_shard()),
        **raw_runs(),
    }


NOTES = [
    "Mean and Std Dev are taken across seeds (sample standard deviation).",
    "Accuracy and attack success rate: each run is averaged over rounds 11-20 first.",
    "Detection scores: counts are summed over all 20 rounds of a run before computing F1, recall and false positive rate.",
    "Attack success rate: share of test images of digit 7 that the model classifies as 1.",
    "All rates and scores are fractions from 0 to 1, not percentages.",
    f"'{NA}': the quantity is undefined or was not measured for that row.",
]


def write_sheet(ws, rows: list[dict]) -> None:
    cols = list(rows[0])
    ws.append(cols)
    for r in rows:
        ws.append([r[c] for c in cols])
    for i, c in enumerate(cols, 1):
        cell = ws.cell(1, i)
        cell.font, cell.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        longest = max(len(str(r[c])) if not isinstance(r[c], float) else 8 for r in rows[:200])
        ws.column_dimensions[get_column_letter(i)].width = min(48, max(15, longest + 2))
        places = 3 if "(ms)" in c else 2 if "(x)" in c else 4
        for (body,) in ws.iter_rows(min_row=2, min_col=i, max_col=i):
            if isinstance(body.value, float):
                body.number_format = "General" if any(t in c for t in ("Alpha", "tau", "Budget", "Value")) else "0." + "0" * places
    ws.row_dimensions[1].height = 62
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def main() -> None:
    OUT.mkdir(exist_ok=True)
    wb = Workbook()
    about = wb.active
    about.title = "README"
    about.append(["Sheet / CSV file", "Contents"])
    for name, (description, rows) in tables().items():
        with open(OUT / f"{name}.csv", "w", newline="", encoding="utf-8-sig") as fh:  # BOM so Excel reads UTF-8
            w = csv.DictWriter(fh, fieldnames=list(rows[0]), lineterminator="\n")
            w.writeheader()
            w.writerows(rows)
        about.append([name, description])
        write_sheet(wb.create_sheet(name[:31]), rows)
        print(f"{name}: {len(rows)} rows")
    about.append([])
    for note in NOTES:
        about.append(["Note", note])
    about.column_dimensions["A"].width, about.column_dimensions["B"].width = 36, 120
    for cell in about[1]:
        cell.font = Font(bold=True)
    for (cell,) in about.iter_rows(min_col=2, max_col=2):
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(OUT / "all_results.xlsx")
    print(f"wrote {OUT}")


if __name__ == "__main__":
    main()
