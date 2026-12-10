#!/usr/bin/env python
"""Clean AIRWAY-302 crossover trial data and export the cleaned workbook."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


EXPECTED_COLUMNS = [
    "SubjectID",
    "Sequence",
    "Period",
    "Treatment",
    "Age",
    "Sex",
    "Period_start",
    "Period_end",
    "PEF_pre",
    "PEF_post",
    "Rescue_puffs_day",
    "AdverseEvent",
]
OUTPUT_NAMES = {"excel": "Cleaned_Data.xlsx"}
ISSUE_COLUMNS = [
    "SubjectID",
    "Period",
    "Variable",
    "Raw value",
    "Issue type",
    "Action",
    "Justification",
]
DATE_COLUMNS = ["Period_start", "Period_end"]
CATEGORY_COLUMNS = ["Sequence", "Treatment", "Sex", "AdverseEvent"]


def value_text(value: Any) -> str:
    """Render source values consistently for audit logs and reports."""
    if pd.isna(value):
        return "<blank>"
    if isinstance(value, (pd.Timestamp, np.datetime64)):
        return pd.Timestamp(value).strftime("%Y-%m-%d")
    if isinstance(value, np.generic):
        value = value.item()
    return str(value)


def add_issue(
    issues: list[dict[str, Any]],
    subject_id: Any,
    period: Any,
    variable: str,
    raw_value: Any,
    issue_type: str,
    action: str,
    justification: str,
) -> None:
    issues.append(
        {
            "SubjectID": value_text(subject_id) if not pd.isna(subject_id) else "",
            "Period": value_text(period) if not pd.isna(period) else "",
            "Variable": variable,
            "Raw value": value_text(raw_value),
            "Issue type": issue_type,
            "Action": action,
            "Justification": justification,
        }
    )


def normalize_category(variable: str, value: Any) -> Any:
    if pd.isna(value):
        return np.nan
    text = str(value).strip()
    lowered = text.lower()
    if variable == "Sequence":
        compact = text.upper().replace("-", "").replace(" ", "")
        return compact if compact in {"AB", "BA"} else text
    if variable == "Treatment":
        mapping = {"bronchavel": "Bronchavel", "placebo": "Placebo"}
        return mapping.get(lowered, text)
    if variable == "Sex":
        mapping = {"m": "M", "f": "F"}
        return mapping.get(lowered, text)
    if variable == "AdverseEvent":
        mapping = {"yes": "Yes", "no": "No"}
        return mapping.get(lowered, text)
    return text


def expected_treatment(sequence: Any, period: Any) -> Any:
    if sequence not in {"AB", "BA"} or period not in {1, 2}:
        return np.nan
    schedule = {
        "AB": {1: "Bronchavel", 2: "Placebo"},
        "BA": {1: "Placebo", 2: "Bronchavel"},
    }
    return schedule[sequence][int(period)]


def make_missing_summary(data: pd.DataFrame) -> pd.DataFrame:
    rows = []
    denominator = len(data)
    for column in EXPECTED_COLUMNS:
        missing = int(data[column].isna().sum())
        rows.append(
            {
                "Variable": column,
                "Missing count": missing,
                "Missing percentage": 100.0 * missing / denominator
                if denominator
                else np.nan,
            }
        )
    return pd.DataFrame(rows)


def clean_data(raw: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, dict[str, Any]]:
    if list(raw.columns) != EXPECTED_COLUMNS:
        raise ValueError(
            "The raw worksheet columns do not match the assignment data dictionary. "
            f"Expected {EXPECTED_COLUMNS}; received {list(raw.columns)}."
        )

    issues: list[dict[str, Any]] = []
    working = raw.copy(deep=True)
    working["_source_excel_row"] = np.arange(2, len(working) + 2)

    duplicate_mask = working.duplicated(subset=EXPECTED_COLUMNS, keep="first")
    for _, duplicate in working.loc[duplicate_mask].iterrows():
        original_match = working.loc[
            ~duplicate_mask
            & (working["SubjectID"] == duplicate["SubjectID"])
            & (working["Period"] == duplicate["Period"])
        ]
        matching_excel_row = (
            int(original_match.iloc[0]["_source_excel_row"])
            if not original_match.empty
            else "not identified"
        )
        raw_record = {
            column: value_text(duplicate[column]) for column in EXPECTED_COLUMNS
        }
        add_issue(
            issues,
            duplicate["SubjectID"],
            duplicate["Period"],
            "Entire record",
            json.dumps(raw_record, ensure_ascii=True),
            "Exact duplicate record",
            f"Removed duplicate worksheet row {int(duplicate['_source_excel_row'])}; "
            f"retained matching row {matching_excel_row}.",
            "The assignment requires removing exact duplicate records only; the "
            "original workbook and Raw_Data_Copy remain unchanged.",
        )

    clean = (
        working.loc[~duplicate_mask]
        .drop(columns=["_source_excel_row"])
        .reset_index(drop=True)
    )

    # Log original blank cells before later validation converts impossible values.
    for _, row in clean.iterrows():
        for column in EXPECTED_COLUMNS:
            if pd.isna(row[column]):
                add_issue(
                    issues,
                    row["SubjectID"],
                    row["Period"],
                    column,
                    np.nan,
                    "Missing value",
                    "Retained as missing; no imputation performed.",
                    "The assignment defines blank cells as unrecorded and prohibits "
                    "fabricating or imputing values.",
                )

    # Standardize only unambiguous case/spacing/sequence-code variations.
    for column in CATEGORY_COLUMNS:
        for index, value in clean[column].items():
            standardized = normalize_category(column, value)
            if not pd.isna(value) and standardized != value:
                add_issue(
                    issues,
                    clean.at[index, "SubjectID"],
                    clean.at[index, "Period"],
                    column,
                    value,
                    "Non-standard categorical code",
                    f"Standardized to {value_text(standardized)}.",
                    "The assignment requires consistent Sex, Sequence, Treatment, "
                    "and AdverseEvent categories; meaning is unchanged.",
                )
                clean.at[index, column] = standardized

    for column in DATE_COLUMNS:
        source = clean[column].copy()
        converted = pd.to_datetime(clean[column], errors="coerce")
        for index in clean.index[source.notna() & converted.isna()]:
            add_issue(
                issues,
                clean.at[index, "SubjectID"],
                clean.at[index, "Period"],
                column,
                source.at[index],
                "Invalid date",
                "Set to missing because it cannot be parsed as a valid date.",
                "A date must be valid and internally consistent; no reliable "
                "replacement is available.",
            )
        clean[column] = converted

    for column in ["Period", "Age", "PEF_pre", "PEF_post", "Rescue_puffs_day"]:
        source = clean[column].copy()
        converted = pd.to_numeric(clean[column], errors="coerce")
        for index in clean.index[source.notna() & converted.isna()]:
            add_issue(
                issues,
                clean.at[index, "SubjectID"],
                clean.at[index, "Period"],
                column,
                source.at[index],
                "Invalid numeric value",
                "Set to missing because it cannot be parsed as a number.",
                "The data dictionary requires a numeric value; no reliable "
                "replacement is available.",
            )
        clean[column] = converted

    valid_subject_ids = {f"A302-{number:02d}" for number in range(1, 25)}
    for index, value in clean["SubjectID"].items():
        if pd.notna(value) and value not in valid_subject_ids:
            add_issue(
                issues,
                value,
                clean.at[index, "Period"],
                "SubjectID",
                value,
                "Invalid participant identifier",
                "Set to missing because the correct participant cannot be identified.",
                "The data dictionary permits A302-01 through A302-24; no safe "
                "identifier correction is available.",
            )
            clean.at[index, "SubjectID"] = np.nan
    for index, value in clean["Period"].items():
        if pd.notna(value) and (value not in {1, 2} or not float(value).is_integer()):
            add_issue(
                issues,
                clean.at[index, "SubjectID"],
                value,
                "Period",
                value,
                "Invalid treatment period",
                "Set to missing because the correct period cannot be determined.",
                "The data dictionary permits only Period 1 or Period 2.",
            )
            clean.at[index, "Period"] = np.nan

    # Resolve age discrepancies from the screening value in Period 1.
    for subject_id, group in clean.groupby("SubjectID", dropna=True):
        p1 = group.loc[group["Period"] == 1]
        if len(p1) != 1:
            continue
        screening_age = p1.iloc[0]["Age"]
        for index in group.index:
            age = clean.at[index, "Age"]
            if pd.notna(age) and not 18 <= age <= 65:
                if pd.notna(screening_age) and 18 <= screening_age <= 65:
                    issue = (
                        "Age outside 18-65 and inconsistent across periods"
                        if age != screening_age
                        else "Age outside 18-65"
                    )
                    add_issue(
                        issues,
                        subject_id,
                        clean.at[index, "Period"],
                        "Age",
                        age,
                        issue,
                        f"Corrected to Period 1 screening value "
                        f"{value_text(screening_age)}.",
                        "Age must be 18-65 and the assignment explicitly says to use "
                        "the Period 1 screening value when period values disagree.",
                    )
                    clean.at[index, "Age"] = screening_age
            elif pd.notna(screening_age) and pd.notna(age) and age != screening_age:
                add_issue(
                    issues,
                    subject_id,
                    clean.at[index, "Period"],
                    "Age",
                    age,
                    "Age inconsistent across periods",
                    f"Corrected to Period 1 screening value "
                    f"{value_text(screening_age)}.",
                    "Age is a screening characteristic and must match across periods; "
                    "the assignment specifies Period 1 as the source of truth.",
                )
                clean.at[index, "Age"] = screening_age

    for index, age in clean["Age"].items():
        if pd.notna(age) and not 18 <= age <= 65:
            add_issue(
                issues,
                clean.at[index, "SubjectID"],
                clean.at[index, "Period"],
                "Age",
                age,
                "Invalid age outside 18-65",
                "Set to missing because it is outside the permitted range and "
                "cannot be corrected from Period 1.",
                "The data dictionary permits ages 18-65; no reliable replacement "
                "is available.",
            )
            clean.at[index, "Age"] = np.nan

    # Resolve sex discrepancies from the screening value in Period 1.
    for subject_id, group in clean.groupby("SubjectID", dropna=True):
        p1 = group.loc[group["Period"] == 1]
        if len(p1) != 1:
            continue
        screening_sex = p1.iloc[0]["Sex"]
        if pd.isna(screening_sex):
            continue
        for index in group.index:
            sex = clean.at[index, "Sex"]
            if pd.notna(sex) and sex != screening_sex:
                add_issue(
                    issues,
                    subject_id,
                    clean.at[index, "Period"],
                    "Sex",
                    sex,
                    "Sex inconsistent across periods",
                    f"Corrected to Period 1 screening value {screening_sex}.",
                    "Sex is a screening characteristic and must match across periods; "
                    "the assignment specifies Period 1 as the source of truth.",
                )
                clean.at[index, "Sex"] = screening_sex

    # Check and resolve reversed dates only where swapping them gives exactly 28 days.
    for index, row in clean.iterrows():
        start, end = row["Period_start"], row["Period_end"]
        if pd.notna(start) and pd.notna(end) and start > end:
            swapped_duration = int((start - end).days)
            if swapped_duration == 28:
                add_issue(
                    issues,
                    row["SubjectID"],
                    row["Period"],
                    "Period_start",
                    start,
                    "Swapped period dates",
                    f"Swapped with Period_end; corrected start is {end:%Y-%m-%d}.",
                    "The raw order is impossible, and swapping the two recorded dates "
                    "produces the protocol's 28 elapsed days exactly.",
                )
                add_issue(
                    issues,
                    row["SubjectID"],
                    row["Period"],
                    "Period_end",
                    end,
                    "Swapped period dates",
                    f"Swapped with Period_start; corrected end is {start:%Y-%m-%d}.",
                    "The raw order is impossible, and swapping the two recorded dates "
                    "produces the protocol's 28 elapsed days exactly.",
                )
                clean.at[index, "Period_start"] = end
                clean.at[index, "Period_end"] = start
            else:
                add_issue(
                    issues,
                    row["SubjectID"],
                    row["Period"],
                    "Period_start/Period_end",
                    f"{start:%Y-%m-%d} / {end:%Y-%m-%d}",
                    "Date order impossible; correction ambiguous",
                    "Set both dates to missing.",
                    "The dates are reversed, but swapping them does not establish a "
                    "valid 28-day period; no replacement can be justified.",
                )
                clean.at[index, "Period_start"] = pd.NaT
                clean.at[index, "Period_end"] = pd.NaT

    # Validate row-level values and correct only an unambiguous trailing-zero error.
    for column in ["PEF_pre", "PEF_post"]:
        for index, value in clean[column].items():
            if pd.isna(value) or 150 <= value <= 700:
                continue
            corrected = np.nan
            if value > 700 and float(value).is_integer():
                integer_value = str(int(value))
                if integer_value.endswith("0"):
                    candidate = float(integer_value[:-1])
                    if 150 <= candidate <= 700:
                        corrected = candidate
            if pd.notna(corrected):
                add_issue(
                    issues,
                    clean.at[index, "SubjectID"],
                    clean.at[index, "Period"],
                    column,
                    value,
                    "PEF outside approximate 150-700 L/min range; extra trailing zero",
                    f"Corrected from {value_text(value)} to {value_text(corrected)} "
                    "L/min.",
                    "Removing the extra trailing zero yields a value in the stated "
                    "PEF range and is the unambiguous extra-digit correction allowed "
                    "by the assignment.",
                )
                clean.at[index, column] = corrected
            else:
                add_issue(
                    issues,
                    clean.at[index, "SubjectID"],
                    clean.at[index, "Period"],
                    column,
                    value,
                    "Impossible PEF value",
                    "Set to missing; no value was imputed.",
                    "The value is outside the approximate 150-700 L/min range and "
                    "cannot be corrected reliably.",
                )
                clean.at[index, column] = np.nan

    for index, value in clean["Rescue_puffs_day"].items():
        if pd.notna(value) and value < 0:
            add_issue(
                issues,
                clean.at[index, "SubjectID"],
                clean.at[index, "Period"],
                "Rescue_puffs_day",
                value,
                "Impossible negative rescue use",
                "Set to missing; no value was imputed.",
                "Rescue use is defined as 0 or more puffs/day; a negative count is "
                "impossible and its intended value is unknown.",
            )
            clean.at[index, "Rescue_puffs_day"] = np.nan

    # Invalid categorical values are not silently coerced to plausible categories.
    valid_values = {
        "Sequence": {"AB", "BA"},
        "Treatment": {"Bronchavel", "Placebo"},
        "Sex": {"M", "F"},
        "AdverseEvent": {"Yes", "No"},
    }
    for column, valid in valid_values.items():
        for index, value in clean[column].items():
            if pd.notna(value) and value not in valid:
                add_issue(
                    issues,
                    clean.at[index, "SubjectID"],
                    clean.at[index, "Period"],
                    column,
                    value,
                    "Invalid categorical value",
                    "Set to missing because the valid category cannot be determined.",
                    f"The data dictionary permits only {', '.join(sorted(valid))}; "
                    "no reliable correction is available.",
                )
                clean.at[index, column] = np.nan

    # Use randomized sequence as the source of truth for treatment allocation.
    for index, row in clean.iterrows():
        expected = expected_treatment(row["Sequence"], row["Period"])
        if pd.notna(expected) and pd.notna(row["Treatment"]) and row["Treatment"] != expected:
            add_issue(
                issues,
                row["SubjectID"],
                row["Period"],
                "Treatment",
                row["Treatment"],
                "Treatment disagrees with randomized sequence",
                f"Corrected to {expected}.",
                "The assignment states that the randomized AB/BA sequence is the "
                "source of truth for treatment in each period.",
            )
            clean.at[index, "Treatment"] = expected

    # Period-level duration is the elapsed date difference, as used in the protocol.
    clean["Period_duration_days"] = (
        clean["Period_end"] - clean["Period_start"]
    ).dt.days
    for index, row in clean.iterrows():
        duration = row["Period_duration_days"]
        if pd.notna(duration) and duration != 28:
            add_issue(
                issues,
                row["SubjectID"],
                row["Period"],
                "Period_start/Period_end",
                f"{value_text(row['Period_start'])} / {value_text(row['Period_end'])} "
                f"({int(duration)} elapsed days)",
                "Period duration is not 28 days",
                "Set both dates to missing because the incorrect date cannot be "
                "identified reliably.",
                "The assignment specifies 28-day treatment periods and requires "
                "uncorrectable date errors to be set to missing.",
            )
            clean.at[index, "Period_start"] = pd.NaT
            clean.at[index, "Period_end"] = pd.NaT
            clean.at[index, "Period_duration_days"] = np.nan

    participant_stats: dict[str, Any] = {}
    clean["Washout_days"] = np.nan
    clean["Within_participant_eligible"] = False
    participant_ids = sorted(clean["SubjectID"].dropna().unique())
    washout_by_id: dict[str, float] = {}
    for subject_id, group in clean.groupby("SubjectID", dropna=True):
        p1 = group.loc[group["Period"] == 1]
        p2 = group.loc[group["Period"] == 2]
        if len(p1) == 1 and len(p2) == 1:
            p1_end = p1.iloc[0]["Period_end"]
            p2_start = p2.iloc[0]["Period_start"]
            if pd.notna(p1_end) and pd.notna(p2_start):
                washout = int((p2_start - p1_end).days)
                washout_by_id[subject_id] = washout
                clean.loc[group.index, "Washout_days"] = washout
                if washout < 10:
                    add_issue(
                        issues,
                        subject_id,
                        "",
                        "Washout_days",
                        f"{washout} elapsed days",
                        "Washout below 10-day protocol minimum",
                        "Retained both valid period records; excluded from "
                        "within-participant summaries only.",
                        "The assignment explicitly excludes washout under 10 days "
                        "from within-participant summaries, not from period-level data.",
                    )

    per_period_rows = clean.loc[clean["PEF_post"].notna()]
    per_period_ids = set(per_period_rows["SubjectID"].dropna())
    paired_candidates: set[str] = set()
    complete_outcome_ids: set[str] = set()
    for subject_id, group in clean.groupby("SubjectID", dropna=True):
        if len(group) != 2 or set(group["Period"].dropna()) != {1, 2}:
            continue
        valid_treatments = set(group.loc[group["PEF_post"].notna(), "Treatment"])
        if {"Bronchavel", "Placebo"}.issubset(valid_treatments):
            complete_outcome_ids.add(subject_id)
            if washout_by_id.get(subject_id, np.inf) >= 10:
                paired_candidates.add(subject_id)
    clean.loc[clean["SubjectID"].isin(paired_candidates), "Within_participant_eligible"] = True

    washout_excluded = {
        subject_id
        for subject_id, washout in washout_by_id.items()
        if washout < 10
    }
    missing_excluded = set(participant_ids) - complete_outcome_ids
    both_excluded = washout_excluded & missing_excluded
    unique_excluded = washout_excluded | missing_excluded

    raw_unique_subjects = int(raw["SubjectID"].nunique(dropna=True))
    duplicate_surplus = int(duplicate_mask.sum())
    issue_log = pd.DataFrame(issues, columns=ISSUE_COLUMNS)

    participant_stats.update(
        {
            "participant_ids": participant_ids,
            "per_period_ids": sorted(per_period_ids),
            "valid_pef_post_records": int(per_period_rows.shape[0]),
            "paired_ids": sorted(paired_candidates),
            "washout_excluded_ids": sorted(washout_excluded),
            "missing_excluded_ids": sorted(missing_excluded),
            "both_excluded_ids": sorted(both_excluded),
            "unique_excluded_ids": sorted(unique_excluded),
            "washout_by_id": washout_by_id,
            "raw_unique_subjects": raw_unique_subjects,
            "duplicate_surplus": duplicate_surplus,
            "raw_rows": int(len(raw)),
            "clean_rows": int(len(clean)),
            "raw_duplicate_rows": int(duplicate_mask.sum()),
            "sequence_counts": clean.groupby("Sequence")["SubjectID"].nunique().to_dict(),
            "treatment_record_counts": clean["Treatment"].value_counts(dropna=False).to_dict(),
            "pef_post_treatment_counts": clean.groupby("Treatment")["PEF_post"]
            .count()
            .to_dict(),
            "clean_missing_summary": make_missing_summary(clean),
            "raw_record_counts": raw.groupby("SubjectID").size().to_dict(),
            "clean_record_counts": clean.groupby("SubjectID").size().to_dict(),
        }
    )
    return clean, issue_log, participant_stats


def make_eligibility_table(stats: dict[str, Any]) -> pd.DataFrame:
    rows = [
        ("Total randomized participants", len(stats["participant_ids"]), ""),
        (
            "Participants eligible for per-period summaries",
            len(stats["per_period_ids"]),
            "Each has at least one valid PEF_post period record.",
        ),
        (
            "Valid period-level PEF_post observations",
            stats["valid_pef_post_records"],
            "Observations, not participants.",
        ),
        (
            "Participants eligible for within-participant summaries",
            len(stats["paired_ids"]),
            "Both treatments have valid PEF_post and washout is at least 10 days.",
        ),
        (
            "Excluded due to short washout",
            len(stats["washout_excluded_ids"]),
            ", ".join(stats["washout_excluded_ids"]) or "None",
        ),
        (
            "Excluded due to missing period/outcome data",
            len(stats["missing_excluded_ids"]),
            ", ".join(stats["missing_excluded_ids"]) or "None",
        ),
        (
            "Excluded for both reasons (overlap)",
            len(stats["both_excluded_ids"]),
            ", ".join(stats["both_excluded_ids"]) or "None",
        ),
        (
            "Unique participants excluded from within-participant summaries",
            len(stats["unique_excluded_ids"]),
            ", ".join(stats["unique_excluded_ids"]) or "None",
        ),
    ]
    return pd.DataFrame(rows, columns=["Eligibility measure", "Participants / records", "Details"])


def make_validation_report(
    raw: pd.DataFrame,
    clean: pd.DataFrame,
    stats: dict[str, Any],
) -> pd.DataFrame:
    counts = stats["clean_record_counts"]
    two_each = bool(counts) and all(count == 2 for count in counts.values())
    treatment_match = all(
        expected_treatment(row.Sequence, row.Period) == row.Treatment
        for row in clean.itertuples(index=False)
        if pd.notna(row.Sequence) and pd.notna(row.Period) and pd.notna(row.Treatment)
    )
    ages_consistent = all(
        group["Age"].dropna().nunique() <= 1
        for _, group in clean.groupby("SubjectID", dropna=True)
    )
    sex_consistent = all(
        group["Sex"].dropna().nunique() <= 1
        for _, group in clean.groupby("SubjectID", dropna=True)
    )
    duration_values = clean["Period_duration_days"].dropna()
    duration_ok = bool((duration_values == 28).all())
    washouts = pd.Series(stats["washout_by_id"], dtype="float64")
    rows = [
        ("Raw rows", len(raw), "Assignment reference: 49", len(raw) == 49),
        ("Raw columns", len(raw.columns), "Assignment reference: 12", len(raw.columns) == 12),
        (
            "Raw unique participants",
            stats["raw_unique_subjects"],
            "Assignment reference: 24",
            stats["raw_unique_subjects"] == 24,
        ),
        (
            "Sequence allocation counts",
            ", ".join(
                f"{sequence}: {count}"
                for sequence, count in sorted(stats["sequence_counts"].items())
            ),
            "Assignment reference: 12 AB and 12 BA",
            stats["sequence_counts"] == {"AB": 12, "BA": 12},
        ),
        (
            "Exact duplicate surplus",
            stats["duplicate_surplus"],
            "Assignment reference: one expected",
            stats["duplicate_surplus"] == 1,
        ),
        ("Rows after exact deduplication", len(clean), "Raw rows less duplicate surplus", True),
        ("Participants after cleaning", clean["SubjectID"].nunique(), "Verified from cleaned data", True),
        (
            "Exactly two records per participant",
            "Yes" if two_each else "No",
            "One row for each period after deduplication",
            two_each,
        ),
        (
            "Treatment matches sequence and period",
            "Yes" if treatment_match else "No",
            "AB: Bronchavel/Placebo; BA: Placebo/Bronchavel",
            treatment_match,
        ),
        ("Age consistent across periods", "Yes" if ages_consistent else "No", "Period 1 is source of truth", ages_consistent),
        ("Sex consistent across periods", "Yes" if sex_consistent else "No", "Period 1 is source of truth", sex_consistent),
        ("All recorded period durations are 28 elapsed days", "Yes" if duration_ok else "No", "Date difference convention", duration_ok),
        (
            "Washout range (elapsed days)",
            f"{int(washouts.min())}-{int(washouts.max())}" if len(washouts) else "Unavailable",
            "Minimum acceptable: 10 days",
            bool((washouts >= 10).all()),
        ),
        (
            "Participants with washout under 10 days",
            len(stats["washout_excluded_ids"]),
            ", ".join(stats["washout_excluded_ids"]) or "None",
            len(stats["washout_excluded_ids"]) == 0,
        ),
        ("Missing PEF_pre after cleaning", int(clean["PEF_pre"].isna().sum()), "Reported; no imputation", True),
        ("Missing PEF_post after cleaning", int(clean["PEF_post"].isna().sum()), "Reported; no imputation", True),
        ("Missing rescue use after cleaning", int(clean["Rescue_puffs_day"].isna().sum()), "Reported; no imputation", True),
        ("PEF_pre values within 150-700 L/min", "Yes" if clean["PEF_pre"].dropna().between(150, 700).all() else "No", "Approximate range in data dictionary", clean["PEF_pre"].dropna().between(150, 700).all()),
        ("PEF_post values within 150-700 L/min", "Yes" if clean["PEF_post"].dropna().between(150, 700).all() else "No", "Approximate range in data dictionary", clean["PEF_post"].dropna().between(150, 700).all()),
        ("Rescue values nonnegative", "Yes" if clean["Rescue_puffs_day"].dropna().ge(0).all() else "No", "Data dictionary: 0 or more", clean["Rescue_puffs_day"].dropna().ge(0).all()),
    ]
    return pd.DataFrame(rows, columns=["Check", "Observed result", "Expected / rule", "Passed"])


def style_excel(path: Path) -> None:
    from openpyxl import load_workbook

    workbook = load_workbook(path)
    header_fill = PatternFill("solid", fgColor="17365D")
    header_font = Font(name="Arial", bold=True, color="FFFFFF")
    thin_gray = Side(style="thin", color="D9E2F3")
    for worksheet in workbook.worksheets:
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions
        worksheet.row_dimensions[1].height = 30
        for cell in worksheet[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        for column_cells in worksheet.columns:
            letter = get_column_letter(column_cells[0].column)
            values = ["" if cell.value is None else str(cell.value) for cell in column_cells]
            width = min(max(max((len(v) for v in values), default=8) + 2, 12), 42)
            worksheet.column_dimensions[letter].width = width
        for row in worksheet.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                cell.border = Border(bottom=thin_gray)
        headers = {cell.value: cell.column for cell in worksheet[1]}
        for column in DATE_COLUMNS:
            if column in headers:
                for row_index in range(2, worksheet.max_row + 1):
                    worksheet.cell(row_index, headers[column]).number_format = "yyyy-mm-dd"
        for column in ["PEF_pre", "PEF_post", "Rescue_puffs_day"]:
            if column in headers:
                for row_index in range(2, worksheet.max_row + 1):
                    worksheet.cell(row_index, headers[column]).number_format = "0.0"
        if "Missing percentage" in headers:
            for row_index in range(2, worksheet.max_row + 1):
                worksheet.cell(row_index, headers["Missing percentage"]).number_format = '0.0"%"'
        if "Passed" in headers:
            passed_col = headers["Passed"]
            for row_index in range(2, worksheet.max_row + 1):
                cell = worksheet.cell(row_index, passed_col)
                if cell.value is True:
                    cell.fill = PatternFill("solid", fgColor="E2F0D9")
                elif cell.value is False:
                    cell.fill = PatternFill("solid", fgColor="FCE4D6")
        if worksheet.title == "Data_Issue_Log":
            worksheet.freeze_panes = "A2"
            for row_index in range(2, worksheet.max_row + 1):
                worksheet.row_dimensions[row_index].height = 45
    workbook.save(path)


def write_excel(
    output_path: Path,
    raw: pd.DataFrame,
    clean: pd.DataFrame,
    missing: pd.DataFrame,
    issue_log: pd.DataFrame,
    eligibility: pd.DataFrame,
    validation: pd.DataFrame,
) -> None:
    with pd.ExcelWriter(output_path, engine="openpyxl", date_format="yyyy-mm-dd") as writer:
        raw.to_excel(writer, sheet_name="Raw_Data_Copy", index=False)
        clean.to_excel(writer, sheet_name="Cleaned_Data", index=False)
        missing.to_excel(writer, sheet_name="Missing_Data_Summary", index=False)
        issue_log.to_excel(writer, sheet_name="Data_Issue_Log", index=False)
        eligibility.to_excel(writer, sheet_name="Participant_Eligibility", index=False)
        validation.to_excel(writer, sheet_name="Validation_Report", index=False)
    style_excel(output_path)


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Clean AIRWAY-302 raw data and export the supporting workbook."
    )
    default_dir = Path(__file__).resolve().parent
    parser.add_argument(
        "--input",
        type=Path,
        default=default_dir / "AIRWAY-302 Raw EDC Export.xlsx",
        help="Path to the untouched source workbook.",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=default_dir,
        help="Directory for the cleaned workbook.",
    )
    args = parser.parse_args()
    if not args.input.is_file():
        raise FileNotFoundError(f"Input workbook not found: {args.input}")
    args.output_dir.mkdir(parents=True, exist_ok=True)

    raw = pd.read_excel(args.input, sheet_name="Raw patient data")
    if list(raw.columns) != EXPECTED_COLUMNS:
        raise ValueError(
            "The 'Raw patient data' sheet does not have the expected 12 columns."
        )
    raw_untouched = raw.copy(deep=True)
    clean, issue_log, stats = clean_data(raw)
    missing = make_missing_summary(clean)
    eligibility = make_eligibility_table(stats)
    validation = make_validation_report(raw, clean, stats)

    assert not clean.duplicated(subset=EXPECTED_COLUMNS).any()
    assert len(raw_untouched) == len(raw)
    assert all(
        expected_treatment(row.Sequence, row.Period) == row.Treatment
        for row in clean.itertuples(index=False)
        if pd.notna(row.Sequence) and pd.notna(row.Period) and pd.notna(row.Treatment)
    )

    excel_path = args.output_dir / OUTPUT_NAMES["excel"]
    write_excel(
        excel_path,
        raw_untouched,
        clean,
        missing,
        issue_log,
        eligibility,
        validation,
    )
    print(f"Raw rows: {len(raw)}")
    print(f"Raw unique participants: {stats['raw_unique_subjects']}")
    print(f"Exact duplicate rows removed: {stats['duplicate_surplus']}")
    print(f"Clean rows: {len(clean)}")
    print(f"Missing values by variable: {dict(zip(missing['Variable'], missing['Missing count']))}")
    print(f"Participants eligible for per-period summaries: {len(stats['per_period_ids'])}")
    print(f"Valid PEF_post period observations: {stats['valid_pef_post_records']}")
    print(f"Participants eligible for within-participant summaries: {len(stats['paired_ids'])}")
    print(f"Short washout participants: {stats['washout_excluded_ids']}")
    print(f"Participants with missing PEF_post: {sorted(set(clean.loc[clean['PEF_post'].isna(), 'SubjectID']))}")
    print(f"Created cleaned workbook: {excel_path}")

if __name__ == "__main__":
    main()
