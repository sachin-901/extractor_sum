#!/usr/bin/env python3
"""Batch-extract OAR and Target DVH metrics into one multi-sheet Excel workbook.

Expected parent folder layout (batch mode, default):
    <parent>/
        DX_VX.txt              (OAR metrics; or any *dx*vx*.txt)
        Target.txt             (optional Target/PTV metrics; or any *target*.txt / *ptv*.txt)
        VOI_map.txt            (shared alias mapping for OAR & Target; or any *map*.txt)
        <any_patients_folder>/
            <patient_1>/
                *_rtss.dcm     (RTSTRUCT)
                *_rtdose.dcm   (RTDOSE)
            <patient_2>/
                ...

Output workbook sheets:
    OAR       - one row per patient (Patient_Name, Patient_ID, OAR metrics)
    Target    - one row per patient (Patient_Name, Patient_ID, Target metrics; if Target.txt present)
    Batch_Log - per-folder audit trail (files, statuses, VOI matches, Rx, Body ROI)

Target formulas:
    V95%, V107%  - % of target volume receiving >= 95% / 107% of Rx
    D2%, D98%    - dose (Gy) covering 2% / 98% of target volume
    Paddick CI   - (TV_RI^2) / (TV * V_RI) at reference isodose RI = 0.95 * Rx (uses Body/EXTERNAL ROI)
    ICRU-83 HI   - (D2% - D98%) / D50%
"""

from __future__ import annotations

import argparse
import os
import re
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import numpy as np
import pydicom
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill


DEFAULT_DIR = Path(__file__).resolve().parent
SKIP_DIRS = {"__pycache__", ".git", ".venv", "venv", ".idea", ".vscode"}
NON_DICOM_EXTS = {
    ".txt", ".md", ".csv", ".tsv", ".xlsx", ".xls", ".xlsm",
    ".py", ".pyc", ".json", ".yaml", ".yml", ".xml", ".pdf",
    ".doc", ".docx", ".png", ".jpg", ".jpeg", ".bmp", ".zip", ".7z", ".rar",
}
BODY_NAMES = {"body", "external", "skin", "patient", "outline"}
CI_RI_FRACTION = 0.95


def normalize_name(name: str) -> str:
    """Case-insensitive, underscore-insensitive, and whitespace-insensitive key."""
    return re.sub(r"[\s_]+", "", str(name).strip().lower())


def natural_sort_key(text: str):
    """Sort strings with embedded numbers in natural order (P2 before P10)."""
    return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", str(text))]


def find_config_file(
    parent: Path,
    preferred_names: List[str],
    pattern: str,
    label: str,
    required: bool = True,
) -> Optional[Path]:
    """Locate a config text file inside parent folder flexibly."""
    for name in preferred_names:
        candidate = parent / name
        if candidate.is_file():
            return candidate

    txt_files = sorted(
        (p for p in parent.iterdir() if p.is_file() and p.suffix.lower() in (".txt", "")),
        key=lambda p: natural_sort_key(p.name),
    )
    regex = re.compile(pattern, re.IGNORECASE)
    matches = [p for p in txt_files if regex.search(p.stem)]
    if len(matches) == 1:
        return matches[0]
    if len(matches) > 1:
        raise ValueError(
            f"Multiple candidate {label} files found in {parent}: "
            f"{[m.name for m in matches]}. Specify it explicitly with CLI flag."
        )
    if required:
        raise FileNotFoundError(
            f"Could not find {label} file in {parent}. "
            f"Expected e.g. {preferred_names[0]} or specify explicitly with CLI flag."
        )
    return None


def parse_voi_map(path: Path) -> Tuple[Dict[str, str], Dict[str, List[str]]]:
    """Parse VOI_map.txt into lookup maps (canonical + aliases)."""
    norm_to_canonical: Dict[str, str] = {}
    canonical_aliases: Dict[str, List[str]] = {}

    text = path.read_text(encoding="utf-8-sig")
    for line_no, raw_line in enumerate(text.splitlines(), start=1):
        line = raw_line.strip()
        if not line or line.startswith("#"):
            continue
        if ":" not in line:
            raise ValueError(f"Invalid line {line_no} in {path}: missing ':' -> {raw_line!r}")
        canonical_raw, aliases_raw = line.split(":", 1)
        canonical_norm = normalize_name(canonical_raw)
        if not canonical_norm:
            raise ValueError(f"Invalid line {line_no} in {path}: empty VOI name.")

        group = canonical_aliases.setdefault(canonical_norm, [canonical_norm])
        norm_to_canonical[canonical_norm] = canonical_norm

        for alias in aliases_raw.split(","):
            alias_norm = normalize_name(alias)
            if not alias_norm:
                continue
            if alias_norm not in group:
                group.append(alias_norm)
            norm_to_canonical[alias_norm] = canonical_norm

    return norm_to_canonical, canonical_aliases


def parse_dx_vx(path: Path) -> List[Tuple[str, List[str]]]:
    """Parse DX_VX.txt (OAR) into an ordered list of (voi_name, [metric, ...])."""
    entries: List[Tuple[str, List[str]]] = []
    text = path.read_text(encoding="utf-8-sig")
    for line_no, raw_line in enumerate(text.splitlines(), start=1):
        line = raw_line.strip()
        if not line or line.startswith("#"):
            continue
        if ":" not in line:
            raise ValueError(f"Invalid line {line_no} in {path}: missing ':' -> {raw_line!r}")
        voi_raw, metrics_raw = line.split(":", 1)
        voi_name = voi_raw.strip()
        metrics = [m.strip() for m in metrics_raw.split(",") if m.strip()]
        if not voi_name:
            raise ValueError(f"Invalid line {line_no} in {path}: empty VOI name.")
        if not metrics:
            raise ValueError(f"Invalid line {line_no} in {path}: no metrics listed for {voi_name!r}.")
        entries.append((voi_name, metrics))
    return entries


def parse_target_spec(path: Path) -> List[Tuple[str, Optional[float], List[str]]]:
    """Parse Target.txt into ordered (voi_name, optional_rx_gy, [metric, ...]).

    Supports optional per-target prescription dose in Gy:
        PTV_RTCW=40: V95%, V107%, D2%, D98%, CI, HI
        PTV_RTCW: V95%, V107%, D2%, D98%, CI, HI
    """
    entries: List[Tuple[str, Optional[float], List[str]]] = []
    text = path.read_text(encoding="utf-8-sig")
    for line_no, raw_line in enumerate(text.splitlines(), start=1):
        line = raw_line.strip()
        if not line or line.startswith("#"):
            continue
        if ":" not in line:
            raise ValueError(f"Invalid line {line_no} in {path}: missing ':' -> {raw_line!r}")
        lhs, metrics_raw = line.split(":", 1)
        lhs = lhs.strip()
        rx_gy: Optional[float] = None
        if "=" in lhs:
            voi_part, rx_part = lhs.rsplit("=", 1)
            voi_name = voi_part.strip()
            rx_clean = re.sub(r"\s*gy\s*$", "", rx_part.strip(), flags=re.IGNORECASE)
            try:
                rx_gy = float(rx_clean)
            except ValueError:
                raise ValueError(f"Invalid Rx dose on line {line_no} in {path}: {rx_part!r}")
            if rx_gy <= 0:
                raise ValueError(f"Rx dose must be > 0 on line {line_no} in {path}: {rx_gy}")
        else:
            voi_name = lhs

        metrics = [m.strip() for m in metrics_raw.split(",") if m.strip()]
        if not voi_name:
            raise ValueError(f"Invalid line {line_no} in {path}: empty target VOI name.")
        if not metrics:
            raise ValueError(f"Invalid line {line_no} in {path}: no metrics listed for {voi_name!r}.")
        entries.append((voi_name, rx_gy, metrics))
    return entries


def _inspect_dicom_files_in_dir(
    folder: Path, recursive: bool = True
) -> Tuple[List[Tuple[Path, object]], List[Tuple[Path, object]], List[Tuple[Path, object]]]:
    """Collect RTSTRUCT, RTDOSE, and RTPLAN file paths + headers in a folder."""
    rtss_list: List[Tuple[Path, object]] = []
    rtdose_list: List[Tuple[Path, object]] = []
    rtplan_list: List[Tuple[Path, object]] = []

    if recursive:
        walker = os.walk(folder)
    else:
        walker = [(str(folder), [], [p.name for p in folder.iterdir() if p.is_file()])]

    for root, dirs, filenames in walker:
        dirs[:] = sorted(d for d in dirs if d not in SKIP_DIRS and not d.startswith("."))
        for fname in sorted(filenames):
            fpath = Path(root) / fname
            if fpath.suffix.lower() in NON_DICOM_EXTS or fname.startswith("."):
                continue
            try:
                ds = pydicom.dcmread(str(fpath), stop_before_pixels=True, force=True)
            except Exception:
                continue
            modality = str(getattr(ds, "Modality", "")).upper()
            if modality == "RTSTRUCT":
                rtss_list.append((fpath, ds))
            elif modality == "RTDOSE":
                rtdose_list.append((fpath, ds))
            elif modality == "RTPLAN":
                rtplan_list.append((fpath, ds))

    return rtss_list, rtdose_list, rtplan_list


def _select_best_rtplan(
    rtplan_list: List[Tuple[Path, object]],
    rtdose_ds,
) -> Tuple[Optional[Path], Optional[str]]:
    """Select the best matching RTPLAN for an RTDOSE if present."""
    if not rtplan_list:
        return None, None

    ref_uids = {
        str(getattr(r, "ReferencedSOPInstanceUID", ""))
        for r in getattr(rtdose_ds, "ReferencedRTPlanSequence", [])
    }
    ref_uids.discard("")
    dose_for = str(getattr(rtdose_ds, "FrameOfReferenceUID", ""))

    scored: List[Tuple[Tuple[int, int], Path, object]] = []
    for pp, pds in rtplan_list:
        sop_uid = str(getattr(pds, "SOPInstanceUID", ""))
        plan_for = str(getattr(pds, "FrameOfReferenceUID", ""))
        sop_match = 1 if (sop_uid and sop_uid in ref_uids) else 0
        for_match = 1 if (plan_for and dose_for and plan_for == dose_for) else 0
        scored.append(((sop_match, for_match), pp, pds))

    scored.sort(key=lambda item: item[0], reverse=True)
    best_score, best_path, _ = scored[0]
    notes: List[str] = []
    if len(rtplan_list) > 1:
        notes.append(f"Multiple RTPLAN files found ({len(rtplan_list)}); selected {best_path.name}.")
    if ref_uids and best_score[0] == 0:
        notes.append(f"RTPLAN UID does not match RTDOSE ReferencedRTPlanSequence ({best_path.name}).")
    return best_path, ("; ".join(notes) if notes else None)


def _select_best_pair(
    rtss_list: List[Tuple[Path, object]],
    rtdose_list: List[Tuple[Path, object]],
) -> Tuple[Path, object, Path, object, Optional[str]]:
    """Select the best matching (RTSTRUCT, RTDOSE) pair if multiple exist."""
    if len(rtss_list) == 1 and len(rtdose_list) == 1:
        return rtss_list[0][0], rtss_list[0][1], rtdose_list[0][0], rtdose_list[0][1], None

    def _rtss_for(ds) -> str:
        uid = getattr(ds, "FrameOfReferenceUID", "")
        if uid:
            return str(uid)
        refs = getattr(ds, "ReferencedFrameOfReferenceSequence", [])
        if refs:
            return str(getattr(refs[0], "FrameOfReferenceUID", ""))
        return ""

    scored_pairs: List[Tuple[Tuple[int, int, int], Path, object, Path, object]] = []
    for rp, rds in rtss_list:
        r_uid = _rtss_for(rds)
        for dp, dds in rtdose_list:
            d_uid = str(getattr(dds, "FrameOfReferenceUID", ""))
            uid_match = 1 if (r_uid and d_uid and r_uid == d_uid) else 0
            has_dvh = 1 if hasattr(dds, "DVHSequence") and len(dds.DVHSequence) > 0 else 0
            same_parent = 1 if rp.parent == dp.parent else 0
            scored_pairs.append(((uid_match, has_dvh, same_parent), rp, rds, dp, dds))

    scored_pairs.sort(key=lambda item: item[0], reverse=True)
    _, best_rtss, best_rds, best_rtdose, best_dds = scored_pairs[0]
    warning = (
        f"Multiple DICOM files found (RTSTRUCT={len(rtss_list)}, RTDOSE={len(rtdose_list)}); "
        f"selected {best_rtss.name} + {best_rtdose.name}."
    )
    return best_rtss, best_rds, best_rtdose, best_dds, warning


def find_dicom_pair(folder: Path, recursive: bool = True) -> Tuple[Path, Path, Optional[Path], Optional[str]]:
    """Locate RTSTRUCT, RTDOSE, and optional RTPLAN DICOM files by Modality."""
    rtss_list, rtdose_list, rtplan_list = _inspect_dicom_files_in_dir(folder, recursive=recursive)
    missing = []
    if not rtss_list:
        missing.append("RTSTRUCT")
    if not rtdose_list:
        missing.append("RTDOSE")
    if missing:
        raise FileNotFoundError(f"Could not find {', '.join(missing)} DICOM file(s) in {folder}")
    best_rtss, _best_rds, best_rtdose, best_dds, pair_warn = _select_best_pair(rtss_list, rtdose_list)
    best_rtplan, plan_warn = _select_best_rtplan(rtplan_list, best_dds)
    combined_warn = "; ".join(w for w in (pair_warn, plan_warn) if w) or None
    return best_rtss, best_rtdose, best_rtplan, combined_warn


def discover_patient_folders(root: Path) -> List[Path]:
    """Discover individual patient folders containing DICOM files under root."""
    patient_folders: List[Path] = []

    def _walk_dir(d: Path) -> None:
        if not d.is_dir() or d.name in SKIP_DIRS or d.name.startswith("."):
            return
        rtss_here, rtdose_here, _rtplan_here = _inspect_dicom_files_in_dir(d, recursive=False)
        subdirs = sorted(
            (p for p in d.iterdir() if p.is_dir() and p.name not in SKIP_DIRS and not p.name.startswith(".")),
            key=lambda p: natural_sort_key(p.name),
        )
        if rtss_here or rtdose_here:
            patient_folders.append(d)
            return
        for sub in subdirs:
            _walk_dir(sub)

    subdirs = sorted(
        (p for p in root.iterdir() if p.is_dir() and p.name not in SKIP_DIRS and not p.name.startswith(".")),
        key=lambda p: natural_sort_key(p.name),
    )
    for sub in subdirs:
        _walk_dir(sub)

    return patient_folders


def match_roi(
    requested_voi: str,
    roi_names: Dict[int, str],
    norm_to_canonical: Dict[str, str],
    canonical_aliases: Dict[str, List[str]],
) -> Tuple[Optional[int], Optional[str]]:
    """Match a requested VOI name to an RTSTRUCT ROI using VOI_map aliases."""
    roi_lookup: Dict[str, List[Tuple[int, str]]] = {}
    for num, name in roi_names.items():
        roi_lookup.setdefault(normalize_name(name), []).append((num, name))

    req_norm = normalize_name(requested_voi)
    candidates = [req_norm]
    canonical_key = norm_to_canonical.get(req_norm)
    if canonical_key is not None:
        for cand in canonical_aliases[canonical_key]:
            if cand not in candidates:
                candidates.append(cand)

    for cand in candidates:
        hits = roi_lookup.get(cand)
        if hits:
            if len(hits) > 1:
                names_str = ", ".join(f"[{n}] {nm}" for n, nm in hits)
                print(
                    f"  [WARNING] Multiple RTSS ROIs matched normalized key {cand!r} "
                    f"for {requested_voi!r}: {names_str}. Using first match."
                )
            return hits[0]

    return None, None


def find_body_roi(rtss_ds, roi_names: Dict[int, str]) -> Tuple[Optional[int], Optional[str]]:
    """Locate the Body/EXTERNAL ROI for Paddick CI calculation."""
    for obs in getattr(rtss_ds, "RTROIObservationsSequence", []):
        roi_type = str(getattr(obs, "RTROIInterpretedType", "")).upper()
        if roi_type == "EXTERNAL":
            num = int(obs.ReferencedROINumber)
            if num in roi_names:
                return num, roi_names[num]

    for num, name in roi_names.items():
        if normalize_name(name) in BODY_NAMES:
            return num, name

    return None, None


def _dose_unit_factor(dvh_item, rtdose_ds) -> float:
    """Return multiplier to convert dose values to Gy."""
    units = str(getattr(dvh_item, "DoseUnits", getattr(rtdose_ds, "DoseUnits", "GY"))).upper()
    return 0.01 if units == "CGY" else 1.0


def parse_embedded_dvh(rtdose_ds) -> Dict[int, dict]:
    """Extract cumulative DVHs from RTDOSE.DVHSequence using DICOM PS3.3 order."""
    dvhs: Dict[int, dict] = {}
    if not hasattr(rtdose_ds, "DVHSequence"):
        return dvhs

    for item in rtdose_ds.DVHSequence:
        refs = getattr(item, "DVHReferencedROISequence", [])
        if not refs:
            continue
        roi_num = int(refs[0].ReferencedROINumber)
        raw = np.asarray(list(getattr(item, "DVHData", [])), dtype=float)
        if raw.size < 2 or raw.size % 2 != 0:
            continue

        scale = float(getattr(item, "DVHDoseScaling", 1.0))
        unit_factor = _dose_unit_factor(item, rtdose_ds)
        widths = raw[0::2] * scale * unit_factor
        vols = raw[1::2]
        d_upper = np.cumsum(widths)
        d_lower = np.concatenate(([0.0], d_upper[:-1]))

        dvh_type = str(getattr(item, "DVHType", "CUMULATIVE")).upper()
        if dvh_type == "DIFFERENTIAL":
            d_curve = d_lower
            v_curve = np.cumsum(vols[::-1])[::-1]
        else:
            d_curve = d_lower
            v_curve = vols

        order = np.argsort(d_curve, kind="mergesort")
        d_curve = d_curve[order]
        v_curve = np.minimum.accumulate(v_curve[order])

        d_max_edge = float(d_upper[-1])
        if d_max_edge > d_curve[-1] and v_curve[-1] > 0:
            d_curve = np.append(d_curve, d_max_edge)
            v_curve = np.append(v_curve, 0.0)

        total_vol = float(v_curve[0])
        vol_units = str(getattr(item, "DVHVolumeUnits", "CM3")).upper()

        def _opt_dose(attr: str) -> Optional[float]:
            val = getattr(item, attr, None)
            if val is None or str(val).strip() == "":
                return None
            return float(val) * unit_factor

        mean_gy = _opt_dose("DVHMeanDose")
        max_gy = _opt_dose("DVHMaximumDose")
        min_gy = _opt_dose("DVHMinimumDose")

        if mean_gy is None and total_vol > 0:
            area = float(np.trapezoid(v_curve, d_curve))
            if d_curve[0] > 0:
                area += float(v_curve[0] * d_curve[0])
            mean_gy = area / total_vol

        if max_gy is None:
            nz = np.where(v_curve > 0)[0]
            max_gy = float(d_curve[nz[-1]]) if nz.size > 0 else 0.0

        if min_gy is None:
            below = np.where(v_curve < total_vol)[0]
            min_gy = float(d_curve[below[0]]) if below.size > 0 else float(d_curve[0])

        dvhs[roi_num] = {
            "d_gy": d_curve,
            "v_raw": v_curve,
            "total_vol": total_vol,
            "vol_units": vol_units,
            "mean_gy": mean_gy,
            "max_gy": max_gy,
            "min_gy": min_gy,
            "source": "RTDOSE.DVHSequence",
        }

    return dvhs


def fallback_dvhcalc(rtss_path: Path, rtdose_path: Path, roi_num: int) -> dict:
    """Fallback voxel-based DVH calculation using dicompylercore if needed."""
    from dicompylercore import dvhcalc

    dvh = dvhcalc.get_dvh(str(rtss_path), str(rtdose_path), roi_num)
    counts = np.asarray(dvh.cumulative.counts, dtype=float)
    bins = np.asarray(dvh.bins, dtype=float)
    if bins.size == counts.size + 1:
        d_curve = bins[:-1]
        if counts.size > 0 and counts[-1] > 0:
            d_curve = np.append(d_curve, bins[-1])
            counts = np.append(counts, 0.0)
    else:
        d_curve = bins[: counts.size]
    return {
        "d_gy": d_curve,
        "v_raw": counts,
        "total_vol": float(dvh.volume),
        "vol_units": "CM3",
        "mean_gy": float(dvh.mean),
        "max_gy": float(dvh.max),
        "min_gy": float(dvh.min),
        "source": "dicompylercore.dvhcalc",
    }


def _get_or_calc_dvh(
    dvhs: Dict[int, dict],
    roi_num: int,
    roi_name: str,
    rtss_path: Path,
    rtdose_path: Path,
) -> dict:
    dvh = dvhs.get(roi_num)
    if dvh is None:
        print(f"    (no embedded DVH for {roi_name!r}; running dicompylercore fallback)")
        dvh = fallback_dvhcalc(rtss_path, rtdose_path, roi_num)
        dvhs[roi_num] = dvh
    return dvh


def _interp_vol_at_dose(dvh: dict, dose_gy: float) -> float:
    return float(np.interp(dose_gy, dvh["d_gy"], dvh["v_raw"], left=dvh["total_vol"], right=0.0))


def _interp_dose_at_volume(dvh: dict, target_vol: float) -> Optional[float]:
    total = dvh["total_vol"]
    if total <= 0:
        return None
    if target_vol <= 0:
        return dvh["max_gy"]
    if target_vol >= total:
        return dvh["min_gy"]

    v = dvh["v_raw"]
    d = dvh["d_gy"]
    v_rev = v[::-1]
    d_rev = d[::-1]
    uniq_v, uniq_idx = np.unique(v_rev, return_index=True)
    if uniq_v.size < 2:
        return float(d[0])
    return float(np.interp(target_vol, uniq_v, d_rev[uniq_idx]))


def compute_oar_metric(dvh: dict, metric_str: str) -> Tuple[Optional[float], str]:
    """Compute a single OAR metric (Vx uses absolute dose in Gy)."""
    m = metric_str.strip()
    m_low = m.lower()

    if m_low in ("mean", "dmean"):
        return dvh["mean_gy"], "Gy"
    if m_low in ("max", "dmax"):
        return dvh["max_gy"], "Gy"
    if m_low in ("min", "dmin"):
        return dvh["min_gy"], "Gy"

    v_match = re.fullmatch(r"v\s*(\d+(?:\.\d+)?)\s*(%|pct|cc|cm3|gy)?", m_low)
    if v_match:
        dose_thresh = float(v_match.group(1))
        suffix = v_match.group(2) or "%"
        total = dvh["total_vol"]
        if total <= 0:
            return None, "cc" if suffix in ("cc", "cm3") else "%"
        vol_at_d = _interp_vol_at_dose(dvh, dose_thresh)
        if suffix in ("cc", "cm3"):
            if dvh["vol_units"] == "PERCENT":
                raise ValueError(f"Cannot compute absolute volume metric {m!r}: DVH volume units are PERCENT.")
            return vol_at_d, "cc"
        return (vol_at_d / total) * 100.0, "%"

    d_match = re.fullmatch(r"d\s*(\d+(?:\.\d+)?)\s*(%|pct|cc|cm3)?", m_low)
    if d_match:
        vol_thresh = float(d_match.group(1))
        suffix = d_match.group(2) or "%"
        total = dvh["total_vol"]
        if suffix in ("cc", "cm3"):
            if dvh["vol_units"] == "PERCENT":
                raise ValueError(f"Cannot compute absolute volume metric {m!r}: DVH volume units are PERCENT.")
            target_vol = vol_thresh
        else:
            target_vol = (vol_thresh / 100.0) * total
        return _interp_dose_at_volume(dvh, target_vol), "Gy"

    raise ValueError(f"Unsupported OAR metric specification: {metric_str!r}")


def compute_target_metric(
    dvh: dict,
    metric_str: str,
    rx_gy: Optional[float],
    body_dvh: Optional[dict],
) -> Tuple[Optional[float], str, Optional[str]]:
    """Compute a single Target metric.

    Returns:
        (value, unit, optional_note)
    """
    m = metric_str.strip()
    m_low = m.lower()

    if m_low in ("mean", "dmean"):
        return dvh["mean_gy"], "Gy", None
    if m_low in ("max", "dmax"):
        return dvh["max_gy"], "Gy", None
    if m_low in ("min", "dmin"):
        return dvh["min_gy"], "Gy", None

    if m_low in ("hi", "homogeneityindex"):
        total = dvh["total_vol"]
        d2 = _interp_dose_at_volume(dvh, 0.02 * total)
        d50 = _interp_dose_at_volume(dvh, 0.50 * total)
        d98 = _interp_dose_at_volume(dvh, 0.98 * total)
        if d2 is None or d98 is None or d50 is None or d50 <= 0:
            return None, "", "HI could not be calculated (invalid D2/D50/D98)."
        return (d2 - d98) / d50, "", None

    if m_low in ("ci", "paddickci", "conformityindex"):
        if rx_gy is None:
            return None, "", "Rx missing (pass --rx or set Target=Rx in Target.txt)."
        if body_dvh is None:
            return None, "", "Body/EXTERNAL ROI missing for Paddick CI."
        if dvh["vol_units"] == "PERCENT" or body_dvh["vol_units"] == "PERCENT":
            return None, "", "Paddick CI requires absolute volume DVHs (cm3)."
        ref_dose = CI_RI_FRACTION * rx_gy
        tv = dvh["total_vol"]
        tv_ri = _interp_vol_at_dose(dvh, ref_dose)
        v_ri = _interp_vol_at_dose(body_dvh, ref_dose)
        if tv <= 0 or v_ri <= 0:
            return None, "", f"Zero TV or Body V_RI at {ref_dose:.2f} Gy."
        return (tv_ri * tv_ri) / (tv * v_ri), "", None

    # Target V<x>% means % of target volume receiving >= x% of Rx.
    # Target V<x>Gy means % of target volume receiving >= x Gy.
    v_match = re.fullmatch(r"v\s*(\d+(?:\.\d+)?)\s*(%|pct|gy|cc|cm3)?", m_low)
    if v_match:
        num = float(v_match.group(1))
        suffix = v_match.group(2) or "%"
        total = dvh["total_vol"]
        if total <= 0:
            return None, "%", None
        if suffix in ("gy",):
            dose_thresh = num
        else:
            if rx_gy is None:
                return None, "%", "Rx missing (pass --rx or set Target=Rx in Target.txt)."
            dose_thresh = (num / 100.0) * rx_gy
        vol_at_d = _interp_vol_at_dose(dvh, dose_thresh)
        if suffix in ("cc", "cm3"):
            if dvh["vol_units"] == "PERCENT":
                raise ValueError(f"Cannot compute absolute volume metric {m!r}: DVH volume units are PERCENT.")
            return vol_at_d, "cc", None
        return (vol_at_d / total) * 100.0, "%", None

    d_match = re.fullmatch(r"d\s*(\d+(?:\.\d+)?)\s*(%|pct|cc|cm3)?", m_low)
    if d_match:
        vol_thresh = float(d_match.group(1))
        suffix = d_match.group(2) or "%"
        total = dvh["total_vol"]
        if suffix in ("cc", "cm3"):
            if dvh["vol_units"] == "PERCENT":
                raise ValueError(f"Cannot compute absolute volume metric {m!r}: DVH volume units are PERCENT.")
            target_vol = vol_thresh
        else:
            target_vol = (vol_thresh / 100.0) * total
        return _interp_dose_at_volume(dvh, target_vol), "Gy", None

    raise ValueError(f"Unsupported Target metric specification: {metric_str!r}")


def format_header(voi_name: str, metric_str: str, unit: str) -> str:
    return f"{voi_name}_{metric_str} ({unit})" if unit else f"{voi_name}_{metric_str}"


def infer_oar_unit(metric_str: str) -> str:
    m_low = metric_str.strip().lower()
    if m_low in ("mean", "dmean", "max", "dmax", "min", "dmin"):
        return "Gy"
    v_match = re.fullmatch(r"v\s*(\d+(?:\.\d+)?)\s*(%|pct|cc|cm3|gy)?", m_low)
    if v_match:
        return "cc" if (v_match.group(2) in ("cc", "cm3")) else "%"
    if re.fullmatch(r"d\s*(\d+(?:\.\d+)?)\s*(%|pct|cc|cm3)?", m_low):
        return "Gy"
    return ""


def infer_target_unit(metric_str: str) -> str:
    m_low = metric_str.strip().lower()
    if m_low in ("hi", "homogeneityindex", "ci", "paddickci", "conformityindex"):
        return ""
    if m_low in ("mean", "dmean", "max", "dmax", "min", "dmin"):
        return "Gy"
    v_match = re.fullmatch(r"v\s*(\d+(?:\.\d+)?)\s*(%|pct|gy|cc|cm3)?", m_low)
    if v_match:
        return "cc" if (v_match.group(2) in ("cc", "cm3")) else "%"
    if re.fullmatch(r"d\s*(\d+(?:\.\d+)?)\s*(%|pct|cc|cm3)?", m_low):
        return "Gy"
    return ""


PLAN_HEADERS = [
    "Patient_Name",
    "Patient_ID",
    "Plan_Label",
    "Technique",
    "Prescription_Dose (Gy)",
    "Number_of_Fractions",
    "Jaw_Size_Y (cm)",
    "Pitch",
    "Total_BOT (s)",
    "Total_MF",
    "Mean_LOT (ms)",
    "Approx_MU",
    "Mean_Couch_Speed (mm/s)",
]


def _priv_str(obj, tag: Tuple[int, int]) -> Optional[str]:
    if tag in obj:
        v = obj[tag].value
        if isinstance(v, (bytes, bytearray)):
            return v.decode(errors="replace").strip()
        return str(v).strip()
    return None


def _priv_float(obj, tag: Tuple[int, int]) -> Optional[float]:
    s = _priv_str(obj, tag)
    if s is None or s == "":
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _parse_dose_rate_mu_per_min(ds) -> Tuple[float, bool]:
    """Parse nominal MU/min from StationName/TreatmentMachineName (default 1000)."""
    candidates = [str(getattr(ds, "StationName", ""))]
    for b in getattr(ds, "BeamSequence", []):
        candidates.append(str(getattr(b, "TreatmentMachineName", "")))
    for text in candidates:
        m = re.search(r"(\d+(?:\.\d+)?)\s*MU", text, re.IGNORECASE)
        if m:
            rate = float(m.group(1))
            if rate > 0:
                return rate, False
    return 1000.0, True


def extract_rtplan_metrics(rtplan_path: Path) -> Tuple[dict, List[str]]:
    """Extract TomoTherapy/Radixact planning parameters from an RTPLAN DICOM."""
    ds = pydicom.dcmread(str(rtplan_path), force=True)
    plan_notes: List[str] = []

    plan_label = str(getattr(ds, "RTPlanLabel", "")).strip() or str(getattr(ds, "RTPlanName", "")).strip()

    # Technique: Direct vs Helical
    raw_mode = (_priv_str(ds, (0x300D, 0x10A4)) or "").upper()
    technique: Optional[str] = None
    if "FIXED" in raw_mode or "DIRECT" in raw_mode:
        technique = "Direct"
    elif "HELICAL" in raw_mode:
        technique = "Helical"
    else:
        beams = list(getattr(ds, "BeamSequence", []))
        rot_dirs = {
            str(getattr(b.ControlPointSequence[0], "GantryRotationDirection", "NONE")).upper()
            for b in beams
            if getattr(b, "ControlPointSequence", [])
        }
        if rot_dirs and rot_dirs != {"NONE"}:
            technique = "Helical"
        elif beams:
            technique = "Direct"
        if raw_mode:
            plan_notes.append(f"RTPLAN mode tag={raw_mode!r}")

    # Fractions
    fg_seq = getattr(ds, "FractionGroupSequence", [])
    n_fx: Optional[int] = None
    ref_beams = {}
    if fg_seq:
        fg0 = fg_seq[0]
        if getattr(fg0, "NumberOfFractionsPlanned", None) is not None:
            n_fx = int(fg0.NumberOfFractionsPlanned)
        for rb in getattr(fg0, "ReferencedBeamSequence", []):
            ref_beams[int(rb.ReferencedBeamNumber)] = rb

    # Prescription dose (Gy)
    rx_gy: Optional[float] = None
    dr_doses = []
    for dr in getattr(ds, "DoseReferenceSequence", []):
        if getattr(dr, "TargetPrescriptionDose", None) not in (None, ""):
            try:
                dr_doses.append(float(dr.TargetPrescriptionDose))
            except ValueError:
                pass
    if dr_doses:
        rx_gy = max(dr_doses)
    elif ref_beams and n_fx:
        bdoses = [float(rb.BeamDose) for rb in ref_beams.values() if getattr(rb, "BeamDose", None) not in (None, "")]
        if bdoses:
            rx_gy = sum(bdoses) * n_fx

    # Jaw size Y (cm)
    jaw_y_mm: Optional[float] = None
    jaw_tag = _priv_str(ds, (0x300D, 0x10C5))
    if jaw_tag and "\\" in jaw_tag:
        try:
            parts = [float(x) for x in jaw_tag.split("\\") if x.strip()]
            if len(parts) >= 2:
                jaw_y_mm = abs(parts[1] - parts[0])
        except ValueError:
            pass

    beams = list(getattr(ds, "BeamSequence", []))
    if jaw_y_mm is None:
        all_y_widths = []
        for b in beams:
            for cp in getattr(b, "ControlPointSequence", []):
                for dev in getattr(cp, "BeamLimitingDevicePositionSequence", []):
                    if getattr(dev, "RTBeamLimitingDeviceType", "") in ("ASYMY", "Y"):
                        p = [float(x) for x in dev.LeafJawPositions]
                        if len(p) >= 2:
                            all_y_widths.append(abs(p[1] - p[0]))
        if all_y_widths:
            jaw_y_mm = max(all_y_widths)
    jaw_size_y_cm = (jaw_y_mm / 10.0) if jaw_y_mm is not None else None

    # Pitch (applicable for Helical; blank for Direct unless explicitly encoded)
    pitch: Optional[float] = None
    for elem in ds.iterall():
        name_l = elem.name.lower()
        if "pitch" in name_l and "table" not in name_l:
            try:
                val = elem.value.decode().strip() if isinstance(elem.value, (bytes, bytearray)) else str(elem.value).strip()
                pitch = float(val)
                break
            except Exception:
                continue
    if pitch is None and technique == "Helical":
        # Check common TomoTherapy private tag (300d,1060) if numeric and plausible
        p_priv = _priv_float(ds, (0x300D, 0x1060))
        if p_priv is not None and 0.05 <= p_priv <= 1.0:
            pitch = p_priv
    if pitch is None and technique == "Helical" and jaw_y_mm and jaw_y_mm > 0 and beams:
        # Derive from gantry rotation & couch travel across active control points
        cps = getattr(beams[0], "ControlPointSequence", [])
        g_vals = [float(cp.GantryAngle) for cp in cps if getattr(cp, "GantryAngle", None) is not None]
        z_vals = [float(cp.IsocenterPosition[2]) for cp in cps if getattr(cp, "IsocenterPosition", None) is not None]
        if len(g_vals) > 2 and len(z_vals) == len(g_vals):
            unwrapped = np.unwrap(np.deg2rad(g_vals))
            total_rot = abs(float(unwrapped[-1] - unwrapped[0])) / (2.0 * np.pi)
            if total_rot > 0.5:
                pitch = abs(z_vals[-1] - z_vals[0]) / (total_rot * jaw_y_mm)
                plan_notes.append("Pitch derived from gantry/couch control points.")

    # Beam-on time, Approx MU, LOT, MF, Couch Speed
    dose_rate, used_default_rate = _parse_dose_rate_mu_per_min(ds)
    if used_default_rate:
        plan_notes.append("MU rate not in machine name; assumed 1000 MU/min for Approx_MU.")

    total_time_s = 0.0
    total_mu = 0.0
    has_time = False
    all_lot_ms: List[float] = []
    all_open_frac: List[float] = []
    couch_speeds: List[float] = []

    for b in beams:
        bnum = int(b.BeamNumber)
        rb = ref_beams.get(bnum)
        unit = str(getattr(b, "PrimaryDosimeterUnit", "MINUTE")).upper()
        ms_val = None
        if rb is not None and getattr(rb, "BeamMeterset", None) not in (None, ""):
            ms_val = float(rb.BeamMeterset)

        b_time_s: Optional[float] = None
        if ms_val is not None:
            if unit == "MINUTE":
                b_time_s = ms_val * 60.0
                total_time_s += b_time_s
                total_mu += ms_val * dose_rate
                has_time = True
            elif unit == "MU":
                total_mu += ms_val
                b_time_s = (ms_val / dose_rate) * 60.0
                total_time_s += b_time_s
                has_time = True

        cps = list(getattr(b, "ControlPointSequence", []))
        b_open: List[float] = []
        n_proj = 0
        for cp in cps:
            if (0x300D, 0x10A7) in cp:
                s = _priv_str(cp, (0x300D, 0x10A7)) or ""
                vals = []
                for tok in s.split("\\"):
                    tok = tok.strip()
                    if not tok:
                        continue
                    try:
                        vals.append(float(tok))
                    except ValueError:
                        pass
                if vals:
                    n_proj += 1
                    b_open.extend([v for v in vals if v > 0])

        all_open_frac.extend(b_open)
        if b_time_s and n_proj > 0 and b_open:
            proj_time_ms = (b_time_s / n_proj) * 1000.0
            all_lot_ms.extend([v * proj_time_ms for v in b_open])

        cs_val = _priv_float(b, (0x300D, 0x1080))
        if cs_val is None and b_time_s and b_time_s > 0:
            active_z = [
                float(cp.IsocenterPosition[2])
                for cp in cps
                if (0x300D, 0x10A7) in cp and getattr(cp, "IsocenterPosition", None) is not None
            ]
            if len(active_z) >= 2:
                cs_val = abs(active_z[-1] - active_z[0]) / b_time_s
        if cs_val is not None:
            couch_speeds.append(cs_val)

    total_mf = _priv_float(ds, (0x300D, 0x1014))
    if total_mf is None and all_open_frac:
        total_mf = float(np.max(all_open_frac)) / float(np.mean(all_open_frac))
        plan_notes.append("Total_MF estimated from max/mean open-leaf fraction.")

    mean_lot_ms = float(np.mean(all_lot_ms)) if all_lot_ms else None
    mean_couch_speed = float(np.mean(couch_speeds)) if couch_speeds else None

    info = {
        "Plan_Label": plan_label,
        "Technique": technique,
        "Prescription_Dose (Gy)": round(rx_gy, 4) if rx_gy is not None else None,
        "Number_of_Fractions": n_fx,
        "Jaw_Size_Y (cm)": round(jaw_size_y_cm, 4) if jaw_size_y_cm is not None else None,
        "Pitch": round(pitch, 4) if pitch is not None else None,
        "Total_BOT (s)": round(total_time_s, 2) if has_time else None,
        "Total_MF": round(total_mf, 4) if total_mf is not None else None,
        "Mean_LOT (ms)": round(mean_lot_ms, 2) if mean_lot_ms is not None else None,
        "Approx_MU": round(total_mu, 1) if has_time else None,
        "Mean_Couch_Speed (mm/s)": round(mean_couch_speed, 4) if mean_couch_speed is not None else None,
    }
    return info, plan_notes


def build_oar_headers(oar_requests: List[Tuple[str, List[str]]]) -> List[str]:
    headers = ["Patient_Name", "Patient_ID"]
    for voi_name, metrics in oar_requests:
        for metric in metrics:
            headers.append(format_header(voi_name, metric, infer_oar_unit(metric)))
    return headers


def build_target_headers(
    target_requests: List[Tuple[str, Optional[float], List[str]]]
) -> Tuple[List[str], set]:
    """Return (headers, 1-based column indices for dimensionless indices CI/HI)."""
    headers = ["Patient_Name", "Patient_ID"]
    index_cols = set()
    for voi_name, _rx, metrics in target_requests:
        for metric in metrics:
            unit = infer_target_unit(metric)
            headers.append(format_header(voi_name, metric, unit))
            if metric.strip().lower() in ("hi", "homogeneityindex", "ci", "paddickci", "conformityindex"):
                index_cols.add(len(headers))
    return headers, index_cols


def extract_patient(
    rtss_path: Path,
    rtdose_path: Path,
    rtplan_path: Optional[Path],
    oar_requests: List[Tuple[str, List[str]]],
    target_requests: List[Tuple[str, Optional[float], List[str]]],
    default_rx_gy: Optional[float],
    norm_to_canonical: Dict[str, str],
    canonical_aliases: Dict[str, List[str]],
    folder_label: str,
) -> Tuple[List, Optional[List], List, bool, dict]:
    """Extract OAR, Target, and optional RTPLAN metrics for a single patient."""
    rtss_ds = pydicom.dcmread(str(rtss_path), force=True)
    rtdose_ds = pydicom.dcmread(str(rtdose_path), stop_before_pixels=True, force=True)

    patient_name = str(getattr(rtss_ds, "PatientName", getattr(rtdose_ds, "PatientName", ""))).replace("^", " ").strip()
    patient_id = str(getattr(rtss_ds, "PatientID", getattr(rtdose_ds, "PatientID", ""))).strip()
    roi_names = {int(r.ROINumber): str(r.ROIName) for r in getattr(rtss_ds, "StructureSetROISequence", [])}
    dvhs = parse_embedded_dvh(rtdose_ds)

    oar_row: List = [patient_name, patient_id]
    oar_matches: List[str] = []
    oar_missing: List[str] = []
    sources_used = set()
    notes: List[str] = []

    print(f"Patient: {patient_name} (ID: {patient_id})  [Folder: {folder_label}]")
    print(f"  RTSTRUCT: {rtss_path.name}")
    print(f"  RTDOSE:   {rtdose_path.name} (embedded DVHs: {len(dvhs)})")
    print(f"  RTPLAN:   {rtplan_path.name if rtplan_path else '(not found)'}")

    if oar_requests:
        print("  [OAR]")
    for voi_name, metrics in oar_requests:
        roi_num, matched_name = match_roi(voi_name, roi_names, norm_to_canonical, canonical_aliases)
        if roi_num is None:
            print(f"    {voi_name!r} -> NOT FOUND (blank)")
            oar_missing.append(voi_name)
            oar_row.extend([None] * len(metrics))
            continue

        dvh = _get_or_calc_dvh(dvhs, roi_num, matched_name, rtss_path, rtdose_path)
        sources_used.add(dvh["source"])
        oar_matches.append(f"{voi_name}->{matched_name}")
        print(f"    {voi_name!r} -> [{roi_num}] {matched_name!r} (vol={dvh['total_vol']:.2f} {dvh['vol_units']})")
        for metric in metrics:
            val, unit = compute_oar_metric(dvh, metric)
            rounded = round(val, 4) if val is not None else None
            oar_row.append(rounded)
            val_disp = f"{rounded:.2f} {unit}" if rounded is not None else "N/A"
            print(f"        {metric}: {val_disp}")

    target_row: Optional[List] = None
    target_matches: List[str] = []
    target_missing: List[str] = []
    body_roi_label = ""
    rx_used_notes: List[str] = []

    if target_requests:
        print("  [Target]")
        target_row = [patient_name, patient_id]
        body_num, body_name = find_body_roi(rtss_ds, roi_names)
        body_dvh: Optional[dict] = None
        if body_num is not None:
            body_dvh = _get_or_calc_dvh(dvhs, body_num, body_name, rtss_path, rtdose_path)
            body_roi_label = f"[{body_num}] {body_name}"
            sources_used.add(body_dvh["source"])
            print(f"    Body ROI (for CI @ {int(CI_RI_FRACTION*100)}% Rx): {body_roi_label} (vol={body_dvh['total_vol']:.2f} {body_dvh['vol_units']})")
        else:
            print("    Body/EXTERNAL ROI -> NOT FOUND (CI will be blank)")

        for voi_name, target_rx, metrics in target_requests:
            rx_gy = target_rx if target_rx is not None else default_rx_gy
            rx_used_notes.append(f"{voi_name}={rx_gy}Gy" if rx_gy is not None else f"{voi_name}=N/A")

            roi_num, matched_name = match_roi(voi_name, roi_names, norm_to_canonical, canonical_aliases)
            if roi_num is None:
                print(f"    {voi_name!r} -> NOT FOUND (blank)")
                target_missing.append(voi_name)
                target_row.extend([None] * len(metrics))
                continue

            dvh = _get_or_calc_dvh(dvhs, roi_num, matched_name, rtss_path, rtdose_path)
            sources_used.add(dvh["source"])
            target_matches.append(f"{voi_name}->{matched_name}")
            rx_txt = f"{rx_gy:g} Gy" if rx_gy is not None else "MISSING"
            print(f"    {voi_name!r} -> [{roi_num}] {matched_name!r} (vol={dvh['total_vol']:.2f} {dvh['vol_units']}, Rx={rx_txt})")

            for metric in metrics:
                val, unit, note = compute_target_metric(dvh, metric, rx_gy, body_dvh)
                if note:
                    notes.append(f"{voi_name}.{metric}: {note}")
                rounded = round(val, 4) if val is not None else None
                target_row.append(rounded)
                if rounded is None:
                    val_disp = f"N/A ({note})" if note else "N/A"
                elif unit:
                    val_disp = f"{rounded:.2f} {unit}"
                else:
                    val_disp = f"{rounded:.4f}"
                print(f"        {metric}: {val_disp}")

    has_plan = False
    plan_row: List = [patient_name, patient_id] + [None] * (len(PLAN_HEADERS) - 2)
    if rtplan_path is not None:
        print("  [Plan]")
        try:
            plan_info, plan_notes = extract_rtplan_metrics(rtplan_path)
            has_plan = True
            plan_row = [patient_name, patient_id] + [plan_info.get(k) for k in PLAN_HEADERS[2:]]
            notes.extend(plan_notes)
            for k in PLAN_HEADERS[2:]:
                print(f"    {k}: {plan_info.get(k)}")
        except Exception as exc:
            notes.append(f"RTPLAN error: {exc}")
            print(f"    [ERROR] Failed to parse RTPLAN: {exc}")

    missing_summary = []
    if oar_missing:
        missing_summary.append(f"OAR: {', '.join(oar_missing)}")
    if target_missing:
        missing_summary.append(f"Target: {', '.join(target_missing)}")
    status = "OK" if not missing_summary else f"OK (missing {'; '.join(missing_summary)})"

    log_entry = {
        "Patient_Folder": folder_label,
        "Patient_Name": patient_name,
        "Patient_ID": patient_id,
        "RTSTRUCT_File": rtss_path.name,
        "RTDOSE_File": rtdose_path.name,
        "RTPLAN_File": rtplan_path.name if rtplan_path else "",
        "Status": status,
        "OAR_Matches": "; ".join(oar_matches),
        "OAR_Missing": "; ".join(oar_missing),
        "Target_Matches": "; ".join(target_matches),
        "Target_Missing": "; ".join(target_missing),
        "Rx_Used": "; ".join(rx_used_notes),
        "Body_ROI": body_roi_label,
        "DVH_Source": "; ".join(sorted(sources_used)),
        "Notes": "; ".join(dict.fromkeys(notes)),
    }
    return oar_row, target_row, plan_row, has_plan, log_entry


def _style_sheet(
    ws,
    freeze_cell: str,
    numeric_cols: Optional[set] = None,
    index_cols: Optional[set] = None,
    col_formats: Optional[Dict[int, str]] = None,
) -> None:
    """Apply clean header styling, alignment, number formats, filters, and widths."""
    header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    header_font = Font(bold=True)
    for col_idx in range(1, ws.max_column + 1):
        hc = ws.cell(row=1, column=col_idx)
        hc.font = header_font
        hc.fill = header_fill
        hc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    index_cols = index_cols or set()
    col_formats = col_formats or {}
    if numeric_cols:
        for row_idx in range(2, ws.max_row + 1):
            for col_idx in numeric_cols:
                cell = ws.cell(row=row_idx, column=col_idx)
                if isinstance(cell.value, (int, float)):
                    if col_idx in col_formats:
                        cell.number_format = col_formats[col_idx]
                    elif col_idx in index_cols:
                        cell.number_format = "0.000"
                    else:
                        cell.number_format = "0.00"
                    cell.alignment = Alignment(horizontal="right")

    ws.freeze_panes = freeze_cell
    ws.auto_filter.ref = ws.dimensions

    for col in ws.columns:
        col_letter = col[0].column_letter
        max_len = max((len(str(c.value)) for c in col if c.value is not None), default=10)
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 14), 40)


def _append_rows_aligned(ws, headers: List[str], rows: List[List]) -> List[str]:
    existing_headers = [cell.value for cell in ws[1]]
    if not existing_headers or existing_headers[0] is None:
        ws.delete_rows(1, 1)
        ws.append(headers)
        final_headers = list(headers)
    else:
        final_headers = list(existing_headers)
        for h in headers:
            if h not in final_headers:
                final_headers.append(h)
                ws.cell(row=1, column=len(final_headers), value=h)
    for row in rows:
        val_map = dict(zip(headers, row))
        ws.append([val_map.get(h) for h in final_headers])
    return final_headers


def write_excel_workbook(
    out_path: Path,
    oar_headers: List[str],
    oar_rows: List[List],
    target_headers: Optional[List[str]],
    target_rows: List[List],
    target_index_cols: set,
    include_plan: bool,
    plan_rows: List[List],
    log_entries: List[dict],
    append: bool = False,
) -> None:
    """Write OAR, Target (optional), Plan (optional), and Batch_Log sheets."""
    oar_sheet = "OAR"
    target_sheet = "Target"
    plan_sheet = "Plan"
    log_sheet = "Batch_Log"
    log_headers = [
        "Patient_Folder", "Patient_Name", "Patient_ID",
        "RTSTRUCT_File", "RTDOSE_File", "RTPLAN_File", "Status",
        "OAR_Matches", "OAR_Missing",
        "Target_Matches", "Target_Missing",
        "Rx_Used", "Body_ROI", "DVH_Source", "Notes",
    ]

    if append and out_path.exists():
        wb = load_workbook(str(out_path))
        ws_oar = wb[oar_sheet] if oar_sheet in wb.sheetnames else wb.create_sheet(oar_sheet)
        final_oar_headers = _append_rows_aligned(ws_oar, oar_headers, oar_rows)

        ws_target = None
        final_target_headers: List[str] = []
        if target_headers:
            ws_target = wb[target_sheet] if target_sheet in wb.sheetnames else wb.create_sheet(target_sheet)
            final_target_headers = _append_rows_aligned(ws_target, target_headers, target_rows)

        ws_plan = None
        final_plan_headers: List[str] = []
        if include_plan:
            ws_plan = wb[plan_sheet] if plan_sheet in wb.sheetnames else wb.create_sheet(plan_sheet)
            final_plan_headers = _append_rows_aligned(ws_plan, PLAN_HEADERS, plan_rows)

        ws_log = wb[log_sheet] if log_sheet in wb.sheetnames else wb.create_sheet(log_sheet)
        if ws_log.max_row == 1 and ws_log.cell(1, 1).value is None:
            ws_log.delete_rows(1, 1)
            ws_log.append(log_headers)
        for entry in log_entries:
            ws_log.append([entry.get(k, "") for k in log_headers])
    else:
        wb = Workbook()
        ws_oar = wb.active
        ws_oar.title = oar_sheet
        ws_oar.append(oar_headers)
        final_oar_headers = list(oar_headers)
        for row in oar_rows:
            ws_oar.append(row)

        ws_target = None
        final_target_headers = []
        if target_headers:
            ws_target = wb.create_sheet(target_sheet)
            ws_target.append(target_headers)
            final_target_headers = list(target_headers)
            for row in target_rows:
                ws_target.append(row)

        ws_plan = None
        final_plan_headers = []
        if include_plan:
            ws_plan = wb.create_sheet(plan_sheet)
            ws_plan.append(PLAN_HEADERS)
            final_plan_headers = list(PLAN_HEADERS)
            for row in plan_rows:
                ws_plan.append(row)

        ws_log = wb.create_sheet(log_sheet)
        ws_log.append(log_headers)
        for entry in log_entries:
            ws_log.append([entry.get(k, "") for k in log_headers])

    _style_sheet(
        ws_oar,
        freeze_cell="C2",
        numeric_cols=set(range(3, len(final_oar_headers) + 1)),
    )
    if ws_target is not None:
        final_idx_cols = {
            i for i, h in enumerate(final_target_headers, start=1)
            if h.endswith("_CI") or h.endswith("_HI")
            or h.lower().endswith("_paddickci")
            or h.lower().endswith("_conformityindex")
            or h.lower().endswith("_homogeneityindex")
        } or target_index_cols
        _style_sheet(
            ws_target,
            freeze_cell="C2",
            numeric_cols=set(range(3, len(final_target_headers) + 1)),
            index_cols=final_idx_cols,
        )
    if ws_plan is not None:
        plan_col_formats = {}
        for i, h in enumerate(final_plan_headers, start=1):
            if h == "Number_of_Fractions":
                plan_col_formats[i] = "0"
            elif h in ("Pitch", "Total_MF"):
                plan_col_formats[i] = "0.000"
            elif h == "Approx_MU":
                plan_col_formats[i] = "0.0"
        _style_sheet(
            ws_plan,
            freeze_cell="C2",
            numeric_cols=set(range(5, len(final_plan_headers) + 1)),
            col_formats=plan_col_formats,
        )
    _style_sheet(ws_log, freeze_cell="B2")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_path))


def main() -> None:
    parser = argparse.ArgumentParser(
        description=(
            "Batch-extract OAR (DX_VX.txt), Target (Target.txt), and RTPLAN metrics "
            "from patient folders using VOI_map.txt into one Excel workbook."
        )
    )
    parser.add_argument(
        "--parent",
        type=Path,
        default=DEFAULT_DIR,
        help="Parent folder containing DX_VX, Target (optional), VOI_map, and patient folder",
    )
    parser.add_argument(
        "--patients-dir",
        type=Path,
        default=None,
        help="Explicit folder containing individual patient subfolders (auto-discovered if omitted)",
    )
    parser.add_argument("--dx-vx", type=Path, default=None, help="Explicit path to OAR DX_VX.txt")
    parser.add_argument("--target", type=Path, default=None, help="Explicit path to Target.txt")
    parser.add_argument("--voi-map", type=Path, default=None, help="Explicit path to VOI_map.txt")
    parser.add_argument(
        "--rx",
        type=float,
        default=None,
        help="Default prescription dose in Gy for Target V95%%, V107%%, and Paddick CI (at 95%% Rx). "
             "Can be overridden per target in Target.txt using e.g. 'PTV_RTCW=40: ...'",
    )
    parser.add_argument("--folder", type=Path, default=None, help="Single patient folder (single-patient mode)")
    parser.add_argument("--rtss", type=Path, default=None, help="Single RTSTRUCT .dcm file (single-patient mode)")
    parser.add_argument("--rtdose", type=Path, default=None, help="Single RTDOSE .dcm file (single-patient mode)")
    parser.add_argument("--rtplan", type=Path, default=None, help="Single RTPLAN .dcm file (optional, single-patient mode)")
    parser.add_argument("--out", type=Path, default=None, help="Output Excel .xlsx file path")
    parser.add_argument("--append", action="store_true", help="Append rows to existing Excel file")
    args = parser.parse_args()

    if args.rx is not None and args.rx <= 0:
        parser.error("--rx must be a positive number (Gy).")

    parent_dir = args.parent.resolve()
    dx_vx_path = args.dx_vx or find_config_file(
        parent_dir,
        preferred_names=["DX_VX.txt", "Dx-VX.txt", "dx_vx.txt", "dx-vx.txt"],
        pattern=r"dx[\s_-]*vx",
        label="DX_VX",
        required=True,
    )
    target_path = args.target or find_config_file(
        parent_dir,
        preferred_names=["Target.txt", "target.txt", "Targets.txt", "targets.txt", "PTV.txt"],
        pattern=r"(target|ptv)",
        label="Target",
        required=False,
    )
    voi_map_path = args.voi_map or find_config_file(
        parent_dir,
        preferred_names=["VOI_map.txt", "voi_map.txt", "VOI-map.txt"],
        pattern=r"(voi[\s_-]*)?map",
        label="VOI_map",
        required=True,
    )

    print(f"Parent folder: {parent_dir}")
    print(f"OAR file:      {dx_vx_path.name}")
    print(f"Target file:   {target_path.name if target_path else '(none found - OAR only)'}")
    print(f"VOI_map file:  {voi_map_path.name}")
    if target_path:
        print(f"Default Rx:    {f'{args.rx:g} Gy' if args.rx is not None else '(not set - specify --rx or Target=Rx)'}")
        print(f"Paddick CI RI: {int(CI_RI_FRACTION * 100)}% of Rx | HI: ICRU-83 (D2% - D98%) / D50%")

    norm_to_canonical, canonical_aliases = parse_voi_map(voi_map_path)
    oar_requests = parse_dx_vx(dx_vx_path)
    target_requests = parse_target_spec(target_path) if target_path else []

    if target_requests and args.rx is None and any(rx is None for _, rx, _ in target_requests):
        print(
            "[WARNING] No --rx supplied and some targets in Target.txt have no '=Rx'. "
            "V95%, V107%, and CI for those targets will be left blank."
        )

    oar_headers = build_oar_headers(oar_requests)
    target_headers, target_index_cols = (
        build_target_headers(target_requests) if target_requests else (None, set())
    )

    oar_rows: List[List] = []
    target_rows: List[List] = []
    plan_rows: List[List] = []
    any_plan = False
    log_entries: List[dict] = []

    single_mode = bool(args.folder or args.rtss or args.rtdose or args.rtplan)
    if single_mode:
        if args.folder:
            target_dir = args.folder.resolve()
            rtss_path, rtdose_path, rtplan_path, pair_warn = find_dicom_pair(target_dir, recursive=True)
            if args.rtplan:
                rtplan_path = args.rtplan.resolve()
            folder_label = target_dir.name
        else:
            if not (args.rtss and args.rtdose):
                parser.error("Provide both --rtss and --rtdose in single-file mode, or use --folder.")
            rtss_path, rtdose_path = args.rtss.resolve(), args.rtdose.resolve()
            rtplan_path = args.rtplan.resolve() if args.rtplan else None
            pair_warn = None
            folder_label = rtss_path.parent.name

        print("")
        oar_row, tgt_row, pln_row, has_plan, entry = extract_patient(
            rtss_path, rtdose_path, rtplan_path, oar_requests, target_requests, args.rx,
            norm_to_canonical, canonical_aliases, folder_label=folder_label,
        )
        if pair_warn:
            print(f"  [WARNING] {pair_warn}")
            entry["Notes"] = "; ".join(x for x in (entry["Notes"], pair_warn) if x)
        oar_rows.append(oar_row)
        if tgt_row is not None:
            target_rows.append(tgt_row)
        plan_rows.append(pln_row)
        any_plan = any_plan or has_plan
        log_entries.append(entry)
        out_path = args.out or (parent_dir / "DX_VX_output.xlsx")
    else:
        search_root = (args.patients_dir or parent_dir).resolve()
        patient_folders = discover_patient_folders(search_root)
        if not patient_folders:
            raise FileNotFoundError(
                f"No patient folders containing RTSTRUCT/RTDOSE DICOM files were found under {search_root}"
            )

        print(f"Search root:   {search_root}")
        print(f"Found {len(patient_folders)} patient folder(s).\n")

        ok_count = 0
        err_count = 0
        for idx, pfolder in enumerate(patient_folders, start=1):
            try:
                rel_label = str(pfolder.relative_to(search_root))
            except ValueError:
                rel_label = pfolder.name
            print(f"[{idx}/{len(patient_folders)}] Processing folder: {rel_label}")
            try:
                rtss_path, rtdose_path, rtplan_path, pair_warn = find_dicom_pair(pfolder, recursive=True)
                oar_row, tgt_row, pln_row, has_plan, entry = extract_patient(
                    rtss_path, rtdose_path, rtplan_path, oar_requests, target_requests, args.rx,
                    norm_to_canonical, canonical_aliases, folder_label=rel_label,
                )
                if pair_warn:
                    print(f"  [WARNING] {pair_warn}")
                    entry["Notes"] = "; ".join(x for x in (entry["Notes"], pair_warn) if x)
                oar_rows.append(oar_row)
                if tgt_row is not None:
                    target_rows.append(tgt_row)
                plan_rows.append(pln_row)
                any_plan = any_plan or has_plan
                log_entries.append(entry)
                ok_count += 1
            except Exception as exc:
                err_count += 1
                print(f"  [ERROR] Skipped {rel_label}: {exc}")
                log_entries.append({
                    "Patient_Folder": rel_label,
                    "Patient_Name": "",
                    "Patient_ID": "",
                    "RTSTRUCT_File": "",
                    "RTDOSE_File": "",
                    "RTPLAN_File": "",
                    "Status": f"ERROR: {exc}",
                    "OAR_Matches": "",
                    "OAR_Missing": "",
                    "Target_Matches": "",
                    "Target_Missing": "",
                    "Rx_Used": "",
                    "Body_ROI": "",
                    "DVH_Source": "",
                    "Notes": "",
                })
            print("")

        print(f"Batch complete: {ok_count}/{len(patient_folders)} succeeded, {err_count} failed/skipped.")
        out_path = args.out or (parent_dir / "DX_VX_batch_output.xlsx")

    write_excel_workbook(
        out_path,
        oar_headers,
        oar_rows,
        target_headers,
        target_rows,
        target_index_cols,
        any_plan,
        plan_rows,
        log_entries,
        append=args.append,
    )
    print(f"Saved Excel output to: {out_path}")


if __name__ == "__main__":
    main()
