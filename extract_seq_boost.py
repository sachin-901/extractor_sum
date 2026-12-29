#!/usr/bin/env python3
"""Batch-extract Sequential Boost metrics (2 plans per patient).

For each patient (2 RTPLAN/RTDOSE pairs, optional separate or shared RTSTRUCT):
    - Plan sheet    : 2 rows per patient (parameters from each individual RTPLAN)
    - Target sheet  : 1 row per patient (PTV_boost from Plan2 alone; all other PTVs from Plan1 alone)
    - OAR_Sum sheet : 1 row per patient (OAR metrics from voxel-wise 3D physical dose sum: RTDOSE_1 + RTDOSE_2)
    - Batch_Log     : full pairing audit trail, FrameOfReferenceUID check, summation method, warnings

Expected parent folder layout:
    <parent>/
        DX_VX.txt              (OAR metrics; or any *dx*vx*.txt)
        Target.txt             (optional Target metrics; or any *target*.txt / *ptv*.txt)
        VOI_map.txt            (shared alias mapping; or any *map*.txt)
        <any_patients_folder>/
            <patient_1>/
                (either Plan1/ and Plan2/ subfolders, OR flat folder linked by DICOM UIDs)
            <patient_2>/
                ...

Physical dose notes:
    - Both RTDOSE files must share the same FrameOfReferenceUID and ImageOrientationPatient.
    - Exact grid match -> direct float64 addition (zero interpolation).
    - Differing origin/spacing/extent -> trilinear resampling onto union bounding box
      at Plan 1's voxel spacing (outside-grid values padded with 0.0 Gy).
    - Boost target metrics are evaluated on Plan 2 alone using Plan 2's own Rx.

Patient identity safety check:
    - RTPLAN/RTDOSE UID mismatches are allowed (e.g., separate TPS exports), but
      PatientName (order-insensitive / omitted-middle-name aware) and PatientID are
      checked across all RTSTRUCT, RTDOSE, and RTPLAN files in the patient folder.
    - Any patient mismatch skips the patient and logs an ERROR in Batch_Log.
"""

from __future__ import annotations

import argparse
import copy
import os
import re
import tempfile
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import numpy as np
import pydicom
from dicompylercore import dvhcalc
from openpyxl import Workbook, load_workbook
from pydicom.uid import ExplicitVRLittleEndian, generate_uid
from scipy.interpolate import RegularGridInterpolator

import extract_dx_vx as base


DEFAULT_DIR = Path(__file__).resolve().parent

SEQ_PLAN_HEADERS = [
    "Patient_Name",
    "Patient_ID",
    "Plan_Role",
] + base.PLAN_HEADERS[2:]


# ---------------------------------------------------------------------------
# Discovery & pairing
# ---------------------------------------------------------------------------

def _scan_patient_dicoms(folder: Path) -> Dict[str, List[Tuple[Path, object]]]:
    """Scan a patient folder recursively and group DICOM headers by Modality."""
    out: Dict[str, List[Tuple[Path, object]]] = {"RTSTRUCT": [], "RTDOSE": [], "RTPLAN": []}
    for root, dirs, filenames in os.walk(folder):
        dirs[:] = sorted(d for d in dirs if d not in base.SKIP_DIRS and not d.startswith("."))
        for fname in sorted(filenames):
            fpath = Path(root) / fname
            if fpath.suffix.lower() in base.NON_DICOM_EXTS or fname.startswith("."):
                continue
            try:
                ds = pydicom.dcmread(str(fpath), stop_before_pixels=True, force=True)
            except Exception:
                continue
            mod = str(getattr(ds, "Modality", "")).upper()
            if mod in out:
                out[mod].append((fpath, ds))
    for k in out:
        out[k].sort(key=lambda item: base.natural_sort_key(str(item[0])))
    return out


def discover_boost_patient_folders(root: Path) -> List[Path]:
    """Discover patient folders containing 2 (or more) RTDOSE files.

    Handles both:
      <root>/<any_cohort>/<patient>/Plan1 + Plan2
      <root>/<any_cohort>/<patient>/ (flat with 2 RTDOSE files)
    """
    candidates: List[Path] = []

    def _walk(d: Path) -> None:
        if not d.is_dir() or d.name in base.SKIP_DIRS or d.name.startswith("."):
            return
        dicoms = _scan_patient_dicoms(d)
        subdirs = sorted(
            (p for p in d.iterdir() if p.is_dir() and p.name not in base.SKIP_DIRS and not p.name.startswith(".")),
            key=lambda p: base.natural_sort_key(p.name),
        )
        # Direct flat patient folder: has RTDOSE directly inside it.
        direct_doses = [p for p, _ in dicoms["RTDOSE"] if p.parent == d]
        if len(direct_doses) >= 2:
            candidates.append(d)
            return
        # Subfolder-per-plan patient folder: immediate subdirs each hold <=1 RTDOSE directly,
        # and together total 2 RTDOSE files.
        if subdirs:
            sub_direct_counts = []
            for s in subdirs:
                s_doses = [p for p, _ in dicoms["RTDOSE"] if p.parent == s]
                sub_direct_counts.append(len(s_doses))
            if sum(sub_direct_counts) == 2 and all(c <= 1 for c in sub_direct_counts):
                candidates.append(d)
                return
            # Otherwise descend (e.g., <root>/<cohort_dir>/<patient_dir>/...).
            for s in subdirs:
                _walk(s)
        elif len(dicoms["RTDOSE"]) > 0:
            candidates.append(d)

    top_subdirs = sorted(
        (p for p in root.iterdir() if p.is_dir() and p.name not in base.SKIP_DIRS and not p.name.startswith(".")),
        key=lambda p: base.natural_sort_key(p.name),
    )
    for sub in top_subdirs:
        _walk(sub)
    return candidates


def _get_for_uid(ds) -> str:
    uid = getattr(ds, "FrameOfReferenceUID", "")
    if uid:
        return str(uid)
    refs = getattr(ds, "ReferencedFrameOfReferenceSequence", [])
    if refs:
        return str(getattr(refs[0], "FrameOfReferenceUID", ""))
    return ""


def _normalize_patient_id(pid: str) -> str:
    return re.sub(r"[\s_-]+", "", str(pid).strip().upper())


def _name_tokens(name: str) -> set:
    return set(re.findall(r"[a-z0-9]+", str(name).replace("^", " ").lower()))


def _patient_fields(ds) -> Tuple[str, str, str]:
    name = str(getattr(ds, "PatientName", "")).strip()
    pid = str(getattr(ds, "PatientID", "")).strip()
    dob = str(getattr(ds, "PatientBirthDate", "")).strip()
    return name, pid, dob


def _format_patient_tag(name: str, pid: str) -> str:
    disp_name = name.replace("^", " ").strip() or "(missing name)"
    disp_id = pid or "(missing ID)"
    return f"{disp_name!r} [ID={disp_id}]"


def verify_patient_identity(pairs: List[dict]) -> List[str]:
    """Verify all RTSTRUCT, RTDOSE, and RTPLAN files belong to the same patient.

    Allows DICOM UID mismatches between RTPLAN and RTDOSE/RTSTRUCT (e.g., separate
    TPS export windows), and tolerates DICOM name reordering or omitted middle names
    (e.g., 'SOLANKI^ILA' vs 'ILA PRAFUL SOLANKI'). Raises ValueError on any mismatch.
    """
    p1 = pairs[0]
    ref_path = p1["rtss_path"]
    ref_ds = p1["rtss_ds"]
    ref_name, ref_pid, ref_dob = _patient_fields(ref_ds)
    ref_id_norm = _normalize_patient_id(ref_pid)
    ref_tokens = _name_tokens(ref_name)
    ref_label = f"Plan1 RTSTRUCT ({ref_path.name})"
    ref_tag = _format_patient_tag(ref_name, ref_pid)

    notes: List[str] = []
    seen_paths = {ref_path}

    items_to_check: List[Tuple[str, Path, object]] = []
    for pair in pairs:
        role = pair["role"]
        for label_mod, path_key, ds_key in (
            ("RTSTRUCT", "rtss_path", "rtss_ds"),
            ("RTDOSE", "rtdose_path", "rtdose_ds"),
            ("RTPLAN", "rtplan_path", "rtplan_ds"),
        ):
            fpath = pair.get(path_key)
            fds = pair.get(ds_key)
            if fpath is None or fds is None or fpath in seen_paths:
                continue
            seen_paths.add(fpath)
            items_to_check.append((f"{role} {label_mod} ({fpath.name})", fpath, fds))

    for label, _fpath, ds in items_to_check:
        name, pid, dob = _patient_fields(ds)
        id_norm = _normalize_patient_id(pid)
        tokens = _name_tokens(name)
        tag = _format_patient_tag(name, pid)

        both_have_id = bool(ref_id_norm and id_norm)
        id_match = both_have_id and (ref_id_norm == id_norm)
        if both_have_id and not id_match:
            raise ValueError(
                f"Patient ID mismatch between {ref_label} {ref_tag} and {label} {tag}."
            )

        if ref_tokens and tokens:
            if tokens == ref_tokens:
                if name.replace("^", " ").strip().lower() != ref_name.replace("^", " ").strip().lower():
                    notes.append(f"{label}: PatientName format/order differs ({tag} vs {ref_tag}); matched.")
            elif (tokens <= ref_tokens or ref_tokens <= tokens) and (
                min(len(tokens), len(ref_tokens)) >= 2 or id_match
            ):
                notes.append(f"{label}: PatientName partial/reordered match ({tag} vs {ref_tag}).")
            else:
                raise ValueError(
                    f"Patient name mismatch between {ref_label} {ref_tag} and {label} {tag}."
                )
        elif id_match:
            notes.append(f"{label}: PatientName missing; matched by PatientID ({ref_pid}).")
        else:
            raise ValueError(
                f"Cannot verify patient identity between {ref_label} {ref_tag} and {label} {tag} "
                "(missing PatientName and no matching PatientID)."
            )

        if ref_dob and dob and re.fullmatch(r"\d{8}", ref_dob) and re.fullmatch(r"\d{8}", dob) and ref_dob != dob:
            notes.append(f"WARNING - {label}: PatientBirthDate differs ({dob} vs {ref_dob}); verify manually.")

    return notes


def _infer_plan_role_hint(path: Path) -> Optional[int]:
    """Return 1 for Primary/Plan1 hints, 2 for Boost/Plan2 hints, else None."""
    txt = str(path.parent.name).lower() + " " + path.name.lower()
    if re.search(r"\b(plan[\s_-]*1|phase[\s_-]*1|p1|primary|initial|wb|whole[\s_-]*breast)\b", txt):
        return 1
    if re.search(r"\b(plan[\s_-]*2|phase[\s_-]*2|p2|boost|seq[\s_-]*boost|tb)\b", txt):
        return 2
    return None


def _plan_sort_key(pair: dict) -> Tuple:
    """Sort so Primary (Plan1) comes first and Boost (Plan2) comes second."""
    hint = _infer_plan_role_hint(pair["rtdose_path"])
    if hint in (1, 2):
        hint_key = hint
    else:
        hint_key = 9
    # If no explicit folder hint, higher Rx = Primary (Plan1), lower Rx = Boost (Plan2).
    rx = pair.get("rx_gy")
    rx_key = -rx if rx is not None else 0.0
    pds = pair.get("rtplan_ds")
    dt_key = (
        str(getattr(pds, "RTPlanDate", getattr(pds, "SeriesDate", "")))
        + str(getattr(pds, "RTPlanTime", getattr(pds, "SeriesTime", "")))
        if pds is not None else ""
    )
    return (hint_key, rx_key, dt_key, base.natural_sort_key(pair["rtdose_path"].name))


def pair_two_plans(patient_dir: Path) -> Tuple[List[dict], List[str]]:
    """Pair the 2 RTDOSE files with their corresponding RTPLAN and RTSTRUCT files."""
    dicoms = _scan_patient_dicoms(patient_dir)
    doses = dicoms["RTDOSE"]
    plans = dicoms["RTPLAN"]
    structs = dicoms["RTSTRUCT"]
    notes: List[str] = []

    if len(doses) != 2:
        raise ValueError(f"Expected exactly 2 RTDOSE files in {patient_dir}, found {len(doses)}.")
    if not structs:
        raise ValueError(f"No RTSTRUCT file found in {patient_dir}.")

    # Build lookup maps for plans and structs
    plan_by_uid = {str(getattr(ds, "SOPInstanceUID", "")): (p, ds) for p, ds in plans if getattr(ds, "SOPInstanceUID", "")}
    struct_by_uid = {str(getattr(ds, "SOPInstanceUID", "")): (p, ds) for p, ds in structs if getattr(ds, "SOPInstanceUID", "")}

    used_plans = set()
    pairs: List[dict] = []

    # 1. Pair each RTDOSE -> RTPLAN
    for dp, dds in doses:
        matched_plan: Optional[Tuple[Path, object]] = None
        ref_uids = [
            str(getattr(r, "ReferencedSOPInstanceUID", ""))
            for r in getattr(dds, "ReferencedRTPlanSequence", [])
        ]
        # Pass 1: exact SOPInstanceUID match
        for uid in ref_uids:
            if uid in plan_by_uid and plan_by_uid[uid][0] not in used_plans:
                matched_plan = plan_by_uid[uid]
                break
        # Pass 2: same subfolder
        if matched_plan is None:
            same_dir_plans = [(p, ds) for p, ds in plans if p.parent == dp.parent and p not in used_plans]
            if len(same_dir_plans) == 1:
                matched_plan = same_dir_plans[0]
                notes.append(f"Paired {dp.name} with {matched_plan[0].name} by subfolder (no UID match).")
        pairs.append({
            "rtdose_path": dp,
            "rtdose_ds": dds,
            "rtplan_path": matched_plan[0] if matched_plan else None,
            "rtplan_ds": matched_plan[1] if matched_plan else None,
        })
        if matched_plan:
            used_plans.add(matched_plan[0])

    # Pass 3: pair any remaining unmatched dose with remaining unmatched plan in order
    remaining_plans = [(p, ds) for p, ds in plans if p not in used_plans]
    for item in pairs:
        if item["rtplan_path"] is None and remaining_plans:
            p, ds = remaining_plans.pop(0)
            item["rtplan_path"] = p
            item["rtplan_ds"] = ds
            notes.append(f"Paired {item['rtdose_path'].name} with {p.name} by fallback order (verify manually).")

    # 2. Pair each plan -> RTSTRUCT
    for item in pairs:
        dp = item["rtdose_path"]
        dds = item["rtdose_ds"]
        pds = item["rtplan_ds"]
        matched_ss: Optional[Tuple[Path, object]] = None

        # Pass 1: RTPLAN.ReferencedStructureSetSequence UID
        if pds is not None:
            for r in getattr(pds, "ReferencedStructureSetSequence", []):
                uid = str(getattr(r, "ReferencedSOPInstanceUID", ""))
                if uid in struct_by_uid:
                    matched_ss = struct_by_uid[uid]
                    break
        # Pass 2: same subfolder as RTDOSE
        if matched_ss is None:
            same_dir_ss = [(p, ds) for p, ds in structs if p.parent == dp.parent]
            if len(same_dir_ss) == 1:
                matched_ss = same_dir_ss[0]
        # Pass 3: single shared RTSTRUCT in patient folder
        if matched_ss is None and len(structs) == 1:
            matched_ss = structs[0]
        # Pass 4: matching FrameOfReferenceUID
        if matched_ss is None:
            d_for = _get_for_uid(dds)
            for_hits = [(p, ds) for p, ds in structs if d_for and _get_for_uid(ds) == d_for]
            if for_hits:
                matched_ss = for_hits[0]
                notes.append(f"Paired {dp.name} with {matched_ss[0].name} by FrameOfReferenceUID.")
        if matched_ss is None:
            matched_ss = structs[0]
            notes.append(f"Paired {dp.name} with {matched_ss[0].name} by fallback (verify manually).")

        item["rtss_path"] = matched_ss[0]
        item["rtss_ds"] = matched_ss[1]

        # Pre-read Rx for Plan1/Plan2 ordering
        rx_gy: Optional[float] = None
        if pds is not None:
            doses_ref = []
            for dr in getattr(pds, "DoseReferenceSequence", []):
                if getattr(dr, "TargetPrescriptionDose", None) not in (None, ""):
                    try:
                        doses_ref.append(float(dr.TargetPrescriptionDose))
                    except ValueError:
                        pass
            if doses_ref:
                rx_gy = max(doses_ref)
        item["rx_gy"] = rx_gy

    # Determine Plan1 vs Plan2 order
    # If hints explicitly conflict or both have hints, sort by hint; otherwise sort by Rx desc.
    h0 = _infer_plan_role_hint(pairs[0]["rtdose_path"])
    h1 = _infer_plan_role_hint(pairs[1]["rtdose_path"])
    if {h0, h1} == {1, 2}:
        pairs.sort(key=lambda it: _infer_plan_role_hint(it["rtdose_path"]))
    else:
        pairs.sort(key=_plan_sort_key)

    pairs[0]["role"] = "Plan1"
    pairs[1]["role"] = "Plan2"
    return pairs, notes


# ---------------------------------------------------------------------------
# 3D Physical Dose Summation
# ---------------------------------------------------------------------------

def _dose_grid_axes(ds) -> Tuple[np.ndarray, np.ndarray, np.ndarray, np.ndarray]:
    """Return (z_mm, y_mm, x_mm, dose_gy) sorted ascending along z."""
    rows = int(ds.Rows)
    cols = int(ds.Columns)
    n_frames = int(getattr(ds, "NumberOfFrames", 1))
    dy, dx = [float(v) for v in ds.PixelSpacing]
    ox, oy, oz = [float(v) for v in ds.ImagePositionPatient]

    if hasattr(ds, "GridFrameOffsetVector"):
        offsets = np.asarray([float(v) for v in ds.GridFrameOffsetVector], dtype=np.float64)
    elif n_frames == 1:
        offsets = np.array([0.0], dtype=np.float64)
    else:
        dz = float(getattr(ds, "SliceThickness", 1.0))
        offsets = np.arange(n_frames, dtype=np.float64) * dz

    z = oz + offsets
    y = oy + np.arange(rows, dtype=np.float64) * dy
    x = ox + np.arange(cols, dtype=np.float64) * dx

    arr = ds.pixel_array.astype(np.float64)
    if arr.ndim == 2:
        arr = arr[np.newaxis, :, :]
    scale = float(getattr(ds, "DoseGridScaling", 1.0))
    unit_factor = 0.01 if str(getattr(ds, "DoseUnits", "GY")).upper() == "CGY" else 1.0
    dose_gy = arr * scale * unit_factor

    if z.size > 1 and z[1] < z[0]:
        order = np.argsort(z)
        z = z[order]
        dose_gy = dose_gy[order, :, :]

    return z, y, x, dose_gy


def _check_axis_aligned_orientation(ds1, ds2) -> None:
    o1 = np.asarray([float(v) for v in getattr(ds1, "ImageOrientationPatient", [1, 0, 0, 0, 1, 0])], dtype=np.float64)
    o2 = np.asarray([float(v) for v in getattr(ds2, "ImageOrientationPatient", [1, 0, 0, 0, 1, 0])], dtype=np.float64)
    if not np.allclose(o1, o2, atol=1e-4):
        raise ValueError(f"ImageOrientationPatient mismatch between RTDOSE files ({o1.tolist()} vs {o2.tolist()}).")
    expected_axial = np.array([1, 0, 0, 0, 1, 0], dtype=np.float64)
    if not np.allclose(o1, expected_axial, atol=1e-3):
        raise ValueError(f"Non-axial ImageOrientationPatient not supported for resampling: {o1.tolist()}.")


def _build_summed_rtdose_ds(rtdose1_path: Path, rtdose2_path: Path) -> Tuple[object, str, str]:
    """Sum two RTDOSE files voxel-wise in physical Gy and return (out_ds, method, for_status).

    Frees intermediate pixel buffers eagerly to keep peak RAM low (important in browser/Pyodide)
    while preserving full float64 summation precision and uint32 output encoding.
    """
    ds1 = pydicom.dcmread(str(rtdose1_path), force=True)
    ds2 = pydicom.dcmread(str(rtdose2_path), force=True)

    for1 = str(getattr(ds1, "FrameOfReferenceUID", ""))
    for2 = str(getattr(ds2, "FrameOfReferenceUID", ""))
    if for1 and for2 and for1 != for2:
        raise ValueError(
            f"FrameOfReferenceUID mismatch between Plan1 ({for1}) and Plan2 ({for2}). "
            "Cannot sum unregistered dose grids."
        )
    for_status = "MATCH" if (for1 and for2 and for1 == for2) else "MISSING_UID"

    _check_axis_aligned_orientation(ds1, ds2)

    dy1, dx1 = float(ds1.PixelSpacing[0]), float(ds1.PixelSpacing[1])
    slice_thick1 = float(getattr(ds1, "SliceThickness", 1.0))

    z1, y1, x1, d1 = _dose_grid_axes(ds1)
    if "PixelData" in ds1:
        del ds1.PixelData
    if "DVHSequence" in ds1:
        del ds1.DVHSequence
    if "ReferencedRTPlanSequence" in ds1:
        del ds1.ReferencedRTPlanSequence
    out_ds = copy.deepcopy(ds1)
    del ds1

    z2, y2, x2, d2 = _dose_grid_axes(ds2)
    del ds2

    exact_match = (
        d1.shape == d2.shape
        and np.allclose(z1, z2, atol=1e-3)
        and np.allclose(y1, y2, atol=1e-3)
        and np.allclose(x1, x2, atol=1e-3)
    )

    if exact_match:
        z_out, y_out, x_out = z1, y1, x1
        sum_gy = d1
        sum_gy += d2
        del d2
        method = "Exact_Grid_Sum"
    else:
        # Union bounding box at Plan 1's voxel spacing (no clipping of either plan).
        dz = float(np.median(np.diff(z1))) if z1.size > 1 else slice_thick1
        dy, dx = dy1, dx1
        z_min, z_max = min(z1[0], z2[0]), max(z1[-1], z2[-1])
        y_min, y_max = min(y1[0], y2[0]), max(y1[-1], y2[-1])
        x_min, x_max = min(x1[0], x2[0]), max(x1[-1], x2[-1])

        nz = int(round((z_max - z_min) / dz)) + 1 if dz > 0 else 1
        ny = int(round((y_max - y_min) / dy)) + 1
        nx = int(round((x_max - x_min) / dx)) + 1
        z_out = z_min + np.arange(nz, dtype=np.float64) * dz
        y_out = y_min + np.arange(ny, dtype=np.float64) * dy
        x_out = x_min + np.arange(nx, dtype=np.float64) * dx

        # Handle single-slice grids safely
        def _resample(z_src, y_src, x_src, vol_src):
            if (
                vol_src.shape == (nz, ny, nx)
                and np.allclose(z_src, z_out, atol=1e-3)
                and np.allclose(y_src, y_out, atol=1e-3)
                and np.allclose(x_src, x_out, atol=1e-3)
            ):
                return vol_src
            if z_src.size == 1:
                interp2d = RegularGridInterpolator((y_src, x_src), vol_src[0], bounds_error=False, fill_value=0.0)
                yy, xx = np.meshgrid(y_out, x_out, indexing="ij")
                plane = interp2d(np.stack([yy, xx], axis=-1))
                out = np.zeros((nz, ny, nx), dtype=np.float64)
                z_idx = int(np.argmin(np.abs(z_out - z_src[0])))
                out[z_idx] = plane
                return out
            interp = RegularGridInterpolator(
                (z_src, y_src, x_src), vol_src, method="linear", bounds_error=False, fill_value=0.0
            )
            zz, yy, xx = np.meshgrid(z_out, y_out, x_out, indexing="ij")
            pts = np.stack([zz, yy, xx], axis=-1)
            return interp(pts)

        sum_gy = _resample(z1, y1, x1, d1)
        del d1
        r2 = _resample(z2, y2, x2, d2)
        del d2
        sum_gy += r2
        del r2
        method = "Resampled_Grid_Sum"

    # Clamp tiny negative interpolation artifacts to zero
    np.maximum(sum_gy, 0.0, out=sum_gy)

    # Encode as uint32 with maximum precision (sub-nGy)
    max_dose = float(np.max(sum_gy))
    if max_dose > 0:
        grid_scaling = max_dose / float(2**32 - 1)
        sum_gy /= grid_scaling
        np.rint(sum_gy, out=sum_gy)
        pixels = sum_gy.astype(np.uint32)
    else:
        grid_scaling = 1.0
        pixels = np.zeros_like(sum_gy, dtype=np.uint32)
    del sum_gy

    out_ds.SOPInstanceUID = generate_uid()
    if hasattr(out_ds, "file_meta") and out_ds.file_meta is not None:
        out_ds.file_meta.MediaStorageSOPInstanceUID = out_ds.SOPInstanceUID
        out_ds.file_meta.TransferSyntaxUID = ExplicitVRLittleEndian
    out_ds.is_little_endian = True
    out_ds.is_implicit_VR = False

    out_ds.DoseUnits = "GY"
    out_ds.DoseSummationType = "PLAN_SUM"
    out_ds.DoseGridScaling = float(f"{grid_scaling:.12g}")
    out_ds.Rows = int(pixels.shape[1])
    out_ds.Columns = int(pixels.shape[2])
    out_ds.NumberOfFrames = int(pixels.shape[0])
    out_ds.PixelSpacing = [
        float(y_out[1] - y_out[0]) if y_out.size > 1 else dy1,
        float(x_out[1] - x_out[0]) if x_out.size > 1 else dx1,
    ]
    out_ds.ImagePositionPatient = [float(x_out[0]), float(y_out[0]), float(z_out[0])]
    out_ds.GridFrameOffsetVector = [float(z - z_out[0]) for z in z_out]
    if z_out.size > 1:
        out_ds.SliceThickness = float(abs(z_out[1] - z_out[0]))

    out_ds.SamplesPerPixel = 1
    out_ds.PhotometricInterpretation = "MONOCHROME2"
    out_ds.BitsAllocated = 32
    out_ds.BitsStored = 32
    out_ds.HighBit = 31
    out_ds.PixelRepresentation = 0
    out_ds.PixelData = pixels.tobytes()
    del pixels

    return out_ds, method, for_status


def sum_two_rtdose(rtdose1_path: Path, rtdose2_path: Path, out_dcm_path: Path) -> Tuple[str, str]:
    """Sum two RTDOSE files voxel-wise in physical Gy and save temporary summed RTDOSE.

    Returns:
        (sum_method, frame_of_ref_status)
    """
    out_ds, method, for_status = _build_summed_rtdose_ds(rtdose1_path, rtdose2_path)
    out_ds.save_as(str(out_dcm_path), write_like_original=False)
    return method, for_status


def _dvh_from_dvhcalc(rtss_src, rtdose_src, roi_num: int) -> dict:
    s_arg = str(rtss_src) if isinstance(rtss_src, (str, Path)) else rtss_src
    d_arg = str(rtdose_src) if isinstance(rtdose_src, (str, Path)) else rtdose_src
    dvh = dvhcalc.get_dvh(s_arg, d_arg, roi_num)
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
        "source": "3D_Sum_dvhcalc",
    }


# ---------------------------------------------------------------------------
# Per-patient extraction
# ---------------------------------------------------------------------------

def extract_boost_patient(
    patient_dir: Path,
    oar_requests: List[Tuple[str, List[str]]],
    target_requests: List[Tuple[str, Optional[float], List[str]]],
    default_rx_gy: Optional[float],
    norm_to_canonical: Dict[str, str],
    canonical_aliases: Dict[str, List[str]],
    folder_label: str,
) -> Tuple[List, List[List], List[List], dict]:
    """Process one sequential-boost patient (2 plans + summed OARs)."""
    pairs, pair_notes = pair_two_plans(patient_dir)
    notes = list(pair_notes)

    p1, p2 = pairs[0], pairs[1]
    rtss1_ds = p1["rtss_ds"]
    rtss2_ds = p2["rtss_ds"]

    patient_name = str(
        getattr(rtss1_ds, "PatientName", getattr(p1["rtdose_ds"], "PatientName", ""))
    ).replace("^", " ").strip()
    patient_id = str(
        getattr(rtss1_ds, "PatientID", getattr(p1["rtdose_ds"], "PatientID", ""))
    ).strip()

    print(f"Patient: {patient_name} (ID: {patient_id})  [Folder: {folder_label}]")
    print(f"  Plan1: {p1['rtdose_path'].name} | RTPLAN={p1['rtplan_path'].name if p1['rtplan_path'] else '(missing)'} | RTSTRUCT={p1['rtss_path'].name}")
    print(f"  Plan2: {p2['rtdose_path'].name} | RTPLAN={p2['rtplan_path'].name if p2['rtplan_path'] else '(missing)'} | RTSTRUCT={p2['rtss_path'].name}")

    # Fail fast if any RTSTRUCT/RTDOSE/RTPLAN belongs to a different patient.
    id_notes = verify_patient_identity(pairs)
    notes.extend(id_notes)
    for note in id_notes:
        print(f"  [IDENTITY] {note}")

    # Fail fast on unregistered dose grids before running slow Target/OAR DVH calculations.
    for1 = str(getattr(p1["rtdose_ds"], "FrameOfReferenceUID", ""))
    for2 = str(getattr(p2["rtdose_ds"], "FrameOfReferenceUID", ""))
    if for1 and for2 and for1 != for2:
        raise ValueError(
            f"FrameOfReferenceUID mismatch between Plan1 ({for1}) and Plan2 ({for2}). "
            "Cannot sum unregistered dose grids."
        )

    plan_rows: List[List] = []
    target_rows: List[List] = []
    target_matches_by_role: Dict[str, List[str]] = {"Plan1": [], "Plan2": []}
    target_missing_by_role: Dict[str, List[str]] = {"Plan1": [], "Plan2": []}
    plan_contexts: Dict[str, dict] = {}

    # 1. Individual Plan extraction
    for pair in pairs:
        role = pair["role"]
        plan_info: Optional[dict] = None
        plan_label = ""
        plan_rx = pair.get("rx_gy")

        print(f"  [{role} - Plan]")
        if pair["rtplan_path"] is not None:
            try:
                plan_info, p_notes = base.extract_rtplan_metrics(pair["rtplan_path"])
                plan_label = plan_info.get("Plan_Label") or ""
                if plan_info.get("Prescription_Dose (Gy)") is not None:
                    plan_rx = plan_info["Prescription_Dose (Gy)"]
                notes.extend(f"{role}: {n}" for n in p_notes)
                plan_rows.append([patient_name, patient_id, role] + [plan_info.get(k) for k in base.PLAN_HEADERS[2:]])
                print(
                    f"    Label={plan_label!r}, Tech={plan_info.get('Technique')}, "
                    f"Rx={plan_rx} Gy, Fx={plan_info.get('Number_of_Fractions')}, "
                    f"BOT={plan_info.get('Total_BOT (s)')} s, MF={plan_info.get('Total_MF')}"
                )
            except Exception as exc:
                notes.append(f"{role} RTPLAN error: {exc}")
                plan_rows.append([patient_name, patient_id, role] + [None] * (len(base.PLAN_HEADERS) - 2))
                print(f"    [ERROR] RTPLAN parse failed: {exc}")
        else:
            notes.append(f"{role}: RTPLAN missing")
            plan_rows.append([patient_name, patient_id, role] + [None] * (len(base.PLAN_HEADERS) - 2))
            print("    (RTPLAN missing)")

        plan_contexts[role] = {
            "pair": pair,
            "plan_rx": plan_rx if plan_rx is not None else default_rx_gy,
            "loaded": False,
        }

    # 1b. Single-row Target extraction: PTV_boost -> Plan2, all other targets -> Plan1
    if target_requests:
        print("  [Target - 1 row per patient: PTV_boost from Plan2, others from Plan1]")
        t_row: List = [patient_name, patient_id]

        def _ensure_ctx(role_key: str) -> dict:
            ctx = plan_contexts[role_key]
            if not ctx["loaded"]:
                pr = ctx["pair"]
                rtss_full = pydicom.dcmread(str(pr["rtss_path"]), force=True)
                rtdose_hdr = pydicom.dcmread(str(pr["rtdose_path"]), stop_before_pixels=True, force=True)
                roi_names = {int(r.ROINumber): str(r.ROIName) for r in getattr(rtss_full, "StructureSetROISequence", [])}
                dvhs = base.parse_embedded_dvh(rtdose_hdr)
                body_num, body_name = base.find_body_roi(rtss_full, roi_names)
                body_dvh: Optional[dict] = None
                if body_num is not None:
                    body_dvh = base._get_or_calc_dvh(dvhs, body_num, body_name, pr["rtss_path"], pr["rtdose_path"])
                ctx["roi_names"] = roi_names
                ctx["dvhs"] = dvhs
                ctx["body_dvh"] = body_dvh
                ctx["loaded"] = True
            return ctx

        for voi_name, target_rx, metrics in target_requests:
            is_boost = "boost" in base.normalize_name(voi_name)
            role = "Plan2" if is_boost else "Plan1"
            ctx = _ensure_ctx(role)
            pr = ctx["pair"]
            rx_gy = target_rx if target_rx is not None else ctx["plan_rx"]
            rx_disp_str = f"{rx_gy:g} Gy" if rx_gy is not None else "MISSING"

            roi_num, matched_name = base.match_roi(voi_name, ctx["roi_names"], norm_to_canonical, canonical_aliases)
            if roi_num is None:
                print(f"    {voi_name!r} ({role}) -> NOT FOUND (blank)")
                target_missing_by_role[role].append(voi_name)
                t_row.extend([None] * len(metrics))
                continue

            dvh = base._get_or_calc_dvh(ctx["dvhs"], roi_num, matched_name, pr["rtss_path"], pr["rtdose_path"])
            target_matches_by_role[role].append(f"{voi_name}->{matched_name} (Rx={rx_disp_str})")
            print(f"    {voi_name!r} ({role}) -> [{roi_num}] {matched_name!r} (Rx={rx_disp_str})")
            for metric in metrics:
                val, unit, note = base.compute_target_metric(dvh, metric, rx_gy, ctx["body_dvh"])
                if note:
                    notes.append(f"{role}.{voi_name}.{metric}: {note}")
                rounded = round(val, 4) if val is not None else None
                t_row.append(rounded)
                val_disp = f"{rounded:.3f}" if (rounded is not None and not unit) else (f"{rounded:.2f} {unit}" if rounded is not None else "N/A")
                print(f"        {metric}: {val_disp}")
        target_rows.append(t_row)

    # 2. Summed 3D Physical Dose -> OAR_Sum
    oar_row: List = [patient_name, patient_id]
    oar_matches: List[str] = []
    oar_missing: List[str] = []
    sum_method = ""
    for_status = ""
    oar_rtss_used = ""

    print("  [OAR_Sum - 3D Physical Dose Sum]")
    sum_ds, sum_method, for_status = _build_summed_rtdose_ds(p1["rtdose_path"], p2["rtdose_path"])
    print(f"    Sum method: {sum_method} | FrameOfReference: {for_status}")

    # Prefer Plan1 RTSTRUCT; fall back to Plan2 RTSTRUCT for any OAR missing from Plan1
    rtss1_full = pydicom.dcmread(str(p1["rtss_path"]), force=True)
    rois1 = {int(r.ROINumber): str(r.ROIName) for r in getattr(rtss1_full, "StructureSetROISequence", [])}
    same_ss = p1["rtss_path"] == p2["rtss_path"]
    rtss2_full = rtss1_full if same_ss else pydicom.dcmread(str(p2["rtss_path"]), force=True)
    rois2 = rois1 if same_ss else {
        int(r.ROINumber): str(r.ROIName)
        for r in getattr(rtss2_full, "StructureSetROISequence", [])
    }
    oar_rtss_used = p1["rtss_path"].name

    for voi_name, metrics in oar_requests:
        roi_num, matched_name = base.match_roi(voi_name, rois1, norm_to_canonical, canonical_aliases)
        ss_ds_for_roi = rtss1_full
        if roi_num is None and not same_ss:
            roi_num, matched_name = base.match_roi(voi_name, rois2, norm_to_canonical, canonical_aliases)
            if roi_num is not None:
                ss_ds_for_roi = rtss2_full
                notes.append(f"OAR {voi_name!r} taken from Plan2 RTSTRUCT ({p2['rtss_path'].name}).")

        if roi_num is None:
            print(f"    {voi_name!r} -> NOT FOUND (blank)")
            oar_missing.append(voi_name)
            oar_row.extend([None] * len(metrics))
            continue

        dvh = _dvh_from_dvhcalc(ss_ds_for_roi, sum_ds, roi_num)
        oar_matches.append(f"{voi_name}->{matched_name}")
        print(f"    {voi_name!r} -> [{roi_num}] {matched_name!r} (vol={dvh['total_vol']:.2f} cc, Dmean={dvh['mean_gy']:.2f} Gy, Dmax={dvh['max_gy']:.2f} Gy)")
        for metric in metrics:
            val, unit = base.compute_oar_metric(dvh, metric)
            rounded = round(val, 4) if val is not None else None
            oar_row.append(rounded)
            print(f"        {metric}: {rounded:.2f} {unit}" if rounded is not None else f"        {metric}: N/A")

    del sum_ds, rtss1_full, rtss2_full

    missing_parts = []
    if oar_missing:
        missing_parts.append(f"OAR: {', '.join(oar_missing)}")
    if target_missing_by_role["Plan1"]:
        missing_parts.append(f"Plan1 Target: {', '.join(target_missing_by_role['Plan1'])}")
    if target_missing_by_role["Plan2"]:
        missing_parts.append(f"Plan2 Target: {', '.join(target_missing_by_role['Plan2'])}")
    status = "OK" if not missing_parts else f"OK (missing {'; '.join(missing_parts)})"
    log_entry = {
        "Patient_Folder": folder_label,
        "Patient_Name": patient_name,
        "Patient_ID": patient_id,
        "Plan1_Files": f"{p1['rtdose_path'].name} | {p1['rtplan_path'].name if p1['rtplan_path'] else 'NO_PLAN'} | {p1['rtss_path'].name}",
        "Plan2_Files": f"{p2['rtdose_path'].name} | {p2['rtplan_path'].name if p2['rtplan_path'] else 'NO_PLAN'} | {p2['rtss_path'].name}",
        "OAR_RTSTRUCT": oar_rtss_used,
        "FrameOfRef_Match": for_status,
        "Sum_Method": sum_method,
        "OAR_Matches": "; ".join(oar_matches),
        "OAR_Missing": "; ".join(oar_missing),
        "Plan1_Target_Matches": "; ".join(target_matches_by_role["Plan1"]),
        "Plan2_Target_Matches": "; ".join(target_matches_by_role["Plan2"]),
        "Status": status,
        "Notes": "; ".join(dict.fromkeys(notes)),
    }
    return oar_row, plan_rows, target_rows, log_entry


# ---------------------------------------------------------------------------
# Excel export
# ---------------------------------------------------------------------------

def build_seq_target_headers(
    target_requests: List[Tuple[str, Optional[float], List[str]]]
) -> Tuple[List[str], set]:
    headers = ["Patient_Name", "Patient_ID"]
    index_cols = set()
    for voi_name, _rx, metrics in target_requests:
        for metric in metrics:
            unit = base.infer_target_unit(metric)
            headers.append(base.format_header(voi_name, metric, unit))
            if metric.strip().lower() in ("hi", "homogeneityindex", "ci", "paddickci", "conformityindex"):
                index_cols.add(len(headers))
    return headers, index_cols


def write_seq_workbook(
    out_path: Path,
    oar_headers: List[str],
    oar_rows: List[List],
    plan_rows: List[List],
    target_headers: Optional[List[str]],
    target_rows: List[List],
    target_index_cols: set,
    log_entries: List[dict],
) -> None:
    log_headers = [
        "Patient_Folder", "Patient_Name", "Patient_ID",
        "Plan1_Files", "Plan2_Files", "OAR_RTSTRUCT",
        "FrameOfRef_Match", "Sum_Method",
        "OAR_Matches", "OAR_Missing",
        "Plan1_Target_Matches", "Plan2_Target_Matches",
        "Status", "Notes",
    ]

    wb = Workbook()
    ws_oar = wb.active
    ws_oar.title = "OAR_Sum"
    ws_oar.append(oar_headers)
    for row in oar_rows:
        ws_oar.append(row)

    ws_plan = wb.create_sheet("Plan")
    ws_plan.append(SEQ_PLAN_HEADERS)
    for row in plan_rows:
        ws_plan.append(row)

    ws_target = None
    if target_headers:
        ws_target = wb.create_sheet("Target")
        ws_target.append(target_headers)
        for row in target_rows:
            ws_target.append(row)

    ws_log = wb.create_sheet("Batch_Log")
    ws_log.append(log_headers)
    for entry in log_entries:
        ws_log.append([entry.get(k, "") for k in log_headers])

    base._style_sheet(
        ws_oar,
        freeze_cell="C2",
        numeric_cols=set(range(3, len(oar_headers) + 1)),
    )

    plan_col_formats = {}
    for i, h in enumerate(SEQ_PLAN_HEADERS, start=1):
        if h == "Number_of_Fractions":
            plan_col_formats[i] = "0"
        elif h in ("Pitch", "Total_MF"):
            plan_col_formats[i] = "0.000"
        elif h == "Approx_MU":
            plan_col_formats[i] = "0.0"
    base._style_sheet(
        ws_plan,
        freeze_cell="D2",
        numeric_cols=set(range(6, len(SEQ_PLAN_HEADERS) + 1)),
        col_formats=plan_col_formats,
    )

    if ws_target is not None:
        base._style_sheet(
            ws_target,
            freeze_cell="C2",
            numeric_cols=set(range(3, len(target_headers) + 1)),
            index_cols=target_index_cols,
        )

    base._style_sheet(ws_log, freeze_cell="B2")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_path))


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def main() -> None:
    parser = argparse.ArgumentParser(
        description=(
            "Batch-extract sequential boost studies: Plan & Target metrics per plan, "
            "OAR metrics from voxel-wise 3D physical dose sum (RTDOSE_1 + RTDOSE_2)."
        )
    )
    parser.add_argument(
        "--parent",
        type=Path,
        default=DEFAULT_DIR,
        help="Parent folder containing DX_VX, Target (optional), VOI_map, and patient folders",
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
        help="Fallback Rx (Gy) only if a plan's RTPLAN has no TargetPrescriptionDose",
    )
    parser.add_argument("--out", type=Path, default=None, help="Output Excel .xlsx file path")
    args = parser.parse_args()

    parent_dir = args.parent.resolve()
    dx_vx_path = args.dx_vx or base.find_config_file(
        parent_dir,
        preferred_names=["DX_VX.txt", "Dx-VX.txt", "dx_vx.txt", "dx-vx.txt"],
        pattern=r"dx[\s_-]*vx",
        label="DX_VX",
        required=True,
    )
    target_path = args.target or base.find_config_file(
        parent_dir,
        preferred_names=["Target.txt", "target.txt", "Targets.txt", "targets.txt", "PTV.txt"],
        pattern=r"(target|ptv)",
        label="Target",
        required=False,
    )
    voi_map_path = args.voi_map or base.find_config_file(
        parent_dir,
        preferred_names=["VOI_map.txt", "voi_map.txt", "VOI-map.txt"],
        pattern=r"(voi[\s_-]*)?map",
        label="VOI_map",
        required=True,
    )

    print(f"Parent folder: {parent_dir}")
    print(f"OAR file:      {dx_vx_path.name}")
    print(f"Target file:   {target_path.name if target_path else '(none found - OAR_Sum + Plan only)'}")
    print(f"VOI_map file:  {voi_map_path.name}")
    print("Mode:          Sequential Boost (physical 3D RTDOSE_1 + RTDOSE_2 for OAR_Sum; per-plan Plan & Target)")

    norm_to_canonical, canonical_aliases = base.parse_voi_map(voi_map_path)
    oar_requests = base.parse_dx_vx(dx_vx_path)
    target_requests = base.parse_target_spec(target_path) if target_path else []

    oar_headers = base.build_oar_headers(oar_requests)
    target_headers, target_index_cols = (
        build_seq_target_headers(target_requests) if target_requests else (None, set())
    )

    search_root = (args.patients_dir or parent_dir).resolve()
    patient_folders = discover_boost_patient_folders(search_root)
    if not patient_folders:
        raise FileNotFoundError(
            f"No sequential-boost patient folders found under {search_root}"
        )

    print(f"Search root:   {search_root}")
    print(f"Found {len(patient_folders)} patient folder(s).\n")

    oar_rows: List[List] = []
    plan_rows: List[List] = []
    target_rows: List[List] = []
    log_entries: List[dict] = []
    ok_count = 0
    err_count = 0

    for idx, pfolder in enumerate(patient_folders, start=1):
        try:
            rel_label = str(pfolder.relative_to(search_root))
        except ValueError:
            rel_label = pfolder.name
        print(f"[{idx}/{len(patient_folders)}] Processing folder: {rel_label}")
        try:
            oar_row, p_rows, t_rows, entry = extract_boost_patient(
                pfolder,
                oar_requests,
                target_requests,
                args.rx,
                norm_to_canonical,
                canonical_aliases,
                folder_label=rel_label,
            )
            oar_rows.append(oar_row)
            plan_rows.extend(p_rows)
            target_rows.extend(t_rows)
            log_entries.append(entry)
            ok_count += 1
        except Exception as exc:
            err_count += 1
            err_msg = f"{type(exc).__name__}: {exc}" if str(exc) else type(exc).__name__
            print(f"  [ERROR] Skipped {rel_label}: {err_msg}")
            log_entries.append({
                "Patient_Folder": rel_label,
                "Patient_Name": "",
                "Patient_ID": "",
                "Plan1_Files": "",
                "Plan2_Files": "",
                "OAR_RTSTRUCT": "",
                "FrameOfRef_Match": "",
                "Sum_Method": "",
                "OAR_Matches": "",
                "OAR_Missing": "",
                "Plan1_Target_Matches": "",
                "Plan2_Target_Matches": "",
                "Status": f"ERROR: {err_msg}",
                "Notes": "",
            })
        print("")

    out_path = args.out or (parent_dir / "SeqBoost_batch_output.xlsx")
    write_seq_workbook(
        out_path,
        oar_headers,
        oar_rows,
        plan_rows,
        target_headers,
        target_rows,
        target_index_cols,
        log_entries,
    )
    print(f"Batch complete: {ok_count}/{len(patient_folders)} succeeded, {err_count} failed/skipped.")
    print(f"Saved Excel output to: {out_path}")


if __name__ == "__main__":
    main()
