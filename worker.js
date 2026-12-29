/* Web Worker running Pyodide (WebAssembly Python) with the exact
 * extract_dx_vx.py and extract_seq_boost.py scripts — 100% client-side.
 */
'use strict';

const PYODIDE_VERSION = 'v0.27.7';
const PYODIDE_INDEX_URL = `https://cdn.jsdelivr.net/pyodide/${PYODIDE_VERSION}/full/`;

let pyodide = null;
let initialized = false;

function postStatus(text, stage) {
  self.postMessage({ type: 'status', text: text, stage: stage || '' });
}

function postLog(line) {
  self.postMessage({ type: 'log', text: line });
}

function ensureDir(path) {
  const parts = path.split('/').filter(Boolean);
  let cur = '';
  for (let i = 0; i < parts.length; i++) {
    cur += '/' + parts[i];
    try {
      pyodide.FS.mkdir(cur);
    } catch (_err) {
      // Directory already exists
    }
  }
}

async function initEngine() {
  if (initialized) {
    self.postMessage({ type: 'ready' });
    return;
  }

  postStatus('Downloading Python runtime (Pyodide ' + PYODIDE_VERSION + ', cached after first load)...', 'loading');
  importScripts(PYODIDE_INDEX_URL + 'pyodide.js');

  pyodide = await loadPyodide({
    indexURL: PYODIDE_INDEX_URL,
    stdout: function (line) { postLog(line); },
    stderr: function (line) { postLog('[stderr] ' + line); },
  });

  postStatus('Loading NumPy, SciPy, Matplotlib & micropip...', 'loading');
  await pyodide.loadPackage(['numpy', 'scipy', 'matplotlib', 'six', 'micropip']);

  postStatus('Installing pydicom 2.4.4, openpyxl & dicompyler-core...', 'loading');
  await pyodide.runPythonAsync(`
import os
os.environ.setdefault("MPLBACKEND", "Agg")
import micropip
await micropip.install(["pydicom==2.4.4", "openpyxl==3.1.5"])
await micropip.install(["dicompyler-core==0.5.6"], deps=False)
`);

  postStatus('Loading extract_dx_vx.py & extract_seq_boost.py...', 'loading');
  const [baseResp, seqResp] = await Promise.all([
    fetch('./extract_dx_vx.py', { cache: 'no-store' }),
    fetch('./extract_seq_boost.py', { cache: 'no-store' }),
  ]);
  if (!baseResp.ok) throw new Error('Failed to load extract_dx_vx.py (HTTP ' + baseResp.status + ')');
  if (!seqResp.ok) throw new Error('Failed to load extract_seq_boost.py (HTTP ' + seqResp.status + ')');

  const [baseCode, seqCode] = await Promise.all([baseResp.text(), seqResp.text()]);
  ensureDir('/app');
  ensureDir('/config');
  ensureDir('/work');
  ensureDir('/output');

  pyodide.FS.writeFile('/app/extract_dx_vx.py', baseCode);
  pyodide.FS.writeFile('/app/extract_seq_boost.py', seqCode);

  await pyodide.runPythonAsync(`
import sys, gc, json, shutil
from pathlib import Path
if "/app" not in sys.path:
    sys.path.insert(0, "/app")
import extract_dx_vx as base
import extract_seq_boost as sb

# Shared batch state
_state = {
    "oar_requests": [],
    "target_requests": [],
    "default_rx": None,
    "norm_to_canonical": {},
    "canonical_aliases": {},
    "oar_headers": [],
    "target_headers": None,
    "target_index_cols": set(),
    "oar_rows": [],
    "plan_rows": [],
    "target_rows": [],
    "log_entries": [],
}
`);

  initialized = true;
  postStatus('Python engine ready.', 'ready');
  self.postMessage({ type: 'ready' });
}

function configureBatch(payload) {
  // Clear previous config files
  ['DX_VX.txt', 'VOI_map.txt', 'Target.txt'].forEach(function (name) {
    try { pyodide.FS.unlink('/config/' + name); } catch (_e) {}
  });

  pyodide.FS.writeFile('/config/DX_VX.txt', payload.dxVxText);
  pyodide.FS.writeFile('/config/VOI_map.txt', payload.voiMapText);
  const hasTarget = typeof payload.targetText === 'string' && payload.targetText.length > 0;
  if (hasTarget) {
    pyodide.FS.writeFile('/config/Target.txt', payload.targetText);
  }

  pyodide.globals.set('_js_default_rx', payload.defaultRx === null ? null : Number(payload.defaultRx));
  pyodide.globals.set('_js_has_target', hasTarget);

  const metaJson = pyodide.runPython(`
_norm_to_canonical, _canonical_aliases = base.parse_voi_map(Path("/config/VOI_map.txt"))
_oar_requests = base.parse_dx_vx(Path("/config/DX_VX.txt"))
_target_requests = base.parse_target_spec(Path("/config/Target.txt")) if _js_has_target else []

_oar_headers = base.build_oar_headers(_oar_requests)
_target_headers, _target_index_cols = (
    sb.build_seq_target_headers(_target_requests) if _target_requests else (None, set())
)

_state.update({
    "oar_requests": _oar_requests,
    "target_requests": _target_requests,
    "default_rx": _js_default_rx,
    "norm_to_canonical": _norm_to_canonical,
    "canonical_aliases": _canonical_aliases,
    "oar_headers": _oar_headers,
    "target_headers": _target_headers,
    "target_index_cols": _target_index_cols,
    "oar_rows": [],
    "plan_rows": [],
    "target_rows": [],
    "log_entries": [],
})

_log_headers = [
    "Patient_Folder", "Patient_Name", "Patient_ID",
    "Plan1_Files", "Plan2_Files", "OAR_RTSTRUCT",
    "FrameOfRef_Match", "Sum_Method",
    "OAR_Matches", "OAR_Missing",
    "Plan1_Target_Matches", "Plan2_Target_Matches",
    "Status", "Notes",
]

json.dumps({
    "oarHeaders": _oar_headers,
    "planHeaders": list(sb.SEQ_PLAN_HEADERS),
    "targetHeaders": _target_headers,
    "targetIndexCols": sorted(list(_target_index_cols)),
    "logHeaders": _log_headers,
    "oarCount": len(_oar_requests),
    "targetCount": len(_target_requests),
})
`);

  self.postMessage({ type: 'configured', meta: JSON.parse(metaJson) });
}

function processPatient(payload) {
  const folderLabel = payload.folderLabel;
  const files = payload.files;
  const patientRoot = '/work/patient';

  // Ensure clean workspace before writing
  pyodide.runPython(`
if Path("/work/patient").exists():
    shutil.rmtree("/work/patient", ignore_errors=True)
Path("/work/patient").mkdir(parents=True, exist_ok=True)
`);

  for (let i = 0; i < files.length; i++) {
    const f = files[i];
    const relParts = f.relPath.split('/').filter(Boolean);
    const fullPath = patientRoot + '/' + relParts.join('/');
    if (relParts.length > 1) {
      ensureDir(patientRoot + '/' + relParts.slice(0, -1).join('/'));
    }
    pyodide.FS.writeFile(fullPath, new Uint8Array(f.buffer));
    f.buffer = null; // Release JS reference immediately
  }

  pyodide.globals.set('_js_folder_label', folderLabel);
  pyodide.globals.set('_js_index', payload.index);
  pyodide.globals.set('_js_total', payload.total);

  const resJson = pyodide.runPython(`
_res = None
try:
    print(f"[{_js_index}/{_js_total}] Processing folder: {_js_folder_label}")
    _oar_row, _p_rows, _t_rows, _entry = sb.extract_boost_patient(
        Path("/work/patient"),
        _state["oar_requests"],
        _state["target_requests"],
        _state["default_rx"],
        _state["norm_to_canonical"],
        _state["canonical_aliases"],
        folder_label=_js_folder_label,
    )
    _state["oar_rows"].append(_oar_row)
    _state["plan_rows"].extend(_p_rows)
    _state["target_rows"].extend(_t_rows)
    _state["log_entries"].append(_entry)
    print("")
    _res = {
        "ok": True,
        "oarRow": _oar_row,
        "planRows": _p_rows,
        "targetRows": _t_rows,
        "logEntry": _entry,
    }
except Exception as _exc:
    _err_msg = f"{type(_exc).__name__}: {_exc}" if str(_exc) else type(_exc).__name__
    print(f"  [ERROR] Skipped {_js_folder_label}: {_err_msg}\\n")
    _entry = {
        "Patient_Folder": _js_folder_label,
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
        "Status": f"ERROR: {_err_msg}",
        "Notes": "",
    }
    _state["log_entries"].append(_entry)
    _res = {
        "ok": False,
        "error": _err_msg,
        "logEntry": _entry,
    }
finally:
    if Path("/work/patient").exists():
        shutil.rmtree("/work/patient", ignore_errors=True)
    gc.collect()

json.dumps(_res)
`);

  self.postMessage({ type: 'patient_done', result: JSON.parse(resJson) });
}

function finalizeWorkbook() {
  pyodide.runPython(`
_out_path = Path("/output/SeqBoost_batch_output.xlsx")
sb.write_seq_workbook(
    _out_path,
    _state["oar_headers"],
    _state["oar_rows"],
    _state["plan_rows"],
    _state["target_headers"],
    _state["target_rows"],
    _state["target_index_cols"],
    _state["log_entries"],
)
`);
  const rawBytes = pyodide.FS.readFile('/output/SeqBoost_batch_output.xlsx');
  // Copy into a standalone ArrayBuffer so we can transfer it cleanly without detaching WASM memory
  const copy = new Uint8Array(rawBytes.length);
  copy.set(rawBytes);
  try { pyodide.FS.unlink('/output/SeqBoost_batch_output.xlsx'); } catch (_e) {}

  self.postMessage({ type: 'workbook_ready', buffer: copy.buffer }, [copy.buffer]);
}

self.addEventListener('message', async function (evt) {
  const msg = evt.data || {};
  try {
    if (msg.type === 'init') {
      await initEngine();
    } else if (msg.type === 'configure') {
      configureBatch(msg);
    } else if (msg.type === 'process_patient') {
      processPatient(msg);
    } else if (msg.type === 'finalize') {
      finalizeWorkbook();
    }
  } catch (err) {
    self.postMessage({
      type: 'error',
      stage: msg.type || '',
      message: err && err.message ? err.message : String(err),
    });
  }
});
