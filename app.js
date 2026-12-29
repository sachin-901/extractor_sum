/* Main-thread controller for Sequential Boost DVH Extractor (Pyodide Web Worker).
 * Handles folder scanning (header-only Modality sniff), patient discovery matching
 * extract_seq_boost.discover_boost_patient_folders, streaming 1 patient at a time
 * to worker.js, preview rendering, and exact openpyxl Excel download.
 */
(function () {
  'use strict';

  const SKIP_DIRS = new Set(['__pycache__', '.git', '.venv', 'venv', '.idea', '.vscode']);
  const NON_DICOM_EXTS = new Set([
    '.txt', '.md', '.csv', '.tsv', '.xlsx', '.xls', '.xlsm',
    '.py', '.pyc', '.js', '.css', '.html', '.json', '.yaml', '.yml', '.xml',
    '.pdf', '.doc', '.docx', '.png', '.jpg', '.jpeg', '.bmp', '.zip', '.7z', '.rar',
  ]);
  const LONG_LENGTH_VRS = new Set(['OB', 'OD', 'OF', 'OL', 'OV', 'OW', 'SQ', 'SV', 'UC', 'UN', 'UR', 'UT', 'UV']);
  const KNOWN_SQ_TAGS = new Set(['30040050', '30060010', '30060020', '300c0002', '300c0060']);

  const folderInput = document.getElementById('folderInput');
  const folderSummary = document.getElementById('folderSummary');
  const enginePill = document.getElementById('enginePill');
  const configPills = document.getElementById('configPills');
  const patientPreview = document.getElementById('patientPreview');
  const dxVxOverride = document.getElementById('dxVxOverride');
  const voiMapOverride = document.getElementById('voiMapOverride');
  const targetOverride = document.getElementById('targetOverride');
  const rxInput = document.getElementById('rxInput');
  const runBtn = document.getElementById('runBtn');
  const cancelBtn = document.getElementById('cancelBtn');
  const downloadBtn = document.getElementById('downloadBtn');
  const downloadCsvBtn = document.getElementById('downloadCsvBtn');
  const progressWrap = document.getElementById('progressWrap');
  const progressFill = document.getElementById('progressFill');
  const progressText = document.getElementById('progressText');
  const errorBox = document.getElementById('errorBox');
  const resultsCard = document.getElementById('resultsCard');
  const resultsSummary = document.getElementById('resultsSummary');
  const tabsEl = document.getElementById('tabs');
  const previewTable = document.getElementById('previewTable');
  const logBox = document.getElementById('logBox');

  let state = {
    allFiles: [],
    parentRootName: '',
    dxVxFile: null,
    voiMapFile: null,
    targetFile: null,
    patientGroups: [],
    worker: null,
    workerReady: false,
    running: false,
    workbookBuffer: null,
    result: null,
    activeSheet: 'OAR_Sum',
    logs: [],
  };

  function showError(msg) {
    if (!msg) {
      errorBox.classList.add('hidden');
      errorBox.textContent = '';
      return;
    }
    errorBox.textContent = msg;
    errorBox.classList.remove('hidden');
  }

  function setEnginePill(text, cls) {
    enginePill.textContent = text;
    enginePill.className = 'pill' + (cls ? ' ' + cls : '');
  }

  function appendLog(line) {
    state.logs.push(line);
    logBox.textContent = state.logs.join('\n');
    logBox.scrollTop = logBox.scrollHeight;
  }

  function naturalCompare(a, b) {
    const pa = String(a).split(/(\d+)/);
    const pb = String(b).split(/(\d+)/);
    const len = Math.max(pa.length, pb.length);
    for (let i = 0; i < len; i++) {
      if (i >= pa.length) return -1;
      if (i >= pb.length) return 1;
      const sa = pa[i], sb = pb[i];
      const na = /^\d+$/.test(sa), nb = /^\d+$/.test(sb);
      if (na && nb) {
        const diff = Number(sa) - Number(sb);
        if (diff !== 0) return diff;
      } else {
        const la = sa.toLowerCase(), lb = sb.toLowerCase();
        if (la < lb) return -1;
        if (la > lb) return 1;
      }
    }
    return 0;
  }

  function fileExt(name) {
    const i = name.lastIndexOf('.');
    return i === -1 ? '' : name.slice(i).toLowerCase();
  }

  function relPathOf(file) {
    return (file.webkitRelativePath || file.name).replace(/\\/g, '/');
  }

  function dirOf(relPath) {
    const i = relPath.lastIndexOf('/');
    return i === -1 ? '' : relPath.slice(0, i);
  }

  function isSkippedPath(relPath) {
    const parts = relPath.split('/');
    for (let i = 0; i < parts.length; i++) {
      const p = parts[i];
      if (!p) continue;
      if (p.startsWith('.') || SKIP_DIRS.has(p)) return true;
    }
    return false;
  }

  function findConfigFile(rootFiles, preferredNames, regex) {
    for (let i = 0; i < preferredNames.length; i++) {
      const target = preferredNames[i].toLowerCase();
      const hit = rootFiles.find(function (f) { return f.name.toLowerCase() === target; });
      if (hit) return hit;
    }
    const candidates = rootFiles.filter(function (f) {
      const ext = fileExt(f.name);
      if (ext !== '.txt' && ext !== '') return false;
      const stem = ext ? f.name.slice(0, -ext.length) : f.name;
      return regex.test(stem);
    });
    candidates.sort(function (a, b) { return naturalCompare(a.name, b.name); });
    return candidates.length === 1 ? candidates[0] : (candidates.length > 1 ? { ambiguous: candidates } : null);
  }

  // Fast header-only DICOM Modality reader (reads first 64 KB only; never loads PixelData)
  async function sniffDicomModality(file) {
    const ext = fileExt(file.name);
    if (NON_DICOM_EXTS.has(ext) || file.name.startsWith('.') || file.size < 132) return null;
    try {
      const buf = await file.slice(0, 65536).arrayBuffer();
      const bytes = new Uint8Array(buf);
      const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
      const len = bytes.length;
      const decoder = new TextDecoder('latin1');

      let pos = 0;
      let implicitVR = true;
      let metaEnd = 0;

      if (len >= 132 &&
          bytes[128] === 0x44 && bytes[129] === 0x49 &&
          bytes[130] === 0x43 && bytes[131] === 0x4d) {
        pos = 132;
        while (pos + 8 <= len) {
          const g = view.getUint16(pos, true);
          const e = view.getUint16(pos + 2, true);
          if (g !== 0x0002) break;
          const vr = String.fromCharCode(bytes[pos + 4], bytes[pos + 5]);
          let valLen, hdrLen;
          if (LONG_LENGTH_VRS.has(vr)) {
            if (pos + 12 > len) return null;
            valLen = view.getUint32(pos + 8, true);
            hdrLen = 12;
          } else {
            valLen = view.getUint16(pos + 6, true);
            hdrLen = 8;
          }
          if (g === 0x0002 && e === 0x0000 && valLen === 4 && pos + hdrLen + 4 <= len) {
            const grpLen = view.getUint32(pos + hdrLen, true);
            metaEnd = pos + hdrLen + 4 + grpLen;
          }
          if (g === 0x0002 && e === 0x0010 && pos + hdrLen + valLen <= len) {
            const ts = decoder.decode(bytes.subarray(pos + hdrLen, pos + hdrLen + valLen)).replace(/[\x00 ]+$/g, '');
            implicitVR = (ts === '1.2.840.10008.1.2');
          }
          pos += hdrLen + valLen;
          if (metaEnd && pos >= metaEnd) break;
        }
      }

      // Scan group 0008 for (0008,0060) Modality
      while (pos + 8 <= len) {
        const g = view.getUint16(pos, true);
        const e = view.getUint16(pos + 2, true);
        if (g > 0x0008) break;
        let hdrLen = 8, valLen = 0, vr = '';
        if (!implicitVR) {
          const c1 = bytes[pos + 4], c2 = bytes[pos + 5];
          if (c1 >= 65 && c1 <= 90 && c2 >= 65 && c2 <= 90) {
            vr = String.fromCharCode(c1, c2);
            if (LONG_LENGTH_VRS.has(vr)) {
              if (pos + 12 > len) break;
              valLen = view.getUint32(pos + 8, true);
              hdrLen = 12;
            } else {
              valLen = view.getUint16(pos + 6, true);
              hdrLen = 8;
            }
          } else {
            valLen = view.getUint32(pos + 4, true);
            hdrLen = 8;
          }
        } else {
          valLen = view.getUint32(pos + 4, true);
          hdrLen = 8;
        }

        const key = g.toString(16).padStart(4, '0') + e.toString(16).padStart(4, '0');
        if (valLen === 0xFFFFFFFF || (vr === 'SQ' || (implicitVR && KNOWN_SQ_TAGS.has(key)))) {
          break;
        }
        if (g === 0x0008 && e === 0x0060 && pos + hdrLen + valLen <= len) {
          const mod = decoder.decode(bytes.subarray(pos + hdrLen, pos + hdrLen + valLen))
            .replace(/[\x00 ]+$/g, '').trim().toUpperCase();
          return (mod === 'RTSTRUCT' || mod === 'RTDOSE' || mod === 'RTPLAN') ? mod : null;
        }
        pos += hdrLen + valLen;
      }
      return null;
    } catch (_err) {
      return null;
    }
  }

  // Matches extract_seq_boost.discover_boost_patient_folders logic
  async function discoverBoostPatientGroups(files, rootDir) {
    const dicomEntries = []; // { file, relPath, dir, modality }
    const allDirs = new Set();
    const childrenMap = new Map(); // dir -> Set(childDir)

    function registerDir(d) {
      if (allDirs.has(d)) return;
      allDirs.add(d);
      if (d !== '' && d !== rootDir) {
        const parent = dirOf(d);
        registerDir(parent);
        if (!childrenMap.has(parent)) childrenMap.set(parent, new Set());
        childrenMap.get(parent).add(d);
      }
    }

    const candidates = files.filter(function (f) {
      const rel = relPathOf(f);
      if (isSkippedPath(rel)) return false;
      const ext = fileExt(f.name);
      return !NON_DICOM_EXTS.has(ext) && f.size >= 132;
    });

    progressWrap.style.display = 'block';
    progressFill.style.width = '0%';
    progressText.textContent = 'Scanning DICOM headers (' + candidates.length + ' candidate files)...';

    for (let i = 0; i < candidates.length; i++) {
      const f = candidates[i];
      const mod = await sniffDicomModality(f);
      if (mod) {
        const rel = relPathOf(f);
        const d = dirOf(rel);
        registerDir(d);
        dicomEntries.push({ file: f, relPath: rel, dir: d, modality: mod });
      }
      if (i % 15 === 0 || i === candidates.length - 1) {
        progressFill.style.width = Math.round(((i + 1) / Math.max(1, candidates.length)) * 100) + '%';
      }
    }

    function directCount(d, modality) {
      let c = 0;
      for (let i = 0; i < dicomEntries.length; i++) {
        if (dicomEntries[i].dir === d && dicomEntries[i].modality === modality) c++;
      }
      return c;
    }

    function subdirsOf(d) {
      const s = childrenMap.get(d);
      return s ? Array.from(s).sort(naturalCompare) : [];
    }

    const discovered = [];
    function walk(d) {
      const directDoses = directCount(d, 'RTDOSE');
      const subdirs = subdirsOf(d);
      if (directDoses >= 2) {
        discovered.push(d);
        return;
      }
      if (subdirs.length > 0) {
        const counts = subdirs.map(function (s) { return directCount(s, 'RTDOSE'); });
        const total = counts.reduce(function (a, b) { return a + b; }, 0);
        if (total === 2 && counts.every(function (c) { return c <= 1; })) {
          discovered.push(d);
          return;
        }
        for (let i = 0; i < subdirs.length; i++) {
          walk(subdirs[i]);
        }
      } else if (directDoses > 0) {
        discovered.push(d);
      }
    }

    // Start from rootDir if it directly matches a single patient, else walk top-level subdirs
    const startDir = allDirs.has(rootDir) ? rootDir : '';
    const rootDirect = directCount(startDir, 'RTDOSE');
    const rootSubs = subdirsOf(startDir);
    if (rootDirect >= 2) {
      discovered.push(startDir);
    } else if (rootSubs.length > 0) {
      const counts = rootSubs.map(function (s) { return directCount(s, 'RTDOSE'); });
      const total = counts.reduce(function (a, b) { return a + b; }, 0);
      if (total === 2 && counts.every(function (c) { return c <= 1; })) {
        discovered.push(startDir);
      } else {
        for (let i = 0; i < rootSubs.length; i++) {
          walk(rootSubs[i]);
        }
      }
    } else if (rootDirect > 0) {
      discovered.push(startDir);
    }

    progressWrap.style.display = 'none';

    return discovered.map(function (pDir) {
      const prefix = pDir ? pDir + '/' : '';
      const groupEntries = dicomEntries.filter(function (e) {
        return pDir === '' ? true : (e.dir === pDir || e.dir.startsWith(prefix));
      });
      let label = pDir;
      if (rootDir && pDir === rootDir) {
        label = rootDir;
      } else if (rootDir && pDir.startsWith(rootDir + '/')) {
        label = pDir.slice(rootDir.length + 1);
      }
      return {
        dir: pDir,
        label: label || '(root)',
        entries: groupEntries.map(function (e) {
          return {
            file: e.file,
            relPath: pDir && e.relPath.startsWith(prefix) ? e.relPath.slice(prefix.length) : e.relPath,
            modality: e.modality,
          };
        }),
      };
    });
  }

  function updateConfigUI() {
    const pills = [];
    const addPill = function (label, fileObj, required) {
      if (fileObj && fileObj.ambiguous) {
        pills.push('<span class="pill warn">' + label + ': multiple matches (' +
          fileObj.ambiguous.map(function (f) { return f.name; }).join(', ') + ')</span>');
      } else if (fileObj) {
        pills.push('<span class="pill ok">' + label + ': ' + fileObj.name + '</span>');
      } else if (required) {
        pills.push('<span class="pill warn">' + label + ': not found</span>');
      } else {
        pills.push('<span class="pill">' + label + ': (optional - none)</span>');
      }
    };

    addPill('DX_VX', state.dxVxFile, true);
    addPill('VOI_map', state.voiMapFile, true);
    addPill('Target', state.targetFile, false);
    if (state.patientGroups.length > 0) {
      pills.push('<span class="pill ok">Patients detected: ' + state.patientGroups.length + '</span>');
    } else if (state.allFiles.length > 0) {
      pills.push('<span class="pill warn">No RTDOSE folders found</span>');
    }
    configPills.innerHTML = pills.join('');
    configPills.classList.remove('hidden');

    if (state.patientGroups.length > 0) {
      const names = state.patientGroups.slice(0, 8).map(function (g) {
        const dc = g.entries.filter(function (e) { return e.modality === 'RTDOSE'; }).length;
        const pc = g.entries.filter(function (e) { return e.modality === 'RTPLAN'; }).length;
        const sc = g.entries.filter(function (e) { return e.modality === 'RTSTRUCT'; }).length;
        return g.label + ' (' + dc + ' dose, ' + pc + ' plan, ' + sc + ' rtss)';
      });
      const extra = state.patientGroups.length > 8 ? ' … +' + (state.patientGroups.length - 8) + ' more' : '';
      patientPreview.textContent = 'Folders: ' + names.join(' · ') + extra;
      patientPreview.classList.remove('hidden');
    } else {
      patientPreview.classList.add('hidden');
    }

    const ready = Boolean(
      !state.running &&
      state.patientGroups.length > 0 &&
      state.dxVxFile && !state.dxVxFile.ambiguous &&
      state.voiMapFile && !state.voiMapFile.ambiguous &&
      (!state.targetFile || !state.targetFile.ambiguous)
    );
    runBtn.disabled = !ready;
  }

  folderInput.addEventListener('change', async function () {
    showError('');
    const files = Array.from(folderInput.files || []);
    if (!files.length) return;

    state.allFiles = files;
    const firstRel = relPathOf(files[0]);
    const rootDir = firstRel.indexOf('/') !== -1 ? firstRel.split('/')[0] : '';
    state.parentRootName = rootDir;

    const rootFiles = files.filter(function (f) { return dirOf(relPathOf(f)) === rootDir; });
    if (!dxVxOverride.files.length) {
      state.dxVxFile = findConfigFile(rootFiles, ['DX_VX.txt', 'Dx-VX.txt', 'dx_vx.txt', 'dx-vx.txt'], /dx[\s_-]*vx/i);
    }
    if (!voiMapOverride.files.length) {
      state.voiMapFile = findConfigFile(rootFiles, ['VOI_map.txt', 'voi_map.txt', 'VOI-map.txt'], /(voi[\s_-]*)?map/i);
    }
    if (!targetOverride.files.length) {
      state.targetFile = findConfigFile(rootFiles, ['Target.txt', 'target.txt', 'Targets.txt', 'targets.txt', 'PTV.txt'], /(target|ptv)/i);
    }

    folderSummary.textContent = 'Selected "' + (rootDir || 'folder') + '" (' + files.length + ' files).';
    state.patientGroups = await discoverBoostPatientGroups(files, rootDir);
    updateConfigUI();
  });

  dxVxOverride.addEventListener('change', function () {
    state.dxVxFile = dxVxOverride.files[0] || null;
    updateConfigUI();
  });
  voiMapOverride.addEventListener('change', function () {
    state.voiMapFile = voiMapOverride.files[0] || null;
    updateConfigUI();
  });
  targetOverride.addEventListener('change', function () {
    state.targetFile = targetOverride.files[0] || null;
    updateConfigUI();
  });

  function ensureWorker() {
    if (state.worker) return state.worker;
    const w = new Worker('worker.js');
    state.worker = w;
    return w;
  }

  function workerCall(worker, message, transferables, expectedType, onEvent) {
    return new Promise(function (resolve, reject) {
      function handler(evt) {
        const msg = evt.data || {};
        if (msg.type === 'status') {
          setEnginePill(msg.text, msg.stage === 'ready' ? 'ok' : '');
          progressText.textContent = msg.text;
          if (onEvent) onEvent(msg);
          return;
        }
        if (msg.type === 'log') {
          appendLog(msg.text);
          return;
        }
        if (msg.type === expectedType) {
          worker.removeEventListener('message', handler);
          worker.removeEventListener('error', errHandler);
          resolve(msg);
          return;
        }
        if (msg.type === 'error') {
          worker.removeEventListener('message', handler);
          worker.removeEventListener('error', errHandler);
          reject(new Error(msg.message || 'Worker error'));
        }
      }
      function errHandler(err) {
        worker.removeEventListener('message', handler);
        worker.removeEventListener('error', errHandler);
        reject(new Error(err.message || 'Worker crashed (possible out-of-memory).'));
      }
      worker.addEventListener('message', handler);
      worker.addEventListener('error', errHandler);
      if (transferables && transferables.length) {
        worker.postMessage(message, transferables);
      } else {
        worker.postMessage(message);
      }
    });
  }

  function stopWorker(message) {
    if (state.worker) {
      state.worker.terminate();
      state.worker = null;
      state.workerReady = false;
    }
    state.running = false;
    cancelBtn.classList.add('hidden');
    setEnginePill('Engine: stopped', 'warn');
    if (message) progressText.textContent = message;
    updateConfigUI();
  }

  cancelBtn.addEventListener('click', function () {
    if (state.running) {
      appendLog('\n[CANCELLED by user]');
      stopWorker('Cancelled.');
    }
  });

  runBtn.addEventListener('click', async function () {
    showError('');
    state.logs = [];
    state.workbookBuffer = null;
    logBox.textContent = '';
    downloadBtn.classList.add('hidden');
    downloadCsvBtn.classList.add('hidden');

    const rawRx = rxInput.value.trim();
    let defaultRx = null;
    if (rawRx !== '') {
      defaultRx = Number(rawRx);
      if (!Number.isFinite(defaultRx) || defaultRx <= 0) {
        showError('Fallback Rx (Gy) must be a positive number.');
        return;
      }
    }

    state.running = true;
    runBtn.disabled = true;
    cancelBtn.classList.remove('hidden');
    progressWrap.style.display = 'block';
    progressFill.style.width = '0%';
    resultsCard.classList.remove('hidden');

    try {
      const worker = ensureWorker();
      if (!state.workerReady) {
        progressText.textContent = 'Initializing Python runtime (first time downloads ~30–40 MB)...';
        setEnginePill('Engine: loading...', '');
        await workerCall(worker, { type: 'init' }, null, 'ready');
        state.workerReady = true;
        setEnginePill('Engine: ready (Pyodide)', 'ok');
      }

      const dxVxText = await state.dxVxFile.text();
      const voiMapText = await state.voiMapFile.text();
      const targetText = state.targetFile ? await state.targetFile.text() : null;

      progressText.textContent = 'Parsing DX_VX, VOI_map & Target configs...';
      const cfgResp = await workerCall(worker, {
        type: 'configure',
        dxVxText: dxVxText,
        voiMapText: voiMapText,
        targetText: targetText,
        defaultRx: defaultRx,
      }, null, 'configured');

      const meta = cfgResp.meta;
      const oarRows = [];
      const planRows = [];
      const targetRows = [];
      const logRows = [];

      const groups = state.patientGroups;
      let okCount = 0;
      let errCount = 0;

      for (let i = 0; i < groups.length; i++) {
        if (!state.running) return;
        const grp = groups[i];
        progressFill.style.width = Math.round((i / groups.length) * 100) + '%';
        progressText.textContent = 'Reading patient ' + (i + 1) + '/' + groups.length + ': ' + grp.label + ' ...';

        // Read ONE patient's DICOM files at a time and transfer zero-copy into the Worker
        const filePayloads = [];
        const transferList = [];
        for (let j = 0; j < grp.entries.length; j++) {
          const entry = grp.entries[j];
          const buf = await entry.file.arrayBuffer();
          filePayloads.push({ relPath: entry.relPath, buffer: buf });
          transferList.push(buf);
        }

        progressText.textContent = 'Calculating patient ' + (i + 1) + '/' + groups.length + ': ' + grp.label + ' (3D sum + DVH)...';
        const resp = await workerCall(worker, {
          type: 'process_patient',
          index: i + 1,
          total: groups.length,
          folderLabel: grp.label,
          files: filePayloads,
        }, transferList, 'patient_done');

        const r = resp.result;
        if (r.ok) {
          okCount++;
          oarRows.push(r.oarRow);
          for (let k = 0; k < r.planRows.length; k++) planRows.push(r.planRows[k]);
          for (let k = 0; k < r.targetRows.length; k++) targetRows.push(r.targetRows[k]);
        } else {
          errCount++;
        }
        logRows.push(meta.logHeaders.map(function (k) { return r.logEntry[k] !== undefined ? r.logEntry[k] : ''; }));

        // Live-update preview after each patient
        updatePreviewState(meta, oarRows, planRows, targetRows, logRows, okCount, errCount, groups.length);
      }

      progressFill.style.width = '98%';
      progressText.textContent = 'Generating SeqBoost_batch_output.xlsx with openpyxl...';
      const wbResp = await workerCall(worker, { type: 'finalize' }, null, 'workbook_ready');
      state.workbookBuffer = wbResp.buffer;

      progressFill.style.width = '100%';
      progressText.textContent = 'Done: ' + okCount + '/' + groups.length + ' succeeded, ' + errCount + ' failed/skipped.';
      downloadBtn.classList.remove('hidden');
      downloadCsvBtn.classList.remove('hidden');
    } catch (err) {
      if (state.running) {
        showError('Error: ' + err.message);
        appendLog('[FATAL] ' + err.message);
        progressText.textContent = 'Failed.';
        setEnginePill('Engine: error', 'warn');
        // If worker crashed (e.g., OOM), reset so next run starts cleanly
        if (state.worker) {
          state.worker.terminate();
          state.worker = null;
          state.workerReady = false;
        }
      }
    } finally {
      state.running = false;
      cancelBtn.classList.add('hidden');
      updateConfigUI();
    }
  });

  function updatePreviewState(meta, oarRows, planRows, targetRows, logRows, okCount, errCount, totalCount) {
    const sheets = [
      { name: 'OAR_Sum', headers: meta.oarHeaders, rows: oarRows, numStartCol: 3, indexCols: new Set() },
      {
        name: 'Plan',
        headers: meta.planHeaders,
        rows: planRows,
        numStartCol: 6,
        indexCols: new Set(),
        colFormats: { Number_of_Fractions: '0', Pitch: '0.000', Total_MF: '0.000', Approx_MU: '0.0' },
      },
    ];
    if (meta.targetHeaders) {
      sheets.push({
        name: 'Target',
        headers: meta.targetHeaders,
        rows: targetRows,
        numStartCol: 3,
        indexCols: new Set(meta.targetIndexCols || []),
      });
    }
    sheets.push({ name: 'Batch_Log', headers: meta.logHeaders, rows: logRows, numStartCol: 999, indexCols: new Set() });

    state.result = { sheets, okCount, errCount, totalCount };
    resultsSummary.textContent = okCount + '/' + totalCount + ' patient(s) extracted' +
      (errCount ? ' · ' + errCount + ' skipped' : '');
    renderTabs();
    renderPreview();
  }

  function renderTabs() {
    tabsEl.innerHTML = '';
    const sheets = state.result.sheets;
    for (let i = 0; i < sheets.length; i++) {
      const sh = sheets[i];
      const btn = document.createElement('button');
      btn.className = 'tab-btn' + (sh.name === state.activeSheet ? ' active' : '');
      btn.textContent = sh.name + ' (' + sh.rows.length + ')';
      btn.addEventListener('click', function () {
        state.activeSheet = sh.name;
        renderTabs();
        renderPreview();
      });
      tabsEl.appendChild(btn);
    }
  }

  function formatDisplay(val, colName, colIdx1, sh) {
    if (val === null || val === undefined || val === '') return '';
    if (typeof val === 'number') {
      if (sh.colFormats && sh.colFormats[colName] === '0') return String(Math.round(val));
      if (sh.colFormats && sh.colFormats[colName] === '0.0') return val.toFixed(1);
      if (sh.colFormats && sh.colFormats[colName] === '0.000') return val.toFixed(3);
      if (sh.indexCols && sh.indexCols.has(colIdx1)) return val.toFixed(3);
      return val.toFixed(2);
    }
    return String(val);
  }

  function escapeHtml(s) {
    return String(s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }

  function renderPreview() {
    const sh = state.result.sheets.find(function (s) { return s.name === state.activeSheet; });
    if (!sh) return;
    const thead = '<thead><tr>' + sh.headers.map(function (h) {
      return '<th>' + escapeHtml(h) + '</th>';
    }).join('') + '</tr></thead>';
    const tbody = '<tbody>' + sh.rows.map(function (row) {
      return '<tr>' + sh.headers.map(function (h, i) {
        const val = row[i];
        const cls = typeof val === 'number' ? ' class="num"' : '';
        return '<td' + cls + '>' + escapeHtml(formatDisplay(val, h, i + 1, sh)) + '</td>';
      }).join('') + '</tr>';
    }).join('') + '</tbody>';
    previewTable.innerHTML = thead + tbody;
  }

  downloadBtn.addEventListener('click', function () {
    if (!state.workbookBuffer) return;
    const blob = new Blob([state.workbookBuffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'SeqBoost_batch_output.xlsx';
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
  });

  downloadCsvBtn.addEventListener('click', function () {
    if (!state.result) return;
    const sh = state.result.sheets.find(function (s) { return s.name === state.activeSheet; });
    if (!sh) return;
    const csvCell = function (v) {
      if (v === null || v === undefined) return '';
      const s = String(v);
      return /[",\n\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
    };
    const lines = [sh.headers.map(csvCell).join(',')];
    for (let i = 0; i < sh.rows.length; i++) {
      lines.push(sh.rows[i].map(csvCell).join(','));
    }
    const blob = new Blob([lines.join('\r\n')], { type: 'text/csv;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = sh.name + '.csv';
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
  });
})();
