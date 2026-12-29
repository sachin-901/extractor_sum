# Sequential Boost DVH Extractor (Web / GitHub Pages)

Runs the **exact** [extract_dx_vx.py](extract_dx_vx.py) and [extract_seq_boost.py](extract_seq_boost.py) Python scripts locally in your browser using **Pyodide (WebAssembly)** inside a Web Worker.

- **100% private:** Patient DICOM files never leave the user's computer.
- **Identical logic & accuracy:** Uses `numpy`, `scipy`, `matplotlib`, `pydicom==2.4.4`, `dicompyler-core==0.5.6` (`dvhcalc`), and `openpyxl==3.1.5`.
- **Same safety checks:** Allows RTPLAN/RTDOSE UID mismatches (separate TPS export windows), but verifies `PatientName` (order-insensitive / omitted-middle-name aware) and `PatientID` across all files in each patient folder before calculating.
- **Exact Excel output:** Generates `SeqBoost_batch_output.xlsx` directly with `extract_seq_boost.write_seq_workbook` (`OAR_Sum`, `Plan`, `Target`, `Batch_Log`).

## Run locally
Because Web Workers and `fetch('./extract_seq_boost.py')` require HTTP (not `file://`):

```powershell
cd seq_boost_web
python -m http.server 8000
```
Then open `http://localhost:8000` in Chrome or Edge.

## Deploy to GitHub Pages
1. Create a new GitHub repository (e.g. `seq-boost-dvh`) and push **only** the contents of this `seq_boost_web/` folder (`index.html`, `styles.css`, `app.js`, `worker.js`, `extract_dx_vx.py`, `extract_seq_boost.py`, `.gitignore`, `README.md`).
   - **Never commit** `Patients/`, `*.dcm`, or `*.xlsx` files.
2. On GitHub, go to **Settings → Pages**.
3. Under **Build and deployment**, select **Deploy from a branch**, branch `main`, folder `/ (root)`, and click **Save**.
4. Open the published `https://<your-username>.github.io/<repo-name>/` URL.

## Updating the Python logic
Whenever you update the root `extract_dx_vx.py` or `extract_seq_boost.py`, copy the updated `.py` file(s) into `seq_boost_web/` and push to GitHub — the website immediately runs the updated code.
