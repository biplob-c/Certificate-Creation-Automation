# Certificate Generator (Excel → PDF)

Creates one professional, landscape A4 PDF certificate for every student listed in an Excel file.

Each certificate has:

- the **Institute name** in a **curved arc** at the top, with your **logo** in the **top-right corner**
- `watermark.jpg` as a soft **background**
- **two signatures** at the bottom (image + line + name + designation)
- a unique **Certificate ID** (e.g. `BWI-2026-0001`)

---

## 1. What is in this folder

```
certificate_generator/
├── generate_certificates.py   ← the script you run
├── students.xlsx              ← student data + institute/signature settings
├── requirements.txt           ← Python packages needed
├── README.md                  ← this guide
├── assets/
│   ├── logo.jpg               ← your logo
│   ├── watermark.jpg          ← certificate background
│   ├── signature1.png         ← SAMPLE left signature  (replace with the real one)
│   └── signature2.png         ← SAMPLE right signature (replace with the real one)
└── output/                    ← PDFs appear here (created automatically)
```

---

## 2. Step-by-step instructions

### Step 1 – Install Python
Install **Python 3.9 or newer** from <https://www.python.org/downloads/>.
On Windows, tick **"Add Python to PATH"** during installation.
Check it worked:

```
python --version
```
(On macOS/Linux you may need `python3` instead of `python`.)

### Step 2 – Unzip the project
Extract the ZIP file and open a terminal (Command Prompt / PowerShell / Terminal) **inside** the
`certificate_generator` folder:

```
cd path/to/certificate_generator
```

### Step 3 – Install the required packages (one time only)

```
pip install -r requirements.txt
```

### Step 4 – Edit the Excel file (`students.xlsx`)
Close Excel's "Protected View" if it appears, then edit the two sheets:

**Sheet "Students"** – one row per certificate

| Column | Required? | Example |
|---|---|---|
| Student Name | Yes | Ayesha Siddika |
| Course Name | Yes | Professional Graphic Design |
| From Date | Yes | 01-Oct-2026 (a real Excel date) |
| To Date | Yes | 15-Dec-2026 (a real Excel date) |

The certificate prints this as: **Held on 1 October 2026 to 15 December 2026**

- Keep the headers in row 1 exactly as they are.
- The 5 rows provided are **examples** – overwrite or delete them.
- All four columns are required; a row with a missing date is skipped with a warning.

**Sheet "Settings"** – edit the **yellow cells** in column B

| Setting | Meaning |
|---|---|
| Institute Name | Printed at the top of every certificate |
| Tagline | Small line below the name (can be blank) |
| Certificate Title | Main heading, e.g. *Certificate of Completion* |
| Certificate ID Prefix | Start of each certificate ID, e.g. `BWI` |
| Signature 1 Name / Title / Image | Left signatory |
| Signature 2 Name / Title / Image | Right signatory |

Save and **close** the Excel file.

### Step 5 – Add your real logo, background and signatures (optional)
Replace the files in the `assets/` folder, keeping the **same file names**:

- `logo.jpg` – your logo
- `watermark.jpg` – background image
- `signature1.png`, `signature2.png` – scan or photograph each signature on white paper,
  remove the background (PNG with transparent background gives the best result) and save
  with these names.
  If you use other file names or formats (e.g. `director.png`), type the new path in the
  **Settings** sheet (e.g. `assets/director.png`).

### Step 6 – Run the script

```
python generate_certificates.py
```

You will see a list of the certificates being created.

### Step 7 – Collect your certificates
Open the **`output`** folder. Each student gets a file such as:

```
BWI-2026-0001_Ayesha_Siddika.pdf
```

---

## 3. Optional commands

| Goal | Command |
|---|---|
| Also create a single PDF containing all certificates (handy for printing) | `python generate_certificates.py --combined` |
| Use a different Excel file | `python generate_certificates.py --excel my_batch.xlsx` |
| Save PDFs to a different folder | `python generate_certificates.py --output D:\Certificates` |

Options can be combined, e.g.
`python generate_certificates.py --excel batch2.xlsx --output batch2_pdfs --combined`

---

## 4. Customising the look (advanced, optional)

Open `generate_certificates.py` and change the values near the top:

| Setting | What it does |
|---|---|
| `BACKGROUND_FADE` | `0.90` = soft watermark. Lower (e.g. `0.75`) = stronger image, higher (e.g. `0.95`) = fainter. |
| `BACKGROUND_MODE` | `"cover"` fills the whole page (edges are cropped). `"fit_width"` shows the whole image undistorted as a horizontal band. |
| `sagitta` (in `draw_arc_text` call) | How strongly the institute name curves. Default `24`; use `0.1`-ish for almost flat, `45` for a deeper curve. |
| `LOGO_REMOVE_WHITE` | `True` makes the white box around the logo transparent. Set `False` to keep it. |
| `NAVY`, `GOLD`, `TEXT_DARK` | Colours of text and border. |

---

## 5. Troubleshooting

| Problem | Solution |
|---|---|
| `python` is not recognised | Reinstall Python and tick *Add Python to PATH*, or use `python3`. |
| `No module named reportlab` / `openpyxl` | Run `pip install -r requirements.txt` again. |
| `Excel file not found` | Run the command from inside the `certificate_generator` folder, or give the full path with `--excel`. |
| `Missing required column(s)` | Row 1 of the *Students* sheet must contain: Student Name, Course Name, From Date, To Date. |
| `PermissionError` when saving a PDF | A PDF with that name is open in a viewer – close it and run again. |
| Signature not shown | Check the path in the *Settings* sheet and that the file exists in `assets/`. |
| Date prints as text you typed | Use real Excel dates (e.g. `15-12-2026`) in the From Date and To Date columns. |
| Very long names/courses | Text shrinks automatically to fit; extremely long text may still look small. |
| Non-English names (e.g. Bengali) show blank boxes | The built-in fonts support Latin letters only. Register a Unicode TTF font in the script with `reportlab.pdfbase.ttfonts.TTFont` and use it instead of Times/Helvetica. Complex scripts such as Bengali need extra text shaping, so transliterate names into English letters for best results. |

---

## 6. Notes

- Certificate IDs are numbered in the order of rows (`PREFIX-YEAR-0001`, `-0002`, …). If you run
  a new batch, change the **Certificate ID Prefix** (e.g. `BWI-B2`) to avoid duplicate IDs.
- Re-running the script overwrites PDFs that have the same file name.
- The sample signatures are placeholders and **must be replaced** before issuing real certificates.
