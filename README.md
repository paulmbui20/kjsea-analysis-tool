# KJSEA Results Analysis Tool

A step-by-step guide for teachers, school administrators, and non-technical users to analyze Kenya Junior School Education Assessment (KJSEA) result PDFs and automatically generate a ranked, professionally styled Excel workbook (`KJSEA_Analysis.xlsx`) and CSV file (`KJSEA_Analysis.csv`).

---

## Part 1: System Prerequisites (Python & `uv`)

To run this tool, you need **Python** (version 3.10 or higher) and **`uv`** (a modern, lightning-fast Python package manager that automatically handles all required dependencies like `openpyxl` and `pypdf`).

### 1. Check if Python is Installed
Open your terminal (Command Prompt on Windows, or Terminal on macOS/Linux) and type:
```sh
python3 --version
```
*(If Python is not installed, download and install it from [python.org](https://www.python.org/).)*

### 2. Install `uv` (Automatic Dependency Manager)
`uv` will automatically download and set up everything required. Run the command for your operating system in your terminal:

- **macOS / Linux**:
  ```sh
  curl -sSf https://astral.sh/uv/install.sh | sh
  ```
- **Windows (PowerShell)**:
  ```powershell
  powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.sh | iex"
  ```
- **Alternative (via pip)**:
  ```sh
  pip install uv
  ```

---

## Part 2: Correct Folder & File Organization

The tool expects a specific folder structure so it can locate the Excel template and learner result PDFs. 

### Step-by-Step File Setup:
1. **Create a Parent Folder** anywhere on your computer (for example, on your **Desktop**, name it `KJSEA-Batch-2026`).
2. **Clone the Tool Repository** inside that folder using git (or download/extract it) so that an `analysis-tool` subfolder is created:
   ```sh
   cd /path/to/KJSEA-Batch-2026
   git clone https://github.com/paulmbui20/kjsea-analysis-tool.git analysis-tool
   ```
3. **Copy the Excel Template**: Place your supplied template file named **`LEANERS KJSEA.xlsx`** directly into the **parent folder** (`KJSEA-Batch-2026/`).
4. **Add Learner PDFs**: Place all your individual learner result PDF files directly into the **parent folder** (`KJSEA-Batch-2026/`).

### Your Final Folder Structure Must Look Exactly Like This:
```text
KJSEA-Batch-2026/                 <-- Parent Folder (Root Input Directory)
├── LEANERS KJSEA.xlsx            <-- Supplied Excel template
├── learner_001_result.pdf        <-- Individual Student Result PDF
├── learner_002_result.pdf        <-- Individual Student Result PDF
├── learner_003_result.pdf        <-- (Add all student PDFs here)
└── analysis-tool/                <-- Cloned repository folder
    ├── main.py                   <-- Analysis script
    ├── pyproject.toml            <-- Dependency configuration
    ├── uv.lock                   <-- Locked dependencies
    └── README.md                 <-- Documentation
```

---

## Part 3: Running the Analysis Tool

Once your files are organized as shown above:

### Step 1: Open Your Terminal in the Parent Folder
Navigate into your parent folder (`KJSEA-Batch-2026`):
```sh
cd /path/to/KJSEA-Batch-2026
```

### Step 2: Run the Tool
Run the following command. `uv` will automatically download required packages (`openpyxl`, `pypdf`) in an isolated environment and execute the script:
```sh
uv run --project analysis-tool analysis-tool/main.py
```

*(Note: If you encounter cache permission restrictions in your user home directory on restricted school or office computers, run with a temporary cache directory instead):*
```sh
UV_CACHE_DIR=/tmp/uv-cache uv run --project analysis-tool analysis-tool/main.py
```

---

## Part 4: Viewing Your Results

When the analysis completes successfully, a new **`results/`** folder will automatically be created inside your parent folder:
```text
KJSEA-Batch-2026/
└── results/
    ├── KJSEA_Analysis.xlsx       <-- Ranked Excel workbook with styling & summaries
    └── KJSEA_Analysis.csv        <-- CSV export of the same data
```

### What You Will Find in `KJSEA_Analysis.xlsx`:
- **Ranked Student Table**: Learners sorted from highest total points to lowest. Equal scores share competition ranks.
- **Detailed Subject Breakdown**: Separate points and performance levels (`EE1` to `BE2`) for all 9 subjects.
- **Pathway Values**: Exact four-decimal text values for Arts & Sports, Social Science, and STEM pathways.
- **Performance Level Analysis (Tallies)**: Subject-by-subject counts for each performance level.
- **Subject Points Summary**: Sum of points, average points, and average performance levels per subject.
- **Class Total Points Summary**: Overall class statistics and performance metrics.

---

## Part 5: Troubleshooting Common Mistakes

1. **Error: `Could not find LEANERS KJSEA.xlsx`**
   - **Cause**: The Excel template file is missing from the parent folder or named incorrectly.
   - **Solution**: Make sure `LEANERS KJSEA.xlsx` is placed directly inside `KJSEA-Batch-2026/` beside the `analysis-tool/` folder, with exact spelling and uppercase letters.
2. **Error: `Missing assessment number, full name, or gender...`**
   - **Cause**: One of the PDFs in the folder is corrupted, not a KJSEA result slip, or scanned incorrectly.
   - **Solution**: Check that all PDF files in your parent folder are valid individual student result slips.
3. **Error: `uv: command not found`**
   - **Cause**: `uv` has not been installed yet.
   - **Solution**: Re-run the installation command in Part 1.2.
