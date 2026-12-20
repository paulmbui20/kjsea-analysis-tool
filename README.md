# KJSEA results analysis

This tool reads one KJSEA result PDF per learner and writes a ranked Excel workbook and matching CSV to `results/` beside the input PDFs.

## Run

Place the `analysis-tool` folder **beside** the result PDFs and the supplied `LEANERS KJSEA.xlsx` template. 
**From the parent folder, run**:

```sh
uv run --project analysis-tool analysis-tool/main.py
```

To use another input folder:

```sh
uv run --project analysis-tool analysis-tool/main.py --input-dir /path/to/results-and-template
```

The default output folder is `<input-dir>/results`. Use `--output-dir` to choose another destination. Use `--template-xlsx` if the workbook template has a different path.

`uv` manages the Python environment from `pyproject.toml`; no `pip` command is needed.

## Output and checks

- `KJSEA_Analysis.xlsx` contains ranked learner details, separate points and abbreviated performance levels for every subject, PDF pathway values, subject-level performance tallies, subject points summaries, and class total-point summaries.
- `KJSEA_Analysis.csv` contains the same learner data and summary sections.
- Learners are sorted by total points from highest to lowest. Equal totals share a competition rank, with names used to order learners within a tie.
- Average performance levels use the nearest whole point level, with half points rounded up. The class average level is based on average total points per learner divided by the nine subjects.
- Before writing, the tool checks that each PDF has a unique assessment number, all nine subjects, a valid score-to-level mapping, and all three pathway values. The count for each subject's eight performance levels must add up to the number of PDFs.

Pathway values are retained as four-decimal text exactly as printed in the PDF. The original templates and PDFs are not modified.
