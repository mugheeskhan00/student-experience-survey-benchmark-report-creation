# Benchmarking volunteer experiences across public service programs

How do volunteers in one program describe their experience compared with volunteers across all programs? This Python project uses six years of SES survey data (2021–2026) to answer that question for 28 survey items. Changing the program code generates an editable PowerPoint for program staff and a CSV that an analyst can use to trace each percentage back to its response counts.

The pilot uses Harvard Square Homeless Shelter (HSHS). One challenge in comparing programs is that a question can appear in the longitudinal file even when an entire survey year has no answers. The workflow tracks coverage by item so that a four-year result appears with its own dates and denominator.

## Building the longitudinal dataset

[ses_longitudinal.ipynb](ses_longitudinal.ipynb) reads six annual SPSS files, adds `survey_year` to each record, and stacks the responses. It keeps the original numeric response codes and reads each wave’s variable labels and value labels separately. The notebook displays record counts by year so an analyst can check the size of each wave.

Before exporting, the notebook compares each variable’s definition across the years where it appears. If the question label and the mapping from codes to response labels agree, the waves share one column. If either changes, the notebook gives each wave its own column, such as `Q11.1_4_2025`, and carries over its labels. This keeps answers to differently worded questions distinguishable even when the annual files reuse a variable name.

**Program harmonization is a separate step.** The notebook writes `SES_2021_2026_labels_preserved.sav`. The benchmark reads `SES_2021_2026_cleaned.sav`, which contains `Q2_1_2_Combined`. To prepare that field from the longitudinal export, map each wave’s first-reported program responses to a common set of labeled program codes. If you already have the cleaned file, you can go directly to the report command below.

## How the benchmark works

Each survey record belongs to the first public service program the respondent reported in `Q2_1_2_Combined`. The all-program benchmark includes the selected program. Records with no first program are excluded. Within each item, every valid answer carries equal weight, so programs and years with more responses contribute more to the pooled percentage.

For each group, the script divides the number of responses in the top two categories by the number of valid answers to that item. It then subtracts the all-program percentage from the selected program’s percentage before rounding. A gap of +5 percentage points means the selected program’s share was five points higher. Differences in respondent and year mix can affect these descriptive gaps.

| Survey items | What the items measure | Responses counted in the numerator | Years with responses |
| --- | --- | --- | --- |
| `Q11.1_1` through `Q11.1_3` | Influence of volunteering on courses, major choice and research | To a large or great extent | 2021–2026 |
| `Q1.2_1` through `Q1.2_4` | Self-rated ability to resolve conflicts, lead inclusive groups and contribute to community well-being | 6 or 7 on a seven-point scale | 2021–2024 |
| `Q215_1` through `Q215_9` | Staying informed, raising awareness and asking others to act | Often or very often | 2021–2026 |
| `Q12.1_1` through `Q12.1_9` | Personal, professional and civic outcomes attributed to volunteer work | Agree or strongly agree | 2021–2026 |
| `Q96_1` through `Q96_3` | Listening, understanding other perspectives and willingness to compromise | To a large or great extent | 2021–2026 |

The scale definitions use the original SPSS codes. For example, the academic-choice items display a 1–5 scale but store those responses as 14–18. The script scores codes **17 and 18** for those items and checks the expected codes before generating a report.

## Run the workflow

### Build from annual SPSS files

1. Install Jupyter and the notebook dependencies with `python -m pip install notebook pandas pyreadstat`.
2. Put a working copy of `ses_longitudinal.ipynb` in your private data folder alongside `SES_2021.sav` through `SES_2026.sav`. Both the input and export cells use `Path.cwd()`.
3. From that folder, run `python -m notebook ses_longitudinal.ipynb` and execute the cells in order. Check the printed data path and yearly counts. The last cell writes `SES_2021_2026_labels_preserved.sav` to that folder.

The notebook previews individual survey records. Clear saved cell outputs before committing the notebook to a public repository.

### Generate a program report from the cleaned file

Use [ses_benchmark.py](ses_benchmark.py) with a local copy of the harmonized SPSS file. The required fields are the numeric program code with SPSS value labels, `survey_year`, and the 28 items listed above with their original value labels. Keep the respondent-level file outside a public repository. The commands below assume it is stored in a separate local folder called `survey-data` alongside the repository folder.

From the folder containing the script, install the dependencies and list the observed programs:

```bash
python -m pip install pandas pyreadstat python-pptx
python ses_benchmark.py "../survey-data/SES_2021_2026_cleaned.sav" --list-programs
```

Generate the HSHS report using program code 25:

```bash
python ses_benchmark.py "../survey-data/SES_2021_2026_cleaned.sav" --program 25 --outdir reports
```

For another program, change `--program` to its code or exact SPSS value label, such as `--program "Y2Y Harvard Square"`. In Jupyter, open a notebook in the script folder and replace `python ses_benchmark.py` with `%run ses_benchmark.py` in the report command.

## What the workflow produces

| HSHS example output | Contents |
| --- | --- |
| `reports/SES_Benchmark_25_2021_2026.pptx` | An 11-slide deck with the largest observed gaps, record counts by year, seven item-comparison slides and a methods slide. Each comparison shows both percentages, both valid response counts and the gap in percentage points. |
| `reports/SES_Benchmark_25_2021_2026.csv` | One row per item with exact SPSS question wording, scoring codes, years represented in each group, numerators, denominators, percentages and the unrounded gap. |

Both outputs use the same summary data. To verify a slide value, locate the item in the CSV and calculate `100 × program_count / program_n`. The corresponding all-program calculation uses `all_count` and `all_n`.
