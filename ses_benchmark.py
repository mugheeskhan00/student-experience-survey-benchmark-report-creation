"""Build an editable program benchmark from the SES longitudinal SPSS file.

Install: python -m pip install pandas pyreadstat python-pptx
Example: python ses_benchmark.py SES_2021_2026_cleaned.sav --program 25
List programs: python ses_benchmark.py SES_2021_2026_cleaned.sav --list-programs
Optional: --outdir reports. Outputs are named by program code and period.
The CSV contains the full wording, numerators, bases, percentages and wave coverage.
"""
import argparse
from pathlib import Path

import pandas as pd
import pyreadstat
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

PROGRAM = "Q2_1_2_Combined"
YEAR = "survey_year"
# Each scale uses its original SPSS codes. The last two codes define the measure.
SCALES = {
    "Q11.1": (range(14, 19), "Influenced to a large or great extent"),
    "Q1.2": (range(1, 8), "Rated their ability 6 or 7 on a scale from 1 (poor) to 7 (excellent)"),
    "Q215": (range(1, 5), "Did this often or very often during the school year"),
    "Q12.1": (range(1, 6), "Agreed or strongly agreed that their public service volunteer work had this effect"),
    "Q96": (range(1, 6), "Said volunteering helped them to a large or great extent"),
}
# Short labels for presentation. Exact SPSS labels are included in the CSV and slide notes.
SECTIONS = [
    ("Academic choices related to the program’s work", "Q11.1", 1, [
        "Enroll in related courses", "Choose a related concentration or major", "Pursue related research"]),
    ("Self-rated ability to work with others", "Q1.2", 1, [
        "Help people resolve disagreements", "Resolve conflicts involving bias, discrimination or prejudice",
        "Lead a group where people of different backgrounds feel included", "Contribute to community well-being"]),
    ("Staying informed about public issues", "Q215", 1, [
        "Stay informed about campus issues", "Stay informed about local issues", "Stay informed about national or global issues"]),
    ("Raising awareness and asking others to act", "Q215", 4, [
        "Raise awareness of campus issues", "Raise awareness of local issues", "Raise awareness of national or global issues",
        "Ask others to address campus issues", "Ask others to address local issues", "Ask others to address national or global issues"]),
    ("How volunteers describe their personal growth", "Q12.1", 1, [
        "Greater awareness of power and privilege", "More knowledge of social injustice", "A competitive advantage in a future career",
        "A broader personal and professional network", "Better understanding of their abilities and talents"]),
    ("Connection to community and social change", "Q12.1", 6, [
        "A stronger connection to Boston or Cambridge communities", "Greater ability to lead efforts toward social change",
        "A stronger commitment to social justice", "A greater sense of civic responsibility for improving society"]),
    ("Listening, perspective and compromise", "Q96", 1, [
        "Listen carefully to others’ opinions and ideas", "Understand other people’s perspectives", "Be willing to compromise to reach consensus"]),
]
NAVY, TEAL, SLATE, PALE = "183746", "087F75", "596F80", "E4ECEE"


def item_rows():
    for title, block, first, labels in SECTIONS:
        for index, label in enumerate(labels, first):
            yield title, block, f"{block}_{index}", label


def years_text(series):
    years = sorted(set(map(int, series.dropna())))
    if not years:
        return "None"
    if len(years) > 1 and years == list(range(years[0], years[-1] + 1)):
        return f"{years[0]}–{years[-1]}"
    return ", ".join(map(str, years))


def summarize(data, meta, code):
    records = []
    for title, block, variable, label in item_rows():
        codes, metric = SCALES[block]
        observed = set(data[variable].dropna())
        if observed.difference(codes) or set(meta.variable_value_labels[variable]) != set(codes):
            raise ValueError(f"Review response codes for {variable} before scoring.")
        valid = data.loc[data[variable].isin(codes)]
        selected = valid.loc[valid[PROGRAM] == code]
        row = dict(section=title, variable=variable, item=label, wording=meta.column_names_to_labels[variable],
                   metric=metric, top_codes=", ".join(map(str, list(codes)[-2:])),
                   benchmark_years=years_text(valid[YEAR]), program_years=years_text(selected[YEAR]))
        for key, group in [('program', selected), ('all', valid)]:
            count = int(group[variable].isin(list(codes)[-2:]).sum())
            row.update({key+'_count': count, key+'_n': len(group),
                        key+'_pct': 100 * count / len(group) if len(group) else float('nan')})
        row['gap_pp'] = row['program_pct'] - row['all_pct']
        records.append(row)
    return pd.DataFrame(records)


def rgb(color):
    return RGBColor.from_string(color)


def label(slide, x, y, w, h, value, size, color=NAVY, bold=False):
    shape = slide.shapes.add_textbox(*map(Inches, (x, y, w, h)))
    frame = shape.text_frame
    frame.word_wrap = True
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    p = frame.paragraphs[0]
    p.text = str(value)
    p.font.name = "Arial"
    p.font.size = Pt(size)
    p.font.bold = bold
    p.font.color.rgb = rgb(color)
    return shape


def rect(slide, x, y, w, h, color):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, *map(Inches, (x, y, w, h)))
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(color)
    shape.line.fill.background()


def build_deck(data, excluded, code, name, results, source):
    deck = Presentation()
    deck.slide_width, deck.slide_height = Inches(13.333), Inches(7.5)
    period = years_text(data[YEAR])
    short = "HSHS" if name == "Harvard Square Homeless Shelter (HSHS)" else "Program"
    selected = data.loc[data[PROGRAM] == code]

    def slide(title, subtitle):
        s = deck.slides.add_slide(deck.slide_layouts[6])
        label(s, .65, .48, 12.1, .63, title, 31, bold=True).name = "Title"
        label(s, .67, 1.21, 12, .64, subtitle, 17, SLATE).name = "Subtitle"
        label(s, .67, 7.05, 11.55, .35, f"SES   /   {name}", 10, SLATE)
        label(s, 12.36, 7.04, .55, .3, str(len(deck.slides)), 10, SLATE)
        return s

    s = deck.slides.add_slide(deck.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = rgb(NAVY)
    label(s, .85, .85, 11.8, .5, f"SES    /    {period}", 19, "9EDDD2")
    label(s, .85, 2.02, 11.8, 2.65, name, 43, "FFFFFF", True).name = "Title"
    label(s, .87, 5.15, 11.8, .95, "Volunteer survey results compared with all programs", 25, "FFFFFF")

    valid_gaps = results.dropna(subset=['gap_pp'])
    if len(valid_gaps) >= 2:
        s = slide("Where survey responses differ most",
                  "Highest and lowest program gaps across the 28 survey items")
        for x, idx, heading in [(0.68, valid_gaps.gap_pp.idxmax(), "Highest gap"),
                                (6.94, valid_gaps.gap_pp.idxmin(), "Lowest gap")]:
            row = results.loc[idx]
            label(s,x,2.15,5.65,.4,heading,16,SLATE,True)
            label(s,x,2.67,5.65,.85,f"{row.gap_pp:+.1f} pp",45,TEAL,True)
            label(s,x,3.68,5.65,1.1,row['item'],23,NAVY,True)
            label(s,x,4.94,5.65,1.06,row.metric,16,SLATE)
            label(s,x,6.05,5.7,.8,
                  f"{short} {row.program_pct:.1f}% (n = {row.program_n:,})"
                  f"  /  All programs {row.all_pct:.1f}% (n = {row.all_n:,})"
                  f"\n{row.benchmark_years}",14)
        s.notes_slide.notes_text_frame.text = "pp = percentage points. Descriptive differences. Source: " + source

    s = slide("Who the benchmark represents", "Each survey record is grouped by the first public service program the respondent reported")
    label(s, .7, 2.05, 5.25, .87, f"{len(selected):,}", 51, TEAL, True)
    label(s, .72, 3.0, 5.4, .78, "records for the selected program", 20)
    label(s, .7, 4.04, 5.25, .87, f"{len(data):,}", 51, SLATE, True)
    label(s, .72, 5, 5.5, 1.05, "records across all programs, including the selected program", 20)
    annual = pd.concat([selected.groupby(YEAR).size(), data.groupby(YEAR).size()], axis=1).fillna(0).sort_index()
    for x, head in zip([7.1, 8.65, 10.62], ["Year", short, "All programs"]):
        label(s, x, 2.05, 1.9, .43, head, 15, SLATE, True)
    for i, (year, (n, total)) in enumerate(annual.iterrows()):
        for x, value in zip([7.1, 8.65, 10.62], [int(year), int(n), int(total)]):
            label(s, x, 2.62+i*min(.54,3.5/len(annual)), 1.9, .43, value, 17)
    label(s, .72, 6.40, 12, .43, f"{excluded:,} records without a first program are excluded. Item bases count only valid answers.", 15, SLATE)

    for title, block, _, _ in SECTIONS:
        group = results.loc[results.section == title]
        coverage = " / ".join(group.benchmark_years.unique())
        s = slide(title, f"{SCALES[block][1]}   ({coverage})")
        for x, w, header in [(0.68,4.55,"Survey item"),(5.47,1.6,short),(7.25,1.85,"All programs"),(9.35,3.25,"Program minus all")]:
            label(s,x,1.99,w,.38,header,16,TEAL if header==short else SLATE,True)
        label(s,9.35,2.34,3.25,.3,"Percentage points",12,SLATE)
        step = min(.99,3.76/len(group))
        # A common symmetric axis for every slide, adjusted once per program.
        max_gap = results.gap_pp.abs().max()
        limit = max(10, 10 * int((max_gap if pd.notna(max_gap) else 0) // 10 + 1))
        for i, row in enumerate(group.itertuples()):
            y = 2.84+i*step
            label(s,.68,y,4.62,.69,row.item,15)
            for x, pct, n, color in [(5.47,row.program_pct,row.program_n,TEAL),(7.25,row.all_pct,row.all_n,SLATE)]:
                label(s,x,y,1.75,.33,f"{pct:.1f}%" if n else "—",18,color,True)
                label(s,x,y+.33,1.75,.28,f"n = {n:,}",11,SLATE)
            center = 10.37
            rect(s,center-.007,y+.01,.014,.32,SLATE)
            if pd.notna(row.gap_pp):
                width = abs(row.gap_pp)/limit*.93
                if width > .001:
                    rect(s,center-width if row.gap_pp<0 else center,y+.09,width,.16,TEAL)
                label(s,11.53,y,1.09,.42,("0.0" if abs(row.gap_pp) < .05 else f"{row.gap_pp:+.1f}"),17,TEAL,True)
        label(s,.68,6.60,12,.32,"n = valid answers to each item. Gaps use unrounded percentages. The vertical mark indicates zero.",12,SLATE)
        s.notes_slide.notes_text_frame.text = source+"\n"+"\n".join(f"{r.variable}: {r.wording}\nProgram years: {r.program_years}. Benchmark years: {r.benchmark_years}." for r in group.itertuples())

    s=slide("How to read the comparisons","The same scoring rule applies to the selected program and the all-program benchmark")
    paragraphs=[
        ("Program assignment",f"Q2_1_2_Combined identifies the first program reported. A respondent who listed several programs contributes one survey record to this comparison."),
        ("Pooled percentages","Each valid response carries equal weight. Years and programs with more responses contribute more to the benchmark. Each question uses its own valid response count."),
        ("Response scales","Each percentage counts the top two response categories. The slide subtitle gives their meaning on the original scale. A positive gap means a larger share chose those categories in the selected program."),
        ("Interpretation","The gaps describe survey responses. Differences in who responded and in the mix of survey years can affect the comparisons. These figures do not estimate a program’s causal effect.")
    ]
    for i,(head,body) in enumerate(paragraphs):
        y=2.02+1.11*i
        label(s,.69,y,3.05,.62,head,18,TEAL,True)
        label(s,3.82,y,8.8,1.0,body,17)
    s.notes_slide.notes_text_frame.text=f"Source: {source}. Grouping field: {PROGRAM}. Survey year: {YEAR}."
    return deck


def main():
    parser=argparse.ArgumentParser(description=__doc__,formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument('sav',type=Path)
    parser.add_argument('--program', default='25',help='SPSS program code or exact value label')
    parser.add_argument('--list-programs',action='store_true')
    parser.add_argument('--outdir',type=Path,default=Path('.'))
    args=parser.parse_args()
    cols=[PROGRAM,YEAR]+[variable for _,_,variable,_ in item_rows()]
    raw,meta=pyreadstat.read_sav(args.sav,usecols=cols,user_missing=False)
    missing=set(cols)-set(raw.columns)
    if missing:
        parser.error(f"Missing columns: {sorted(missing)}")
    data=raw.dropna(subset=[PROGRAM])
    if data[YEAR].isna().any():
        parser.error("Program records contain missing survey years.")
    labels=meta.variable_value_labels[PROGRAM]
    if set(data[PROGRAM])-set(labels):
        parser.error("Some program codes lack labels. Review the program variable.")
    programs=data[PROGRAM].value_counts().sort_index()
    if args.list_programs:
        for code,n in programs.items():
            print(f"{code:g}\t{labels[code]}\t{n}")
        return
    matches=[k for k in programs.index if args.program.strip().casefold() in (f'{k:g}', labels[k].strip().casefold())]
    if len(matches)!=1:
        parser.error("Select one observed program code or exact name using --list-programs.")
    code=matches[0]
    results=summarize(data,meta,code)
    results.insert(0,'program_code',code)
    results.insert(1,'program_name',labels[code])
    deck=build_deck(data,len(raw)-len(data),code,labels[code],results,args.sav.name)
    args.outdir.mkdir(parents=True,exist_ok=True)
    stem=f"SES_Benchmark_{code:g}_{int(data[YEAR].min())}_{int(data[YEAR].max())}"
    deck.save(args.outdir/(stem+'.pptx'))
    results.to_csv(args.outdir/(stem+'.csv'),index=False,encoding='utf-8-sig')
    print(f"Wrote {stem}.pptx and {stem}.csv to {args.outdir.resolve()}")


if __name__ == '__main__':
    main()
