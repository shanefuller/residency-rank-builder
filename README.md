# Residency Rank List Builder

A weighted decision-matrix spreadsheet that helps medical students build data-driven residency match lists. Score programs across customizable criteria, assign importance weights, and let the math surface your best-fit programs — while keeping your gut feeling in the picture. Wanted to help my girlfriend Cat as she prepped for Match Day! Figured her friends could use it too!

**[⬇️ Download the template](./residency_rank_template.xlsx)** (no code required — just open in Excel or Google Sheets)

---

## How It Works

The spreadsheet uses a simple **weighted average** to rank programs:

```
Weighted Score = Σ(Score × Weight) ÷ Σ(Weights)
```

You rate each program 1–5 on criteria you define, assign importance weights (0–10), and the spreadsheet calculates a composite score that reflects *your* priorities.

### Tabs

| Tab | Purpose |
|-----|---------|
| **Initial List** | Enter programs in your current gut-feeling order (optional) |
| **Weights & Criteria** | Set how important each criterion is to you (0–10) |
| **Program Scoring** | Rate each program 1–5 (weighted scores hidden to prevent bias) |
| **Match List** | Auto-ranked results with sortable columns |
| **Biggest Shifts** | See where your gut and data disagree |
| **Program Notes** | Pros, cons, interview notes, city, size, salary, call schedule |
| **Formula Reference** | Worked example + live weight breakdown |

### Built-in Criteria (25)

Grouped into four categories — all fully customizable:

- **Program & Training Quality** — strength, notoriety, board pass rate, fellowship placement, research, size, advanced/categorical, didactics, PD, intern year
- **Culture & Fit** — interview experience, class vibe, DEI, wellness, faculty approachability
- **Lifestyle & Location** — location, proximity to family, COL, work hours, schedule flexibility, partner opportunities
- **Career & Compensation** — salary, moonlighting, alumni network, subspecialty exposure
- **10 custom slots** — rename and activate by setting weight > 0

### Binary Criteria

Some criteria are yes/no (e.g., moonlighting allowed?). Score these as:
- **1** = No / bad fit
- **5** = Yes / great fit
- **3** = Neutral / unsure

This keeps them on the same 1–5 scale so the weighting math works correctly.

---

## Quick Start (No Code)

1. Download [`residency_rank_template.xlsx`](./residency_rank_template.xlsx)
2. Open in **Excel** or **Google Sheets**
3. Follow the Instructions tab

That's it. No installation needed.

---

## Generate from Code

Want to customize the criteria, change defaults, or generate multiple copies? Run the Python script:

### Requirements

```bash
pip install openpyxl
```

### Usage

```bash
# Generate with defaults (30 program slots)
python generate_template.py

# Custom output filename
python generate_template.py -o my_rank_list.xlsx

# Fewer program slots
python generate_template.py --slots 20
```

### Customization

Edit the `CATEGORIES` list at the top of `generate_template.py` to add, remove, or rename criteria:

```python
CATEGORIES = [
    ("My Category", "2E8B8B", [
        ("My Criterion", "Description of what to consider"),
        # ... add more
    ]),
    # ... add more categories
]
```

---

## FAQ

**Will sorting break the formulas?**
No. All formulas use absolute references and travel with their rows. Sort freely in Excel or Google Sheets.

**Can I add more criteria later?**
Yes — 10 custom slots are pre-wired. Just rename them on the Weights tab and set weight > 0. Or edit the script and regenerate.

**Can I add more programs?**
The default template has 30 slots. Pass `--slots 40` (or any number) when generating to add more.

**What if I skip the Initial List?**
Everything still works — you just won't see data on the Biggest Shifts tab. You can type program names directly on the Program Scoring tab.

---

## License

MIT — use it, share it, modify it. Good luck with the match! 🎉
