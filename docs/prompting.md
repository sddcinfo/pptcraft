# Prompting

The deck quality comes from a short brief plus the model's own judgement. You
steer it with three inputs and the layout/visual vocabulary below.

## Inputs

- **intent** (required): the natural-language brief. Put any hard constraint in
  it verbatim. "1-slide summary of ..." yields one slide; "10-slide review of ..."
  yields ten. Without an explicit count the model picks what fits.
- **audience** (optional): who the deck is for, e.g. "engineering directors". It
  shifts tone and depth.
- **slide_count** (optional): a target count. The model may go one over or under
  if it tightens the deck. Omit it to let the model decide.

```bash
ppt-craft draft --intent "8-slide internal review of GB10 Q2 capacity" \
  --audience "engineering directors" --theme corporate --stream
```

`--stream` prints answer tokens to stderr as they generate; stdout stays clean
for `--json`.

## Layouts

`title`, `title_content`, `two_column`, `chart`, `image_text`, `table`,
`divider`, `closing`. Each maps to a distinct master:

- `two_column` fills both content placeholders. The model emits `body_columns`
  (a left list and a right list of paragraphs). Good for risks-vs-mitigations,
  before-vs-after, pros-vs-cons.
- `image_text` puts the body text in the caption beside a picture.
- `divider` and `closing` are title-only (a centred title plus an accent bar).

## Visuals

One visual per slide, chosen by the model when the content calls for it:

- `chart`: `bar`, `bar_stacked`, `line`, `pie`, `doughnut`, `scatter`, `area`.
  Native PowerPoint charts with an embedded workbook (Edit Data works).
- `table`: headers + rows for compact categorical data.
- `icon_grid`: 2 to 6 labelled tiles for a feature set or pillars.
- `diagram`: an ordered left-to-right process flow (`steps`).
- `image`: an absolute `image_path` on the server.

## Quality controls

Two passes guard each slide. Deterministic validators check geometry, overlap,
and unreplaced placeholder text. An LLM content critique then judges the text and
feeds any major issue back into the repair loop. Both run automatically; you do
not configure them.

The standing instructions enforce British spelling, practitioner tone (no
marketing prose), and never deleting a slide (archived slides move to the back of
the deck under a "// archived" divider rather than being removed).
