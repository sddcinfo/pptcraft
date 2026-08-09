# Theming

Three themes ship baked: `corporate`, `dark-tech`, `minimal`. Each is a 16:9
PowerPoint template whose colour scheme and fonts are rewritten with lxml across
every theme part (multi-master safe), plus a metadata sidecar the renderer reads.

Build them with:

```bash
ppt-craft themes build          # all three
ppt-craft themes build --theme corporate
ppt-craft themes list
```

## Where a theme is defined

Everything lives in `src/ppt_craft/themes/build.py`:

- A theme record carries a `palette` dict mapping OOXML `clrScheme` slots to
  `RRGGBB` hex (no `#`): `dk1`/`lt1`/`dk2`/`lt2` plus `accent1`..`accent6`. The
  `accent*` slots drive chart series, icon-grid cells, diagram boxes, and the
  divider accent bar (see `render._accents_for`).
- A font pair (heading + body) written into the `fontScheme`.
- `LAYOUT_INDEX` maps each layout name to a built-in master index:
  `title` -> 0, `title_content` -> 1, `divider` -> 2, `two_column` -> 3,
  `chart`/`table`/`closing` -> 5 (Title Only), `image_text` -> 8 (Picture with
  Caption). This map is written into the theme metadata sidecar, so the renderer
  selects masters without re-parsing the `.pptx`.

## Adding or editing a theme

1. Add or edit the palette + font record in `build.py`.
2. Re-run `ppt-craft themes build`.
3. The new colours flow through automatically: titles/body from the master,
   accents from `accent1..6`.

To change which master a layout uses, edit `LAYOUT_INDEX` and rebuild. The
renderer never hardcodes indices; it reads them from the metadata.
