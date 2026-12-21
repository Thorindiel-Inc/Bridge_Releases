# nm_check

Independent N-M check of MIDAS GSD section results with the fib library
[structuralcodes](https://github.com/fib-international/structuralcodes) (0.7.3, Apache-2.0).
Plan and owner decisions: `docs/global-input/nm-check-plan.md`.

It reads the data sheets of a Bridge workbook (or a GSD export file) and compares:

1. **Section:** area, Iyy / Izz, height and bar data rebuilt from GSD's section picture against GSD's Property block.
2. **P-M curve:** GSD's design curve against the library at the same axial loads (angles 0 and 90). When the GSD export is
   found, it also compares the nominal curves (GSD's φ removed) and GSD's φ against AASHTO 5.5.4.2 φ.
3. **Load ratios:** the radial ratio of every design load to the φ-reduced library N-My-Mz surface, beside GSD's ratio.

Nothing is written to the workbooks: each one is copied to a temporary folder and read there.

## Set up (once per PC)

Take `nm_check/nm_check_setup.zip` from the macro feed (github.com/Thorindiel-Inc/Bridge_Releases), unpack it into a folder
and run `nm_check_setup.cmd` there. No admin rights are needed. The setup finds Python 3.12 or newer (or installs Python 3.12
for the user with winget after asking), checks the files against `files.txt` (sha256), copies them to
`%LOCALAPPDATA%\nm_check\tool`, creates `.venv` there, installs `requirements.lock` from PyPI with pip and saves the folder for
the Excel button (MAKROLAR > MIDAS sonuçları > N-M kontrolü). Running a newer package again updates the tool.
The Excel button itself sets up nothing: on a PC without the tool it names the setup file or takes a folder.

Developer copy (this repository):

```
python -m venv tools/nm_check/.venv
tools/nm_check/.venv/Scripts/python -m pip install -r tools/nm_check/requirements.txt
```

## Run

```
set PYTHONPATH=tools/nm_check
tools/nm_check/.venv/Scripts/python -m nm_check <workbook.xlsm | export.xlsx> [...] [--group 1,3] [--gsd-dir <folder of GSD exports>] [--json out.json]
```

One summary line per group; `--json` writes everything the window shows. The N-My-Mz surface of a section is cached in
`%LOCALAPPDATA%\nm_check\cache` (15-40 s the first time).

## Window

```
set PYTHONPATH=tools/nm_check
tools/nm_check/.venv/Scripts/python -m nm_check.window [workbook ...] [--gsd-dir <folder>]
```

Layout B (one page): workbook / group / pier menus, summary tiles, P-M chart with layers (nominal GSD ÷ φ and library,
design GSD curve and library × φ, all loads, one picked load), angle 0 / 90 / the picked load's own direction with its
My-Mz contour, section drawing and checks, the point table and the load-ratio table (click a row to show the load).
GSD export folders are kept per user in `%APPDATA%\nm_check\settings.json`. "CSV kaydet" writes
the results with `;` and decimal commas (Turkish Excel). `--static out.html` writes a self-contained page with the results
instead of opening the window (used for checks without a window); `--hidden` is a smoke test of the real window.

**Kolon rijitliği** (button, own page; `stiffness.py`): effective bending stiffness of every pier group of 8'7 for the second
phase (DD1) model, TKDY 2020 5.4.3.2 and EK 5B: (EI)e = My / φy at the first bar yield under the dead load axial (row
'Servis 4', column base), expected strengths 1.3 fck and 1.2 fyk, unconfined Mander concrete; factor = (EI)e / (Ec · I gross).
The button on the page saves one file with every pier for `MIDAS_KOPRU`; without the window:
`python -m nm_check.stiffness <8'7 workbook> <file.csv>` (exit 0 = written). Nothing is written when one group has no factor
or the workbook was saved after it was read.

## From Excel (macro window)

`scripts/midas/NM_KONTROL.bas` (SCRIPT_ID `nm-check-launcher`) adds the row **MIDAS sonuçları > N-M kontrolü (structuralcodes)** to
the MAKROLAR window. It finds this folder (environment variable `NM_CHECK_HOME`, the folder saved on the PC, or
`tools\nm_check` beside the workbook's folder; else it asks once), warns about unsaved changes (the window reads the last
save), writes the workbook path to a UTF-8 file in `%TEMP%` and starts `.venv\Scripts\pythonw.exe nm_window.pyw
--args-file <file>` without waiting. A start error goes to `%LOCALAPPDATA%\nm_check\last_error.txt` and a message box.
Scripted test entry without dialogs: `NM_KONTROL_TEST <tool folder>, <report file>, <start: True / False>`.

## Method in short

- Section from the picture: outline (fill #d5ffff), holes (#ffffff), one ellipse per bar (#000080); size from
  width = 2 × centroid y; the area must agree with GSD within 0.1 %, else the group is refused. Bar area = As / bar count.
- Concrete as GSD prints it: Whitney block (0.85 fc over β1 c, β1 AASHTO 5.6.2.2, εcu 0.003); steel elastic-perfectly
  plastic, the bar area taken out of the concrete. fy and Es from the GSD export when found, else fy from the tension end
  of GSD's curve (0.9 fy As) and Es = 200 GPa.
- Marin integrator, bisection tolerance 1 kN.

## Tests

```
cd tools/nm_check && .venv/Scripts/python -m unittest discover -s tests
```

Synthetic sections only; real-data runs are made on copies outside the repo.
