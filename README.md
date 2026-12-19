# Bridge_Releases

Public feed of the Excel VBA macros used by the Bridge design workbooks: model builders and
result readers for MIDAS Civil NX, and sheet, report-list, section and window tools. The
Bridge Inputs app downloads them from here; the workbooks' built-in updater installs them from the PC.

The `.bas` files and `manifest.txt` in this repository are generated from a private source
repository by `scripts/make_manifest.py --publish`. Do not edit module files here: the next
publish overwrites them.

## Files

| File | Holds |
|---|---|
| `manifest.txt` | One line per module: `id\|version\|changelog\|needs\|module`. `#` lines are comments. |
| `<id>.bas` | The full module text for that id, with `Attribute VB_Name` so it can also be imported by hand. |
| `sha256.txt` | SHA-256 sum of the manifest and every module. The app refuses a download that does not match. |
| `nm_check/` | `nm_check_setup.zip`, the setup of the N-M check tool: unpack it and run `nm_check_setup.cmd`, once per PC. |
| `.gitattributes` | `*.bas -text`: the modules keep their CRLF line ends, which VBA import needs. |

Manifest fields:

- `id`: the module's `SCRIPT_ID`, also the file name (`midas-core` -> `midas-core.bas`).
- `version`: `YYYY-MM-DD` plus one letter (`2026-11-30a`). The updater compares these labels
  as text, so every changed module gets a new label.
- `changelog`: short notes on the changes, newest first; may be empty.
- `needs`: ids this module calls, comma separated, may be empty.
- `module`: the module's name in the VBA project.

Every line has all five fields; the updater reads them by position.

## Published modules (25)

Current versions and changelogs are always authoritative in `manifest.txt`.

### MIDAS Civil NX model builders
| File (`<id>.bas`) | VBA module | Role |
|---|---|---|
| `midas-bridge-build.bas` | `MIDAS_KOPRU` | Whole-bridge static, seismic (TKDY DD1–DD3, P-Delta, multi-column piers, skew) and RTI models |
| `midas-ustyapi-build.bas` | `MIDAS_USTYAPI` | Superstructure staged (AASHTO Ec) and dynamic (Eurocode Ecm) models |
| `midas-abutment-build.bas` | `MIDAS_KENARAYAK` | Abutment models (Karma / Statik / Deprem, factored cases or combinations, front fill, skew) |
| `midas-foundation-build.bas` | `MIDAS_TEMEL` | Piled foundation group models (footing plates, piles with springs, pier load nodes & rigid links) |
| `dxf-alignment.bas` | `DXF_OKU` | Reads horizontal alignment centerline and crossing axis lines from a plan DXF |

### MIDAS Civil NX result, figure & GSD readers
| File (`<id>.bas`) | VBA module | Role |
|---|---|---|
| `midas-modal-read.bas` | `MIDAS_MOD` | Reads modal periods and mass participation and captures mode-shape figures |
| `midas-rti-read.bas` | `MIDAS_RTI` | Reads rail-structure interaction results and captures model figures |
| `midas-pier-forces.bas` | `MIDAS_AYAK` | Reads pier column forces (static & seismic incl. H-TKDY-EQ) into per-group data sheets |
| `midas-pile-loads.bas` | `MIDAS_KAZIK` | Reads pile-head envelope loads and GSD load blocks |
| `midas-abutment-figures.bas` | `MIDAS_KA_SEKIL` | Captures abutment model, load, plate moment/shear and pile moment-diagram figures |
| `gsd-report-reader.bas` | `GSD_OKU` | Imports MIDAS GSD Excel exports (section properties, values & pictures) |

### Chapter, sheet, template & list tools
| File (`<id>.bas`) | VBA module | Role |
|---|---|---|
| `chapter-manager.bas` | `BOLUM_YONETICI` | Creates/updates per-span chapter sheets, chains numbering and exports bearing loads |
| `pier-sheets.bas` | `ORTA_AYAK` | Manages per-group pier report/data sheets and three-way template sync |
| `foundation-sheets.bas` | `TEMEL_GRUP` | Manages per-group foundation report/data/GEO sheets, base-force pull and template sync |
| `abutment-sheets.bas` | `KENAR_AYAK` | Switches piled vs shallow foundation sheet sets and refreshes lists |
| `report-lists.bas` | `RAPOR_LISTE` | Rebuilds table of contents and table/figure lists with print areas and links |
| `input-pull.bas` | `DEGER_CAGIRMA` | Pulls shared `G_` inputs and numbering between workbooks |

### Girder & section tools
| File (`<id>.bas`) | VBA module | Role |
|---|---|---|
| `mak-ll.bas` | `MAK_LL` | Reads moving-load envelopes from the staged superstructure model |
| `kayip.bas` | `KAYIP` | Runs prestress-loss goal seek on girder design sheets |
| `kilif.bas` | `KILIF` | Draws strand sheathing diagrams |
| `kolon-dxf-export.bas` | `KOLON_DXF` | Exports hollow rectangular pier section DXFs (AutoCAD 2007 `AC1021`) for MIDAS GSD |

### Core, UI, updater & manuals
| File (`<id>.bas`) | VBA module | Role |
|---|---|---|
| `midas-core.bas` | `MIDAS_CORE` | Shared MAPI key, HTTP, JSON, `McAnchor` and file helpers |
| `macro-panel.bas` | `PANEL` | Runtime-built macro window (reads `'@TOOL` declarations from installed modules) |
| `bridge-macro-updater.bas` | `UPDATE` | Checks `manifest.txt` and updates installed and needed modules |
| `manuals.bas` | `KILAVUZ` | In-workbook HTML manuals |

## How a workbook updates

1. Excel: File > Options > Trust Center > Trust Center Settings > Macro Settings > tick
   **Trust access to the VBA project object model**. It is off by default and set per
   machine. Without it the updater can only report what is out of date.
2. In the workbook: the **MAKROLAR** button > Yardım > **Makro güncellemesi**, or `Alt+F8` >
   `CheckBridgeMacroUpdates`.
3. Since `UPDATE` 2026-12-19a the updater uses no network. The Bridge Inputs app downloads the released
   macros to `%LOCALAPPDATA%\BridgeMacros\feed` when it opens; on a PC without them the updater says so.
   An older updater still reads this repository directly and replaces itself with the new one.
4. The updater reads `manifest.txt` there, compares it with the `SCRIPT_VERSION` of each module in
   the workbook, lists what is older, and replaces those modules only after a Yes.

What it does and does not do:

- It replaces the modules a workbook already has. It adds a module only when an installed one
  needs it (the `needs` field, for example the shared `midas-core`). Any other new module is
  imported once by hand (VBA editor: File > Import File).
- A module newer than the feed copy is shown as ahead and never replaced.
- A download without a `SCRIPT_ID`, or with a version other than the manifest's, is refused.
  GitHub's raw files can lag a few minutes after a publish, so a refused download (in the app or
  an older updater) right after a release only means: try again later.
- It replaces module code only. UserForm layouts are not shipped; the macro window builds its
  forms at run time.

## Not here

This feed holds macro code, its lists and the N-M check setup only. Workbooks, models and API keys are never
published here.
