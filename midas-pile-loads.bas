Attribute VB_Name = "MIDAS_KAZIK"
Option Explicit
' ============================================================================
'  MIDAS_KAZIK - pile-head envelope loads of the abutment model open in Civil NX into KAZIK_UC of the
'  abutment workbook (8'6 KA1 / KA2, piled = KAZIKLI). Owner 2026-11-17 / 2026-11-19.
'
'  Macro window (MAKROLAR) > MIDAS sonuclari > Kazik uc yukleri, or MIDAS_KAZIK_OKU.
'  Reads the model OPEN in Civil NX through the MAPI; it writes nothing to the model.
'  Piles (hook PileHeads, owner 2026-11-19: no check against the KA_KAZIK_* inputs, the foundation
'  builder will be overhauled): the beam elements of structure group KAZIK (MIDAS_KENARAYAK) form one
'  chain per pile (J node of one = I node of the next); the head is the upper end of the chain
'  (I end of the top element for the KA builder). A new builder only needs a new PileHeads.
'  Pile choice (owner 2026-11-23: choose the piles, default the regular ones, addable): window field Kaziklar =
'  1 group KAZIK (default), 2 group KAZIK + added, 3 only the chosen ones. For 2 and 3 a list is asked: element
'  numbers as Civil NX writes them (2597 2617, 2597to3177by20) and structure-group names, separated by spaces or
'  commas. The box is filled with the elements selected in Civil NX (GET view/SELECT), or with the last list when
'  nothing is selected (it is kept in the source cell between square brackets, so the static and the seismic
'  model are read with the same piles). Connected line elements of the list are one chain = one pile, head = its
'  upper end; a single element is read at its upper end. Order: the regular piles by element, then the added ones.
'  Loads: envelopes ENV_SER, ENV_STR, ENV_DEP of db/LCOM-GEN, read as NAME(CB:max) and NAME(CB:min)
'  (a plain (CB) answers nothing, measured 2026-11-16), Beam Force table at the head end.
' Separate models (owner 2026-11-19, MIDAS_KENARAYAK model gate Statik / Deprem): only the envelopes the open
' model has are read (at least one); the columns and raw rows of the others are kept when the pile list
' (elements in order) is the one already in KAZIK_UC, else they are emptied; the stamp names what was read and, for
' each kept envelope, the read it came from: <read> [envelopes], then per source: <envelopes> kept from: <read> [envelopes].
'  Sign (owner 2026-11-17): MIDAS max = tension side, min = compression side; report compression +:
'     Min = -Axial(ENV max), Mak = -Axial(ENV min), for Servis (ENV_SER), Dayanim (ENV_STR), Deprem (ENV_DEP).
'  KAZIK_UC (names, created at the defaults when missing):
'     M_KAZIK_DAMGA  stamp (model, date)        M_KAZIK_ADET  pile count     M_KAZIK_KAYNAK  pile-list source
'     M_KAZIK_TABLO  one row per pile, by element: No, Elem, node, x, y, Sira, Kolon, Servis Min / Mak,
'                    Dayanim Min / Mak, Deprem Min / Mak (values)
'     M_KAZIK_HAM    raw head forces as MIDAS gives them, 6 rows per pile (Elem, Load, Part, Axial,
'                    Shear-y, Shear-z, Torsion, Moment-y, Moment-z)
'  The report tables read row k of M_KAZIK_TABLO by formula and grow with the pile count
'  (KAZIK_SAYFALARI_YENILE_SESSIZ, run after every read):
'     2A_KAZIK per-pile table  36 piles per page, extra pages = copies of its base page (M_KAZIK_SAYFA1)
'     2A_KAZIK 8.6.7           45 piles per page, extra pages = copies of its base page (M_KAZIK_SAYFA2)
'                              without the heading rows; M_KAZIK_SAYFA3 = the page after them (8.6.8)
'     GEO_KAZIK                one row per pile (at least 35) in M_KAZIK_GEO, cells inserted / deleted
'  then the page numbers of 2A_KAZIK are chained again, the print areas set and the lists rebuilt
'  (RAPOR_LISTE); G_SON_NUMARA follows the last page, so the next workbook continues from it.
'  Second tool (owner 2026-11-23: the same for MIDAS_CIKTISI_KAZIK, let me pick the elements): MIDAS_KAZIK_GSD_OKU,
'  window > Kazik tesirleri (GSD). Reads the forces of chosen pile elements for every combination that ENV_SER,
'  ENV_STR and ENV_DEP of the open model are made of (load case or combination, as the envelope lists them) into
'  the GSD load block of MIDAS_CIKTISI_KAZIK: M_TESIR_BLOK (CW26:DE3839) = counter, No, name
'  '<combination>_<element>_<I|J>', Pu = -Axial (compression +), My, Mz, Vy, Vz, T (kN, kN.m) as values; formulas
'  of the block are replaced, the pasted table right of it is not read and not touched. Elements: 1 pile heads of
'  group KAZIK, 2 pile heads + the list, 3 only the list; here every listed element is read by itself, at its upper
'  end. Static (ENV_SER, ENV_STR) and seismic (ENV_DEP) models are read one after the other, in any order: the rows
'  of the other kind stay (seismic = names that start with TKDY- or H-TKDY-), static rows first. Stamps M_TESIR_STATIK
'  / M_TESIR_DEPREM (DG2, DG3), element list M_TESIR_SECIM (DG4, used as the default of the next read).
'  Foundation workbook (8'8, 2026-11-23): the report sheet is 2_KAZIK (no 8.6.7 page; M_KAZIK_SAYFA1 = per-pile page,
'  M_KAZIK_SAYFA3 = the page after it), GEO_KAZIK has K:Q only (M_KAZIK_GEO).
'  Group mode (owner 2026-11-27, docs/global-input/foundation-stage4-plan.md) = a workbook with the name T_GRUP_TABLO
'  AND a sheet SABLON_MIDAS (8'8 with foundation group sheets); every other workbook runs all of the above as before.
'  One Civil NX model per foundation group (one footing with its piles, the forces of every pier of the group as load
'  cases) with per-pier envelopes ENV_SER_<pier>, ENV_STR_<pier>, ENV_DEP_<pier> (pattern ENV_PIER_FMT, one place).
'  Group = the active sheet's group (group sheet: M_TEMEL_ZINCIR cell 1, _Y sheet: M_TEMEL_Y_NO, data sheet:
'  M_TESIR_NO), else picked from the piled groups; scripted entries take it as their last argument (required there).
'  Piers = T_GRUP_NO beside G_AYAK_TABLOSU, in table order; a group whose Temel Tip (column 7) is not KAZIKLI stops.
'  Data sheet = the sheet whose sheet-level M_TESIR_NO is the group, never a SABLON_ sheet; its cells only through its
'  sheet-level names (a missing one stops: apply the data template); no workbook-level M_KAZIK_* name is ever made.
'  Kazik uc yukleri: one read writes every pier whose envelopes are in the model: rows by pier (table order), then pile
'  as above (No, Sira, Kolon per pier), the pier in M_KAZIK_AYAK, the envelope-keep rule above per pier; one stamp row
'  per pier in M_KAZIK_AYAK_DAMGA (pier, stamp as above, pile list), the summary 'n / m ayak: .. | eksik: .. | model |
'  time' in M_KAZIK_DAMGA, M_KAZIK_ADET = all rows. A pier without envelopes in the model keeps its rows (eksik); rows
'  of piers that left the group and rows without a pier are dropped and named. Then TEMEL_GRUP_YENILE_SESSIZ of
'  TEMEL_GRUP (per-pile pages, GEO, numbers, lists) instead of the page growth above.
'  Kazik tesirleri (GSD): the single combinations of each pier's envelopes, rows by pier (static, then seismic) named
'  '<combination>_<pier>_<element>_<I|J>' ('<combination>_<element>_<I|J>' when the combination name holds the pier as
'  a whole word); a pier keeps its rows of the model kind not read, and all its rows when it is not in the model; rows
'  of no pier of the group are dropped; stamps per pier in M_TESIR_AYAK_DAMGA (pier, static, seismic); the capacity of
'  M_TESIR_BLOK is checked before anything is read or written.
'  Bridge model source (owner 2026-12-03, docs/global-input/bridge-py-gate-plan.md section 15, S8 / Q8), group mode only:
'  when the model open in Civil NX is the whole-bridge model of MIDAS_KOPRU with piles (db/PJCF COMMENT with
'  midas-bridge-build and the pile tag '; Kazik ', structure group SG_KAZIK = every pile of every KAZIKLI pier), both tools
'  read its seismic envelope ENV_DEP (8 TKDY-EQ + 8 H-TKDY-EQ) for the groups of the window field Gruplar (Tumu = every
'  piled group, Secili gruplar = ticked in PANEL.UiTicks); Servis / Dayanim always come from the group model (MIDAS_TEMEL).
'  A static bridge model (no ENV_DEP) and a bridge model without piles stop with a message. Detection (BrProbe) reads
'  db/PJCF before the group is picked; for any other model, or without a key or an answer, the code above runs as before.
'  Pile mapping (BrMap, checked before anything is read or written; a failed check stops and names the pier): the heads
'  of SG_KAZIK by element come in one block per KAZIKLI pier named P<n> with a foundation group, in bridge order (P1, P2
'  ...), nPx x nPy heads (T_KAZIK_ADET_X / _Y on the group's row of T_GRUP_TABLO); pile No = p + 1, p = nPy x j + k (j
'  along the bridge = Kolon - 1, k along the cap = Sira - 1), as MIDAS_TEMEL numbers its piles. Checks: head count = the
'  sum of the grids; per block one element ANGLE; with phi = -ANGLE about the block centre u = dX cos phi + dY sin phi
'  forms nPx rows at T_KAZIK_ARALIK_X and v = -dX sin phi + dY cos phi nPy rows at _Y (rows = values within 0.01 m); that
'  pile order; a centre other than the block before. No axis transform: in the pier frame the pile axes are MIDAS_TEMEL's.
'  Kazik uc yukleri: per pier of the chosen groups only Deprem Min / Mak (columns 12 / 13) and the two ENV_DEP raw rows of
'  each pile are replaced; the rest of the rows stays when the pier has as many rows as piles numbered No 1..n (keep key
'  pier + No, owner), else its rows are written new from the bridge model (Elem, head node, global x / y, Sira / Kolon of
'  the pier frame) with Servis / Dayanim empty, named in the summary; pier stamp '<model> | <time> [ENV_DEP] || ENV_SER,
'  ENV_STR kept from: <read>' (the StampSource form); M_KAZIK_DAMGA as above; M_KAZIK_KAYNAK not changed; every group is
'  made ready before the first is written; then TEMEL_GRUP_YENILE_SESSIZ once. The Kaziklar field is not used here.
'  Kazik tesirleri (GSD): the members of ENV_DEP for the elements of the field Elemanlar (1 the heads of every pile of the
'  chosen groups' piers, 2 heads + the list, 3 only the list; a listed element goes to the pier whose pile holds it, one in
'  no pier of a chosen group is named and skipped); rows '<comb>_<pier>_<elem>_<I|J>' replace the seismic rows of each
'  pier, its static rows stay; every group's block is checked (before the read, and exactly before the first write).
'  Bridge Deprem stays (owner 2026-12-03): a bridge read marks its stamps with BR_MARK ('Kopru modeli: ', the pier stamp
'  of M_KAZIK_AYAK_DAMGA column 2 and the seismic column 3 of M_TESIR_AYAK_DAMGA; a stamp holding BR_MARK or
'  midas-bridge-build counts as marked). A later group-model read never writes the Deprem columns or the ENV_DEP raw rows
'  of a marked pier (ENV_DEP_<pier> is not used for it): the pier's old rows are matched by pier + No with the same count
'  (identity and the envelopes read now from the group model, Deprem and the other kept columns from the old row of the
'  same No, 'Deprem stays from the bridge model'); with another count Deprem is left empty and the summary says the
'  bridge Deprem was dropped and the bridge model must be read again; the marker stays in the stamp (a segment 'ENV_DEP
'  empty, bridge read needed; ...') until the next bridge read. A group-model GSD read reads only the static rows of a
'  pier whose seismic stamp is marked and keeps its seismic rows. Unmarked piers: exactly as 2026-11-27a.
'  Eylemsizlik (owner 2026-12-17, docs/plans/abutment-inertial-axial-plan.md E1, E2, E6, E11), abutment workbooks only: window
'  field Okunacak tesir = Eylemsizlik reads the axial forces of the envelope ENV_DEP_Y at the pile heads of the open model:
'  the bridge model of MIDAS_KOPRU (PJCF COMMENT; group SG_KA_KAZIK, the abutment KA_SECIM) or an own abutment model (group
'  KAZIK, else SG_KA_KAZIK, or the chosen elements). The piles are those of M_KAZIK_TABLO, matched by position (EYL_TOL):
'  bridge model turned by the chord angle, own model in the axes of the KA model (a regular grid looks the same when turned,
'  so the model axes cannot be checked; the scripted entries take an angle); another count or layout stops. Written: only
'  the block Y:AP of KAZIK_UC, names M_KAZIK_EYL (No, Elem KA, Elem model, node, x KA, y KA, Min, Mak), _HAM, _DAMGA, _ADET,
'  _KAYNAK, _DURUM (OK while the rows belong to the pile table, else 'okunmadi'), _OZET. The normal read never writes it.
'  Before the write the window shows the model, the match, the members of ENV_DEP_Y and, for an own model, its masses.
'  Entries: MIDAS_KAZIK_EYL_RUN, _EYL_PLANYAZ <report file> [, 1 / 3, list, angle], MIDAS_KAZIK_EYL_TEST_YAZ (no model).
'  Kinematik (owner 2026-12-18, docs/plans/abutment-second-phase-plan.md S11-S14), second phase abutment workbook
'  (foundation workbook with group sheets: next paragraph):
'  window field Okunacak tesir = Kinematik reads no model. It reads the file kuvvet_<group>.csv that step 2 of
'  MIDAS_KINEMATIK writes beside its k_eq file (stamp line, header KIN_HEAD, since 2026-12-19a + pier;no; one row per pile and push:
'  increments = last push step - DL state, MIDAS signs, and the DL + kinematic axial). Every pile of M_KAZIK_TABLO must
'  be in the file for each push it holds, and no other pile, matched by element number (the open-model route of
'  MIDAS_KINEMATIK keeps the model's numbers; a grid-route file stops). Written: KAZIK_UC_KIN M_KIN_TABLO (B3:K2016, name since 2026-12-18b; Elem, Load X / Y,
'  Part, Axial, Shear-y, Shear-z, Torsion, Moment-y, Moment-z, Axial DL+K), beside it M_KIN_OLU (since 2026-12-22a; dead load
'  Axial, Shear-y, Shear-z, Moment-y, Moment-z of the same row, MIDAS signs), stamp M_KIN_DAMGA (L1); the formulas of
'  KAZIK_UC_ITME combine them for 3_KAZIK_ITME. Entries: MIDAS_KAZIK_KIN_RUN <report file>, <csv> [, plan only [, group]].
'  Kinematik in group mode (owner 2026-12-21, docs/plans/foundation-second-phase-plan.md), only with T_DEPREM_DUZEYI = DD1 and
'  the sheet-level name M_KIN_TABLO on the group's data sheet; every other group workbook is refused. The file is the
'  kuvvet_<group>.csv of a pier group (21 columns, stamp axes=pier, route=model, every pier of the group finished); piers and
'  piles are matched by the columns pier and no. Written: M_KIN_TABLO (15 columns, header row above it: Ayak, No, x, y, N_DL,
'  push X: N, Vy, Vz, My, Mz, push Y: the same) and M_KIN_OLU (4 columns: Vy, Vz, My, Mz of the dead loads), one row per pier (pier-table order) and pile (No ascending); N and N_DL
'  compression + (the file has tension +), V and M with the MIDAS signs; x, y in the pier's own axes; stamp M_KIN_DAMGA, row
'  count M_KIN_ADET; then TEMEL_GRUP_YENILE_SESSIZ. A file that is not complete or not of this group writes nothing.
'  MAPI key: read by MIDAS_CORE (G_MAPI_KEY, INPUT!T3, MIDAS_MAPI_KEY, asked; memory only).
'  Test entries: MIDAS_KAZIK_RUN <report file> [, 1 / 2 / 3, list] (no questions), MIDAS_KAZIK_PLAN [1 / 2 / 3,
'  list] (piles and envelopes of the open model; nothing is read from the result tables or written),
'  MIDAS_KAZIK_PLANYAZ <report file> [, 1 / 2 / 3, list] (the plan into a file), MIDAS_KAZIK_GSD_RUN and
'  MIDAS_KAZIK_GSD_PLANYAZ <report file> [, 1 / 2 / 3, list] (the same for the GSD block), MIDAS_KAZIK_TEST_YAZ n,
'  <report file> (n made-up piles into KAZIK_UC without a model, then the pages; for the growth tests) [, envelopes as
'  ENV_SER|ENV_STR, stamp text, force added to every axial] (a partial read; for the stamp tests) [, group, piers in
'  the model as P2|P3 (default all piers of the group)], MIDAS_KAZIK_GSD_TEST_YAZ n, nComb, <report file> [, S / D
'  (static / seismic only), stamp text, group, piers] (n made-up elements x nComb combinations into the GSD block,
'  without a model). In group mode every scripted entry takes the group number as its last argument.
'  Bridge model: MIDAS_KAZIK_RUN, _PLAN, _PLANYAZ, _GSD_RUN and _GSD_PLANYAZ take a groups text after the group number
'  ('1|3'; empty = that group number when it is > 0, else every piled group); the plans list the mapping pile by pile.
' ============================================================================

Private Const SCRIPT_ID As String = "midas-pile-loads"
Private Const SCRIPT_VERSION As String = "2026-12-22a"
Private Const SCRIPT_CHANGELOG As String = "Kinematik reads the dead load shears and moments of the pile heads too (M_KIN_OLU, for G + 1.0K + 0.5E and G + 1.0E + 0.5K); a file of MIDAS_KINEMATIK before 2026-12-22a stops. 2026-12-21c: Kinematik also in the second phase (DD1) foundation workbook with group sheets: the piers and piles of kuvvet_<group>.csv into M_KIN_TABLO of the group's data sheet, matched by pier and pile No. 2026-12-21b: EylPiles / EylPeaks: the pile match of the Eylemsizlik read and its moments for the pile diagrams of MIDAS_KA_SEKIL. 2026-12-21a: Abutment workbooks with the gate KA_KKZE_SAYFA = 0 (no KKZE in AKIS): the Eylemsizlik read stops and the 8.6.7 pages stay hidden when pages are added. 2026-12-19b: Run from the project input app, the app gives the file (the Excel file window stays for every other start)."
Private Const SCRIPT_NEEDS As String = "midas-core"   ' UPDATE adds this module when the workbook lacks it
' macro-window row(s) of this module (PANEL reads them): order|group|title|macro|sheet|text|fields[|modules]
'@TOOL 84|MIDAS sonu\u00E7lar\u0131|Kaz\u0131k u\u00E7 y\u00FCkleri|MIDAS_KAZIK_OKU||Civil NX'te a\u00E7\u0131k modelden kaz\u0131k ba\u015Flar\u0131n\u0131n zarf y\u00FCklerini okur. Kenar ayak modeli: ENV_SER / ENV_STR / ENV_DEP, kenar ayak dosyas\u0131nda KAZIK_UC'ye, temel gruplu dosyada grubun MIDAS_ sayfas\u0131na (k\u00F6pr\u00FC modelinden yaln\u0131z ENV_DEP). Eylemsizlik (yaln\u0131z kenar ayak dosyas\u0131): genel modelden ya da kenar aya\u011F\u0131n kendi deprem modelinden ENV_DEP_Y, yaln\u0131z Eylemsizlik s\u00FCtunlar\u0131na; kaz\u0131klar konumla e\u015Flenir. Kinematik: temel gruplu DD1 dosyas\u0131nda da. Kaz\u0131k listesi Civil NX'te se\u00E7ili elemanlarla sorulur. Modele bir \u015Fey yazmaz.|tesir~Okunacak tesir~c~Kenar ayak modeli/Eylemsizlik (ENV_DEP_Y)/Kinematik (KKZE dosyas\u0131);kazik~Kaz\u0131klar~c~KAZIK grubu/KAZIK grubu + ek/Yaln\u0131z se\u00E7ilen~tesir=1,2;grup~Gruplar (k\u00F6pr\u00FC modeli)~c~T\u00FCm\u00FC/Se\u00E7ili gruplar~tesir=1,2
'@TOOL 85|MIDAS sonu\u00E7lar\u0131|Kaz\u0131k tesirleri (GSD)|MIDAS_KAZIK_GSD_OKU||Civil NX'te a\u00E7\u0131k modelden kaz\u0131k elemanlar\u0131n\u0131n tesirlerini (zarflar\u0131n kombinasyonlar\u0131, tek tek) GSD y\u00FCk blo\u011Funa okur (MIDAS_CIKTISI_KAZIK ya da temel grubunun MIDAS_ veri sayfas\u0131; grupta her ayak ayr\u0131 sat\u0131rlarla): ad, Pu, My, Mz, Vy, Vz, T. Statik ve deprem modeli ayr\u0131 ayr\u0131 okunur, di\u011Ferinin sat\u0131rlar\u0131 kal\u0131r. Elemanlar: kaz\u0131k ba\u015Flar\u0131, ba\u015Flar + ek ya da yaln\u0131z se\u00E7ilen; liste, Civil NX'te se\u00E7ili elemanlarla dolu sorulur. Modele bir \u015Fey yazmaz. K\u00F6pr\u00FC modelinde (MIDAS_KOPRU) se\u00E7ilen gruplar\u0131n deprem sat\u0131rlar\u0131 okunur, statik sat\u0131rlar kal\u0131r.|kazik~Elemanlar~c~Kaz\u0131k ba\u015Flar\u0131/Kaz\u0131k ba\u015Flar\u0131 + ek/Yaln\u0131z se\u00E7ilen;grup~Gruplar (k\u00F6pr\u00FC modeli)~c~T\u00FCm\u00FC/Se\u00E7ili gruplar

Private Const MSG_TITLE As String = "MIDAS_KAZIK"
Private Const SH_UC As String = "KAZIK_UC"
Private Const SH_GSD As String = "MIDAS_CIKTISI_KAZIK"   ' GSD data sheet of the piles
Private Const SH_REP As String = "2A_KAZIK"
Private Const SH_REP2 As String = "2_KAZIK"               ' foundation workbook (8'8): no 8.6.7 page
Private Const SH_GEO As String = "GEO_KAZIK"
Private Const PILE_GROUP As String = "KAZIK"
Private Const MODE_GROUP As Long = 1       ' piles of group KAZIK
Private Const MODE_ADD As Long = 2         ' group KAZIK + the list
Private Const MODE_ONLY As Long = 3        ' only the list
Private Const ENV_LIST As String = "ENV_SER|ENV_STR|ENV_DEP"
Private Const MAX_PILES As Long = 1000
Private Const PG As Long = 46              ' rows per report page (printed 45 + 1 blank)
Private Const PG_FIRST As Long = 2         ' first row of page 1
Private Const PER1 As Long = 36            ' piles per page, 2A_KAZIK per-pile table
Private Const PER2 As Long = 45            ' piles per page, 8.6.7 (3 blocks of 15)
Private Const GEO_MIN As Long = 35         ' rows of the GEO_KAZIK table at least
Private Const COL_W As Long = 23           ' W: page number, row top + 43
Private Const TYPE_NAMES As String = "KA_TEMEL_TIPI|T_TEMEL_TIPI"
Private Const STAMP_SEP As String = " || "                ' between the parts of the stamp
Private Const STAMP_KEPT As String = " kept from: "
Private Const STAMP_NONE As String = "an earlier read (not recorded)"
' group mode (foundation workbook with group sheets, owner 2026-11-27; contract in foundation-stage4-plan.md)
Private Const ENV_PIER_FMT As String = "<ENV>_<PIER>"   ' envelope of one pier in a group model: ENV_SER_P4 (the one place)
Private Const N_GTAB As String = "T_GRUP_TABLO"          ' group table: row = group, column 2 = its name
Private Const N_GROUP As String = "T_GRUP_NO"            ' Grup No beside the pier table
Private Const N_PIERS As String = "G_AYAK_TABLOSU"       ' pier table: column 1 = pier, column COL_TYPE = Temel Tip
Private Const COL_TYPE As Long = 7
Private Const TYPE_PILED As String = "KAZIKLI"
Private Const TPL_DATA As String = "SABLON_MIDAS"        ' data template: with N_GTAB it turns the group mode on
Private Const TPL_PFX As String = "SABLON_"              ' templates are never read or written
Private Const M_CHAIN As String = "M_TEMEL_ZINCIR"       ' group sheet: the group number in its first cell
Private Const M_Y_NO As String = "M_TEMEL_Y_NO"          ' _Y sheet: =group
Private Const M_DATA_NO As String = "M_TESIR_NO"         ' data sheet: =group
Private Const REFRESH_MACRO As String = "TEMEL_GRUP.TEMEL_GRUP_YENILE_SESSIZ"
' bridge model source (group mode only, owner 2026-12-03, bridge-py-gate-plan.md section 15; facts of MIDAS_KOPRU 2026-12-01a)
Private Const BR_ID As String = "midas-bridge-build"     ' PJCF COMMENT of a MIDAS_KOPRU model
Private Const BR_TAG As String = "; Kazik "              ' ... built with the pile foundation gate (MIDAS_KOPRU FndTag)
Private Const BR_GROUP As String = "SG_KAZIK"             ' structure group of every pile element of the bridge model
Private Const BR_ENV As String = "ENV_DEP"               ' its seismic envelope (TKDY-EQ and H-TKDY-EQ combinations)
Private Const BR_TOL As Double = 0.01                    ' m: one row of piles, the spacing check, distinct block centres
Private Const BR_ANG_TOL As Double = 0.001               ' deg: one element ANGLE per pier
Private Const BR_PI As Double = 3.14159265358979
Private Const GATE_NAME As String = "KA_KKZE_SAYFA"      ' INPUT cell of the abutment workbooks: 1 = Eylemsizlik in the report, 0 = not
Private Const EYL_ENV As String = "ENV_DEP_Y"            ' envelope of the Y-main combinations (Eylemsizlik)
Private Const EYL_GROUP As String = "SG_KA_KAZIK"        ' abutment piles of the bridge model
Private Const EYL_TOL As Double = 0.02                   ' m: position match of a pile
Private Const EYL_GAP As Double = 12#                    ' m: piles nearer than this are of one abutment
Private mGiven As Object                                 ' EylPiles: model tables read by the caller (TableGet)
Private Const BR_MARK As String = "Kopru modeli: "        ' start of a bridge read's stamp: its Deprem stays (owner 2026-12-03)
Private Const BR_DROP As String = " empty, bridge read needed; bridge Deprem was from: "   ' after ENV_DEP: keeps the mark
Private Const N_NPX As String = "T_KAZIK_ADET_X"         ' group-row inputs of 8'8 (as MIDAS_TEMEL reads them)
Private Const N_NPY As String = "T_KAZIK_ADET_Y"
Private Const N_SPX As String = "T_KAZIK_ARALIK_X"
Private Const N_SPY As String = "T_KAZIK_ARALIK_Y"
Private Const SH_KIN As String = "KAZIK_UC_KIN"           ' second phase abutment workbook: kinematic pile-head forces
Private Const KIN_HEAD As String = "group;dir;elem;head_node;part;X;Y;N;Vy;Vz;T;My;Mz;N_DL;N_total"   ' = MIDAS_KINEMATIK KUV_HEAD to 2026-12-18b; since 2026-12-19a + KIN_HEAD2
Private Const KIN_HEAD2 As String = ";pier;no"
Private Const KIN_HEAD3 As String = ";Vy_DL;Vz_DL;My_DL;Mz_DL"   ' since 2026-12-22a: the DL state's shears and moments; a file without them stops
Private Const KIN_ROWS As Long = 2014                     ' B3:K2016 (2 rows per pile)
Private Const N_LEVEL As String = "T_DEPREM_DUZEYI"       ' foundation workbook: earthquake level, DD1 = second phase
Private Const LEVEL_2 As String = "DD1"
Private Const KIN_COLS As Long = 15                       ' M_KIN_TABLO of a group's data sheet
Private Const KIN_DL_KN As Double = 0.5                   ' N_DL of the X and Y rows of a pile: allowed difference, kN ...
Private Const KIN_DL_PART As Double = 0.005               ' ... or this part of it, whichever is larger

Private mScripted As Boolean
Private mLog As String

' ============================================================================
Public Sub MIDAS_KAZIK_OKU()
    Dim s As String
    mScripted = False
    If UiIdx("tesir", 1) = 2 Then
        s = RunEyl(False, UiIdx("kazik", MODE_GROUP), "", 0)
    ElseIf UiIdx("tesir", 1) = 3 Then
        s = RunKin(False, "")
    Else
        s = RunRead(False, UiIdx("kazik", MODE_GROUP), "")
    End If
    UiMsg s, IIf(Left$(s, 8) = "STOPPED:", vbExclamation, vbInformation), MSG_TITLE
End Sub

Public Sub MIDAS_KAZIK_RUN(ByVal reportFile As String, Optional ByVal pileMode As Long = 1, Optional ByVal pileList As String = "", Optional ByVal grp As Long = 0, Optional ByVal groups As String = "")
    mScripted = True
    WriteText reportFile, RunRead(False, pileMode, pileList, grp, groups)
End Sub

Public Function MIDAS_KAZIK_PLAN(Optional ByVal pileMode As Long = 1, Optional ByVal pileList As String = "", Optional ByVal grp As Long = 0, Optional ByVal groups As String = "") As String
    mScripted = True
    MIDAS_KAZIK_PLAN = RunRead(True, pileMode, pileList, grp, groups)
End Function

Public Sub MIDAS_KAZIK_PLANYAZ(ByVal reportFile As String, Optional ByVal pileMode As Long = 1, Optional ByVal pileList As String = "", Optional ByVal grp As Long = 0, Optional ByVal groups As String = "")
    WriteText reportFile, MIDAS_KAZIK_PLAN(pileMode, pileList, grp, groups)
End Sub

' n made-up piles (elements 14000.., 4 per row, 3 m spacing) into KAZIK_UC, then the pages; for tests. Group mode: into
' the group's data sheet for the piers of pierList (P2|P3; "" = every pier of the group), then the pages by TEMEL_GRUP
Public Sub MIDAS_KAZIK_TEST_YAZ(ByVal n As Long, ByVal reportFile As String, Optional ByVal envUse As String = "", Optional ByVal tag As String = "", Optional ByVal addP As Double = 0, Optional ByVal grp As Long = 0, Optional ByVal pierList As String = "")
    Dim heads As Collection, res As Object, i As Long, e As Long, s As String, env As Variant, j As Long
    On Error GoTo Fail
    mScripted = True: mLog = ""
    If GroupMode(ThisWorkbook) Then WriteText reportFile, TestGroup(n, envUse, tag, addP, grp, pierList): Exit Sub
    If n < 1 Or n > MAX_PILES Then Err.Raise vbObjectError + 1, , "n must be 1.." & MAX_PILES & "."
    Set heads = New Collection
    Set res = CreateObject("Scripting.Dictionary")
    For i = 1 To n
        e = 13999 + i
        heads.Add Array(e, e, ((i - 1) Mod 4) * 3#, ((i - 1) \ 4) * 3#, "I")
        j = 0
        For Each env In Split(ENV_LIST, "|")
            j = j + 1
            res(e & "|" & env & "|max") = Array(-(j * 1000 + i + addP), 1, 2, 3, 4, 5, "I[" & e & "]")
            res(e & "|" & env & "|min") = Array(-(j * 1000 + 500 + i + addP), 1, 2, 3, 4, 5, "I[" & e & "]")
        Next env
    Next i
    If tag = "" Then tag = "TEST " & n & " piles | " & Format$(Now, "yyyy-mm-dd hh:nn")
    s = WriteUc(ThisWorkbook, heads, res, tag, "test (MIDAS_KAZIK_TEST_YAZ)", envUse)
    s = s & PagesRefresh(ThisWorkbook)
    WriteText reportFile, "Done. " & s & mLog
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    WriteText reportFile, "STOPPED: " & Err.Description & IIf(Len(mLog) > 0, vbCrLf & mLog, "")
End Sub

' report pages (2A_KAZIK, GEO_KAZIK) for the pile count in KAZIK_UC; "" or a log, "FAIL:..." on an error
Public Function KAZIK_SAYFALARI_YENILE_SESSIZ() As String
    On Error GoTo Fail
    If GroupMode(ThisWorkbook) Then KAZIK_SAYFALARI_YENILE_SESSIZ = GroupRefreshRaw(ThisWorkbook): Exit Function
    KAZIK_SAYFALARI_YENILE_SESSIZ = PagesRefresh(ThisWorkbook)
    Exit Function
Fail:
    Application.ScreenUpdating = True
    Application.CutCopyMode = False
    KAZIK_SAYFALARI_YENILE_SESSIZ = "FAIL:" & Err.Description
End Function

' ============================================================================
Private Function RunRead(ByVal planOnly As Boolean, ByVal pileMode As Long, ByVal pileList As String, Optional ByVal grp As Long = 0, Optional ByVal groups As String = "") As String
    Dim wb As Workbook, pj As String, tag As String, t As String, lc As Object, heads As Collection, src As String
    Dim keys As String, h As Variant, res As Object, s As String, k As Variant, envs As Object, miss As String, envUse As String, ans As Variant
    On Error GoTo Fail
    mLog = ""
    Set wb = ThisWorkbook
    If GroupMode(wb) Then RunRead = RunReadGroup(planOnly, pileMode, pileList, grp, groups): Exit Function

    ' ---- the workbook ----
    t = TemelTipi(wb)
    If Len(t) > 0 And t <> "KAZIKLI" Then RunRead = "STOPPED: the foundation type is " & t & ", not KAZIKLI: the pile sheets are hidden, nothing was read.": Exit Function
    If SheetOf(wb, SH_UC) Is Nothing Then RunRead = "STOPPED: this workbook has no sheet " & SH_UC & ".": Exit Function
    CheckUcLayout wb.Worksheets(SH_UC)

    ' ---- the model ----
    If Not McGetKey(wb, Not mScripted, MSG_TITLE) Then RunRead = "STOPPED: no MAPI key: nothing was read.": Exit Function
    Logp "Civil NX: model"
    If Not Api("GET", "db/PJCF", "", pj) Then
        If Left$(pj, 10) = "HTTP error" Or pj = "" Then RunRead = "STOPPED: Civil NX does not answer (is it open, is the MAPI connected?). " & Left$(pj, 200): Exit Function
        pj = ""
    End If
    tag = ModelTag(pj)
    Logp "Civil NX: combinations"
    Set lc = TableGet("LCOM-GEN")
    If lc Is Nothing Then Err.Raise vbObjectError + 4, , "The open model (" & tag & ") has no load combinations (db/LCOM-GEN)."
    Set envs = CreateObject("Scripting.Dictionary")
    For Each k In lc.keys
        envs(UCase$(CStr(lc(k)("NAME")))) = True
    Next k
    For Each k In Split(ENV_LIST, "|")
        If envs.Exists(CStr(k)) Then
            envUse = envUse & IIf(envUse = "", "", "|") & k
        Else
            miss = miss & IIf(miss = "", "", ", ") & k
        End If
    Next k
    If Len(envUse) = 0 Then Err.Raise vbObjectError + 5, , "The open model (" & tag & ") has none of the envelopes " & Replace(ENV_LIST, "|", ", ") & ": open the abutment model built by MIDAS_KENARAYAK."
    If UiStopped() Then RunRead = "STOPPED: by the user.": Exit Function
    If pileMode < MODE_GROUP Or pileMode > MODE_ONLY Then pileMode = MODE_GROUP
    If pileMode <> MODE_GROUP And Not mScripted Then
        Logp "Civil NX: selected elements"
        ans = AskPiles(CellTxt(McAnchor(wb.Worksheets(SH_UC), "M_KAZIK_KAYNAK", "B4").Value), pileMode, False)
        If VarType(ans) = vbBoolean Then RunRead = "STOPPED: nothing was read.": Exit Function
        pileList = CStr(ans)
    End If
    Logp "Civil NX: piles (" & IIf(pileMode = MODE_ONLY, "", PILE_GROUP & ", ") & "elements, nodes)"
    Set heads = PileHeads(src, pileMode, pileList)
    If heads.Count > MAX_PILES Then Err.Raise vbObjectError + 6, , heads.Count & " piles, KAZIK_UC holds " & MAX_PILES & "."
    For Each h In heads
        keys = keys & IIf(keys = "", "", ",") & h(0)
    Next h

    If planOnly Then
        s = "PLAN. Model: " & tag & vbCrLf & "Envelopes: " & Replace(envUse, "|", ", ") & IIf(miss = "", "", " (not in this model: " & miss & ")") & vbCrLf & "Piles: " & heads.Count & " (" & src & ")" & vbCrLf
        For Each h In heads
            s = s & "  " & h(0) & " " & h(4) & "-end node " & h(1) & " x " & Format$(h(2), "0.00") & " y " & Format$(h(3), "0.00") & vbCrLf
        Next h
        RunRead = s
        Exit Function
    End If

    If Not mScripted Then
        s = "Model: " & tag & vbCrLf & "Piles: " & heads.Count & " (" & src & ")" & vbCrLf & "Envelopes: " & Replace(envUse, "|", ", ") & " (max and min)" & vbCrLf & _
            IIf(miss = "", "", "Not in this model: " & miss & IIf(UcSame(wb.Worksheets(SH_UC), heads), " - their columns are kept from the last read (same piles).", " - WARNING: the piles differ from the last read, their columns will be EMPTY until that model is read with the same piles.") & vbCrLf) & vbCrLf & _
            "The pile-head loads of this model replace the table in " & SH_UC & "; the report tables follow the pile count. Continue?"
        If UiMsg(s, vbOKCancel + vbQuestion, MSG_TITLE) <> vbOK Then RunRead = "STOPPED: nothing was read.": Exit Function
    End If

    ' ---- forces ----
    Set res = CreateObject("Scripting.Dictionary")
    Logp "Civil NX: pile-head forces (max)"
    ReadTable keys, "max", res, envUse
    Logp "Civil NX: pile-head forces (min)"
    ReadTable keys, "min", res, envUse
    If UiStopped() Then RunRead = "STOPPED: by the user (nothing was written).": Exit Function

    ' ---- write ----
    Logp "Workbook: " & SH_UC & " and the report pages"
    s = WriteUc(wb, heads, res, tag & " | " & Format$(Now, "yyyy-mm-dd hh:nn"), src, envUse)
    s = s & PagesRefresh(wb)
    RunRead = "Done. Model: " & tag & vbCrLf & s & mLog
    Exit Function
Fail:
    Application.ScreenUpdating = True
    Application.CutCopyMode = False
    RunRead = "STOPPED: " & Err.Description & IIf(Len(mLog) > 0, vbCrLf & mLog, "")
End Function

' ---- hook: the pile heads of the open model --------------------------------------------------
' items Array(headElem, headNode, x, y, "I" | "J"): the piles of group KAZIK by element, then the added ones by
' element; src = where the list came from. Regular piles: the beam elements of structure group KAZIK
' (MIDAS_KENARAYAK). A new foundation builder replaces only the list of regular elements.
Private Function PileHeads(ByRef src As String, Optional ByVal pileMode As Long = 1, Optional ByVal pileList As String = "") As Collection
    Dim gr As Object, k As Variant, el As Variant, ev As Object, nd As Object, reg As Collection, extra As Collection, out As Collection
    Dim seen As Object, h As Variant, n As Long, els As Object, e As Variant
    src = ""
    Set gr = TableGet("GRUP")
    Set ev = TableGet("ELEM")
    Set nd = TableGet("NODE")
    If ev Is Nothing Or nd Is Nothing Then Err.Raise vbObjectError + 7, , "Elements or nodes could not be read."
    Set out = New Collection
    Set seen = CreateObject("Scripting.Dictionary")
    If pileMode <> MODE_ONLY Then
        If gr Is Nothing Then Err.Raise vbObjectError + 7, , "The open model has no structure groups (db/GRUP)."
        For Each k In gr.keys
            If UCase$(CStr(gr(k)("NAME"))) = PILE_GROUP Then
                If gr(k).Exists("E_LIST") Then el = gr(k)("E_LIST")
                Exit For
            End If
        Next k
        If IsEmpty(el) Then Err.Raise vbObjectError + 7, , "Structure group " & PILE_GROUP & " not found or without elements: not a piled abutment model of MIDAS_KENARAYAK (choose the third entry of the window field to read chosen elements)."
        Set els = CreateObject("Scripting.Dictionary")
        For Each e In el
            els(CStr(CLng(e))) = True
        Next e
        Set reg = ChainHeads(els, ev, nd, PILE_GROUP, False)
        For Each h In reg
            seen(h(0) & h(4)) = True
            out.Add h
        Next h
        src = "structure group " & PILE_GROUP & ", " & reg.Count & " element chains"
    End If
    If pileMode <> MODE_GROUP Then
        Set els = ListElems(pileList, gr, ev)
        If els.Count > 0 Then
            Set extra = ChainHeads(els, ev, nd, "the list", True)
            For Each h In extra
                If Not seen.Exists(h(0) & h(4)) Then
                    seen(h(0) & h(4)) = True
                    out.Add h
                    n = n + 1
                End If
            Next h
            src = src & IIf(src = "", "chosen elements [", " + added elements [") & ShortList(els) & "], " & n & " chains"
            If n < extra.Count Then src = src & " (" & (extra.Count - n) & " already there)"
        ElseIf pileMode = MODE_ONLY Then
            Err.Raise vbObjectError + 7, , "No elements chosen: nothing was read."
        End If
    End If
    If out.Count = 0 Then Err.Raise vbObjectError + 7, , "No piles found."
    src = src & ", head = upper end"
    Set PileHeads = out
End Function

' pile heads of a set of elements (keys = element numbers): connected line elements are one chain, head = its
' upper end; sorted by element. strict: an element that is not a line element stops the read.
Private Function ChainHeads(els As Object, ev As Object, nd As Object, ByVal what As String, ByVal strict As Boolean) As Collection
    Dim inSet As Object, byI As Object, jSet As Object, e As Variant, k As Variant, rec As Object, tops() As Long
    Dim n As Long, i As Long, cur As Long, nI As Long, nJ As Long, first As Long, steps As Long
    Dim zt As Double, zb As Double, out As Collection, nodes As Variant, isLine As Boolean
    Set inSet = CreateObject("Scripting.Dictionary")
    Set byI = CreateObject("Scripting.Dictionary")
    Set jSet = CreateObject("Scripting.Dictionary")
    For Each e In els.keys
        If Not ev.Exists(CStr(e)) Then Err.Raise vbObjectError + 7, , "Element " & e & " of " & what & " is not in the model."
        Set rec = ev(CStr(e))
        nodes = rec("NODE")
        nI = CLng(NumOr0(nodes(1))): nJ = CLng(NumOr0(nodes(2)))
        isLine = (nI > 0 And nJ > 0)
        If isLine Then If UBound(nodes) >= 3 Then isLine = (CLng(NumOr0(nodes(3))) = 0)
        If isLine Then
            inSet(CStr(e)) = Array(nI, nJ)
            If byI.Exists(CStr(nI)) Then Err.Raise vbObjectError + 7, , "Two pile elements start at node " & nI & ": the piles cannot be followed."
            byI(CStr(nI)) = CLng(e)
            jSet(CStr(nJ)) = True
        ElseIf strict Then
            Err.Raise vbObjectError + 7, , "Element " & e & " of " & what & " is not a line element (pile)."
        End If
    Next e
    If inSet.Count = 0 Then Err.Raise vbObjectError + 7, , IIf(what = PILE_GROUP, "Structure group " & PILE_GROUP, "The list") & " has no line elements."
    ReDim tops(1 To inSet.Count)
    For Each k In inSet.keys
        If Not jSet.Exists(CStr(inSet(k)(0))) Then n = n + 1: tops(n) = CLng(k)
    Next k
    If n = 0 Then Err.Raise vbObjectError + 7, , "No pile end found in " & what & " (the elements form loops)."
    ReDim Preserve tops(1 To n)
    SortLongs tops
    Set out = New Collection
    For i = 1 To n
        first = tops(i): cur = first: steps = 0
        Do
            nJ = inSet(CStr(cur))(1)
            If Not byI.Exists(CStr(nJ)) Then Exit Do
            cur = byI(CStr(nJ))
            steps = steps + 1
            If steps > inSet.Count Then Err.Raise vbObjectError + 7, , "The pile elements from " & first & " form a loop."
        Loop
        zt = NodeC(nd, inSet(CStr(first))(0), "Z")
        zb = NodeC(nd, inSet(CStr(cur))(1), "Z")
        If zt >= zb Then
            nI = inSet(CStr(first))(0)
            out.Add Array(first, nI, NodeC(nd, nI, "X"), NodeC(nd, nI, "Y"), "I")
        Else
            nJ = inSet(CStr(cur))(1)
            out.Add Array(cur, nJ, NodeC(nd, nJ, "X"), NodeC(nd, nJ, "Y"), "J")
        End If
    Next i
    Set ChainHeads = SortByElem(out)
End Function

' the list of elements typed by the user: numbers, a to b [by c] as Civil NX writes them (2597to3177by20),
' structure-group names; separated by spaces, commas, semicolons or line ends. Keys = element numbers.
Private Function ListElems(ByVal txt As String, gr As Object, ev As Object) As Object
    Dim d As Object, part As Variant, tok As Variant, p As String
    Set d = CreateObject("Scripting.Dictionary")
    txt = Replace(Replace(Replace(Replace(txt, vbCr, ","), vbLf, ","), ";", ","), vbTab, " ")
    For Each part In Split(txt, ",")
        p = Trim$(CStr(part))
        If Len(p) > 0 Then
            If Not AddGroup(p, gr, d) Then                      ' a group name may hold spaces
                For Each tok In Split(p, " ")
                    If Len(Trim$(CStr(tok))) > 0 Then AddToken Trim$(CStr(tok)), gr, ev, d
                Next tok
            End If
        End If
    Next part
    Set ListElems = d
End Function

Private Function AddGroup(ByVal nm As String, gr As Object, d As Object) As Boolean
    Dim k As Variant, e As Variant, el As Variant
    If gr Is Nothing Then Exit Function
    For Each k In gr.keys
        If StrComp(CStr(gr(k)("NAME")), nm, vbTextCompare) = 0 Then
            If gr(k).Exists("E_LIST") Then el = gr(k)("E_LIST")
            If Not IsArray(el) Then Err.Raise vbObjectError + 7, , "Structure group " & nm & " has no elements."
            For Each e In el
                d(CStr(CLng(e))) = True
            Next e
            AddGroup = True
            Exit Function
        End If
    Next k
End Function

Private Sub AddToken(ByVal tok As String, gr As Object, ev As Object, d As Object)
    Dim s As String, p As Long, q As Long, a As Long, b As Long, c As Long, i As Long, n As Long
    s = LCase$(tok)
    If AllDigits(s) Then
        If Not ev.Exists(CStr(CLng(s))) Then Err.Raise vbObjectError + 7, , "Element " & s & " is not in the model."
        d(CStr(CLng(s))) = True
        Exit Sub
    End If
    p = InStr(s, "to")
    If p > 1 Then
        q = InStr(p + 2, s, "by")
        If q = 0 Then q = Len(s) + 1
        If AllDigits(Left$(s, p - 1)) And AllDigits(Mid$(s, p + 2, q - p - 2)) And (q > Len(s) Or AllDigits(Mid$(s, q + 2))) Then
            a = CLng(Left$(s, p - 1)): b = CLng(Mid$(s, p + 2, q - p - 2)): c = 1
            If q <= Len(s) Then c = CLng(Mid$(s, q + 2))
            If c < 1 Or b < a Then Err.Raise vbObjectError + 7, , "The range " & tok & " cannot be read."
            If (b - a) \ c > 100000 Then Err.Raise vbObjectError + 7, , "The range " & tok & " is too long."
            For i = a To b Step c
                If ev.Exists(CStr(i)) Then d(CStr(i)) = True: n = n + 1
            Next i
            If n = 0 Then Err.Raise vbObjectError + 7, , "No element of " & tok & " is in the model."
            Exit Sub
        End If
    End If
    If AddGroup(tok, gr, d) Then Exit Sub
    Err.Raise vbObjectError + 7, , "'" & tok & "' is neither an element number, a range (2597to3177by20) nor a structure group of the open model."
End Sub

Private Function AllDigits(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) = 0 Or Len(s) > 9 Then Exit Function
    For i = 1 To Len(s)
        If Mid$(s, i, 1) < "0" Or Mid$(s, i, 1) > "9" Then Exit Function
    Next i
    AllDigits = True
End Function

' element numbers (keys of d) as Civil NX writes them: 2597to3177by20 3200 3205
Private Function ShortList(d As Object) As String
    Dim a() As Long, k As Variant, n As Long, i As Long, j As Long, st As Long, s As String
    If d.Count = 0 Then Exit Function
    ReDim a(1 To d.Count)
    For Each k In d.keys
        n = n + 1: a(n) = CLng(k)
    Next k
    SortLongs a
    i = 1
    Do While i <= n
        j = i
        If i + 2 <= n Then
            st = a(i + 1) - a(i)
            If a(i + 2) - a(i + 1) = st Then
                j = i + 2
                Do While j < n
                    If a(j + 1) - a(j) <> st Then Exit Do
                    j = j + 1
                Loop
            End If
        End If
        If j > i Then
            s = s & IIf(s = "", "", " ") & a(i) & "to" & a(j) & IIf(st = 1, "", "by" & st)
        Else
            s = s & IIf(s = "", "", " ") & a(i)
        End If
        i = j + 1
    Loop
    ShortList = s
End Function

' the list for modes 2 and 3: the box holds the elements selected in Civil NX, else the list of the last read
' (between square brackets in the cell 'last'); False on Cancel
Private Function AskPiles(ByVal last As String, ByVal pileMode As Long, ByVal forGsd As Boolean) As Variant
    Dim def As String, note As String, p As Long, q As Long, head As String, rule As String
    def = SelectedInCivil()
    If Len(def) > 0 Then
        note = U("Kutu, Civil NX'te se\u00E7ili elemanlarla dolduruldu.")
    Else
        p = InStr(last, "[")
        If p > 0 Then q = InStr(p, last, "]")
        If q > p + 1 Then
            def = Mid$(last, p + 1, q - p - 1)
            note = U("Civil NX'te se\u00E7ili eleman yok; kutuda son okuman\u0131n listesi var.")
        Else
            note = U("Civil NX'te se\u00E7ili eleman yok: elemanlar\u0131 orada se\u00E7ip yeniden a\u00E7\u0131n ya da listeyi yaz\u0131n.")
        End If
    End If
    If forGsd Then
        head = IIf(pileMode = MODE_ADD, U("Kaz\u0131k ba\u015Flar\u0131na eklenecek elemanlar"), U("Okunacak elemanlar (yaln\u0131z bunlar)"))
        rule = U("Her eleman tek ba\u015F\u0131na, \u00FCst ucunda okunur.")
    Else
        head = IIf(pileMode = MODE_ADD, U("KAZIK grubuna eklenecek kaz\u0131k elemanlar\u0131"), U("Okunacak kaz\u0131k elemanlar\u0131 (yaln\u0131z bunlar)"))
        rule = U("Birbirine ba\u011Fl\u0131 elemanlar tek kaz\u0131kt\u0131r ve \u00FCst ucu okunur; tek eleman kendi \u00FCst ucunda okunur.")
    End If
    AskPiles = UiInput(head & vbCrLf & U("Eleman no: 2597 2617 ya da 2597to3177by20; yap\u0131 grubu ad\u0131 da yaz\u0131labilir (bo\u015Fluk ya da virg\u00FClle).") & vbCrLf & _
        rule & vbCrLf & note, MSG_TITLE, def)
End Function

' the elements selected in Civil NX, as a short list; empty when none (or when the program does not tell)
Private Function SelectedInCivil() As String
    Dim resp As String, root As Object, el As Variant, e As Variant, d As Object
    On Error GoTo Quit
    If Not Api("GET", "view/SELECT", "", resp) Then Exit Function
    Set root = ParseJson(resp)
    If root Is Nothing Then Exit Function
    If Not root.Exists("SELECT") Then Exit Function
    If Not root("SELECT").Exists("ELEM_LIST") Then Exit Function
    el = root("SELECT")("ELEM_LIST")
    If Not IsArray(el) Then Exit Function
    Set d = CreateObject("Scripting.Dictionary")
    For Each e In el
        d(CStr(CLng(NumOr0(e)))) = True
    Next e
    SelectedInCivil = ShortList(d)
Quit:
End Function

' Beam Force table of the pile heads for the three envelopes, side "max" or "min":
' res("<elem>|<ENV>|<side>") = Array(Axial, Shear-y, Shear-z, Torsion, Moment-y, Moment-z, Part text) as MIDAS gives
Private Sub ReadTable(ByVal keys As String, ByVal side As String, res As Object, ByVal envUse As String)
    Dim nm As Variant, lcs As String, body As String, resp As String, root As Object, tb As Object, head As Variant, data As Variant
    Dim iE As Long, iL As Long, iP As Long, iA As Long, iVy As Long, iVz As Long, iT As Long, iMy As Long, iMz As Long
    Dim j As Long, r As Long, ld As String, want As Object
    Set want = CreateObject("Scripting.Dictionary")
    For Each nm In Split(envUse, "|")
        lcs = lcs & IIf(lcs = "", "", ",") & QS(CStr(nm) & "(CB:" & side & ")")
        want(UCase$(CStr(nm))) = True
    Next nm
    body = "{""Argument"":{""TABLE_NAME"":""F"",""TABLE_TYPE"":""BEAMFORCE"",""UNIT"":{""FORCE"":""KN"",""DIST"":""M""}," & _
           """NODE_ELEMS"":{""KEYS"":[" & keys & "]},""LOAD_CASE_NAMES"":[" & lcs & "],""PARTS"":[""PartI"",""PartJ""]}}"
    If Not Api("POST", "post/TABLE", body, resp) Then Err.Raise vbObjectError + 10, , "Beam forces (" & side & "): " & Left$(resp, 300)
    Set root = ParseJson(resp)
    If root Is Nothing Then Err.Raise vbObjectError + 10, , "Beam forces (" & side & "): no answer."
    If Not root.Exists("F") Then Err.Raise vbObjectError + 10, , "Beam forces (" & side & "): no table (has the analysis been run?). " & Left$(resp, 200)
    Set tb = root("F")
    head = tb("HEAD"): data = tb("DATA")
    For j = 1 To UBound(head)
        Select Case CStr(head(j))
            Case "Elem": iE = j
            Case "Load": iL = j
            Case "Part": iP = j
            Case "Axial": iA = j
            Case "Shear-y": iVy = j
            Case "Shear-z": iVz = j
            Case "Torsion": iT = j
            Case "Moment-y": iMy = j
            Case "Moment-z": iMz = j
        End Select
    Next j
    If iE * iL * iP * iA * iVy * iVz * iT * iMy * iMz = 0 Then Err.Raise vbObjectError + 10, , "Beam forces (" & side & "): unexpected columns."
    If IsEmpty(data) Then Err.Raise vbObjectError + 10, , "Beam forces (" & side & "): empty table (has the analysis been run?)."
    For r = 1 To UBound(data)
        ld = UCase$(BaseName(CStr(data(r)(iL))))
        If want.Exists(ld) Then
            res(CStr(CLng(Val(CStr(data(r)(iE))))) & "|" & ld & "|" & side & "|" & UCase$(Left$(CStr(data(r)(iP)), 1))) = Array( _
                Val(CStr(data(r)(iA))), Val(CStr(data(r)(iVy))), Val(CStr(data(r)(iVz))), Val(CStr(data(r)(iT))), _
                Val(CStr(data(r)(iMy))), Val(CStr(data(r)(iMz))), CStr(data(r)(iP)))
        End If
    Next r
End Sub

' the force of a pile head at its end; the test writer stores them without the end letter
Private Function ForceOf(res As Object, h As Variant, ByVal env As String, ByVal side As String) As Variant
    Dim key As String
    key = h(0) & "|" & env & "|" & side
    If res.Exists(key & "|" & h(4)) Then
        ForceOf = res(key & "|" & h(4))
    ElseIf res.Exists(key) Then
        ForceOf = res(key)
    Else
        Err.Raise vbObjectError + 12, , "No force for " & env & "(" & side & ") at the " & h(4) & " end of element " & h(0) & "."
    End If
End Function

' ---- KAZIK_UC -------------------------------------------------------------------------------
Private Sub CheckUcLayout(uc As Worksheet)
    Dim tbl As Range, raw As Range
    Set tbl = McAnchor(uc, "M_KAZIK_TABLO", "A8:M1007")
    Set raw = McAnchor(uc, "M_KAZIK_HAM", "O8:W6007")
    If tbl.Columns.Count <> 13 Or tbl.Rows.Count < MAX_PILES Then Err.Raise vbObjectError + 11, , "Name M_KAZIK_TABLO must be 13 columns and " & MAX_PILES & " rows."
    If raw.Columns.Count <> 9 Or raw.Rows.Count < 6 * MAX_PILES Then Err.Raise vbObjectError + 11, , "Name M_KAZIK_HAM must be 9 columns and " & 6 * MAX_PILES & " rows."
    If tbl.Row < 2 Or raw.Row < 2 Then Err.Raise vbObjectError + 11, , SH_UC & ": the tables need their header row above them."
    If StrComp(CellTxt(tbl.Cells(0, 2).Value), "Elem", vbTextCompare) <> 0 Or StrComp(CellTxt(raw.Cells(0, 1).Value), "Elem", vbTextCompare) <> 0 Then _
        Err.Raise vbObjectError + 11, , SH_UC & " does not have the MIDAS_KAZIK layout (header 'Elem' above the pile table and the raw table): install the new " & SH_UC & " first."
End Sub

' True when KAZIK_UC holds these piles (elements in the same order)
Private Function UcSame(uc As Worksheet, heads As Collection) As Boolean
    Dim tbl As Range, v As Variant, h As Variant, i As Long
    Set tbl = McAnchor(uc, "M_KAZIK_TABLO", "A8:M1007")
    If CLng(NumOr0(McAnchor(uc, "M_KAZIK_ADET", "B3").Value)) <> heads.Count Then Exit Function
    v = tbl.Resize(heads.Count, 2).Value
    For Each h In heads
        i = i + 1
        If CLng(NumOr0(v(i, 2))) <> CLng(h(0)) Then Exit Function
    Next h
    UcSame = True
End Function

' writes the pile table, the raw head forces, the stamp, the count and the source; returns a summary line.
' envUse = the envelopes read ("" = all); the others keep their cells when the pile list is the one in KAZIK_UC
Private Function WriteUc(wb As Workbook, heads As Collection, res As Object, ByVal stamp As String, ByVal src As String, Optional ByVal envUse As String = "") As String
    Dim uc As Worksheet, tbl As Range, raw As Range, n As Long, out() As Variant, rw() As Variant, h As Variant, i As Long, r As Long
    Dim env As Variant, side As Variant, v As Variant, c As Long, xs As Object, ys As Object, j As Long
    Dim use As Object, oldT As Variant, oldR As Variant, same As Boolean, kept As String, emptied As String, prev As String, note As String
    Dim srcs As Object, never As String, e As Long, k As Variant
    Set uc = SheetOf(wb, SH_UC)
    If uc Is Nothing Then Err.Raise vbObjectError + 11, , "This workbook has no sheet " & SH_UC & "."
    CheckUcLayout uc
    Set tbl = McAnchor(uc, "M_KAZIK_TABLO", "A8:M1007")
    Set raw = McAnchor(uc, "M_KAZIK_HAM", "O8:W6007")
    n = heads.Count
    If n > tbl.Rows.Count Then Err.Raise vbObjectError + 11, , n & " piles, " & SH_UC & " holds " & tbl.Rows.Count & "."
    Set xs = Ranks(heads, 2)
    Set ys = Ranks(heads, 3)
    Set use = CreateObject("Scripting.Dictionary")
    For Each env In Split(IIf(envUse = "", ENV_LIST, envUse), "|")
        use(CStr(env)) = True
    Next env
    ' a partial read keeps the other envelopes when the piles (elements in order) are the ones already written
    If use.Count < 3 Then
        oldT = tbl.Resize(n).Value
        oldR = raw.Resize(6 * n).Value
        same = UcSame(uc, heads)
        prev = CellTxt(McAnchor(uc, "M_KAZIK_DAMGA", "B2").Value)
    End If
    ReDim out(1 To n, 1 To 13)
    ReDim rw(1 To 6 * n, 1 To 9)
    i = 0: r = 0
    For Each h In heads
        i = i + 1
        out(i, 1) = i: out(i, 2) = h(0): out(i, 3) = h(1)
        out(i, 4) = Round(h(2), 3): out(i, 5) = Round(h(3), 3)
        out(i, 6) = ys(RKey(h(3))): out(i, 7) = xs(RKey(h(2)))
        c = 7
        For Each env In Split(ENV_LIST, "|")
            For Each side In Array("max", "min")
                c = c + 1
                r = r + 1
                If use.Exists(CStr(env)) Then
                    v = ForceOf(res, h, CStr(env), CStr(side))
                    out(i, c) = Round(-v(0), 2)            ' compression +: Min from (max), Mak from (min)
                    rw(r, 1) = h(0): rw(r, 2) = env & "(" & side & ")": rw(r, 3) = v(6)
                    rw(r, 4) = v(0): rw(r, 5) = v(1): rw(r, 6) = v(2): rw(r, 7) = v(3): rw(r, 8) = v(4): rw(r, 9) = v(5)
                ElseIf same Then
                    out(i, c) = oldT(i, c)
                    For j = 1 To 9: rw(r, j) = oldR(r, j): Next j
                End If
            Next side
        Next env
    Next h
    Application.ScreenUpdating = False
    tbl.ClearContents
    raw.ClearContents
    tbl.Resize(n).Value = out
    raw.Resize(6 * n).Value = rw
    If use.Count < 3 Then
        Set srcs = CreateObject("Scripting.Dictionary")
        For Each env In Split(ENV_LIST, "|")
            e = e + 1
            If Not use.Exists(CStr(env)) Then
                If Not same Then
                    emptied = emptied & IIf(emptied = "", "", ", ") & env
                ElseIf CellTxt(oldT(1, 6 + 2 * e)) = "" Then      ' emptied by an earlier read: nothing is kept
                    never = never & IIf(never = "", "", ", ") & env
                Else
                    kept = kept & IIf(kept = "", "", ", ") & env
                    k = StampSource(prev, CStr(env))
                    srcs(k) = srcs(k) & IIf(srcs(k) = "", "", ", ") & env
                End If
            End If
        Next env
        stamp = stamp & " [" & Replace(IIf(envUse = "", ENV_LIST, envUse), "|", ", ") & "]"
        For Each k In srcs.keys
            stamp = stamp & STAMP_SEP & srcs(k) & STAMP_KEPT & k
        Next k
        If kept <> "" Then note = note & "Kept from the last read (same piles): " & kept & "." & vbCrLf
        If never <> "" Then note = note & "Still empty (not in this model): " & never & "." & vbCrLf
        If emptied <> "" Then note = note & "Emptied (not in this model, and the piles differ from the last read): " & emptied & "." & vbCrLf
    End If
    With McAnchor(uc, "M_KAZIK_DAMGA", "B2")
        If Len(CellTxt(.Offset(0, -1).Value)) = 0 Then .Offset(0, -1).Value = "Model"
        .Value = stamp
    End With
    With McAnchor(uc, "M_KAZIK_ADET", "B3")
        If Len(CellTxt(.Offset(0, -1).Value)) = 0 Then .Offset(0, -1).Value = U("Kaz\u0131k say\u0131s\u0131")
        .Value = n
    End With
    With McAnchor(uc, "M_KAZIK_KAYNAK", "B4")
        If Len(CellTxt(.Offset(0, -1).Value)) = 0 Then .Offset(0, -1).Value = U("Kaz\u0131k listesi")
        .Value = src
    End With
    Application.Calculate
    WriteUc = SH_UC & ": " & n & " piles, " & 6 * n & " raw rows." & vbCrLf & note
End Function

' the read that gave the columns of env, from the stamp text: "<read> [envs] || <envs> kept from: <read> [envs] ...".
' Up to 2026-11-23c the second read of a model named itself as the source: such a part (its own list has no env) is
' not believed, the source is then STAMP_NONE
Private Function StampSource(ByVal prev As String, ByVal env As String) As String
    Dim seg As Variant, i As Long, p As Long, s As String
    StampSource = STAMP_NONE
    seg = Split(prev, STAMP_SEP)
    For i = 0 To UBound(seg)
        s = Trim$(CStr(seg(i)))
        If i > 0 Then
            p = InStr(s, STAMP_KEPT)
            If p = 0 Then
                s = ""
            ElseIf InStr(", " & Left$(s, p - 1) & ", ", ", " & env & ", ") = 0 Then
                s = ""
            Else
                s = Mid$(s, p + Len(STAMP_KEPT))
            End If
        End If
        If StampHas(s, env) Then StampSource = s: Exit Function
    Next i
End Function

' True when the read text s covers env: its closing list [ENV_..] names it, or it has no list (= all envelopes)
Private Function StampHas(ByVal s As String, ByVal env As String) As Boolean
    Dim p As Long, t As String
    If Len(s) = 0 Then Exit Function
    p = InStrRev(s, " [")
    If Right$(s, 1) = "]" And p > 0 Then t = Mid$(s, p + 2, Len(s) - p - 2)
    If Left$(t, 4) <> "ENV_" Then StampHas = True: Exit Function
    StampHas = InStr(", " & t & ", ", ", " & env & ", ") > 0
End Function

' distinct coordinates (0.01 m) of item field f -> rank 1, 2 ... from the smallest
Private Function Ranks(heads As Collection, ByVal f As Long) As Object
    Dim d As Object, h As Variant, a() As Double, n As Long, i As Long, j As Long, x As Double
    Set d = CreateObject("Scripting.Dictionary")
    For Each h In heads
        If Not d.Exists(RKey(h(f))) Then d(RKey(h(f))) = 0
    Next h
    ReDim a(1 To d.Count)
    For Each h In d.keys: n = n + 1: a(n) = CDbl(h) / 100#: Next h
    For i = 2 To n
        x = a(i): j = i - 1
        Do While j >= 1
            If a(j) <= x Then Exit Do
            a(j + 1) = a(j): j = j - 1
        Loop
        a(j + 1) = x
    Next i
    For i = 1 To n: d(RKey(a(i))) = i: Next i
    Set Ranks = d
End Function

Private Function RKey(ByVal v As Double) As String
    RKey = CStr(CLng(Round(v * 100#, 0)))
End Function

' ---- pile forces for GSD (MIDAS_CIKTISI_KAZIK) -----------------------------------------------
Public Sub MIDAS_KAZIK_GSD_OKU()
    Dim s As String
    mScripted = False
    s = RunGsd(False, UiIdx("kazik", MODE_GROUP), "")
    UiMsg s, IIf(Left$(s, 8) = "STOPPED:", vbExclamation, vbInformation), MSG_TITLE
End Sub

Public Sub MIDAS_KAZIK_GSD_RUN(ByVal reportFile As String, Optional ByVal pileMode As Long = 1, Optional ByVal pileList As String = "", Optional ByVal grp As Long = 0, Optional ByVal groups As String = "")
    mScripted = True
    WriteText reportFile, RunGsd(False, pileMode, pileList, grp, groups)
End Sub

Public Sub MIDAS_KAZIK_GSD_PLANYAZ(ByVal reportFile As String, Optional ByVal pileMode As Long = 1, Optional ByVal pileList As String = "", Optional ByVal grp As Long = 0, Optional ByVal groups As String = "")
    mScripted = True
    WriteText reportFile, RunGsd(True, pileMode, pileList, grp, groups)
End Sub

' n made-up elements (14000.., upper end I) x nComb combinations into the GSD load block without a model; for tests.
' kind S = static only (STR-T1..), D = seismic only (TKDY-T1..), else both. Group mode: every pier of the group (or of
' pierList, P2|P3) gets its own combinations, those with an even number hold the pier name (STR-T2_P2)
Public Sub MIDAS_KAZIK_GSD_TEST_YAZ(ByVal n As Long, ByVal nComb As Long, ByVal reportFile As String, Optional ByVal kind As String = "", Optional ByVal tag As String = "", Optional ByVal grp As Long = 0, Optional ByVal pierList As String = "")
    Dim wb As Workbook, ds As Worksheet, els As Collection, i As Long, e As Long, res As Object, two As Object, s As String
    Dim doS As Boolean, doD As Boolean, k As Long, piers As Collection, ty As String, combosOf As Object, combos As Collection
    Dim p As Variant, want As Object, pk As Long, src As String
    On Error GoTo Fail
    mScripted = True: mLog = ""
    Set wb = ThisWorkbook
    If n < 1 Or nComb < 1 Then Err.Raise vbObjectError + 1, , "n and nComb must be 1 or more."
    doS = (UCase$(kind) <> "D"): doD = (UCase$(kind) <> "S")
    Set els = New Collection
    For i = 1 To n
        e = 13999 + i
        els.Add Array(e, e, ((i - 1) Mod 4) * 3#, ((i - 1) \ 4) * 3#, "I")
    Next i
    Set res = CreateObject("Scripting.Dictionary")
    Set two = CreateObject("Scripting.Dictionary")
    src = "test (MIDAS_KAZIK_GSD_TEST_YAZ), " & n & " elements"
    If tag = "" Then tag = "TEST GSD " & n & " x " & nComb
    If GroupMode(wb) Then
        k = PickGroup(wb, grp)
        Set piers = GroupPiers(wb, k, ty)
        If piers.Count = 0 Then Err.Raise vbObjectError + 30, , "Group " & k & " has no pier in the pier table (" & N_GROUP & ")."
        If ty <> TYPE_PILED Then WriteText reportFile, "STOPPED: the foundation type of group " & k & " is " & ty & ", not " & TYPE_PILED & ": it has no piles, nothing was written.": Exit Sub
        Set ds = GroupDataSheet(wb, k)
        Set want = PierSet(pierList)
        Set combosOf = CreateObject("Scripting.Dictionary")
        For Each p In piers
            pk = pk + 1
            If want.Count = 0 Or want.Exists(UCase$(CStr(p))) Then
                Set combos = TestCombos(nComb, doS, doD, CStr(p))
                TestForces els, combos, res, pk
            Else
                Set combos = New Collection
            End If
            combosOf.Add UCase$(CStr(p)), combos
        Next p
        s = "Group " & k & " (" & ds.Name & ")." & vbCrLf & GsdWriteGroup(ds, piers, els, combosOf, two, res, tag, src)
    Else
        Set ds = SheetOf(wb, SH_GSD)
        If ds Is Nothing Then Err.Raise vbObjectError + 1, , "This workbook has no sheet " & SH_GSD & "."
        If GsdBlock(ds).Columns.Count <> 9 Then Err.Raise vbObjectError + 1, , "M_TESIR_BLOK must be 9 columns wide."
        Set combos = TestCombos(nComb, doS, doD, "")
        TestForces els, combos, res, 0
        s = GsdWrite(ds, els, combos, two, res, doS, doD, tag, src)
    End If
    WriteText reportFile, "Done. " & s & mLog
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    WriteText reportFile, "STOPPED: " & Err.Description & IIf(Len(mLog) > 0, vbCrLf & mLog, "")
End Sub

' made-up combinations of the GSD test: items as EnvMembers gives them
Private Function TestCombos(ByVal nComb As Long, ByVal doS As Boolean, ByVal doD As Boolean, ByVal pier As String) As Collection
    Dim j As Long, sfx As String
    Set TestCombos = New Collection
    For j = 1 To nComb
        sfx = IIf(Len(pier) > 0 And j Mod 2 = 0, "_" & pier, "")
        If doS Then TestCombos.Add Array("CB", "STR-T" & j & sfx, False)
    Next j
    For j = 1 To nComb
        sfx = IIf(Len(pier) > 0 And j Mod 2 = 0, "_" & pier, "")
        If doD Then TestCombos.Add Array("CB", "TKDY-T" & j & sfx, True)
    Next j
End Function

' made-up forces of the GSD test, keyed as GsdTable keys them: Pu = 1000 pier + combination + element / 10000
Private Sub TestForces(els As Collection, combos As Collection, res As Object, ByVal pk As Long)
    Dim c As Variant, h As Variant, j As Long
    For Each c In combos
        j = j + 1
        For Each h In els
            res(h(0) & "|" & h(4) & "|" & c(1) & "|") = Array(1000# * pk + j + h(0) / 100000#, 1, 2, 3, 4, 5)
        Next h
    Next c
End Sub

Private Function RunGsd(ByVal planOnly As Boolean, ByVal pileMode As Long, ByVal pileList As String, Optional ByVal grp As Long = 0, Optional ByVal groups As String = "") As String
    Dim wb As Workbook, ds As Worksheet, pj As String, tag As String, t As String, lc As Object, combos As Collection, els As Collection
    Dim src As String, s As String, c As Variant, h As Variant, keys As String, res As Object, two As Object, ans As Variant
    Dim hasS As Boolean, hasD As Boolean, nS As Long, nD As Long, seenE As Object
    On Error GoTo Fail
    mLog = ""
    Set wb = ThisWorkbook
    If GroupMode(wb) Then RunGsd = RunGsdGroup(planOnly, pileMode, pileList, grp, groups): Exit Function
    t = TemelTipi(wb)
    If Len(t) > 0 And t <> "KAZIKLI" Then RunGsd = "STOPPED: the foundation type is " & t & ", not KAZIKLI: nothing was read.": Exit Function
    Set ds = SheetOf(wb, SH_GSD)
    If ds Is Nothing Then RunGsd = "STOPPED: this workbook has no sheet " & SH_GSD & ".": Exit Function
    If GsdBlock(ds).Columns.Count <> 9 Then RunGsd = "STOPPED: M_TESIR_BLOK must be 9 columns wide.": Exit Function
    If Not McGetKey(wb, Not mScripted, MSG_TITLE) Then RunGsd = "STOPPED: no MAPI key: nothing was read.": Exit Function
    Logp "Civil NX: model"
    If Not Api("GET", "db/PJCF", "", pj) Then
        If Left$(pj, 10) = "HTTP error" Or pj = "" Then RunGsd = "STOPPED: Civil NX does not answer (is it open, is the MAPI connected?). " & Left$(pj, 200): Exit Function
        pj = ""
    End If
    tag = ModelTag(pj)
    Logp "Civil NX: combinations"
    Set lc = TableGet("LCOM-GEN")
    If lc Is Nothing Then Err.Raise vbObjectError + 4, , "The open model (" & tag & ") has no load combinations (db/LCOM-GEN)."
    Set combos = EnvMembers(lc)
    If combos.Count = 0 Then Err.Raise vbObjectError + 5, , "The open model (" & tag & ") has none of the envelopes " & Replace(ENV_LIST, "|", ", ") & ": open the abutment model built by MIDAS_KENARAYAK."
    For Each c In combos
        If c(2) Then hasD = True: nD = nD + 1 Else hasS = True: nS = nS + 1
    Next c
    If UiStopped() Then RunGsd = "STOPPED: by the user.": Exit Function
    If pileMode < MODE_GROUP Or pileMode > MODE_ONLY Then pileMode = MODE_GROUP
    If pileMode <> MODE_GROUP And Not mScripted Then
        Logp "Civil NX: selected elements"
        ans = AskPiles(CellTxt(McAnchor(ds, "M_TESIR_SECIM", "DG4", True).Value), pileMode, True)
        If VarType(ans) = vbBoolean Then RunGsd = "STOPPED: nothing was read.": Exit Function
        pileList = CStr(ans)
    End If
    Logp "Civil NX: elements"
    Set els = GsdElems(src, pileMode, pileList)
    Set seenE = CreateObject("Scripting.Dictionary")
    For Each h In els
        keys = keys & IIf(keys = "", "", ",") & h(0)
        seenE(CStr(h(0))) = True
    Next h
    If els.Count * combos.Count > GsdBlock(ds).Rows.Count Then Err.Raise vbObjectError + 13, , els.Count & " elements x " & combos.Count & " combinations = " & els.Count * combos.Count & " rows, M_TESIR_BLOK holds " & GsdBlock(ds).Rows.Count & ": choose fewer elements."
    s = "Model: " & tag & vbCrLf & "Combinations: " & combos.Count & " (static " & nS & ", seismic " & nD & ")" & vbCrLf & "Elements: " & els.Count & " (" & src & ")" & vbCrLf & "Rows: " & els.Count * combos.Count
    If planOnly Then
        s = "PLAN. " & s & vbCrLf
        For Each c In combos: s = s & "  " & c(1) & " (" & c(0) & ")" & vbCrLf: Next c
        For Each h In els: s = s & "  " & h(0) & " " & h(4) & "-end x " & Format$(h(2), "0.00") & " y " & Format$(h(3), "0.00") & vbCrLf: Next h
        RunGsd = s
        Exit Function
    End If
    If Not mScripted Then
        s = s & vbCrLf & KeptText(ds, hasS, hasD, seenE) & vbCrLf & vbCrLf & "The rows of this model replace its rows in the GSD load block (" & SH_GSD & "); cells of the block become values. Continue?"
        If UiMsg(s, vbOKCancel + vbQuestion, MSG_TITLE) <> vbOK Then RunGsd = "STOPPED: nothing was read.": Exit Function
    End If
    Set res = CreateObject("Scripting.Dictionary")
    Set two = GsdForces(keys, combos, res)
    If UiStopped() Then RunGsd = "STOPPED: by the user (nothing was written).": Exit Function
    Logp "Workbook: " & SH_GSD
    s = GsdWrite(ds, els, combos, two, res, hasS, hasD, tag, src)
    RunGsd = "Done. Model: " & tag & vbCrLf & s & mLog
    Exit Function
Fail:
    Application.ScreenUpdating = True
    RunGsd = "STOPPED: " & Err.Description & IIf(Len(mLog) > 0, vbCrLf & mLog, "")
End Function

' the cases the envelopes are made of: items Array(type "CB" / "ST" ..., name, True = seismic), in envelope order
Private Function EnvMembers(lc As Object) As Collection
    Dim env As Variant, k As Variant, it As Variant, seen As Object, v As Variant
    Set EnvMembers = New Collection
    Set seen = CreateObject("Scripting.Dictionary")
    For Each env In Split(ENV_LIST, "|")
        For Each k In lc.keys
            If StrComp(CStr(lc(k)("NAME")), CStr(env), vbTextCompare) = 0 Then
                v = lc(k)("vCOMB")
                If IsArray(v) Then
                    For Each it In v
                        If Not seen.Exists(it("ANAL") & "|" & it("LCNAME")) Then
                            seen(it("ANAL") & "|" & it("LCNAME")) = True
                            EnvMembers.Add Array(CStr(it("ANAL")), CStr(it("LCNAME")), (env = "ENV_DEP"))
                        End If
                    Next it
                End If
            End If
        Next k
    Next env
End Function

' elements of the GSD block: items Array(elem, node, x, y, "I" | "J" = upper end); 1 pile heads of group KAZIK,
' 2 pile heads + every listed element, 3 only the listed elements
Private Function GsdElems(ByRef src As String, ByVal pileMode As Long, ByVal pileList As String) As Collection
    Dim gr As Object, ev As Object, nd As Object, heads As Collection, els As Object, one As Object, e As Variant, h As Variant, seen As Object, n As Long, a() As Long, i As Long
    If pileMode = MODE_GROUP Then Set GsdElems = PileHeads(src): Exit Function
    Set GsdElems = New Collection
    Set seen = CreateObject("Scripting.Dictionary")
    src = ""
    If pileMode = MODE_ADD Then
        Set heads = PileHeads(src)
        For Each h In heads
            seen(h(0) & h(4)) = True
            GsdElems.Add h
        Next h
    End If
    Set gr = TableGet("GRUP"): Set ev = TableGet("ELEM"): Set nd = TableGet("NODE")
    If ev Is Nothing Or nd Is Nothing Then Err.Raise vbObjectError + 7, , "Elements or nodes could not be read."
    Set els = ListElems(pileList, gr, ev)
    If els.Count = 0 Then
        If pileMode = MODE_ONLY Then Err.Raise vbObjectError + 7, , "No elements chosen: nothing was read."
        Exit Function
    End If
    ReDim a(1 To els.Count)
    For Each e In els.keys
        i = i + 1: a(i) = CLng(e)
    Next e
    SortLongs a
    For i = 1 To UBound(a)
        Set one = CreateObject("Scripting.Dictionary")
        one(CStr(a(i))) = True
        For Each h In ChainHeads(one, ev, nd, "the list", True)
            If Not seen.Exists(h(0) & h(4)) Then
                seen(h(0) & h(4)) = True
                GsdElems.Add h
                n = n + 1
            End If
        Next h
    Next i
    src = src & IIf(src = "", "chosen elements [", " + added elements [") & ShortList(els) & "], " & n & " elements, upper end"
End Function

' forces of the elements: res("<elem>|<I|J>|<case>|<suffix>") = Array(Pu, My, Mz, Vy, Vz, T); a combination that
' answers no row as (CB) is read as (CB:max) / (CB:min); returns those
Private Function GsdForces(ByVal keys As String, combos As Collection, res As Object) As Object
    Dim c As Variant, req As String, miss As String, got As Object, two As Object
    Set two = CreateObject("Scripting.Dictionary")
    Set got = CreateObject("Scripting.Dictionary")
    For Each c In combos
        req = req & "|" & c(1) & "(" & c(0) & ")"
    Next c
    Logp "Civil NX: pile forces"
    GsdTable keys, Mid$(req, 2), "", res, got
    For Each c In combos
        If Not got.Exists(CStr(c(1))) Then
            If c(0) <> "CB" Then Err.Raise vbObjectError + 10, , "No result for " & c(1) & "(" & c(0) & ") (has the analysis been run?)."
            two(CStr(c(1))) = True
            miss = miss & "|" & c(1)
        End If
    Next c
    If Len(miss) > 0 Then
        miss = Mid$(miss, 2)
        GsdTable keys, Replace(miss, "|", "(CB:max)|") & "(CB:max)", "(max)", res, got
        GsdTable keys, Replace(miss, "|", "(CB:min)|") & "(CB:min)", "(min)", res, got
        For Each c In combos
            If Not got.Exists(CStr(c(1))) Then Err.Raise vbObjectError + 10, , "No result for " & c(1) & " (has the analysis been run?)."
        Next c
        mLog = mLog & "Read as (max) / (min), no plain result: " & Replace(miss, "|", ", ") & "." & vbCrLf
    End If
    Set GsdForces = two
End Function

Private Sub GsdTable(ByVal keys As String, ByVal reqList As String, ByVal sfx As String, res As Object, got As Object)
    Dim nm As Variant, lcs As String, body As String, resp As String, root As Object, tb As Object, head As Variant, data As Variant
    Dim iE As Long, iL As Long, iP As Long, iA As Long, iVy As Long, iVz As Long, iT As Long, iMy As Long, iMz As Long
    Dim j As Long, r As Long, ld As String, want As Object
    Set want = CreateObject("Scripting.Dictionary")
    For Each nm In Split(reqList, "|")
        lcs = lcs & IIf(lcs = "", "", ",") & QS(CStr(nm))
        want(BaseName(CStr(nm))) = True
    Next nm
    body = "{""Argument"":{""TABLE_NAME"":""F"",""TABLE_TYPE"":""BEAMFORCE"",""UNIT"":{""FORCE"":""KN"",""DIST"":""M""}," & _
           """NODE_ELEMS"":{""KEYS"":[" & keys & "]},""LOAD_CASE_NAMES"":[" & lcs & "],""PARTS"":[""PartI"",""PartJ""]}}"
    If Not Api("POST", "post/TABLE", body, resp) Then Err.Raise vbObjectError + 10, , "Pile forces: " & Left$(resp, 300)
    Set root = ParseJson(resp)
    If root Is Nothing Then Err.Raise vbObjectError + 10, , "Pile forces: no answer."
    If Not root.Exists("F") Then Exit Sub
    Set tb = root("F")
    head = tb("HEAD"): data = tb("DATA")
    If IsEmpty(data) Or Not IsArray(data) Then Exit Sub
    For j = 1 To UBound(head)
        Select Case CStr(head(j))
            Case "Elem": iE = j
            Case "Load": iL = j
            Case "Part": iP = j
            Case "Axial": iA = j
            Case "Shear-y": iVy = j
            Case "Shear-z": iVz = j
            Case "Torsion": iT = j
            Case "Moment-y": iMy = j
            Case "Moment-z": iMz = j
        End Select
    Next j
    If iE * iL * iP * iA * iVy * iVz * iT * iMy * iMz = 0 Then Err.Raise vbObjectError + 10, , "Pile forces: unexpected columns."
    For r = 1 To UBound(data)
        ld = CStr(data(r)(iL))
        If Not want.Exists(ld) Then ld = BaseName(ld)
        If want.Exists(ld) Then
            got(ld) = True
            res(CStr(CLng(Val(CStr(data(r)(iE))))) & "|" & UCase$(Left$(CStr(data(r)(iP)), 1)) & "|" & ld & "|" & sfx) = Array( _
                -Val(CStr(data(r)(iA))), Val(CStr(data(r)(iMy))), Val(CStr(data(r)(iMz))), _
                Val(CStr(data(r)(iVy))), Val(CStr(data(r)(iVz))), Val(CStr(data(r)(iT))))
        End If
    Next r
End Sub

Private Function IsSeismicRow(ByVal nm As String) As Boolean
    IsSeismicRow = (Left$(nm, 5) = "TKDY-" Or Left$(nm, 7) = "H-TKDY-" Or Left$(nm, 8) = "ENV_DEP_")
End Function

' element number in a row name '<combination>_<element>_<I|J>', "" when it has none
Private Function ElemOfRow(ByVal nm As String) As String
    Dim p As Long, q As Long
    p = InStrRev(nm, "_")
    If p < 3 Then Exit Function
    q = InStrRev(nm, "_", p - 1)
    If q < 1 Then Exit Function
    If AllDigits(Mid$(nm, q + 1, p - q - 1)) Then ElemOfRow = Mid$(nm, q + 1, p - q - 1)
End Function

' rows of the block down to the last name
Private Function BlockUsed(blk As Range) As Long
    Dim f As Range
    Set f = blk.Columns(3).Find(What:="*", After:=blk.Cells(1, 3), LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If Not f Is Nothing Then BlockUsed = f.Row - blk.Row + 1
End Function

' what happens to the rows of the other model (text for the question)
Private Function KeptText(ds As Worksheet, ByVal hasS As Boolean, ByVal hasD As Boolean, seenE As Object) As String
    Dim blk As Range, used As Long, v As Variant, i As Long, nm As String, n As Long, other As Object, e As Variant, dif As Boolean
    If hasS And hasD Then Exit Function
    Set blk = GsdBlock(ds)
    used = BlockUsed(blk)
    Set other = CreateObject("Scripting.Dictionary")
    If used > 0 Then
        v = blk.Resize(used).Value
        For i = 1 To used
            nm = CellTxt(v(i, 3))
            If Len(nm) > 0 And IsSeismicRow(nm) = hasS Then
                n = n + 1
                other(ElemOfRow(nm)) = True
            End If
        Next i
    End If
    If n = 0 Then KeptText = "The block has no " & IIf(hasS, "seismic", "static") & " rows yet: read that model too.": Exit Function
    If other.Count <> seenE.Count Then dif = True
    For Each e In other.keys
        If Not seenE.Exists(CStr(e)) Then dif = True
    Next e
    KeptText = n & IIf(hasS, " seismic", " static") & " rows of the other model are kept" & IIf(dif, " - WARNING: they are of other elements (" & other.Count & ").", " (same elements).")
End Function

Private Function GsdWrite(ds As Worksheet, els As Collection, combos As Collection, two As Object, res As Object, ByVal hasS As Boolean, ByVal hasD As Boolean, ByVal tag As String, ByVal src As String) As String
    Dim blk As Range, used As Long, v As Variant, i As Long, j As Long, nm As String, rowsS As Collection, rowsD As Collection, rw As Variant
    Dim c As Variant, h As Variant, sfx As Variant, sfxs As Variant, key As String, n As Long, out() As Variant, f As Variant, nKept As Long, stamp As String
    Set blk = GsdBlock(ds)
    Set rowsS = New Collection: Set rowsD = New Collection
    used = BlockUsed(blk)
    If used > 0 Then
        v = blk.Resize(used).Value
        For i = 1 To used
            nm = CellTxt(v(i, 3))
            If Len(nm) > 0 Then
                rw = Array(v(i, 3), v(i, 4), v(i, 5), v(i, 6), v(i, 7), v(i, 8), v(i, 9))
                If IsSeismicRow(nm) Then
                    If Not hasD Then rowsD.Add rw: nKept = nKept + 1
                ElseIf Not hasS Then
                    rowsS.Add rw: nKept = nKept + 1
                End If
            End If
        Next i
    End If
    For Each c In combos
        If two.Exists(CStr(c(1))) Then sfxs = Array("(max)", "(min)") Else sfxs = Array("")
        For Each h In els
            For Each sfx In sfxs
                key = h(0) & "|" & h(4) & "|" & c(1) & "|" & sfx
                If Not res.Exists(key) Then Err.Raise vbObjectError + 12, , "No force for " & c(1) & sfx & " at the " & h(4) & " end of element " & h(0) & "."
                f = res(key)
                rw = Array(c(1) & sfx & "_" & h(0) & "_" & h(4), Round(f(0), 2), Round(f(1), 2), Round(f(2), 2), Round(f(3), 2), Round(f(4), 2), Round(f(5), 2))
                If c(2) Then rowsD.Add rw Else rowsS.Add rw
            Next sfx
        Next h
    Next c
    n = rowsS.Count + rowsD.Count
    If n > blk.Rows.Count Then Err.Raise vbObjectError + 13, , n & " rows, M_TESIR_BLOK holds " & blk.Rows.Count & ": choose fewer elements."
    ReDim out(1 To n, 1 To 9)
    i = 0
    For Each rw In rowsS
        i = i + 1: out(i, 1) = i: out(i, 2) = i
        For j = 0 To 6: out(i, 3 + j) = rw(j): Next j
    Next rw
    For Each rw In rowsD
        i = i + 1: out(i, 1) = i: out(i, 2) = i
        For j = 0 To 6: out(i, 3 + j) = rw(j): Next j
    Next rw
    Application.ScreenUpdating = False
    blk.Resize(n).Value = out
    If used > n Then blk.Rows(n + 1).Resize(used - n).ClearContents
    stamp = tag & " | " & Format$(Now, "yyyy-mm-dd hh:nn") & " | " & src
    GsdStamp McAnchor(ds, "M_TESIR_STATIK", "DG2", True), "Statik model", IIf(hasS, stamp, "")
    GsdStamp McAnchor(ds, "M_TESIR_DEPREM", "DG3", True), "Deprem modeli", IIf(hasD, stamp, "")
    GsdStamp McAnchor(ds, "M_TESIR_SECIM", "DG4", True), "Elemanlar", src
    Application.Calculate
    Application.ScreenUpdating = True
    GsdWrite = SH_GSD & ": " & n & " rows (static " & rowsS.Count & ", seismic " & rowsD.Count & "), " & nKept & " of them kept from the other model." & vbCrLf & _
        "Copy No..T (second to ninth column of the block) to GSD, run it and read the export with GSD sonuclari; until then the ratios are those of the old run." & vbCrLf
End Function

Private Sub GsdStamp(cell As Range, ByVal label As String, ByVal txt As String)
    If Len(CellTxt(cell.Offset(0, -1).Value)) = 0 Then cell.Offset(0, -1).Value = label
    If Len(txt) > 0 Then cell.Value = txt
End Sub

' GSD load block of the data sheet (9 columns), as GSD_OKU reads it
Private Function GsdBlock(ds As Worksheet) As Range
    Set GsdBlock = McAnchor(ds, "M_TESIR_BLOK", "CW26:DE3839", True)
End Function

' ---- report pages ---------------------------------------------------------------------------
Private Function PagesRefresh(wb As Workbook) As String
    Dim uc As Worksheet, rp As Worksheet, gs As Worksheet, n As Long, lg As String, r As Variant
    Set uc = SheetOf(wb, SH_UC)
    If uc Is Nothing Then Err.Raise vbObjectError + 20, , "This workbook has no sheet " & SH_UC & "."
    n = CLng(NumOr0(McAnchor(uc, "M_KAZIK_ADET", "B3").Value))
    If n < 0 Or n > MAX_PILES Then Err.Raise vbObjectError + 20, , SH_UC & ": pile count " & n & " outside 0.." & MAX_PILES & "."
    Application.ScreenUpdating = False
    Set rp = SheetOf(wb, SH_REP)
    If rp Is Nothing Then Set rp = SheetOf(wb, SH_REP2)
    If rp Is Nothing Then
        lg = lg & "No sheet " & SH_REP & " / " & SH_REP2 & ": its tables were not resized." & vbCrLf
    Else
        lg = lg & ReportPages(rp, n)
    End If
    Set gs = SheetOf(wb, SH_GEO)
    If gs Is Nothing Then
        lg = lg & "No sheet " & SH_GEO & ": its table was not resized." & vbCrLf
    Else
        lg = lg & GeoRows(gs, n)
    End If
    Application.Calculate
    On Error Resume Next
    r = Application.Run("'" & Replace(wb.Name, "'", "''") & "'!RAPOR_LISTE.LISTELERI_AYARLA_SESSIZ")
    If Err.Number <> 0 Then
        lg = lg & "Lists not rebuilt (RAPOR_LISTE.LISTELERI_AYARLA_SESSIZ): " & Err.Description & vbCrLf
        Err.Clear
    Else
        lg = lg & "Contents and figure / table lists rebuilt." & vbCrLf
        If Len(CStr(r)) > 0 Then lg = lg & CStr(r) & vbCrLf
    End If
    On Error GoTo 0
    Application.ScreenUpdating = True
    PagesRefresh = lg
End Function

' 2A_KAZIK: pages of the per-pile table and of 8.6.7, page numbers, print area
Private Function ReportPages(rp As Worksheet, ByVal n As Long) As String
    Dim t1 As Long, t2 As Long, t3 As Long, have1 As Long, have2 As Long, need1 As Long, need2 As Long, after As Long
    Dim nPages As Long, k As Long, top As Long, f As String, pa As Range, addr As String, changed As Boolean, lg As String, two As Boolean, gate As Long
    two = HasPage2(rp)                                       ' 8.6.7 page: first phase abutment only
    PageTops rp, t1, t2, t3, two
    gate = -1
    If two Then gate = KkzeGate(rp.Parent)                   ' KKZE choice of AKIS: 0 = the pages from t2 on are not in the report
    If gate = 0 Then rp.Range(rp.Rows(t2), rp.Rows(t3 + PG - 1)).Hidden = False
    have1 = (t2 - t1) \ PG: have2 = (t3 - t2) \ PG
    need1 = PagesFor(n, PER1)
    If two Then need2 = PagesFor(n, PER2)
    after = PagesAfter(rp, t3)
    If need2 <> have2 Then ChangePages rp, t2, t3, need2 - have2, True: changed = True
    If need1 <> have1 Then ChangePages rp, t1, t2, need1 - have1, False: changed = True
    PageTops rp, t1, t2, t3, two
    nPages = (t3 - PG_FIRST) \ PG + after
    ' page numbers: each page = the page before + 1 (page 1 keeps its link to the sheet before)
    For k = 2 To nPages
        top = PG_FIRST + PG * (k - 1)
        f = "=W" & (top - 3) & IIf(gate >= 0 And top >= t2, "+" & GATE_NAME, "+1")
        If rp.Cells(top + 43, COL_W).Formula <> f Then rp.Cells(top + 43, COL_W).Formula = f
    Next k
    ' print area: B:X of every page
    For k = 1 To nPages
        top = PG_FIRST + PG * (k - 1)
        If gate = 0 And top >= t2 Then Exit For
        If pa Is Nothing Then
            Set pa = rp.Range(rp.Cells(top, 2), rp.Cells(top + 44, 24))
        Else
            Set pa = Union(pa, rp.Range(rp.Cells(top, 2), rp.Cells(top + 44, 24)))
        End If
        addr = addr & "," & rp.Range(rp.Cells(top, 2), rp.Cells(top + 44, 24)).Address
    Next k
    If Replace(Replace(rp.PageSetup.PrintArea, ";", ","), "'" & rp.Name & "'!", "") <> Mid$(addr, 2) Then SetPrintAreaLong rp, Mid$(addr, 2), pa
    If gate = 0 Then rp.Range(rp.Rows(t2), rp.Rows(t3 + PG * after - 1)).Hidden = True
    lg = rp.Name & ": per-pile table " & need1 & " page(s)" & IIf(need1 <> have1, " (was " & have1 & ")", "") & _
         IIf(two, ", 8.6.7 " & need2 & " page(s)" & IIf(need2 <> have2, " (was " & have2 & ")", ""), "") & ", " & nPages & " pages, page numbers chained" & IIf(gate = 0, "; the Eylemsizlik pages are hidden (no KKZE in AKIS)", "") & "." & vbCrLf
    ReportPages = lg
End Function

' KKZE gate of the abutment workbook (owner 2026-12-21): -1 = the workbook has no gate, 0 = no KKZE, 1 = KKZE
Private Function KkzeGate(wb As Workbook) As Long
    Dim v As Variant
    KkzeGate = -1
    On Error Resume Next
    v = wb.Names(GATE_NAME).RefersToRange.Cells(1, 1).Value
    If Err.Number <> 0 Then Exit Function
    On Error GoTo 0
    KkzeGate = 1
    If IsError(v) Then Exit Function
    If CStr(v) = "0" Then KkzeGate = 0
End Function

' False only for the second phase workbook: it has the sheet 3_KAZIK_ITME and 2A_KAZIK without the sheet name
' M_KAZIK_SAYFA2. Every other 2A_KAZIK keeps the strict check of PageTops, so a real 8.6.7 page is never
' counted as a spare page of the table before it (its rows move when the table grows).
Private Function HasPage2(rp As Worksheet) As Boolean
    Dim n As Name
    If StrComp(rp.Name, SH_REP, vbTextCompare) <> 0 Then Exit Function
    HasPage2 = True
    If SheetOf(rp.Parent, "3_KAZIK_ITME") Is Nothing Then Exit Function
    On Error Resume Next
    Set n = rp.Names("M_KAZIK_SAYFA2")
    On Error GoTo 0
    HasPage2 = Not n Is Nothing
End Function

Private Sub PageTops(rp As Worksheet, ByRef t1 As Long, ByRef t2 As Long, ByRef t3 As Long, ByVal two As Boolean)
    t1 = McAnchor(rp, "M_KAZIK_SAYFA1", "A186:A231", True).Row
    If Not two Then
        t3 = McAnchor(rp, "M_KAZIK_SAYFA3", "A232:A277", True).Row
        t2 = t3
        If (t1 - PG_FIRST) Mod PG <> 0 Or t3 <= t1 Or (t3 - t1) Mod PG <> 0 Then _
            Err.Raise vbObjectError + 21, , rp.Name & ": the names M_KAZIK_SAYFA1 / 3 (rows " & t1 & ", " & t3 & ") are not on page starts " & PG & " rows apart."
        If StrComp(CellTxt(rp.Cells(t1 + 5, 3).Value), "Elem", vbTextCompare) <> 0 Then _
            Err.Raise vbObjectError + 21, , rp.Name & ": no 'Elem' header in row " & t1 + 5 & " of the per-pile page (M_KAZIK_SAYFA1)."
        Exit Sub
    End If
    t2 = McAnchor(rp, "M_KAZIK_SAYFA2", "A232:A277", True).Row
    t3 = McAnchor(rp, "M_KAZIK_SAYFA3", "A278:A323", True).Row
    If (t1 - PG_FIRST) Mod PG <> 0 Or t2 <= t1 Or t3 <= t2 Or (t2 - t1) Mod PG <> 0 Or (t3 - t2) Mod PG <> 0 Then _
        Err.Raise vbObjectError + 21, , SH_REP & ": the names M_KAZIK_SAYFA1 / 2 / 3 (rows " & t1 & ", " & t2 & ", " & t3 & ") are not on page starts " & PG & " rows apart."
    If StrComp(CellTxt(rp.Cells(t1 + 5, 3).Value), "Elem", vbTextCompare) <> 0 Then _
        Err.Raise vbObjectError + 21, , SH_REP & ": no 'Elem' header in row " & t1 + 5 & " of the per-pile page (M_KAZIK_SAYFA1)."
    If StrComp(CellTxt(rp.Cells(t2 + 9, 4).Value), "Elem", vbTextCompare) <> 0 Then _
        Err.Raise vbObjectError + 21, , SH_REP & ": no 'Elem' header in row " & t2 + 9 & " of the 8.6.7 page (M_KAZIK_SAYFA2)."
End Sub

Private Function PagesFor(ByVal n As Long, ByVal per As Long) As Long
    PagesFor = (n + per - 1) \ per
    If PagesFor < 1 Then PagesFor = 1
End Function

' pages from row t3 to the end of the current print area (at least 1)
Private Function PagesAfter(rp As Worksheet, ByVal t3 As Long) As Long
    Dim parts As Variant, p As Variant, lastRow As Long, rg As Range
    On Error Resume Next
    parts = Split(Replace(rp.PageSetup.PrintArea, ";", ","), ",")
    For Each p In parts
        Set rg = Nothing
        Set rg = rp.Range(CStr(p))
        If Not rg Is Nothing Then
            If rg.Row + rg.Rows.Count - 1 > lastRow Then lastRow = rg.Row + rg.Rows.Count - 1
        End If
    Next p
    On Error GoTo 0
    PagesAfter = (lastRow - t3 + 2) \ PG
    If PagesAfter < 1 Then PagesAfter = 1
End Function

' d > 0: d copies of the base page (rows tBase ..) inserted before row tEnd; d < 0: the last -d pages
' before tEnd deleted (never the base page). clearHead: the copies lose the heading rows 4..7 of the page.
Private Sub ChangePages(rp As Worksheet, ByVal tBase As Long, ByVal tEnd As Long, ByVal d As Long, ByVal clearHead As Boolean)
    Dim i As Long, nt As Long
    If d > 0 Then
        For i = 1 To d
            nt = tEnd + PG * (i - 1)
            rp.Range(rp.Rows(tBase), rp.Rows(tBase + PG - 1)).Copy
            rp.Rows(nt).Insert Shift:=xlDown
            Application.CutCopyMode = False
            If clearHead Then rp.Range(rp.Cells(nt + 4, 2), rp.Cells(nt + 7, 54)).ClearContents
        Next i
    ElseIf d < 0 Then
        If tEnd + PG * d <= tBase Then Err.Raise vbObjectError + 22, , SH_REP & ": cannot delete the base page."
        rp.Range(rp.Rows(tEnd + PG * d), rp.Rows(tEnd - 1)).Delete Shift:=xlUp
    End If
End Sub

' GEO_KAZIK: one table row per pile, at least GEO_MIN; cells of the table columns inserted / deleted
' above its last row, the formulas of the row above copied down; print area to the last row
Private Function GeoRows(gs As Worksheet, ByVal n As Long) As String
    Dim tb As Range, have As Long, want As Long, d As Long, lastR As Long, c1 As Long, c2 As Long, pa As Range
    Set tb = McAnchor(gs, "M_KAZIK_GEO", "K12:S46", True)
    If tb.Rows.Count < 3 Then Err.Raise vbObjectError + 23, , SH_GEO & ": M_KAZIK_GEO must have at least 3 rows."
    If tb.Row < 3 Then Err.Raise vbObjectError + 23, , SH_GEO & ": M_KAZIK_GEO needs its header above it."
    If StrComp(CellTxt(gs.Cells(tb.Row - 2, tb.Column).Value), "Elem", vbTextCompare) <> 0 Then _
        Err.Raise vbObjectError + 23, , SH_GEO & ": no 'Elem' header two rows above M_KAZIK_GEO."
    have = tb.Rows.Count
    want = n
    If want < GEO_MIN Then want = GEO_MIN
    c1 = tb.Column: c2 = tb.Column + tb.Columns.Count - 1
    lastR = tb.Row + have - 1
    If want > have Then
        d = want - have
        gs.Range(gs.Cells(lastR, c1), gs.Cells(lastR + d - 1, c2)).Insert Shift:=xlShiftDown, CopyOrigin:=xlFormatFromLeftOrAbove
        gs.Range(gs.Cells(lastR - 1, c1), gs.Cells(lastR - 1, c2)).Copy Destination:=gs.Range(gs.Cells(lastR, c1), gs.Cells(lastR + d - 1, c2))
        Application.CutCopyMode = False
    ElseIf want < have Then
        d = have - want
        gs.Range(gs.Cells(lastR - d, c1), gs.Cells(lastR - 1, c2)).Delete Shift:=xlShiftUp
    End If
    Set tb = McAnchor(gs, "M_KAZIK_GEO", "K12:S46", True)
    lastR = tb.Row + tb.Rows.Count - 1
    Set pa = gs.Range(gs.Cells(1, 1), gs.Cells(lastR, c2))
    If Replace(Replace(gs.PageSetup.PrintArea, "'" & gs.Name & "'!", ""), gs.Name & "!", "") <> pa.Address Then gs.PageSetup.PrintArea = pa.Address
    GeoRows = SH_GEO & ": " & tb.Rows.Count & " table rows" & IIf(want <> have, " (was " & have & ")", "") & "." & vbCrLf
End Function

' print area longer than 255 characters: through the sheet's Print_Area name (as ORTA_AYAK)
Private Sub SetPrintAreaLong(ws As Worksheet, ByVal addr As String, pa As Range)
    Dim nm As Name, own As Name
    If Len(addr) <= 255 Then ws.PageSetup.PrintArea = addr: Exit Sub
    ws.PageSetup.PrintArea = pa.Areas(1).Address
    For Each nm In ws.Parent.Names
        If Right$(nm.Name, 11) = "!Print_Area" Then
            If NameOnSheet(nm, ws) Then
                If own Is Nothing Or nm.NameLocal <> nm.Name Then Set own = nm
            End If
        End If
    Next nm
    If own Is Nothing Then Err.Raise vbObjectError + 24, , ws.Name & ": print-area name not found."
    own.RefersTo = pa
End Sub

Private Function NameOnSheet(nm As Name, ws As Worksheet) As Boolean
    On Error Resume Next
    NameOnSheet = (TypeOf nm.Parent Is Worksheet)
    If NameOnSheet Then NameOnSheet = (nm.Parent.Name = ws.Name)
    On Error GoTo 0
End Function

' ---- group mode: foundation workbook with group sheets (8'8, owner 2026-11-27) --------------------------------------
' True for a workbook with the group table T_GRUP_TABLO AND the data template SABLON_MIDAS
Private Function GroupMode(wb As Workbook) As Boolean
    If WbName(wb, N_GTAB) Is Nothing Then Exit Function
    GroupMode = Not SheetOf(wb, TPL_DATA) Is Nothing
End Function

Private Function RunReadGroup(ByVal planOnly As Boolean, ByVal pileMode As Long, ByVal pileList As String, ByVal grp As Long, Optional ByVal groups As String = "") As String
    Dim wb As Workbook, ds As Worksheet, k As Long, piers As Collection, ty As String, pj As String, tag As String, lc As Object
    Dim envs As Object, envOf As Object, req As String, readL As String, missL As String, partL As String, other As String
    Dim heads As Collection, src As String, keys As String, h As Variant, res As Object, s As String, ans As Variant, nRows As Long
    Dim tbl As Range, raw As Range, ay As Range, pst As Range
    Dim brL As String
    On Error GoTo Fail
    Set wb = ThisWorkbook
    If BrProbe(wb, pj, s) Then                       ' the whole-bridge model of MIDAS_KOPRU: BRIDGE MODEL SOURCE below
        If Len(s) > 0 Then RunReadGroup = s Else RunReadGroup = BrRunRead(planOnly, pileMode, grp, groups, pj)
        Exit Function
    End If
    k = PickGroup(wb, grp)
    If k = 0 Then RunReadGroup = "STOPPED: no group chosen, nothing was read.": Exit Function
    Set piers = GroupPiers(wb, k, ty)
    If piers.Count = 0 Then RunReadGroup = "STOPPED: group " & k & " has no pier in the pier table (" & N_GROUP & "): nothing was read.": Exit Function
    If ty <> TYPE_PILED Then RunReadGroup = "STOPPED: the foundation type of group " & k & " is " & ty & ", not " & TYPE_PILED & ": it has no piles, nothing was read.": Exit Function
    Set ds = GroupDataSheet(wb, k)
    GroupUcRanges ds, tbl, raw, ay, pst
    If piers.Count > pst.Rows.Count Then Err.Raise vbObjectError + 33, , "Group " & k & " has " & piers.Count & " piers, M_KAZIK_AYAK_DAMGA of " & ds.Name & " holds " & pst.Rows.Count & "."

    ' ---- the model ----
    If Not McGetKey(wb, Not mScripted, MSG_TITLE) Then RunReadGroup = "STOPPED: no MAPI key: nothing was read.": Exit Function
    Logp "Civil NX: model"
    If Not Api("GET", "db/PJCF", "", pj) Then
        If Left$(pj, 10) = "HTTP error" Or pj = "" Then RunReadGroup = "STOPPED: Civil NX does not answer (is it open, is the MAPI connected?). " & Left$(pj, 200): Exit Function
        pj = ""
    End If
    tag = ModelTag(pj)
    Logp "Civil NX: combinations"
    Set lc = TableGet("LCOM-GEN")
    If lc Is Nothing Then Err.Raise vbObjectError + 4, , "The open model (" & tag & ") has no load combinations (db/LCOM-GEN)."
    Set envs = ModelEnvs(lc)
    Set envOf = PierEnvs(envs, piers, req, readL, missL, partL)
    If Len(readL) = 0 Then Err.Raise vbObjectError + 5, , "The open model (" & tag & ") has none of the envelopes " & EnvPattern() & " of the piers of group " & k & " (" & JoinColl(piers) & "): open the foundation model of this group."
    brL = BrStripDep(BrDepPiers(pst, 2), envOf)        ' piers whose Deprem came from a bridge read: ENV_DEP not used
    If Len(brL) > 0 And CountRead(envOf) = 0 Then Err.Raise vbObjectError + 5, , "The Deprem of " & brL & " stays from the bridge model (owner 2026-12-03) and the open model (" & tag & ") has nothing else for the piers of group " & k & ": nothing was read."
    other = OtherPiers(envs, piers)
    If UiStopped() Then RunReadGroup = "STOPPED: by the user.": Exit Function
    If pileMode < MODE_GROUP Or pileMode > MODE_ONLY Then pileMode = MODE_GROUP
    If pileMode <> MODE_GROUP And Not mScripted Then
        Logp "Civil NX: selected elements"
        ans = AskPiles(CellTxt(SheetRangeOpt(ds, "M_KAZIK_KAYNAK").Cells(1, 1).Value), pileMode, False)
        If VarType(ans) = vbBoolean Then RunReadGroup = "STOPPED: nothing was read.": Exit Function
        pileList = CStr(ans)
    End If
    Logp "Civil NX: piles (" & IIf(pileMode = MODE_ONLY, "", PILE_GROUP & ", ") & "elements, nodes)"
    Set heads = PileHeads(src, pileMode, pileList)
    If heads.Count > MAX_PILES Then Err.Raise vbObjectError + 6, , heads.Count & " piles, the pile table holds " & MAX_PILES & "."
    For Each h In heads
        keys = keys & IIf(keys = "", "", ",") & h(0)
    Next h
    nRows = GroupRowCount(ds, piers, envOf, heads.Count)

    s = "Model: " & tag & vbCrLf & "Group " & k & " (" & GroupName(wb, k) & "), data sheet " & ds.Name & vbCrLf & _
        "Piers in this model: " & readL & vbCrLf & IIf(partL = "", "", "Only some envelopes: " & partL & " - the others are kept from the last read when the piles are the same, else emptied." & vbCrLf) & _
        IIf(missL = "", "", "Not in this model (eksik, their rows are kept): " & missL & vbCrLf) & _
        IIf(brL = "", "", "Deprem stays from the bridge model (not read here): " & brL & " - kept by pier + No when the pile count is the same, else dropped (then read the bridge model again)." & vbCrLf) & _
        IIf(other = "", "", "Envelopes of piers outside group " & k & " (not read): " & other & vbCrLf) & _
        "Piles: " & heads.Count & " (" & src & ")" & vbCrLf & "Pile rows after the read: " & nRows & " of " & MAX_PILES & vbCrLf
    If planOnly Then
        s = "PLAN. " & s
        For Each h In heads
            s = s & "  " & h(0) & " " & h(4) & "-end node " & h(1) & " x " & Format$(h(2), "0.00") & " y " & Format$(h(3), "0.00") & vbCrLf
        Next h
        RunReadGroup = s
        Exit Function
    End If
    If nRows > MAX_PILES Then Err.Raise vbObjectError + 33, , nRows & " pile rows, the pile table of " & ds.Name & " holds " & MAX_PILES & ": nothing was read."
    If Not mScripted Then
        s = s & vbCrLf & "The pile-head loads of these piers replace their rows in " & ds.Name & "; the report pages follow the pile count. Continue?"
        If UiMsg(s, vbOKCancel + vbQuestion, MSG_TITLE) <> vbOK Then RunReadGroup = "STOPPED: nothing was read.": Exit Function
    End If

    ' ---- forces ----
    Set res = CreateObject("Scripting.Dictionary")
    Logp "Civil NX: pile-head forces (max)"
    ReadTable keys, "max", res, req
    Logp "Civil NX: pile-head forces (min)"
    ReadTable keys, "min", res, req
    If UiStopped() Then RunReadGroup = "STOPPED: by the user (nothing was written).": Exit Function

    ' ---- write ----
    Logp "Workbook: " & ds.Name & " and the report pages"
    s = WriteUcGroup(ds, piers, heads, res, tag & " | " & Format$(Now, "yyyy-mm-dd hh:nn"), src, envOf)
    Logp "Workbook: report pages (TEMEL_GRUP)"
    s = s & GroupRefresh(wb)
    RunReadGroup = "Done. Model: " & tag & vbCrLf & "Group " & k & " (" & ds.Name & ")." & vbCrLf & s & IIf(other = "", "", "Envelopes of piers outside the group, not read: " & other & "." & vbCrLf) & mLog
    Exit Function
Fail:
    Application.ScreenUpdating = True
    Application.CutCopyMode = False
    RunReadGroup = "STOPPED: " & Err.Description & IIf(Len(mLog) > 0, vbCrLf & mLog, "")
End Function

' model-free writer of MIDAS_KAZIK_TEST_YAZ in group mode
Private Function TestGroup(ByVal n As Long, ByVal envUse As String, ByVal tag As String, ByVal addP As Double, ByVal grp As Long, ByVal pierList As String) As String
    Dim wb As Workbook, k As Long, piers As Collection, ty As String, ds As Worksheet, envOf As Object, want As Object, p As Variant
    Dim heads As Collection, res As Object, i As Long, e As Long, j As Long, pk As Long, env As Variant, s As String, x As Variant, ign As String
    On Error GoTo Fail
    Set wb = ThisWorkbook
    k = PickGroup(wb, grp)
    Set piers = GroupPiers(wb, k, ty)
    If piers.Count = 0 Then TestGroup = "STOPPED: group " & k & " has no pier in the pier table (" & N_GROUP & "): nothing was written.": Exit Function
    If ty <> TYPE_PILED Then TestGroup = "STOPPED: the foundation type of group " & k & " is " & ty & ", not " & TYPE_PILED & ": it has no piles, nothing was written.": Exit Function
    Set ds = GroupDataSheet(wb, k)
    If n < 1 Or n > MAX_PILES Then Err.Raise vbObjectError + 1, , "n must be 1.." & MAX_PILES & "."
    If envUse = "" Then envUse = ENV_LIST
    Set want = PierSet(pierList)
    Set heads = New Collection
    For i = 1 To n
        e = 13999 + i
        heads.Add Array(e, e, ((i - 1) Mod 4) * 3#, ((i - 1) \ 4) * 3#, "I")
    Next i
    Set res = CreateObject("Scripting.Dictionary")
    Set envOf = CreateObject("Scripting.Dictionary")
    For Each p In piers
        pk = pk + 1
        If want.Count = 0 Or want.Exists(UCase$(CStr(p))) Then
            envOf(UCase$(CStr(p))) = envUse
            For i = 1 To n
                e = 13999 + i
                j = 0
                For Each env In Split(ENV_LIST, "|")
                    j = j + 1
                    res(e & "|" & UCase$(EnvName(CStr(env), CStr(p))) & "|max") = Array(-(10000# * pk + j * 1000 + i + addP), 1, 2, 3, 4, 5, "I[" & e & "]")
                    res(e & "|" & UCase$(EnvName(CStr(env), CStr(p))) & "|min") = Array(-(10000# * pk + j * 1000 + 500 + i + addP), 1, 2, 3, 4, 5, "I[" & e & "]")
                Next env
            Next i
        Else
            envOf(UCase$(CStr(p))) = ""
        End If
    Next p
    For Each x In want.keys
        If Not envOf.Exists(CStr(x)) Then ign = ign & IIf(ign = "", "", ", ") & x
    Next x
    If Len(ign) > 0 Then mLog = mLog & "Not piers of group " & k & " (ignored): " & ign & "." & vbCrLf
    If want.Count > 0 And CountRead(envOf) = 0 Then Err.Raise vbObjectError + 1, , "None of the piers " & ign & " is in group " & k & "."
    If tag = "" Then tag = "TEST " & n & " piles | " & Format$(Now, "yyyy-mm-dd hh:nn")
    s = WriteUcGroup(ds, piers, heads, res, tag, "test (MIDAS_KAZIK_TEST_YAZ)", envOf)
    s = s & GroupRefresh(wb)
    TestGroup = "Done. Group " & k & " (" & ds.Name & ")." & vbCrLf & s & mLog
    Exit Function
Fail:
    Application.ScreenUpdating = True
    Application.CutCopyMode = False
    TestGroup = "STOPPED: " & Err.Description & IIf(Len(mLog) > 0, vbCrLf & mLog, "")
End Function

' the group of a read: grp > 0 as given (scripted entries), else the active sheet's group (group sheet, _Y sheet, data
' sheet), else picked from the piled groups; 0 = cancelled. Scripted entries must give it.
Private Function PickGroup(wb As Workbook, ByVal grp As Long) As Long
    Dim nG As Long, k As Long, items() As String, nums() As Long, n As Long, ty As String, ps As Collection, i As Long, ws As Object
    Dim wsh As Worksheet
    nG = NmRange(wb, N_GTAB).Rows.Count
    If grp > 0 Then
        If grp > nG Then Err.Raise vbObjectError + 30, , "Group " & grp & " is not in " & N_GTAB & " (1.." & nG & ")."
        PickGroup = grp
        Exit Function
    End If
    If mScripted Then Err.Raise vbObjectError + 30, , "This workbook has foundation groups (" & N_GTAB & "): give the group number as the last argument."
    On Error Resume Next
    Set ws = wb.ActiveSheet
    On Error GoTo 0
    If Not ws Is Nothing Then
        If TypeOf ws Is Worksheet Then
            Set wsh = ws
            k = SheetGroup(wsh)
        End If
    End If
    If k >= 1 And k <= nG Then PickGroup = k: Exit Function
    ReDim items(0 To nG - 1)
    ReDim nums(1 To nG)
    For k = 1 To nG
        Set ps = GroupPiers(wb, k, ty)
        If ps.Count > 0 And ty = TYPE_PILED Then
            items(n) = "Grup " & k & ": " & GroupName(wb, k) & " (" & ps.Count & " ayak)"
            n = n + 1
            nums(n) = k
        End If
    Next k
    If n = 0 Then Err.Raise vbObjectError + 30, , "No group of the pier table is piled (" & TYPE_PILED & "): nothing to read."
    ReDim Preserve items(0 To n - 1)
    i = UiChoice(U("Hangi temel grubu okunsun? (Etkin sayfa bir temel grubunun sayfas\u0131 de\u011Fil.)"), items, MSG_TITLE, 1)
    If i >= 1 And i <= n Then PickGroup = nums(i)
End Function

' group number of a group sheet (first cell of M_TEMEL_ZINCIR), a _Y sheet (M_TEMEL_Y_NO) or a data sheet (M_TESIR_NO);
' 0 for any other sheet and for every template
Private Function SheetGroup(ws As Worksheet) As Long
    Dim r As Range, v As Variant
    If StrComp(Left$(ws.Name, Len(TPL_PFX)), TPL_PFX, vbTextCompare) = 0 Then Exit Function
    Set r = SheetRangeOpt(ws, M_CHAIN)
    If Not r Is Nothing Then
        v = r.Cells(1, 1).Value
        If Not IsError(v) Then
            If IsNumeric(v) And Not IsEmpty(v) Then
                If CDbl(v) = Int(CDbl(v)) And CDbl(v) >= 1 And CDbl(v) <= 100000 Then SheetGroup = CLng(v): Exit Function
            End If
        End If
    End If
    SheetGroup = NameNumber(ws, M_Y_NO)
    If SheetGroup = 0 Then SheetGroup = NameNumber(ws, M_DATA_NO)
End Function

' piers of group k in pier-table order (T_GRUP_NO beside G_AYAK_TABLOSU); ty = KAZIKLI when every pier of the group is,
' else the first other Temel Tip ("?" when it cannot be read)
Private Function GroupPiers(wb As Workbook, ByVal k As Long, ByRef ty As String) As Collection
    Dim t As Variant, g As Variant, i As Long, v As Variant, p As String, tp As String, seen As Object
    t = NmRange(wb, N_PIERS).Value
    g = NmRange(wb, N_GROUP).Value
    Set seen = CreateObject("Scripting.Dictionary")
    Set GroupPiers = New Collection
    ty = ""
    For i = 1 To UBound(g, 1)
        If i > UBound(t, 1) Then Exit For
        v = g(i, 1)
        If Not IsError(v) Then
            If IsNumeric(v) And Not IsEmpty(v) Then
                If CDbl(v) = k Then
                    p = CellTxt(t(i, 1))
                    If Len(p) > 0 Then
                        If seen.Exists(UCase$(p)) Then Err.Raise vbObjectError + 30, , "Pier " & p & " is twice in group " & k & " of the pier table."
                        seen(UCase$(p)) = True
                        GroupPiers.Add p
                        tp = "?"
                        If UBound(t, 2) >= COL_TYPE Then tp = NormType(t(i, COL_TYPE))
                        If Len(tp) = 0 Then tp = "?"
                        If tp <> TYPE_PILED Then
                            If ty = "" Or ty = TYPE_PILED Then ty = tp
                        ElseIf ty = "" Then
                            ty = TYPE_PILED
                        End If
                    End If
                End If
            End If
        End If
    Next i
End Function

Private Function GroupName(wb As Workbook, ByVal k As Long) As String
    On Error Resume Next
    GroupName = CellTxt(NmRange(wb, N_GTAB).Cells(k, 2).Value)
    On Error GoTo 0
End Function

' the data sheet of group k: sheet-level M_TESIR_NO = k, never a SABLON_ sheet
Private Function GroupDataSheet(wb As Workbook, ByVal k As Long) As Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If StrComp(Left$(ws.Name, Len(TPL_PFX)), TPL_PFX, vbTextCompare) <> 0 Then
            If NameNumber(ws, M_DATA_NO) = k Then
                If Not GroupDataSheet Is Nothing Then Err.Raise vbObjectError + 31, , "Two data sheets hold group " & k & " (" & M_DATA_NO & "): '" & GroupDataSheet.Name & "' and '" & ws.Name & "'."
                Set GroupDataSheet = ws
            End If
        End If
    Next ws
    If GroupDataSheet Is Nothing Then Err.Raise vbObjectError + 31, , "Group " & k & " has no data sheet (sheet-level name " & M_DATA_NO & " = " & k & "): run Temel grubu sayfalari first."
End Function

' a sheet-level name of the data sheet with its size; stops when it is missing (data sheet older than the data template)
Private Function NeedRange(ds As Worksheet, ByVal nm As String, ByVal nCols As Long, ByVal minRows As Long) As Range
    Set NeedRange = SheetRangeOpt(ds, nm)
    If NeedRange Is Nothing Then Err.Raise vbObjectError + 32, , "The data sheet '" & ds.Name & "' has no sheet-level name " & nm & ": apply the data template (" & TPL_DATA & ") to it, or let Temel grubu sayfalari make it again."
    If nCols > 0 And NeedRange.Columns.Count <> nCols Then Err.Raise vbObjectError + 32, , ds.Name & ": the name " & nm & " must be " & nCols & " column(s) wide."
    If NeedRange.Rows.Count < minRows Then Err.Raise vbObjectError + 32, , ds.Name & ": the name " & nm & " must have at least " & minRows & " rows."
End Function

' the pile areas of a data sheet, by its sheet-level names only
Private Sub GroupUcRanges(ds As Worksheet, tbl As Range, raw As Range, ay As Range, pst As Range)
    Set tbl = NeedRange(ds, "M_KAZIK_TABLO", 13, MAX_PILES)
    Set raw = NeedRange(ds, "M_KAZIK_HAM", 9, 6 * MAX_PILES)
    Set ay = NeedRange(ds, "M_KAZIK_AYAK", 1, MAX_PILES)
    Set pst = NeedRange(ds, "M_KAZIK_AYAK_DAMGA", 3, 1)
    NeedRange ds, "M_KAZIK_ADET", 0, 1
    NeedRange ds, "M_KAZIK_DAMGA", 0, 1
    NeedRange ds, "M_KAZIK_KAYNAK", 0, 1
    If tbl.Row < 2 Or raw.Row < 2 Then Err.Raise vbObjectError + 11, , ds.Name & ": the pile tables need their header row above them."
    If ay.Row <> tbl.Row Then Err.Raise vbObjectError + 11, , ds.Name & ": M_KAZIK_AYAK must start on the first row of M_KAZIK_TABLO."
    If StrComp(CellTxt(tbl.Cells(0, 2).Value), "Elem", vbTextCompare) <> 0 Or StrComp(CellTxt(raw.Cells(0, 1).Value), "Elem", vbTextCompare) <> 0 Then _
        Err.Raise vbObjectError + 11, , ds.Name & " does not have the MIDAS_KAZIK layout (header 'Elem' above the pile table and the raw table)."
End Sub

' envelope of one pier: ENV_SER + P4 -> ENV_SER_P4
Private Function EnvName(ByVal env As String, ByVal pier As String) As String
    EnvName = Replace(Replace(ENV_PIER_FMT, "<ENV>", env), "<PIER>", pier)
End Function

' the three envelope names of a pier as text, for messages
Private Function EnvPattern() As String
    Dim env As Variant
    For Each env In Split(ENV_LIST, "|")
        EnvPattern = EnvPattern & IIf(EnvPattern = "", "", ", ") & EnvName(CStr(env), "<pier>")
    Next env
End Function

' the pier in an envelope name of env (pattern ENV_PIER_FMT), in capitals; "" when it is not one
Private Function EnvPier(ByVal nm As String, ByVal env As String) As String
    Dim a As String, b As String, p As Long
    p = InStr(ENV_PIER_FMT, "<PIER>")
    a = UCase$(Replace(Left$(ENV_PIER_FMT, p - 1), "<ENV>", env))
    b = UCase$(Replace(Mid$(ENV_PIER_FMT, p + 6), "<ENV>", env))
    nm = UCase$(nm)
    If Len(nm) <= Len(a) + Len(b) Then Exit Function
    If Left$(nm, Len(a)) <> a Or Right$(nm, Len(b)) <> b Then Exit Function
    EnvPier = Mid$(nm, Len(a) + 1, Len(nm) - Len(a) - Len(b))
End Function

' the combination names of the model: capitals -> as written there
Private Function ModelEnvs(lc As Object) As Object
    Dim k As Variant, d As Object
    Set d = CreateObject("Scripting.Dictionary")
    For Each k In lc.keys
        d(UCase$(CStr(lc(k)("NAME")))) = CStr(lc(k)("NAME"))
    Next k
    Set ModelEnvs = d
End Function

' per pier (capitals) the envelopes of ENV_LIST the model has for it ("ENV_SER|ENV_STR", "" = none); req = their model
' names for ReadTable; readL / missL / partL = piers with envelopes / without / with only some of them
Private Function PierEnvs(envs As Object, piers As Collection, ByRef req As String, ByRef readL As String, ByRef missL As String, ByRef partL As String) As Object
    Dim p As Variant, env As Variant, nm As String, u As String, n As Long, d As Object
    Set d = CreateObject("Scripting.Dictionary")
    For Each p In piers
        u = "": n = 0
        For Each env In Split(ENV_LIST, "|")
            nm = UCase$(EnvName(CStr(env), CStr(p)))
            If envs.Exists(nm) Then
                u = u & IIf(u = "", "", "|") & env
                req = req & IIf(req = "", "", "|") & envs(nm)
                n = n + 1
            End If
        Next env
        d(UCase$(CStr(p))) = u
        If n = 0 Then
            missL = missL & IIf(missL = "", "", ", ") & p
        Else
            readL = readL & IIf(readL = "", "", ", ") & p
            If n < 3 Then partL = partL & IIf(partL = "", "", ", ") & p & " [" & Replace(u, "|", ", ") & "]"
        End If
    Next p
    Set PierEnvs = d
End Function

' piers with envelopes in the model that are not in the group
Private Function OtherPiers(envs As Object, piers As Collection) As String
    Dim inG As Object, seen As Object, k As Variant, env As Variant, pr As String, p As Variant
    Set inG = CreateObject("Scripting.Dictionary")
    Set seen = CreateObject("Scripting.Dictionary")
    For Each p In piers
        inG(UCase$(CStr(p))) = True
    Next p
    For Each k In envs.keys
        For Each env In Split(ENV_LIST, "|")
            pr = EnvPier(CStr(k), CStr(env))
            If Len(pr) > 0 Then
                If Not inG.Exists(pr) And Not seen.Exists(pr) Then
                    seen(pr) = True
                    OtherPiers = OtherPiers & IIf(OtherPiers = "", "", ", ") & pr
                End If
            End If
        Next env
    Next k
End Function

' pile rows after a read: a pile row per pier read now, the rows kept of every other pier of the group
Private Function GroupRowCount(ds As Worksheet, piers As Collection, envOf As Object, ByVal nHeads As Long) As Long
    Dim n0 As Long, a As Variant, cnt As Object, i As Long, p As Variant, pk As String
    Set cnt = CreateObject("Scripting.Dictionary")
    n0 = CLng(NumOr0(SheetRangeOpt(ds, "M_KAZIK_ADET").Cells(1, 1).Value))
    If n0 > MAX_PILES Then n0 = MAX_PILES
    If n0 > 0 Then
        a = SheetRangeOpt(ds, "M_KAZIK_AYAK").Resize(n0 + 1).Value
        For i = 1 To n0
            pk = UCase$(CellTxt(a(i, 1)))
            cnt(pk) = cnt(pk) + 1
        Next i
    End If
    For Each p In piers
        pk = UCase$(CStr(p))
        If Len(envOf(pk)) > 0 Then
            GroupRowCount = GroupRowCount + nHeads
        ElseIf cnt.Exists(pk) Then
            GroupRowCount = GroupRowCount + cnt(pk)
        End If
    Next p
End Function

' group mode: writes the piles of every pier of the group into the data sheet. envOf(pier in capitals) = the envelopes
' read now for it ("ENV_SER|ENV_STR", "" = not in the model: its rows are kept); res as ReadTable fills it with the pier
' envelopes. Rows by pier in pier-table order, then pile; stamp rows per pier; returns a summary.
Private Function WriteUcGroup(ds As Worksheet, piers As Collection, heads As Collection, res As Object, ByVal stamp As String, ByVal src As String, envOf As Object) As String
    Dim tbl As Range, raw As Range, ay As Range, pst As Range, n0 As Long, oldT As Variant, oldR As Variant, oldA As Variant, oldS As Variant
    Dim rowsOf As Object, oldSt As Object, inG As Object, p As Variant, pk As String, i As Long, j As Long, r As Long, rr As Long, c As Long, oi As Long
    Dim total As Long, out() As Variant, outA() As Variant, rw() As Variant, stOut() As Variant, h As Variant, env As Variant, side As Variant, v As Variant
    Dim xs As Object, ys As Object, use As Object, same As Boolean, st As String, e As Long, kept As String, never As String, emptied As String
    Dim srcs As Object, k As Variant, note As String, prevSt As String, readL As String, missL As String, drop As String, nRead As Long
    Dim brP As Object, isBr As Boolean, noOf As Object, o1 As Long, brSrc As String, brDrop As String, nOld As Long, isKeep As Boolean
    GroupUcRanges ds, tbl, raw, ay, pst
    If piers.Count > pst.Rows.Count Then Err.Raise vbObjectError + 33, , "The group has " & piers.Count & " piers, M_KAZIK_AYAK_DAMGA of " & ds.Name & " holds " & pst.Rows.Count & "."
    n0 = CLng(NumOr0(SheetRangeOpt(ds, "M_KAZIK_ADET").Cells(1, 1).Value))
    If n0 < 0 Then n0 = 0
    If n0 > MAX_PILES Then n0 = MAX_PILES
    Set rowsOf = CreateObject("Scripting.Dictionary")
    If n0 > 0 Then
        oldT = tbl.Resize(n0).Value
        oldR = raw.Resize(6 * n0).Value
        oldA = ay.Resize(n0 + 1).Value                       ' one row more: always a 2-D array
        For i = 1 To n0
            pk = UCase$(CellTxt(oldA(i, 1)))
            If Not rowsOf.Exists(pk) Then rowsOf.Add pk, New Collection
            rowsOf(pk).Add i
        Next i
    End If
    Set oldSt = CreateObject("Scripting.Dictionary")
    oldS = pst.Value
    For i = 1 To UBound(oldS, 1)
        pk = UCase$(CellTxt(oldS(i, 1)))
        If Len(pk) > 0 And Not oldSt.Exists(pk) Then oldSt(pk) = Array(CellTxt(oldS(i, 2)), CellTxt(oldS(i, 3)))
    Next i
    Set brP = BrDepPiers(pst, 2)                            ' Deprem from a bridge read: never written here (owner 2026-12-03)
    BrStripDep brP, envOf
    Set inG = CreateObject("Scripting.Dictionary")
    For Each p In piers
        pk = UCase$(CStr(p))
        inG(pk) = True
        If Len(envOf(pk)) > 0 Then
            total = total + heads.Count
        ElseIf rowsOf.Exists(pk) Then
            total = total + rowsOf(pk).Count
        End If
    Next p
    If total > MAX_PILES Then Err.Raise vbObjectError + 33, , total & " pile rows, the pile table of " & ds.Name & " holds " & MAX_PILES & ": nothing was written."
    If total = 0 Then Err.Raise vbObjectError + 33, , "No pier of the group has forces: nothing was written."
    For Each k In rowsOf.keys
        If Not inG.Exists(CStr(k)) Then drop = drop & IIf(drop = "", "", ", ") & IIf(CStr(k) = "", "without a pier", CStr(k)) & " (" & rowsOf(k).Count & ")"
    Next k
    ReDim out(1 To total, 1 To 13)
    ReDim outA(1 To total, 1 To 1)
    ReDim rw(1 To 6 * total, 1 To 9)
    ReDim stOut(1 To pst.Rows.Count, 1 To 3)
    Set xs = Ranks(heads, 2)
    Set ys = Ranks(heads, 3)
    For Each p In piers
        pk = UCase$(CStr(p))
        j = j + 1
        stOut(j, 1) = CStr(p)
        If Len(envOf(pk)) > 0 Then
            nRead = nRead + 1
            readL = readL & IIf(readL = "", "", ", ") & p
            Set use = CreateObject("Scripting.Dictionary")
            For Each env In Split(envOf(pk), "|")
                use(CStr(env)) = True
            Next env
            same = False
            isBr = brP.Exists(pk)
            If isBr Then                                         ' keep key of a bridge-Deprem pier: pier + No, same count
                Set noOf = CreateObject("Scripting.Dictionary")
                same = BrSameNo(oldT, rowsOf, pk, heads.Count, noOf)
            ElseIf use.Count < 3 Then
                same = PierSame(oldT, rowsOf, pk, heads)
            End If
            i = 0
            For Each h In heads
                i = i + 1
                r = r + 1
                out(r, 1) = i: out(r, 2) = h(0): out(r, 3) = h(1)
                out(r, 4) = Round(h(2), 3): out(r, 5) = Round(h(3), 3)
                out(r, 6) = ys(RKey(h(3))): out(r, 7) = xs(RKey(h(2)))
                outA(r, 1) = CStr(p)
                c = 7
                For Each env In Split(ENV_LIST, "|")
                    For Each side In Array("max", "min")
                        c = c + 1
                        rr = rr + 1
                        If use.Exists(CStr(env)) Then
                            v = ForceOf(res, h, UCase$(EnvName(CStr(env), CStr(p))), CStr(side))
                            out(r, c) = Round(-v(0), 2)            ' compression +: Min from (max), Mak from (min)
                            rw(rr, 1) = h(0): rw(rr, 2) = EnvName(CStr(env), CStr(p)) & "(" & side & ")": rw(rr, 3) = v(6)
                            rw(rr, 4) = v(0): rw(rr, 5) = v(1): rw(rr, 6) = v(2): rw(rr, 7) = v(3): rw(rr, 8) = v(4): rw(rr, 9) = v(5)
                        ElseIf same Then
                            If isBr Then oi = noOf(CStr(i)) Else oi = rowsOf(pk)(i)
                            out(r, c) = oldT(oi, c)
                            For e = 1 To 9: rw(rr, e) = oldR(6 * (oi - 1) + c - 7, e): Next e
                        End If
                    Next side
                Next env
            Next h
            ' the pier's stamp in the KAZIK_UC form: a partial read names its envelopes and the read of each kept one
            st = stamp
            If use.Count < 3 Then
                Set srcs = CreateObject("Scripting.Dictionary")
                kept = "": never = "": emptied = "": e = 0: prevSt = "": brDrop = ""
                If oldSt.Exists(pk) Then prevSt = oldSt(pk)(0)
                o1 = 0
                If same Then
                    If isBr Then o1 = noOf("1") Else o1 = rowsOf(pk)(1)
                End If
                For Each env In Split(ENV_LIST, "|")
                    e = e + 1
                    If isBr And CStr(env) = BR_ENV Then          ' the bridge Deprem: kept by No, else dropped (the mark stays)
                        brSrc = BrDepSource(prevSt)
                        isKeep = False
                        If same Then isKeep = (CellTxt(oldT(o1, 6 + 2 * e)) <> "")
                        If isKeep Then
                            srcs(brSrc) = srcs(brSrc) & IIf(srcs(brSrc) = "", "", ", ") & env
                            note = note & p & ": Deprem stays from the bridge model (" & heads.Count & " piles matched by pier + No)." & vbCrLf
                        Else
                            brDrop = STAMP_SEP & BR_ENV & BR_DROP & brSrc
                            nOld = 0
                            If rowsOf.Exists(pk) Then nOld = rowsOf(pk).Count
                            If same Then
                                note = note & p & ": WARNING: the bridge Deprem is empty: read the bridge model again (Deprem stays from the bridge model, this model does not fill it)." & vbCrLf
                            Else
                                note = note & p & ": WARNING: the bridge Deprem was DROPPED because the pile count differs (" & nOld & " rows before, " & heads.Count & " piles in this model, or the No column is not 1.." & heads.Count & "): read the bridge model again." & vbCrLf
                            End If
                        End If
                    ElseIf Not use.Exists(CStr(env)) Then
                        If Not same Then
                            emptied = emptied & IIf(emptied = "", "", ", ") & env
                        ElseIf CellTxt(oldT(o1, 6 + 2 * e)) = "" Then   ' emptied by an earlier read: nothing is kept
                            never = never & IIf(never = "", "", ", ") & env
                        Else
                            kept = kept & IIf(kept = "", "", ", ") & env
                            k = StampSource(prevSt, CStr(env))
                            srcs(k) = srcs(k) & IIf(srcs(k) = "", "", ", ") & env
                        End If
                    End If
                Next env
                st = st & " [" & Replace(envOf(pk), "|", ", ") & "]"
                For Each k In srcs.keys
                    st = st & STAMP_SEP & srcs(k) & STAMP_KEPT & k
                Next k
                st = st & brDrop
                If kept <> "" Then note = note & p & ": kept from the last read (same piles): " & kept & "." & vbCrLf
                If never <> "" Then note = note & p & ": still empty (not in this model): " & never & "." & vbCrLf
                If emptied <> "" Then note = note & p & ": emptied (not in this model, and the piles differ from the last read): " & emptied & "." & vbCrLf
            End If
            stOut(j, 2) = st: stOut(j, 3) = src
        Else
            missL = missL & IIf(missL = "", "", ", ") & p
            If rowsOf.Exists(pk) Then
                For Each k In rowsOf(pk)
                    oi = CLng(k)
                    r = r + 1
                    For c = 1 To 13: out(r, c) = oldT(oi, c): Next c
                    outA(r, 1) = CStr(p)
                    For e = 1 To 6
                        rr = rr + 1
                        For c = 1 To 9: rw(rr, c) = oldR(6 * (oi - 1) + e, c): Next c
                    Next e
                Next k
                note = note & p & ": not in this model (eksik), its " & rowsOf(pk).Count & " rows are kept." & vbCrLf
            Else
                note = note & p & ": not in this model (eksik), no rows yet." & vbCrLf
            End If
            If oldSt.Exists(pk) Then stOut(j, 2) = oldSt(pk)(0): stOut(j, 3) = oldSt(pk)(1)
        End If
    Next p
    Application.ScreenUpdating = False
    tbl.ClearContents
    raw.ClearContents
    ay.ClearContents
    tbl.Resize(total).Value = out
    ay.Resize(total).Value = outA
    raw.Resize(6 * total).Value = rw
    pst.Value = stOut
    SheetRangeOpt(ds, "M_KAZIK_ADET").Cells(1, 1).Value = total
    SheetRangeOpt(ds, "M_KAZIK_DAMGA").Cells(1, 1).Value = nRead & " / " & piers.Count & " ayak: " & readL & IIf(missL = "", "", " | eksik: " & missL) & " | " & stamp
    If nRead > 0 Then SheetRangeOpt(ds, "M_KAZIK_KAYNAK").Cells(1, 1).Value = src
    Application.Calculate
    WriteUcGroup = ds.Name & ": " & total & " pile rows (" & nRead & " of " & piers.Count & " piers read: " & readL & "), " & 6 * total & " raw rows." & vbCrLf & note & _
        IIf(drop = "", "", "Dropped (not a pier of the group): " & drop & "." & vbCrLf)
End Function

' True when the earlier rows of the pier hold these piles (elements in the same order)
Private Function PierSame(oldT As Variant, rowsOf As Object, ByVal pk As String, heads As Collection) As Boolean
    Dim h As Variant, i As Long
    If Not rowsOf.Exists(pk) Then Exit Function
    If rowsOf(pk).Count <> heads.Count Then Exit Function
    For Each h In heads
        i = i + 1
        If CLng(NumOr0(oldT(rowsOf(pk)(i), 2))) <> CLng(h(0)) Then Exit Function
    Next h
    PierSame = True
End Function

' the pages after a write in group mode: TEMEL_GRUP's refresh; its log, or "FAIL:..." (also when it cannot be run)
Private Function GroupRefreshRaw(wb As Workbook) As String
    Dim r As Variant
    On Error Resume Next
    r = Application.Run("'" & Replace(wb.Name, "'", "''") & "'!" & REFRESH_MACRO)
    If Err.Number <> 0 Then
        GroupRefreshRaw = "FAIL:" & REFRESH_MACRO & " could not be run (" & Err.Description & ")."
        Err.Clear
    ElseIf IsError(r) Then
        GroupRefreshRaw = "FAIL:" & REFRESH_MACRO & " returned an error value."
    Else
        GroupRefreshRaw = CStr(r)
    End If
    On Error GoTo 0
    Application.ScreenUpdating = True
    Application.CutCopyMode = False
End Function

Private Function GroupRefresh(wb As Workbook) As String
    Dim r As String
    r = GroupRefreshRaw(wb)
    If Left$(r, 5) = "FAIL:" Then
        GroupRefresh = "Report pages NOT refreshed: " & Mid$(r, 6) & vbCrLf
    Else
        GroupRefresh = "Report pages, GEO, numbers and lists refreshed (" & REFRESH_MACRO & ")." & vbCrLf & r & IIf(Len(r) = 0 Or Right$(r, 1) = vbLf, "", vbCrLf)
    End If
End Function

' piers with envelopes read now
Private Function CountRead(envOf As Object) As Long
    Dim k As Variant
    For Each k In envOf.keys
        If Len(envOf(k)) > 0 Then CountRead = CountRead + 1
    Next k
End Function

' "P2|P3" or "P2, P3" -> set of piers in capitals
Private Function PierSet(ByVal txt As String) As Object
    Dim x As Variant, d As Object
    Set d = CreateObject("Scripting.Dictionary")
    For Each x In Split(Replace(txt, ",", "|"), "|")
        If Len(Trim$(CStr(x))) > 0 Then d(UCase$(Trim$(CStr(x)))) = True
    Next x
    Set PierSet = d
End Function

Private Function JoinColl(c As Collection) As String
    Dim x As Variant
    For Each x In c
        JoinColl = JoinColl & IIf(JoinColl = "", "", ", ") & x
    Next x
End Function

' ---- group mode: GSD load block --------------------------------------------------------------------------------------
Private Function RunGsdGroup(ByVal planOnly As Boolean, ByVal pileMode As Long, ByVal pileList As String, ByVal grp As Long, Optional ByVal groups As String = "") As String
    Dim wb As Workbook, ds As Worksheet, k As Long, piers As Collection, ty As String, pj As String, tag As String, lc As Object
    Dim combosOf As Object, allC As Collection, cs As Collection, seenC As Object, c As Variant, p As Variant, els As Collection
    Dim src As String, s As String, h As Variant, keys As String, res As Object, two As Object, ans As Variant, r As Range
    Dim readL As String, missL As String, other As String, nS As Long, nD As Long, pS As Long, pD As Long, nNew As Long, nKept As Long
    Dim blk As Range, pst As Range, def As String
    Dim brG As Object, brNote As String
    On Error GoTo Fail
    Set wb = ThisWorkbook
    If BrProbe(wb, pj, s) Then                       ' the whole-bridge model of MIDAS_KOPRU: BRIDGE MODEL SOURCE below
        If Len(s) > 0 Then RunGsdGroup = s Else RunGsdGroup = BrRunGsd(planOnly, pileMode, pileList, grp, groups, pj)
        Exit Function
    End If
    k = PickGroup(wb, grp)
    If k = 0 Then RunGsdGroup = "STOPPED: no group chosen, nothing was read.": Exit Function
    Set piers = GroupPiers(wb, k, ty)
    If piers.Count = 0 Then RunGsdGroup = "STOPPED: group " & k & " has no pier in the pier table (" & N_GROUP & "): nothing was read.": Exit Function
    If ty <> TYPE_PILED Then RunGsdGroup = "STOPPED: the foundation type of group " & k & " is " & ty & ", not " & TYPE_PILED & ": it has no piles, nothing was read.": Exit Function
    Set ds = GroupDataSheet(wb, k)
    Set blk = NeedRange(ds, "M_TESIR_BLOK", 9, 1)
    Set pst = NeedRange(ds, "M_TESIR_AYAK_DAMGA", 3, 1)
    If piers.Count > pst.Rows.Count Then Err.Raise vbObjectError + 33, , "Group " & k & " has " & piers.Count & " piers, M_TESIR_AYAK_DAMGA of " & ds.Name & " holds " & pst.Rows.Count & "."
    If Not McGetKey(wb, Not mScripted, MSG_TITLE) Then RunGsdGroup = "STOPPED: no MAPI key: nothing was read.": Exit Function
    Logp "Civil NX: model"
    If Not Api("GET", "db/PJCF", "", pj) Then
        If Left$(pj, 10) = "HTTP error" Or pj = "" Then RunGsdGroup = "STOPPED: Civil NX does not answer (is it open, is the MAPI connected?). " & Left$(pj, 200): Exit Function
        pj = ""
    End If
    tag = ModelTag(pj)
    Logp "Civil NX: combinations"
    Set lc = TableGet("LCOM-GEN")
    If lc Is Nothing Then Err.Raise vbObjectError + 4, , "The open model (" & tag & ") has no load combinations (db/LCOM-GEN)."
    Set combosOf = CreateObject("Scripting.Dictionary")
    Set allC = New Collection
    Set seenC = CreateObject("Scripting.Dictionary")
    Set brG = BrDepPiers(pst, 3)                            ' seismic rows from a bridge read: kept (owner 2026-12-03)
    For Each p In piers
        Set cs = EnvMembersPier(lc, CStr(p))
        If brG.Exists(UCase$(CStr(p))) Then Set cs = BrStaticOnly(cs, CStr(p), brNote)
        combosOf.Add UCase$(CStr(p)), cs
        If cs.Count > 0 Then
            pS = 0: pD = 0
            For Each c In cs
                If c(2) Then pD = pD + 1 Else pS = pS + 1
                If Not seenC.Exists(c(0) & "|" & c(1)) Then
                    seenC(c(0) & "|" & c(1)) = True
                    allC.Add c
                End If
            Next c
            nS = nS + pS: nD = nD + pD
            readL = readL & IIf(readL = "", "", ", ") & p & " (static " & pS & ", seismic " & pD & ")"
        Else
            missL = missL & IIf(missL = "", "", ", ") & p
        End If
    Next p
    If allC.Count = 0 Then Err.Raise vbObjectError + 5, , "The open model (" & tag & ") has none of the envelopes " & EnvPattern() & " of the piers of group " & k & " (" & JoinColl(piers) & "): open the foundation model of this group." & IIf(brNote = "", "", " " & Replace(brNote, vbCrLf, " "))
    mLog = mLog & brNote
    other = OtherPiers(ModelEnvs(lc), piers)
    If UiStopped() Then RunGsdGroup = "STOPPED: by the user.": Exit Function
    If pileMode < MODE_GROUP Or pileMode > MODE_ONLY Then pileMode = MODE_GROUP
    If pileMode <> MODE_GROUP And Not mScripted Then
        Logp "Civil NX: selected elements"
        Set r = SheetRangeOpt(ds, "M_TESIR_SECIM")
        If Not r Is Nothing Then def = CellTxt(r.Cells(1, 1).Value)
        ans = AskPiles(def, pileMode, True)
        If VarType(ans) = vbBoolean Then RunGsdGroup = "STOPPED: nothing was read.": Exit Function
        pileList = CStr(ans)
    End If
    Logp "Civil NX: elements"
    Set els = GsdElems(src, pileMode, pileList)
    For Each h In els
        keys = keys & IIf(keys = "", "", ",") & h(0)
    Next h
    nNew = els.Count * (nS + nD)
    nKept = GsdKeptCount(blk, piers, combosOf)
    If nNew + nKept > blk.Rows.Count Then Err.Raise vbObjectError + 13, , els.Count & " elements x " & nS + nD & " combinations of the piers = " & nNew & " rows + " & nKept & " kept rows, M_TESIR_BLOK holds " & blk.Rows.Count & ": choose fewer elements (nothing was read)."
    s = "Model: " & tag & vbCrLf & "Group " & k & " (" & GroupName(wb, k) & "), data sheet " & ds.Name & vbCrLf & _
        "Piers in this model: " & readL & vbCrLf & IIf(missL = "", "", "Not in this model (their rows are kept): " & missL & vbCrLf) & brNote & _
        IIf(other = "", "", "Envelopes of piers outside group " & k & " (not read): " & other & vbCrLf) & _
        "Elements: " & els.Count & " (" & src & ")" & vbCrLf & "Rows: " & nNew & " new (at least; a combination read as max / min gives two) + " & nKept & " kept of " & blk.Rows.Count
    If planOnly Then
        s = "PLAN. " & s & vbCrLf
        For Each p In piers
            For Each c In combosOf(UCase$(CStr(p)))
                s = s & "  " & p & ": " & c(1) & " (" & c(0) & ")" & vbCrLf
            Next c
        Next p
        For Each h In els: s = s & "  " & h(0) & " " & h(4) & "-end x " & Format$(h(2), "0.00") & " y " & Format$(h(3), "0.00") & vbCrLf: Next h
        RunGsdGroup = s
        Exit Function
    End If
    If Not mScripted Then
        s = s & vbCrLf & vbCrLf & "The rows of these piers from this model replace their rows in the GSD load block of " & ds.Name & "; cells of the block become values. Continue?"
        If UiMsg(s, vbOKCancel + vbQuestion, MSG_TITLE) <> vbOK Then RunGsdGroup = "STOPPED: nothing was read.": Exit Function
    End If
    Set res = CreateObject("Scripting.Dictionary")
    Set two = GsdForces(keys, allC, res)
    If UiStopped() Then RunGsdGroup = "STOPPED: by the user (nothing was written).": Exit Function
    Logp "Workbook: " & ds.Name
    s = GsdWriteGroup(ds, piers, els, combosOf, two, res, tag, src)
    RunGsdGroup = "Done. Model: " & tag & vbCrLf & "Group " & k & " (" & ds.Name & ")." & vbCrLf & s & mLog
    Exit Function
Fail:
    Application.ScreenUpdating = True
    RunGsdGroup = "STOPPED: " & Err.Description & IIf(Len(mLog) > 0, vbCrLf & mLog, "")
End Function

' the cases the envelopes of one pier are made of: items as EnvMembers gives them
Private Function EnvMembersPier(lc As Object, ByVal pier As String) As Collection
    Dim env As Variant, k As Variant, it As Variant, seen As Object, v As Variant, nm As String
    Set EnvMembersPier = New Collection
    Set seen = CreateObject("Scripting.Dictionary")
    For Each env In Split(ENV_LIST, "|")
        nm = EnvName(CStr(env), pier)
        For Each k In lc.keys
            If StrComp(CStr(lc(k)("NAME")), nm, vbTextCompare) = 0 Then
                v = lc(k)("vCOMB")
                If IsArray(v) Then
                    For Each it In v
                        If Not seen.Exists(it("ANAL") & "|" & it("LCNAME")) Then
                            seen(it("ANAL") & "|" & it("LCNAME")) = True
                            EnvMembersPier.Add Array(CStr(it("ANAL")), CStr(it("LCNAME")), (env = "ENV_DEP"))
                        End If
                    Next it
                End If
            End If
        Next k
    Next env
End Function

' the rows of the block by pier: oldS / oldD (pier in capitals -> Collection of 7-value rows, static / seismic), drop
' (name -> rows) for the rows of no pier of the group; returns the rows used
Private Function GsdOldRows(blk As Range, piers As Collection, oldS As Object, oldD As Object, drop As Object) As Long
    Dim used As Long, v As Variant, i As Long, nm As String, pk As String, rw As Variant, cand As String
    used = BlockUsed(blk)
    If used > 0 Then
        v = blk.Resize(used).Value
        For i = 1 To used
            nm = CellTxt(v(i, 3))
            If Len(nm) > 0 Then
                rw = Array(v(i, 3), v(i, 4), v(i, 5), v(i, 6), v(i, 7), v(i, 8), v(i, 9))
                pk = UCase$(PierOfRow(nm, piers))
                If Len(pk) = 0 Then
                    cand = RowPierGuess(nm)
                    drop(cand) = drop(cand) + 1
                ElseIf IsSeismicRow(nm) Then
                    If Not oldD.Exists(pk) Then oldD.Add pk, New Collection
                    oldD(pk).Add rw
                Else
                    If Not oldS.Exists(pk) Then oldS.Add pk, New Collection
                    oldS(pk).Add rw
                End If
            End If
        Next i
    End If
    GsdOldRows = used
End Function

' rows the group write keeps: the model kind not read of the piers in the model, every row of the piers not in it
Private Function GsdKeptCount(blk As Range, piers As Collection, combosOf As Object) As Long
    Dim oldS As Object, oldD As Object, drop As Object, p As Variant, pk As String, hs As Boolean, hd As Boolean
    Set oldS = CreateObject("Scripting.Dictionary")
    Set oldD = CreateObject("Scripting.Dictionary")
    Set drop = CreateObject("Scripting.Dictionary")
    GsdOldRows blk, piers, oldS, oldD, drop
    For Each p In piers
        pk = UCase$(CStr(p))
        PierKinds combosOf, pk, hs, hd
        If Not hs And oldS.Exists(pk) Then GsdKeptCount = GsdKeptCount + oldS(pk).Count
        If Not hd And oldD.Exists(pk) Then GsdKeptCount = GsdKeptCount + oldD(pk).Count
    Next p
End Function

Private Sub PierKinds(combosOf As Object, ByVal pk As String, ByRef hs As Boolean, ByRef hd As Boolean)
    Dim c As Variant
    hs = False: hd = False
    If Not combosOf.Exists(pk) Then Exit Sub
    For Each c In combosOf(pk)
        If c(2) Then hd = True Else hs = True
    Next c
End Sub

' group mode: the GSD rows of every pier of the group; combosOf(pier in capitals) = its combinations read now (empty =
' not in the model: its rows are kept). Order: pier-table order, static then seismic. elsOf (bridge model only): the
' elements of each pier (capitals) instead of els for all
Private Function GsdWriteGroup(ds As Worksheet, piers As Collection, els As Collection, combosOf As Object, two As Object, res As Object, ByVal tag As String, ByVal src As String, Optional elsOf As Object = Nothing) As String
    Dim blk As Range, pst As Range, used As Long, i As Long, j As Long, p As Variant, pk As String, rw As Variant, lst As Collection
    Dim oldS As Object, oldD As Object, drop As Object, oldSt As Object, c As Variant, h As Variant, sfx As Variant, sfxs As Variant
    Dim key As String, f As Variant, n As Long, out() As Variant, stOut() As Variant, stamp As String, hs As Boolean, hd As Boolean
    Dim kd As Long, isD As Boolean, old As Object, nNewP As Long, nKeptP As Long, nKept As Long, nS As Long, nD As Long, note As String
    Dim dropL As String, readS As String, readD As String, v As Variant, x As Variant, pe As Collection
    Set blk = NeedRange(ds, "M_TESIR_BLOK", 9, 1)
    Set pst = NeedRange(ds, "M_TESIR_AYAK_DAMGA", 3, 1)
    If piers.Count > pst.Rows.Count Then Err.Raise vbObjectError + 33, , "The group has " & piers.Count & " piers, M_TESIR_AYAK_DAMGA of " & ds.Name & " holds " & pst.Rows.Count & "."
    Set oldS = CreateObject("Scripting.Dictionary")
    Set oldD = CreateObject("Scripting.Dictionary")
    Set drop = CreateObject("Scripting.Dictionary")
    used = GsdOldRows(blk, piers, oldS, oldD, drop)
    Set oldSt = CreateObject("Scripting.Dictionary")
    v = pst.Value
    For i = 1 To UBound(v, 1)
        pk = UCase$(CellTxt(v(i, 1)))
        If Len(pk) > 0 And Not oldSt.Exists(pk) Then oldSt(pk) = Array(CellTxt(v(i, 2)), CellTxt(v(i, 3)))
    Next i
    stamp = tag & " | " & Format$(Now, "yyyy-mm-dd hh:nn") & " | " & src
    ReDim stOut(1 To pst.Rows.Count, 1 To 3)
    Set lst = New Collection
    For Each p In piers
        pk = UCase$(CStr(p))
        j = j + 1
        PierKinds combosOf, pk, hs, hd
        stOut(j, 1) = CStr(p)
        If oldSt.Exists(pk) Then stOut(j, 2) = oldSt(pk)(0): stOut(j, 3) = oldSt(pk)(1)
        If hs Then stOut(j, 2) = stamp: readS = readS & IIf(readS = "", "", ", ") & p
        If hd Then stOut(j, 3) = stamp: readD = readD & IIf(readD = "", "", ", ") & p
        nNewP = 0: nKeptP = 0
        Set pe = els
        If Not elsOf Is Nothing Then
            If elsOf.Exists(pk) Then Set pe = elsOf(pk) Else Set pe = New Collection
        End If
        For kd = 0 To 1
            isD = (kd = 1)
            If (isD And hd) Or (Not isD And hs) Then
                For Each c In combosOf(pk)
                    If CBool(c(2)) = isD Then
                        If two.Exists(CStr(c(1))) Then sfxs = Array("(max)", "(min)") Else sfxs = Array("")
                        For Each h In pe
                            For Each sfx In sfxs
                                key = h(0) & "|" & h(4) & "|" & c(1) & "|" & sfx
                                If Not res.Exists(key) Then Err.Raise vbObjectError + 12, , "No force for " & c(1) & sfx & " at the " & h(4) & " end of element " & h(0) & "."
                                f = res(key)
                                lst.Add Array(GsdRowName(c(1) & sfx, CStr(p), h(0), h(4)), Round(f(0), 2), Round(f(1), 2), Round(f(2), 2), Round(f(3), 2), Round(f(4), 2), Round(f(5), 2))
                                nNewP = nNewP + 1
                                If isD Then nD = nD + 1 Else nS = nS + 1
                            Next sfx
                        Next h
                    End If
                Next c
            Else
                If isD Then Set old = oldD Else Set old = oldS
                If old.Exists(pk) Then
                    For Each rw In old(pk)
                        lst.Add rw
                        nKeptP = nKeptP + 1
                        If isD Then nD = nD + 1 Else nS = nS + 1
                    Next rw
                End If
            End If
        Next kd
        nKept = nKept + nKeptP
        If hs Or hd Then
            note = note & p & ": " & nNewP & " rows read (" & IIf(hs, "static", "") & IIf(hs And hd, " + ", "") & IIf(hd, "seismic", "") & ")" & IIf(nKeptP > 0, ", " & nKeptP & " kept of the other model", "") & "." & vbCrLf
        Else
            note = note & p & ": not in this model, " & nKeptP & " rows kept." & vbCrLf
        End If
    Next p
    For Each x In drop.keys
        dropL = dropL & IIf(dropL = "", "", ", ") & IIf(CStr(x) = "", "without a pier", CStr(x)) & " (" & drop(x) & ")"
    Next x
    n = lst.Count
    If n > blk.Rows.Count Then Err.Raise vbObjectError + 13, , n & " rows, M_TESIR_BLOK holds " & blk.Rows.Count & ": choose fewer elements (nothing was written)."
    If n = 0 Then Err.Raise vbObjectError + 13, , "No rows for the GSD block: nothing was written."
    ReDim out(1 To n, 1 To 9)
    i = 0
    For Each rw In lst
        i = i + 1: out(i, 1) = i: out(i, 2) = i
        For j = 0 To 6: out(i, 3 + j) = rw(j): Next j
    Next rw
    Application.ScreenUpdating = False
    blk.Resize(n).Value = out
    If used > n Then blk.Rows(n + 1).Resize(used - n).ClearContents
    pst.Value = stOut
    GsdStamp McAnchor(ds, "M_TESIR_STATIK", "DG2", True), "Statik model", IIf(readS = "", "", stamp & " | ayak: " & readS)
    GsdStamp McAnchor(ds, "M_TESIR_DEPREM", "DG3", True), "Deprem modeli", IIf(readD = "", "", stamp & " | ayak: " & readD)
    GsdStamp McAnchor(ds, "M_TESIR_SECIM", "DG4", True), "Elemanlar", src
    Application.Calculate
    Application.ScreenUpdating = True
    GsdWriteGroup = ds.Name & ": " & n & " rows (static " & nS & ", seismic " & nD & "), " & nKept & " of them kept." & vbCrLf & note & _
        IIf(dropL = "", "", "Dropped (not a pier of the group): " & dropL & "." & vbCrLf) & _
        "Copy No..T (second to ninth column of the block) to GSD, run it and read the export with GSD sonuclari; until then the ratios are those of the old run." & vbCrLf
End Function

' GSD row name in group mode: <combination>_<pier>_<element>_<I|J>, without the pier when the combination holds it
Private Function GsdRowName(ByVal comb As String, ByVal pier As String, ByVal elem As Variant, ByVal ends As String) As String
    If HasToken(comb, pier) Then
        GsdRowName = comb & "_" & elem & "_" & ends
    Else
        GsdRowName = comb & "_" & pier & "_" & elem & "_" & ends
    End If
End Function

' the pier of a block row name '<comb>_<pier>_<elem>_<I|J>', or of '<comb>_<elem>_<I|J>' whose combination holds the pier
' as a whole word; "" when it is none of piers
Private Function PierOfRow(ByVal nm As String, piers As Collection) As String
    Dim p As Long, q As Long, rest As String, x As Variant
    p = InStrRev(nm, "_")
    If p < 3 Then Exit Function
    q = InStrRev(nm, "_", p - 1)
    If q < 2 Then Exit Function
    rest = Left$(nm, q - 1)
    For Each x In piers
        If Len(rest) > Len(x) + 1 Then
            If StrComp(Right$(rest, Len(x) + 1), "_" & x, vbTextCompare) = 0 Then PierOfRow = CStr(x): Exit Function
        End If
    Next x
    For Each x In piers
        If HasToken(rest, CStr(x)) Then PierOfRow = CStr(x): Exit Function
    Next x
End Function

' the word before '_<elem>_<I|J>' of a row name of no pier of the group (for the log), "" when there is none
Private Function RowPierGuess(ByVal nm As String) As String
    Dim p As Long, q As Long, rest As String
    p = InStrRev(nm, "_")
    If p < 3 Then Exit Function
    q = InStrRev(nm, "_", p - 1)
    If q < 2 Then Exit Function
    rest = Left$(nm, q - 1)
    p = InStrRev(rest, "_")
    If p > 0 Then RowPierGuess = UCase$(Mid$(rest, p + 1))
End Function

' True when tok stands in s as a whole word (no letter or digit right before or after it), case ignored
Private Function HasToken(ByVal s As String, ByVal tok As String) As Boolean
    Dim p As Long, a As String, b As String
    If Len(tok) = 0 Then Exit Function
    p = InStr(1, s, tok, vbTextCompare)
    Do While p > 0
        a = "": b = ""
        If p > 1 Then a = Mid$(s, p - 1, 1)
        If p + Len(tok) <= Len(s) Then b = Mid$(s, p + Len(tok), 1)
        If Not IsAlnum(a) And Not IsAlnum(b) Then HasToken = True: Exit Function
        p = InStr(p + 1, s, tok, vbTextCompare)
    Loop
End Function

Private Function IsAlnum(ByVal ch As String) As Boolean
    If Len(ch) = 0 Then Exit Function
    IsAlnum = (ch Like "[A-Za-z0-9]")
End Function

' ---- BRIDGE MODEL SOURCE (group mode only; owner 2026-12-03, bridge-py-gate-plan.md section 15, S8 / Q8) ---------------
' The open model is the whole-bridge model of MIDAS_KOPRU with the pile foundation gate: its seismic envelope BR_ENV gives
' the Deprem columns of the piers of the chosen groups; Servis / Dayanim stay from the group model (MIDAS_TEMEL). Entered
' only from RunReadGroup / RunGsdGroup when BrProbe says so; every other model runs the code above as before.

' True when the open model is a bridge model of MIDAS_KOPRU (msg = a stop text when it cannot be read here); False for
' any other model, no key or no answer: the caller then goes on exactly as before (it reads db/PJCF again)
Private Function BrProbe(wb As Workbook, ByRef pj As String, ByRef msg As String) As Boolean
    Dim cm As String, gr As Object, k As Variant, found As Boolean
    msg = ""
    On Error GoTo Quit
    If Not McGetKey(wb, False, MSG_TITLE) Then Exit Function
    If Not Api("GET", "db/PJCF", "", pj) Then Exit Function
    cm = PjComment(pj)
    If InStr(1, cm, BR_ID, vbBinaryCompare) = 0 Then Exit Function
    BrProbe = True
    If InStr(1, cm, BR_TAG, vbBinaryCompare) = 0 Then
        msg = "STOPPED: the open model (" & ModelTag(pj) & ") is a bridge model of MIDAS_KOPRU without piles (Temel = Sabit): it has no pile forces. Open the seismic bridge model built with Temel = Kazik grubu, or the foundation model of the group (MIDAS_TEMEL). Nothing was read."
        Exit Function
    End If
    Set gr = TableGet("GRUP")
    If Not gr Is Nothing Then
        For Each k In gr.keys
            If StrComp(CStr(gr(k)("NAME")), BR_GROUP, vbTextCompare) = 0 Then found = True: Exit For
        Next k
    End If
    If Not found Then msg = "STOPPED: the open bridge model (" & ModelTag(pj) & ") has no structure group " & BR_GROUP & " (the piles of MIDAS_KOPRU 2026-12-01a or later): build it again. Nothing was read."
    Exit Function
Quit:
    If BrProbe Then msg = "STOPPED: " & Err.Description
End Function

' COMMENT of the project data, "" when there is none
Private Function PjComment(ByVal pj As String) As String
    Dim root As Object, k As Variant
    On Error GoTo Quit
    Set root = ParseJson(pj)
    If root Is Nothing Then Exit Function
    If Not root.Exists("PJCF") Then Exit Function
    For Each k In root("PJCF").keys
        If root("PJCF")(k).Exists("COMMENT") Then PjComment = CStr(root("PJCF")(k)("COMMENT"))
        Exit For
    Next k
Quit:
End Function

' stops unless the bridge model has BR_ENV; a static bridge model (ENV_SER / ENV_STR, no BR_ENV) is refused (owner Q8)
Private Sub BrEnvCheck(lc As Object, ByVal tag As String)
    Dim envs As Object
    If lc Is Nothing Then Err.Raise vbObjectError + 4, , "The open model (" & tag & ") has no load combinations (db/LCOM-GEN)."
    Set envs = ModelEnvs(lc)
    If envs.Exists(BR_ENV) Then Exit Sub
    If envs.Exists("ENV_SER") Or envs.Exists("ENV_STR") Then Err.Raise vbObjectError + 41, , "The open model (" & tag & ") is the STATIC bridge model (no " & BR_ENV & "): Servis / Dayanim of the piles come from the foundation model of each group (MIDAS_TEMEL), not from the bridge model. Open the seismic bridge model (MIDAS_KOPRU Sismik with Temel = Kazik grubu) for the Deprem columns. Nothing was read."
    Err.Raise vbObjectError + 41, , "The open bridge model (" & tag & ") has no envelope " & BR_ENV & ": open the seismic bridge model built with Temel = Kazik grubu. Nothing was read."
End Sub

' whole number > 0 of a cell or text, else 0
Private Function BrWhole(ByVal v As Variant) As Long
    If IsError(v) Then Exit Function
    If IsEmpty(v) Or Not IsNumeric(v) Then Exit Function
    If CDbl(v) = Int(CDbl(v)) And CDbl(v) >= 1 And CDbl(v) <= 100000 Then BrWhole = CLng(v)
End Function

' the cell of the group-row input nm on row gRow of T_GRUP_TABLO (as MIDAS_TEMEL GrpCell reads it)
Private Function BrGrpCell(wb As Workbook, gt As Range, ByVal gRow As Long, ByVal nm As String) As Range
    Dim r As Range, ix As Long
    Set r = NmRange(wb, nm)
    If r.Worksheet.Name <> gt.Worksheet.Name Then Err.Raise vbObjectError + 42, , "Name " & nm & " is not on the sheet of " & N_GTAB & " (" & gt.Worksheet.Name & ")."
    ix = gt.Row + gRow - 1 - r.Row + 1
    If ix < 1 Or ix > r.Rows.Count Then Err.Raise vbObjectError + 42, , "Name " & nm & " does not cover row " & gRow & " of " & N_GTAB & "."
    Set BrGrpCell = r.Cells(ix, 1)
End Function

' pile grid of foundation group k: Array(nPx, nPy, sPx, sPy) from its row in T_GRUP_TABLO (MATCH in column 1)
Private Function BrGrid(wb As Workbook, ByVal k As Long) As Variant
    Dim gt As Range, gRow As Long, i As Long, a As Double, b As Double, sx As Double, sy As Double, w As String
    Set gt = NmRange(wb, N_GTAB)
    For i = 1 To gt.Rows.Count
        If BrWhole(gt.Cells(i, 1).Value) = k Then gRow = i: Exit For
    Next i
    If gRow = 0 Then Err.Raise vbObjectError + 42, , "Foundation group " & k & " is not in " & N_GTAB & " (column 1)."
    w = " (group " & k & ")"
    a = Num(BrGrpCell(wb, gt, gRow, N_NPX).Value, N_NPX & w)
    b = Num(BrGrpCell(wb, gt, gRow, N_NPY).Value, N_NPY & w)
    If a < 1 Or b < 1 Or a <> Int(a) Or b <> Int(b) Then Err.Raise vbObjectError + 42, , N_NPX & " / " & N_NPY & w & " must be whole numbers >= 1."
    If a > 1 Then sx = Num(BrGrpCell(wb, gt, gRow, N_SPX).Value, N_SPX & w)
    If b > 1 Then sy = Num(BrGrpCell(wb, gt, gRow, N_SPY).Value, N_SPY & w)
    If (a > 1 And sx <= 0) Or (b > 1 And sy <= 0) Then Err.Raise vbObjectError + 42, , N_SPX & " / " & N_SPY & w & " must be > 0."
    BrGrid = Array(CLng(a), CLng(b), sx, sy)
End Function

' the piers with piles in the bridge model, in its order (MIDAS_KOPRU builds P1, P2 ... in turn): the KAZIKLI piers of
' the pier table named P<number>, each Array(pier, group, nPx, nPy, sPx, sPy) with the grid of its foundation group
Private Function BrPiers(wb As Workbook) As Collection
    Dim t As Variant, g As Variant, i As Long, nm As String, k As Long, a() As Long, n As Long, d As Object, cnt As Object
    Dim noGrp As String, x As Long, j As Long, q As Variant
    t = NmRange(wb, N_PIERS).Value
    g = NmRange(wb, N_GROUP).Value
    Set d = CreateObject("Scripting.Dictionary")
    Set cnt = CreateObject("Scripting.Dictionary")
    Set BrPiers = New Collection
    If UBound(t, 2) < COL_TYPE Then Exit Function
    ReDim a(1 To UBound(t, 1))
    For i = 1 To UBound(t, 1)
        nm = CellTxt(t(i, 1))
        If Len(nm) > 1 Then
            If UCase$(Left$(nm, 1)) = "P" And AllDigits(Mid$(nm, 2)) Then
                If NormType(t(i, COL_TYPE)) = TYPE_PILED Then
                    k = 0
                    If i <= UBound(g, 1) Then k = BrWhole(g(i, 1))
                    If k = 0 Then
                        noGrp = noGrp & IIf(noGrp = "", "", ", ") & nm
                    Else
                        x = CLng(Mid$(nm, 2))
                        If d.Exists(CStr(x)) Then Err.Raise vbObjectError + 42, , "Pier " & nm & " is twice in the pier table (" & N_PIERS & ")."
                        If Not cnt.Exists(CStr(k)) Then cnt(CStr(k)) = BrGrid(wb, k)
                        q = cnt(CStr(k))
                        d(CStr(x)) = Array(nm, k, q(0), q(1), q(2), q(3))
                        n = n + 1: a(n) = x
                    End If
                End If
            End If
        End If
    Next i
    If Len(noGrp) > 0 Then Err.Raise vbObjectError + 42, , "KAZIKLI pier(s) without a foundation group (" & N_GROUP & "): " & noGrp & ". The bridge model gives every KAZIKLI pier the piles of its group, so its piles cannot be matched: give them their group again (as when the bridge model was built) or build the bridge model again."
    If n = 0 Then Exit Function
    ReDim Preserve a(1 To n)
    SortLongs a
    For j = 1 To n
        BrPiers.Add d(CStr(a(j)))
    Next j
End Function

' the element ANGLE (beta, deg) of a pile element
Private Function BrAngle(ev As Object, ByVal e As Variant) As Double
    Dim rec As Object
    Set rec = ev(CStr(e))
    If rec.Exists("ANGLE") Then BrAngle = NumOr0(rec("ANGLE"))
End Function

' ranks of values within BR_TOL of each other (one row of piles): rk(i) = 1, 2 ... from the smallest; dv = the first
' value of each row; returns the number of rows
Private Function BrRanks(vals() As Double, rk() As Long, dv() As Double) As Long
    Dim n As Long, ix() As Long, i As Long, j As Long, x As Long, r As Long
    n = UBound(vals)
    ReDim ix(1 To n): ReDim rk(1 To n): ReDim dv(1 To n)
    For i = 1 To n: ix(i) = i: Next i
    For i = 2 To n
        x = ix(i): j = i - 1
        Do While j >= 1
            If vals(ix(j)) <= vals(x) Then Exit Do
            ix(j + 1) = ix(j): j = j - 1
        Loop
        ix(j + 1) = x
    Next i
    r = 1: dv(1) = vals(ix(1)): rk(ix(1)) = 1
    For i = 2 To n
        If vals(ix(i)) - vals(ix(i - 1)) > BR_TOL Then r = r + 1: dv(r) = vals(ix(i))
        rk(ix(i)) = r
    Next i
    ReDim Preserve dv(1 To r)
    BrRanks = r
End Function

' rows of a pile block in one direction: count as the group, spacing as the group (BR_TOL; one row: no spacing)
Private Sub BrRows(ByVal w As String, ByVal what As String, ByVal n As Long, ByVal nWant As Long, dv() As Double, ByVal s As Double)
    Dim i As Long
    If n <> nWant Then Err.Raise vbObjectError + 43, , w & ": " & n & " pile rows " & what & ", its foundation group has " & nWant & "."
    For i = 2 To n
        If Abs(dv(i) - dv(i - 1) - s) > BR_TOL Then Err.Raise vbObjectError + 43, , w & ": pile rows " & what & " " & Format$(dv(i) - dv(i - 1), "0.000") & " m apart, its foundation group has " & Format$(s, "0.000") & " m."
    Next i
End Sub

' marks every element of the pile from its head (I end up) down: elemPier(elem) = pier
Private Sub BrMark(elemPier As Object, byI As Object, ev As Object, ByVal head As Long, ByVal pk As String)
    Dim cur As Long, nodes As Variant, nx As String, steps As Long
    cur = head
    Do
        elemPier(CStr(cur)) = pk
        nodes = ev(CStr(cur))("NODE")
        nx = CStr(CLng(NumOr0(nodes(2))))
        If Not byI.Exists(nx) Then Exit Do
        cur = byI(nx)
        steps = steps + 1
        If steps > byI.Count Then Err.Raise vbObjectError + 43, , "The pile elements from " & head & " form a loop."
    Loop
End Sub

' the piles of the bridge model matched to the piers of the pier table (S8 facts, MIDAS_KOPRU 2026-12-01a): the heads of
' BR_GROUP by element come in one block per pier of BrPiers, nPx x nPy heads each, pile p = nPy x j + k (j along the
' bridge = Kolon - 1, k along the cap = Sira - 1, as MIDAS_TEMEL numbers them), No = p + 1. Checks (a failed one stops,
' naming the pier): head count = sum of the grids; per block one pile ANGLE, phi = -ANGLE, about the block centre
' u = dX cos phi + dY sin phi (Kolon) and v = -dX sin phi + dY cos phi (Sira) form nPx rows at sPx and nPy rows at sPy,
' the pile order above, and a centre other than the block before. Returns pier (capitals) -> Array(pier, group, nPx,
' nPy, sPx, sPy, heads by No as Array(elem, node, x, y, end, Sira, Kolon), summary line, pile lines); elemPier(elem) =
' pier (capitals) for every element of every pile
Private Function BrMap(wb As Workbook, gr As Object, ev As Object, nd As Object, elemPier As Object) As Object
    Dim k As Variant, el As Variant, e As Variant, els As Object, byI As Object, nodes As Variant, heads As Collection, hv() As Variant
    Dim ps As Collection, pr As Variant, nExp As Long, txt As String, t As Long, pos As Long, m As Long, w As String, h As Variant
    Dim ang0 As Double, ang As Double, phi As Double, cx As Double, cy As Double, px As Double, py As Double
    Dim uu() As Double, vv() As Double, ru() As Long, rv() As Long, du() As Double, dv() As Double, nu As Long, nv As Long
    Dim out As Object, hc As Collection, sumL As String, pileL As String, no As Long
    For Each k In gr.keys
        If StrComp(CStr(gr(k)("NAME")), BR_GROUP, vbTextCompare) = 0 Then
            If gr(k).Exists("E_LIST") Then el = gr(k)("E_LIST")
            Exit For
        End If
    Next k
    If Not IsArray(el) Then Err.Raise vbObjectError + 43, , "Structure group " & BR_GROUP & " of the bridge model has no elements."
    Set els = CreateObject("Scripting.Dictionary")
    Set byI = CreateObject("Scripting.Dictionary")
    For Each e In el
        els(CStr(CLng(e))) = True
        If ev.Exists(CStr(CLng(e))) Then
            nodes = ev(CStr(CLng(e)))("NODE")
            byI(CStr(CLng(NumOr0(nodes(1))))) = CLng(e)
        End If
    Next e
    Set heads = ChainHeads(els, ev, nd, BR_GROUP, False)
    Set ps = BrPiers(wb)
    For Each pr In ps
        nExp = nExp + pr(2) * pr(3)
        txt = txt & IIf(txt = "", "", ", ") & pr(0) & " " & pr(2) & " x " & pr(3)
    Next pr
    If heads.Count <> nExp Then Err.Raise vbObjectError + 43, , "The bridge model has " & heads.Count & " piles in " & BR_GROUP & ", the pier table and the foundation groups of this workbook give " & nExp & _
        IIf(txt = "", " (no KAZIKLI pier named P<number> with a group)", " (" & txt & ")") & ": the model was built from other inputs; build it again or correct the inputs before a read. Nothing was read."
    ReDim hv(1 To heads.Count)
    For Each h In heads
        t = t + 1: hv(t) = h
    Next h
    Set out = CreateObject("Scripting.Dictionary")
    For Each pr In ps
        m = pr(2) * pr(3)
        w = "Pier " & pr(0) & " (group " & pr(1) & ", piles " & pos + 1 & ".." & pos + m & " of " & BR_GROUP & " by element)"
        cx = 0: cy = 0
        For t = 1 To m
            h = hv(pos + t)
            If h(4) <> "I" Then Err.Raise vbObjectError + 43, , w & ": the head of the pile at element " & h(0) & " is its J end; MIDAS_KOPRU builds the piles head first (I end up)."
            ang = BrAngle(ev, h(0))
            If t = 1 Then
                ang0 = ang
            ElseIf Abs(ang - ang0) > BR_ANG_TOL Then
                Err.Raise vbObjectError + 43, , w & ": the piles have different element ANGLE (" & ang0 & " deg at element " & hv(pos + 1)(0) & ", " & ang & " deg at element " & h(0) & "): they are not the piles of one pier."
            End If
            cx = cx + h(2): cy = cy + h(3)
        Next t
        cx = cx / m: cy = cy / m
        If pos > 0 Then
            If Abs(cx - px) <= BR_TOL And Abs(cy - py) <= BR_TOL Then Err.Raise vbObjectError + 43, , w & ": its centre is the centre of the block before it: the blocks do not follow the piers."
        End If
        phi = -ang0 * BR_PI / 180#
        ReDim uu(1 To m): ReDim vv(1 To m)
        For t = 1 To m
            h = hv(pos + t)
            uu(t) = (h(2) - cx) * Cos(phi) + (h(3) - cy) * Sin(phi)
            vv(t) = -(h(2) - cx) * Sin(phi) + (h(3) - cy) * Cos(phi)
        Next t
        nu = BrRanks(uu, ru, du)
        nv = BrRanks(vv, rv, dv)
        BrRows w, "along the bridge (Kolon)", nu, CLng(pr(2)), du, CDbl(pr(4))
        BrRows w, "along the cap (Sira)", nv, CLng(pr(3)), dv, CDbl(pr(5))
        Set hc = New Collection
        pileL = ""
        For t = 1 To m
            h = hv(pos + t)
            no = pr(3) * (ru(t) - 1) + rv(t)
            If no <> t Then Err.Raise vbObjectError + 43, , w & ": pile " & t & " (element " & h(0) & ") is at Kolon " & ru(t) & " / Sira " & rv(t) & ", which is No " & no & " in the pile order of MIDAS_KOPRU and MIDAS_TEMEL (along the bridge outer, along the cap inner): the piles cannot be matched by No."
            hc.Add Array(h(0), h(1), h(2), h(3), h(4), rv(t), ru(t))
            BrMark elemPier, byI, ev, CLng(h(0)), UCase$(CStr(pr(0)))
            pileL = pileL & "    No " & t & ": element " & h(0) & ", node " & h(1) & ", x " & Format$(h(2), "0.00") & " y " & Format$(h(3), "0.00") & ", Sira " & rv(t) & ", Kolon " & ru(t) & vbCrLf
        Next t
        sumL = "  " & pr(0) & " (group " & pr(1) & "): " & m & " piles " & pr(2) & " x " & pr(3) & ", head elements " & hv(pos + 1)(0) & ".." & hv(pos + m)(0) & _
            ", ANGLE " & Format$(ang0, "0.000") & " deg, centre x " & Format$(cx, "0.00") & " y " & Format$(cy, "0.00") & ", checks passed" & vbCrLf
        out.Add UCase$(CStr(pr(0))), Array(pr(0), pr(1), pr(2), pr(3), pr(4), pr(5), hc, sumL, pileL)
        px = cx: py = cy
        pos = pos + m
    Next pr
    Set BrMap = out
End Function

' True when a stamp text comes from a bridge read: it holds BR_MARK, or midas-bridge-build (stamps written before the mark)
Private Function BrMarked(ByVal s As String) As Boolean
    BrMarked = (InStr(1, s, BR_MARK, vbBinaryCompare) > 0 Or InStr(1, s, BR_ID, vbBinaryCompare) > 0)
End Function

' piers (capitals -> name) whose stamp in column col of a stamp area (pier, ..) is marked by a bridge read: column 2 of
' M_KAZIK_AYAK_DAMGA (pile-head Deprem), column 3 of M_TESIR_AYAK_DAMGA (GSD seismic rows); first row of a pier, as read
Private Function BrDepPiers(pst As Range, ByVal col As Long) As Object
    Dim v As Variant, i As Long, pk As String, seen As Object, d As Object
    Set d = CreateObject("Scripting.Dictionary")
    Set seen = CreateObject("Scripting.Dictionary")
    v = pst.Value
    For i = 1 To UBound(v, 1)
        pk = UCase$(CellTxt(v(i, 1)))
        If Len(pk) > 0 And Not seen.Exists(pk) Then
            seen(pk) = True
            If BrMarked(CellTxt(v(i, col))) Then d(pk) = CellTxt(v(i, 1))
        End If
    Next i
    Set BrDepPiers = d
End Function

' takes ENV_DEP out of the envelopes read now of the marked piers (envOf as PierEnvs gives it); returns their names
Private Function BrStripDep(brP As Object, envOf As Object) As String
    Dim k As Variant, x As Variant, t As String
    For Each k In brP.keys
        If envOf.Exists(CStr(k)) Then
            t = ""
            For Each x In Split(envOf(CStr(k)), "|")
                If Len(CStr(x)) > 0 And CStr(x) <> BR_ENV Then t = t & IIf(t = "", "", "|") & x
            Next x
            envOf(CStr(k)) = t
            BrStripDep = BrStripDep & IIf(BrStripDep = "", "", ", ") & brP(k)
        End If
    Next k
End Function

' the read that gave a marked pier's Deprem: the ENV_DEP source of its stamp, else the text of its drop segment, else the
' stamp's first part
Private Function BrDepSource(ByVal prevSt As String) As String
    Dim k As String, p As Long, q As Long
    k = StampSource(prevSt, BR_ENV)
    If BrMarked(k) Then BrDepSource = k: Exit Function
    p = InStr(1, prevSt, BR_ENV & BR_DROP, vbBinaryCompare)
    If p > 0 Then
        k = Mid$(prevSt, p + Len(BR_ENV & BR_DROP))
        q = InStr(k, STAMP_SEP)
        If q > 0 Then k = Left$(k, q - 1)
        BrDepSource = k
        Exit Function
    End If
    BrDepSource = Trim$(Split(prevSt & STAMP_SEP, STAMP_SEP)(0))
End Function

' the static members of a pier's envelopes (GSD read of a group model for a pier with bridge seismic rows); note += why
Private Function BrStaticOnly(cs As Collection, ByVal pier As String, ByRef note As String) As Collection
    Dim c As Variant, n As Long
    Set BrStaticOnly = New Collection
    For Each c In cs
        If c(2) Then n = n + 1 Else BrStaticOnly.Add c
    Next c
    note = note & pier & ": seismic rows stay from the bridge model (" & n & " seismic combinations of this model not read), only static rows are read." & vbCrLf
End Function

' the heads (by No) of a pier of BrMap
Private Function BrHeadsOf(mp As Object, ByVal pk As String) As Collection
    Dim x As Variant
    x = mp(pk)
    Set BrHeadsOf = x(6)
End Function

' the groups of a bridge read. Scripted: the groups text ("1|3", commas too), else grp > 0, else every piled group.
' Window field Gruplar: 1 every piled group, 2 ticked (PANEL.UiTicks; an older PANEL: a typed list). Empty = cancelled.
Private Function BrGroups(wb As Workbook, ByVal grp As Long, ByVal groups As String) As Collection
    Dim nG As Long, k As Long, ty As String, ps As Collection, piled As Object, items() As String, nums() As Long, n As Long
    Dim def As String, ans As Variant, s As String, i As Long, cur As Long, ws As Object, wsh As Worksheet
    Set BrGroups = New Collection
    nG = NmRange(wb, N_GTAB).Rows.Count
    Set piled = CreateObject("Scripting.Dictionary")
    ReDim items(1 To nG): ReDim nums(1 To nG)
    For k = 1 To nG
        Set ps = GroupPiers(wb, k, ty)
        If ps.Count > 0 And ty = TYPE_PILED Then
            piled(CStr(k)) = True
            n = n + 1: nums(n) = k
            items(n) = k & "   " & GroupName(wb, k) & " (" & ps.Count & " ayak)"
        End If
    Next k
    If n = 0 Then Err.Raise vbObjectError + 30, , "No group of the pier table is piled (" & TYPE_PILED & "): nothing to read."
    If mScripted Then
        If Len(Trim$(groups)) > 0 Then
            Set BrGroups = BrGroupList(groups, piled)
        ElseIf grp > 0 Then
            If Not piled.Exists(CStr(grp)) Then Err.Raise vbObjectError + 30, , "Group " & grp & " is not a piled foundation group of " & N_GTAB & "."
            BrGroups.Add grp
        Else
            For i = 1 To n: BrGroups.Add nums(i): Next i
        End If
        Exit Function
    End If
    If UiIdx("grup", 1) <> 2 Then
        For i = 1 To n: BrGroups.Add nums(i): Next i
        Exit Function
    End If
    ' ticks: the active sheet's group when it is piled, else every group
    On Error Resume Next
    Set ws = wb.ActiveSheet
    On Error GoTo 0
    If Not ws Is Nothing Then
        If TypeOf ws Is Worksheet Then
            Set wsh = ws
            cur = SheetGroup(wsh)
        End If
    End If
    If Not piled.Exists(CStr(cur)) Then cur = 0
    ReDim Preserve items(1 To n)
    For i = 1 To n
        def = def & IIf(cur = 0 Or nums(i) = cur, "1", "0")
    Next i
    On Error Resume Next
    ans = Application.Run("'" & Replace(wb.Name, "'", "''") & "'!PANEL.UiTicks", U("K\u00F6pr\u00FC modelinden deprem kaz\u0131k y\u00FCkleri okunacak temel gruplar\u0131n\u0131 i\u015Faretleyin."), items, MSG_TITLE, def)
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        ans = UiInput(U("Okunacak temel grubu numaralar\u0131 (\u00F6rnek: 1|3 ya da 1,3):"), MSG_TITLE, "")
        If VarType(ans) = vbBoolean Then Exit Function
        Set BrGroups = BrGroupList(CStr(ans), piled)
        Exit Function
    End If
    On Error GoTo 0
    s = CStr(ans)
    For i = 1 To n
        If i <= Len(s) Then
            If Mid$(s, i, 1) = "1" Then BrGroups.Add nums(i)
        End If
    Next i
End Function

' "1|3" or "1,3" -> the groups, each a piled group (else the read stops)
Private Function BrGroupList(ByVal txt As String, piled As Object) As Collection
    Dim x As Variant, k As Long, seen As Object
    Set BrGroupList = New Collection
    Set seen = CreateObject("Scripting.Dictionary")
    For Each x In Split(Replace(txt, ",", "|"), "|")
        If Len(Trim$(CStr(x))) > 0 Then
            k = BrWhole(Trim$(CStr(x)))
            If Not piled.Exists(CStr(k)) Then Err.Raise vbObjectError + 30, , "Group '" & Trim$(CStr(x)) & "' is not a piled foundation group of " & N_GTAB & "."
            If Not seen.Exists(CStr(k)) Then seen(CStr(k)) = True: BrGroupList.Add k
        End If
    Next x
End Function

' the pile rows of a data sheet before a bridge read (as WriteUcGroup reads them): returns their count; rowsOf(pier in
' capitals) = Collection of their rows
Private Function BrOld(ds As Worksheet, tbl As Range, raw As Range, ay As Range, oldT As Variant, oldR As Variant, rowsOf As Object) As Long
    Dim n0 As Long, oldA As Variant, i As Long, pk As String
    oldT = Empty: oldR = Empty
    n0 = CLng(NumOr0(SheetRangeOpt(ds, "M_KAZIK_ADET").Cells(1, 1).Value))
    If n0 < 0 Then n0 = 0
    If n0 > MAX_PILES Then n0 = MAX_PILES
    Set rowsOf = CreateObject("Scripting.Dictionary")
    If n0 > 0 Then
        oldT = tbl.Resize(n0).Value
        oldR = raw.Resize(6 * n0).Value
        oldA = ay.Resize(n0 + 1).Value                       ' one row more: always a 2-D array
        For i = 1 To n0
            pk = UCase$(CellTxt(oldA(i, 1)))
            If Not rowsOf.Exists(pk) Then rowsOf.Add pk, New Collection
            rowsOf(pk).Add i
        Next i
    End If
    BrOld = n0
End Function

' the keep key of a bridge read (owner 2026-12-03: pier + pile No, not the element numbers, which differ between the
' bridge model and the group model): True when the pier's earlier rows are n rows numbered 1..n; noOf(No) = their row
Private Function BrSameNo(oldT As Variant, rowsOf As Object, ByVal pk As String, ByVal n As Long, noOf As Object) As Boolean
    Dim k As Variant, v As Variant, no As Double
    If Not rowsOf.Exists(pk) Then Exit Function
    If rowsOf(pk).Count <> n Then Exit Function
    For Each k In rowsOf(pk)
        v = oldT(k, 1)
        If IsError(v) Then Exit Function
        If IsEmpty(v) Or Not IsNumeric(v) Then Exit Function
        no = CDbl(v)
        If no <> Int(no) Or no < 1 Or no > n Then Exit Function
        If noOf.Exists(CStr(CLng(no))) Then Exit Function
        noOf(CStr(CLng(no))) = CLng(k)
    Next k
    BrSameNo = True
End Function

' what a bridge read does to the rows of a pier (plan and question text)
Private Function BrPierState(oldT As Variant, rowsOf As Object, ByVal pk As String, ByVal n As Long) As String
    If Not rowsOf.Exists(pk) Then
        BrPierState = "no rows yet -> written from the bridge model, Servis / Dayanim empty until the group model is read"
    ElseIf BrSameNo(oldT, rowsOf, pk, n, CreateObject("Scripting.Dictionary")) Then
        BrPierState = n & " rows No 1.." & n & " -> Deprem replaced by No, the rest kept"
    Else
        BrPierState = rowsOf(pk).Count & " rows, not No 1.." & n & " -> WRITTEN NEW from the bridge model, Servis / Dayanim EMPTIED"
    End If
End Function

' Kazik uc yukleri on a bridge model: ENV_DEP head forces of every pier of the chosen groups into their data sheets
Private Function BrRunRead(ByVal planOnly As Boolean, ByVal pileMode As Long, ByVal grp As Long, ByVal groups As String, ByVal pj As String) As String
    Dim wb As Workbook, tag As String, lc As Object, gr As Object, ev As Object, nd As Object, mp As Object, elemPier As Object
    Dim gs As Collection, g As Variant, k As Long, piers As Collection, ty As String, ds As Worksheet, tbl As Range, raw As Range, ay As Range, pst As Range
    Dim oldT As Variant, oldR As Variant, rowsOf As Object, p As Variant, pk As String, x As Variant, hc As Collection, h As Variant
    Dim s As String, t As String, keys As String, nRows As Long, nAll As Long, res As Object, preps As Collection, prep As Variant, stamp As String, src As String
    On Error GoTo Fail
    Set wb = ThisWorkbook
    tag = ModelTag(pj)
    Logp "Civil NX: combinations"
    Set lc = TableGet("LCOM-GEN")
    BrEnvCheck lc, tag
    Logp "Civil NX: piles of the bridge model (" & BR_GROUP & ", elements, nodes)"
    Set gr = TableGet("GRUP"): Set ev = TableGet("ELEM"): Set nd = TableGet("NODE")
    If gr Is Nothing Or ev Is Nothing Or nd Is Nothing Then Err.Raise vbObjectError + 7, , "Structure groups, elements or nodes could not be read."
    Set elemPier = CreateObject("Scripting.Dictionary")
    Set mp = BrMap(wb, gr, ev, nd, elemPier)
    If UiStopped() Then BrRunRead = "STOPPED: by the user.": Exit Function
    Set gs = BrGroups(wb, grp, groups)
    If gs.Count = 0 Then BrRunRead = "STOPPED: no group chosen, nothing was read.": Exit Function
    If pileMode <> MODE_GROUP Then mLog = mLog & "The field Kaziklar is not used with the bridge model: the piles are those of " & BR_GROUP & "." & vbCrLf
    src = "bridge model, structure group " & BR_GROUP & ", head = upper end"
    For Each x In mp.keys
        nAll = nAll + BrHeadsOf(mp, CStr(x)).Count
    Next x
    s = "Model: " & tag & " (bridge model: Deprem from " & BR_ENV & "; Servis / Dayanim stay from the group models)" & vbCrLf & _
        "Piles of the model: " & nAll & " in " & mp.Count & " piers, matched to the pier table and the foundation groups." & vbCrLf
    For Each g In gs
        k = CLng(g)
        Set piers = GroupPiers(wb, k, ty)
        Set ds = GroupDataSheet(wb, k)
        GroupUcRanges ds, tbl, raw, ay, pst
        If piers.Count > pst.Rows.Count Then Err.Raise vbObjectError + 33, , "Group " & k & " has " & piers.Count & " piers, M_KAZIK_AYAK_DAMGA of " & ds.Name & " holds " & pst.Rows.Count & "."
        BrOld ds, tbl, raw, ay, oldT, oldR, rowsOf
        nRows = 0: t = ""
        For Each p In piers
            pk = UCase$(CStr(p))
            If mp.Exists(pk) Then
                x = mp(pk)
                Set hc = x(6)
                nRows = nRows + hc.Count
                t = t & x(7) & "    rows now: " & BrPierState(oldT, rowsOf, pk, hc.Count) & vbCrLf
                If planOnly Then t = t & x(8)
                For Each h In hc
                    keys = keys & IIf(keys = "", "", ",") & h(0)
                Next h
            Else
                If rowsOf.Exists(pk) Then nRows = nRows + rowsOf(pk).Count
                t = t & "  " & p & ": not in the bridge model, its rows are kept." & vbCrLf
            End If
        Next p
        If nRows > MAX_PILES And Not planOnly Then Err.Raise vbObjectError + 33, , nRows & " pile rows, the pile table of " & ds.Name & " holds " & MAX_PILES & ": nothing was read."
        s = s & "Group " & k & " (" & GroupName(wb, k) & "), data sheet " & ds.Name & ", pile rows after the read: " & nRows & " of " & MAX_PILES & vbCrLf & t
    Next g
    If planOnly Then BrRunRead = "PLAN. " & s & mLog: Exit Function
    If Len(keys) = 0 Then Err.Raise vbObjectError + 44, , "No pier of the chosen groups has piles in the bridge model: nothing was read."
    If Not mScripted Then
        s = s & vbCrLf & "The Deprem columns of these piers are read from the bridge model; where the rows match by pier and No, the rest of the row stays. The report pages follow. Continue?"
        If UiMsg(s, vbOKCancel + vbQuestion, MSG_TITLE) <> vbOK Then BrRunRead = "STOPPED: nothing was read.": Exit Function
    End If
    Set res = CreateObject("Scripting.Dictionary")
    Logp "Civil NX: pile-head forces (max)"
    ReadTable keys, "max", res, BR_ENV
    Logp "Civil NX: pile-head forces (min)"
    ReadTable keys, "min", res, BR_ENV
    If UiStopped() Then BrRunRead = "STOPPED: by the user (nothing was written).": Exit Function
    ' every group is made ready before the first one is written
    stamp = tag & " | " & Format$(Now, "yyyy-mm-dd hh:nn")
    Set preps = New Collection
    For Each g In gs
        k = CLng(g)
        Set piers = GroupPiers(wb, k, ty)
        preps.Add BrUcPrep(GroupDataSheet(wb, k), piers, mp, res, stamp, src)
    Next g
    s = ""
    For Each prep In preps
        Logp "Workbook: " & prep(0).Name
        s = s & BrUcWrite(prep)
    Next prep
    Logp "Workbook: report pages (TEMEL_GRUP)"
    s = s & GroupRefresh(wb)
    BrRunRead = "Done. Model: " & tag & vbCrLf & s & mLog
    Exit Function
Fail:
    Application.ScreenUpdating = True
    Application.CutCopyMode = False
    BrRunRead = "STOPPED: " & Err.Description & IIf(Len(mLog) > 0, vbCrLf & mLog, "")
End Function

' one group's data sheet after a bridge read, made ready (nothing written): Array(sheet, rows, table, pier column, raw,
' stamp rows, M_KAZIK_DAMGA, summary). Rows by pier in pier-table order as WriteUcGroup writes them; a pier in the bridge
' model gets Deprem Min / Mak (columns 12 / 13) and its two ENV_DEP raw rows per pile; the rest of its rows is kept when
' BrSameNo, else written from the bridge model with Servis / Dayanim empty; a pier not in the model keeps its rows; rows of
' piers outside the group are dropped (named)
Private Function BrUcPrep(ds As Worksheet, piers As Collection, mp As Object, res As Object, ByVal stamp As String, ByVal src As String) As Variant
    Dim tbl As Range, raw As Range, ay As Range, pst As Range, oldT As Variant, oldR As Variant, rowsOf As Object, oldSt As Object, oldS As Variant
    Dim inG As Object, p As Variant, pk As String, i As Long, j As Long, r As Long, rr As Long, c As Long, e As Long, oi As Long, total As Long
    Dim out() As Variant, outA() As Variant, rw() As Variant, stOut() As Variant, x As Variant, hc As Collection, h As Variant, side As Variant, v As Variant
    Dim noOf As Object, same As Boolean, st As String, prevSt As String, srcs As Object, k As Variant, env As Variant, kept As String, never As String
    Dim note As String, readL As String, missL As String, drop As String, nRead As Long
    GroupUcRanges ds, tbl, raw, ay, pst
    If piers.Count > pst.Rows.Count Then Err.Raise vbObjectError + 33, , "The group has " & piers.Count & " piers, M_KAZIK_AYAK_DAMGA of " & ds.Name & " holds " & pst.Rows.Count & "."
    BrOld ds, tbl, raw, ay, oldT, oldR, rowsOf
    Set oldSt = CreateObject("Scripting.Dictionary")
    oldS = pst.Value
    For i = 1 To UBound(oldS, 1)
        pk = UCase$(CellTxt(oldS(i, 1)))
        If Len(pk) > 0 And Not oldSt.Exists(pk) Then oldSt(pk) = Array(CellTxt(oldS(i, 2)), CellTxt(oldS(i, 3)))
    Next i
    Set inG = CreateObject("Scripting.Dictionary")
    For Each p In piers
        pk = UCase$(CStr(p))
        inG(pk) = True
        If mp.Exists(pk) Then
            total = total + BrHeadsOf(mp, pk).Count
        ElseIf rowsOf.Exists(pk) Then
            total = total + rowsOf(pk).Count
        End If
    Next p
    If total > MAX_PILES Then Err.Raise vbObjectError + 33, , total & " pile rows, the pile table of " & ds.Name & " holds " & MAX_PILES & ": nothing was written."
    If total = 0 Then Err.Raise vbObjectError + 33, , ds.Name & ": no pier of the group has piles in the bridge model or rows: nothing was written."
    For Each k In rowsOf.keys
        If Not inG.Exists(CStr(k)) Then drop = drop & IIf(drop = "", "", ", ") & IIf(CStr(k) = "", "without a pier", CStr(k)) & " (" & rowsOf(k).Count & ")"
    Next k
    ReDim out(1 To total, 1 To 13)
    ReDim outA(1 To total, 1 To 1)
    ReDim rw(1 To 6 * total, 1 To 9)
    ReDim stOut(1 To pst.Rows.Count, 1 To 3)
    For Each p In piers
        pk = UCase$(CStr(p))
        j = j + 1
        stOut(j, 1) = CStr(p)
        If mp.Exists(pk) Then
            x = mp(pk)
            Set hc = x(6)
            nRead = nRead + 1
            readL = readL & IIf(readL = "", "", ", ") & p
            Set noOf = CreateObject("Scripting.Dictionary")
            same = BrSameNo(oldT, rowsOf, pk, hc.Count, noOf)
            prevSt = ""
            If oldSt.Exists(pk) Then prevSt = oldSt(pk)(0)
            i = 0
            For Each h In hc
                i = i + 1
                r = r + 1
                If same Then
                    oi = noOf(CStr(i))
                    For c = 1 To 11: out(r, c) = oldT(oi, c): Next c
                    For e = 1 To 4
                        For c = 1 To 9: rw(6 * (r - 1) + e, c) = oldR(6 * (oi - 1) + e, c): Next c
                    Next e
                Else
                    out(r, 1) = i: out(r, 2) = h(0): out(r, 3) = h(1)
                    out(r, 4) = Round(h(2), 3): out(r, 5) = Round(h(3), 3)
                    out(r, 6) = h(5): out(r, 7) = h(6)
                End If
                outA(r, 1) = CStr(p)
                c = 11: rr = 6 * (r - 1) + 4
                For Each side In Array("max", "min")
                    c = c + 1
                    rr = rr + 1
                    v = ForceOf(res, h, BR_ENV, CStr(side))
                    out(r, c) = Round(-v(0), 2)            ' compression +: Min from (max), Mak from (min)
                    rw(rr, 1) = h(0): rw(rr, 2) = BR_ENV & "(" & side & ")": rw(rr, 3) = v(6)
                    rw(rr, 4) = v(0): rw(rr, 5) = v(1): rw(rr, 6) = v(2): rw(rr, 7) = v(3): rw(rr, 8) = v(4): rw(rr, 9) = v(5)
                Next side
            Next h
            ' the pier's stamp in the StampSource form: this read covers ENV_DEP, the static columns name the read they came from
            st = BR_MARK & stamp & " [" & BR_ENV & "]"
            If same Then
                Set srcs = CreateObject("Scripting.Dictionary")
                kept = "": never = "": e = 0
                For Each env In Split(ENV_LIST, "|")
                    e = e + 1
                    If CStr(env) <> BR_ENV Then
                        If CellTxt(oldT(noOf("1"), 6 + 2 * e)) = "" Then
                            never = never & IIf(never = "", "", ", ") & env
                        Else
                            kept = kept & IIf(kept = "", "", ", ") & env
                            k = StampSource(prevSt, CStr(env))
                            srcs(k) = srcs(k) & IIf(srcs(k) = "", "", ", ") & env
                        End If
                    End If
                Next env
                For Each k In srcs.keys
                    st = st & STAMP_SEP & srcs(k) & STAMP_KEPT & k
                Next k
                note = note & p & ": Deprem from the bridge model, " & hc.Count & " piles matched by No" & IIf(kept = "", "", "; kept: " & kept) & IIf(never = "", "", "; still empty: " & never) & "." & vbCrLf
                stOut(j, 3) = src
                If oldSt.Exists(pk) Then stOut(j, 3) = oldSt(pk)(1)
            ElseIf rowsOf.Exists(pk) Then
                note = note & p & ": WARNING: " & rowsOf(pk).Count & " rows before, " & hc.Count & " piles in the bridge model (or the No column is not 1.." & hc.Count & "): rows written new from the bridge model (its Elem, node, x, y), Servis / Dayanim EMPTY until the foundation model of the group is read again." & vbCrLf
                stOut(j, 3) = src
            Else
                note = note & p & ": no rows yet: rows written from the bridge model, Servis / Dayanim empty until the foundation model of the group is read." & vbCrLf
                stOut(j, 3) = src
            End If
            stOut(j, 2) = st
        Else
            missL = missL & IIf(missL = "", "", ", ") & p
            If rowsOf.Exists(pk) Then
                For Each k In rowsOf(pk)
                    oi = CLng(k)
                    r = r + 1
                    For c = 1 To 13: out(r, c) = oldT(oi, c): Next c
                    outA(r, 1) = CStr(p)
                    For e = 1 To 6
                        For c = 1 To 9: rw(6 * (r - 1) + e, c) = oldR(6 * (oi - 1) + e, c): Next c
                    Next e
                Next k
                note = note & p & ": not in the bridge model, its " & rowsOf(pk).Count & " rows are kept." & vbCrLf
            Else
                note = note & p & ": not in the bridge model, no rows yet." & vbCrLf
            End If
            If oldSt.Exists(pk) Then stOut(j, 2) = oldSt(pk)(0): stOut(j, 3) = oldSt(pk)(1)
        End If
    Next p
    BrUcPrep = Array(ds, total, out, outA, rw, stOut, nRead & " / " & piers.Count & " ayak: " & readL & IIf(missL = "", "", " | eksik: " & missL) & " | " & stamp & " [" & BR_ENV & "]", _
        ds.Name & ": " & total & " pile rows (" & nRead & " of " & piers.Count & " piers read from the bridge model: " & readL & "), " & 6 * total & " raw rows." & vbCrLf & note & _
        IIf(drop = "", "", "Dropped (not a pier of the group): " & drop & "." & vbCrLf))
End Function

' writes what BrUcPrep made ready; M_KAZIK_KAYNAK (the pile list of the group-model reads) is not changed
Private Function BrUcWrite(prep As Variant) As String
    Dim ds As Worksheet, tbl As Range, raw As Range, ay As Range, pst As Range, total As Long
    Set ds = prep(0)
    total = prep(1)
    GroupUcRanges ds, tbl, raw, ay, pst
    Application.ScreenUpdating = False
    tbl.ClearContents
    raw.ClearContents
    ay.ClearContents
    tbl.Resize(total).Value = prep(2)
    ay.Resize(total).Value = prep(3)
    raw.Resize(6 * total).Value = prep(4)
    pst.Value = prep(5)
    SheetRangeOpt(ds, "M_KAZIK_ADET").Cells(1, 1).Value = total
    SheetRangeOpt(ds, "M_KAZIK_DAMGA").Cells(1, 1).Value = prep(6)
    Application.Calculate
    BrUcWrite = prep(7)
End Function

' Kazik tesirleri (GSD) on a bridge model: the members of ENV_DEP for the chosen elements of the chosen groups' piers
Private Function BrRunGsd(ByVal planOnly As Boolean, ByVal pileMode As Long, ByVal pileList As String, ByVal grp As Long, ByVal groups As String, ByVal pj As String) As String
    Dim wb As Workbook, tag As String, lc As Object, gr As Object, ev As Object, nd As Object, mp As Object, elemPier As Object
    Dim gs As Collection, g As Variant, k As Long, piers As Collection, ty As String, ds As Worksheet, blk As Range, pst As Range, r As Range
    Dim combos As Collection, c As Variant, chosen As Object, elsOf As Object, combosOf As Object, p As Variant, pk As String, x As Variant
    Dim hc As Collection, h As Variant, seen As Object, els As Object, e As Variant, a() As Long, i As Long, one As Object, skipL As String, nList As Long
    Dim keyD As Object, keys As String, s As String, t As String, src As String, def As String, ans As Variant, res As Object, two As Object
    Dim nNew As Long, nKept As Long, nPer As Long, nEl As Long, noEl As Collection
    On Error GoTo Fail
    Set wb = ThisWorkbook
    tag = ModelTag(pj)
    Logp "Civil NX: combinations"
    Set lc = TableGet("LCOM-GEN")
    BrEnvCheck lc, tag
    Set combos = New Collection
    For Each c In EnvMembers(lc)
        If c(2) Then combos.Add c
    Next c
    If combos.Count = 0 Then Err.Raise vbObjectError + 44, , "The envelope " & BR_ENV & " of the bridge model (" & tag & ") lists no combination."
    Logp "Civil NX: piles of the bridge model (" & BR_GROUP & ", elements, nodes)"
    Set gr = TableGet("GRUP"): Set ev = TableGet("ELEM"): Set nd = TableGet("NODE")
    If gr Is Nothing Or ev Is Nothing Or nd Is Nothing Then Err.Raise vbObjectError + 7, , "Structure groups, elements or nodes could not be read."
    Set elemPier = CreateObject("Scripting.Dictionary")
    Set mp = BrMap(wb, gr, ev, nd, elemPier)
    If UiStopped() Then BrRunGsd = "STOPPED: by the user.": Exit Function
    Set gs = BrGroups(wb, grp, groups)
    If gs.Count = 0 Then BrRunGsd = "STOPPED: no group chosen, nothing was read.": Exit Function
    ' the piers of the chosen groups that have piles in the model; the data sheets checked before anything is read
    Set chosen = CreateObject("Scripting.Dictionary")
    For Each g In gs
        k = CLng(g)
        Set piers = GroupPiers(wb, k, ty)
        Set ds = GroupDataSheet(wb, k)
        Set blk = NeedRange(ds, "M_TESIR_BLOK", 9, 1)
        Set pst = NeedRange(ds, "M_TESIR_AYAK_DAMGA", 3, 1)
        If piers.Count > pst.Rows.Count Then Err.Raise vbObjectError + 33, , "Group " & k & " has " & piers.Count & " piers, M_TESIR_AYAK_DAMGA of " & ds.Name & " holds " & pst.Rows.Count & "."
        For Each p In piers
            If mp.Exists(UCase$(CStr(p))) Then chosen(UCase$(CStr(p))) = k
        Next p
        If Len(def) = 0 Then
            Set r = SheetRangeOpt(ds, "M_TESIR_SECIM")
            If Not r Is Nothing Then def = CellTxt(r.Cells(1, 1).Value)
        End If
    Next g
    If chosen.Count = 0 Then Err.Raise vbObjectError + 44, , "No pier of the chosen groups has piles in the bridge model: nothing was read."
    ' elements per pier: 1 heads, 2 heads + the list, 3 only the list (each listed element at its upper end)
    If pileMode < MODE_GROUP Or pileMode > MODE_ONLY Then pileMode = MODE_GROUP
    If pileMode <> MODE_GROUP And Not mScripted Then
        Logp "Civil NX: selected elements"
        ans = AskPiles(def, pileMode, True)
        If VarType(ans) = vbBoolean Then BrRunGsd = "STOPPED: nothing was read.": Exit Function
        pileList = CStr(ans)
    End If
    Set elsOf = CreateObject("Scripting.Dictionary")
    Set seen = CreateObject("Scripting.Dictionary")
    For Each x In chosen.keys
        elsOf.Add CStr(x), New Collection
    Next x
    If pileMode <> MODE_ONLY Then
        For Each x In chosen.keys
            Set hc = BrHeadsOf(mp, CStr(x))
            For Each h In hc
                elsOf(CStr(x)).Add Array(h(0), h(1), h(2), h(3), h(4))
                seen(h(0) & h(4)) = True
            Next h
        Next x
        src = "bridge model, heads of the piles (" & BR_GROUP & ")"
    End If
    If pileMode <> MODE_GROUP Then
        Set els = ListElems(pileList, gr, ev)
        If els.Count = 0 Then
            If pileMode = MODE_ONLY Then Err.Raise vbObjectError + 7, , "No elements chosen: nothing was read."
        Else
            ReDim a(1 To els.Count)
            i = 0
            For Each e In els.keys
                i = i + 1: a(i) = CLng(e)
            Next e
            SortLongs a
            For i = 1 To UBound(a)
                pk = ""
                If elemPier.Exists(CStr(a(i))) Then pk = elemPier(CStr(a(i)))
                If Len(pk) = 0 Then
                    skipL = skipL & IIf(skipL = "", "", ", ") & a(i) & " (not a pile element of " & BR_GROUP & ")"
                ElseIf Not chosen.Exists(pk) Then
                    skipL = skipL & IIf(skipL = "", "", ", ") & a(i) & " (" & mp(pk)(0) & ", its group is not chosen)"
                Else
                    Set one = CreateObject("Scripting.Dictionary")
                    one(CStr(a(i))) = True
                    For Each h In ChainHeads(one, ev, nd, "the list", True)
                        If Not seen.Exists(h(0) & h(4)) Then
                            seen(h(0) & h(4)) = True
                            elsOf(pk).Add h
                            nList = nList + 1
                        End If
                    Next h
                End If
            Next i
            src = src & IIf(src = "", "chosen elements [", " + added elements [") & ShortList(els) & "], " & nList & " elements, upper end"
            If Len(skipL) > 0 Then mLog = mLog & "Not read (not a pile of a pier of the chosen groups): " & skipL & "." & vbCrLf
        End If
    End If
    ' combinations per pier: ENV_DEP's for a pier with elements; a pier without any keeps its rows (PierKinds)
    Set combosOf = CreateObject("Scripting.Dictionary")
    Set keyD = CreateObject("Scripting.Dictionary")
    For Each x In elsOf.keys
        If elsOf(x).Count > 0 Then
            combosOf.Add CStr(x), combos
            For Each h In elsOf(x)
                If Not keyD.Exists(CStr(h(0))) Then keyD(CStr(h(0))) = True: keys = keys & IIf(keys = "", "", ",") & h(0)
            Next h
        Else
            mLog = mLog & mp(x)(0) & ": no element chosen, its rows are kept." & vbCrLf
        End If
    Next x
    If Len(keys) = 0 Then Err.Raise vbObjectError + 7, , "No element of a pier of the chosen groups: nothing was read."
    ' capacity of every group's block (at least one row per element and combination), before anything is read
    s = "Model: " & tag & " (bridge model: seismic rows from " & BR_ENV & ", " & combos.Count & " combinations; static rows stay)" & vbCrLf & "Elements: " & keyD.Count & " (" & src & ")" & vbCrLf
    For Each g In gs
        k = CLng(g)
        Set piers = GroupPiers(wb, k, ty)
        Set ds = GroupDataSheet(wb, k)
        Set blk = NeedRange(ds, "M_TESIR_BLOK", 9, 1)
        nNew = 0: t = ""
        For Each p In piers
            pk = UCase$(CStr(p))
            If combosOf.Exists(pk) Then
                nEl = elsOf(pk).Count
                nNew = nNew + nEl * combos.Count
                t = t & "  " & p & ": " & nEl & " elements x " & combos.Count & " combinations" & vbCrLf
                If planOnly Then
                    For Each h In elsOf(pk)
                        t = t & "    " & h(0) & " " & h(4) & "-end x " & Format$(h(2), "0.00") & " y " & Format$(h(3), "0.00") & vbCrLf
                    Next h
                End If
            ElseIf mp.Exists(pk) Then
                t = t & "  " & p & ": no element chosen, its rows are kept." & vbCrLf
            Else
                t = t & "  " & p & ": not in the bridge model, its rows are kept." & vbCrLf
            End If
        Next p
        nKept = GsdKeptCount(blk, piers, combosOf)
        If nNew + nKept > blk.Rows.Count Then Err.Raise vbObjectError + 13, , "Group " & k & " (" & ds.Name & "): " & nNew & " new rows + " & nKept & " kept rows, M_TESIR_BLOK holds " & blk.Rows.Count & ": choose fewer elements (nothing was read)."
        s = s & "Group " & k & " (" & GroupName(wb, k) & "), data sheet " & ds.Name & ": " & nNew & " new rows (at least; a combination read as max / min gives two) + " & nKept & " kept of " & blk.Rows.Count & vbCrLf & t
    Next g
    If planOnly Then
        s = "PLAN. " & s
        For Each c In combos: s = s & "  " & c(1) & " (" & c(0) & ")" & vbCrLf: Next c
        For Each x In mp.keys
            If chosen.Exists(CStr(x)) Then s = s & mp(x)(7)
        Next x
        BrRunGsd = s & mLog
        Exit Function
    End If
    If Not mScripted Then
        s = s & vbCrLf & "The seismic rows of these piers are replaced by the rows of the bridge model, their static rows stay; cells of the block become values. Continue?"
        If UiMsg(s, vbOKCancel + vbQuestion, MSG_TITLE) <> vbOK Then BrRunGsd = "STOPPED: nothing was read.": Exit Function
    End If
    Set res = CreateObject("Scripting.Dictionary")
    Set two = GsdForces(keys, combos, res)
    If UiStopped() Then BrRunGsd = "STOPPED: by the user (nothing was written).": Exit Function
    ' exact rows of every group before the first write
    For Each c In combos
        nPer = nPer + IIf(two.Exists(CStr(c(1))), 2, 1)
    Next c
    For Each g In gs
        k = CLng(g)
        Set piers = GroupPiers(wb, k, ty)
        Set ds = GroupDataSheet(wb, k)
        Set blk = NeedRange(ds, "M_TESIR_BLOK", 9, 1)
        nNew = 0
        For Each p In piers
            If combosOf.Exists(UCase$(CStr(p))) Then nNew = nNew + elsOf(UCase$(CStr(p))).Count * nPer
        Next p
        nKept = GsdKeptCount(blk, piers, combosOf)
        If nNew + nKept > blk.Rows.Count Then Err.Raise vbObjectError + 13, , "Group " & k & " (" & ds.Name & "): " & nNew & " new rows + " & nKept & " kept rows, M_TESIR_BLOK holds " & blk.Rows.Count & ": choose fewer elements (nothing was written)."
    Next g
    Set noEl = New Collection
    s = ""
    For Each g In gs
        k = CLng(g)
        Set piers = GroupPiers(wb, k, ty)
        Set ds = GroupDataSheet(wb, k)
        Logp "Workbook: " & ds.Name
        s = s & "Group " & k & " (" & ds.Name & ")." & vbCrLf & GsdWriteGroup(ds, piers, noEl, combosOf, two, res, BR_MARK & tag, src, elsOf)
    Next g
    BrRunGsd = "Done. Model: " & tag & vbCrLf & s & mLog
    Exit Function
Fail:
    Application.ScreenUpdating = True
    BrRunGsd = "STOPPED: " & Err.Description & IIf(Len(mLog) > 0, vbCrLf & mLog, "")
End Function

' ---- names of the group mode -------------------------------------------------------------------------------------
' the workbook-level name nm, Nothing when there is none
Private Function WbName(wb As Workbook, ByVal nm As String) As Name
    Dim n As Name
    On Error Resume Next
    Set n = wb.Names(nm)
    On Error GoTo 0
    If Not n Is Nothing Then
        If TypeOf n.Parent Is Workbook Then Set WbName = n: Exit Function
    End If
    For Each n In wb.Names
        If StrComp(n.Name, nm, vbTextCompare) = 0 Then
            If TypeOf n.Parent Is Workbook Then Set WbName = n: Exit Function
        End If
    Next n
End Function

' the sheet-level name nm of ws (never a workbook-level one of the same name)
Private Function SheetNameObj(ws As Worksheet, ByVal nm As String) As Name
    Dim n As Name
    On Error Resume Next
    Set n = ws.Names(nm)
    On Error GoTo 0
    If n Is Nothing Then Exit Function
    If NameOnSheet(n, ws) Then Set SheetNameObj = n
End Function

' the cells of the sheet-level name nm of ws, Nothing when it is missing or shows another sheet
Private Function SheetRangeOpt(ws As Worksheet, ByVal nm As String) As Range
    Dim n As Name, r As Range
    Set n = SheetNameObj(ws, nm)
    If n Is Nothing Then Exit Function
    On Error Resume Next
    Set r = n.RefersToRange
    On Error GoTo 0
    If r Is Nothing Then Exit Function
    If r.Worksheet.Name <> ws.Name Then Exit Function
    Set SheetRangeOpt = r
End Function

' number held by a sheet-level name (=n); 0 when the sheet has no such name
Private Function NameNumber(ws As Worksheet, ByVal nm As String) As Long
    Dim n As Name, v As String
    Set n = SheetNameObj(ws, nm)
    If n Is Nothing Then Exit Function
    v = Trim$(Mid$(n.RefersTo, 2))
    If Len(v) > 0 And Len(v) <= 6 Then
        If v Like String$(Len(v), "#") Then NameNumber = CLng(v)
    End If
End Function

' a type text in capitals without Turkish letters
Private Function NormType(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Then Exit Function
    s = UCase$(Trim$(CStr(v)))
    s = Replace(s, ChrW(304), "I"): s = Replace(s, ChrW(305), "I")
    s = Replace(s, ChrW(214), "O"): s = Replace(s, ChrW(246), "O")
    s = Replace(s, ChrW(220), "U"): s = Replace(s, ChrW(252), "U")
    s = Replace(s, ChrW(286), "G"): s = Replace(s, ChrW(287), "G")
    s = Replace(s, ChrW(350), "S"): s = Replace(s, ChrW(351), "S")
    s = Replace(s, ChrW(199), "C"): s = Replace(s, ChrW(231), "C")
    NormType = s
End Function

' ---- helpers --------------------------------------------------------------------------------
' foundation type in capitals without Turkish dots; "" when the workbook has no such name
Private Function TemelTipi(wb As Workbook) As String
    Dim nm As Variant, v As Variant, s As String
    For Each nm In Split(TYPE_NAMES, "|")
        v = Empty
        On Error Resume Next
        v = wb.Names(CStr(nm)).RefersToRange.Cells(1, 1).Value
        If Err.Number <> 0 Then v = Empty
        On Error GoTo 0
        If Not IsEmpty(v) Then
            s = UCase$(CellTxt(v))
            s = Replace(Replace(Replace(Replace(s, ChrW(304), "I"), ChrW(305), "I"), ChrW(220), "U"), ChrW(252), "U")
            TemelTipi = s
            Exit Function
        End If
    Next nm
End Function

Private Function SheetOf(wb As Workbook, ByVal nm As String) As Worksheet
    On Error Resume Next
    Set SheetOf = wb.Worksheets(nm)
    On Error GoTo 0
End Function

Private Function SortByElem(c As Collection) As Collection
    Dim a() As Long, d As Object, it As Variant, n As Long, i As Long
    Set d = CreateObject("Scripting.Dictionary")
    ReDim a(1 To c.Count)
    For Each it In c
        n = n + 1: a(n) = it(0): d(CStr(it(0))) = it
    Next it
    SortLongs a
    Set SortByElem = New Collection
    For i = 1 To n: SortByElem.Add d(CStr(a(i))): Next i
End Function

Private Function CellTxt(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsNull(v) Then Exit Function
    CellTxt = Trim$(CStr(v))
End Function

' "ENV_SER(max)" -> "ENV_SER"
Private Function BaseName(ByVal s As String) As String
    Dim p As Long
    BaseName = s
    If Right$(s, 1) <> ")" Then Exit Function
    p = InStrRev(s, "(")
    If p > 1 Then BaseName = Left$(s, p - 1)
End Function

Private Function NodeC(nd As Object, ByVal n As Long, ByVal c As String) As Double
    If Not nd.Exists(CStr(n)) Then Err.Raise vbObjectError + 14, , "Node " & n & " is not in the model."
    NodeC = CDbl(nd(CStr(n))(c))
End Function

Private Sub SortLongs(a() As Long)
    Dim i As Long, j As Long, x As Long
    For i = LBound(a) + 1 To UBound(a)
        x = a(i): j = i - 1
        Do While j >= LBound(a)
            If a(j) <= x Then Exit Do
            a(j + 1) = a(j): j = j - 1
        Loop
        a(j + 1) = x
    Next i
End Sub

Private Function ModelTag(ByVal pj As String) As String
    Dim root As Object, k As Variant, rec As Object
    On Error GoTo Quit
    Set root = ParseJson(pj)
    If root Is Nothing Then GoTo Quit
    If Not root.Exists("PJCF") Then GoTo Quit
    For Each k In root("PJCF").keys
        Set rec = root("PJCF")(k)
        If rec.Exists("FILE_NAME") Then ModelTag = CStr(rec("FILE_NAME"))
        If rec.Exists("COMMENT") Then ModelTag = ModelTag & IIf(ModelTag = "", "", " (") & CStr(rec("COMMENT")) & IIf(ModelTag = CStr(rec("COMMENT")), "", ")")
        Exit For
    Next k
Quit:
    If ModelTag = "" Then ModelTag = "model without project data"
End Function

Private Function TableGet(ByVal t As String) As Object
    Dim resp As String, root As Object, k As Variant
    If Not mGiven Is Nothing Then
        If mGiven.Exists(t) Then Set TableGet = mGiven(t): Exit Function
    End If
    If Not Api("GET", "db/" & t, "", resp) Then Exit Function
    Set root = ParseJson(resp)
    If root Is Nothing Then Exit Function
    For Each k In root.keys
        If UCase$(CStr(k)) = UCase$(t) Then Set TableGet = root(k): Exit Function
    Next k
End Function

Private Function Api(ByVal method As String, ByVal ep As String, ByVal body As String, ByRef resp As String) As Boolean
    Api = McApi(method, ep, body, resp)
    If McStatus() = 404 Then McForgetKey
End Function

Private Sub Logp(ByVal msgLine As String)
    If mScripted Then Exit Sub
    On Error Resume Next
    UiLog msgLine
End Sub

Private Function U(ByVal s As String) As String
    Dim p As Long
    p = InStr(s, "\u")
    Do While p > 0
        s = Left$(s, p - 1) & ChrW(CLng("&H" & Mid$(s, p + 2, 4))) & Mid$(s, p + 6)
        p = InStr(p + 1, s, "\u")
    Loop
    U = s
End Function

' ============================================================================
'  EYLEMSIZLIK: pile axial loads of the transverse inertial interaction (8.6.7), owner 2026-12-17,
'  docs/plans/abutment-inertial-axial-plan.md. Contract in the header of this module.
' ============================================================================
Public Sub MIDAS_KAZIK_EYL_RUN(ByVal reportFile As String, Optional ByVal pileMode As Long = 1, Optional ByVal pileList As String = "", Optional ByVal rotDeg As Double = 0)
    mScripted = True
    WriteText reportFile, RunEyl(False, pileMode, pileList, rotDeg)
End Sub

Public Sub MIDAS_KAZIK_EYL_PLANYAZ(ByVal reportFile As String, Optional ByVal pileMode As Long = 1, Optional ByVal pileList As String = "", Optional ByVal rotDeg As Double = 0)
    mScripted = True
    WriteText reportFile, RunEyl(True, pileMode, pileList, rotDeg)
End Sub

' the empty Eylemsizlik block (headers, names, state cell) for the layout script tools/ka_eyl_layout.ps1; "OK" or the fault
Public Function MIDAS_KAZIK_EYL_CERCEVE() As String
    Dim v As Variant, n As Long
    On Error GoTo Fail
    EylFrame EylSheet(v, n)
    MIDAS_KAZIK_EYL_CERCEVE = "OK"
    Exit Function
Fail:
    MIDAS_KAZIK_EYL_CERCEVE = "STOPPED: " & Err.Description
End Function

' test without a model: heads made from the piles of KAZIK_UC turned by rotDeg and shifted by dx, dy, numbered backwards
' from 90001, force of the pile in row i = 5000 + i / 5500 + i (+ addP) compression; nDrop piles left out, stretch = factor
' on the spacing, matchRot = the angle the match is told (default rotDeg)
Public Sub MIDAS_KAZIK_EYL_TEST_YAZ(ByVal reportFile As String, Optional ByVal rotDeg As Double = 0, Optional ByVal dx As Double = 0, Optional ByVal dy As Double = 0, Optional ByVal addP As Double = 0, _
        Optional ByVal nDrop As Long = 0, Optional ByVal stretch As Double = 1, Optional ByVal matchRot As Double = -999, Optional ByVal tag As String = "")
    Dim uc As Worksheet, v As Variant, n As Long, i As Long, e As Long, heads As Collection, res As Object, mp As Variant, c As Double, s As Double, t As String
    On Error GoTo Fail
    mScripted = True: mLog = ""
    Set uc = EylSheet(v, n)
    Set heads = New Collection
    Set res = CreateObject("Scripting.Dictionary")
    c = Cos(rotDeg * BR_PI / 180#): s = Sin(rotDeg * BR_PI / 180#)
    For i = n To 1 + nDrop Step -1
        e = 90001 + n - i
        heads.Add Array(e, e, dx + stretch * (c * v(i, 4) - s * v(i, 5)), dy + stretch * (s * v(i, 4) + c * v(i, 5)), "I")
        res(e & "|" & EYL_ENV & "|max") = Array(-(5000 + i + addP), 1, 2, 3, 4, 5, "I[" & e & "]")
        res(e & "|" & EYL_ENV & "|min") = Array(-(5500 + i + addP), 1, 2, 3, 4, 5, "I[" & e & "]")
    Next i
    mp = EylMatch(v, n, heads, IIf(matchRot = -999, rotDeg, matchRot))
    If tag = "" Then tag = "TEST | " & Format$(Now, "yyyy-mm-dd hh:nn")
    t = EylWrite(uc, v, n, heads, mp, res, tag, "test (MIDAS_KAZIK_EYL_TEST_YAZ)")
    WriteText reportFile, "Done. " & t & mLog
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    WriteText reportFile, "STOPPED: " & Err.Description & IIf(Len(mLog) > 0, vbCrLf & mLog, "")
End Sub

' for the pile diagrams of MIDAS_KA_SEKIL (owner 2026-12-21): every element of the piles the Eylemsizlik table reads, as
' dictionary keys. given = GRUP, ELEM and NODE of the open model; bridge = a MIDAS_KOPRU model, else the abutment's own
' model by its pile group, with the axes of the KA model. rotDeg = turn from the KA axes to the model. Raises when the
' piles do not match KAZIK_UC.
Public Function EylPiles(given As Object, ByVal bridge As Boolean, ByRef rotDeg As Double, ByRef src As String) As Object
    Dim v As Variant, n As Long, heads As Collection, mp As Variant, els As Object, out As Object, byNode As Object, k As Variant, nds As Variant, j As Long
    Dim q As Collection, nd As String, e As Variant, h As Variant, no As Long, ds As String
    On Error GoTo Fail
    EylSheet v, n
    Set mGiven = given
    rotDeg = 0
    If bridge Then Set heads = EylBridgeHeads(EylSide(ThisWorkbook), rotDeg, src) Else Set heads = EylGroupHeads(src)
    mp = EylMatch(v, n, heads, rotDeg)
    ' the whole piles: from the heads along the elements of the group
    Set els = EylGroup(given("GRUP"), EYL_GROUP)
    If Not bridge Then
        If Not EylGroup(given("GRUP"), PILE_GROUP) Is Nothing Then Set els = EylGroup(given("GRUP"), PILE_GROUP)
    End If
    Set byNode = CreateObject("Scripting.Dictionary")
    For Each k In els.keys
        nds = given("ELEM")(CStr(k))("NODE")
        For j = 1 To 2
            nd = CStr(CLng(NumOr0(nds(j))))
            If Not byNode.Exists(nd) Then byNode.Add nd, New Collection
            byNode(nd).Add CStr(k)
        Next j
    Next k
    Set out = CreateObject("Scripting.Dictionary")
    Set q = New Collection
    For Each h In heads
        out(CStr(h(0))) = True: q.Add CStr(h(0))
    Next h
    Do While q.Count > 0
        nds = given("ELEM")(q(1))("NODE"): q.Remove 1
        For j = 1 To 2
            For Each e In byNode(CStr(CLng(NumOr0(nds(j)))))
                If Not out.Exists(e) Then out(e) = True: q.Add e
            Next e
        Next j
    Loop
    Set mGiven = Nothing
    Set EylPiles = out
    Exit Function
Fail:
    no = Err.Number: ds = Err.Description
    Set mGiven = Nothing
    Err.Raise no, , ds
End Function

' largest |Moment-y| and |Moment-z| of ENV_DEP_Y on the elements els (keys) of the open model: Array(My, Mz). Raises when
' an element has no result or both moments are zero everywhere
Public Function EylPeaks(els As Object) As Variant
    Dim res As Object, k As Variant, f As Variant, my As Double, mz As Double, side As Variant, part As Variant, id As String
    Set res = CreateObject("Scripting.Dictionary")
    ReadTable Join(els.keys, ","), "max", res, EYL_ENV
    ReadTable Join(els.keys, ","), "min", res, EYL_ENV
    For Each k In els.keys
        For Each side In Array("max", "min")
            For Each part In Array("I", "J")
                id = CStr(k) & "|" & EYL_ENV & "|" & side & "|" & part
                If Not res.Exists(id) Then Err.Raise vbObjectError + 12, , "No " & EYL_ENV & "(" & side & ") force at the " & part & " end of pile element " & k & ": is the model analysed?"
                f = res(id)
                If Abs(f(4)) > my Then my = Abs(f(4))
                If Abs(f(5)) > mz Then mz = Abs(f(5))
            Next part
        Next side
    Next k
    If my = 0 Or mz = 0 Then Err.Raise vbObjectError + 12, , "The pile moments of " & EYL_ENV & " are zero (My " & my & ", Mz " & mz & "): is the model analysed?"
    EylPeaks = Array(my, mz)
End Function

Private Function RunEyl(ByVal planOnly As Boolean, ByVal pileMode As Long, ByVal pileList As String, ByVal rotDeg As Double) As String
    Dim wb As Workbook, uc As Worksheet, v As Variant, n As Long, t As String, pj As String, tag As String, lc As Object, k As Variant, hasY As Boolean, hasD As Boolean
    Dim bridge As Boolean, heads As Collection, src As String, mp As Variant, ans As Variant, info As String, keys As String, h As Variant, res As Object, s As String, i As Long, side As Long
    On Error GoTo Fail
    mLog = ""
    Set wb = ThisWorkbook
    t = TemelTipi(wb)
    If Not GroupMode(wb) And Len(t) > 0 And t <> "KAZIKLI" Then RunEyl = "STOPPED: the foundation type is " & t & ", not KAZIKLI: the pile sheets are hidden, nothing was read.": Exit Function
    If KkzeGate(wb) = 0 Then RunEyl = "STOPPED: no KKZE in AKIS (row T-15, G_KKZE_1AS): the Eylemsizlik pages are not in this report, nothing was read.": Exit Function
    Set uc = EylSheet(v, n)

    ' ---- the model ----
    If Not McGetKey(wb, Not mScripted, MSG_TITLE) Then RunEyl = "STOPPED: no MAPI key: nothing was read.": Exit Function
    Logp "Civil NX: model"
    If Not Api("GET", "db/PJCF", "", pj) Then
        If Left$(pj, 10) = "HTTP error" Or pj = "" Then RunEyl = "STOPPED: Civil NX does not answer (is it open, is the MAPI connected?). " & Left$(pj, 200): Exit Function
        pj = ""
    End If
    tag = ModelTag(pj)
    bridge = (InStr(1, PjComment(pj), BR_ID, vbBinaryCompare) > 0)
    Logp "Civil NX: combinations"
    Set lc = TableGet("LCOM-GEN")
    If lc Is Nothing Then Err.Raise vbObjectError + 4, , "The open model (" & tag & ") has no load combinations (db/LCOM-GEN)."
    For Each k In lc.keys
        If UCase$(CStr(lc(k)("NAME"))) = EYL_ENV Then hasY = True
        If UCase$(CStr(lc(k)("NAME"))) = BR_ENV Then hasD = True
    Next k
    If Not hasY Then Err.Raise vbObjectError + 5, , "The open model (" & tag & ") has no envelope " & EYL_ENV & " (the Y-main combinations, 100 % across + 30 % along)" & _
        IIf(bridge, ": build it with MIDAS_KOPRU 2026-12-17a or later, Sismik, Kenar ayak = Kazikli model.", IIf(hasD, "; its " & BR_ENV & " holds every seismic combination and is not used for this table: add the envelope to the model.", ": add it to the model."))

    ' ---- the piles and their match ----
    If pileMode <> MODE_GROUP Then pileMode = MODE_ONLY
    If pileMode = MODE_ONLY And Not bridge And Not mScripted Then
        Logp "Civil NX: selected elements"
        ans = AskPiles("", MODE_ONLY, False)
        If VarType(ans) = vbBoolean Then RunEyl = "STOPPED: nothing was read.": Exit Function
        pileList = CStr(ans)
    End If
    Logp "Civil NX: piles (elements, nodes)"
    If bridge Then
        side = EylSide(wb)
        Set heads = EylBridgeHeads(side, rotDeg, src)
    ElseIf pileMode = MODE_GROUP Then
        Set heads = EylGroupHeads(src)
    Else
        Set heads = PileHeads(src, MODE_ONLY, pileList)
    End If
    mp = EylMatch(v, n, heads, rotDeg)
    h = heads(mp(1))
    info = "Model: " & tag & vbCrLf & "Recognised as: " & IIf(bridge, "global bridge model of MIDAS_KOPRU, abutment A" & side, "own abutment model") & vbCrLf & _
        "Piles: " & n & " of " & n & " matched by position (" & src & ")" & vbCrLf & _
        "  e.g. KA element " & v(1, 2) & " = model element " & h(0) & " (x " & Format$(h(2), "0.00") & ", y " & Format$(h(3), "0.00") & ")" & vbCrLf
    If Not bridge Then info = info & "  The model is taken with the axes of the KA model" & IIf(rotDeg = 0, "", " turned by " & rotDeg & " deg") & _
        " (x across, y along the bridge): a regular grid looks the same when turned, so check this." & vbCrLf
    info = info & EylMembers(lc)
    If Not bridge Then info = info & EylMassInfo()
    If UiStopped() Then RunEyl = "STOPPED: by the user.": Exit Function

    If planOnly Then
        s = "PLAN (nothing read or written). " & info & "KA element = model element, node, x, y" & vbCrLf
        For i = 1 To n
            h = heads(mp(i))
            s = s & "  " & v(i, 2) & " = " & h(0) & ", " & h(1) & ", " & Format$(h(2), "0.000") & ", " & Format$(h(3), "0.000") & vbCrLf
        Next i
        RunEyl = s & mLog
        Exit Function
    End If
    If Not mScripted Then
        If UiMsg(info & vbCrLf & "Only the Eylemsizlik columns of " & SH_UC & " are written. Continue?", vbOKCancel + vbQuestion, MSG_TITLE) <> vbOK Then RunEyl = "STOPPED: nothing was read.": Exit Function
    End If

    ' ---- forces ----
    For i = 1 To n
        h = heads(mp(i))
        keys = keys & IIf(keys = "", "", ",") & h(0)
    Next i
    Set res = CreateObject("Scripting.Dictionary")
    Logp "Civil NX: pile-head forces (max)"
    ReadTable keys, "max", res, EYL_ENV
    Logp "Civil NX: pile-head forces (min)"
    ReadTable keys, "min", res, EYL_ENV
    If UiStopped() Then RunEyl = "STOPPED: by the user (nothing was written).": Exit Function
    Logp "Workbook: " & SH_UC
    s = EylWrite(uc, v, n, heads, mp, res, IIf(bridge, BR_MARK, "") & tag & " | " & Format$(Now, "yyyy-mm-dd hh:nn") & " [" & EYL_ENV & "]", src)
    RunEyl = "Done. " & info & s & mLog
    Exit Function
Fail:
    Application.ScreenUpdating = True
    RunEyl = "STOPPED: " & Err.Description & IIf(Len(mLog) > 0, vbCrLf & mLog, "")
End Function

' KAZIK_UC with its pile table (v = rows 1..n of M_KAZIK_TABLO): the piles the Eylemsizlik rows belong to; writes nothing
Private Function EylSheet(ByRef v As Variant, ByRef n As Long) As Worksheet
    Dim uc As Worksheet
    If GroupMode(ThisWorkbook) Then Err.Raise vbObjectError + 60, , "Eylemsizlik is read into an abutment workbook (KA) only. In this workbook choose Kenar ayak modeli; the bridge model is recognised there."
    Set uc = SheetOf(ThisWorkbook, SH_UC)
    If uc Is Nothing Then Err.Raise vbObjectError + 60, , "This workbook has no sheet " & SH_UC & "."
    CheckUcLayout uc
    n = CLng(NumOr0(McAnchor(uc, "M_KAZIK_ADET", "B3").Value))
    If n < 2 Then Err.Raise vbObjectError + 60, , SH_UC & " holds no piles yet: read the abutment model first (Okunacak tesir = Kenar ayak modeli), the Eylemsizlik rows follow its piles."
    v = McAnchor(uc, "M_KAZIK_TABLO", "A8:M1007").Resize(n).Value
    Set EylSheet = uc
End Function

' the Eylemsizlik block right of the raw table (Y:AP), headers and names written on first use; stops when something else
' is there
Private Sub EylFrame(uc As Worksheet)
    Dim tbl As Range, raw As Range, r As Range
    Set tbl = McAnchor(uc, "M_KAZIK_EYL", "Y8:AF1007")
    Set raw = McAnchor(uc, "M_KAZIK_EYL_HAM", "AH8:AP2007")
    If tbl.Columns.Count <> 8 Or tbl.Rows.Count < MAX_PILES Or tbl.Row < 8 Then Err.Raise vbObjectError + 61, , "Name M_KAZIK_EYL must be 8 columns and " & MAX_PILES & " rows, from row 8 or below."
    If raw.Columns.Count <> 9 Or raw.Rows.Count < 2 * MAX_PILES Then Err.Raise vbObjectError + 61, , "Name M_KAZIK_EYL_HAM must be 9 columns and " & 2 * MAX_PILES & " rows."
    If CellTxt(tbl.Cells(0, 2).Value) = "Elem (KA)" And CellTxt(raw.Cells(0, 1).Value) = "Elem" Then Exit Sub
    Set r = uc.Range(tbl.Cells(-6, 1), raw.Cells(raw.Rows.Count, 9))
    If Application.WorksheetFunction.CountA(r) > 0 Then Err.Raise vbObjectError + 61, , SH_UC & " " & r.Address(False, False) & " is not empty and is not the Eylemsizlik block: nothing was written."
    tbl.Cells(-6, 1).Value = U("EYLEMS\u0130ZL\u0130K (ENV_DEP_Y: genel model ya da kenar aya\u011F\u0131n kendi deprem modeli)")
    McAnchor(uc, "M_KAZIK_EYL_DAMGA", "Z2").Offset(0, -1).Value = "Model"
    McAnchor(uc, "M_KAZIK_EYL_ADET", "Z3").Offset(0, -1).Value = U("Kaz\u0131k say\u0131s\u0131")
    McAnchor(uc, "M_KAZIK_EYL_KAYNAK", "Z4").Offset(0, -1).Value = U("Kaz\u0131k listesi")
    ' OK only while the rows belong to the piles of the pile table (same count, same elements in order, same places)
    With McAnchor(uc, "M_KAZIK_EYL_DURUM", "Z5")
        .Offset(0, -1).Value = "Durum"
        .Formula = "=IF(IFERROR(AND(N(M_KAZIK_EYL_ADET)>0,N(M_KAZIK_EYL_ADET)=N(M_KAZIK_ADET),SUMPRODUCT(--(INDEX(M_KAZIK_EYL,0,2)<>INDEX(M_KAZIK_TABLO,0,2)))=0," & _
            "SUMPRODUCT(--(ABS(INDEX(M_KAZIK_EYL,0,5)-INDEX(M_KAZIK_TABLO,0,4))+ABS(INDEX(M_KAZIK_EYL,0,6)-INDEX(M_KAZIK_TABLO,0,5))>0.001))=0),FALSE),""OK"",""" & U("okunmad\u0131") & """)"
        If KkzeGate(uc.Parent) >= 0 Then .Formula = "=IF(" & GATE_NAME & "=0,""KKZE yok""," & Mid$(.Formula, 2) & ")"
    End With
    With McAnchor(uc, "M_KAZIK_EYL_OZET", "AE5:AF5")
        .Cells(1, 0).Value = "Min / Mak"
        .Cells(1, 1).Formula = "=IF(M_KAZIK_EYL_DURUM=""OK"",MIN(INDEX(M_KAZIK_EYL,0,7)),"""")"
        .Cells(1, 2).Formula = "=IF(M_KAZIK_EYL_DURUM=""OK"",MAX(INDEX(M_KAZIK_EYL,0,8)),"""")"
    End With
    tbl.Cells(-1, 7).Value = "Eylemsizlik (kN)"
    raw.Cells(0, 1).Resize(1, 9).Value = Array("Elem", "Load", "Part", "Axial", "Shear-y", "Shear-z", "Torsion", "Moment-y", "Moment-z")
    tbl.Cells(0, 1).Resize(1, 8).Value = Array("No", "Elem (KA)", "Elem (model)", U("D\u00FC\u011F\u00FCm"), "x KA (m)", "y KA (m)", "Min", "Mak")
End Sub

' rows of the Eylemsizlik block in the order of the pile table; nothing outside the block is written
Private Function EylWrite(uc As Worksheet, v As Variant, ByVal n As Long, heads As Collection, mp As Variant, res As Object, ByVal stamp As String, ByVal src As String) As String
    Dim out() As Variant, rw() As Variant, i As Long, r As Long, h As Variant, f As Variant, sd As Variant, j As Long, c As Long, tbl As Range, raw As Range, mn As Double, mx As Double
    ReDim out(1 To n, 1 To 8)
    ReDim rw(1 To 2 * n, 1 To 9)
    For i = 1 To n
        h = heads(mp(i))
        out(i, 1) = i: out(i, 2) = v(i, 2): out(i, 3) = h(0): out(i, 4) = h(1): out(i, 5) = v(i, 4): out(i, 6) = v(i, 5)
        c = 6
        For Each sd In Array("max", "min")
            c = c + 1: r = r + 1
            f = ForceOf(res, h, EYL_ENV, CStr(sd))
            out(i, c) = Round(-f(0), 2)                ' compression +: Min from (max), Mak from (min)
            rw(r, 1) = h(0): rw(r, 2) = EYL_ENV & "(" & sd & ")": rw(r, 3) = f(6): rw(r, 4) = f(0)
            For j = 1 To 5: rw(r, 4 + j) = f(j): Next j
        Next sd
        If i = 1 Or out(i, 7) < mn Then mn = out(i, 7)
        If i = 1 Or out(i, 8) > mx Then mx = out(i, 8)
    Next i
    Application.ScreenUpdating = False
    EylFrame uc
    Set tbl = McAnchor(uc, "M_KAZIK_EYL", "Y8:AF1007"): Set raw = McAnchor(uc, "M_KAZIK_EYL_HAM", "AH8:AP2007")
    tbl.ClearContents
    raw.ClearContents
    tbl.Resize(n).Value = out
    raw.Resize(2 * n).Value = rw
    McAnchor(uc, "M_KAZIK_EYL_DAMGA", "Z2").Value = stamp
    McAnchor(uc, "M_KAZIK_EYL_ADET", "Z3").Value = n
    McAnchor(uc, "M_KAZIK_EYL_KAYNAK", "Z4").Value = src
    Application.Calculate
    Application.ScreenUpdating = True
    EylWrite = SH_UC & ": Eylemsizlik of " & n & " piles, Min " & mn & " / Mak " & mx & " kN (compression +), durum " & CellTxt(McAnchor(uc, "M_KAZIK_EYL_DURUM", "Z5").Value) & "." & vbCrLf
End Function

' heads index per KA pile row: the pile table (x across, y along) turned by rotDeg and shifted must lie on the model heads
' within EYL_TOL, every pile once; another count or another layout stops
Private Function EylMatch(v As Variant, ByVal n As Long, heads As Collection, ByVal rotDeg As Double) As Variant
    Dim px() As Double, py() As Double, hx() As Double, hy() As Double, mp() As Long, used() As Boolean, i As Long, j As Long, c As Double, s As Double, h As Variant
    Dim ax As Double, ay As Double, bx As Double, by As Double, best As Double, d As Double, jb As Long, worst As Double, iw As Long
    If heads.Count <> n Then Err.Raise vbObjectError + 62, , "The open model has " & heads.Count & " piles, " & SH_UC & " holds " & n & ": the layouts must be the same (read the abutment model again when its piles changed). Nothing was written."
    ReDim px(1 To n): ReDim py(1 To n): ReDim hx(1 To n): ReDim hy(1 To n): ReDim mp(1 To n): ReDim used(1 To n)
    c = Cos(rotDeg * BR_PI / 180#): s = Sin(rotDeg * BR_PI / 180#)
    For i = 1 To n
        px(i) = c * NumOr0(v(i, 4)) - s * NumOr0(v(i, 5)): py(i) = s * NumOr0(v(i, 4)) + c * NumOr0(v(i, 5))
        h = heads(i)
        hx(i) = h(2): hy(i) = h(3)
        ax = ax + px(i) / n: ay = ay + py(i) / n: bx = bx + hx(i) / n: by = by + hy(i) / n
    Next i
    iw = 1
    For i = 1 To n
        best = -1: jb = 0
        For j = 1 To n
            If Not used(j) Then
                d = Sqr((px(i) - ax - hx(j) + bx) ^ 2 + (py(i) - ay - hy(j) + by) ^ 2)
                If best < 0 Or d < best Then best = d: jb = j
            End If
        Next j
        used(jb) = True: mp(i) = jb
        If best > worst Then worst = best: iw = i
    Next i
    If worst > EYL_TOL Then Err.Raise vbObjectError + 62, , "The pile layout of the open model is not that of " & SH_UC & ": KA element " & v(iw, 2) & " has no pile within " & EYL_TOL & " m (nearest " & Format$(worst, "0.000") & _
        " m, after moving one group onto the other" & IIf(rotDeg = 0, "", ", turned by " & Format$(rotDeg, "0.00") & " deg") & "). An own model must use the axes of the KA model (x across, y along the bridge). Nothing was written."
    EylMatch = mp
End Function

' abutment of this workbook: KA_SECIM A1 / A2
Private Function EylSide(wb As Workbook) As Long
    Dim nm As Name, t As String
    Set nm = WbName(wb, "KA_SECIM")
    If Not nm Is Nothing Then t = UCase$(CellTxt(nm.RefersToRange.Cells(1, 1).Value))
    If t <> "A1" And t <> "A2" Then Err.Raise vbObjectError + 63, , "KA_SECIM of this workbook is '" & t & "', not A1 or A2: the abutment of the bridge model is not known."
    EylSide = CLng(Mid$(t, 2))
End Function

' elements of a structure group as dictionary keys; Nothing when the group is missing or empty
Private Function EylGroup(gr As Object, ByVal nm As String) As Object
    Dim k As Variant, d As Object, e As Variant, el As Variant
    If gr Is Nothing Then Exit Function
    For Each k In gr.keys
        If StrComp(CStr(gr(k)("NAME")), nm, vbTextCompare) = 0 Then
            If Not gr(k).Exists("E_LIST") Then Exit Function
            el = gr(k)("E_LIST")
            If Not IsArray(el) Then Exit Function
            Set d = CreateObject("Scripting.Dictionary")
            For Each e In el
                d(CStr(CLng(NumOr0(e)))) = True
            Next e
            If d.Count > 0 Then Set EylGroup = d
            Exit Function
        End If
    Next k
End Function

' own model: the piles of group KAZIK, else of SG_KA_KAZIK
Private Function EylGroupHeads(ByRef src As String) As Collection
    Dim gr As Object, ev As Object, nd As Object, els As Object, nm As String
    Set gr = TableGet("GRUP"): Set ev = TableGet("ELEM"): Set nd = TableGet("NODE")
    If ev Is Nothing Or nd Is Nothing Then Err.Raise vbObjectError + 7, , "Elements or nodes could not be read."
    nm = PILE_GROUP
    Set els = EylGroup(gr, nm)
    If els Is Nothing Then nm = EYL_GROUP: Set els = EylGroup(gr, nm)
    If els Is Nothing Then Err.Raise vbObjectError + 7, , "The open model has no structure group " & PILE_GROUP & " or " & EYL_GROUP & " with elements: make one with the abutment piles, or choose the third entry of the field Kaziklar."
    Set EylGroupHeads = ChainHeads(els, ev, nd, nm, False)
    src = "structure group " & nm & ", head = upper end"
End Function

' bridge model: the piles of abutment side in SG_KA_KAZIK (both abutments are in it). The heads fall into one or two
' clusters (EYL_GAP apart); A1 lies before the middle of the model along the chord, A2 after it. rotDeg = the turn from
' the KA axes (x across, y toward the span) to the bridge axes: y = +chord at A1, -chord at A2 (MIDAS_KOPRU KgPlace);
' the chord angle is -ANGLE of the pile elements
Private Function EylBridgeHeads(ByVal side As Long, ByRef rotDeg As Double, ByRef src As String) As Collection
    Dim gr As Object, ev As Object, nd As Object, els As Object, hd As Collection, cl() As Long, n As Long, i As Long, j As Long, nc As Long, grew As Boolean, x() As Double, y() As Double, el() As Long
    Dim k As Variant, h As Variant, mx As Double, my As Double, m As Long, phi As Double, q As Long, cx As Double, cy As Double, cn As Long, t As Double, got As Long, out As Collection, a As Double
    Set gr = TableGet("GRUP"): Set ev = TableGet("ELEM"): Set nd = TableGet("NODE")
    If ev Is Nothing Or nd Is Nothing Then Err.Raise vbObjectError + 7, , "Elements or nodes could not be read."
    Set els = EylGroup(gr, EYL_GROUP)
    If els Is Nothing Then Err.Raise vbObjectError + 64, , "The open bridge model has no abutment piles (structure group " & EYL_GROUP & "): build it with Kenar ayak = Kazikli model."
    Set hd = ChainHeads(els, ev, nd, EYL_GROUP, False)
    n = hd.Count
    ReDim cl(1 To n): ReDim x(1 To n): ReDim y(1 To n): ReDim el(1 To n)
    For i = 1 To n
        h = hd(i): el(i) = h(0): x(i) = h(2): y(i) = h(3)
    Next i
    For i = 1 To n
        If cl(i) = 0 Then
            nc = nc + 1: cl(i) = nc
            Do
                grew = False
                For j = 1 To n
                    If cl(j) = 0 Then
                        For q = 1 To n
                            If cl(q) = nc And Sqr((x(j) - x(q)) ^ 2 + (y(j) - y(q)) ^ 2) < EYL_GAP Then cl(j) = nc: grew = True: Exit For
                        Next q
                    End If
                Next j
            Loop While grew
        End If
    Next i
    If nc > 2 Then Err.Raise vbObjectError + 64, , "The piles of " & EYL_GROUP & " form " & nc & " groups, at most 2 abutments are expected."
    For Each k In nd.keys
        mx = mx + NodeC(nd, CLng(k), "X"): my = my + NodeC(nd, CLng(k), "Y"): m = m + 1
    Next k
    mx = mx / m: my = my / m
    For q = 1 To nc
        cx = 0: cy = 0: cn = 0: phi = 0
        For i = 1 To n
            If cl(i) = q Then
                a = -BrAngle(ev, el(i))
                If cn = 0 Then phi = a
                If Abs(a - phi) > BR_ANG_TOL Then Err.Raise vbObjectError + 64, , "The abutment piles have different element angles (" & -phi & " / " & -a & " deg)."
                cx = cx + x(i): cy = cy + y(i): cn = cn + 1
            End If
        Next i
        t = (cx / cn - mx) * Cos(phi * BR_PI / 180#) + (cy / cn - my) * Sin(phi * BR_PI / 180#)
        If (side = 1 And t < 0) Or (side = 2 And t > 0) Then
            If got > 0 Then Err.Raise vbObjectError + 64, , "Two pile groups of " & EYL_GROUP & " lie at the A" & side & " end of the bridge model."
            got = q
            rotDeg = phi - 90# + IIf(side = 2, 180#, 0#)
        End If
    Next q
    If got = 0 Then Err.Raise vbObjectError + 64, , "The open bridge model has no piled abutment A" & side & " (it is fixed there): build it with the KA file of A" & side & " pulled."
    Set out = New Collection
    For i = 1 To n
        If cl(i) = got Then out.Add hd(i)
    Next i
    src = "bridge model, structure group " & EYL_GROUP & ", abutment A" & side & ", head = upper end"
    Set EylBridgeHeads = out
End Function

' the members of ENV_DEP_Y with their cases and factors; static earthquake cases used with one sign only are named
Private Function EylMembers(lc As Object) As String
    Dim k As Variant, it As Variant, byNm As Object, s As String, nMem As Long, m As String, st As Object, eq As Object, sg As Object, nm As String, nRs As Long, one As String
    Set byNm = CreateObject("Scripting.Dictionary"): byNm.CompareMode = vbTextCompare
    For Each k In lc.keys
        Set byNm(CStr(lc(k)("NAME"))) = lc(k)
    Next k
    Set eq = CreateObject("Scripting.Dictionary"): eq.CompareMode = vbTextCompare
    Set sg = CreateObject("Scripting.Dictionary"): sg.CompareMode = vbTextCompare
    Set st = TableGet("STLD")
    If Not st Is Nothing Then
        For Each k In st.keys
            If UCase$(CStr(st(k)("TYPE"))) = "E" Then eq(CStr(st(k)("NAME"))) = True
        Next k
    End If
    If CLng(NumOr0(byNm(EYL_ENV)("iTYPE"))) <> 1 Then s = "  WARNING: " & EYL_ENV & " is not of type Envelope." & vbCrLf
    For Each it In byNm(EYL_ENV)("vCOMB")
        nMem = nMem + 1: m = ""
        nm = CStr(it("LCNAME"))
        If CStr(it("ANAL")) = "CB" And byNm.Exists(nm) Then
            EylItems byNm(nm)("vCOMB"), eq, sg, nRs, m
        Else
            EylItems Array(it), eq, sg, nRs, m
        End If
        s = s & "  " & nm & ": " & m & vbCrLf
    Next it
    For Each k In sg.keys
        If InStr(sg(k), "+") = 0 Or InStr(sg(k), "-") = 0 Then one = one & IIf(one = "", "", ", ") & k
    Next k
    s = EYL_ENV & ": " & nMem & " members" & vbCrLf & s
    If nRs = 0 Then s = s & "  NOTE: no response-spectrum case in these combinations." & vbCrLf
    If one <> "" Then s = s & "  CHECK: static earthquake case(s) with one sign only: " & one & " (right for an earth pressure toward the span; inertia and seat loads across the bridge need both signs)." & vbCrLf
    EylMembers = s
End Function

Private Sub EylItems(ByVal v As Variant, eq As Object, sg As Object, ByRef nRs As Long, ByRef m As String)
    Dim it As Variant, nm As String, f As Double
    For Each it In v
        nm = CStr(it("LCNAME")): f = NumOr0(it("FACTOR"))
        m = m & IIf(m = "", "", " + ") & Trim$(Str$(f)) & " " & nm
        If CStr(it("ANAL")) = "RS" Then nRs = nRs + 1
        If CStr(it("ANAL")) = "ST" And eq.Exists(nm) Then sg(nm) = sg(nm) & IIf(f < 0, "-", "+")
    Next it
End Sub

' ============================================================================
'  KINEMATIK: pile-head forces of the kinematic pushes (TKDY 7.4, KKZE-B) from the file of MIDAS_KINEMATIK step 2 into
'  KAZIK_UC_KIN of the second phase abutment workbook, owner 2026-12-18 (abutment-second-phase-plan.md S11-S14).
' ============================================================================
Public Sub MIDAS_KAZIK_KIN_RUN(ByVal reportFile As String, ByVal kinFile As String, Optional ByVal planOnly As Boolean = False, Optional ByVal grp As Long = 0)
    mScripted = True
    WriteText reportFile, RunKin(planOnly, kinFile, grp)
End Sub

Private Function RunKin(ByVal planOnly As Boolean, ByVal fn As String, Optional ByVal grp As Long = 0) As String
    Dim nF As Long
    Dim wb As Workbook, ks As Worksheet, uc As Worksheet, kt As Range, v As Variant, n As Long, t As String, txt As String, ln As Variant, stamp As String
    Dim f As Variant, i As Long, r As Long, d As Object, k As String, dirs As Object, dd As Variant, miss As String, extra As String, inKa As Object
    Dim out() As Variant, outG() As Variant, kg As Range, info As String, sumN As Object, nDir As Object, c As Long, e As Long, ans As Variant, pathNow As String
    On Error GoTo Fail
    mLog = ""
    Set wb = ThisWorkbook
    If GroupMode(wb) Then RunKin = RunKinGroup(planOnly, fn, grp): Exit Function
    t = TemelTipi(wb)
    If Len(t) > 0 And t <> "KAZIKLI" Then RunKin = "STOPPED: the foundation type is " & t & ", not KAZIKLI: the pile sheets are hidden, nothing was read.": Exit Function
    Set ks = SheetOf(wb, SH_KIN)
    If ks Is Nothing Then Err.Raise vbObjectError + 70, , "This workbook has no sheet " & SH_KIN & ": Kinematik is read into the second phase abutment workbook only."
    Set kt = McAnchor(ks, "M_KIN_TABLO", "B3:K2016")
    If kt.Columns.Count <> 10 Or kt.Rows.Count < KIN_ROWS Or kt.Row < 2 Then Err.Raise vbObjectError + 70, , "Name M_KIN_TABLO must be 10 columns and " & KIN_ROWS & " rows, below its header row."
    If CStr(kt.Cells(0, 1).Value) <> "Elem" Or CStr(kt.Cells(0, 2).Value) <> "Load" Or CStr(kt.Cells(0, 3).Value) <> "Part" Or Left$(CStr(kt.Cells(0, 4).Value), 5) <> "Axial" Then
        Err.Raise vbObjectError + 70, , SH_KIN & ": the header above M_KIN_TABLO is not the layout Elem / Load / Part / Axial; nothing was read."
    End If
    If WbName(wb, "M_KIN_OLU") Is Nothing Then Err.Raise vbObjectError + 70, , "Name M_KIN_OLU is missing: this workbook is older than the dead load columns of " & SH_KIN & " (2026-12-22); nothing was read."
    Set kg = McAnchor(ks, "M_KIN_OLU", "S3:W2016")
    If kg.Columns.Count <> 5 Or kg.Rows.Count <> kt.Rows.Count Or kg.Row <> kt.Row Then Err.Raise vbObjectError + 70, , "Name M_KIN_OLU must be 5 columns beside the rows of M_KIN_TABLO."
    Set uc = SheetOf(wb, SH_UC)
    If uc Is Nothing Then Err.Raise vbObjectError + 70, , "This workbook has no sheet " & SH_UC & "."
    CheckUcLayout uc
    n = CLng(NumOr0(McAnchor(uc, "M_KAZIK_ADET", "B3").Value))
    If n < 1 Then Err.Raise vbObjectError + 70, , SH_UC & " holds no piles yet: read the abutment model first (Okunacak tesir = Kenar ayak modeli); the kinematic rows follow its piles."
    v = McAnchor(uc, "M_KAZIK_TABLO", "A8:M1007").Resize(n).Value

    ' ---- the file ----
    If fn = "" Then
        pathNow = CurDir$
        On Error Resume Next
        If Len(Dir$(wb.Path & "\KKZE", vbDirectory)) > 0 Then ChDrive Left$(wb.Path, 1): ChDir wb.Path & "\KKZE"
        On Error GoTo Fail
        ans = AppFile(U("Kinematik kaz\u0131k ba\u015F\u0131 kuvvetleri (MIDAS_KINEMATIK 2. ad\u0131m)"), "kuvvet_*.csv", wb.Path & "\KKZE", "")
        If ans = "?" Then ans = Application.GetOpenFilename("Kinematik kuvvet dosyasi (kuvvet_*.csv),*.csv", , U("Kinematik kaz\u0131k ba\u015F\u0131 kuvvetleri (MIDAS_KINEMATIK 2. ad\u0131m)"))
        If VarType(ans) = vbString Then If ans = "" Then ans = False
        On Error Resume Next
        ChDrive Left$(pathNow, 1): ChDir pathNow
        On Error GoTo Fail
        If VarType(ans) = vbBoolean Then RunKin = "STOPPED: no file chosen, nothing was read.": Exit Function
        fn = CStr(ans)
    End If
    If Len(Dir$(fn)) = 0 Then Err.Raise vbObjectError + 71, , "File not found: " & fn
    txt = Replace(ReadUtf8(fn), vbCr, "")
    ln = Split(txt, vbLf)
    If UBound(ln) < 2 Then Err.Raise vbObjectError + 71, , fn & ": no rows."
    KinHeadCheck fn, ln(0), ln(1)
    stamp = Mid$(ln(0), 3)
    If InStr(1, stamp, "route=grid", vbTextCompare) > 0 Then Err.Raise vbObjectError + 71, , fn & " comes from the typed grid route: its elements are renumbered and cannot be matched to " & SH_UC & "."
    If InStr(1, stamp, "axes=pier", vbTextCompare) > 0 Then Err.Raise vbObjectError + 71, , fn & " holds the piers of a pier group (the bridge model), not this abutment."
    nF = UBound(Split(ln(1), ";"))                        ' pier and pile No are not used here: the match is by element
    Set d = CreateObject("Scripting.Dictionary"): Set dirs = CreateObject("Scripting.Dictionary")
    Set sumN = CreateObject("Scripting.Dictionary"): Set nDir = CreateObject("Scripting.Dictionary")
    For i = 2 To UBound(ln)
        If Len(Trim$(ln(i))) > 0 Then
            f = Split(ln(i), ";")
            If UBound(f) <> nF Then Err.Raise vbObjectError + 71, , fn & " line " & i + 1 & ": " & UBound(f) + 1 & " fields, " & nF + 1 & " expected."
            If f(1) <> "X" And f(1) <> "Y" Then Err.Raise vbObjectError + 71, , fn & " line " & i + 1 & ": push '" & f(1) & "', X or Y expected."
            If Not AllDigits(f(2)) Then Err.Raise vbObjectError + 71, , fn & " line " & i + 1 & ": element '" & f(2) & "' is not a number."
            For Each dd In Array(7, 8, 9, 11, 12, 13, 17, 18, 19, 20)
                If Not KinIsNum(f(dd)) Then Err.Raise vbObjectError + 71, , fn & " line " & i + 1 & ": '" & f(dd) & "' in column " & Split(ln(1), ";")(dd) & " is not a number."
            Next dd
            k = CLng(f(2)) & "|" & f(1)
            If d.Exists(k) Then Err.Raise vbObjectError + 71, , fn & ": element " & f(2) & " push " & f(1) & " is in the file twice."
            d(k) = f: dirs(f(1)) = True
            sumN(f(1)) = sumN(f(1)) + Val(f(7)): nDir(f(1)) = nDir(f(1)) + 1
        End If
    Next i
    If d.Count = 0 Then Err.Raise vbObjectError + 71, , fn & ": no pile rows."

    ' ---- the match: every KAZIK_UC pile for each push, and nothing else ----
    Set inKa = CreateObject("Scripting.Dictionary")
    For i = 1 To n
        e = CLng(NumOr0(v(i, 2)))
        inKa(CStr(e)) = True
        For Each dd In dirs.Keys
            If Not d.Exists(e & "|" & dd) Then miss = miss & IIf(miss = "", "", ", ") & e & " " & dd
        Next dd
    Next i
    For Each dd In d.Keys
        If Not inKa.Exists(Split(dd, "|")(0)) Then extra = extra & IIf(extra = "", "", ", ") & Replace(dd, "|", " ")
    Next dd
    If miss <> "" Or extra <> "" Then Err.Raise vbObjectError + 72, , "The file's piles are not those of " & SH_UC & " (" & n & " piles, matched by element number). " & _
        IIf(miss = "", "", "Missing in the file: " & Left$(miss, 300) & ". ") & IIf(extra = "", "", "Not in " & SH_UC & ": " & Left$(extra, 300) & ". ") & _
        "Run step 2 of MIDAS_KINEMATIK on a snapshot of the model whose piles " & SH_UC & " holds."

    info = "File: " & fn & vbCrLf & "Stamp: " & stamp & vbCrLf & "Piles: " & n & " of " & n & " matched by element number; pushes:"
    For Each dd In Array("Y", "X")
        If dirs.Exists(dd) Then info = info & " " & dd & " (" & nDir(dd) & " piles, sum of axial increments " & Format$(sumN(dd), "0.0") & " kN)"
    Next dd
    info = info & vbCrLf
    info = info & "Written: " & SH_KIN & " B3:K (B:J = push minus the DL state, K = DL + kinematic axial) and M_KIN_OLU (DL state: axial, shears, moments), MIDAS signs." & vbCrLf
    If planOnly Then RunKin = "PLAN (nothing written). " & info & mLog: Exit Function
    If Not mScripted Then
        If UiMsg(info & vbCrLf & "Only " & SH_KIN & " (M_KIN_TABLO, M_KIN_OLU) is written. Continue?", vbOKCancel + vbQuestion, MSG_TITLE) <> vbOK Then RunKin = "STOPPED: nothing was written.": Exit Function
    End If

    ' ---- write: per pile Y then X, in the order of KAZIK_UC ----
    ReDim out(1 To 2 * n, 1 To 10): ReDim outG(1 To 2 * n, 1 To 5)
    r = 0
    For i = 1 To n
        e = CLng(NumOr0(v(i, 2)))
        For Each dd In Array("Y", "X")
            If d.Exists(e & "|" & dd) Then
                f = d(e & "|" & dd)
                r = r + 1
                out(r, 1) = e: out(r, 2) = dd: out(r, 3) = f(4)
                For c = 0 To 5
                    out(r, 4 + c) = Val(f(7 + c))
                Next c
                out(r, 10) = Val(f(14))
                outG(r, 1) = Val(f(13))
                For c = 0 To 3
                    outG(r, 2 + c) = Val(f(17 + c))
                Next c
            End If
        Next dd
    Next i
    If r > KIN_ROWS Then Err.Raise vbObjectError + 73, , r & " rows, " & SH_KIN & " holds " & KIN_ROWS & "."
    Application.ScreenUpdating = False
    kt.Resize(KIN_ROWS, 10).ClearContents
    kt.Cells(1, 1).Resize(r, 10).Value = out
    kg.ClearContents
    kg.Cells(1, 1).Resize(r, 5).Value = outG
    McAnchor(ks, "M_KIN_DAMGA", "L1").Value = "Kinematik: " & Mid$(fn, InStrRev(fn, "\") + 1) & " | " & stamp & " | okundu " & Format$(Now, "yyyy-mm-dd hh:nn")
    Application.ScreenUpdating = True
    RunKin = "Done. " & info & r & " rows written." & vbCrLf & mLog
    Exit Function
Fail:
    Application.ScreenUpdating = True
    RunKin = "STOPPED: " & Err.Description & IIf(Len(mLog) > 0, vbCrLf & mLog, "")
End Function

' group mode: kuvvet_<group>.csv of a pier group into M_KIN_TABLO of the group's data sheet (header of this module);
' everything is checked before the first cell is written
Private Function RunKinGroup(ByVal planOnly As Boolean, ByVal fn As String, ByVal grp As Long) As String
    Dim wb As Workbook, ds As Worksheet, kt As Range, k As Long, piers As Collection, ty As String, p As Variant, pk As String
    Dim ln As Variant, stamp As String, f As Variant, i As Long, r As Long, c As Long, j As Long, w As String, key As String, x As Variant
    Dim rowsOf As Object, nosOf As Object, q As Object, want As Object, n As Long, n1 As Long, e As Long, nOfAll As Long, stP As Object
    Dim miss As String, extra As String, cnts As String, uneven As Boolean, a As Double, b As Double, tol As Double, info As String
    Dim fx As Variant, fy As Variant, f1 As Variant, out() As Variant, outG() As Variant, kg As Range, sumX As Double, sumY As Double, sumG As Double, nGrid As Long, nOff As Long
    On Error GoTo Fail
    mLog = ""
    Set wb = ThisWorkbook
    If UCase$(KinLevel(wb)) <> LEVEL_2 Then Err.Raise vbObjectError + 70, , "Kinematik is read into second phase workbooks only (" & N_LEVEL & " = " & LEVEL_2 & "); here it is " & IIf(KinLevel(wb) = "", "empty or missing", KinLevel(wb)) & ": nothing was read."
    k = PickGroup(wb, grp)
    If k = 0 Then RunKinGroup = "STOPPED: no group chosen, nothing was read.": Exit Function
    Set piers = GroupPiers(wb, k, ty)
    If piers.Count = 0 Then RunKinGroup = "STOPPED: group " & k & " has no pier in the pier table (" & N_GROUP & "): nothing was read.": Exit Function
    If ty <> TYPE_PILED Then RunKinGroup = "STOPPED: the foundation type of group " & k & " is " & ty & ", not " & TYPE_PILED & ": it has no piles, nothing was read.": Exit Function
    Set ds = GroupDataSheet(wb, k)
    Set kt = NeedRange(ds, "M_KIN_TABLO", KIN_COLS, 1)
    Set kg = NeedRange(ds, "M_KIN_OLU", 4, 1)
    If kg.Rows.Count <> kt.Rows.Count Or kg.Row <> kt.Row Then Err.Raise vbObjectError + 70, , ds.Name & ": M_KIN_OLU must have the rows of M_KIN_TABLO."
    NeedRange ds, "M_KIN_DAMGA", 0, 1
    NeedRange ds, "M_KIN_ADET", 0, 1
    If kt.Row < 2 Then Err.Raise vbObjectError + 70, , ds.Name & ": M_KIN_TABLO needs its header row above it."
    If CellTxt(kt.Cells(0, 1).Value) <> "Ayak" Or CellTxt(kt.Cells(0, 2).Value) <> "No" Then Err.Raise vbObjectError + 70, , ds.Name & ": the header above M_KIN_TABLO does not start with Ayak / No; nothing was read."

    ' ---- the file ----
    If fn = "" Then
        fn = KinAskFile(wb)
        If fn = "" Then RunKinGroup = "STOPPED: no file chosen, nothing was read.": Exit Function
    End If
    If Len(Dir$(fn)) = 0 Then Err.Raise vbObjectError + 71, , "File not found: " & fn
    ln = Split(Replace(ReadUtf8(fn), vbCr, ""), vbLf)
    If UBound(ln) < 2 Then Err.Raise vbObjectError + 71, , fn & ": no rows."
    KinHeadCheck fn, ln(0), ln(1)
    stamp = Mid$(ln(0), 3)
    If StrComp(KinField(stamp, "route"), "grid", vbTextCompare) = 0 Then Err.Raise vbObjectError + 71, , fn & " comes from the typed grid route (route=grid), not from the piers of the bridge model."
    If StrComp(KinField(stamp, "axes"), "pier", vbTextCompare) <> 0 Then Err.Raise vbObjectError + 71, , fn & " is not the file of a pier group: its stamp has axes=" & KinField(stamp, "axes") & ", axes=pier expected."
    Set stP = PierSet(KinField(stamp, "piers"))
    w = KinField(stamp, "of")
    If Not AllDigits(w) Then Err.Raise vbObjectError + 71, , fn & ": the stamp does not say how many piers the group has (of=" & w & ")."
    nOfAll = CLng(w)
    If stP.Count < nOfAll Then Err.Raise vbObjectError + 71, , fn & " is not complete: " & stP.Count & " of " & nOfAll & " piers are finished (" & KinField(stamp, "piers") & "). Run step 2 of MIDAS_KINEMATIK for the others first."

    Set rowsOf = CreateObject("Scripting.Dictionary"): Set nosOf = CreateObject("Scripting.Dictionary")
    For i = 2 To UBound(ln)
        If Len(Trim$(ln(i))) > 0 Then
            w = fn & " line " & i + 1 & ": "
            f = Split(ln(i), ";")
            If UBound(f) <> 20 Then Err.Raise vbObjectError + 71, , w & UBound(f) + 1 & " fields, 21 expected."
            If f(1) <> "X" And f(1) <> "Y" Then Err.Raise vbObjectError + 71, , w & "push '" & f(1) & "', X or Y expected."
            pk = UCase$(Trim$(f(15)))
            If pk = "" Then Err.Raise vbObjectError + 71, , w & "no pier name."
            If Not AllDigits(f(16)) Then Err.Raise vbObjectError + 71, , w & "pile No '" & f(16) & "' is not a number."
            For Each x In Array(5, 6, 7, 8, 9, 11, 12, 13, 17, 18, 19, 20)
                If Not KinIsNum(f(x)) Then Err.Raise vbObjectError + 71, , w & "'" & f(x) & "' in column " & Split(ln(1), ";")(x) & " is not a number."
            Next x
            e = CLng(f(16))
            key = pk & "|" & e & "|" & f(1)
            If rowsOf.Exists(key) Then Err.Raise vbObjectError + 71, , fn & ": pier " & f(15) & " pile " & e & " push " & f(1) & " is in the file twice."
            rowsOf(key) = f
            If Not nosOf.Exists(pk) Then nosOf.Add pk, CreateObject("Scripting.Dictionary")
            Set q = nosOf(pk)
            q(e) = True
        End If
    Next i
    If rowsOf.Count = 0 Then Err.Raise vbObjectError + 71, , fn & ": no pile rows."

    ' ---- the piers: those of the group, each with rows, and nothing else ----
    Set want = CreateObject("Scripting.Dictionary")
    For Each p In piers
        want(UCase$(CStr(p))) = True
        If Not nosOf.Exists(UCase$(CStr(p))) Then miss = miss & IIf(miss = "", "", ", ") & p
    Next p
    For Each x In nosOf.keys
        If Not want.Exists(x) Then extra = extra & IIf(extra = "", "", ", ") & x
    Next x
    For Each x In stP.keys
        If Not want.Exists(x) And Not nosOf.Exists(x) Then extra = extra & IIf(extra = "", "", ", ") & x
    Next x
    If miss <> "" Or extra <> "" Then Err.Raise vbObjectError + 72, , "The file's piers are not those of group " & k & " (" & JoinColl(piers) & "). " & _
        IIf(miss = "", "", "Missing in the file: " & Left$(miss, 300) & ".") & IIf(extra = "", "", IIf(miss = "", "", " ") & "Not in the group: " & Left$(extra, 300) & ".")

    ' ---- the piles of each pier: No 1..n, both pushes, the same n (one footing for the group), one N_DL ----
    For Each p In piers
        pk = UCase$(CStr(p))
        Set q = nosOf(pk)
        n = q.Count
        For e = 1 To n
            If Not q.Exists(e) Then Err.Raise vbObjectError + 72, , "The " & n & " piles of pier " & p & " in the file are not numbered 1.." & n & " (No " & e & " is missing)."
        Next e
        If n1 = 0 Then n1 = n
        If n <> n1 Then uneven = True
        cnts = cnts & IIf(cnts = "", "", ", ") & p & " " & n
        For e = 1 To n
            For Each x In Array("X", "Y")
                If Not rowsOf.Exists(pk & "|" & e & "|" & x) Then miss = miss & IIf(miss = "", "", ", ") & p & " No " & e & " " & x
            Next x
        Next e
    Next p
    If miss <> "" Then Err.Raise vbObjectError + 72, , "Piles without a push in the file (pier, No, push): " & Left$(miss, 300) & "."
    If uneven Then Err.Raise vbObjectError + 72, , "The piers of the file do not have the same number of piles (" & cnts & "): the piers of a group have the same footing."
    For Each p In piers
        pk = UCase$(CStr(p))
        For e = 1 To n1
            fx = rowsOf(pk & "|" & e & "|X"): fy = rowsOf(pk & "|" & e & "|Y")
            For Each x In Array(13, 17, 18, 19, 20)
                a = Val(fx(x)): b = Val(fy(x))
                tol = KIN_DL_PART * IIf(Abs(a) > Abs(b), Abs(a), Abs(b))
                If tol < KIN_DL_KN Then tol = KIN_DL_KN
                If Abs(a - b) > tol Then extra = extra & IIf(extra = "", "", ", ") & p & " No " & e & " " & Split(ln(1), ";")(x) & " (" & Format$(a, "0.0") & " / " & Format$(b, "0.0") & ")"
            Next x
            f1 = rowsOf(UCase$(CStr(piers(1))) & "|" & e & "|X")
            If Abs(Val(fx(5)) - Val(f1(5))) > EYL_TOL Or Abs(Val(fx(6)) - Val(f1(6))) > EYL_TOL Then nOff = nOff + 1
        Next e
    Next p
    If extra <> "" Then Err.Raise vbObjectError + 72, , "The dead load force of a pile is not the same in its X and Y rows: " & Left$(extra, 300) & "."
    If piers.Count * n1 > kt.Rows.Count Then Err.Raise vbObjectError + 73, , piers.Count * n1 & " rows (" & piers.Count & " piers x " & n1 & " piles), M_KIN_TABLO of " & ds.Name & " holds " & kt.Rows.Count & "."

    ' ---- the rows ----
    ReDim outG(1 To kt.Rows.Count, 1 To 4)
    ReDim out(1 To kt.Rows.Count, 1 To KIN_COLS)          ' the rows below the last pile stay Empty: they clear the old ones
    For Each p In piers
        For e = 1 To n1
            fx = rowsOf(UCase$(CStr(p)) & "|" & e & "|X"): fy = rowsOf(UCase$(CStr(p)) & "|" & e & "|Y")
            r = r + 1
            out(r, 1) = CStr(p): out(r, 2) = e: out(r, 3) = Val(fx(5)): out(r, 4) = Val(fx(6)): out(r, 5) = 0 - Val(fx(13))
            For j = 0 To 1
                f = IIf(j = 0, fx, fy)
                c = 6 + 5 * j
                out(r, c) = 0 - Val(f(7)): out(r, c + 1) = Val(f(8)): out(r, c + 2) = Val(f(9)): out(r, c + 3) = Val(f(11)): out(r, c + 4) = Val(f(12))
            Next j
            For j = 0 To 3: outG(r, 1 + j) = Val(fx(17 + j)): Next j
            sumG = sumG + out(r, 5): sumX = sumX + out(r, 6): sumY = sumY + out(r, 11)
        Next e
    Next p

    info = "File: " & fn & vbCrLf & "Stamp: " & stamp & vbCrLf & "Group " & k & " (" & GroupName(wb, k) & "), data sheet " & ds.Name & vbCrLf & _
        "Piers: " & JoinColl(piers) & "; " & n1 & " piles each, " & r & " rows, matched by pier and pile No" & vbCrLf & _
        "Sums, compression +: N_DL " & Format$(sumG, "0.0") & ", push X " & Format$(sumX, "0.0") & ", push Y " & Format$(sumY, "0.0") & " kN" & vbCrLf
    nGrid = KinGrid(wb, k)
    If nGrid > 0 And nGrid <> n1 Then info = info & "  WARNING: " & N_NPX & " x " & N_NPY & " of group " & k & " = " & nGrid & " piles, the file has " & n1 & " per pier." & vbCrLf
    If nOff > 0 Then info = info & "  WARNING: " & nOff & " piles are not at the place of the same No of pier " & piers(1) & " (more than " & Format$(EYL_TOL * 100, "0") & " cm, each in its pier's axes)." & vbCrLf
    If planOnly Then RunKinGroup = "PLAN (nothing written). " & info & mLog: Exit Function
    If Not mScripted Then
        If UiMsg(info & vbCrLf & "The kinematic rows of " & ds.Name & " (M_KIN_TABLO) are replaced by these. Continue?", vbOKCancel + vbQuestion, MSG_TITLE) <> vbOK Then RunKinGroup = "STOPPED: nothing was written.": Exit Function
    End If

    ' ---- write ----
    Logp "Workbook: " & ds.Name & " and the report pages"
    Application.ScreenUpdating = False
    kt.Value = out
    kg.Value = outG
    SheetRangeOpt(ds, "M_KIN_ADET").Cells(1, 1).Value = r
    SheetRangeOpt(ds, "M_KIN_DAMGA").Cells(1, 1).Value = "Kinematik: " & Mid$(fn, InStrRev(fn, "\") + 1) & " | " & stamp & " | okundu " & Format$(Now, "yyyy-mm-dd hh:nn")
    Application.ScreenUpdating = True
    RunKinGroup = "Done. " & info & r & " rows written." & vbCrLf & GroupRefresh(wb) & mLog
    Exit Function
Fail:
    Application.ScreenUpdating = True
    RunKinGroup = "STOPPED: " & Err.Description & IIf(Len(mLog) > 0, vbCrLf & mLog, "")
End Function

' the file must hold the dead load shears and moments (2026-12-22a): without them the totals of TKDY 7.4.3 would look complete and are not
Private Sub KinHeadCheck(ByVal fn As String, ByVal l0 As String, ByVal l1 As String)
    If Left$(l0, 2) = "# " And l1 = KIN_HEAD & KIN_HEAD2 & KIN_HEAD3 Then
        If InStr(1, l0, "DL first=no", vbTextCompare) > 0 Then Err.Raise vbObjectError + 71, , fn & " has no dead load run (DL first=no). Run step 2 of MIDAS_KINEMATIK again; nothing was read."
    ElseIf Left$(l0, 2) = "# " And (l1 = KIN_HEAD Or l1 = KIN_HEAD & KIN_HEAD2) Then
        Err.Raise vbObjectError + 71, , fn & " was written by a MIDAS_KINEMATIK before 2026-12-22a: it has no dead load shears and moments (Vy_DL, Vz_DL, My_DL, Mz_DL). Run step 2 of MIDAS_KINEMATIK again; nothing was read."
    Else
        Err.Raise vbObjectError + 71, , fn & " is not a pile-head force file of MIDAS_KINEMATIK (stamp line and header " & KIN_HEAD & KIN_HEAD2 & KIN_HEAD3 & ")."
    End If
End Sub

' earthquake level of a foundation workbook (T_DEPREM_DUZEYI) as typed; "" when the name is missing
Private Function KinLevel(wb As Workbook) As String
    Dim nm As Name
    Set nm = WbName(wb, N_LEVEL)
    If nm Is Nothing Then Exit Function
    On Error Resume Next
    KinLevel = CellTxt(nm.RefersToRange.Cells(1, 1).Value)
    On Error GoTo 0
End Function

' value of one field of the stamp line 'model=..; kin=..; route=..'; "" when it is not there
Private Function KinField(ByVal stamp As String, ByVal fieldName As String) As String
    Dim x As Variant
    For Each x In Split(stamp, "; ")
        If StrComp(Left$(x, Len(fieldName) + 1), fieldName & "=", vbTextCompare) = 0 Then KinField = Trim$(Mid$(x, Len(fieldName) + 2)): Exit Function
    Next x
End Function

' a number as MIDAS_KINEMATIK writes it (decimal point); IsNumeric follows the Windows settings
Private Function KinIsNum(ByVal s As String) As Boolean
    KinIsNum = (s Like "*[0-9]*") And Not (s Like "*[!0-9.eE+-]*")
End Function

' piles of the footing of group k by the INPUT names T_KAZIK_ADET_X x _Y; 0 when they are missing or not whole numbers
Private Function KinGrid(wb As Workbook, ByVal k As Long) As Long
    Dim gt As Range, i As Long
    On Error GoTo Quit
    Set gt = NmRange(wb, N_GTAB)
    For i = 1 To gt.Rows.Count
        If BrWhole(gt.Cells(i, 1).Value) = k Then KinGrid = BrWhole(BrGrpCell(wb, gt, i, N_NPX).Value) * BrWhole(BrGrpCell(wb, gt, i, N_NPY).Value): Exit Function
    Next i
Quit:
End Function

' the kuvvet_*.csv file, asked as in RunKin (project input app or Excel window, folder KKZE first); "" = cancelled
Private Function KinAskFile(wb As Workbook) As String
    Dim v As Variant, pathNow As String
    pathNow = CurDir$
    On Error Resume Next
    If Len(Dir$(wb.Path & "\KKZE", vbDirectory)) > 0 Then ChDrive Left$(wb.Path, 1): ChDir wb.Path & "\KKZE"
    On Error GoTo 0
    v = AppFile(U("Kinematik kaz\u0131k ba\u015F\u0131 kuvvetleri (MIDAS_KINEMATIK 2. ad\u0131m)"), "kuvvet_*.csv", wb.Path & "\KKZE", "")
    If v = "?" Then v = Application.GetOpenFilename("Kinematik kuvvet dosyasi (kuvvet_*.csv),*.csv", , U("Kinematik kaz\u0131k ba\u015F\u0131 kuvvetleri (MIDAS_KINEMATIK 2. ad\u0131m)"))
    On Error Resume Next
    ChDrive Left$(pathNow, 1): ChDir pathNow
    On Error GoTo 0
    If VarType(v) = vbString Then KinAskFile = CStr(v)
End Function

' own model: what mass it declares. The amount is not judged (TKDY 7.3.1: cap, walls and backfill across the bridge)
Private Function EylMassInfo() As String
    Dim d As Object, k As Variant, sx As Double, sy As Double, sz As Double, n As Long, hasL As Boolean
    Set d = TableGet("NMAS")
    If Not d Is Nothing Then
        For Each k In d.keys
            n = n + 1
            If d(k).Exists("mX") Then sx = sx + NumOr0(d(k)("mX"))
            If d(k).Exists("mY") Then sy = sy + NumOr0(d(k)("mY"))
            If d(k).Exists("mZ") Then sz = sz + NumOr0(d(k)("mZ"))
        Next k
    End If
    Set d = TableGet("LTOM")
    If Not d Is Nothing Then hasL = (d.Count > 0)
    EylMassInfo = "Masses: " & n & " nodal masses, sum X " & Format$(sx, "0.0") & ", Y " & Format$(sy, "0.0") & ", Z " & Format$(sz, "0.0") & "; loads to masses: " & IIf(hasL, "yes", "no") & _
        " (the self-weight switch is not read). Across the bridge the model needs the cap, the walls and the backfill (TKDY 7.3.1): check the amount." & vbCrLf
    If n = 0 And Not hasL Then EylMassInfo = EylMassInfo & "  WARNING: no nodal mass and no loads to masses: the backfill mass is missing." & vbCrLf
End Function

' a file or folder chosen on the page of the project input app when the macro runs from there (PANEL.UiFile, called by
' name: an older PANEL has none); "?" = not from the app, the Excel window asks as always; "" = cancelled
Private Function AppFile(ByVal prompt As String, ByVal filt As String, Optional ByVal start As String = "", Optional ByVal want As String = "", Optional ByVal folder As Boolean = False) As String
    Dim v As Variant
    AppFile = "?"
    On Error Resume Next
    v = Application.Run("'" & Replace(ThisWorkbook.Name, "'", "''") & "'!PANEL.UiFile", prompt, filt, start, want, folder)
    If Err.Number = 0 Then
        If VarType(v) = vbString Then AppFile = v
    End If
End Function
