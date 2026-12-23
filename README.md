# craft-vba — community runtime development

A community fork of craft-vba extending the VBA language/interpreter, typed runtime
state and workbook-object bridge used by the matching GridCraft host.

**Current community milestone: v63. Status recorded: 23 December 2026.**
This README brings together work that was
previously kept in local source packages, patches and milestone notes, as well as
the later GitHub increments. It describes supported subsets and remaining gaps.
The v63 label is not the upstream application release or a compatibility percentage.

## Repositories and upstream contributions

| Repository | Responsibility | Community support |
| --- | --- | --- |
| [Matheus-TestUser1/gridcraft](https://github.com/Matheus-TestUser1/gridcraft) | Workbook/engine integration, object model, editor/debugger UI, forms and automation commands | [Issues](https://github.com/Matheus-TestUser1/gridcraft/issues) |
| [Matheus-TestUser1/craft-vba](https://github.com/Matheus-TestUser1/craft-vba) | VBA parsing/execution, types/state, intrinsics and host adapters | [Issues](https://github.com/Matheus-TestUser1/craft-vba/issues) |

This repository owns the interpreter/runtime. GridCraft owns the workbook engine, editor and interface. Upstream also carries other Craft-app adapters; the community evidence below focuses on the paired GridCraft work.
The repositories remain independent and should be built from corresponding milestones.
Community issues and contributions go to these forks; the goal is to improve and
validate the work, then integrate accepted changes into the original projects.

Upstream proposals: [GridCraft #5892](https://github.com/storytold/gridcraft/pull/5892)
and [craft-vba #4](https://github.com/sirmmo/craft-vba/pull/4).
The original maintainers decide review, acceptance and release policy.

- [What currently works](#what-currently-works)
- [Complete milestone history](#milestone-history-v1v63)
- [What remains](#what-remains)
- [Build and run](#build-and-run-the-paired-source)
- [Verification](#verification-and-platform-limits)
- [Contribution guide](docs/vba-contributing.md)

## What currently works

| Area | Current supported subset |
| --- | --- |
| Language | Procedures/properties, named/optional/ByRef/ParamArray calls, typed numeric/string/date/object values, arrays/UDTs, classes/interfaces and project-local events. |
| Runtime | Separate process, workbook consent, typed checkpoints, bounded execution, cooperative cancellation and DoEvents. Isolation is not an OS sandbox. |
| Strings, dates and formatting | Broad Format masks and regional profiles, StrConv subset, Date literals, targeted UTF-16 slicing/search/word fixes and raw byte-string operations. |
| Files and external adapters | Authorized text/Binary/Random I/O, Get/Put and locking; SQLite ADO subset, isolated Windows COM broker and limited verified native calls. |
| Workbooks and ranges | Scoped workbook/worksheet objects, data/formula reads/writes, navigation, multi-area/Names, supported copy/paste/find/sort/filter/structure and formatting. |
| Calculation and protection | Real calculation modes/scopes, sparse HasFormula, mixed Locked/FormulaHidden and native protection/undo/error/cancellation paths. |
| Worksheet functions | Aggregates, lookups/criteria/rounding subset; SumIfs, CountIfs, SumProduct and Text. A native formula function is not automatically exposed to VBA. |
| Tables and pivots | ListObjects and supported row/column/filter/totals operations; native PivotCaches/PivotTables/fields/items/calculated fields/refresh subset. |
| Graphics | Native charts/series, classic and supported advanced conditional formats, geometric shapes and horizontal text boxes. |
| Forms | Supported text/native UserForms, containers, modal/modeless scheduling, lifecycle/control events and list/binding subset. |
| Editor and debugger | Project tree/tabs, search, completion/signatures, object browser, draft recovery, breakpoints/stepping, watches/Immediate and bounded stored-value inspection. |
| MCP and engine commands | Module create/read/update/delete/run and supported form/debugger operations, preserving trust/module restrictions and automation roots. |

See [the detailed feature inventory](docs/vba-community-status.md) for exact boundaries,
examples, resource budgets and unsupported/stub APIs. Earlier milestones contributed
to this current implementation; a historical “missing” statement may have been fixed
by a later row below.

## Milestone history: v1–v63

The work through v58 was developed locally and later imported into the appropriate
fork in a foundation commit. It was not 58 independent public GitHub releases.
The v59–v63 changes followed as repository increments; v61–v63 also spent time local
before publication. Older local binary packages/test reports are historical and do
not certify a new build. Documentation-only updates do not increment the milestone.

The first v1/v2 boundary could not be reconstructed, so that pair remains grouped.
The recovered early v3/v4/v9/v10 assignments are explained in the
[early history record](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/early-milestones.md). The later timeline is supported by retained
contracts and the newly archived local v31–v58 notes, including v55.1.

| Milestone | Added or changed from the preceding stage | Record |
| --- | --- | --- |
| v1–2 | Initial separate-process runtime/host prototype, basic VBA and text UserForms/events. The surviving record does not distinguish the individual v1/v2 changes. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/early-milestones.md) |
| v3 | Initial bounded binary MS-OFORMS discovery in vbaProject.bin, a six-control subset and preserved designer streams. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/early-milestones.md) |
| v4 | Module/Static state between events, modal/nested Show, cancellation/QueryClose, more text controls and basic cell formatting/clearing. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/early-milestones.md) |
| v5 | Project classes and properties, initialization/lifetime work, document events/code-name bindings and native Dictionary. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-classes-events.md) |
| v6 | Worksheet/form bindings: RowSource, ControlSource, ColumnHeads and editable/list-only ComboBox. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-bindings.md) |
| v7 | Native, explicitly authorized SQLite-backed ADO adapter and bounded database operations. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-ado.md) |
| v8 | Isolated Windows COM broker with approved activation/invocation and limited marshalling. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-com.md) |
| v9 | Initial workbench: Project Explorer, properties, source/form/output regions, draft preservation and save-conflict guards. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/early-milestones.md) |
| v10 | Compact toolbar using original icons, maximized/restorable workbench and return to the worksheet. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/early-milestones.md) |
| v11 | Visual designer for the supported text UserForms: toolbox, control selection, move/resize, properties and local undo. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-designer.md) |
| v12 | Initial live source debugger: executable-line breakpoints, stepping, call stack/locals and parsed source navigation. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-debugger.md) |
| v13 | Typed UDT records/arrays, enum type names, GoSub/Return and structured Resume/error recovery. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-language.md) |
| v14 | Event/RaiseEvent/project WithEvents, Implements, fixed-length strings and six checked native kernel32 declarations. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-language-v14.md) |
| v15 | ByRef UDT-array aliasing, including unallocated arrays, nested forwarding and supported ReDim Preserve. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-udt-arrays.md) |
| v16 | Erase distinguishes fixed-array reset from dynamic-array release, preserving typed/record/fixed-string defaults. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-erase.md) |
| v17 | Binary/Random file I/O, typed Get/Put, Variant-held records/arrays and scoped array-storage leases. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-io-variant-arrays.md) |
| v18 | Hierarchical text Frame/MultiPage/Page controls and host-owned Controls/Pages collections. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-userform-containers.md) |
| v19 | Supported native binary form containers and an explicit bounded FRM/CFB-backed FRX import envelope. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-userform-containers.md) |
| v20 | Pure Watches, conditional/hit-count breakpoints, selected-frame inspection and explicit paused Immediate operations. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-debugger.md) |
| v21 | Cooperative CPU pause, break-on-error fault frames/retry and bounded Set Next Statement. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-debugger.md) |
| v22 | Contextual completion, searchable project Object Browser and expanded stored-value inspection. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-editor-v22.md) |
| v23 | Stored Mid/Mid$ assignment and bounded InStrRev, Replace and Split with argument/comparison handling. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-language-v23.md) |
| v24 | Parameter help, named/optional/ParamArray hints and chained/With completion improvements. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-editor-v24.md) |
| v25 | Exact scaled Currency representation/arithmetic, plus native saved-workbook editor-session recovery. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-language-v25.md) |
| v26 | Decimal Variant subtype and exact checked LongLong/LongPtr behavior on the supported target widths. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-language-v26.md) |
| v27 | Real IEEE binary32 Single storage, arithmetic/conversion rules, type reporting and persistence. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-language-v27.md) |
| v28 | Range Merge/UnMerge, MergeArea/MergeCells, WrapText and horizontal/vertical alignment. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-range-v28.md) |
| v29 | Find/SpecialCells, multi-area paths, sort/filter/copy/paste/structure/dimensions, workbook operations, worksheet functions and static type-character declarations. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-objects-language-v29.md) |
| v30 | BeforeSave/BeforeClose ordering and cancellation, plus broader document edit/save/close event integration. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-events-v30.md) |
| v31 | Union/Intersect, multi-area references, richer Address, defined Names and inspectable/clearable/reapplicable filters. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v31-objetos.md) |
| v32 | Native ListObjects/ListRows/ListColumns, creation/resize/delete/unlist, totals/filters and stable-reference checks. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v32-tabelas.md) |
| v33 | Byte integration and Font/Interior ColorIndex/Parent with mixed-format Null behavior. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v33.md) |
| v34 | Range Borders/Border collections, edge/internal/diagonal geometry, line/weight/color properties and persistent references. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v34.md) |
| v35 | Variant/Error and CVErr, typed preservation and supported worksheet-error mapping. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v35.md) |
| v36 | Variant overflow promotion, declared-type comparisons and three-valued Null logical operations. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v36.md) |
| v37 | IsNumeric(Date), stateful Randomize/Rnd and Gregorian DateAdd/DateDiff/DatePart. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v37.md) |
| v38 | LSet/RSet and computed On ... GoTo/GoSub, including the documented record-copy subset. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v38.md) |
| v39 | Initial StrConv subset and sequential Print # / Line Input # through authorized file channels. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v39.md) |
| v40 | PageSetup, preview/PDF print integration, custom workbook palette/ColorIndex and textual Rows/Columns selectors. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v40.md) |
| v41 | Multiple workbooks, scoped object references, Add/Open/Activate/Save/Close/ReadOnly and explicit cross-book Range.Copy. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v41.md) |
| v42 | Broader cross-workbook transfer/copy/move and event paths with transaction/reference handling. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v42.md) |
| v43 | Input #, Write #, Width # and real Open Shared/Lock access-sharing behavior. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v43.md) |
| v44 | Text-file regressions: non-destructive refused opens, symmetric process sharing, newline-preserving Width and rejected unterminated EOF fields. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v44.md) |
| v45 | First CallByName/GetObject source-stage increment; its original tests/build were explicitly unverified at that stage. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v45.md) |
| v46 | Expanded and validated dynamic Method/Get/Let/Set calls, indexed/reference assignment and authorized active/new/file GetObject paths. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v46.md) |
| v47 | Native ChartObjects/Chart/SeriesCollection/Series bridge, source data, titles/legend/types and stable session identities. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v47.md) |
| v48 | Lock/Unlock byte/record/whole-file ranges, cooperative host-process leases and Windows native lock wrappers. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v48.md) |
| v49 | Reconciled the VBA layer with GridCraft 0.20.0/upstream 894b418b; retained previous work and native palette/print/document fixes. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v49.md) |
| v50 | Broader regional StrConv, LCID/code-page selection and supported linguistic/width/script conversions. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v50.md) |
| v51 | Label validation and GoTo/GoSub/Resume across supported procedure blocks, retaining active loop/With context. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v51.md) |
| v52 | Cooperative DoEvents: flush writes, service pending document events and yield to host polling/cancellation. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v52.md) |
| v53 | en-US/pt-BR numeric/date coercion and regional FormatNumber/FormatCurrency/FormatPercent/FormatDateTime behavior. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v53.md) |
| v54 | Local civil-clock handling, Date-to-text conversion and broader numeric/date/string Format/Format$ masks. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v54.md) |
| v55 | Native PivotCaches/PivotTables/fields/items/calculated fields, pivot-source/refresh/layout/value lookup subset. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v55.md) |
| v55.1 | PivotCache.SourceData alias/source corrections, original demo fixes and argumentless Worksheets.Add. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v55.1.md) |
| v56 | Progressive workbench layout/completion improvements plus classic comments, hyperlinks and validation objects. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v56.md) |
| v57 | Classic conditional-format rules, differential styles, priority, applies-to ranges and rule mutation/deletion. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v57.md) |
| v58 | Advanced conditional formats, differential edge borders and geometric shapes/text boxes; source used for the standalone fork import. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/local-notes/GridCraft-VBA-v58.md) |
| v59 | Weekday/date-name functions, Switch/Filter/Partition/Error, CountA fix, public undoable MCP module deletion and editor assistance. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-v59.md) |
| v60 | Aggregate error/coercion fixes, lookup matrix shape and typed Range.Formula reads. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-v60.md) |
| v61 | Real calculation modes and explicit application/sheet/range calculation, caches, inheritance and undo/rollback. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-v61.md) |
| v62 | Sparse HasFormula, mixed Locked/FormulaHidden, SumIfs/CountIfs/SumProduct/Text, SLN/SYD and editor signatures. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-v62.md) |
| v63 | Date/time literals, targeted UTF-16 corrections, six byte-string functions, QBColor and completion/regression coverage. | [Notes](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-v63.md) |

For the index and provenance, see [the history document](docs/vba-version-history.md)
and [the local-record archive](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-history/README.md).
The two v25 tracks (Currency and editor recovery) are separately documented:
[recovery contract](https://github.com/Matheus-TestUser1/gridcraft/blob/main/docs/vba-editor-recovery-v25.md).

## What remains

| Area | Remaining work |
| --- | --- |
| Financial intrinsics | Pmt, IPmt, PPmt, PV, FV, Rate, NPer, NPV, IRR, MIRR and DDB; SLN/SYD are implemented. |
| Compiler/language | #Const/#If/#ElseIf/#Else/#End If and platform constants; general VBA.function binding. |
| Text/locale/date | Regional linguistic comparison, vbUseSystem week settings, more profiles and remaining Unicode/Format cases. InStrB is binary-only; the Date-literal grammar remains bounded. |
| Environment/interaction | CurDir and Command; real Environ (currently empty), InputBox, interactive MsgBox choices, file pickers, timers/keys and actual ScreenUpdating/DisplayAlerts/Interactive/StatusBar effects. |
| Range/calculation | FormulaR1C1, Formula2, actual FormulaLocal translation, AutoFill, HasArray, DisplayFormat, Evaluate and broader calculation policy/events. |
| VBA functions in cells | UDF registration, dependencies, consent/effects, Application.Volatile and Caller. Public Functions already run within macros. |
| Graphics/pivots/forms | More chart axes/labels/points/trends/error bars; advanced pivots/slicers/timelines, shapes/images/groups/rich text and full form/property/event/FRM/FRX behavior. |
| External data and automation | Connections/QueryTables/refresh, VBProject/VBComponents/CodeModule APIs, broader ADO providers and real Windows COM SAFEARRAY/ByRef/BSTR acceptance. |
| Community workflow | External Git/VS Code source-folder import/export/sync, file watching/conflicts and standalone non-executing source validation over MCP. |
| Acceptance and delivery | Representative XLSM round-trips, Windows/Excel execution, v63 WASM, full UI/assistive-technology acceptance and platform packaging. |

The current language priority is direct-formula financial functions, then the harder
iterative functions and conditional compilation. This is a working roadmap; actual
community regressions and upstream review can change the order. In particular,
classes/ByRef/arrays/UDTs, file I/O, the editor and debugger already exist and should
not be listed as wholly absent.

## Build and run the paired source

The following native Linux example uses Rust 1.100.1, the repositories' platform
build prerequisites and a shared absolute target directory. The upstream project's
build documentation covers system packages and other platforms. Windows cross-build
records in old milestone notes are historical evidence, not current Windows acceptance.

```sh
git clone https://github.com/Matheus-TestUser1/gridcraft.git
git clone https://github.com/Matheus-TestUser1/craft-vba.git
export CARGO_TARGET_DIR="$PWD/build"
cargo build --locked --release --manifest-path craft-vba/Cargo.toml
cargo build --locked --release --manifest-path gridcraft/Cargo.toml \
  -p gridcraft -p gridcraft-cli -p gridcraft-com-broker
export GRIDCRAFT_VBA_EXECUTABLE="$CARGO_TARGET_DIR/release/craft-vba"
"$CARGO_TARGET_DIR/release/gridcraft"
```

Open **Automate → VBA**, create/save a module and run a public Sub. A workbook opened
from disk requires explicit **Enable Content** consent. Save as XLSM to retain its VBA.
Use an expendable workbook for examples: the macros write cells/create objects.
`validation/community/Overview.bas` in GridCraft creates the synthetic demonstration
shown below; run it once in a new workbook.

For headless MCP, create the intended folder and supply both confinement roots:

```sh
mkdir -p demo
"$CARGO_TARGET_DIR/release/gridcraft-cli" mcp --headless \
  --automation-read-root "$PWD/demo" --automation-write-root "$PWD/demo"
```

These instructions build source. This documentation update publishes no v63 installer
or portable release. Install instructions for upstream add-ins do not select this
modified paired implementation automatically. Build both matching components.

## Verification and platform limits

Recorded on Linux with Rust 1.100.1 for the paired v63 source, after bringing the host
forward to upstream c69c968a. This README-only change does not rerun or add runtime tests.

| Verified selection | Result |
| --- | --- |
| craft-vba unit / process tests | 343 / 14 passed |
| GridCraft engine default selection | 1,610 passed; 140 opt-in tests omitted by that selection |
| Full VBA host selection, explicitly including opt-in tests | 165 passed |
| Editor intelligence | 27 passed |
| New v63 host cases with pt-BR | 3 passed |
| Rebuilt CLI/renderer and MCP v62/v63 regressions | Passed |
| Formatting, clippy selections, dependency layers, asset attribution | Passed with the documented historical command-line lint exceptions |

These selections overlap and include existing tests. The live host suite explicitly
ran the opted-in tests with the matching interpreter/broker and generated fixture
paths. Do not add the rows together as a new-test or compatibility count.

For reproducible commands and required fixture environment variables, use
[the paired integration guide](docs/vba-integration-v58.md) and the v59–v63 contracts.
Current contracts take precedence over older package commands. Clippy retains the
historical command-line exceptions documented in the PRs; no new allowance is added.
The earlier full native calculation run passed 264 unit + 1 integration tests with
its repository default optimization profile, with 3 pre-existing ignored tests.

**Not established for this checkpoint:** complete VBA/Excel conformance, real
Windows/Excel execution, external COM/ADO interoperability, full UI/screen-reader
acceptance or a v63 WASM build. Earlier cross-compilation records do not establish
those results. The original projects' general platform support is a separate claim.

## Actual application captures

Original synthetic workbook, after the demonstration macro ran and its expected cells
were checked through MCP. Captured with GridCraft's offscreen renderer on Linux;
AccessKit trees were inspected. These are paired-application renders, not Windows/Excel
or complete accessibility acceptance.

![VBA-created cell values, formats and chart](https://raw.githubusercontent.com/Matheus-TestUser1/gridcraft/62ca9a73de84e5c0fdfc4166be44f105c566bcec/community-media/v63-sheet.png)

![GridCraft VBA editor showing the original demonstration](https://raw.githubusercontent.com/Matheus-TestUser1/gridcraft/62ca9a73de84e5c0fdfc4166be44f105c566bcec/community-media/v63-editor.png)

The original captures are hosted on a separate fork-only media branch. They show the
GridCraft host used with craft-vba; the runtime itself has no native editor window.

## Contributing and reporting a problem

Read [the contribution guide](docs/vba-contributing.md). Report the two commit SHAs,
OS, locale, a minimal original macro, exact error/result and expected behavior in
the relevant fork. Specify whether it is language/runtime, workbook integration or
editor/UI behavior. Keep private workbook/customer data out of reports. Use the
corresponding host/runtime versions and check the documented scope first.

Implementation and regression work should retain workbook consent, automation roots,
protection, undo/error reporting, existing tests, licences and source provenance.
Broader Git/VS Code folder synchronization remains a community proposal, not an
already implemented feature.

## Origins, licences and earlier documentation

Based on [storytold/GridCraft](https://github.com/storytold/gridcraft) and
[sirmmo/craft-vba](https://github.com/sirmmo/craft-vba). Existing authors' work,
notices and licences are retained. This community fork is not a statement of upstream
endorsement or accepted integration.

Project licence texts: [MIT](LICENSE-MIT) and [Apache-2.0](LICENSE-APACHE).
The local WinSafe 0.0.29 SDK extension is disclosed in [vendor/README.md](vendor/README.md)
with its original MIT licence and patch. Public Microsoft Learn/MS-VBAL/MS-OVBA
behavior references are linked in the contracts. Demo/test content is original;
development used AI assistance, with actual verification and limits recorded.

The [previous README](https://github.com/Matheus-TestUser1/craft-vba/blob/0bfa6f218f86eec44493fc58599e47170f0bf73b/README.md)
retains the earlier upstream/product/protocol notes. The archived local records keep
the development history visible; their old installation/checkpoint numbers are not
current setup instructions.
