# VBA development history — local prototype through v63

The v1–v63 labels are community development milestones. They are separate from the
GridCraft crate/release version, craft-vba's crate version and runtime checkpoint 22.
Earlier work was developed in local source bundles, patches and test packages before
it was imported into these GitHub forks. A milestone row does not imply an independently
published Git tag, release asset or recoverable source tree for that version.

The v58 foundation import contains the preceding implementation in each appropriate
repository. The v59–v63 follow-ups were published afterwards, with v61–v63 also having
been local before publication. Documentation-only updates do not create a v64 milestone.

The surviving history distinguishes v3 onward and v55.1. v1/v2 remain grouped because
the original boundary is not preserved. Some early labels were reconstructed from
past development records and cross-checked against retained contracts. Where a contract
was updated later, its current preamble is not proof of an earlier platform acceptance.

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

See the [current inventory](vba-community-status.md) for remaining work.
