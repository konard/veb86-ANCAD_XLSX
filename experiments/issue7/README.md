# Issue #7 investigation and verification

- [x] Read issue #7 (no comments or sub-issues) and all PR #8 conversation comments, inline comments and reviews (none initially).
- [x] Root cause: DrawingXData only detaches entity XDATA; XDataTables never reads NOD/VELEC and therefore misses values omitted by the palette.
- [x] Inspect palette storage and resolution: [schema-nod](https://github.com/veb86/acadPaletteSetXDATA/blob/main/docs/schema-nod.md), [object-templates](https://github.com/veb86/acadPaletteSetXDATA/blob/main/docs/object-templates.md), SchemaNod.cs and ObjectCalculation.Default in CalculatedStrings.cs.
- [x] Read PARAMETERS/TEMPLATES Xrecords once per export, detach them across the workbook AppDomain, decode field fragments and scalar types.
- [x] Resolve only the assigned template: entity > template > parameter defaults; keep explicit empty/zero/false values and existing legacy/table/repeat behavior.
- [x] Regression: issue schema with VCAM/Electrical/Cable/SuperLine entities, defaults and overrides, XLSX filter by inherited SYSTEMTYPE, damaged records and unknown templates. Demonstrate failure before the fix.
- [ ] Document reproduction, add release version, commit/push branch, update PR #8.
- [ ] Review complete PR diff; verify latest main ancestry, clean tree, current-SHA CI on upstream and fork; wait for review apps and address findings; mark ready.

CalculatedString expressions in the example schema describe palette calculations; this change resolves defaults. Persisted calculated values remain available as before. No formula evaluation requirement was added by issue #7.

## Focused verification

With only the new entry-point parameters added and before applying schema defaults, the initial five regression tests had three failures: missing `SYSTEMTYPE` column; XLSX filter/missing-column warnings; absent schema diagnostics (`before.log`, local ignored log). After implementation, all 13 focused tests passed, including the four pre-existing XDATA tests, seven default tests and two NOD reader tests (`after.log`).

Command (SDK 10 / runtime 10 on this host; runtime roll-forward is only for local checks):

```bash
DOTNET_GCHeapHardLimit=0xA000000 DOTNET_ROLL_FORWARD=Major dotnet test tests/AncadXlsx.Tests -c Release -f net8.0 --no-restore --filter 'FullyQualifiedName~XData|FullyQualifiedName~DrawingSchema' -m:1 -p:UseSharedCompilation=false --blame-hang-timeout 2m
```

The heap limit and single MSBuild worker keep this check small. Native .NET 8, .NET Framework 4.8, the complete suite and builds for all four AutoCAD API generations are verified by the existing CI workflow. AutoCAD command interaction requires an installed AutoCAD; the included LISP scenario documents the manual check.
