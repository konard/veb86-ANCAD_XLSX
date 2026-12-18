# Issue #7 investigation and verification

- [x] Read issue #7 (no comments or sub-issues) and all PR #8 conversation comments, inline comments and reviews (none initially).
- [x] Root cause: DrawingXData only detaches entity XDATA; XDataTables never reads NOD/VELEC and therefore misses values omitted by the palette.
- [x] Inspect palette storage and resolution: [schema-nod](https://github.com/veb86/acadPaletteSetXDATA/blob/main/docs/schema-nod.md), [object-templates](https://github.com/veb86/acadPaletteSetXDATA/blob/main/docs/object-templates.md), SchemaNod.cs and ObjectCalculation.Default in CalculatedStrings.cs.
- [x] Read PARAMETERS/TEMPLATES Xrecords once per export, detach them across the workbook AppDomain, decode field fragments and scalar types.
- [x] Resolve only the assigned template: entity > template > parameter defaults; keep explicit empty/zero/false values and existing legacy/table/repeat behavior.
- [x] Regression: issue schema with VCAM/Electrical/Cable/SuperLine entities, defaults and overrides, XLSX filter by inherited SYSTEMTYPE, damaged records and unknown templates. Demonstrate failure before the fix.
- [x] Document reproduction, add release version, commit/push branch, update PR #8.
- Finalization: review the complete PR diff, verify latest main ancestry and a clean tree, check current-SHA CI on upstream and fork, wait for review apps and address findings, then mark ready. Final evidence is recorded in PR #8.

CalculatedString expressions in the example schema describe palette calculations; this change resolves defaults. Persisted calculated values remain available as before. No formula evaluation requirement was added by issue #7.

## Focused verification

With only the new entry-point parameters added and before applying schema defaults, the initial five regression tests had three failures: missing `SYSTEMTYPE` column; XLSX filter/missing-column warnings; absent schema diagnostics (`before.log`, local ignored log). After implementation, all 13 focused tests passed, including the four pre-existing XDATA tests, seven default tests and two NOD reader tests (`after.log`).

Command (SDK 10 / runtime 10 on this host; runtime roll-forward is only for local checks):

```bash
DOTNET_GCHeapHardLimit=0xA000000 DOTNET_ROLL_FORWARD=Major dotnet test tests/AncadXlsx.Tests -c Release -f net8.0 --no-restore --filter 'FullyQualifiedName~XData|FullyQualifiedName~DrawingSchema' -m:1 -p:UseSharedCompilation=false --blame-hang-timeout 2m
```

The heap limit and single MSBuild worker keep this check small. Native .NET 8, .NET Framework 4.8, the complete suite and builds for all four AutoCAD API generations are verified by the existing CI workflow. AutoCAD command interaction requires an installed AutoCAD; the included LISP scenario documents the manual check.

## CI investigation

The first upstream run for `bb4eebf` ([50252055816](https://github.com/veb86/ANCAD_XLSX/actions/runs/50252055816), 2026-12-18 07:54 UTC) passed all 67 tests on Linux and Windows .NET 8. On .NET Framework, the existing `WorkbookSettingsTests.KeepsOneSheetVisibleAndActive` failed when opening a generated ZIP: `OpenXmlPackageException` wrapping `ArgumentException: An item with the same key has already been added`, from `System.IO.Packaging.ZipPackage.ContentTypeHelper.ProcessDefaultTagAttributes`. The saved log is `ci-logs/CI-50252055816.log`, lines 452–476. The fork passed all 67 tests on the same commit, including .NET Framework, confirming the failure is intermittent.

[ClosedXML documents that concurrent operations are unsupported](https://github.com/ClosedXML/ClosedXML#frequent-answers); the maintainers also identify the underlying OpenXML library in [issue 1662](https://github.com/ClosedXML/ClosedXML/issues/1662) and [issue 1602](https://github.com/ClosedXML/ClosedXML/issues/1602). The failing stack is consistent with that limitation. Framework tests now run serially rather than concurrently exercising workbook packaging. No retries, test exclusions or longer timeouts were added. The upstream API rejected rerunning failed jobs because the current account has no repository admin rights; the next branch commit starts fresh checks on both repositories.

Self-review also confirmed that schema IDs may start with underscores. Only actual service fields are reserved; `_Name` now has default-resolution coverage.

The follow-up `5eb3d11` runs stopped during the Framework build: `CS8604` at `XDataSchema.cs:81` (upstream log `ci-logs/CI-50252598930.log`, lines 154–160; fork log `ci-logs/CI-fork-50252598047.log`, lines 140–149). Unlike .NET 8, Framework reference assemblies do not annotate `string.IsNullOrWhiteSpace` for nullability. An explicit `id is null` guard resolves this. A focused local `net48` build with `-p:TargetFrameworks=net48 -m:1 -p:UseSharedCompilation=false` then passed with zero warnings and errors (`framework-build.log`).
