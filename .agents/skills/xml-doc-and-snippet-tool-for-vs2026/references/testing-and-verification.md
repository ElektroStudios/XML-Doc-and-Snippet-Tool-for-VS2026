# Testing and verification

- Keep xUnit v3 `xunit.v3.mtp-off` 4.0.3, runner 4.0.1, net48 only, Moq 4.21.0 and actual packages in project. The explicit owner decision followed MSTest obsolete assertions and SDK compatibility warnings. Do not reintroduce MSTest attributes, net8 Windows/Linux multitargeting or modern-only framework calls into linked production source. .NET 10 SDK is used to compile, not change TFM. No blanket NoWarn or SuppressTfmSupportBuildWarnings to hide conflicts.
- Current suite: 18 Fact and 21 Theory attributes across CommandContractTests, DteInitializerTests, FormattingRegressionTests, SnippetStructureTests, XmlDocumentationFormattingTests; TestResources loads fixtures. 538 cases historically reported, including parameterization; not a current executed count. Use typed TheoryData with each test consuming all its parameters. Do not inflate counts with duplicate/tautological cases, unused data arguments or tests of the test helper itself instead of production.
- Source-linked production: DTE Initializer, Logger, Package Guids, Command IDs, Docs Constants, XmlDocOperation, XmlDocumentationFormatting. Source fixtures: AssemblyInfo, VSCT, manifest, production vbproj, package, callbacks, event handlers. Maintain links and CopyToOutputDirectory; do not rewrite fixtures into fake stand-ins. Real package/executor/editor helper are not compiled into this test assembly. Text pattern tests check source wiring, not runtime registration or VS behavior. CompileCheck links all extension VB files and checks source compilation independently.
- Command tests cover all 18 IDs, stable ordinals, GUID/VSCT consistency, callback and status handler names, deferred registration source contract, language prefixes; snippet structure tests cover template markers, schema nodes, VSIX assets/project configuration and version metadata. Use independent expected values; don't assert only that a constant equals itself. If changing command topology update contract tests intentionally.
- Formatting coverage: parsed XML attributes/elements, escaped literal markup, valid nested documentation, malformed fragments, XML-invalid names/control chars/null, min indentation, empty/short/blank selections, CR/LF/CRLF, prefix stripping, trailing lines, exact embedded snippet source including `]]>` and `$cdataend$`, Unicode authors, actual UTF-8 bytes. Add regression cases for mixed endings, tabs, both languages, invalid options and DTD/external entity rejection. Test both successful output and exceptions with parameter names. Use real production helpers, not copied algorithms.
- DteInitializer tests instantiate actual listener against mocked IVsShell; irrelevant events, Zombie=True, ready event unadvise-before-callback, advise/unadvise HRESULT failures. Add disposal/duplicate-ready, reentry, cancellation, partial-registration fault and lifetime tests when changing that area. Keep mocks at external boundaries; do not claim mocked shell proves host threading. Test actual edit operations only with authorized safe editor fixtures, not the user's solution.
- Historical progression: first 6 tests insufficient; subsequent 469 cases with 91 failures in historical comparison (owner earlier reported 94). Corrected suite 538 on net8 with source compile checks, then user requested net48-only xUnit v3 after framework support/NU1701 and analyzer warnings. Historical 538 passed on net48 under Mono with clean builds, not verified Microsoft CLR or actual VSIX. Never repeat old failure counts as current or use Linux success to guarantee Windows behavior. Retain the meaningful regression tests, no warning suppression or unused theory parameters.

## Verification commands (Windows, repository root)
Use Visual Studio developer PowerShell or locate actual MSBuild with VSSDK targets installed. Do not claim a full build merely because the portable project compiles. Respect explicit static-only restrictions.

```powershell
$ErrorActionPreference = 'Stop'
$solution = 'Source\Snippet Tool 2026.slnx'
$tests = 'Source\Snippet Tool 2026.Tests\Snippet Tool 2026.Tests.vbproj'
$check = 'Source\Snippet Tool 2026.CompileCheck\Snippet Tool 2026.CompileCheck.vbproj'
dotnet build $tests -c Release --warnaserror
if ($LASTEXITCODE -ne 0) { throw 'Test project build failed.' }
dotnet test $tests -c Release --no-build --logger trx --results-directory TestResults
if ($LASTEXITCODE -ne 0) { throw 'Test execution failed.' }
dotnet build $check -c Release --warnaserror
if ($LASTEXITCODE -ne 0) { throw 'Source compilation check failed.' }
nuget restore $solution
if ($LASTEXITCODE -ne 0) { throw 'NuGet restore failed.' }
msbuild $solution /p:Configuration=Release
if ($LASTEXITCODE -ne 0) { throw 'VSIX solution build failed.' }
```

- Inspect TRX totals, passed, failed, skipped/not-executed; zero exit without discovered cases is not success. Check warnings from actual logs, not just output summary. For broad changes build Debug and Release. If package versions differ from historical validation, repeat checks for actual versions. Under Linux the SDK source check may compile net48 with reference assemblies, and Mono may run compatible tests if available; state exactly what ran, not a Windows/VSSDK build.
- Actual `.github/workflows/tests.yml`: Windows .NET 10 SDK runs net48 tests and uploads TRX; Ubuntu compiles net48 tests with --warnaserror and CompileCheck without explicit --warnaserror. Sonar build is Windows MSBuild actual solution with preserialized resources=false. AppVeyor restores/builds .slnx, invokes net48 tests Release --no-build --logger trx and excludes test bin output. Do not claim CI ran or passed without results.
- For full verification, inspect real VSIX/pkgdef/VSCT resources, manifest identity and architecture; authorized `/rootsuffix Exp` in a clean matching VS instance, disposable VB and C# solutions, command visibility/status, selection/no-selection and undo, snippet import/opening, startup/deferred registration, cancellation/disposal. Do not treat compile-only checks as packaging, mock checks as actual IDE integration, or reinstall/repair as necessary to make tests pass. Report unavailable tools/environment honestly, try feasible compiler/test checks before declaring impossible.
