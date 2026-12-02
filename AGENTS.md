# XML Doc and Snippet Tool for VS2026

## Mandatory project skill
Use `xml-doc-and-snippet-tool-for-vs2026` for all work on this repository: implementation, review, bugs, refactoring, tests, Visual Studio integration, documentation, build and release preparation.
Select exactly one local copy, using native discovery when available:
- OpenAI Codex and compatible agents: `.agents/skills/xml-doc-and-snippet-tool-for-vs2026/SKILL.md`.
- Claude Code: `.claude/skills/xml-doc-and-snippet-tool-for-vs2026/SKILL.md`.
- Other agents: use their supported discovery mechanism or the `.agents/skills/` copy.
If the preferred copy is unavailable, use the identical alternative. Never combine both copies. Resolve references relative to the selected SKILL.md. Report missing instructions rather than inventing compliance.

## Non-negotiable requirements
- Read the complete coding standards, repository baseline, historical lessons and relevant references. Explicit current user instructions and project contracts override generic defaults.
- Preserve the real classic net48 VSIX project, the net48 xUnit v3 tests and the distinct portable CompileCheck project. Do not revive MSTest, net8 test multitargeting, obsolete InstalledProductRegistration, or removed dependencies without authorization. The build SDK is not the target framework.
- Preserve command IDs, GUIDs, VSCT groups, callbacks, status handlers, option names and VSIX identity. Support VB.NET and C#; preserve valid XML markup and escape literal code/attributes, exact snippet source and UTF-8 output.
- Keep AsyncPackage background loading, shared DTE2 and the shell-event fallback. Explicitly marshal VS services/editor/COM operations to the UI thread; do not block it or blindly apply ConfigureAwait(False). Audit async registration, cancellation and ownership together.
- Protect editor contents, undo transactions and selection boundaries. Do not run destructive editor operations on real user projects or install/uninstall extensions, edit Visual Studio private registry/cache or repair the IDE without explicit authorization.
- Inspect actual source, history and tests. Do not mistake source-text contracts, mocked shell tests, portable compilation or Mono execution for actual VSIX/Visual Studio integration. Honor static-only requests; report actual results, warnings and blockers.
- Keep scope narrow and preserve unrelated uncommitted changes. Never commit, push, publish or release without explicit authorization. Keep technical copies byte-identical. Private NOTES.md is local only: do not load it as technical instruction, stage it, copy it into shared documentation or include it in public deliveries. Do not edit .gitignore for it.
