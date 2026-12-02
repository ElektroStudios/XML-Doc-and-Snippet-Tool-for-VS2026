---
name: xml-doc-and-snippet-tool-for-vs2026
description: Maintain XML Doc and Snippet Tool for Visual Studio 2026, a VB.NET net48 AsyncPackage VSIX supporting VB.NET and C# XML documentation and snippet generation. Use for code, editor operations, DTE lifecycle, command contracts, xUnit v3 tests, review, build and release tasks.
---

# XML Doc and Snippet Tool engineering protocol

## Required reading
Read [coding standards](references/coding-standards.md) in full for every task. Read [repository baseline](references/repository-and-standards.md) and [historical lessons](references/lessons-and-regressions.md) before editing. Load the relevant references below; read all for full reviews and cross-cutting changes.

- [Command and VSIX contracts](references/command-and-vsix-contracts.md): GUIDs, IDs, options, callbacks, metadata and language support.
- [XML formatting and snippets](references/xml-formatting-and-snippets.md): fragment versus literal semantics, indentation, line endings, CDATA and encoding.
- [Editor operations](references/editor-operations.md): selection, snapshots, undo, outlining, deletion and temporary files.
- [DTE lifecycle and threading](references/dte-lifecycle-and-threading.md): async initialization, shell fallback, registration, shutdown, logging.
- [Testing and verification](references/testing-and-verification.md): real linked sources, typed theories, fixtures, CI and Windows integration.
- [Delivery and release](references/delivery-and-release.md): versioning, packaging, Git and evidence boundaries.

## Execution protocol
1. Inspect the worktree and actual source, callers, contracts, relevant tests and commit messages. Historical suggestions are not binding when superseded by current code or explicit user decisions. Do not import unrelated project-specific rules.
2. Define scope and protect existing behavior. Fix root causes rather than introducing unnecessary wrappers or framework changes. Preserve net48 compatibility in every linked file, even when building with the .NET 10 SDK.
3. For editor changes identify the active view, buffer, snapshot, selection shape and owner-thread requirements before mutating text. For formatting, exercise real production helpers with independent expected output and XML parsing. For lifecycle changes cover failures, reentry, cancellation and disposal, not only the happy path.
4. Review the diff for XML validity, data preservation, IDE responsiveness, command identities, native/COM ownership, diagnostic quality and regressions. Use actual builds/tests where authorized and feasible; respect static-only requests. Report exact scope of validation, failed/skipped cases and blockers.
5. Follow delivery/version rules. Keep both technical copies identical, never stage private notes, and never publish or change the user's IDE without authorization.
