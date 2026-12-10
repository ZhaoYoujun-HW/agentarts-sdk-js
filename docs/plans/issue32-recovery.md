# Issue #32 recovery implementation

Approved scope: deletion while over capacity, bounded scope-isolated maintenance enumeration, verified recovery and push to existing fork. Ordinary list and ProtocolStorage stay compatible. No automatic retention or distributed coordination.

Implementation decisions: FileProtocolStorage.scan(scope, {after, limit, maxScanEntries, maxBytes, maxRecordBytes}) returns records and nextCursor. Each page scans the directory under the existing queue using opendir, counts all directory entries, retains only the smallest limit+1 filenames after the cursor, then reads at most limit records under a byte budget. Empty scope-filtered pages may have a cursor. Too many directory entries fail explicitly; callers raise the finite scan budget. Cursor is a filename, never an offset. Concurrent inserts behind the cursor require a fresh pass; existing records are not skipped when deleting earlier pages. FileProtocolStorage.remove(scope,key,{maxRecordBytes}) validates/decrypts the target under the same queue and permits recovery after reducing write limits. Neither maintenance method changes write limits. Defaults: limit 100, scan 100000 entries, read budget 8 MiB, record budget 4 MiB. Callers explicitly raise budgets for older larger records.

1. Add real-file regression tests; run and capture expected failures for over-limit update deletion and missing maintenance APIs.
2. Implement ordered delete, bounded scan and validated remove, preserving security checks and serial writes.
3. Tests: multiple pages and scopes, deletion without skips, byte-limited pages, encrypted reduced record limits, wrong keys/corruption/symlinks, invalid cursor/options, directory scan cap, concurrent instances and retained write limits.
4. Document recovery example and consistency/budget limits. Run targeted tests, full suite, typecheck and build. Run standalone public built SDK recovery closure. Review diff, fix findings, record evidence in project knowledge base.
5. Commit and push fix/protocol-storage-recovery to existing fork; verify remote SHA. No force push or changes to main.

## Verification ledger (2026-12-10)

- Base: official main 0faa21de600c8134e653d3d73ef5cf23a744b90e. Implementation in isolated managed worktree, branch fix/issue32-storage-recovery.
- RED: 8 new real-file tests failed on the old implementation (CAPACITY before callback; missing scan/remove). Initial targeted baseline: 3 existing tests passed.
- GREEN: 11 new recovery tests passed. Full locked-dependency suite: 92 files, 2940 tests passed, 1 pre-existing skipped LangChain availability test.
- All five workspace packages built; typecheck passed after build (AgentIdentity workspace declarations are required). Initial reuse of an older dependency directory produced missing-module collection failures; replaced with an independent frozen-lockfile install before final verification. No manifests or lockfile changed.
- Independent process importing the built public @huaweicloud/agentarts-sdk/sdk/runtime entry passed plaintext and AES-GCM recovery with 20 old records, two scopes, reduced record/total/count limits, bounded pages, deletion, preserved other scope and concurrent write capacity.
- Platform: macOS, Node v23.3.0. No Windows-host or cloud validation claimed. Upstream uuid CommonJS/ESM experimental warnings observed, no failing tests.
- Retention, cross-process access and corrupt-record salvage are outside scope. Scan fails closed on malformed records; ordinary writes and list retain their prior limits. Explicit finite maintenance budgets may need increasing for existing larger directories/records.

- Independent review: no must-fix correctness/security findings; clarified that list CAPACITY is specifically record-count overflow.

## PR #33 review follow-up (2026-12-10)

- Enforce the decoded value's JSON UTF-8 byte limit separately from the envelope allowance. Shared ordinary reads now enforce the same value budget; callers recovering larger existing values must explicitly use the maintenance budget.
- Added plaintext/encrypted exact-boundary regressions (1/101 bytes reject a 102-byte value without deleting it; 102 bytes succeeds), including multibyte text, plus reduced ordinary-read budget recovery. All three new tests failed before the fix and passed afterward.
- Windows symlink test skips only when creating the link fails with EPERM/EACCES on win32; all other failures propagate. No Windows-host validation claimed.
- Final validation: 92 files, 2943 tests passed, 1 existing skipped; all workspace builds and typecheck passed. Public built-entry plaintext/encrypted recovery closure and exact budget/deletion-preservation smoke passed. Independent delta review found no blockers.
