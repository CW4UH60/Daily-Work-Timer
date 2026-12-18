# Daybreak blue scan · 2026-12-18

Daybreak completed a standard single pass over all 19 tracked files on `main` at `d3a9eb298a62356fcaabfb8ed19502e1d2046986` (PR #5). No paths were excluded. All line references below use that revision.

- Run `wfr_15605b823e1e0e1ff7971397ebf707f3474edf55cd5e29335957789da653d835`
- Output `wfo_8c1b877727b84ba820d243c748fc1d6b2cdafdb69c2013cb6e67ab10c04d3f23`

## Daybreak finding

**csf_fb643238bada5ecff7be17bd · Low · Fixed in this PR**
`src/WorkTimer.ps1:459–486` and `src/WorkTimer.ps1:2890–2894`

A process in the same Windows session that could create the predictable mutex first could prevent tracking from starting. The timer treated the mutex alone as evidence of a running instance. Daybreak validated the control flow by source review. Actual access depends on Windows token permissions.

The timer now holds a single writable handle to `instance.lock` in its existing per-user data directory. It creates a fresh session-local activation event before writing its random identifier to the file. A second launch can read the identifier and signal the owner. Once the handle closes, leftover contents do not prevent startup. This protects against pre-creating the old named objects. A process able to lock or modify the profile files can still interfere with local storage.

## Additional review

| ID | Severity | Location | Description and disposition |
| --- | --- | --- | --- |
| LOCAL-01 | Low | `src/WorkTimer.ps1:120`, `src/WorkTimer.ps1:474` | Second launch granted foreground permission to every process. Fixed in this PR by signaling only the timer and leaving focus decisions to Windows. |
| LOCAL-02 | Low | `src/WorkTimer.ps1:330–337` | Multiline input or exception text could appear as additional diagnostic records. Fixed in this PR by flattening line breaks before appending each entry. |

## Verification and limits

`tests/WorkTimer.Security.Tests.ps1` covers the old mutex collision, duplicate activation, restart with a stale file, the foreground permission call and multiline logging. Windows CI runs these tests without opening the GUI. The mutex test simulates a collision under the test account. Separate integrity levels and interactive focus behavior were not exercised. Close any older version before upgrading because it uses the previous lock mechanism.

No findings deferred.
