# Antigravity desktop pickup — independent review and corrections

Written by: Codex / ChatGPT  
Role: Receiving coordinator, review aggregator, then corrective implementer  
Date: 2026-11-29  
Contract: NDW-NMDC-001 / #46–#52  
Incoming source: `d2260a46d8707779e88e69ad3ae5110e9ad318bf` (PR #53)  
Comparison base: `63a523f4001727ecfd8fd34a9bf6edde48666440`

Two separate read-only reviewers examined the pinned incoming diff under the
code-review skill. Findings were reviewed independently on Standards and Spec;
root implemented subsequent corrections on `fix/native-desktop-review`. This
record does not call the root's own correction tests independent QA.

## Incoming artifact verification

Hosted run `46239881433` was independently read back as successful at incoming
HEAD. Artifact `15301602089` was downloaded; all **1,017** payload sizes/hashes
and exact manifest membership matched. Checklist and provenance are distinct
from acceptance. Manifest commit `d03886cc00dcc2eabab5661324805e68918e9003` is the
temporary GitHub PR merge; its tree `2b066e56e43dc3e0a9eadb6a11e05fcf83183f9d`
matches incoming HEAD exactly.

| Item | Actual SHA256 |
|---|---|
| Hosted outer archive | `ae15d198f4c5a3d7d0356ccb7a82ba8b824911765279f75a38e74b4e102dd0e1` |
| Inner desktop ZIP | `5ec7e39ae4b111c9b56f2e5d36ddf0a7017426cccc071be67545a766f952dfcc` |
| Incoming Launch.exe | `44940f9c8bcc01d5f3281f6c888b1eed6caba27d0513139e9ac87ec430a24a4a` |

Local incoming-source suite: **86 tests, one skip, zero failures/errors**,
46.042 seconds. Hosted results were not relabelled as physical PC acceptance.

## Standards review

- **S1 / P1:** Save As forwards arbitrary destinations directly to WebView2.
  A source register, workspace JSON or package file can be overwritten. This
  violates AGENTS §6.1 and the spec's protected input/runtime boundaries.
- **S2 / P1:** Downloads write directly to the final filename. Interrupted
  overwrite has no application-level preservation of the old valid file,
  contrary to atomic delivery/E07/N07.
- **S3 / P2:** Title-bar close flushes once, then leaves the view editable while
  awaiting engine status/cancellation/exit. Later keystrokes can enqueue saves
  after the barrier. Preserve drafts requires freezing input or another barrier.
- **S4 / P2:** SDK archive checksum is verified but cached extracted DLL/loader
  bytes are trusted. Modified extraction can be compiled under the pinned hash.
- **S5 / P2, follow-up:** Test-only entrypoint rejection relies on mutable JSON
  and filenames. A real NativeSmoke binary passes after sidecar-only relabelling.

No additional actionable heuristic code-smell findings were reported. Initial
S1–S3 were source-reviewed; no destructive test was run on owner inputs.

## Spec review

- **P1:** Missing protected export-destination check contradicts “Never write
  into DATA” and export/workspace separation.
- **P1:** Direct-to-final overwrite contradicts “atomic output, safe cancel/failure”
  and N07 preservation on failed saves.
- **P1:** Editing after close's last flush contradicts “flush/await outstanding
  UI saves or refuse close”. (Standards reviewer rated this race P2.)

No material scope creep was identified. Open physical N08/N12/both-PC/Excel/legacy
gates are acceptance limits, separate from these implementation defects.

## Corrections and actual verification

| Finding | Correction | Actual evidence |
|---|---|---|
| S1 | Native delivery validates current engine source, workspace, package/profile roots; rejects reparse aliases and unsupported output extensions. Revalidates before publication. | Compiled filesystem harness protects synthetic DATA/workspace/package sentinels without modifying them. |
| S2 | Download to unique sibling `.tmp`; publish by move/new or atomic replace/existing only after completion. Reject concurrent target changes; no destructive fallback. Block normal close during delivery. | New/overwrite/abort/locked-target/concurrent-change/protection-change tests preserve exact previous values and remove temporary files. |
| S3 | Freeze native WebView editing before async flush; restore input on refused/failed close. Route native Exit through the same host close coordinator. Browser diagnostics use an input barrier during Exit. | Bridge behavior verifies native close request, browser passthrough and flush responses; native host smoke verifies loaded close hook and live flush roundtrip. Physical delayed-input race not yet tested. |
| S4 | Compare every used cached SDK DLL/loader/license against bytes in verified archive before compile/copy. | Baseline build accepted a cached real DLL with an appended byte; new regression refuses that same mutation before compilation. |
| S5 | Compile candidate/test identity into assembly, require candidate identity and reject test identity independently of sidecar kind/hash. | A real test binary passed the original validator after JSON-only relabel. Corrected smoke-build test refuses a real relabelled binary. |

Corrected local V2 suite: **87 tests, one skip, zero failures/errors**, 46.803
seconds. Frontend syntax and bridge checks passed. Native host compilation,
tampered-SDK rejection, real-binary relabel rejection and programmatic actual
WebView2 Dashboard/bridge/flush/owned-engine-exit smoke passed.

One intermediate native smoke failed “Native dialog bridge missing”: its timer
accepted the static initial Dashboard heading before deferred scripts completed.
The harness now waits for host navigation readiness and document completion;
the rerun passed. This does not turn programmatic smoke into physical UAT.

Focused commands (private logs retained locally):

```text
uv run --with xlsxwriter==3.2.9 --with playwright==1.56.0 --with pyinstaller==6.16.0 python -m unittest discover -s v2 -p 'test_*.py'
node v2/desktop/tests/bridge.cjs
node --check v2/app.js
v2/desktop/tests/sdk_cache.ps1 -SdkCache <verified cache>
v2/desktop/tests/native_smoke.ps1 -PackageDirectory <rebuilt desktop> -SdkCache <verified cache>
```

## Remaining gates

Corrective review of `75f0ff3` found the original S1–S5 addressed. The Spec
reviewer identified a residual P2: an export fetch started before close could
create its download after the initial active-download check. The host now rejects
new downloads/selections while closing and rechecks transfer/dialog state before
engine exit. A real programmatic WebView2 regression creates that late blob after
setting close-in-progress and verifies `cancelled` without showing Save As; the
native smoke passes. This follow-up still requires reviewer readback/hosted CI.

Independent corrective-diff review and exact-head hosted CI/artifact verification
are still required at this checkpoint. Native filesystem tests use disposable
synthetic paths. Actual Save As failures/overwrite/close/input behavior, Excel
repair-free opens and safe link clicks, both owner PCs, authoritative legacy
migration, and repeated performance acceptance remain open under #52. Do not
use the incoming artifact as accepted merely because its manifest verifies.

No owner DATA or operational state changed, no frozen branches or integration
branches were overwritten, and no issue closure/owner approval/merge/cutover is
claimed. The original checkout's pre-existing owner edits were preserved.
