# Optional Codex native desktop draft — unreviewed WIP

Written by: Codex / ChatGPT  
Role: Draft implementer handing off to Antigravity  
Date: 2026-11-29  
Contract: [NDW-NMDC-001 v1.0, issue #46](https://github.com/Harfoushennium/nmdc-doc-index/issues/46)  
Baseline: `63a523f4001727ecfd8fd34a9bf6edde48666440` (immutable PR #45)

The owner changed the active task to specification/tickets for Antigravity after
implementation had begun. Further implementation stopped. This source is optional
input, **not an accepted implementation or a completed ticket**. No issue is closed.

## What exists

- Native Windows Forms/WebView2 host, exact loopback startup address validation,
  hidden packaged-engine launch and owned process job, origin/navigation controls,
  Save As handling, native selection bridge and basic close handling.
- Native path selections feed the existing authenticated engine methods; browser
  diagnostics retain their prior picker fallback. Six focused behavioral tests
  cover cancel, validation, recovery, HTTP auth/selection, bridge and compiled policy.
- Pinned SDK build script and a separate test-only native host entrypoint.
- Reference inspected at bathymetry commit
  `54596cd8052f87b0e78e54553c4f24abd3015eb5`; SDK `1.0.4258.31`, SHA256
  `56f7f4b8bf9aee4b8efefbbdd4f67d5f74ebd1b100ed0806da71bf76af481aa9`.

## Actual evidence

| Check | Result |
|---|---|
| Focused desktop tests | 6 PASS after correcting Windows short/long path assertions |
| Frontend syntax | app.js and desktop_bridge.js PASS |
| Native host compilation | PASS with local .NET Framework compiler |
| Programmatic real WebView2 smoke | PASS: actual Dashboard, bridge loaded, authenticated owned-engine exit; separate test-only binary |
| Inherited engine suite | 286 PASS in 37.355 seconds |
| Full V2 suite attempt | FAIL: 82 discovered cases, one import error because the invocation omitted Playwright; one skipped case; **no clean full-suite claim** |
| DATA diff | Clean in the isolated worktree |
| Hosted final-head CI | NOT RUN |
| Actual physical native-window UAT | NOT RUN |
| Production native artifact | NOT CREATED |

Commands actually used locally:

```text
uv run --with xlsxwriter==3.2.9 python -m unittest v2.test_desktop -v
node --check v2/desktop_bridge.js
node --check v2/app.js
uv run --with xlsxwriter==3.2.9 python -m unittest discover -s tests -p 'test_*.py'
uv run --with xlsxwriter==3.2.9 python -m unittest discover -s v2 -p 'test_*.py'
v2/desktop/build.ps1 -PackageDirectory <local engine build> -SdkCache <verified SDK cache>
v2/desktop/tests/native_smoke.ps1 -PackageDirectory <local desktop build> -SdkCache <verified SDK cache>
```

The V2 suite must be rerun with the workflow's full declared test dependencies,
including Playwright. Local logs, binaries and operational evidence stay ignored.
An initial PyInstaller invocation failed because relative assets were resolved
under its spec output directory; using absolute asset paths built the engine.
This was a local build correction, not evidence of release packaging completion.

## Known unfinished work / required audit

1. The existing CI workflow still builds the old browser-launch entrypoint and
   does not include the new bridge asset. Integrate the native build, engine name,
   diagnostic test commands and actual native smoke gate before shipping anything.
2. Portable packaging/manifest/license validation and documentation have not been
   updated for the native host. Explicitly reject the test-only host entrypoint.
3. Audit the normal title-bar close path: current draft does **not** coordinate
   the frontend draft/flag queues before backend Exit. It cannot satisfy the
   contract's pending-input durability requirement as written.
4. Actual native picker cancellation/ownership, download Save As, write failure,
   partitioned export, crash/worker cleanup, multiple launches, focus, DPI and
   restart behavior remain to be exercised. The small smoke does not cover these.
5. Startup/dependency/engine-crash diagnostics, runtime profile placement and
   security confinement need independent standards/spec review and negative tests.
6. No full regression/Windows-Linux final-head CI or native package/both-PC
   acceptance has been completed. Keep all existing production gates open.

## Protection and integration

No production, PR #8/#29/#43-45, owner workspace or source DATA was changed.
Do not replace or mutate the pinned browser UAT candidate during its run. The
earlier browser approval action was policy-stopped; no approved directory was
observed afterward. Do not assume approval or replay it on owner data.

Antigravity should start its integration branch from the immutable baseline,
review this draft, and selectively reuse or revise it under tickets #47 onward.
Do not treat this draft's green focused checks as independent QA or acceptance.
