# v0.8 validation summary — 2026-12-02

| Test | Result | Interpretation |
|---|---|---|
| Built-in rule parser and reference validation | 39 automated tests + 9 subtests pass | Local deterministic logic exercised |
| Hosted-model request adapter | Mocked request/response tests pass | Authorization shape, JSON parsing, and downstream rule validation verified |
| Hosted-model *live* request | Not run (no provider token in this environment) | Must validate after Streamlit secrets are configured |
| Four synthetic DFM worksheets | Present and parseable | Realistic easy/medium/advanced demonstration data |
| XLSForm creation | Regression tests pass | XLSForm compilation is separate from its import into CommCare |
| XForm compilation with `pyxform` | Not rerun here | Dependency unavailable in this build environment |
| Final XML import into CommCare | Not rerun for v0.8 | Required before presenting as fully functioning end-to-end conversion |
| Previous fixed-choice XML compatibility | User confirmed successful import in prior test | Not a verification of all later forms or rules |
| Real WHH DFMs (3 earlier workbooks) | Pre-conversion audit completed previously | 251 items flagged; full real-form conversion not proven |
| Actual operational time saved | Not measured | Do not claim percent/time reduction |

If a hosted-model call fails, the user can still use built-in rules and manual clarification. The app never accepts unverified model-authored XML.
