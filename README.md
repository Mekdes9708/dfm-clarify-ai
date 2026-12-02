# DFM Clarify AI — deployable web/local prototype (v0.8)

**Purpose:** Excel Data Form Management (DFM) → questions, choices and rules → clarification chat → reviewed XLSForm → CommCare XForm XML.

This package integrates a **live language-model connection option for a browser-hosted deployment**, while keeping the built-in interpretation and optional private local Ollama support. It remains a **research prototype**, not a certified replacement for expert survey review or end-to-end CommCare testing.

## What it does now

1. Reads common Excel DFM layouts, including cases with extra columns and selected DFM/DMF worksheets. Four synthetic samples are included in `examples/`.
2. Recognizes several types and straightforward English-language instructions, regardless of capitalization. Validates simple equality skip conditions, numeric limits, age group sums, and choice lists.
3. Asks for human clarification on unknown/duplicated identifiers, heading-row references, ambiguous calculations, and unsupported rules. Offers proposals where evidence is sufficient and compatible answer choices when selecting references.
4. Optionally asks **a hosted LLM or local Ollama model** to interpret harder natural-language rules. Its proposals are checked against the actual workbook and must be confirmed. Arbitrary AI-generated XPath/XML is rejected.
5. Blocks compilation while required clarifications are unresolved, downloads a JSON decision audit, builds a reviewable XLSForm, and attempts XForm XML compilation through `pyxform` with fixed-choice and language compatibility adjustments.

### Boundaries

* Language-model interpretation does **not** happen automatically just because the app is deployed. The online model requires configured credentials, and the connection is verified on the first request.
* Unknown calculations, unsupported types, complex nested logic, lookup tables, and some repeat/multilingual structures may still require manual editing. The prototype cannot guarantee successful conversion of every real DFM.
* Generated forms require a CommCare test import, skip/constraint/calculation checks, and a complete sample submission.
* A hosted AI service processes the selected instruction and nearby field *descriptions*, not the entire Excel file. However, **the web app host itself receives the uploaded workbook**, and the instruction context still might contain internal data. Never use confidential partner/participant material on public or unapproved hosting.

## A. Deploy from your work laptop (browser only, no Python installation)

**Step 1: GitHub**

1. Create a repository on GitHub, e.g. `dfm-clarify-ai-demo`.
2. Unzip this package on Windows, then use **Add file → Upload files** in the repository to upload the **contents** of this folder (keep `app.py`, `dfm_core.py`, `local_ai.py`, `hosted_ai.py`, `requirements.txt`, `examples/`, etc. at their current relative paths).
3. Make sure **no private DFM, personal data or API credential** enters the GitHub repository.

**Step 2: Enable live AI in Streamlit Cloud (optional, but required for an LLM-backed web demo)**

Obtain a token from an AI provider permitted for the kind of data being tested. For **synthetic demo forms only**, one technical option is [GitHub Models](https://github.com/marketplace/models), which offers an OpenAI-compatible chat completion API. A GitHub personal access token must have **Models: read** permission; model availability and request limits depend on account settings.

In the **Streamlit Community Cloud app deployment → Advanced settings → Secrets**, paste the following with your own token:

```toml
[hosted_ai]
base_url = "https://models.github.ai/inference"
model = "openai/gpt-4o-mini"
api_key = "PASTE_YOUR_TOKEN_HERE"
```

Do **not** write a token into source files, GitHub, screenshots or chat. If your organization has an approved OpenAI-compatible model gateway, replace `base_url`, `model`, and `api_key` with its settings. Do not transmit real WHH questionnaire contents to an unapproved service.

**Step 3: Deploy**

1. Go to <https://share.streamlit.io/> and sign in via GitHub.
2. Choose **Create app → I have an app**; select the repo, branch and `app.py` entrypoint.
3. Use a supported Python version; choose **Python 3.11** in Advanced settings to match the local test environment.
4. Deploy and open the generated `.streamlit.app` URL. If model secrets are present, the sidebar defaults to **Hosted AI**. An actual request is only sent when a user selects **Ask AI to interpret** on an unresolved rule.

**Without secrets:** the web app still performs built-in rule interpretation and human clarification, but **it is not running a live LLM**. Do not claim otherwise in AI Week.

## B. Run locally on your Mac (private tests)

```bash
conda create -n commcare-ai python=3.11 -y
conda activate commcare-ai
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

Optionally start [Ollama](https://ollama.com/download/mac), run `ollama pull qwen2.5:3b`, and choose **Local Ollama** in the sidebar. That mode does not send question text to a hosted LLM.

## C. Test checklist

Test using synthetic samples first:

* **Easy (11 rows):** no unresolved rules. Download the XLSForm/XML; confirm consent and fixed multiple-choice options work in a blank CommCare test form.
* **Medium (21 rows):** review the male, female and household total proposals; correct the intentionally invalid `C99` reference. Check whether a sample HH with male `1+2+1` and female `1+0+2` generates `4`, `3`, `7`. Check consent, assistance, and safety skip logic.
* **AI language challenge (synthetic):** deliberately natural instructions that built-in rules cannot fully interpret. With Hosted AI enabled, click **Ask AI to interpret this instruction** and review proposals.
* **Advanced (23 rows):** confirm the tool does *not* point a Yes/No condition to a 1–5 rating or a section label. Test its missing/duplicate IDs and prose constraints. Keep the intentionally unclear references for user choice.
* **AI integration test:** choose a genuinely unfamiliar but resolvable instruction; click **Ask AI to interpret**. Confirm the model proposal appears in readable language and is **not applied until you approve it**. Check that invalid references are rejected.
* **Final XML test:** import into a **new, blank** CommCare form and inspect all answer choices, calculations, skip logic, constraints and complete sample submissions. A successful XLSForm export alone is not sufficient.

For technical validation, run `python -m pip install -r requirements-dev.txt` and `python -m pytest -q`. The test suite mocks hosted-model responses; it does not consume any real API token.

## Privacy and scope

The publicly hosted demo requires an explicit user confirmation before enabling a workbook upload. Use synthetic/approved test material only. Even if the GitHub repository is private, the hosted service receives files uploaded to its app. This is not approved WHH infrastructure. No API token is committed to GitHub; `.streamlit/secrets.toml` is ignored.

## Current release testing

Code tests: **39 passed, 9 subtests** as of 2026-12-02 in the build environment. These do not substitute for a live hosted-model call or a new end-to-end CommCare XML import. `pyxform` was not available in this build environment, so the final XForm compiler could not be executed here.
