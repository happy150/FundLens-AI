# FundLens AI

FundLens is a local prototype for turning short options-trade messages into a reviewable trading journal. It was inspired by a real workflow in which a trader shares brief messages and wants to maintain records in a spreadsheet. The current project uses fictional and test data.

The project explores a practical question: **how can an AI-assisted workflow help organise short messages while making its mistakes visible to the person using it?**

## What the prototype does

- Uses a local Ollama language model to suggest fields for an options entry or exit. The user reviews and confirms the details; the model can be wrong.
- Stores confirmed records in SQLite, with editing and full-exit recording. Imported entries with an unknown status are labelled `unverified`.
- Provides a read-only FastAPI service and a Gradio interface that can fetch trade records through that API. Other operations in this prototype still access SQLite directly.
- Generates a formatted Excel report from the database. The report is a separate export; edits in Excel do not update SQLite.
- Searches locally indexed pasted notes or UTF-8 text files using embeddings, then displays retrieved passages alongside an AI-drafted answer. PDF ingestion is not implemented.
- Evaluates the processed entry-interpretation pipeline on labelled synthetic examples, displays field and whole-message results, and allows optional local review notes.

## Stack

Python, Gradio, FastAPI, SQLite, openpyxl, Ollama, `qwen3:0.6b`, and `nomic-embed-text`. For the small RAG prototype, note embeddings are stored as JSON in a local SQLite database and compared using cosine similarity. It is not a dedicated production vector database.

## Example workflow

```text
long Nifty 25000 call 120
```

1. The local model proposes entry details.
2. The user checks and corrects the fields.
3. The app saves the confirmed entry to SQLite.
4. The user can record a full exit after selecting and confirming the trade.
5. The user can export a separate Excel report.

The example does not include an expiry or quantity; the prototype allows them to be left blank. It does not place trades with a broker.

## Evaluation and limitations

In one local run using `qwen3:0.6b`, the processed entry pipeline matched 40 of 42 fields and 4 of 6 complete messages on a small set of synthetic cases. Two strike fields were incorrect. The dashboard also includes a conservative strike review check, designed after examining some of those errors. Those examples are **development examples for the check**, not an independent evaluation. Results may vary, and the sample is too small to establish real-world reliability.

The check only flags possible issues in the evaluation dashboard; it does not automatically correct values or block saving in the main entry form. RAG outputs may contain errors even when passages are displayed. Review both the source and the answer.

Other current limitations:

- Local, test-data prototype; it is not yet hosted for remote phone access and has no login or multi-user controls.
- No live market prices, broker integration, Telegram connection, partial exits, or automatic syncing back from an edited Excel report.
- Profit/loss calculations for a full exit use the entered number of units and exclude fees and other costs. Missing quantities cannot produce a complete P&L.
- Historical imports without a confirmed status remain `unverified`; that does not mean they are open.
- The API and language model are intended to run locally. Do not expose the API publicly without adding appropriate security.

## Project files

| File | Purpose |
| --- | --- |
| `fundlens_quality_review_app.py` | Main Gradio interface, local notes prototype and evaluation dashboard |
| `fundlens_app.py` | Entry interpretation and shared validation helpers |
| `fundlens_exit_v2.py` | Local model-based exit-message interpretation |
| `fundlens_api.py` | Read-only FastAPI endpoints |
| `fundlens_api_frontend.py` | Loads the trade table through the local API |
| `fundlens_db_app_editable.py` | Supporting app module used by the API-connected frontend |
| `init_db.py` | Creates an empty trades table without deleting existing records |

## Run locally on Windows

The prototype was developed using Windows and Python 3.14. You also need Ollama installed and running locally. The model downloads need an internet connection and disk space.

1. In the project folder, create a virtual environment and install dependencies:

```cmd
py -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements.txt
```

2. Download the two models:

```cmd
ollama pull qwen3:0.6b
ollama pull nomic-embed-text
```

3. Initialise the empty database:

```cmd
.venv\Scripts\python.exe init_db.py
```

4. Start the API and keep this CMD window open:

```cmd
.venv\Scripts\python.exe -m uvicorn fundlens_api:app --host 127.0.0.1 --port 8000
```

5. Open a second CMD window in the project folder and start the interface:

```cmd
.venv\Scripts\python.exe fundlens_quality_review_app.py
```

Open the local URL printed in CMD. The API's interactive documentation is available at `http://127.0.0.1:8000/docs` while it is running.

## Data and privacy

The app creates local database and report files while running. The repository's `.gitignore` excludes databases, spreadsheets, text notes, environment files and common generated files. Check the files and staged changes before publishing: ignore rules do not guarantee that code or screenshots contain no private information.

## Future work

Potential improvements include a more representative evaluation set, better handling of ambiguous messages, partial exits, secure remote access, Telegram integration and a more scalable database and deployment. Features should be validated with user feedback and labelled test data before being relied on.

## Development

This is a learning project developed with AI coding assistance and iterative local testing. The purpose is to understand the workflow, implementation choices, observed failures and limitations as well as the code itself.
