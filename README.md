# Obras Sociais — Basket Delivery Tracker

A small, mobile-first [Streamlit](https://streamlit.io) app for checking in
basket (*cesta*) deliveries for the **December 2026** distribution. Volunteers
search for a student, guardian or CPF, confirm the delivery with one tap, and
the result is written straight back to a shared spreadsheet on Google Drive.

It is a trimmed-down sibling of the Pastoral Social registry app: same Drive
read/write structure and the same protections against lost updates, but with a
single delivery, a single search box and no admin mode.

## Features

- **One search box** over *student name*, *guardian name* and *guardian CPF*:
  - partial matches (any fragment of a name or CPF);
  - accent- and case-insensitive (`joao` finds `JOÃO`);
  - CPF with or without punctuation (`431.733.938-21`, `43173393821`, `733.938`);
  - matches are highlighted in yellow.
- **One action:** `📦 Marcar Dez/26`, with a confirmation dialog. Once marked,
  the button becomes a disabled `✅ Dez/26 OK`.
- **Live write-back** to the `Obras Sociais` sheet of `cadastro.xlsx` on Google Drive.
- Safe for several people marking deliveries at the same time (see
  [Data-safety design](#data-safety-design)).

## The spreadsheet

The app reads and writes the sheet named **`Obras Sociais`** in `cadastro.xlsx`
(other sheets in the workbook are left untouched). Headers are on row 1 and are
matched **by name**, ignoring case, accents and extra spaces — column order does
not matter.

| Column                      | Used for                                        |
|-----------------------------|-------------------------------------------------|
| `NOME DO ALUNO`             | Searched; part of the record identity           |
| `RESPONSÁVEL PELA RETIRADA` | Searched; part of the record identity           |
| `CPF RESPONSÁVEL`           | Searched; part of the record identity           |
| `Unidade`                   | Displayed                                       |
| `Cesta Entregue`            | Written: `OK` when the basket has been delivered |

Optional audit columns — if a header with one of these names exists, the app
fills it in; if not, it is simply skipped:

- `Salvo no App` — when the volunteer pressed *Confirmar*
- `Gravado na Planilha` — when the file was actually written

Because the sheet has no ID column, a record is identified by the combination
of student + guardian + CPF (compared without accents, case or CPF punctuation).

## Setup

### 1. Requirements

```
pip install -r requirements.txt
```

### 2. Google Drive access

1. Create a Google Cloud **service account** and download its JSON key.
2. Share `cadastro.xlsx` on Drive with the service account's e-mail, as **Editor**.
3. The file must be a real `.xlsx` stored on Drive (not a native Google Sheet).

### 3. Secrets

Create `.streamlit/secrets.toml` locally, or paste the same keys into the
*Secrets* panel on Streamlit Community Cloud:

```toml
# Direct download URL used to READ the file (Drive "uc?export=download" link
# or any URL that serves the .xlsx)
GITHUB_RAW_URL = "https://drive.google.com/uc?export=download&id=<FILE_ID>"

# Drive file id used to WRITE the file
GDRIVE_FILE_ID = "<FILE_ID>"

# The service-account JSON key, as a single string
GDRIVE_SA_CREDENTIALS = '''
{ "type": "service_account", "project_id": "...", ... }
'''
```

> The key is called `GITHUB_RAW_URL` for compatibility with the reference app;
> it does not have to point at GitHub.

If `GDRIVE_FILE_ID` / `GDRIVE_SA_CREDENTIALS` are missing, the app shows a
warning and **disables marking** (it never pretends to have saved).

### 4. Run

```
streamlit run main.py
```

To deploy, point Streamlit Community Cloud at this repository with `main.py`
as the entry point.

## Data-safety design

Every write replaces the **entire** workbook on Drive, so a naive
implementation would silently lose a delivery whenever two people save at once,
or when the spreadsheet changed since the page was loaded. The app guards
against this:

- **Global write lock.** The whole *download → modify → upload* cycle runs under
  one process-wide lock, so concurrent saves are serialized instead of
  overwriting each other.
- **Fresh read before every write.** The row and columns are located in the
  just-downloaded file — never from the cached copy (up to 5 minutes old).
  Rows inserted or removed in the spreadsheet meanwhile cannot make the app mark
  the wrong person.
- **Lookup by identity and header name, not by position.** The sheet is found by
  name, columns by header, the row by student + guardian + CPF.
- **Abort on any doubt.** If the record is not found, appears more than once, or
  a required sheet/column is missing or duplicated, nothing is changed and an
  error is shown.
- **Never overwrite existing content.** If `Cesta Entregue` already says `OK`
  (someone else marked it first) nothing is rewritten; if it contains any other
  text, the save is refused.
- **Honest UI.** `OK` is shown on screen only after Drive confirms the write; a
  failed save leaves the button available. The on-screen overlay is keyed by
  record identity, not row number.
- **Cache refresh.** The data cache is cleared after each save so other sessions
  see the change.

### Known limitations

- The lock is **per process**. Running several app instances against the same
  file is not protected.
- There is no version check against Drive: a person editing the file **directly
  in Drive/Excel** during the few seconds between download and upload could have
  that edit overwritten.
- Within a session, the data is cached for 5 minutes, so another operator's
  deliveries may take up to that long to appear (they cannot be double-marked
  or overwritten in the meantime).

## Project layout

```
main.py            # the whole app (UI, search, Drive read/write)
requirements.txt
```
