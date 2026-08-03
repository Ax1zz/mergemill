# Contributing to mergemill

Thanks for considering it. This is a small, deliberately narrow tool, and the goal is to keep it
that way while making it correct for more people's real documents.

## Getting set up

```bash
git clone https://github.com/Ax1zz/mergemill.git
cd mergemill
python -m venv .venv && source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -e '.[dev]'
pytest
```

You should see 204 tests pass. If they don't, that's a bug worth reporting on its own.

## The most valuable contribution: a new preflight rule

Preflight is the reason this tool exists. If you have ever generated a batch of documents and
discovered afterwards that something was silently wrong, that experience is a preflight rule
waiting to be written — and it is worth more than any feature.

Rules live in `src/mergemill/preflight.py`. Each is a pure function of
`(dataset, template, options)` that appends `Finding` objects. Nothing there touches the
filesystem, so rules are easy to test.

A good rule:

- **Describes the consequence, not the condition.** Not "column count mismatch" but "these
  documents would leave the fee blank".
- **Names the offending rows.** "row 47" beats "some rows".
- **Suggests the fix.** The did-you-mean in E002 is the model.
- **Is an error only if the output would be wrong or lost.** Anything mergemill can safely fix
  by itself is a warning.

Pick the next free code in the `E0xx` / `W1xx` sequence, add it to the table in `README.md`,
`README.ru.md` and `SPEC.md`, and add tests to `tests/test_preflight.py`.

## Testing

Tests build real `.docx` and `.xlsx` files using the `make_docx` / `make_xlsx` / `make_csv`
fixtures in `conftest.py`. Please don't introduce mocks for Office files: the entire product is
about handling real OOXML correctly, so a test against a fake tests nothing.

Cases that are genuinely worth covering, because they have all broken something before:

- Data containing `&`, `<` or `>` — an unescaped ampersand produces a document Word refuses to open
- Non-Latin text in both content and filenames
- A placeholder split across Word runs (Word does this whenever formatting changes mid-typing)
- Filenames that collide only by case — on Windows and macOS that is still an overwrite
- Blank cells, which must never render as the word `None`

## Reporting a bug

Please include:

1. What you ran, verbatim.
2. `mergemill --version` and your Python version.
3. The output of `mergemill inspect your-template.docx`.
4. A **minimal** template and spreadsheet that reproduce it.

Please strip real client data first. If you cannot share the file, `mergemill inspect` output plus
your column headers is usually enough to work from.

## Pull requests

- One change per PR.
- Add tests. A bug fix without a regression test tends to come back.
- Run `pytest` before pushing.
- Keep comments focused on *why*, not *what* — the code already says what it does.
- Public functions get a docstring; a one-liner is fine.

## Things that are deliberately out of scope

These have been considered and rejected on purpose, to keep the tool sharp. A PR adding one will
probably be declined, though a persuasive argument is always welcome in an issue first.

- Sending email. mergemill produces files; your mail client sends them.
- Cloud storage connectors. Download the file and point mergemill at it.
- A template editor. Word already exists.
- Any network call at runtime, for any reason, including telemetry.
- Legacy `.doc` and `.xls` binary formats.

## Design rules worth knowing before you change things

- **Preflight and run must never disagree.** Both build their contexts through `context.py` for
  exactly this reason. If they diverged, preflight would validate something other than what gets
  generated, and the whole tool becomes untrustworthy.
- **Never leave a partial file.** Documents are built in a scratch directory and moved into place
  only once complete. A half-written `.docx` in the output folder looks finished, and someone will
  eventually email it to a client.
- **One bad row must not abort the batch.** Failures are collected and reported at the end.
- **Errors are for humans.** Say what went wrong, where, and what to do about it.

## Licence

By contributing you agree your work is licensed under the MIT Licence.
