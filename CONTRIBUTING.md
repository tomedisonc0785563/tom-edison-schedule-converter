# Contributing

Thanks for looking at this project. It is a small, practical tool built for
one catering team's daily driver schedules, so contributions that keep it
simple and reliable are the most welcome.

## Running the tests

```bash
python -m venv .venv
.venv\Scripts\activate        # Windows
# source .venv/bin/activate   # Mac/Linux
pip install -r requirements.txt
python test_sheet_output.py
xvfb-run -a python test_app_sheet.py   # Linux only; Windows runs it directly
```

The tests that compare against real day sheets skip themselves when the
input files are not present (those files hold real order data and are not
in the repo). The synthetic-fixture test in `test_sheet_output.py` always
runs and covers the sheet writer end to end.

## Ground rules

- **No real customer data in the repo.** Fixtures and samples must use
  fictional names, addresses and phone numbers. `make_sample.py` is the
  example of how the sample data should look.
- **No secrets.** Never commit `credentials.json`, `token.json` or a
  `sheet_config.json` with a real spreadsheet ID — `.gitignore` already
  excludes them; keep it that way.
- **Keep the converter offline-first.** The Excel path must work with no
  account, no network and no setup. Google Sheets is an optional output,
  never a requirement to run.
- **Match the existing style.** Small functions, plain comments that say
  why a rule exists, and a test for any new mapping rule.
