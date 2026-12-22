# Contributing

```bash
git clone https://github.com/ayush-5791/petpooja-cli
cd petpooja-cli
python -m venv .venv          # then activate it
pip install -e . pytest
pytest
```

The tests never go online. `petpooja --demo` answers from `pp_demo.py`.

- **Reports of real use** are most wanted: say your system, the command, what you expected and what happened.
- **Never include** real menus, sales, customer details, session files or OTPs. Change names and numbers first.
- A new kind of change must make a plan, back up, send once, and read the result back, with a test for each. Add it to
  `UNPROVEN` in `petpooja.py` until someone has confirmed it on a live account.
- Pull requests that get around sign-in, OTP, rate limits or bot checks will not be accepted. Nor will anything that
  reads an account the user does not own.

| File | What it does |
|---|---|
| `petpooja.py` | sign-in, session, plans, backup, apply, sheet edits |
| `pp_menu.py`, `pp_itemform.py` | on/off, repricing, tax, photos, new items, publishing |
| `pp_reports.py` | reports and insights |
| `pp_inventory.py` | stock, variance, food cost, recipes, counts |
| `pp_demo.py` | the invented restaurant |
| `docs/make_images.py` | redraws the README pictures |
