![Your Petpooja, from the terminal. Unofficial.](docs/images/banner.png)

# petpooja-cli

[![tests](https://github.com/ayush-5791/petpooja-cli/actions/workflows/test.yml/badge.svg)](https://github.com/ayush-5791/petpooja-cli/actions/workflows/test.yml)
![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue)
![Mac, Windows, Linux](https://img.shields.io/badge/runs%20on-Mac%20%7C%20Windows%20%7C%20Linux-informational)
[![MIT](https://img.shields.io/badge/licence-MIT-green)](LICENSE)

**An unofficial command line for your own Petpooja account.** Ask what is selling, find stock that has gone missing, and
change your menu with a preview and a backup every time. Use it yourself, or let an AI assistant use it for you.

![Demo: insights, then a price change planned and applied](docs/images/demo.gif)

## Try it in one minute, without an account

You need [Python 3.10 or newer](https://www.python.org/downloads/). On Windows, tick **Add python.exe to PATH** when installing it.

**Mac or Linux**

```bash
python3 -m pip install --user pipx
python3 -m pipx install https://github.com/ayush-5791/petpooja-cli/archive/refs/heads/main.zip
python3 -m pipx ensurepath
```

**Windows** (PowerShell)

```powershell
py -m pip install --user pipx
py -m pipx install https://github.com/ayush-5791/petpooja-cli/archive/refs/heads/main.zip
py -m pipx ensurepath
```

Open a new terminal, then:

```bash
petpooja --demo insights
petpooja --demo variance
petpooja --demo reprice --category "South Indian" --percent 5 --area Zomato
```

`--demo` uses an invented restaurant. It needs no sign-in, never goes online, and cannot touch a real menu.

## Use it with your own account

> [!WARNING]
> - This is **not made, approved or supported by Petpooja**.
> - It signs in as you and uses the same web addresses as the Petpooja portal. **Petpooja's terms restrict automated
>   submission of content and reverse engineering**, so using it may breach your agreement and could cost you your
>   account. Read their terms, or ask them, and decide for yourself.
> - It can change a **live** menu. Read [what has been tested](#what-has-been-tested) before you use `apply`.
> - The portal can change at any time and break it. There is no warranty.

```bash
petpooja login
```

A Chrome window opens (Edge if you do not have Chrome) and you sign in with your own OTP. The tool never asks for your
password or OTP. Your session, plans and backups stay on your computer, in the `.petpooja` folder of your home folder.
**Never share that folder:** `session.json` lets anyone into your account. There is no server and no tracking; the tool
talks only to Petpooja.

## Use it with an AI assistant

Any assistant that can run commands on your computer can use this. There is a ready-made skill in
[skills/petpooja/SKILL.md](skills/petpooja/SKILL.md). For Claude Code, copy the `skills/petpooja` folder into
`~/.claude/skills/`. Then ask things like:

- "Which items grew most this month, and which fell?"
- "Which best sellers have no recipe, so my stock is wrong?"
- "Plan a 5% rise on Zomato for South Indian. Show me before you send anything."

The assistant should run `apply` only after you approve the plan. `--yes` is a reminder, not a lock: an assistant that
can run commands can also type it. What it reads is also sent to your AI provider.

## What you can read (changes nothing)

```bash
petpooja insights --days 28          # sales, channels, discounts, busy hours, rising and falling items
petpooja reports                     # list every report
petpooja report 5 --from 2026-12-01 --to 2026-12-21 --csv days.csv
petpooja items paneer
petpooja publish-status              # when Zomato, Swiggy etc. last received your menu
petpooja stock --negative
petpooja variance --from 2026-12-01 --to 2026-12-21
petpooja food-cost --from 2026-12-01 --to 2026-12-21
petpooja recipes --missing           # best sellers that use no stock because they have no recipe
```

### A management workbook that fills itself

```bash
petpooja sheet kitchen.xlsx --name "My Kitchen"     # add --cloud-kitchen if you have no tables
```

Makes an Excel workbook with a dashboard, daily and weekly sales, monthly profit, expenses, menu ranking, store room gap and
payout check. Run it again and it reads only the new days; what you typed in the yellow cells is kept. It never changes
anything in Petpooja. App charges are estimated until you type them, and the workbook says so.
`--swiggy annexure.csv` fills Swiggy's charges from its order annexure. `petpooja days` prints sales by day and channel.

Customer names, phones and addresses are hidden in reports unless you add `--show-customers`.

![Stock variance: counted against book](docs/images/variance.png)

Variance only means something if you enter physical counts. Without them the tool says so.

## What you can change (always in two steps)

```bash
petpooja switch "Masala Dosa" --off --area Swiggy   # 1. makes a plan, sends nothing
petpooja apply 1a2b3c4d --yes                       # 2. sends that exact plan
```

| Command | Plans |
|---|---|
| `set` | name, price, description, packing charge, short code, HSN, goods/services |
| `reprice` | a rise or cut by % or rupees, by category and area |
| `switch` | on/off everywhere or in one area; recommended, online, captain, kiosk and more |
| `tax` | which tax applies to an item |
| `image` | a new photo, for all platforms or one |
| `add` | new items from a CSV (`petpooja add --template new.csv`) |
| `bulk` | many edits from an edited backup sheet |
| `publish` | sends your **whole** current menu to a platform |
| `count` | a physical stock count (`petpooja count-sheet count.csv`) |

`apply` stops if anything in the plan moved since you made it, saves a backup, sends each plan only once, reads the
result back, and lists anything else that changed. There is no undo command: use the backup to put things back.

## What has been tested

Used with one outlet, on a Mac. Please [report what works and what does not](https://github.com/ayush-5791/petpooja-cli/issues).

| Part | Status |
|---|---|
| Reports, insights, stock, variance, food cost | Used on a live account |
| `set` | Used live, for one description |
| `reprice`, `switch`, `tax`, `image`, `add`, `bulk`, `publish`, `count` | **Never sent to a live account.** Automated tests and unsent plans only |
| Windows and Linux | Automated tests only, including opening the sign-in browser. Not yet used with a live account |
| Accounts with several outlets | Not tried |

For anything marked never sent, start with one unimportant item and check it in the portal.

## Contributing

Bug reports from real outlets are the most useful thing you can send, above all from Windows and multi-outlet accounts.
See [CONTRIBUTING.md](CONTRIBUTING.md). **Never post real menus, sales, customer details or anything from `~/.petpooja`.**

[MIT licence](LICENSE). Petpooja, Zomato and Swiggy are trademarks of their owners, who have no part in this project.
