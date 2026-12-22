---
name: petpooja
description: Read and manage the user's own Petpooja restaurant account with the petpooja command. Use for restaurant sales, top or falling items, channel and discount questions, stock, variance, food cost, recipes, menu prices, item on/off, photos, tax or publishing to Zomato and Swiggy.
---

Run `petpooja --help` and `petpooja <command> --help` for exact options. Add `--demo` to practise on an invented restaurant.

## Rules
1. Reading is free: `insights`, `report`, `reports`, `sales`, `items`, `stock`, `variance`, `food-cost`, `recipes`, `movement`, `purchases`, `publish-status`.
2. Every change command (`set`, `reprice`, `switch`, `tax`, `image`, `add`, `bulk`, `publish`, `count`) only writes a plan. Show the user every line, old to new, and ask.
3. Run `petpooja apply <id> --yes` only after the user approves that exact plan. Approval of one plan never covers another.
4. If a plan ends "sent, unconfirmed", do not make another one. Ask the user to check the portal.
5. The first use of any kind of change should be one unimportant item.
6. `publish` sends the whole current menu to the platform, not just the last edit. Say so.
7. On "Session expired", ask the user to run `petpooja login`. Never ask for an OTP or password, and never read or print files in `.petpooja`.
8. Do not use `--show-customers` unless the user asks for customer details.
9. Run one command at a time.

## Reading the numbers
- `insights` compares full days before GST. Give the period with every figure.
- `variance` needs physical counts. If it says none were entered, say real variance is unknown; do not estimate it.
- Food cost far above 100% usually means a unit mistake in a recipe, such as kg for grams.
