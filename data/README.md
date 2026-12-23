# data/runbook.json

All runbook content lives in `runbook.json`. Edit it and reload the page. No build step.

## Rows
Each section in `sections` has `num`, `title`, `rows`, `stop`, and `stopKind` (`STOP` or `HOLD`).
A row has `action`, `check`, `expected`, and `when`. Row IDs (3.01, 3.02) are generated in order after filtering. The final STOP or HOLD row is generated from `stop` (ID nn.99).
Never invent versions, commands, ports, or durations. Write `VERIFY in Cisco docs` instead.

## Step owners
The form shows one owner box per section. The name fills every row in that section, including the STOP or HOLD row. A section with `ownerFrom` gets no box and uses that form input instead (Rollback uses `rollbackOwner`). A row with its own `owner` keeps it.

## Placeholders and tokens
Placeholders are written like `<Window>` and render red. `tokens` maps a placeholder to a key in the form inputs (for example `<Window>` to `window`). If that input is filled in, the placeholder is replaced with the value. Otherwise it stays red. Placeholders not in `tokens` (for example `<Freeze Start>`) always stay red.

## when filters
`when` is `null` (always kept) or an object:
- `upgradeType`: list of `in_place`, `new_build`, `mixed`. The row is kept if the chosen type is listed.
- `components`: list of component ids. The row is kept if at least one is in scope.
Both keys are optional. When both are present, both must match.
Certificate rows must only use `new_build` and `mixed`.

## Open items
Each item has `resolvedBy`, a list of input keys. The item is dropped when all those inputs are filled. An empty list means the item is never dropped automatically.

## Other lists
`risks` and `contacts` are copied into sections 13 and 14. Risks accept `when` like rows. Keep the JSON valid and avoid the em dash character.
