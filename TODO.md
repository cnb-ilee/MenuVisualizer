# TODO List

## Core Parser Framework
- [ ] Design base class `BasePOSParser` to establish interface protocols.
- [ ] Write `KwickPOSParser` utilizing Pandas to extract tiered groups from Excel rows.
- [ ] Construct automated integration scripts to catch unassigned modifiers.

## Frontend UI Architecture
- [ ] Stub out layout inside `templates/index.html`.
- [ ] Configure `static/css/styles.css` using CSS Variables (`--main-font-size`, `--tree-width`).
- [ ] Implement JavaScript tree component utilizing `<details>` and `<summary>` nodes.
- [ ] Validate multi-line wrapping layouts using long Korean string edge-cases.

## Calculations & Flags (Hooks)
- [ ] Create a math module to handle dual-pricing schemas (Cash Discount vs Credit Base).
- [ ] Write threshold verification rules to check if child modifier prices exceed parent base totals.