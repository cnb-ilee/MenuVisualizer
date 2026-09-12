# Project Agenda: POS Menu Auditor

## Phase 1: Foundation & Data Normalization (Current Focus)
- [ ] Establish the unified JSON schema for menu hierarchies.
- [ ] Build the core data pipelines using Python and Pandas.
- [ ] Create the modular ingestion architecture to isolate POS-specific logic.

## Phase 2: User Interface & Visual Tree Engine
- [ ] Build the local web-based dashboard (Flask + HTML/CSS/JS).
- [ ] Implement the non-truncating, auto-wrapping left-pane tree viewer.
- [ ] Establish the configuration file (`styles.css`) for easy global color and font adjustments.
- [ ] Add the dual-pane dynamic binding logic to map left-pane node selections onto the right pane.

## Phase 3: Audit Engine & Business Logic
- [ ] Implement calculation hooks for price variance models (Cash, Credit, Delivery, Online).
- [ ] Build backend rule validations (flagging missing printer groups, abnormal pricing thresholds).
- [ ] Create visual indicator hooks (red highlighting) for invalid structures.

## Phase 4: Scaling & Expansion
- [ ] Author alternative import drivers for Toast and Clover exports.
- [ ] Optimize loading times for excessively deep nested menus.