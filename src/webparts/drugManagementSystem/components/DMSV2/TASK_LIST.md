# DMSV2 Master Task List (Phased)

## Phase A — Architecture Setup
- [x] Create `components/DMSV2` folder structure by module.
- [x] Add `Models`, `Store` (Jotai atoms), and `Services` wrapper layer.
- [x] Add baseline `style.css` and reusable page shell using existing Common components.

## Phase B — Module UI Pages
- [x] Add scaffold pages for Dashboard, Templates, Categories, Drugs, CTDFolders, Documents, Reports, UserManagement.
- [ ] Replace scaffold placeholder data with real service-driven data in each module.

## Phase C — CRUD Wiring (Service-only)
- [ ] Templates CRUD via `DmsService` wrapper only.
- [ ] Categories hierarchy CRUD with cascading dropdown behavior.
- [ ] Drugs CRUD and selection binding for document workflow.
- [ ] CTD folder tree CRUD with parent-child validations.
- [ ] Documents CRUD + lifecycle transitions.
- [ ] User management CRUD + permission matrix.

## Phase D — Workflow & Permissions
- [ ] Implement workflow state machine (Draft → Final/Rejected).
- [ ] Enforce role visibility and action guards using Jotai permission atoms.
- [ ] Add audit log writes for all transitions/actions.

## Phase E — Reports
- [ ] Integrate Recharts for required charts.
- [ ] Add export flows (Excel/PDF/Email).

## Phase F — Playwright Automation
- [x] Create phase-based test file skeletons.
- [ ] Implement role-based auth tests.
- [ ] Implement CRUD test coverage for every module.
- [ ] Implement workflow, reports, and permissions validation tests.

## Notes
- Reuse mandatory components from `components/Common` (`DetailList`, `ReactDropdown`, dialogs, loader, import/upload controls).
- Do not place SharePoint calls directly in UI components; use service wrapper only.
- Keep business logic separate from UI layer.
