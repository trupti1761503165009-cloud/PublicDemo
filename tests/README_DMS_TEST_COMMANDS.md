# DMS Playwright Commands (Run in your terminal)

## 1) Set environment variables

```bash
export DMS_BASE_URL="http://localhost:4321"
export DMS_ADMIN_USER="admin@example.com"
export DMS_ADMIN_PASS="Password@123"
export DMS_HR_USER="hr@example.com"
export DMS_HR_PASS="Password@123"
export DMS_MEMBER_USER="member@example.com"
export DMS_MEMBER_PASS="Password@123"
```

## 2) Run full phase suite

```bash
npx playwright test tests/master_phase1_auth.spec.ts \
  tests/phase2_dashboard.spec.ts \
  tests/phase3_templates.spec.ts \
  tests/phase4_categories.spec.ts \
  tests/phase5_drugs.spec.ts \
  tests/phase6_ctdfolders.spec.ts \
  tests/phase7_documents.spec.ts \
  tests/phase8_workflow.spec.ts \
  tests/phase9_reports.spec.ts \
  tests/phase10_permissions.spec.ts --reporter=list
```

## 3) Run role-wise smoke subsets

### Admin
```bash
npx playwright test tests/master_phase1_auth.spec.ts tests/phase2_dashboard.spec.ts tests/phase3_templates.spec.ts tests/phase4_categories.spec.ts tests/phase5_drugs.spec.ts tests/phase6_ctdfolders.spec.ts tests/phase7_documents.spec.ts tests/phase9_reports.spec.ts tests/phase10_permissions.spec.ts --grep "Admin|admin"
```

### HR
```bash
npx playwright test tests/master_phase1_auth.spec.ts tests/phase3_templates.spec.ts tests/phase4_categories.spec.ts tests/phase9_reports.spec.ts tests/phase10_permissions.spec.ts --grep "HR|hr"
```

### Member
```bash
npx playwright test tests/master_phase1_auth.spec.ts tests/phase7_documents.spec.ts tests/phase8_workflow.spec.ts tests/phase10_permissions.spec.ts --grep "Member|member"
```

## 4) Open HTML report

```bash
npx playwright show-report
```
