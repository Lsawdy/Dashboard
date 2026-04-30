# KTT Internal Web System

Flask-based internal web application for two connected work areas:

1. `Costing Dashboard`
   Upload raw or normalized costing files and review budget, actual cost, margin, overbudget, saving, variance, and package-based project structure without double counting package components.

2. `Operations System`
   Manage operational data for:
   - Operational Dashboard
   - Purchase Orders
   - Inventory Transactions
   - Stock Summary
   - Master Data

## Folder Structure

```text
construction_app/
├── app.py
├── database.py
├── services.py
├── static/
│   ├── css/
│   │   └── app.css
│   └── js/
│       └── app.js
└── templates/
    ├── base.html
    ├── costing_dashboard.html
    ├── operations_dashboard.html
    ├── purchase_orders.html
    ├── inventory_transactions.html
    ├── inventory_summary.html
    └── master_data.html
```

## Main Routes

- `/costing-dashboard`
- `/operations/dashboard`
- `/purchase-orders`
- `/inventory/transactions`
- `/inventory/summary`
- `/master-data`

## Main API Routes

- `POST /api/costing/analyze`
- `GET/POST /api/po`
- `PUT/DELETE /api/po/<id>`
- `GET/POST /api/stock-transactions`
- `PUT/DELETE /api/stock-transactions/<id>`
- `GET /api/stock-summary`
- `GET/POST/PUT/DELETE /api/master/items`
- `GET/POST/PUT/DELETE /api/master/suppliers`
- `GET/POST/PUT/DELETE /api/master/projects`
- `GET/POST/DELETE /api/master/units`

## Database Design

SQLite local database is initialized automatically on first request.

Main tables:

- `suppliers`
- `projects`
- `units`
- `items`
- `purchase_orders`
- `stock_transactions`

Inventory uses a perpetual method:
- stock is not stored as a static number
- stock balance is calculated from transaction history
- `IN` and `RETURN` add stock
- `OUT` reduces stock
- `ADJUSTMENT` applies signed correction

## Run

From the repository root:

```powershell
python -m flask --app construction_app.app run
```

Then open:

```text
http://127.0.0.1:5000
```

## Notes

- SQLite file is created automatically and is ignored by `.gitignore`.
- Costing analysis reuses the existing costing normalization logic from the current project.
- The first version does not include login yet.
