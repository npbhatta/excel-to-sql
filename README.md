# DEA Lot Update — SQL Generator (Python Web UI)

## Setup & Run

### 1. Install dependencies
```bash
pip install flask openpyxl
```

### 2. Run the app
```bash
python app.py
```

### 3. Open in browser
```
http://localhost:5000
```

## How to use
1. Open http://localhost:5000 in your browser
2. (Optional) Change table names in config if needed
3. Upload your Excel sheet (.xlsx)
4. Click "Generate SQL File"
5. Preview the records and verify
6. Download .sql file or copy to clipboard
7. Run the SQL on your database

## Excel Format Expected
| Column A | Column B   | Column C |
|----------|------------|----------|
| id       | Lot Number | Exp Date |
| 368      | LK0075     | 11/01/2025 |

## What the SQL does
- Step 1: Updates child table (reconcillation) by Excel id
- Step 2: Updates parent table via dea_controlled_substance_id
- Step 3: Updates parent directly only if id not found in child
