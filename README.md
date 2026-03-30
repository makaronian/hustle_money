# hustle_money

Test version of a personal finance diary for Windows (Python + tkinter).

## Run

1. Install Python 3.10+.
2. Install dependencies:
   - `pip install -r requirements.txt`
3. Start app:
   - `python finance_diary_app.py`

## Features in test version

- Manual entry: type (income/expense), category, amount.
- Basic validation for required fields and numeric amount.
- Import from `.xlsx`.
- In-memory table view of loaded and manually added records.

## Excel format for import

Required columns:

- `Тип` (`Доход` or `Расход`; also supports `income`/`expense`, `+`/`-`)
- `Категория`
- `Сумма`

Optional column:

- `Дата` (examples: `2026-03-30`, `30.03.2026`, `30/03/2026`)

Example:

| Дата       | Тип    | Категория | Сумма |
|------------|--------|-----------|-------|
| 2026-03-28 | Расход | Еда       | 450   |
| 2026-03-29 | Доход  | Зарплата  | 120000|
