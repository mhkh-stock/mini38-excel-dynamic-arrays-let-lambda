# Data dictionary — Mini #38 (SAMPLE)

Saffron Shelf is fictional; all 36 orders are invented SAMPLE data.

| Column | Meaning |
|---|---|
| order_id | SS-001 … SS-036 |
| order_date | Nov 2026 |
| region | Islamabad, Karachi, Lahore, Peshawar |
| category | Spices, Dry Fruit, Tea, Honey |
| product | 8 SAMPLE products, 2 per category |
| channel | Online / Retail |
| quantity, unit_price_pkr, discount_pct | order inputs |
| revenue_pkr | quantity * unit_price * (100 - discount) / 100 |
| cost_pkr | quantity * unit cost |
| order_code | order_id\|region\|channel (packed for TEXTSPLIT lesson) |
