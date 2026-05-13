# 🍽️ Cloud Kitchen PNL Dashboard

## Quick Start

```bash
# 1. Place the data file next to app.py
cp Kittchen_PNL_Data.xlsx kitchen_dashboard/

# 2. Install dependencies
pip install -r requirements.txt

# 3. Run the app
streamlit run app.py
```

The app will open at **http://localhost:8501**

---

## Environment

| Tool      | Version  |
|-----------|----------|
| Python    | 3.10+    |
| Streamlit | 1.57.0   |
| Pandas    | 3.0.2    |
| Plotly    | 6.7.0    |
| openpyxl  | 3.1+     |
| NumPy     | 1.26+    |

---

## Dashboard Structure

### Tab 1 — Kitchen Level PNL
- **Filters**: Store, Month, Zone, Revenue Cohort, CM Cohort, EBITDA Category, EBITDA Cohort
- **Range sliders**: EBITDA range, Net Revenue range, GM% range
- **Kitchen Snapshot table**: Per-store monthly Net Revenue (₹L), GM%, EBITDA (₹L), EBITDA%
- **Charts**: Monthly Revenue vs EBITDA, Revenue by City, EBITDA category breakdown, GM% trend by zone

### Tab 2 — Variance Level PNL
- **Top filter**: Variance buckets → (a) Var < 2%, (b) Var 2–3%, (c) Var 3–5%, (d) Var > 5%
  - *Variance % = Variance / Ideal Food Cost × 100*
- **Sub-dashboard 1**: Average Variance % by Revenue Category × Month (pivot table + line chart)
- **Sub-dashboard 2**: Count of Stores by Revenue Category × Month (pivot table + stacked bar)
- **Bonus**: Full heatmap of Variance% per Store × Month + Zone trend with thresholds

---

## Performance Optimizations
- `@st.cache_data(ttl=300)` — data is cached for 5 minutes, enabling near-real-time refresh without re-reading the file on every interaction
- All derived columns (GM%, EBITDA%, VAR%, buckets) computed once at load time
- Filters applied in-memory on the cached DataFrame
