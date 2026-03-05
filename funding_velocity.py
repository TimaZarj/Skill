import sqlite3

conn = sqlite3.connect('C:/Users/Lenovo/workshop-claude-agents/data/startup-funding.db')
cur = conn.cursor()

# Get all funding rounds ordered by startup and date, then compute gaps between consecutive rounds
cur.execute("""
    WITH ordered_rounds AS (
        SELECT
            s.id as startup_id,
            s.name,
            s.industry,
            s.sub_industry,
            fr.stage,
            fr.funding_date,
            fr.amount_usd,
            fr.valuation_usd,
            ROW_NUMBER() OVER (PARTITION BY s.id ORDER BY fr.funding_date) as rn
        FROM startups s
        JOIN funding_rounds fr ON s.id = fr.startup_id
    ),
    gaps AS (
        SELECT
            a.startup_id,
            a.name,
            a.industry,
            a.sub_industry,
            a.stage as from_stage,
            b.stage as to_stage,
            a.funding_date as from_date,
            b.funding_date as to_date,
            ROUND(a.amount_usd / 1000000.0, 2) as from_amt_M,
            ROUND(b.amount_usd / 1000000.0, 2) as to_amt_M,
            CAST(julianday(b.funding_date) - julianday(a.funding_date) AS INTEGER) as days_gap
        FROM ordered_rounds a
        JOIN ordered_rounds b ON a.startup_id = b.startup_id AND b.rn = a.rn + 1
    )
    SELECT * FROM gaps WHERE days_gap > 0
    ORDER BY days_gap ASC
""")
gaps = cur.fetchall()
cols = ['startup_id','name','industry','sub_industry','from_stage','to_stage',
        'from_date','to_date','from_amt_M','to_amt_M','days_gap']

print("=== FASTEST INDIVIDUAL ROUND GAPS (Top 20) ===")
print(f"  {'Company':<20} {'Industry':<17} {'Transition':<22} {'From':>6} {'To':>7}  {'Gap':>5}")
print("  " + "-"*85)
for r in gaps[:20]:
    transition = f"{r[4]} -> {r[5]}"
    print(f"  {r[1]:<20} {r[2]:<17} {transition:<22} ${r[8]:>4}M  ${r[9]:>4}M   {r[10]:>4}d")

# Average gap per startup (companies with 2+ rounds)
cur.execute("""
    WITH ordered_rounds AS (
        SELECT
            s.id as startup_id, s.name, s.industry, s.sub_industry,
            fr.stage, fr.funding_date, fr.amount_usd,
            ROW_NUMBER() OVER (PARTITION BY s.id ORDER BY fr.funding_date) as rn,
            COUNT(*) OVER (PARTITION BY s.id) as total_rounds
        FROM startups s
        JOIN funding_rounds fr ON s.id = fr.startup_id
    ),
    gaps AS (
        SELECT
            a.startup_id, a.name, a.industry, a.sub_industry,
            a.total_rounds,
            CAST(julianday(b.funding_date) - julianday(a.funding_date) AS INTEGER) as days_gap,
            MIN(a.funding_date) OVER (PARTITION BY a.startup_id) as first_round,
            MAX(b.funding_date) OVER (PARTITION BY a.startup_id) as last_round
        FROM ordered_rounds a
        JOIN ordered_rounds b ON a.startup_id = b.startup_id AND b.rn = a.rn + 1
        WHERE julianday(b.funding_date) - julianday(a.funding_date) > 0
    )
    SELECT
        name, industry, sub_industry,
        total_rounds,
        ROUND(AVG(days_gap), 0) as avg_gap_days,
        MIN(days_gap) as min_gap_days,
        MAX(days_gap) as max_gap_days,
        first_round,
        last_round,
        CAST(julianday(last_round) - julianday(first_round) AS INTEGER) as total_span_days
    FROM gaps
    GROUP BY startup_id
    HAVING total_rounds >= 3
    ORDER BY avg_gap_days ASC
    LIMIT 20
""")
rows = cur.fetchall()

print("\n=== FASTEST OVERALL VELOCITY (avg gap, min 3 rounds) ===")
print(f"  {'Company':<20} {'Industry':<17} {'Rounds':>6} {'Avg Gap':>8} {'Min Gap':>8} {'Span':>7}")
print("  " + "-"*80)
for r in rows:
    print(f"  {r[0]:<20} {r[1]:<17} {r[3]:>6} {r[4]:>7}d  {r[5]:>6}d  {r[9]:>6}d")

# Stage-transition velocity: avg days between each stage pair
print("\n=== AVG DAYS BETWEEN STAGE TRANSITIONS (all companies) ===")
cur.execute("""
    WITH ordered_rounds AS (
        SELECT s.id, fr.stage, fr.funding_date,
               ROW_NUMBER() OVER (PARTITION BY s.id ORDER BY fr.funding_date) as rn
        FROM startups s
        JOIN funding_rounds fr ON s.id = fr.startup_id
    ),
    gaps AS (
        SELECT a.stage as from_stage, b.stage as to_stage,
               CAST(julianday(b.funding_date) - julianday(a.funding_date) AS INTEGER) as days_gap
        FROM ordered_rounds a
        JOIN ordered_rounds b ON a.id = b.id AND b.rn = a.rn + 1
        WHERE julianday(b.funding_date) - julianday(a.funding_date) > 0
    )
    SELECT from_stage, to_stage,
           COUNT(*) as n,
           ROUND(AVG(days_gap), 0) as avg_days,
           MIN(days_gap) as min_days,
           MAX(days_gap) as max_days
    FROM gaps
    GROUP BY from_stage, to_stage
    ORDER BY avg_days
""")
print(f"  {'Transition':<30} {'N':>4} {'Avg Days':>10} {'Min':>6} {'Max':>6}")
print("  " + "-"*60)
for r in cur.fetchall():
    transition = f"{r[0]} -> {r[1]}"
    print(f"  {transition:<30} {r[2]:>4} {r[3]:>9}d  {r[4]:>5}  {r[5]:>5}")

# Top velocity companies: full round history
print("\n=== FULL ROUND HISTORY: TOP 5 FASTEST COMPANIES ===")
cur.execute("""
    WITH ordered_rounds AS (
        SELECT s.id, s.name, s.industry,
               fr.stage, fr.funding_date, fr.amount_usd, fr.valuation_usd,
               ROW_NUMBER() OVER (PARTITION BY s.id ORDER BY fr.funding_date) as rn,
               COUNT(*) OVER (PARTITION BY s.id) as total_rounds
        FROM startups s
        JOIN funding_rounds fr ON s.id = fr.startup_id
    ),
    avg_gaps AS (
        SELECT a.id, a.name, a.industry, a.total_rounds,
               ROUND(AVG(julianday(b.funding_date) - julianday(a.funding_date)), 0) as avg_gap
        FROM ordered_rounds a
        JOIN ordered_rounds b ON a.id = b.id AND b.rn = a.rn + 1
        WHERE julianday(b.funding_date) - julianday(a.funding_date) > 0
        GROUP BY a.id
        HAVING a.total_rounds >= 3
        ORDER BY avg_gap ASC
        LIMIT 5
    )
    SELECT ag.name, ag.industry, ag.avg_gap,
           or2.stage, or2.funding_date,
           ROUND(or2.amount_usd/1000000.0, 2) as amt_M,
           ROUND(or2.valuation_usd/1000000.0, 0) as val_M,
           or2.rn
    FROM avg_gaps ag
    JOIN ordered_rounds or2 ON ag.id = or2.id
    ORDER BY ag.avg_gap, ag.name, or2.rn
""")
current = None
for r in cur.fetchall():
    if r[0] != current:
        print(f"\n  {r[0]} ({r[1]}) — avg {r[2]:.0f}d between rounds")
        current = r[0]
    print(f"    Round {r[7]}: {r[3]:<12} {r[4]}  ${r[5]}M  (val ${r[6]}M)")

conn.close()
