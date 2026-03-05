import sqlite3

conn = sqlite3.connect('C:/Users/Lenovo/workshop-claude-agents/data/startup-funding.db')
cur = conn.cursor()

cur.execute("""
    WITH seed_cohort AS (
        SELECT DISTINCT s.id, s.name, s.industry, s.sub_industry,
               fr.funding_date as seed_date,
               fr.amount_usd as seed_amount
        FROM startups s
        JOIN funding_rounds fr ON s.id = fr.startup_id
        WHERE fr.stage = 'Seed'
          AND strftime('%Y', fr.funding_date) = '2022'
    ),
    series_a AS (
        SELECT fr.startup_id, fr.funding_date as sA_date,
               fr.amount_usd as sA_amount, fr.valuation_usd as sA_val
        FROM funding_rounds fr
        WHERE fr.stage = 'Series A'
    )
    SELECT
        sc.name, sc.industry, sc.sub_industry,
        sc.seed_date, ROUND(sc.seed_amount/1000000.0, 2) as seed_M,
        sa.sA_date, ROUND(sa.sA_amount/1000000.0, 2) as sA_M,
        ROUND(sa.sA_val/1000000.0, 0) as sA_val_M,
        CAST(julianday(sa.sA_date) - julianday(sc.seed_date) AS INTEGER) as days_to_sA
    FROM seed_cohort sc
    LEFT JOIN series_a sa ON sc.id = sa.startup_id AND sa.sA_date > sc.seed_date
    ORDER BY (sa.sA_date IS NULL), days_to_sA
""")
rows = cur.fetchall()

converted = [r for r in rows if r[5] is not None]
not_converted = [r for r in rows if r[5] is None]

print("=== COHORT SUMMARY ===")
print(f"Total Seed 2022 companies : {len(rows)}")
print(f"Reached Series A          : {len(converted)} ({len(converted)/len(rows)*100:.0f}%)")
print(f"Did NOT reach Series A    : {len(not_converted)} ({len(not_converted)/len(rows)*100:.0f}%)")

print("\n=== CONVERTED: Seed -> Series A ===")
print(f"  {'Company':<20} {'Industry':<17} {'Seed Date':<12} {'Seed':>7} {'SerA Date':<12} {'SerA':>7} {'Val':>8} {'Days':>6}")
print("  " + "-"*90)
for r in converted:
    print(f"  {r[0]:<20} {r[1]:<17} {r[3]:<12} ${r[4]:>5}M   {r[5]:<12} ${r[6]:>5}M   ${r[7]:>6}M  {r[8]:>5}")

print("\n=== NOT YET CONVERTED ===")
print(f"  {'Company':<20} {'Industry':<17} {'Sub-industry':<20} {'Seed Date':<12} {'Seed':>7}")
print("  " + "-"*80)
for r in not_converted:
    print(f"  {r[0]:<20} {r[1]:<17} {str(r[2]):<20} {r[3]:<12} ${r[4]:>5}M")

if converted:
    days_list = [r[8] for r in converted]
    amts = [r[6] for r in converted]
    print("\n=== CONVERSION TIMING & SIZE STATS ===")
    print(f"Avg days Seed -> Series A   : {sum(days_list)/len(days_list):.0f} days")
    print(f"Fastest conversion          : {min(days_list)} days")
    print(f"Slowest conversion          : {max(days_list)} days")
    print(f"Avg Series A round size     : ${sum(amts)/len(amts):.1f}M")
    print(f"Avg seed (converted cos)    : ${sum(r[4] for r in converted)/len(converted):.2f}M")
    print(f"Avg seed (non-converted)    : ${sum(r[4] for r in not_converted)/len(not_converted):.2f}M")

# By industry
print("\n=== CONVERSION RATE BY INDUSTRY ===")
cur.execute("""
    WITH seed_cohort AS (
        SELECT DISTINCT s.id, s.industry, fr.funding_date as seed_date
        FROM startups s
        JOIN funding_rounds fr ON s.id = fr.startup_id
        WHERE fr.stage = 'Seed' AND strftime('%Y', fr.funding_date) = '2022'
    ),
    converted AS (
        SELECT DISTINCT sc.id, sc.industry
        FROM seed_cohort sc
        JOIN funding_rounds fr ON sc.id = fr.startup_id
        WHERE fr.stage = 'Series A' AND fr.funding_date > sc.seed_date
    )
    SELECT sc.industry,
           COUNT(DISTINCT sc.id) as seeded,
           COUNT(DISTINCT c.id) as converted,
           ROUND(COUNT(DISTINCT c.id) * 100.0 / COUNT(DISTINCT sc.id), 0) as pct
    FROM seed_cohort sc
    LEFT JOIN converted c ON sc.id = c.id
    GROUP BY sc.industry ORDER BY pct DESC
""")
print(f"  {'Industry':<17} {'Seeded':>7} {'-> SerA':>7} {'Rate':>6}")
print("  " + "-"*40)
for r in cur.fetchall():
    bar = '#' * int(r[3] / 10)
    print(f"  {r[0]:<17} {r[1]:>7} {r[2]:>7} {r[3]:>5}%  {bar}")

conn.close()
