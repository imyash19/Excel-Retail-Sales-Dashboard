import csv, random
from datetime import date, timedelta

random.seed(42)
regions = ["North", "South", "East", "West"]
categories = {
    "Electronics": ["Headphones","Smartphone","Laptop","Smartwatch","Tablet"],
    "Furniture": ["Office Chair","Desk","Bookshelf","Sofa","Bed Frame"],
    "Clothing": ["T-Shirt","Jeans","Jacket","Sneakers","Cap"],
    "Groceries": ["Rice 5kg","Cooking Oil","Snack Pack","Coffee Beans","Tea Box"],
}
reps = ["Aman Gupta","Priya Sharma","Rohit Verma","Sneha Iyer","Karan Mehta","Divya Nair"]

start = date(2024,1,1)
end = date(2025,12,31)
days = (end-start).days

rows = []
order_id = 10000
for _ in range(1800):
    d = start + timedelta(days=random.randint(0, days))
    cat = random.choice(list(categories.keys()))
    prod = random.choice(categories[cat])
    region = random.choice(regions)
    rep = random.choice(reps)
    qty = random.randint(1, 12)
    unit_price = {
        "Electronics": random.randint(800, 45000),
        "Furniture": random.randint(1500, 25000),
        "Clothing": random.randint(300, 3500),
        "Groceries": random.randint(80, 900),
    }[cat]
    discount = random.choice([0,0,0,0.05,0.1,0.15,0.2])
    revenue = round(qty*unit_price*(1-discount),2)
    cost = round(unit_price*0.65*qty,2)
    profit = round(revenue-cost,2)
    order_id += 1
    rows.append([order_id, d.isoformat(), region, rep, cat, prod, qty, unit_price, discount, revenue, cost, profit])

with open("data/sales_data.csv","w",newline="") as f:
    w = csv.writer(f)
    w.writerow(["OrderID","OrderDate","Region","SalesRep","Category","Product","Quantity","UnitPrice","Discount","Revenue","Cost","Profit"])
    w.writerows(rows)

print(len(rows), "rows written")
