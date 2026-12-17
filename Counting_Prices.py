import pandas as pd
import numpy as np

# Our Seed like in Minecraft
rng = np.random.default_rng(42)

# Loading table
df = pd.read_excel("project.xlsx")


# Filling empty boxes with "" иначе считать колинчество| невозможно
col_l = df.iloc[:, 11].fillna("").astype(str).str.strip()

# Counting "|"
products_count = np.where(col_l != "", col_l.str.count(r"\|") + 1, 0)

# Price Counting
prices_list = []

for n in products_count:
    if n > 0:
        # if n = 3 then random_items = [2.14, 4.81, 1.95]
        random_items = rng.uniform(1.5, 5.0, size=n)
        
        total = round(random_items.sum(), 2)
        prices_list.append(total)
    else:
        prices_list.append(0.0)

prices = np.array(prices_list)


# Cheking if column exists
if df.shape[1] > 17:
    
    df.iloc[:, 17] = prices
else:
    
    df["Estimated_Price"] = prices

#Checking in terminal
print(pd.DataFrame({"Products": products_count, "Price": prices}).head())

# 5. Saving new xlsx
df.to_excel("Estimated price count.xlsx", index=False)
=