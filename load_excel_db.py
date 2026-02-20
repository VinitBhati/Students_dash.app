import pandas as pd
from sqlalchemy import create_engine


engine = create_engine(
    "mysql+pymysql://root:Vinit09%40@127.0.0.1:3306/CDC_Detail"
)

df = pd.read_excel(r"C:\Users\Bhagirath Bhati\OneDrive\Desktop\CDC_PROJECT\CDC_PROJECT\CDC-DASH BOARD-PROJECT - Copy.xlsx")

# Load into MySQL
df.to_sql(
    "StudentData",
    con=engine,
    if_exists="append",
    index=False
)

print("✅ Excel data loaded into database successfully")
