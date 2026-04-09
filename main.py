# =========================
# LAB 8 - FULL CODE CHUẨN
# =========================

import pandas as pd
from sqlalchemy import create_engine

print("===== BAT DAU LAB 8 =====")

# =========================
# BÀI 1: ĐỌC CSV
# =========================
print("\n--- Bài 1 ---")
students = pd.read_csv("students.csv", encoding="utf-8", na_values=["NA", ""])
students = students.dropna(axis=1, how='all')  # bỏ cột rỗng
print(students.head())
print("Shape:", students.shape)
print("Columns:", list(students.columns))


# =========================
# BÀI 2: CSV dấu ;
# =========================
print("\n--- Bài 2 ---")
sales_sc = pd.read_csv("sales_semicolon.csv", sep=';', encoding="latin1")
print(sales_sc.head())


# =========================
# BÀI 3: CSV không header
# =========================
print("\n--- Bài 3 ---")
cols = ["MaSV","HoTen","Lop","DiemQT","DiemThi"]
scores = pd.read_csv("scores_no_header.csv", header=None, names=cols, encoding="latin1")
print(scores.info())


# =========================
# BÀI 4: dtype
# =========================
print("\n--- Bài 4 ---")
customers = pd.read_csv("customers.csv", dtype={"MaKH": str})
print(customers.dtypes)


# =========================
# BÀI 5: Encoding
# =========================
print("\n--- Bài 5 ---")
try:
    sv = pd.read_csv("students.csv", encoding="utf-8")
except:
    sv = pd.read_csv("students.csv", encoding="cp1258")
print(sv.head())


# =========================
# BÀI 6: Excel 1 sheet
# =========================
print("\n--- Bài 6 ---")
inventory = pd.read_excel("inventory.xlsx", sheet_name="HangHoa")
print(inventory.head())

low_stock = inventory[inventory["SoLuong"] < 20]
print("Ton kho thap:\n", low_stock)


# =========================
# BÀI 7: Excel nhiều sheet
# =========================
print("\n--- Bài 7 ---")
sheets = pd.read_excel("inventory.xlsx", sheet_name=None)
for name, data in sheets.items():
    print(f"\nSheet: {name}")
    print(data.head())


# =========================
# BÀI 8: Ghi CSV + Excel
# =========================
print("\n--- Bài 8 ---")
sales = pd.read_csv("sales.csv")
high_sales = sales[sales["DoanhThu"] > 1000000]

high_sales.to_csv("high_sales.csv", index=False)
high_sales.to_excel("high_sales.xlsx", index=False)

print("Da ghi file high_sales")


# =========================
# BÀI 9: JSON
# =========================
print("\n--- Bài 9 ---")
products = pd.read_json("products.json")
print(products.head())


# =========================
# BÀI 10: MYSQL (XAMPP)
# =========================
print("\n--- Bài 10 ---")
try:
    engine = create_engine("mysql+pymysql://root:@localhost/shop?charset=utf8mb4")

    orders = pd.read_sql("SELECT * FROM orders", engine)
    print(orders.head())
    print("Tong don:", len(orders))
    print("Tong tien:", orders.select_dtypes(include='number').sum().sum())

except Exception as e:
    print("⚠️ Loi MySQL (bo qua neu chua cai):", e)


# =========================
# BÀI 11: GHÉP DỮ LIỆU
# =========================
print("\n--- Bài 11 ---")
df_merge = pd.merge(students, scores, on="MaSV", how="inner")
df_merge["DiemTong"] = (df_merge["DiemQT"] + df_merge["DiemThi"]) / 2

df_merge.to_excel("tonghop_diem.xlsx", index=False)
print(df_merge.head())


# =========================
# BÀI 12: GHÉP NHIỀU FILE
# =========================
print("\n--- Bài 12 ---")
jan = pd.read_csv("sales_jan.csv")
feb = pd.read_csv("sales_feb.csv")
mar = pd.read_csv("sales_mar.csv")

# chuẩn hóa cột
jan.columns = jan.columns.str.lower()
feb.columns = feb.columns.str.lower()
mar.columns = mar.columns.str.lower()

sales_q1 = pd.concat([jan, feb, mar])
sales_q1.to_csv("sales_q1.csv", index=False)

print(sales_q1.head())


# =========================
# BONUS: MINI ETL
# =========================
print("\n--- MINI ETL ---")
orders_excel = pd.read_excel("orders.xlsx")

df = orders_excel.merge(customers, on="MaKH")
df = df.merge(products, on="MaSP")

# báo cáo khách hàng
bc_kh = df.groupby("TenKH")["SoTien"].sum().reset_index()

# báo cáo sản phẩm
bc_sp = df.groupby("NhomSP")["SoTien"].sum().reset_index()

with pd.ExcelWriter("report.xlsx") as writer:
    bc_kh.to_excel(writer, sheet_name="BaoCaoKhachHang", index=False)
    bc_sp.to_excel(writer, sheet_name="BaoCaoSanPham", index=False)

print("===== HOAN THANH LAB 8 =====")