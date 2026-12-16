import pandas as pd


def main():
    # 1. Load the three CSV files
    customers = pd.read_csv("customers.csv")
    products = pd.read_csv("products.csv")
    sales = pd.read_csv("sales.csv")

    # 2. Join sales with customers on customer_id, then with products on product_id
    joined_df = sales.merge(customers, on="customer_id", how="left").merge(
        products, on="product_id", how="left"
    )

    # 3. Calculate total_amount per sale
    joined_df["total_amount"] = joined_df["quantity"] * joined_df["unit_price"]

    # 4. Reorder columns for a clean report
    column_order = [
        "sale_id",
        "sale_date",
        "customer_id",
        "customer_name",
        "city",
        "email",
        "product_id",
        "product_name",
        "category",
        "unit_price",
        "quantity",
        "total_amount",
    ]
    joined_df = joined_df[column_order]

    # 5. Export to a multi-tab Excel file
    output_file = "joined_sales_report.xlsx"
    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        joined_df.to_excel(writer, sheet_name="Joined_Sales", index=False)
        customers.to_excel(writer, sheet_name="Customers", index=False)
        products.to_excel(writer, sheet_name="Products", index=False)
        sales.to_excel(writer, sheet_name="Sales", index=False)

    print(f"Successfully generated {output_file} with {len(joined_df)} rows.")


if __name__ == "__main__":
    main()
