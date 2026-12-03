"""Apply the shared product-code migration without replacing local order data."""

import json

from sqlalchemy import inspect, text


def sync_product_codes(engine, mapping_path):
    mapping = json.loads(mapping_path.read_text(encoding="utf-8"))
    if len(set(mapping.values())) != len(mapping) or mapping.keys() & set(mapping.values()):
        raise ValueError("Invalid product code mapping")

    with engine.begin() as conn:
        if conn.dialect.name == "sqlite":
            conn.exec_driver_sql("BEGIN IMMEDIATE")
        inspector = inspect(conn)
        tables = ("products", "product_aliases", "product_barcodes",
                  "channel_prices", "unified_products")
        active = set()
        for table in tables:
            active.update(conn.execute(text(f"SELECT DISTINCT sku FROM {table}")).scalars())
        columns = [column["name"] for column in inspector.get_columns("products")]
        fields = ", ".join(columns)
        values = ", ".join(":new" if column == "sku" else column for column in columns)
        for old in sorted(active & mapping.keys()):
            new = mapping[old]
            # Copy the parent before updating references so foreign keys remain valid.
            params = {"old": old, "new": new}
            conn.execute(text(f"""
                INSERT INTO products ({fields})
                SELECT {values} FROM products WHERE sku = :old
                AND NOT EXISTS (SELECT 1 FROM products WHERE sku = :new)
            """), params)
            for table in tables[1:]:
                conn.execute(text(f"UPDATE {table} SET sku = :new WHERE sku = :old"), params)
            conn.execute(text("DELETE FROM products WHERE sku = :old"), params)
