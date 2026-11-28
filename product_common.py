"""Shared constants and data model for the product profitability and mix-optimization tool.

Used by generate_data.py, validate_data.py, and analyze_products.py so all
three scripts agree on what a valid product record looks like.
"""

from pydantic import BaseModel, ConfigDict, Field

CATEGORIES = ["Home & Garden", "Kitchen", "Office", "Outdoor", "Pet Supplies", "Toys"]

RAW_DATA_PATH = "data/products_raw.csv"
VALIDATED_DATA_PATH = "data/products_validated.csv"
VALIDATION_REPORT_PATH = "data/validation_report.txt"
OUTPUT_WORKBOOK_PATH = "output/product_profitability.xlsx"

CSV_FIELDS = [
    "product_id",
    "product_name",
    "category",
    "units_sold",
    "unit_price",
    "unit_cost",
    "return_rate",
    "handling_minutes",
    "space_units",
    "max_demand_units",
]


class Product(BaseModel):
    """One product's yearly sales and the resources it consumes.

    return_rate is the share of units sold that come back; handling_minutes is the pick/pack/ship
    labour per unit; space_units is the shelf/warehouse space one unit occupies over the year;
    max_demand_units is the most the market would buy at today's price.
    """

    model_config = ConfigDict(extra="ignore")

    product_id: str = Field(min_length=1)
    product_name: str = Field(min_length=1)
    category: str = Field(min_length=1)
    units_sold: int = Field(gt=0)
    unit_price: float = Field(gt=0)
    unit_cost: float = Field(gt=0)
    return_rate: float = Field(ge=0, lt=1)
    handling_minutes: float = Field(ge=0)
    space_units: float = Field(gt=0)
    max_demand_units: int = Field(gt=0)
