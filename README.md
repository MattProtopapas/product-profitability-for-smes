# Product Profitability & Mix Optimization for SMEs

A small pipeline that generates a fake product dataset, validates it, works out what each
product *really* earns once returns, handling labour and overhead are counted, finds each
product's break-even volume, and chooses the product mix that earns the most from the space
you have — writing the input data and the results into a single Excel workbook.

The question it answers: **which of your products actually make money?** Revenue rankings hide
the fact that the best seller can be the worst earner.

- **Contribution per unit** (`r` = return rate, `s` = share of a returned unit that can be resold):
  - net revenue = `price × (1 − r)`
  - cost of goods = `cost × (1 − r × s)` (returned units come back and are partly recovered)
  - handling = `handling minutes / 60 × labour rate × (1 + r)` (a return is handled twice)
  - contribution = net revenue − cost of goods − handling
- **Activity-based overhead** — instead of one revenue percentage, the overhead pool is split into three
  simple pools: a *handling* pool (default 40 %, allocated by total handling minutes), a *space* pool
  (default 30 %, by space used) and a *general* pool (the rest, by revenue). Profit = contribution − allocated overhead.
- **Break-even volume** — `allocated overhead / contribution per unit`, and the margin of safety against today's sales.
- **Revenue rank vs. profit rank** — the gap between the two, with a verdict per product:
  *Star*, *Core*, *Busy fool* (top-quarter revenue, bottom-half profit) or *Loss-maker*.
- **Mix optimization** — maximize total contribution subject to total space ≤ today's space usage. With one
  capacity constraint the linear program is solved exactly by a greedy rule: fill space in order of
  *contribution per unit of space* until each product reaches its demand ceiling. Loss-making units may be cut
  to zero; profitable products keep at least `--min-share` of today's volume.

> The labour rate, salvage rate, overhead share and the pool splits are assumptions you should replace with
> your own numbers (all are command-line flags below) — the ranking of products is sensitive to them.

## How it works

Three scripts, run in order, each consuming the previous one's output:

1. **`generate_data.py`** — uses [Faker](https://faker.readthedocs.io/) to create a fake product list
   (units, price, cost, return rate, handling minutes, space per unit, demand ceiling) and writes it to
   `data/products_raw.csv`. A few "bestseller traps" are planted: big revenue, thin margin, high returns,
   fiddly to ship. A small percentage of rows are deliberately corrupted (negative prices, out-of-range
   return rates, blanks, a duplicate ID) so the next step has real errors to catch.
2. **`validate_data.py`** — checks every row against the schema in `product_common.py` (via
   [pydantic](https://docs.pydantic.dev/)), drops invalid or duplicate rows, and writes:
   - `data/products_validated.csv` — the clean rows
   - `data/validation_report.txt` — what was rejected and why
3. **`analyze_products.py`** — reads `data/products_validated.csv` and writes `output/product_profitability.xlsx` with four sheets:
   - **Input Data** — the validated records the analysis ran on
   - **Summary** — total profit today vs. with the optimal mix, loss-makers, the top-5 revenue products' real profit
   - **Product Profitability** — revenue rank, contribution, overhead, profit, profit rank, break-even, verdict
   - **Mix Optimization** — current vs. optimal units per product and the action (grow / hold / shrink / drop)

`product_common.py` holds the shared data model and file paths used by all three scripts.

> **Example results:** the generated data and workbook (seed 42) are committed in [`data/`](./data) and [`output/`](./output).

## Setup

### 1. Get the code

```powershell
git clone <your-repo-url>
cd product-profitability-for-smes
```

### 2. Create and activate a virtual environment

**Windows (PowerShell):**

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
```

**macOS / Linux:**

```bash
python3 -m venv .venv
source .venv/bin/activate
```

### 3. Install dependencies

```powershell
pip install -r requirements.txt
```

Requires Python 3.10+ (PEP 604 type hints; no `scipy` or `numpy` needed).

## Usage

Run the three scripts in order from the project root, with the virtual environment activated:

```powershell
python generate_data.py --products 40 --traps 5 --error-rate 0.05 --seed 42
python validate_data.py
python analyze_products.py
```

Then open `output/product_profitability.xlsx`.

### Options

| Script | Flag | Default | Description |
| --- | --- | --- | --- |
| `generate_data.py` | `--products` | `40` | Number of products |
| | `--traps` | `5` | Number of "bestseller trap" products to plant |
| | `--error-rate` | `0.05` | Fraction of rows to deliberately corrupt (`0` for a clean dataset) |
| | `--seed` | none | Random seed, for reproducible output |
| | `--output` | `data/products_raw.csv` | Where to write the raw data |
| `validate_data.py` | `--input` | `data/products_raw.csv` | File to validate |
| | `--output` | `data/products_validated.csv` | Where to write the cleaned data |
| | `--report` | `data/validation_report.txt` | Where to write the rejection report |
| `analyze_products.py` | `--input` | `data/products_validated.csv` | File to analyze |
| | `--output` | `output/product_profitability.xlsx` | Where to write the results workbook |
| | `--labour-rate-per-hour` | `22` | Fully loaded warehouse labour cost per hour |
| | `--salvage-rate` | `0.5` | Share of a returned unit's cost recovered by reselling |
| | `--overhead-pct` | `0.15` | Overhead pool as a share of total revenue |
| | `--handling-pool-share` / `--space-pool-share` | `0.40` / `0.30` | Shares of overhead driven by handling and by space |
| | `--min-share` | `0.30` | Minimum share of today's volume kept for profitable products |
| | `--capacity-pct` | `1.0` | Space capacity as a share of current usage |

You can drop in your own product CSV (matching the columns in `product_common.py`) and run it straight
through `validate_data.py` and `analyze_products.py`, skipping `generate_data.py`.

## Project layout

```
product-profitability-for-smes/
├── product_common.py       # shared schema + file paths
├── generate_data.py        # step 1: fake data generation
├── validate_data.py        # step 2: schema validation / cleaning
├── analyze_products.py     # step 3: profitability, break-even, mix optimization -> Excel
├── requirements.txt
├── data/                   # synthetic CSVs + validation report (committed)
└── output/                 # Excel workbook (committed)
```

Unlike some sibling demos, `data/` and `output/` are **committed** so you can open the synthetic inputs
and the results without running anything. Only `.venv/`, caches and editor files are gitignored.

> **Disclaimer** — This software is provided for educational and demonstration purposes only. See the full [Disclaimer & EULA](./DISCLAIMER.md) for details.
