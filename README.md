# Microsoft-Access-Reverse-Engineering

Reverse-engineering and pure-Python extraction tool for early Microsoft Access `.mdb` databases (**Jet 1.0 / Access 1.0**, **Jet 1.1 / Access 1.1**, **Jet 2.0 / Access 2.0**, as well as **Jet 3** and **Jet 4 / ACE**).

## Usage (`mdb_extract.py`)

Requires Python 3.10+ (standard library only).

```bash
# Inspect Page 0 header and page-type summary
python mdb_extract.py database.mdb

# List tables (and their TDEF page numbers) or full MSysObjects catalog
python mdb_extract.py database.mdb --tables
python mdb_extract.py database.mdb --catalog

# Print schema for a specific table
python mdb_extract.py database.mdb --schema --tdef 22

# Export a single table to CSV, all user tables to CSVs, or all tables to SQLite
python mdb_extract.py database.mdb --export-csv out.csv --tdef 22
python mdb_extract.py database.mdb --export-all ./csv_out
python mdb_extract.py database.mdb --export-sqlite out.sqlite

# Low-level page inspection / diffing
python mdb_extract.py database.mdb --dump-page 0
python mdb_extract.py a.mdb --diff-page 0 --diff-with b.mdb
```
