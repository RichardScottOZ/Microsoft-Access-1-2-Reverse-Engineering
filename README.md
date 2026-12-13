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

## Methodology

The Jet 1.0, 1.1, and 2.0 format support in `mdb_extract.py` was developed through clean-room reverse engineering directly from early-1990s `.mdb` database files (e.g., 1993–1995 CICA Shareware CD-ROM Access 1.x/2.0 archives). No Microsoft Jet 1.x/2.0 documentation or third-party Jet 1.x/2.0 parser source code was consulted—only empirical binary inspection of the sample files starting from general familiarity with Jet 3/4 concepts.

Because of this, some rarely used Jet 1.x/2.0 edge cases (such as encrypted/compressed databases or unusual field types not present in the tested archives) may still need refinement as more historical sample files are tested.
