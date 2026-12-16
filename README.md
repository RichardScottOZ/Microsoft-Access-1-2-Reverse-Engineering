# Microsoft-Access-1-2-Reverse-Engineering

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

## Install and library use

`ash
pip install git+https://github.com/RichardScottOZ/Microsoft-Access-1-2-Reverse-Engineering.git   # or: pip install -e .
`

`python
import mdb_extract as mx

mx.detect_format("old.mdb")        # header only: {'name': 'Jet 2.0 / Access 2.0 (2 KB pages)', 'version': 9, 'page_size': 2048, ...}
mx.list_tables("old.mdb")          # local table names (include_system=True adds MSys* tables)
cols, rows = mx.read_table("old.mdb", "Tenement")       # all rows in memory
cols, it = mx.iter_table("old.mdb", "Tenement")         # streamed rows
mx.export_all("old.mdb", "csv_out")                     # every table -> CSV (as --export-all)
`

The command line is unchanged (python mdb_extract.py ...), and installing adds an mdb-extract command.

## Methodology

The Jet 1.0, 1.1, and 2.0 format support in `mdb_extract.py` was developed through clean-room reverse engineering directly from early-1990s `.mdb` database files listed via [RichardScottOZ/microsoft-access-1-2](https://github.com/RichardScottOZ/microsoft-access-1-2) (specifically 1993–1995 CICA Shareware CD-ROM Access 1.x/2.0 archives). No Microsoft Jet 1.x/2.0 documentation or third-party Jet 1.x/2.0 parser source code was consulted—only empirical binary inspection of the sample files starting from general familiarity with Jet 3/4 concepts.

Because of this, some rarely used Jet 1.x/2.0 edge cases (such as encrypted/compressed databases or unusual field types not present in the tested archives) may still need refinement as more historical sample files are tested.

## Tested Sample Databases

Verified (catalog, schema, CSV, and SQLite export) against 10 historical `.mdb` files from the CICA Shareware CD-ROM mirrors referenced in [microsoft-access-1-2](https://github.com/RichardScottOZ/microsoft-access-1-2) and the [epam/SciGlass](https://github.com/epam/SciGlass) Access 2.0 scientific database release:

| Database | Source Archive | Detected Format | User Tables | Rows Exported |
|---|---|---|---:|---:|
| `CONTACTS.MDB` | `CONTAC.ZIP` (Apr 1994 CICA) | Jet 1.0 / Access 1.0 | 2 | 0 |
| `GALAXY2.MDB` | `GALXY2.ZIP` (Apr 1994 CICA) | Jet 1.0 / Access 1.0 | 4 | 33 |
| `DISSERT1.MDB` | `LITBASE.ZIP` (Apr 1994 CICA) | Jet 1.0 / Access 1.0 | 5 | 41 |
| `DEJEAN.MDB` | `DEJEAN.ZIP` (Apr 1994 CICA) | Jet 1.0 / Access 1.0 | 3 | 4,766 |
| `MEMBERS.MDB` | `MEMBER.ZIP` (Apr 1994 CICA) | Jet 1.1 / Access 1.1 | 15 | 266 |
| `DUMMY.MDB` | `INUMMDB.ZIP` (Aug 1995 CICA) | Jet 1.1 / Access 1.1 | 3 | 1 |
| `LIT_CODE.MDB` | `LITBAS20.ZIP` (Aug 1995 CICA) | Jet 2.0 / Access 2.0 | 0 *(5 linked)* | 0 |
| `LIT_DATA.MDB` | `LITBAS20.ZIP` (Aug 1995 CICA) | Jet 2.0 / Access 2.0 | 5 | 1 |
| `Property.mdb` | `Property.zip` ([epam/SciGlass](https://github.com/epam/SciGlass) v1.0, 1.9 MB) | Jet 2.0 / Access 2.0 | 17 | 6,623 |
| `select.MDB` | `select.zip` ([epam/SciGlass](https://github.com/epam/SciGlass) v1.0, 965 MB) | Jet 2.0 / Access 2.0 | 18 | 2,617,288 |

## Refereneces
- https://github.com/bencurrandev/mdbcheck

## License

This project is licensed under the [MIT License](LICENSE). This license applies to the code and documentation in this repository; any third-party historical `.mdb` sample files obtained from external archives remain subject to their respective terms.
