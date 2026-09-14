# Configurable Supplier Report ETL

A Python framework for converting differently structured supplier reports into a controlled output schema. This repository is part of [Kirill Kuznetsov's databases, analytics and ETL portfolio](https://kkkuznetsov.github.io/kuznet-cv/portfolio.html#supplier-report-processing).

## Processing flow

1. Read a registry of source-file metadata through SQL Server.
2. Select supplier-specific mapping configuration and global rules.
3. Read Excel layouts, including multi-row headers and outline hierarchies.
4. Map columns, convert values and apply data-quality rules.
5. Write the agreed output template and optional staged JSON status artifacts.

## Repository map

| Location | Responsibility |
|---|---|
| `main.py` | Orchestration and command-line entry point |
| `03_ingestion/` | SQL registry access and metadata models |
| `04_mapping_rules/` | Global and supplier layout rules |
| `05_transformation/` | Reading, transformation, conversion and output |
| `06_data_quality/` | Data-quality checks |
| `07_reporting/` | JSON status output |
| `09_examples/tools/` | Excel inspection helper |

## Configuration and execution scope

This is an existing integration framework, not a self-contained demo dataset. The checked-in integration expects an environment-specific SQL registry, file locations, ODBC configuration and, for legacy Excel conversion, Windows Excel COM. Review and adapt these dependencies before running it. Do not put credentials or private reports in this repository.

The command-line interface provides `--only-code`, `--limit`, `--configs-dir`, `--global-rules`, `--dry-run` and `--no-json`. In this integration context, a dry run still needs source access. Use a non-production working copy and inspect the configured output destinations before execution.

For a self-contained, reproducible example with synthetic data, inspect [DataOps Studio](https://github.com/KKKuznetsov/kuznet-cv/tree/main/projects/dataops-studio). It demonstrates four input formats, raw-record lineage, quarantine, idempotent ingestion, SQL marts and reconciled exports.

## Evidence and limitations

The [professional case description](https://kkkuznetsov.github.io/kuznet-cv/projects/supplier-report-processing.html) distinguishes the public framework from the offline review work and external dependencies. No new live SQL Server, 1C or Windows Excel COM validation is claimed by this documentation update. Private client reports and internal deployment configuration are not included in the portfolio materials.
