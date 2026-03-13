# Data Platform Onboarding Guide
**Welcome to the Data Engineering team!** This guide will get you up to speed in your first week.

## Day 1: Access & Tools

### Required Access (submit requests to IT on day 1)
- **Snowflake** — Data warehouse. Request role: `DE_READ` for your first 2 weeks, then `DE_WRITE`
- **Airflow** — Pipeline orchestration at http://airflow.internal:8080. Request `airflow_viewer` role
- **GitHub** — Source code. Repo: `github.com/company/data-platform`
- **Tableau** — Dashboards at http://tableau.internal. Request `Explorer` license
- **Slack** — Join channels: #data-engineering, #data-alerts, #data-governance

### Key Contacts
- **Data Engineering Lead**: Raman Singh (raman@company.com)
- **Data Governance**: governance@company.com
- **DBA / Snowflake Admin**: dba@company.com
- **Analytics Lead**: analytics@company.com

## Day 2-3: Understanding the CDM

The Common Data Model (CDM) is our canonical layer. Always read from CDM, never from raw sources.

### Core Tables
| Table | Description | Primary Key |
|-------|-------------|-------------|
| cdm.customers | All customer accounts | customer_id |
| cdm.orders | Purchase transactions | order_id |
| cdm.products | Product catalog | product_id |
| cdm.order_items | Order line items | item_id |
| cdm.payments | Payment records | payment_id |

### Golden Rules
1. **Never query raw tables** in production reports. Always use CDM or analytics layer.
2. **Never copy PII to local machines.** Use masked views in dev/staging.
3. **All schema changes require a PR** reviewed by at least 2 senior engineers.
4. **Test queries in dev Snowflake** before running in production.

## Day 4-5: Running Your First Pipeline

### Clone the repo
```bash
git clone github.com/company/data-platform
cd data-platform
pip install -r requirements.txt
```

### Run a DAG locally
```bash
airflow dags test nightly_aggregation 2024-01-10
```

### Useful Airflow commands
```bash
airflow dags list                    # list all DAGs
airflow tasks list nightly_aggregation  # list tasks in a DAG
airflow dags trigger nightly_aggregation  # manually trigger
```

## Data Quality Standards
- Every new table must have a dbt test for `not_null` on primary keys
- Every pipeline must emit row count metrics to Datadog
- SLA breaches auto-page the on-call engineer via PagerDuty
- Incident response: See incident_runbook.docx

## Useful DataOracle Questions
Once you have the DataOracle AI assistant running, try asking:
- "What tables contain customer email addresses?"
- "What is the definition of churn?"  
- "Which pipelines depend on cdm.orders?"
- "Write a SQL query to find top customers by revenue"
- "What is our data retention policy for payment data?"
