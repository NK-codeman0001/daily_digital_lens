# 🚀 Daily Digital Lens - E-commerce Pricing & Availability Data Pipeline

## 📖 Overview

This project is a production-style **end-to-end data pipeline** designed to automate the extraction, processing, analysis, and reporting of SKU-level pricing and availability data across multiple eCommerce platforms.

It eliminates manual reporting by generating **insight-rich Excel dashboards**, delivering **AI-powered summaries**, and automating distribution via **Email and WhatsApp**.

---

## 🎯 Problem Statement

Businesses often struggle with:

* Fragmented data across multiple platforms
* Manual and time-consuming reporting
* Lack of real-time visibility into stock availability and pricing trends

This project solves these challenges by building a **scalable and automated reporting system**.

---

## 🏗️ Architecture Overview

```
Data Sources (PostgreSQL / Snowflake / Trino)
            ↓
     Data Extraction Layer
            ↓
     Data Processing (Pandas)
            ↓
     Report Generation (Excel)
            ↓
 AI Insights Generation (OpenAI)
            ↓
 Distribution (Email / WhatsApp / Drive)
```

---

## ⚙️ Key Features

### 🔄 Data Integration

* Connects with multiple databases:

  * PostgreSQL
  * Snowflake
  * Trino
* Dynamic connection handling with retry logic

### 📊 Data Processing & Analysis

* SKU-level aggregation (price, discount, availability)
* City & channel-level insights
* Last 7-day trend analysis
* Out-of-stock detection

### 📈 Automated Reporting

* Multi-sheet Excel dashboards:

  * City-wise summary
  * SKU-wise summary
  * SKU × City analysis
  * Detailed reports
* Advanced formatting using OpenPyXL:

  * Conditional formatting
  * Color-coded availability
  * Structured layouts

### 🤖 AI-Powered Insights

* Uses OpenAI API to generate:

  * Availability trends
  * Key business insights
  * Actionable summaries for stakeholders

### 📤 Automated Distribution

* Email reports with embedded visuals
* WhatsApp alerts with snapshots
* Google Drive upload for centralized access

### 🛡️ Robust Engineering

* Environment-based configuration (no hardcoded secrets)
* Retry mechanisms for data fetching
* Error handling & fallback systems

---

## 🛠️ Tech Stack

| Category        | Tools                        |
| --------------- | ---------------------------- |
| Language        | Python                       |
| Data Processing | Pandas, NumPy                |
| Databases       | PostgreSQL, Snowflake, Trino |
| Reporting       | OpenPyXL                     |
| APIs            | Google Drive API, OpenAI API |
| Automation      | SMTP, WhatsApp API           |

---

## 📂 Project Structure

```
.
├── main.py              # Core pipeline script
├── requirements.txt     # Dependencies
├── sample.env           # Environment variable template
├── README.md
└── .gitignore
```

---

## 🔐 Environment Setup

Create a `.env` file based on `sample.env`:

```
PGSQL_USER_1=your_user
PGSQL_PASSWORD_1=your_password
PGSQL_HOST_1=your_host

SNOWFLAKE_USER_1=your_user
SNOWFLAKE_PASSWORD_1=your_password

OPENAI_API_KEY=your_api_key

SMTP_FROM_EMAIL=your_email
SMTP_HOST=smtp_host
```

---

## ▶️ How to Run

```
pip install -r requirements.txt
python main.py
```

---

## 📊 Output

* 📁 Excel Reports (multi-sheet dashboards)
* 📸 Snapshot images for quick insights
* 🧠 AI-generated business insights
* 📧 Automated email notifications
* 📱 WhatsApp alerts

---

## 📌 Sample Use Cases

* Monitor product availability across platforms
* Identify stock-out risks
* Track pricing and discount trends
* Evaluate channel performance
* Support business decision-making

---

## 🔒 Data Privacy

All credentials, identifiers, and business-sensitive data have been **anonymized** using environment variables.

---

## 📈 Impact

* ⏱ Reduced manual reporting effort significantly
* 📊 Improved visibility into SKU performance
* ⚡ Enabled faster business decision-making
* 🤖 Automated insight generation for stakeholders

---

## 🚀 Future Improvements

* Modularization into micro-services
* Dashboard integration (Power BI / Streamlit)
* Scheduling using Airflow / Cron
* Real-time data streaming

---

## 👤 Author

**Neeraj Kumar**
Business Analyst | Data Enthusiast
