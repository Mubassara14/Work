# Automated Vendor Payout & Financial Reporting System

A web-based FinOps automation tool built with **Python** and **Streamlit** to turn raw order logs into formatted weekly vendor payout statements.

## What It Solves
Replaces manual copy-pasting, spreadsheet fee calculations, and Word-to-PDF formatting with a 1-click workflow.

## Key Features
- **Unstructured Data Cleaning:** Parses raw webpage order text using Regex and filters out cancelled orders.
- **Automated Fee & Settlement Engine:** Computes payment gateway fees (`1.5% + £0.20`), platform charges (`£0.50`), custom refunds, and net vendor payout.
- **Interactive Analytics:** Optional order and fee breakdown charts.
- **Instant Document Export:** Generates branded `.docx` and `.pdf` payout statements from a custom template.

## Tech Stack
- **Python**, **Pandas**, **Streamlit**, **python-docx**, **FPDF2**
