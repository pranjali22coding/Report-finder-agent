LangGraph Report Finder
Finds official Sustainability and Annual Report PDF links for a list of companies by orchestrating a small LangGraph workflow: generate search queries, fetch candidate links via Tavily, and select the best official PDF links using Gemini. Results are appended to an output Excel with formatting and hyperlinks.​

Features
Query generation for 2025/2024 sustainability and annual reports per company.​

Tavily web search to gather candidate URLs; filters direct PDF links only.​

Gemini model chooses the most authoritative official PDF, preferring company domains.​

Incremental Excel writing with hyperlink styling; skips already processed companies.​

Rate-limit friendly retries and per-row processing.​

Project structure
lang_report_finder.py — main script with LangGraph workflow and Excel I/O.​

Company_input.xlsx — input sheet with “Company Name” column.​

output_report.xlsx — generated/updated output with links and hyperlinks.​

Requirements
Python 3.10+ recommended.​

Packages: requests, python-dotenv, openpyxl, langgraph, langchain-core.​

Example requirements.txt:

requests​

python-dotenv​

openpyxl​

langgraph​

langchain-core​

Environment variables
Create a .env file in the project root with:

TAVILY_API_KEY=your_tavily_key​

GOOGLE_API_KEY=your_gemini_key​

The script reads these via python-dotenv.​

Input format
Company_input.xlsx should have an active sheet with a header “Company Name” and one company per row, e.g.: Nestle, TCS, Mc Donalds, etc. Additional sheets are ignored.​

Output format
output_report.xlsx has columns: Company Name, Sustainability Report, Annual Report; cells for valid URLs are styled as hyperlinks. If a company was already present, it will be skipped on subsequent runs. “Not available” is written when no compliant PDF was selected.​

How it works (flow)
GenerateQueries: builds two queries per company: “<company> sustainability report 2025 OR 2024” and “<company> annual report 2025 OR 2024”.​

WebSearch: calls Tavily for both queries, keeps only direct .pdf links as candidates.​

SelectLinks: asks Gemini to choose one best link per report type based on rules (PDF only, prefer official domain, avoid aggregators). Falls back to “Not available” if none.​

Done: appends results to output_report.xlsx with hyperlink formatting; skips previously processed companies.​

Run locally
Basic run using in-file paths:

The script shows example constants:

INPUT_PATH = r"C:\AI Finder\input.xlsx"

OUTPUT_PATH = r"C:\AI Finder\report.xlsx"​

To use your attached inputs/outputs in the repo folder, either:

Edit those two constants to:

INPUT_PATH = "Company_input.xlsx"

OUTPUT_PATH = "output_report.xlsx"

Or call the function directly from an interactive shell:

from lang_report_finder import process_excel_with_langgraph

process_excel_with_langgraph("Company_input.xlsx", "output_report.xlsx", limit=None)​

CLI-style run idea (optional):

Add at bottom:

if name == "main":

process_excel_with_langgraph("Company_input.xlsx", "output_report.xlsx", limit=None)

Then: python lang_report_finder.py​

