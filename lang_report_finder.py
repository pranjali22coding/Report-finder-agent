import os
import time
import requests
import openpyxl
from typing import TypedDict, List, Annotated
from langchain_core.messages import BaseMessage
from langgraph.graph.message import add_messages
from langgraph.graph import StateGraph

from dotenv import load_dotenv
load_dotenv()
TAVILY_API_KEY = os.environ.get('TAVILY_API_KEY')
GOOGLE_API_KEY = os.environ.get('GOOGLE_API_KEY')


class ReportFinderState(TypedDict):
    company_name: str
    search_queries: List[str]
    candidate_links: dict
    selected_links: dict
    step: str
    retries: int
    messages: Annotated[List[BaseMessage], add_messages]


def generate_queries(state: ReportFinderState) -> ReportFinderState:
    company = state["company_name"]
    state["search_queries"] = [
        f"{company} sustainability report 2025 OR 2024",
        f"{company} annual report 2025 OR 2024"
    ]
    state["step"] = "Generated queries"
    return state


def tavily_search(query: str) -> List[str]:
    headers = {"Authorization": f"Bearer {TAVILY_API_KEY}"}
    payload = {"query": query, "num_results": 10}
    response = requests.post("https://api.tavily.com/search", headers=headers, json=payload)
    response.raise_for_status()
    resp_json = response.json()
    results = resp_json.get('results', [])
    links = []
    for item in results:
        link = item.get('url') or item.get('link') or item.get('href')
        if link:
            links.append(link)
    return links


def web_search(state: ReportFinderState) -> ReportFinderState:
    sustainability_links = tavily_search(state["search_queries"][0])
    annual_links = tavily_search(state["search_queries"][1])
    #sustainability_links = [l for l in sustainability_links if l.lower().endswith('.pdf')]
    #annual_links = [l for l in annual_links if l.lower().endswith('.pdf')]
    state["candidate_links"] = {'sustainability': sustainability_links, 'annual': annual_links}
    state["step"] = "Web searched"
    return state

def gemini_select(company_name: str, report_type: str, candidate_links: List[str]) -> str:
    prompt = (
        f"You are an expert assistant identifying OFFICIAL reports for companies.\n"
        f"Please select the most accurate and trustworthy link to the company's {report_type} report from 2025 or 2024.\n\n"
        "Rules:\n"
        "1. Only select links that directly point to a PDF file. The URL must end with '.pdf' (query parameters after '.pdf' are allowed).\n"
        "2. Prefer links from the company's official website.\n"
        "3. Ignore links from third-party news or aggregators.\n"
        "4. If none of the links meet these conditions, respond with exactly: Not available\n\n"
        f"Company: {company_name}\n"
        f"Report Type: {report_type}\n"
        "Links:\n" + '\n'.join(candidate_links)
    )

    payload = {"contents": [{"parts": [{"text": prompt}]}]}
    url = (
        f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-pro:generateContent"
        f"?key={GOOGLE_API_KEY}"
    )
    response = requests.post(url, json=payload)
    response.raise_for_status()
    result = response.json()
    return (
        result.get("candidates", [{}])[0]
        .get("content", {})
        .get("parts", [{}])[0]
        .get("text", "")
        .strip()
    )


def select_links(state: ReportFinderState) -> ReportFinderState:
    selected = {}
    for rtype in ['sustainability', 'annual']:
        try:
            result = gemini_select(
                state["company_name"], rtype, state["candidate_links"].get(rtype, [])
            )
            if result and result != "Not available":
                selected[rtype] = result
            else:
                selected[rtype] = "Not available"
        except Exception as e:
            print(f"Gemini failed for {rtype}: {e}")
            selected[rtype] = "Not available"
    state["selected_links"] = selected
    state["step"] = "Selected official links"
    return state


def done(state: ReportFinderState) -> ReportFinderState:
    state["step"] = "Done"
    return state


graph_builder = StateGraph(ReportFinderState)
graph_builder.add_node("GenerateQueries", generate_queries)
graph_builder.add_node("WebSearch", web_search)
graph_builder.add_node("SelectLinks", select_links)
graph_builder.add_node("Done", done)
graph_builder.set_entry_point("GenerateQueries")
graph_builder.add_edge("GenerateQueries", "WebSearch")
graph_builder.add_edge("WebSearch", "SelectLinks")
graph_builder.add_edge("SelectLinks", "Done")
graph = graph_builder.compile()


def process_excel_with_langgraph(input_excel: str, output_excel: str, limit: int = None):
    wb = openpyxl.load_workbook(input_excel)
    ws = wb.active

    if os.path.exists(output_excel):
        wb_out = openpyxl.load_workbook(output_excel)
        ws_out = wb_out.active
        existing_companies = set()
        for row in ws_out.iter_rows(min_row=2, values_only=True):
            if row[0]:
                existing_companies.add(row[0].strip().lower())
    else:
        wb_out = openpyxl.Workbook()
        ws_out = wb_out.active
        ws_out.append(['Company Name', 'Sustainability Report', 'Annual Report'])
        existing_companies = set()

    new_count = 0
    for idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True)):
        if limit and new_count >= limit:
            break
        company = row[0]
        if not company:
            continue
        company_key = company.strip().lower()
        if company_key in existing_companies:
            continue

        print(f"Processing: {company}")
        try:
            initial_state = {
                "company_name": company,
                "search_queries": [],
                "candidate_links": {},
                "selected_links": {},
                "step": "",
                "retries": 0,
                "messages": []
            }
            final_state = graph.invoke(initial_state)
            sust_report = final_state["selected_links"].get('sustainability', 'Not available')
            ann_report = final_state["selected_links"].get('annual', 'Not available')
            ws_out.append([company, sust_report, ann_report])
            row_idx = ws_out.max_row
            if sust_report and sust_report.startswith('http'):
                ws_out.cell(row=row_idx, column=2).hyperlink = sust_report
                ws_out.cell(row=row_idx, column=2).style = 'Hyperlink'
            if ann_report and ann_report.startswith('http'):
                ws_out.cell(row=row_idx, column=3).hyperlink = ann_report
                ws_out.cell(row=row_idx, column=3).style = 'Hyperlink'

            existing_companies.add(company_key)
            new_count += 1
        except Exception as e:
            print(f"Error with {company}: {e}")
            ws_out.append([company, "Error", "Error"])
            new_count += 1

        time.sleep(5)

    wb_out.save(output_excel)
    print(f"\nDone! {new_count} new companies processed and appended. Output saved to {output_excel}")

if __name__ == "__main__":
    INPUT_PATH = r"C:\\Users\\SUSMITA\\Desktop\\Gen AI\\Report Finder\\Company_input.xlsx"
    OUTPUT_PATH = r"C:\\Users\\SUSMITA\\Desktop\\Gen AI\\Report Finder\\output_report.xlsx"
    process_excel_with_langgraph(INPUT_PATH, OUTPUT_PATH, limit=3)
