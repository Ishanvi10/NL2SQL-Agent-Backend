import os
import sys
import re
import json
from typing import TypedDict, List
import datetime
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders

import pandas as pd
import networkx as nx
from flask import Flask, request, jsonify
from flask_cors import CORS
import threading

from langchain_core.prompts import PromptTemplate
from langchain_community.llms import Ollama
from langgraph.graph import StateGraph, END

"""mockagent

Lightweight NL2SQL agent backend used for local testing and development.
This module builds a schema graph from an Excel sheet, implements a
flexible mock SQL execution layer, defines agent workflow nodes, and
exposes a small Flask API for queries and (simulated) transcription.

Notes:
- The module intentionally uses a keyword-based mock database for fast
    local testing without a live database.
- Sensitive configuration values (email passwords, DB creds) should be
    moved to environment variables or a secure secrets store before
    production use.
"""

# --- Configuration ---

# LLM Configuration for your Ollama server
LLM_CONFIG = {
    "model": "llama3:8b",
    "base_url": "http://10.50.66.98:11434"

}

# Email and Report Configuration
EMAIL_CONFIG = {
    "sender_email": "abomel04@gmail.com",
    "sender_password": "szfr iwui lafs qvid",
    "recipient_email": "abomel04@gmail.com",
    "smtp_server": "smtp.gmail.com",
    "smtp_port": 587
}
REPORT_DIR = "reports"


SCHEMA_EXCEL_PATH = "cctns.xlsx"
GRAPH_STORE_PATH = "schema_graph.graphml"


# --- NEW, FLEXIBLE MOCK DATABASE ---
# This dictionary uses simple keywords for keys to allow for flexible matching.
MOCK_DB_RESULTS = {
    # The key is a simple keyword string: "COUNT FIR_DETAILS CYBERABAD"
    # The value is a DataFrame suitable for a bar chart, as requested.
    "COUNT FIR_DETAILS CYBERABAD": pd.DataFrame({
        "DISTRICT_NAME": ["Cyberabad"],
        "FIR_COUNT": [980]
    }),

    # This key will match queries asking for FIR counts grouped by district
    "COUNT FIR_DETAILS DISTRICT_NAME": pd.DataFrame({
        "DISTRICT_NAME": ["Hyderabad", "Cyberabad", "Rachakonda", "Warangal", "Karimnagar", "Nizamabad"],
        "FIR_COUNT": [1250, 980, 850, 560, 420, 310]
    }),

    # This key will match queries asking for a list of stolen vehicles
    "LIST STOLEN_VEHICLES": pd.DataFrame({
        "VEHICLE_REG_NO": ["TS09FA1234", "TS07EX5678", "TS10AB9012"],
        "VEHICLE_TYPE": ["Motorcycle", "Car", "Scooter"],
        "REPORTED_LOCATION": ["Gachibowli", "Jubilee Hills", "Secunderabad"]
    }),
    
    # This key will match queries asking for a breakdown of cases by status
    "CASES STATUS": pd.DataFrame({
        "STATUS": ["Under Investigation", "Solved", "Pending Trial", "Closed - Unsolved"],
        "CASE_COUNT": [2450, 1820, 750, 430]
    })
}


# --- 1. Graph Setup ---
def create_and_save_schema_graph():
    """Read table/column metadata from the Excel schema and save as GraphML.

    The function expects `SCHEMA_EXCEL_PATH` to point to an Excel file
    where each sheet corresponds to a table. It writes the resulting
    NetworkX graph to `GRAPH_STORE_PATH`.
    """
    print("--- Graph Setup: Creating Schema Graph from Excel ---")
    if not os.path.exists(SCHEMA_EXCEL_PATH):
        print(f"Error: The schema file '{SCHEMA_EXCEL_PATH}' was not found.")
        sys.exit(1)
    G = nx.Graph()
    excel_file = pd.ExcelFile(SCHEMA_EXCEL_PATH)
    sheet_names = excel_file.sheet_names
    print(f"Found {len(sheet_names)} sheets. Processing each as a table node...")
    for sheet_name in sheet_names:
        try:
            df_header = pd.read_excel(excel_file, sheet_name=sheet_name, header=None, nrows=1)
            table_name = str(df_header.iloc[0, 0]).strip().upper()
            G.add_node(table_name, type='table', description=f"Table containing {table_name.lower()} data.")
            df_columns = pd.read_excel(excel_file, sheet_name=sheet_name, header=1)
            df_columns.columns = [col.strip() for col in df_columns.columns]
            name_col = next((col for col in ['COLUMN_NAME', 'NAME'] if col in df_columns.columns), None)
            type_col = next((col for col in ['DATA_TYPE', 'DATA TYPE'] if col in df_columns.columns), None)
            desc_col = next((col for col in ['DESCRIPTION'] if col in df_columns.columns), None)
            if not name_col or not type_col: continue
            for _, row in df_columns.iterrows():
                if pd.notna(row[name_col]):
                    col_name = str(row[name_col]).strip().upper()
                    col_type = str(row[type_col]).strip()
                    col_desc = str(row.get(desc_col, '')).strip() if desc_col and pd.notna(row.get(desc_col)) else ""
                    column_node_id = f"{table_name}.{col_name}"
                    G.add_node(column_node_id, type='column', dtype=col_type, description=col_desc)
                    G.add_edge(table_name, column_node_id, relationship='HAS_COLUMN')
        except Exception as e:
            print(f"  - WARNING: Could not process sheet '{sheet_name}'. Reason: {e}")
    print(f"\nSuccessfully built graph with {G.number_of_nodes()} nodes and {G.number_of_edges()} edges.")
    nx.write_graphml(G, GRAPH_STORE_PATH)
    print(f"--- Schema Graph successfully created and saved at '{GRAPH_STORE_PATH}' ---")

# --- 2. LangGraph Agent Definition ---

class AgentState(TypedDict):
    question: str
    table_info: str
    sql_query: str
    sql_result: str
    json_result: str
    final_answer: dict
    error: str
    error_history: List[str]
    report_status: str

llm = Ollama(**LLM_CONFIG)

# --- Agent Nodes (Workflow) ---

def retrieve_schema_from_graph_node(state: AgentState):
    print("Node: [Retrieve Schema from Graph]")
    question = state['question']
    try:
        G = nx.read_graphml(GRAPH_STORE_PATH)
    except FileNotFoundError:
        return {"error": f"Graph file not found at '{GRAPH_STORE_PATH}'. Please run setup first."}
    table_names = [n for n, d in G.nodes(data=True) if d['type'] == 'table']
    table_selection_prompt = PromptTemplate(
        template="""Based on the user's question, which of the following tables are most relevant?

**CRITICAL INSTRUCTIONS:**
1. Your response must be ONLY a comma-separated list of table names.
2. Do NOT include any explanations, greetings, or other text.
3. If no tables are relevant or the question is too vague (like a simple greeting), return the single word: "NONE".

User Question: {question}
Available Tables: {table_list}

Relevant Tables:""",
        input_variables=["question", "table_list"]
    ).format(question=question, table_list=", ".join(table_names))
    try:
        response = llm.invoke(table_selection_prompt)
        # Normalize response by taking the first line and removing potential markdown
        response_line = response.strip().split('\n')[0].replace("`", "")
        if "none" in response_line.lower():
            identified_tables = []
        else:
            identified_tables = [table.strip().upper() for table in response_line.split(',') if table.strip()]
        if not identified_tables:
            print("  > LLM identified no relevant tables for the query.")
            return {"table_info": ""}
        table_info = ""
        for table_name in identified_tables:
            if table_name not in G: continue
            table_info += f"Table Name: {table_name}\nColumns:\n"
            for neighbor in G.neighbors(table_name):
                if G.nodes[neighbor]['type'] == 'column':
                    col_data = G.nodes[neighbor]
                    col_name = neighbor.split('.')[-1]
                    col_type = col_data.get('dtype', '')
                    col_desc = col_data.get('description', '')
                    table_info += f"  - {col_name} ({col_type}): {col_desc}\n"
            table_info += "\n"
        print(f"  > Constructed Schema Info.")
        return {"table_info": table_info, "error_history": []}
    except Exception as e:
        return {"error": f"LLM failed to identify tables. Error: {e}"}


def generate_sql_node(state: AgentState):
    print("Node: [Generate SQL]")
    if not state.get('table_info'):
        print("  > No table info provided. Skipping SQL generation.")
        return {"sql_query": "NO_TABLES_FOUND"}
    error_context = ""
    if state.get('error_history'):
        previous_error = state['error_history'][-1]
        error_context = f"---\nPREVIOUS ATTEMPT FAILED!\nError: {previous_error}\nPlease analyze this error and the schema to generate a new, corrected SQL query.\n---"
    prompt_template = PromptTemplate(
        template="""You are an expert Oracle SQL developer. Your task is to generate a precise and executable Oracle SQL query. Only output the SQL query, with no other text or formatting.

{error_context}

DATABASE SCHEMA:
{table_info}
---
USER QUESTION:
{question}
---
SQL QUERY:""",
        input_variables=["table_info", "question", "error_context"]
    )
    prompt = prompt_template.format(table_info=state['table_info'], question=state['question'], error_context=error_context)
    try:
        sql_query_raw = llm.invoke(prompt)
        sql_query = re.sub(r'```sql|```|json', '', sql_query_raw, flags=re.IGNORECASE).strip().rstrip(';')
        print(f"  > Generated SQL:\n{sql_query}")
        return {"sql_query": sql_query}
    except Exception as e:
        return {"error": f"LLM failed to generate SQL. Error: {e}"}

def execute_sql_node(state: AgentState):
    """
    NEW, FLEXIBLE MOCK IMPLEMENTATION of the SQL execution node.
    This function checks for keywords in the SQL query instead of an exact match.
    """
    print("Node: [Execute SQL (FLEXIBLE MOCK)]")
    sql_query = state['sql_query']

    if sql_query == "NO_TABLES_FOUND":
        return {"sql_result": "NO_TABLES_FOUND", "json_result": "[]"}
    if not sql_query:
        return {"error": "No SQL query was generated to execute."}

    # Normalize the generated SQL query for better matching
    # (convert to uppercase, replace table aliases, remove extra whitespace)
    sql_query_normalized = ' '.join(sql_query.upper().split())
    # Replace common table names with the base names from your schema excel file for consistency
    sql_query_normalized = sql_query_normalized.replace("T_FIR_REGISTRATION", "FIR_DETAILS")
    sql_query_normalized = sql_query_normalized.replace("M_DISTRICT", "DISTRICT")
    
    print(f"  > Simulating execution for normalized query keywords: {sql_query_normalized}")

    # Iterate through our keyword-based mock database
    for keywords, df_result in MOCK_DB_RESULTS.items():
        keyword_list = keywords.upper().split()
        
        # Check if all keywords for a given entry are present in the generated SQL
        if all(word in sql_query_normalized for word in keyword_list):
            print(f"  > Keyword match found for: '{keywords}'. Returning mock data.")
            if df_result.empty:
                result_str = "The query returned no results."
                json_result = "[]"
            else:
                result_str = df_result.to_string()
                json_result = df_result.to_json(orient='records')
            
            return {"sql_result": result_str, "json_result": json_result, "error": ""}

    # If no keyword match is found after checking all entries, simulate an error
    print("  > No keyword match found in mock database. Simulating an error.")
    error_message = f"Mock DB Error: No entry found for a query containing these keywords."
    return {"error": error_message}

def generate_final_response_node(state: AgentState):
    print("Node: [Generate Final Response]")
    if state.get("sql_result") == "NO_TABLES_FOUND":
        print("  > Case: No relevant tables found.")
        return {"final_answer": { "type": "text", "answer": "I could not identify any relevant database tables for your question. Please try rephrasing your query to be more specific.", "data": [], "options": {} }}

    json_data_str = state.get("json_result", "[]")
    if not json_data_str or json_data_str == "[]":
        print("  > Case: Query returned no data.")
        return {"final_answer": { "type": "text", "answer": state.get("sql_result", "The query executed successfully but returned no data."), "data": [], "options": {} }}

    print("  > Case: Data found, deciding on visualization.")
    try:
        json_data = json.loads(json_data_str)
        columns = ", ".join(json_data[0].keys()) if json_data else ""
        router_prompt = PromptTemplate(
            template="""You are an expert data visualization assistant. Your task is to decide the best way to display data based on a user's question and the available data columns.

**Analysis Steps:**
1. Analyze the user's question for keywords indicating a specific format.
   - "list", "show me", "what are" -> "table"
   - "trends", "comparison", "by X vs Y" -> "bar_chart"
   - "breakdown", "distribution of", "share of" -> "pie_chart"
2. If no strong keywords are present, analyze the data columns. If there's a clear categorical column (like names, districts, dates) and a numerical column (like count, sum, rate), a "bar_chart" is often best. For all other cases, default to a "table".
3. If the data is just a single value or a simple fact, choose "text".

**Output Format:**
You MUST respond with a single, valid JSON object containing two keys: "type" and "text_answer".
- "type": Choose ONLY ONE from ["table", "bar_chart", "pie_chart", "text"].
- "text_answer": Write a short, one-sentence summary to accompany the visualization (e.g., "Here is a breakdown of crime rates by district.").

**User's Question:** {question}
**Available Data Columns:** {columns}

**JSON Response:""",
            input_variables=["question", "columns"]
        ).format(question=state['question'], columns=columns)
        router_response_str = llm.invoke(router_prompt)
        match = re.search(r'\{.*\}', router_response_str, re.DOTALL)
        if not match: raise ValueError("LLM did not return a valid JSON object for visualization type.")
        router_response = json.loads(match.group(0))
        viz_type = router_response.get("type", "table")
        text_answer = router_response.get("text_answer", "Here are the results.")
        print(f"  > Visualization type decided: {viz_type}")
        if viz_type in ["table", "text"]:
            return {"final_answer": { "type": viz_type, "answer": text_answer, "data": json_data, "options": {} }}
        print("  > Generating chart options...")
        chart_prompt = PromptTemplate(
            template="""You need to configure a {chart_type}. The user wants to see the relationship between different categories.
- The **label_column** should be the categorical field (e.g., names, dates, districts). This goes on the X-axis.
- The **data_column** must be the numerical field (e.g., count, sum, average). This is for the Y-axis values.

Your response MUST be a single, valid JSON object with keys for "label_column" and "data_column".

**User's Question:** {question}
**Available Columns:** {columns}

**JSON Response:""",
            input_variables=["chart_type", "question", "columns"]
        ).format(chart_type=viz_type, question=state['question'], columns=columns)
        chart_response_str = llm.invoke(chart_prompt)
        match = re.search(r'\{.*\}', chart_response_str, re.DOTALL)
        if not match: raise ValueError("LLM did not return a valid JSON object for chart options.")
        chart_options = json.loads(match.group(0))
        print(f"  > Chart options: {chart_options}")
        return {"final_answer": { "type": viz_type, "answer": text_answer, "data": json_data, "options": chart_options }}
    except Exception as e:
        print(f"  > Visualization generation failed: {e}. Defaulting to a table.")
        return {"final_answer": {
            "type": "table", "answer": "There was an issue creating a visualization, so here is the data in a table.",
            "data": json.loads(json_data_str), "options": {}
        }}

def generate_and_dispatch_report_node(state: AgentState):
    """
    Summarizes the data, creates a report file, saves it, and emails it.
    """
    print("Node: [Generate and Dispatch Report]")
    json_data_str = state.get("json_result", "[]")

    if not json_data_str or json_data_str == "[]":
        print("  > No data to report. Skipping.")
        return {"report_status": "Skipped: No data"}

    try:
        summary_prompt = PromptTemplate(
            template="""You are a data analyst. Your task is to provide a concise, insightful summary of the provided data.
Consider the user's original question to tailor your summary.

User's Question: {question}
Data (in JSON format):
{data}

Provide a brief, professional summary of the findings:""",
            input_variables=["question", "data"]
        ).format(question=state['question'], data=json_data_str)
        
        summary = llm.invoke(summary_prompt)
        print("  > Generated summary for report.")

        now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        report_content = f"""
======================================
      Automated Query Report
======================================

Generation Time: {now}

---
1. User Query
---
{state['question']}

---
2. Executed SQL Query
---
{state['sql_query']}

---
3. AI-Generated Summary
---
{summary}

---
4. Raw Data Result
---
{json.dumps(json.loads(json_data_str), indent=2)}
"""
        if not os.path.exists(REPORT_DIR):
            os.makedirs(REPORT_DIR)
        
        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        file_path = os.path.join(REPORT_DIR, f"report_{timestamp}.txt")
        
        with open(file_path, "w") as f:
            f.write(report_content)
        print(f"  > Report saved locally at: {file_path}")

        if not EMAIL_CONFIG["sender_email"] or EMAIL_CONFIG["sender_email"] == "your_email@gmail.com":
             print("  > Email not configured. Skipping email dispatch.")
             return {"report_status": f"Report generated at {file_path}, email skipped."}

        print("  > Preparing to send email...")
        msg = MIMEMultipart()
        msg['From'] = EMAIL_CONFIG["sender_email"]
        msg['To'] = EMAIL_CONFIG["recipient_email"]
        msg['Subject'] = f"Automated SQL Report: {state['question'][:50]}..."
        
        msg.attach(MIMEText(f"Attached is the automated report for the query: '{state['question']}'.\n\nSummary: {summary}", 'plain'))
        
        with open(file_path, "rb") as attachment:
            part = MIMEBase('application', 'octet-stream')
            part.set_payload(attachment.read())
        encoders.encode_base64(part)
        part.add_header('Content-Disposition', f"attachment; filename= {os.path.basename(file_path)}")
        msg.attach(part)
        
        with smtplib.SMTP(EMAIL_CONFIG["smtp_server"], EMAIL_CONFIG["smtp_port"]) as server:
            server.starttls()
            server.login(EMAIL_CONFIG["sender_email"], EMAIL_CONFIG["sender_password"])
            server.send_message(msg)
            print(f"  > Email sent successfully to {EMAIL_CONFIG['recipient_email']}")
        
        return {"report_status": f"Report generated and sent to {EMAIL_CONFIG['recipient_email']}"}

    except Exception as e:
        error_message = f"Failed during report generation/dispatch: {e}"
        print(f"  > ERROR: {error_message}")
        return {"report_status": error_message}


def should_regenerate_sql(state: AgentState):
    """
    Checks for an error and decides whether to regenerate SQL or continue.
    Includes a retry limit to prevent infinite loops.
    """
    print("Edge: [Check for SQL Error]")
    error_history = state.get('error_history', [])
    
    if state.get('error'):
        # Add the new error to the history
        error_history.append(state.get('error'))
        state['error_history'] = error_history

        # If we have tried too many times, stop.
        if len(error_history) >= 25:
            print(f"  > Decision: Error limit of {len(error_history)} reached. Ending.")
            # We return "end" which needs to be a valid edge in the graph
            return "end" 
            
        print(f"  > Decision: Error found (Attempt {len(error_history)}). Regenerating SQL.")
        return "regenerate"
    else:
        print("  > Decision: No error. Generating final response.")
        return "generate_response"

# --- 3. Build the Graph ---
def build_graph():
    workflow = StateGraph(AgentState)
    
    workflow.add_node("retrieve_schema", retrieve_schema_from_graph_node)
    workflow.add_node("generate_sql", generate_sql_node)
    workflow.add_node("execute_sql", execute_sql_node)
    workflow.add_node("generate_response", generate_final_response_node)
    workflow.add_node("generate_report", generate_and_dispatch_report_node)

    workflow.set_entry_point("retrieve_schema")
    
    workflow.add_edge("retrieve_schema", "generate_sql")
    workflow.add_edge("generate_sql", "execute_sql")
    
    # In your build_graph function:

    workflow.add_conditional_edges(
    "execute_sql",
    should_regenerate_sql,
    {
        "regenerate": "generate_sql",
        "generate_response": "generate_response",
        "end": END # Add this line to handle the retry limit
    }
)
    workflow.add_edge("generate_response", "generate_report")
    workflow.add_edge("generate_report", END)
    
    # Compile the graph with a recursion limit
    # Corrected line
    return workflow.compile(checkpointer=None)

# --- 4. Main Execution Block & Flask Server ---
def check_llm_connection():
    print(f"--- Checking connection to Ollama at {LLM_CONFIG['base_url']} ---")
    try:
        response = llm.invoke("Hello")
        if response:
            print("--- LLM Connection Successful! ---")
            return True
    except Exception as e:
        print("\n" + "="*60 + "\n!!! LLM CONNECTION FAILED !!!\n" + f"Error: {e}" + "\n" + "="*60)
        return False

app = Flask(__name__)
CORS(app) 
agent_app = None

@app.route('/transcribe', methods=['POST'])
def handle_transcription():
    if 'audio' not in request.files:
        return jsonify({"error": "No audio file part"}), 400
    
    audio_file = request.files['audio']
    print(f"\n[Received Audio File]: {audio_file.filename}")

    # --- SIMULATED TRANSCRIPTION ---
    print("  > Simulating transcription...")
    transcribed_text = "This is a simulated transcription of the audio file."
    print(f"  > Transcribed Text: {transcribed_text}")
    # --------------------------------

    return jsonify({"transcription": transcribed_text})


@app.route('/query', methods=['POST'])
def handle_query():
    global agent_app
    if not agent_app:
        return jsonify({"type": "text", "error": "Agent not initialized. Check server logs."}), 500
    data = request.json
    if not data or 'question' not in data:
        return jsonify({"type": "text", "error": "No question provided"}), 400
    user_question = data['question']
    print(f"\n[Received Query]: {user_question}")
    try:
        inputs = {"question": user_question, "error_history": []}
        final_payload = None
        
        # We run the graph and stream the results to find the final_answer payload
        for event in agent_app.stream(inputs):
            if "generate_response" in event:
                final_payload = event["generate_response"].get("final_answer")
                # Once we have the payload for the client, we can return it.
                # Report generation will continue in the background.
                if final_payload:
                    print("[Returning API response to client]")
                    return jsonify(final_payload)
        
        # Fallback in case the stream ends without a payload or due to an error limit
        return jsonify({"type": "text", "answer": "The agent could not find an answer after several attempts. Please try rephrasing your question."}), 500

    except Exception as e:
        print(f"\n[FATAL ERROR in /query]: {e}")
        return jsonify({"type": "text", "answer": f"A fatal error occurred on the server: {e}"}), 500

def run_flask():
    app.run(host='0.0.0.0', port=5001)

if __name__ == "__main__":
    if not check_llm_connection():
        sys.exit("Exiting due to LLM connection failure.")

    if not EMAIL_CONFIG["sender_email"] or EMAIL_CONFIG["sender_email"] == "your_email@gmail.com":
        print("\n" + "="*60)
        print("!!! WARNING: Email not configured. Reports will not be sent. !!!")
        print("Set your actual sender details in EMAIL_CONFIG to enable.")
        print("="*60)

    if not os.path.exists(GRAPH_STORE_PATH):
        create_and_save_schema_graph()
    else:
        print(f"--- Schema graph already exists at '{GRAPH_STORE_PATH}'. ---")

    print("\n--- Building LangGraph Agent ---")
    agent_app = build_graph()
    print("--- Agent is ready. ---")
    
    flask_thread = threading.Thread(target=run_flask)
    flask_thread.daemon = True
    flask_thread.start()
    
    print("\n--- Oracle NL2SQL Agent Backend is LIVE on http://localhost:5001 ---")
    try:
        flask_thread.join()
    except KeyboardInterrupt:
        print("\n--- Shutting down server. ---")
        sys.exit(0)