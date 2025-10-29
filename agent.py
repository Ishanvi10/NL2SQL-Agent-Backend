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

import oracledb
import pandas as pd
import networkx as nx
from flask import Flask, request, jsonify
from flask_cors import CORS
import threading

from langchain_core.prompts import PromptTemplate
from langchain_community.llms import Ollama
from langgraph.graph import StateGraph, END

"""agent

Primary NL2SQL agent implementation with a live Oracle execution path.
This module builds a schema graph from an Excel file, connects to an
Oracle database to execute generated SQL, wraps LLM prompts for
table-selection, SQL generation, and visualization routing, and
exposes a Flask API for queries and transcription.

Keep sensitive credentials out of source control; use env vars in
production.
"""

# --- Configuration ---

# Oracle DB Connection Details
DB_CONFIG = {
    "user": "cctns_data",
    "password": "cctnsdata25",
    "dsn": "10.63.226.89:1521/testdb"
}

# LLM Configuration for your Ollama server
LLM_CONFIG = {
    "model": "llama3.3:70b",
    "base_url": "http://10.10.1.88:11434"
}

# --- NEW: Email and Report Configuration ---
EMAIL_CONFIG = {
    # IMPORTANT: Use environment variables for security.
    "sender_email": "",
    "sender_password": "",
    "recipient_email": "", # The email address to send reports to
    "smtp_server": "smtp.gmail.com",
    "smtp_port": 587
}
REPORT_DIR = "reports"


SCHEMA_EXCEL_PATH = "cctns.xlsx"
GRAPH_STORE_PATH = "schema_graph.graphml"


# --- 1. Graph Setup (No Changes) ---
def create_and_save_schema_graph():
    """Create a NetworkX schema graph from the Excel schema file.

    Each sheet in `SCHEMA_EXCEL_PATH` is treated as a table. The first
    header row is used for a canonical table name and the subsequent
    rows for column metadata. The graph is saved to `GRAPH_STORE_PATH`.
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
            print(f"   - WARNING: Could not process sheet '{sheet_name}'. Reason: {e}")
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
    final_answer: dict # The final payload for the frontend
    error: str
    error_history: List[str]
    report_status: str

try:
    import requests
except ImportError:
    print("Error: 'requests' library not found. Please install it using: pip install requests")
    sys.exit(1)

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
1.  Your response must be ONLY a comma-separated list of table names.
2.  Do NOT include any explanations, greetings, or other text.
3.  If no tables are relevant or the question is too vague (like a simple greeting), return the single word: "NONE".

User Question: {question}
Available Tables: {table_list}

Relevant Tables:""",
        input_variables=["question", "table_list"]
    ).format(question=question, table_list=", ".join(table_names))
    try:
        response = llm.invoke(table_selection_prompt)
        if "none" in response.lower():
            identified_tables = []
        else:
            identified_tables = [table.strip().upper() for table in response.split(',') if table.strip()]
        if not identified_tables:
            print("   > LLM identified no relevant tables for the query.")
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
                    table_info += f"   - {col_name} ({col_type}): {col_desc}\n"
            table_info += "\n"
        print(f"   > Constructed Schema Info.")
        return {"table_info": table_info, "error_history": []}
    except Exception as e:
        return {"error": f"LLM failed to identify tables. Error: {e}"}


def generate_sql_node(state: AgentState):
    print("Node: [Generate SQL]")
    if not state.get('table_info'):
        print("   > No table info provided. Skipping SQL generation.")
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
        print(f"   > Generated SQL:\n{sql_query}")
        return {"sql_query": sql_query}
    except Exception as e:
        return {"error": f"LLM failed to generate SQL. Error: {e}"}


def execute_sql_node(state: AgentState):
    print("Node: [Execute SQL]")
    sql_query = state['sql_query']
    if sql_query == "NO_TABLES_FOUND":
        return {"sql_result": "NO_TABLES_FOUND", "json_result": "[]"}
    if not sql_query:
        return {"error": "No SQL query was generated to execute."}
    try:
        print("   > Connecting to Oracle DB...")
        with oracledb.connect(**DB_CONFIG) as connection:
            with connection.cursor() as cursor:
                print(f"   > Executing query: {sql_query}")
                cursor.execute(sql_query)
                if cursor.description:
                    columns = [col[0] for col in cursor.description]
                    rows = cursor.fetchall()
                    if not rows:
                        result_str, json_result = "The query returned no results.", "[]"
                    else:
                        df = pd.DataFrame(rows, columns=columns)
                        result_str = df.to_string()
                        json_result = df.to_json(orient='records')
                else:
                    result_str, json_result = f"Query executed successfully. {cursor.rowcount} rows affected.", "[]"
                print(f"   > Query successful.")
                return {"sql_result": result_str, "json_result": json_result, "error": ""}
    except oracledb.Error as e:
        error_message = f"Oracle DB Error: {e}".strip()
        return {"error": error_message}
    except Exception as e:
        error_message = f"An unexpected error occurred: {e}".strip()
        return {"error": error_message}

def generate_final_response_node(state: AgentState):
    print("Node: [Generate Final Response]")
    if state.get("sql_result") == "NO_TABLES_FOUND":
        print("   > Case: No relevant tables found.")
        return {"final_answer": { "type": "text", "answer": "I could not identify any relevant database tables for your question. Please try rephrasing your query to be more specific.", "data": [], "options": {} }}

    json_data_str = state.get("json_result", "[]")
    if not json_data_str or json_data_str == "[]":
        print("   > Case: Query returned no data.")
        return {"final_answer": { "type": "text", "answer": state.get("sql_result", "The query executed successfully but returned no data."), "data": [], "options": {} }}

    print("   > Case: Data found, deciding on visualization.")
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
        match = re.search(r'{.*}', router_response_str, re.DOTALL)
        if not match: raise ValueError("LLM did not return a valid JSON object for visualization type.")
        router_response = json.loads(match.group(0))
        viz_type = router_response.get("type", "table")
        text_answer = router_response.get("text_answer", "Here are the results.")
        print(f"   > Visualization type decided: {viz_type}")
        if viz_type in ["table", "text"]:
            return {"final_answer": { "type": viz_type, "answer": text_answer, "data": json_data, "options": {} }}
        print("   > Generating chart options...")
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
        match = re.search(r'{.*}', chart_response_str, re.DOTALL)
        if not match: raise ValueError("LLM did not return a valid JSON object for chart options.")
        chart_options = json.loads(match.group(0))
        print(f"   > Chart options: {chart_options}")
        return {"final_answer": { "type": viz_type, "answer": text_answer, "data": json_data, "options": chart_options }}
    except Exception as e:
        print(f"   > Visualization generation failed: {e}. Defaulting to a table.")
        return {"final_answer": {
            "type": "table", "answer": "There was an issue creating a visualization, so here is the data in a table.",
            "data": json.loads(json_data_str), "options": {}
        }}

# --- NEW: Node for Summarizing, Saving, and Emailing a Report ---
def generate_and_dispatch_report_node(state: AgentState):
    """
    Summarizes the data, creates a report file, saves it, and emails it.
    """
    print("Node: [Generate and Dispatch Report]")
    json_data_str = state.get("json_result", "[]")

    # Only proceed if there is data
    if not json_data_str or json_data_str == "[]":
        print("   > No data to report. Skipping.")
        return {"report_status": "Skipped: No data"}

    try:
        # 1. Summarize the data using the LLM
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
        print("   > Generated summary for report.")

        # 2. Create the report content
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
        # 3. Save the report to a local file
        if not os.path.exists(REPORT_DIR):
            os.makedirs(REPORT_DIR)
        
        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        file_path = os.path.join(REPORT_DIR, f"report_{timestamp}.txt")
        
        with open(file_path, "w") as f:
            f.write(report_content)
        print(f"   > Report saved locally at: {file_path}")

        # 4. Email the report
        if not EMAIL_CONFIG["sender_email"] or EMAIL_CONFIG["sender_email"] == "your_email@gmail.com":
             print("   > Email not configured. Skipping email dispatch.")
             return {"report_status": f"Report generated at {file_path}, email skipped."}

        print("   > Preparing to send email...")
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
            print(f"   > Email sent successfully to {EMAIL_CONFIG['recipient_email']}")
        
        return {"report_status": f"Report generated and sent to {EMAIL_CONFIG['recipient_email']}"}

    except Exception as e:
        error_message = f"Failed during report generation/dispatch: {e}"
        print(f"   > ERROR: {error_message}")
        return {"report_status": error_message}


def should_regenerate_sql(state: AgentState):
    print("Edge: [Check for SQL Error]")
    if state.get('error'):
        print("   > Decision: Error found. Regenerating SQL.")
        error_history = state.get('error_history', [])
        error_history.append(state.get('error'))
        state['error_history'] = error_history[-3:]
        return "regenerate"
    else:
        print("   > Decision: No error. Generating final response.")
        return "generate_response"


# --- 3. Build the Graph ---
def build_graph():
    workflow = StateGraph(AgentState)
    
    workflow.add_node("retrieve_schema", retrieve_schema_from_graph_node)
    workflow.add_node("generate_sql", generate_sql_node)
    workflow.add_node("execute_sql", execute_sql_node)
    workflow.add_node("generate_response", generate_final_response_node)
    # --- NEW: Add the report node ---
    workflow.add_node("generate_report", generate_and_dispatch_report_node)

    workflow.set_entry_point("retrieve_schema")
    
    workflow.add_edge("retrieve_schema", "generate_sql")
    workflow.add_edge("generate_sql", "execute_sql")
    
    workflow.add_conditional_edges(
        "execute_sql",
        should_regenerate_sql,
        {
            "regenerate": "generate_sql",
            # --- UPDATED: Route successful queries to the response node first ---
            "generate_response": "generate_response"
        }
    )
    # --- NEW: After generating the API response, generate the report ---
    workflow.add_edge("generate_response", "generate_report")
    workflow.add_edge("generate_report", END)
    
    return workflow.compile()

# --- 4. Main Execution Block & Flask Server (Robust) ---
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

# NEW: Endpoint for handling audio transcription
@app.route('/transcribe', methods=['POST'])
def handle_transcription():
    if 'audio' not in request.files:
        return jsonify({"error": "No audio file part"}), 400
    
    audio_file = request.files['audio']
    print(f"\n[Received Audio File]: {audio_file.filename}")

    # --- SIMULATED TRANSCRIPTION ---
    print("   > Simulating transcription...")
    transcribed_text = "This is a simulated transcription of the audio file."
    print(f"   > Transcribed Text: {transcribed_text}")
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
        inputs = {"question": user_question}
        final_payload = None
        # We now run the graph in a separate thread to not block the API response
        # The report generation happens in the background
        thread = threading.Thread(target=agent_app.invoke, args=(inputs,))
        thread.start()
        
        # For the API, we still want to stream the result for the final_answer
        for event in agent_app.stream(inputs):
            if "generate_response" in event:
                final_payload = event["generate_response"].get("final_answer")
                # Once we have the payload for the client, we can return it.
                # The report generation will continue in the background.
                if final_payload:
                    print("[Returning API response to client]")
                    return jsonify(final_payload)
        
        # Fallback in case the stream ends without a payload
        return jsonify({"type": "text", "answer": "The agent finished, but no final answer was captured."}), 500

    except Exception as e:
        print(f"\n[FATAL ERROR in /query]: {e}")
        return jsonify({"type": "text", "answer": f"A fatal error occurred on the server: {e}"}), 500

def run_flask():
    app.run(host='0.0.0.0', port=5001)

if __name__ == "__main__":
    if not check_llm_connection():
        sys.exit("Exiting due to LLM connection failure.")

    # --- NEW: Check email config at startup ---
    if not EMAIL_CONFIG["sender_email"] or EMAIL_CONFIG["sender_email"] == "your_email@gmail.com":
        print("\n" + "="*60)
        print("!!! WARNING: Email not configured. Reports will not be sent. !!!")
        print("Set EMAIL_USER and EMAIL_PASSWORD environment variables to enable.")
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