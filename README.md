# NL2SQL Agent (dry_run_1)

This repository contains a lightweight NL2SQL agent used for development and testing. It includes three primary Python entry points:

- `agent.py` — Oracle-backed NL2SQL agent with live SQL execution.
- `mockagent.py` — Local mock variant that simulates SQL execution using keyword-based mock data (useful for offline testing).
- `agent_graph.py` — Utilities for creating an enriched schema graph (reads Word `.docx` docs to add descriptions).

Note: `.docx` and `.xlsx` files are treated as data and were intentionally not edited.

---

## Quick start (Windows / PowerShell)

1. Create and activate a virtual environment (recommended):

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

2. Install dependencies:

```powershell
pip install -r requirements.txt
```

3. (Optional) Syntax check for the main files:

```powershell
python -m py_compile "c:\QuadricIT\Ai4Ap\dry_run_1\mockagent.py" "c:\QuadricIT\Ai4Ap\dry_run_1\agent.py" "c:\QuadricIT\Ai4Ap\dry_run_1\agent_graph.py"
```

4. Run the mock agent (no DB required):

```powershell
python c:\QuadricIT\Ai4Ap\dry_run_1\mockagent.py
```

Or run the Oracle-backed agent (requires DB connectivity and credentials):

```powershell
python c:\QuadricIT\Ai4Ap\dry_run_1\agent.py
```

The Flask API listens on port `5001` by default (host `0.0.0.0`). Endpoints:
- `POST /query` — JSON payload: `{ "question": "..." }`.
- `POST /transcribe` — multipart form `audio` file (simulated transcription in mock).

---

## Configuration & Secrets

The code currently contains inline configuration blocks (LLM, email, DB). Before using in any shared environment, move secrets to environment variables or a secure secret store.

Examples (PowerShell session):

```powershell
# Temporary for current session
$env:EMAIL_SENDER = "you@example.com"
$env:EMAIL_PASSWORD = "strong-password"
$env:EMAIL_RECIPIENT = "recipient@example.com"
$env:LLM_BASE_URL = "http://your-ollama-or-llm-host:11434"
```

Suggested changes (recommended): update the code to read from the environment, e.g.:

```python
EMAIL_CONFIG = {
    "sender_email": os.environ.get("EMAIL_SENDER"),
    "sender_password": os.environ.get("EMAIL_PASSWORD"),
    "recipient_email": os.environ.get("EMAIL_RECIPIENT"),
    "smtp_server": os.environ.get("SMTP_SERVER", "smtp.gmail.com"),
    "smtp_port": int(os.environ.get("SMTP_PORT", 587))
}
```

---

## Schema graph and data files

- The schema is built from `cctns.xlsx` by default (`SCHEMA_EXCEL_PATH`). The graph is saved to `schema_graph.graphml` (or `schema_graph_enriched.graphml` for the enriched graph).
- To (re)generate the graph, delete the `.graphml` file and run the appropriate script. For `mockagent.py` and `agent.py`, the file is created automatically if missing.
- Word documents referenced by `agent_graph.py` are treated as sources for richer table descriptions and are not modified.

---

## Files changed during documentation pass

- `mockagent.py` — added module + function docstrings.
- `agent.py` — added module + function docstrings.
- `agent_graph.py` — added module docstring.

No behavior changes were made; these edits are documentation-only.

---

## Recommended next steps

- Replace inline secrets with environment variables and add a `.env.example` (do NOT commit secrets).
- Add unit tests for critical functions (e.g., mock SQL matcher, graph creation error cases).
- Run a linter (ruff/flake8) and optionally `mypy` for type checks.
- Expand docstrings for other major functions (LLM prompts, response routing) to include argument and return shapes.

---

## Troubleshooting

- If the Flask server fails to start because of missing LLM connectivity, ensure `LLM_CONFIG["base_url"]` points to a reachable LLM server or switch to `mockagent.py` for offline testing.
- For email issues, verify SMTP server/port and that less-secure-app access (if using Gmail) is properly configured or use an app password.

---

If you'd like, I can:
- Replace inline secrets with environment-variable support and add a `.env.example`.
- Add a couple of unit tests and run them.
- Produce a short developer guide describing the prompt templates and how to tune them.

Tell me which of those to do next and I'll proceed.

## Function reference (detailed)

This section documents the main functions across the key modules (`agent.py`,
`agent_graph.py`, and `mockagent.py`) so you can quickly understand their
purpose, inputs, outputs, and side effects. Focus is on `agent_graph.py` and
`agent.py` as requested; `mockagent.py` entries mirror the live agent but with
the mock execution path used for offline testing.

Notes on conventions used below:
- `state` refers to the `AgentState` TypedDict used by the LangGraph nodes.
- `json_result` is typically a JSON string produced by pandas `to_json(..., orient='records')`.

### agent.py

- create_and_save_schema_graph()
    - Purpose: Read table and column metadata from `SCHEMA_EXCEL_PATH` and
        write a NetworkX GraphML file to `GRAPH_STORE_PATH`.
    - Inputs: None (reads `SCHEMA_EXCEL_PATH` global).
    - Outputs: Writes `GRAPH_STORE_PATH` file and returns None.
    - Side effects: Exits the process with sys.exit(1) if the Excel file is missing.
    - Notes: Each sheet is treated as a table; column rows must include a name
        and type column. Useful when the agent needs a persisted schema for LLM
        prompts.

- retrieve_schema_from_graph_node(state: AgentState)
    - Purpose: LangGraph node — loads the schema graph and asks the LLM to pick
        relevant table(s) for the user's question.
    - Inputs: `state['question']` is required.
    - Outputs: Returns `{'table_info': str, 'error_history': []}` on success or
        `{'error': ...}` on failure.
    - Side effects: Reads `GRAPH_STORE_PATH` and calls the LLM via `llm.invoke(...)`.
    - Notes: Expects the LLM to return a comma-separated list of table names or
        `NONE`.

- generate_sql_node(state: AgentState)
    - Purpose: LangGraph node — asks the LLM to generate a precise Oracle SQL
        query that answers the user's question given `table_info`.
    - Inputs: `state['table_info']`, `state['question']`, optional `state['error_history']`.
    - Outputs: `{'sql_query': '<SQL>'}` on success, or `{'error': ...}`.
    - Side effects: Calls the LLM and strips markdown/formatting from the result.
    - Notes: If `table_info` is missing, returns `sql_query` = `"NO_TABLES_FOUND"`.

- execute_sql_node(state: AgentState)
    - Purpose: Execute the SQL generated by the previous node against Oracle.
    - Inputs: `state['sql_query']`.
    - Outputs: On SELECT: `{'sql_result': str, 'json_result': json_str, 'error': ''}`.
        On non-SELECT: `{'sql_result': message, 'json_result': '[]'}`. On DB errors: `{'error': ...}`.
    - Side effects: Opens an Oracle connection via `oracledb.connect(**DB_CONFIG)`.
    - Notes: Converts DB rows into a pandas DataFrame for pretty-print and
        JSON serialization.

- generate_final_response_node(state: AgentState)
    - Purpose: Decide how to present results (text, table, bar_chart, pie_chart)
        by querying the LLM to route visualization and optionally get chart options.
    - Inputs: `state['question']`, `state['json_result']`, `state['sql_result']`.
    - Outputs: `{'final_answer': {'type':..., 'answer':..., 'data':..., 'options':...}}`.
    - Side effects: Calls the LLM to decide the visualization type and chart
        configuration.
    - Notes: Falls back to a table if visualization generation fails.

- generate_and_dispatch_report_node(state: AgentState)
    - Purpose: Summarize results with the LLM, save a text report under
        `REPORT_DIR`, and optionally email it using `EMAIL_CONFIG`.
    - Inputs: `state['question']`, `state['json_result']`, `state['sql_query']`.
    - Outputs: `{'report_status': '...'}.`
    - Side effects: Writes files to disk and may send SMTP emails.
    - Notes: Skips email dispatch if email configuration is not set (safe for dev).

- should_regenerate_sql(state: AgentState)
    - Purpose: Decision edge for the LangGraph that determines whether to retry
        SQL generation after errors or continue to final response.
    - Inputs: `state['error']` and `state['error_history']`.
    - Outputs: One of the strings: `'regenerate'`, `'generate_response'` (or in
        the other code path `'end'`).
    - Side effects: Updates `state['error_history']` when errors occur.

- build_graph()
    - Purpose: Construct the StateGraph workflow: retrieve_schema -> generate_sql
        -> execute_sql -> (conditional) -> generate_response -> generate_report -> END
    - Inputs: None.
    - Outputs: Returns the compiled workflow object.
    - Notes: This compiled object exposes `.invoke(...)` and `.stream(...)` used
        by the Flask server to run the agent.

- check_llm_connection()
    - Purpose: Sanity-check connectivity to the configured LLM by calling
        `llm.invoke("Hello")`.
    - Inputs: None.
    - Outputs: `True` if LLM responds, otherwise `False`.

- handle_transcription() (Flask endpoint)
    - Purpose: HTTP POST endpoint `/transcribe` that expects a multipart `audio`
        file and returns a simulated transcription.
    - Inputs: `request.files['audio']`.
    - Outputs: JSON `{'transcription': '...'}` or `400` error when missing.
    - Notes: Mock implementation in these scripts; replace with a real STT
        integration for production.

- handle_query() (Flask endpoint)
    - Purpose: HTTP POST endpoint `/query` that accepts `{ "question": "..." }`.
    - Inputs: JSON body with `question`.
    - Outputs: The `final_answer` payload produced by the workflow (JSON).
    - Side effects: Streams the workflow and returns the payload once
        `generate_response` node emits it. Triggers background report generation.

- run_flask()
    - Purpose: Start the Flask app on host `0.0.0.0` and port `5001`.


### agent_graph.py

- load_descriptions_from_word_docs(file_paths: List[str]) -> Dict[str,str]
    - Purpose: Read a list of Word `.docx` files and extract table descriptions
        for use in an enriched schema graph.
    - Inputs: `file_paths` list of strings.
    - Outputs: Dict mapping `TABLE_NAME` -> description string.
    - Side effects: Reads files from disk and logs warnings if missing.
    - Notes: Detects a "master" document with multiple table entries using a
        simple regex. Returns only textual content — no structural parsing.

- create_and_save_schema_graph(doc_descriptions: Dict[str,str])
    - Purpose: Build an enriched schema graph using both the Excel schema and
        the `doc_descriptions` for richer `description` attributes on table nodes.
    - Inputs: `doc_descriptions` (from the function above).
    - Outputs: Writes `schema_graph_enriched.graphml`.
    - Side effects: Same as the simpler graph builder but includes descriptions
        from Word docs where available.


### mockagent.py (notes)

The `mockagent.py` module mirrors the live `agent.py` workflow but uses a
keyword-based `MOCK_DB_RESULTS` dictionary instead of a live Oracle DB.
Key functions are the same as in `agent.py` (create_and_save_schema_graph,
retrieve_schema_from_graph_node, generate_sql_node, execute_sql_node,
generate_final_response_node, generate_and_dispatch_report_node, should_regenerate_sql,
build_graph, check_llm_connection, handle_transcription, handle_query, run_flask).

Important difference: `execute_sql_node` in `mockagent.py` performs flexible
keyword matching against `MOCK_DB_RESULTS` and returns pandas DataFrame JSON
results rather than running SQL.

### Typical flow (how nodes interact)

1. Flask `/query` receives `{"question": "..."}` and calls the compiled
     workflow.
2. `retrieve_schema_from_graph_node` loads the schema and asks the LLM which
     tables are relevant.
3. `generate_sql_node` prompts the LLM to produce SQL for the selected tables.
4. `execute_sql_node` runs the query (mock or real DB) and returns results.
5. `should_regenerate_sql` decides whether to retry SQL generation or proceed.
6. `generate_final_response_node` picks a presentation format and packages the
     `final_answer` payload.
7. `generate_and_dispatch_report_node` writes a local report and optionally
     emails it.

---


