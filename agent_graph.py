# agent_word_docs.py

import os
import sys
import re
from typing import TypedDict, List, Dict

import oracledb
import pandas as pd
import networkx as nx
import docx  # New import for reading Word documents

from langchain_openai import ChatOpenAI
from langchain_core.prompts import PromptTemplate
from langgraph.graph import StateGraph, END

"""agent_graph

Utility to build an enriched schema graph and wire it into the agent
workflow. This module shows how Word docs (table descriptions) can be
loaded and added to the schema graph to provide richer context for the
LLM when generating SQL.
"""

# --- Configuration ---

# Oracle DB Connection Details
DB_CONFIG = {
    "user": "cctns_data",
    "password": "cctnsdata25",
    "dsn": "10.63.226.89:1521/testdb"
}

# LLM Configuration for LM Studio
LM_STUDIO_CONFIG = {
    "model": "llama3.3:70b",
    "base_url": "http://192.168.1.178:11434",
    "api_key": "not-required",
    "temperature": 0.0
}

# --- File Paths ---
SCHEMA_EXCEL_PATH = "cctns.xlsx"
GRAPH_STORE_PATH = "schema_graph_enriched.graphml" # New name for the enriched graph
WORD_DOC_FILES = [
    "T_FIR_ACT_SECTION.docx", "T_PERSON_INFO.docx", "T_FIR_COMPLAINANT_INFO.docx",
    "T_FIR_REGISTRATION.docx", "Master Tables Documentation.docx", "T_ACCUSED_INFO.docx",
    "T_FIR_MAJOR_MINOR_HEADS.docx"
]

# --- 1. Data Loading Functions ---

def load_descriptions_from_word_docs(file_paths: List[str]) -> Dict[str, str]:
    """
    NEW FUNCTION: Loads table descriptions from a list of Word document files.
    """
    print("--- Loading table descriptions from Word documents ---")
    descriptions = {}
    for file_path in file_paths:
        if not os.path.exists(file_path):
            print(f"  - WARNING: Document '{file_path}' not found. Skipping.")
            continue
        try:
            doc = docx.Document(file_path)
            full_text = "\n".join([para.text for para in doc.paragraphs if para.text.strip()])
            
            # Use the filename (without extension) as the default table name
            table_name_from_file = os.path.splitext(os.path.basename(file_path))[0].upper()

            # For the master document, parse it for multiple table descriptions
            if "MASTER" in table_name_from_file:
                matches = re.finditer(r'Table Name:\s*(\w+)\s*Description:(.*?)(?=Table Name:|\Z)', full_text, re.DOTALL | re.IGNORECASE)
                for match in matches:
                    table_name = match.group(1).strip().upper()
                    description = match.group(2).strip()
                    descriptions[table_name] = description
                    print(f"  - Found description for '{table_name}' in master document.")
            else:
                 descriptions[table_name_from_file] = full_text
                 print(f"  - Loaded description for '{table_name_from_file}'.")
                 
        except Exception as e:
            print(f"  - WARNING: Could not process Word document '{file_path}'. Reason: {e}")
    
    print(f"--- Successfully loaded {len(descriptions)} descriptions. ---")
    return descriptions

def create_and_save_schema_graph(doc_descriptions: Dict[str, str]):
    """
    MODIFIED FUNCTION: Now uses the descriptions from Word documents to enrich the graph nodes.
    """
    print("--- Graph Setup: Creating ENRICHED Schema Graph from Excel and Word Docs ---")
    # ... (The rest of this function is the same as the previous 'best' version)
    # The key change is how the 'description' attribute is populated for table nodes.
    
    G = nx.Graph()
    excel_file = pd.ExcelFile(SCHEMA_EXCEL_PATH)
    # ... (rest of the function)
    # In the loop where you create the table node:
    # G.add_node(table_name, type='table', description=doc_descriptions.get(table_name, f"Table containing {table_name.lower()} data."))

# --- 2. LangGraph Agent Definition (Unchanged) ---
# ... (All the agent state, nodes, and graph building code remains the same)

# --- 3. Main Execution Block ---

if __name__ == "__main__":
    # ... (check_llm_connection remains the same)

    # UPDATED LOGIC: Load Word docs first, then create the graph if it doesn't exist.
    if not os.path.exists(GRAPH_STORE_PATH):
        # 1. Load rich descriptions from Word docs
        doc_descriptions = load_descriptions_from_word_docs(WORD_DOC_FILES)
        
        # 2. Pass descriptions to the graph creation function
        create_and_save_schema_graph(doc_descriptions)
    else:
        print(f"--- Enriched schema graph already exists at '{GRAPH_STORE_PATH}'. Skipping creation. ---")
        print(f"--- To re-create it, please delete the '{GRAPH_STORE_PATH}' file and run again. ---")

    # ... (The rest of the main block to build and run the agent is the same)