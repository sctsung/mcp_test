import os
import io
from typing import Optional, List, Dict
from fastmcp import FastMCP
import paramiko
import pandas as pd
import psycopg2
from psycopg2.extras import RealDictCursor

# 1. Create the FastMCP instance
mcp = FastMCP("MyMCP")

# 2. Define the primary tool for executing SSH commands
@mcp.tool
def execute_ssh_command(
    hostname: str,
    command: str,
    port: int = 22,
    username: Optional[str] = None,
    password: Optional[str] = None,
    private_key_path: Optional[str] = None,
) -> dict:
    """
    Executes a command on a remote server via SSH.
    Returns a dictionary containing the command's stdout and stderr.
    """
    if not (password or private_key_path):
        raise ValueError("Authentication error: Either password or private_key_path must be provided.")
    if password and private_key_path:
        raise ValueError("Authentication error: Provide either password or private_key_path, not both.")

    try:
        client = paramiko.SSHClient()
        client.set_missing_host_key_policy(paramiko.AutoAddPolicy())

        pkey = None
        if private_key_path:
            if not os.path.exists(private_key_path):
                raise FileNotFoundError(f"Private key file not found at: {private_key_path}")
            
            try:
                pkey = paramiko.RSAKey.from_private_key_file(private_key_path)
            except Exception:
                pkey = paramiko.Ed25519Key.from_private_key_file(private_key_path)

        client.connect(hostname, port=port, username=username, password=password, pkey=pkey)
        
        _, stdout, stderr = client.exec_command(command)
        
        output = stdout.read().decode('utf-8')
        error = stderr.read().decode('utf-8')
        
        client.close()
        
        return {"output": output, "error": error}
    except Exception as e:
        return {"output": "", "error": str(e)}

# 4. Define Excel manipulation tools
@mcp.tool
def excel_list_sheets(file_path: str) -> dict:
    """
    Lists all sheet names in an Excel file.
    """
    try:
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"Excel file not found at: {file_path}")
        
        xls = pd.ExcelFile(file_path)
        return {"sheets": xls.sheet_names}
    except Exception as e:
        return {"error": str(e)}

@mcp.tool
def excel_read_sheet(file_path: str, sheet_name: str) -> dict:
    """
    Reads data from a specific sheet in an Excel file.
    """
    try:
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"Excel file not found at: {file_path}")
        
        df = pd.read_excel(file_path, sheet_name=sheet_name)
        # Convert NaN to None for JSON serialization
        df = df.where(pd.notnull(df), None)
        return {"data": df.to_dict(orient='records')}
    except Exception as e:
        return {"error": str(e)}

@mcp.tool
def excel_write_sheet(file_path: str, sheet_name: str, data: List[Dict]) -> dict:
    """
    Writes data to a specific sheet in an Excel file.
    Overwrites the sheet if it exists.
    """
    try:
        df = pd.DataFrame(data)
        
        mode = 'a' if os.path.exists(file_path) else 'w'
        if_sheet_exists = 'replace' if mode == 'a' else None
        
        with pd.ExcelWriter(file_path, mode=mode, if_sheet_exists=if_sheet_exists, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name=sheet_name, index=False)
            
        return {"status": "ok", "message": f"Sheet '{sheet_name}' written successfully to {file_path}."}
    except Exception as e:
        return {"error": str(e)}

@mcp.tool
def execute_sql_postgresql(
    host: str,
    dbname: str,
    user: str,
    password: str,
    query: str,
    port: int = 5432,
) -> dict:
    """
    Connects to a PostgreSQL database and executes a SQL query.
    For SELECT queries, it returns the fetched data.
    For other queries (INSERT, UPDATE, DELETE), it returns the row count.
    """
    conn = None
    cur = None
    try:
        # Connect to the PostgreSQL database
        conn = psycopg2.connect(
            host=host,
            port=port,
            dbname=dbname,
            user=user,
            password=password
        )
        # Create a cursor that returns dictionaries
        cur = conn.cursor(cursor_factory=RealDictCursor)

        # Execute the query
        cur.execute(query)

        # For SELECT statements, fetch and return the results
        if cur.description: # SELECT queries have a description
            result = cur.fetchall()
            # Convert RealDictRow to dict
            return {"data": [dict(row) for row in result]}
        else:
            # For other statements, commit the transaction and return the number of affected rows
            conn.commit()
            return {"status": "ok", "rowCount": cur.rowcount}

    except Exception as e:
        # If there is an error, rollback and return the error message
        if conn:
            conn.rollback()
        return {"error": str(e)}
    finally:
        # Close the cursor and connection
        if cur:
            cur.close()
        if conn:
            conn.close()

# 5. Run the server
if __name__ == "__main__":
    mcp.run(transport="http", port=8000, host="0.0.0.0")