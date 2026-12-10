import os
import sqlite3
import pandas as pd
from flask import Flask, jsonify, request, send_from_directory
from consolidate import (
    DEFAULT_DB_OUTPUT,
    DEFAULT_EXCEL_OUTPUT,
    SHEET_BLACKLIST,
    consolidate_directory,
)

app = Flask(__name__, static_folder="static", template_folder="templates")

# Use a caller-provided directory instead of embedding a local or company path.
DEFAULT_DIR = os.environ.get(
    "SCRAPER_DATA_DIR",
    os.path.join(os.path.dirname(os.path.abspath(__file__)), "data"),
)
OUTPUT_EXCEL = DEFAULT_EXCEL_OUTPUT
OUTPUT_DB = DEFAULT_DB_OUTPUT

@app.route('/')
def index():
    # Vamos usar render_template para buscar o templates/index.html
    # mas vamos verificar se o diretório templates existe
    try:
        return send_from_directory("templates", "index.html")
    except Exception:
        return "Erro: templates/index.html não encontrado no servidor Flask.", 404

@app.route('/api/status', methods=['GET'])
def get_status():
    """Retorna o status geral da pasta padrão e se os arquivos consolidados já existem."""
    excel_path = os.path.join(DEFAULT_DIR, OUTPUT_EXCEL)
    db_path = os.path.join(DEFAULT_DIR, OUTPUT_DB)
    
    # Contar arquivos Excel na pasta e subpastas de forma recursiva
    excel_files = []
    if os.path.exists(DEFAULT_DIR):
        for root, dirs, files in os.walk(DEFAULT_DIR):
            for file in files:
                if file.endswith('.xlsx') and not file.startswith('~$') and file != OUTPUT_EXCEL:
                    rel_path = os.path.relpath(os.path.join(root, file), DEFAULT_DIR)
                    excel_files.append(rel_path)
        
    return jsonify({
        "default_directory": DEFAULT_DIR,
        "exists": os.path.exists(DEFAULT_DIR),
        "excel_files_count": len(excel_files),
        "excel_files": excel_files,
        "database_created": os.path.exists(db_path),
        "excel_created": os.path.exists(excel_path)
    })

@app.route('/api/scan', methods=['POST'])
def scan_directory():
    """Varre a pasta e subpastas em busca de arquivos Excel e abas qualificadas para extração."""
    data = request.get_json() or {}
    dir_path = data.get("directory", DEFAULT_DIR).strip()
    
    if not os.path.exists(dir_path):
        return jsonify({"success": False, "error": f"Diretório '{dir_path}' não encontrado."}), 404
        
    try:
        import openpyxl
        excel_files = []
        for root, dirs, files in os.walk(dir_path):
            for file in files:
                if file.endswith('.xlsx') and not file.startswith('~$') and file != OUTPUT_EXCEL:
                    excel_files.append(os.path.join(root, file))
        
        details = []
        for file_path in excel_files:
            rel_name = os.path.relpath(file_path, dir_path)
            try:
                wb = openpyxl.load_workbook(file_path, read_only=True)
                sheets = wb.sheetnames
                candidate_sheets = []
                other_sheets = []
                for s in sheets:
                    s_norm = s.strip().lower()
                    if s_norm in SHEET_BLACKLIST or any(bl in s_norm for bl in ['template', 'gráfico', 'grafico', 'notes']):
                        other_sheets.append(s)
                    else:
                        candidate_sheets.append(s)
                wb.close()
                details.append({
                    "filename": rel_name,
                    "total_sheets": len(sheets),
                    "candidate_sheets": candidate_sheets,
                    "ignored_sheets": other_sheets
                })
            except Exception as e:
                details.append({
                    "filename": rel_name,
                    "error": str(e)
                })
                
        return jsonify({
            "success": True,
            "directory": dir_path,
            "files": details
        })
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500

@app.route('/api/consolidate', methods=['POST'])
def run_consolidate():
    """Executa a rotina de consolidação no diretório configurado."""
    data = request.get_json() or {}
    dir_path = data.get("directory", DEFAULT_DIR).strip()
    
    if not os.path.exists(dir_path):
        return jsonify({"success": False, "error": "Diretório não existe."}), 404
        
    try:
        df = consolidate_directory(dir_path)
        
        if df is None or df.empty:
            return jsonify({
                "success": False,
                "error": "Nenhum dado pôde ser extraído dos arquivos Excel."
            })
            
        # Obter algumas estatísticas simples do dataframe
        num_rows = len(df)
        num_entities = df["Entity"].nunique()
        num_reviewers = df["Reviewer"].nunique()
        num_cycles = df["Cycle"].nunique()
        entities = df["Entity"].unique().tolist()
        
        return jsonify({
            "success": True,
            "stats": {
                "total_rows": num_rows,
                "entities_count": num_entities,
                "reviewers_count": num_reviewers,
                "cycles_count": num_cycles,
                "entities": entities
            }
        })
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500

@app.route('/api/query', methods=['POST'])
def run_sql_query():
    """Executa consultas SQL personalizadas na base de dados SQLite consolidada."""
    data = request.get_json() or {}
    query = data.get("query", "").strip()
    
    if not query:
        return jsonify({"success": False, "error": "Query vazia."}), 400
        
    db_path = os.path.join(DEFAULT_DIR, OUTPUT_DB)
    if not os.path.exists(db_path):
        return jsonify({"success": False, "error": "Banco de dados não encontrado. Por favor, execute a consolidação primeiro."}), 404
        
    try:
        conn = sqlite3.connect(db_path)
        # Executar a query usando Pandas
        df = pd.read_sql_query(query, conn)
        conn.close()
        
        # Limitar número de linhas retornadas para evitar estouro de memória na UI (max 1000)
        total_rows = len(df)
        df_limited = df.head(1000)
        
        # Converter dataframe para formato amigável para renderizar em tabela HTML
        columns = df_limited.columns.tolist()
        rows = df_limited.values.tolist()
        
        # Converter tipos complexos (ex: datetime) para string para serialização JSON
        cleaned_rows = []
        for r in rows:
            cleaned_row = []
            for val in r:
                if pd.isna(val):
                    cleaned_row.append(None)
                elif hasattr(val, 'isoformat'):
                    cleaned_row.append(val.isoformat())
                else:
                    cleaned_row.append(val)
            cleaned_rows.append(cleaned_row)
            
        return jsonify({
            "success": True,
            "columns": columns,
            "rows": cleaned_rows,
            "total_rows": total_rows,
            "returned_rows": len(cleaned_rows)
        })
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500

@app.route('/api/download/<filename>', methods=['GET'])
def download_file(filename):
    """Permite fazer o download dos arquivos consolidados gerados (Excel ou DB)."""
    if filename not in [OUTPUT_EXCEL, OUTPUT_DB]:
        return "Arquivo inválido.", 400
    return send_from_directory(DEFAULT_DIR, filename, as_attachment=True)

if __name__ == '__main__':
    # Criar subpastas estáticas se não existirem
    os.makedirs(os.path.join(os.path.dirname(__file__), "templates"), exist_ok=True)
    os.makedirs(os.path.join(os.path.dirname(__file__), "static"), exist_ok=True)
    
    print("Iniciando aplicação local Flask...")
    print(f"Abra o navegador em: http://localhost:5000")
    app.run(host='0.0.0.0', port=5000, debug=True)
