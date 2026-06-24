import os
from fastapi import FastAPI, File, UploadFile, Request, HTTPException
from fastapi.responses import HTMLResponse, FileResponse
from fastapi.templating import Jinja2Templates
from pydantic import BaseModel
from typing import List, Optional
import pandas as pd
import uvicorn

app = FastAPI()
templates = Jinja2Templates(directory="templates")

UPLOAD_DIR = "temp_files"
os.makedirs(UPLOAD_DIR, exist_ok=True)

class EtapaEstruturada(BaseModel):
    nome_coluna: str
    operacao: str
    coluna_origem: str
    coluna_destino: Optional[str] = None
    param_val: Optional[str] = None
    param_operador: Optional[str] = None
    param_verdadeiro: Optional[str] = None
    param_falso: Optional[str] = None

class OrcamentoPayload(BaseModel):
    filepath: str
    etapas: List[EtapaEstruturada]

@app.get("/", response_class=HTMLResponse)
async def index(request: Request):
    return templates.TemplateResponse(request, "index.html")

@app.post("/upload")
async def upload_file(file: UploadFile = File(...)):
    filepath = os.path.join(UPLOAD_DIR, file.filename)
    with open(filepath, "wb") as f:
        f.write(file.file.read())
    
    df = pd.read_csv(filepath) if file.filename.endswith('.csv') else pd.read_excel(filepath)
    return {"colunas": df.columns.tolist(), "total_linhas": len(df), "filepath": filepath}

@app.post("/processar")
async def processar_planilha(payload: OrcamentoPayload):
    if not os.path.exists(payload.filepath):
        raise HTTPException(status_code=400, detail="Arquivo original não encontrado.")

    df = pd.read_csv(payload.filepath) if payload.filepath.endswith('.csv') else pd.read_excel(payload.filepath)
    total_linhas = len(df)

    def pegar_letra(nome_coluna):
        if nome_coluna not in df.columns: return "A"
        n = df.columns.get_loc(nome_coluna) + 1
        string = ""
        while n > 0:
            n, resto = divmod(n - 1, 26)
            string = chr(65 + resto) + string
        return string

    for et in payload.etapas:
        letraA = pegar_letra(et.coluna_origem)
        rows_limit = total_linhas + 1

        # Categoria: Métricas de Única Célula (Acumuladores)
        if et.operacao in ['SUM', 'AVERAGE', 'MAX', 'MIN', 'COUNT', 'COUNTA']:
            df[et.nome_coluna] = ""
            df.loc[0, et.nome_coluna] = f"={et.operacao}({letraA}2:{letraA}{rows_limit})"
        
        elif et.operacao == 'COUNTIF':
            df[et.nome_coluna] = ""
            df.loc[0, et.nome_coluna] = f'=COUNTIF({letraA}2:{letraA}{rows_limit}; "{et.param_val}")'

        # Categoria: Linha por Linha (Cadeia estendida)
        elif et.operacao == 'IF':
            formulas = []
            comp = et.param_val
            # Se for texto, insere aspas na fórmula do excel
            comp_final = f'"{comp}"' if (comp and not comp.replace('.','',1).isdigit()) else comp
            for i in range(2, total_linhas + 2):
                formulas.append(f'=IF({letraA}{i}{et.param_operador}{comp_final}; "{et.param_verdadeiro}"; "{et.param_falso}")')
            df[et.nome_coluna] = formulas

        elif et.operacao == 'CONCAT':
            letraB = pegar_letra(et.coluna_destino)
            formulas = []
            for i in range(2, total_linhas + 2):
                formulas.append(f'=CONCAT({letraA}{i}; "{et.param_val}"; {letraB}{i})')
            df[et.nome_coluna] = formulas

        elif et.operacao == 'VLOOKUP':
            formulas = []
            for i in range(2, total_linhas + 2):
                formulas.append(f'=VLOOKUP({letraA}{i}; {et.param_val}; {et.param_verdadeiro}; FALSE)')
            df[et.nome_coluna] = formulas

    output_path = os.path.join(UPLOAD_DIR, "resultado_final.xlsx")
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        df.to_excel(writer, index=False)

    return FileResponse(output_path, media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

if __name__ == "__main__":
    uvicorn.run(app, host="127.0.0.1", port=8000)