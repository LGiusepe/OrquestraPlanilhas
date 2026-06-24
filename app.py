import os
from fastapi import FastAPI, File, UploadFile, Form, Request
from fastapi.responses import HTMLResponse, FileResponse
from fastapi.templating import Jinja2Templates
import pandas as pd
import uvicorn

app = FastAPI()

# Mapeia a pasta onde estão os arquivos HTML
templates = Jinja2Templates(directory="templates")

UPLOAD_DIR = "temp_files"
os.makedirs(UPLOAD_DIR, exist_ok=True)

@app.get("/", response_class=HTMLResponse)
async def index(request: Request):
    return templates.TemplateResponse(request, "index.html", context={"colunas": None})

@app.post("/upload", response_class=HTMLResponse)
async def upload_file(request: Request, file: UploadFile = File(...)):
    filepath = os.path.join(UPLOAD_DIR, file.filename)
    with open(filepath, "wb") as f:
        f.write(file.file.read())
    
    if file.filename.endswith('.csv'):
        df = pd.read_csv(filepath, nrows=1)
    else:
        df = pd.read_excel(filepath, nrows=1)
        
    colunas = df.columns.tolist()
    
    # Chama o mesmo HTML, mas injetando a lista de colunas descobertas e o caminho do arquivo
    return templates.TemplateResponse(request, "index.html", context={
        "colunas": colunas, 
        "filepath": filepath
    })

@app.post("/processar")
async def processar_planilha(
    filepath: str = Form(...),
    nome_nova_coluna: str = Form(...),
    operacao: str = Form(...),
    coluna_a: str = Form(...),
    coluna_b: str = Form(...),
):
    if filepath.endswith('.csv'):
        df = pd.read_csv(filepath)
    else:
        df = pd.read_excel(filepath)

    col_idx_a = df.columns.get_loc(coluna_a) + 1
    col_idx_b = df.columns.get_loc(coluna_b) + 1
    
    def converter_para_letra_excel(n):
        string = ""
        while n > 0:
            n, resto = divmod(n - 1, 26)
            string = chr(65 + resto) + string
        return string

    letra_a = converter_para_letra_excel(col_idx_a)
    letra_b = converter_para_letra_excel(col_idx_b)

    formulas = []
    for i in range(2, len(df) + 2):
        if operacao == "SOMA":
            formulas.append(f"={letra_a}{i}+{letra_b}{i}")
        elif operacao == "MULTIPLICA":
            formulas.append(f"={letra_a}{i}*{letra_b}{i}")
        elif operacao == "SE_MAIOR":
            formulas.append(f'=IF({letra_a}{i}>{letra_b}{i}, "Maior", "Menor ou Igual")')

    df[nome_nova_coluna] = formulas
    output_path = os.path.join(UPLOAD_DIR, "planilha_formatada.xlsx")
    
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        df.to_excel(writer, index=False)

    return FileResponse(output_path, media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', filename='planilha_finalizada.xlsx')

if __name__ == "__main__":
    uvicorn.run(app, host="127.0.0.1", port=8000)