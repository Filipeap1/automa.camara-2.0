import os
import sys
import time
import pandas as pd
from docx import Document
from multiprocessing import Pool
from win32com import client

# -----------------------------
# Configurações de entrada/saída
# -----------------------------
excel_file = "camara pla.xlsx"
word_template = "{{número_ofício}}- 2025 - OFÍCIO - SEDEC-GAB_PROCESSO Nº {{número_processo}} - INDICAÇÃO DA CÂMARA.docx"
output_folder = "arquivos_gerados"
log_file = os.path.join(output_folder, "log.txt")

os.makedirs(output_folder, exist_ok=True)
planilha = pd.read_excel(excel_file, engine="openpyxl")

# -----------------------------
# Utilitário de barra de progresso (sem dependências externas)
# -----------------------------
def progress_bar(current:int, total:int, prefix:str="", length:int=40):
    """Renderiza uma barra de progresso no terminal usando carriage return.
    current: itens processados
    total: total de itens
    prefix: texto antes da barra
    length: largura da barra
    """
    if total <= 0:
        total = 1
    percent = current / total
    filled = int(length * percent)
    bar = "█" * filled + "-" * (length - filled)
    sys.stdout.write(f"\r{prefix} |{bar}| {int(percent*100):3d}% ({current}/{total})")
    sys.stdout.flush()
    if current >= total:
        sys.stdout.write("\n")
        sys.stdout.flush()


# -----------------------------
# Preenchimento do template .docx
# -----------------------------
def preencher_documento(template_path, dados):
    """
    Preenche placeholders SEM tocar cabeçalhos/rodapés e SEM sobrescrever runs que não mudam.
    Também percorre células de tabelas do corpo para substituir texto.
    """
    doc = Document(template_path)

    repl = {
        "{{numero_oficio}}": str(dados.get("numero_oficio", "")),
        "{{número_ofício}}": str(dados.get("numero_oficio", "")),
        "{{data_oficio}}": str(dados.get("data_oficio", "")),
        "{{data_do_ofício}}": str(dados.get("data_oficio", "")),
        "{{numero_processo}}": str(dados.get("numero_processo", "")),
        "{{número_processo}}": str(dados.get("numero_processo", "")),
        "{{info_processo}}": str(dados.get("info_processo", "")),
        "{{informações_do_processo}}": str(dados.get("info_processo", "")),
    }

    def _replace_in_runs(runs):
        for run in runs:
            orig = run.text
            new = orig
            for k, v in repl.items():
                if k in new:
                    new = new.replace(k, v)
            if new != orig:
                run.text = new  # só escreve se mudou

    # Corpo: parágrafos fora de cabeçalhos/rodapés
    for p in doc.paragraphs:
        _replace_in_runs(p.runs)

    # Corpo: tabelas (células)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    _replace_in_runs(p.runs)

    return doc


def gerar_docx(row):
    numero_oficio = str(row["numero_oficio"]) if not pd.isna(row.get("numero_oficio", None)) else ""
    numero_processo = str(row["numero_processo"]) if not pd.isna(row.get("numero_processo", None)) else ""
    numero_processo = numero_processo.replace("/", "-")

    output_docx = os.path.join(output_folder, f"{numero_oficio}-2025 - OFÍCIO - SEDEC-GAB {numero_processo}.docx")
    output_pdf = os.path.join(output_folder, f"{numero_oficio}-2025 - OFÍCIO - SEDEC-GAB {numero_processo}.pdf")

    if os.path.exists(output_docx) and os.path.exists(output_pdf):
        return f"Ignorado (já existe): {output_docx}\n{output_pdf}\n", output_docx, output_pdf

    documento = preencher_documento(word_template, row)
    documento.save(output_docx)

    return f"Docx criado: {output_docx}\n", output_docx, output_pdf


def converter_lote_para_pdf(docx_pdf_pairs):
    WD_FORMAT_PDF = 17
    word = client.gencache.EnsureDispatch('Word.Application')
    word.Visible = False

    logs = []
    total = len(docx_pdf_pairs)
    processed = 0
    try:
        for docx_path, pdf_path in docx_pdf_pairs:
            processed += 1
            progress_bar(processed, total, prefix="Convertendo para PDF")

            if os.path.exists(pdf_path):
                logs.append(f"Ignorado (PDF já existe): {pdf_path}\n")
                continue

            abs_docx = os.path.abspath(docx_path)
            abs_pdf = os.path.abspath(pdf_path)

            try:
                doc = word.Documents.Open(abs_docx)
                doc.SaveAs(abs_pdf, FileFormat=WD_FORMAT_PDF)
                doc.Close(False)
                logs.append(f"PDF criado: {pdf_path}\n")
            except Exception as e:
                logs.append(f"ERRO convertendo '{docx_path}': {e}\n")
                try:
                    doc.Close(False)
                except Exception:
                    pass
    finally:
        try:
            word.Quit()
        except Exception:
            pass

    return logs


if __name__ == "__main__":
    total_rows = len(planilha.index)
    # 1) Geração dos DOCX (pode ser em paralelo)
    # Para exibir progresso nesta etapa, vamos iterar manualmente e usar a Pool para acelerar,
    # mas atualizando a barra a cada tarefa concluída.
    progress_bar(0, total_rows, prefix="Gerando DOCX   ")

    # Estratégia: map assíncrono + callback para progresso
    def _callback(_):
        _callback.counter += 1
        progress_bar(_callback.counter, total_rows, prefix="Gerando DOCX   ")
    _callback.counter = 0

    with Pool() as pool:
        async_res = []
        for _, row in planilha.iterrows():
            async_res.append(pool.apply_async(gerar_docx, args=(row,), callback=_callback))
        resultados = [r.get() for r in async_res]

    # 2) Conversão para PDF SEQUENCIAL via win32com/Word (sem Pool)
    pairs = []
    logs = []
    for log_msg, output_docx, output_pdf in resultados:
        logs.append(log_msg)
        pairs.append((output_docx, output_pdf))

    logs += converter_lote_para_pdf(pairs)

    # 3) Salva o log
    with open(log_file, "w", encoding="utf-8") as f:
        f.write("".join(logs))

    print(f"\nProcesso concluído! {len(resultados)} linhas processadas. Log salvo em {log_file}.")
