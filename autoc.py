
import pandas as pd
from docx import Document
import os
from docx2pdf import convert
from multiprocessing import Pool

# Caminhos dos arquivos
excel_file = "camara pla.xlsx"
word_template = "{{número_ofício}}- 2025 - OFÍCIO - SEDEC-GAB_PROCESSO Nº {{número_processo}} - INDICAÇÃO DA CÂMARA.docx"
output_folder = "arquivos_gerados"
log_file = os.path.join(output_folder, "log.txt")

# Criar pasta de saída se não existir
os.makedirs(output_folder, exist_ok=True)

# Ler a planilha Excel
planilha = pd.read_excel(excel_file, engine="openpyxl")

# Função para preencher documento mantendo estilo
def preencher_documento(template_path, dados):
    doc = Document(template_path)
    for p in doc.paragraphs:
        for run in p.runs:
            if "{{numero_oficio}}" in run.text:
                run.text = run.text.replace("{{numero_oficio}}", str(dados["numero_oficio"]))
            if "{{data_oficio}}" in run.text:
                run.text = run.text.replace("{{data_oficio}}", str(dados["data_oficio"]))
            if "{{numero_processo}}" in run.text:
                run.text = run.text.replace("{{numero_processo}}", str(dados["numero_processo"]))
            if "{{info_processo}}" in run.text:
                run.text = run.text.replace("{{info_processo}}", str(dados["info_processo"]))
    return doc

# Função para processar cada linha
def processar_linha(row):
    numero_oficio = str(row["numero_oficio"])
    numero_processo = str(row["numero_processo"]).replace("/", "-")  # Sanitizar barra
    output_docx = os.path.join(output_folder, f"{numero_oficio}_{numero_processo}.docx")
    output_pdf = os.path.join(output_folder, f"{numero_oficio}_{numero_processo}.pdf")

    documento = preencher_documento(word_template, row)
    documento.save(output_docx)
    convert(output_docx, output_pdf)

    return f"Criado: {output_docx} | PDF: {output_pdf}"

# Executar em paralelo
if __name__ == "__main__":
    with Pool() as pool:
        log_entries = pool.map(processar_linha, [row for _, row in planilha.iterrows()])

    # Salvar log
    with open(log_file, "w", encoding="utf-8") as f:
        f.write("\n".join(log_entries))

    print(f"Processo concluído! {len(log_entries)} arquivos gerados. Log salvo em {log_file}.")
