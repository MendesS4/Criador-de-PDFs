import pandas as pd
from PyPDF2 import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter
from reportlab.lib.units import cm
import io
import os
import re

POS_NOME = (9.2*cm, 13.1*cm)
POS_VINCULO = (6.8*cm, 12.2*cm)
POS_HORAS = (15.7*cm, 9.7*cm)
FONTE = "Helvetica-Bold"
TAMANHO_FONTE = 18

os.makedirs("certificados", exist_ok=True)

# === Ler a planilha Excel ===
df = pd.read_excel("alunos.xlsx")  # colunas: Nome, Horas, Vinculo

modelo_path = "modelo.pdf"

def sanitize_filename(name: str) -> str:
    # mantém letras, números, espaço, underline, hífen e ponto
    return re.sub(r'[^A-Za-z0-9 \._-]', '', name).strip()

for idx, row in df.iterrows():
    nome = str(row["Nome"])
    vinculo = str(row.get("Vinculo", ""))

     # --- converter horas para float e tratar nulos ---
    try:
        horas = float(row["Horas"])
    except (ValueError, TypeError):
        horas = 0.0  # considera inválido como zero

    # --- regra: não gerar certificado se horas forem zero ou nulo ---
    if horas == 0:
        print(f"Pulando {nome}, horas = {horas}")
        continue

    # --- criar overlay apenas com os textos ---
    packet = io.BytesIO()
    can = canvas.Canvas(packet, pagesize=letter)  # se o modelo não for letter, ajuste aqui
    can.setFont(FONTE, TAMANHO_FONTE)

    # --- Condição especial para nomes com muitos caracteres.

    if nome == "Abraão Assunção Silva Fonseca de Araujo":
        nome = "Abraão A. S. F. de Araújo"

    can.drawString(*POS_NOME, nome)
    can.drawString(*POS_VINCULO, vinculo)
    can.drawString(*POS_HORAS, str(int(horas)))

    can.save()
    packet.seek(0)

    # ler overlay da memória
    overlay_pdf = PdfReader(packet)
    overlay_page = overlay_pdf.pages[0]

    # --- ler o modelo FRESH para cada iteração (evita acúmulo) ---
    with open(modelo_path, "rb") as f_model:
        modelo_pdf = PdfReader(f_model)
        pagina_modelo = modelo_pdf.pages[0]

        # mesclar o overlay na página do modelo (pagina_modelo é "limpa" porque reabrimos o PDF)
        pagina_modelo.merge_page(overlay_page)

        # escrever saída
        writer = PdfWriter()
        writer.add_page(pagina_modelo)

        safe_name = sanitize_filename(nome)
        out_path = f"certificados/{idx+1:03d}_{safe_name}.pdf"
        with open(out_path, "wb") as saida:
            writer.write(saida)

print("✅ Certificados gerados em /certificados")
