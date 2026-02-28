import os
import subprocess
import zipfile
import rarfile
from PIL import Image
import pandas as pd
from fpdf import FPDF
from docx import Document
from PyPDF2 import PdfReader
import tkinter as tk
from tkinter import filedialog, messagebox
from pdf2image import convert_from_path
import pdfplumber
from tkinter import font

FFMPEG = r"C:\ffmpeg-8.0.1-essentials_build\bin\ffmpeg.exe"
POPPLER_PATH = r"C:\poppler\Library\bin"  # ajuste se necessário

arquivo = ""

#funcoes

def anexar_arquivo():
    global arquivo
    arquivo = filedialog.askopenfilename()
    if arquivo:
        lbl_arquivo.config(text=os.path.basename(arquivo))

def ffmpeg_convert(entrada, saida):
    subprocess.run(
        [FFMPEG, "-y", "-i", entrada, saida],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL
    )

def converter():

    if not arquivo:
        messagebox.showerror("Erro", "Nenhum arquivo selecionado")
        return

    formato = entrada_formato.get().lower().strip()
    nome, ext = os.path.splitext(arquivo)
    ext = ext.lower()
    saida = f"{nome}.{formato}"

    try:

        #imagens
        if ext in ['.jpg', '.jpeg', '.png', '.webp'] and formato in ['jpg', 'jpeg', 'png', 'webp']:
            Image.open(arquivo).save(saida)

        elif ext in ['.jpg', '.jpeg', '.png', '.webp'] and formato == 'pdf':
            Image.open(arquivo).convert("RGB").save(saida)

        #audio
        elif ext in ['.mp3', '.wav'] and formato in ['mp3', 'wav']:
            ffmpeg_convert(arquivo, saida)

        #video
        elif ext in ['.mp4', '.mkv', '.avi'] and formato in ['mp4', 'mkv', 'avi', 'mp3']:
            ffmpeg_convert(arquivo, saida)

        # txt para pdf
        elif ext == '.txt' and formato == 'pdf':
            pdf = FPDF()
            pdf.add_page()
            pdf.set_font("Arial", size=12)

            with open(arquivo, encoding="utf-8") as f:
                for linha in f:
                    pdf.multi_cell(0, 8, linha)

            pdf.output(saida)

        # pdf para txt
        elif ext == '.pdf' and formato == 'txt':
            reader = PdfReader(arquivo)
            texto = ""

            for pagina in reader.pages:
                conteudo = pagina.extract_text()
                if conteudo:
                    texto += conteudo + "\n"

            with open(saida, "w", encoding="utf-8") as f:
                f.write(texto)

        # pdf para docx
        elif ext == '.pdf' and formato == 'docx':
            reader = PdfReader(arquivo)
            doc = Document()

            for pagina in reader.pages:
                conteudo = pagina.extract_text()
                if conteudo:
                    doc.add_paragraph(conteudo)

            doc.save(saida)

        # pdf para csv
        elif ext == '.pdf' and formato == 'csv':
            with pdfplumber.open(arquivo) as pdf:
                pagina = pdf.pages[0]
                tabela = pagina.extract_table()

                if tabela:
                    df = pd.DataFrame(tabela[1:], columns=tabela[0])
                    df.to_csv(saida, index=False)
                else:
                    messagebox.showerror("Erro", "Nenhuma tabela encontrada")
                    return

        # pdf para imagem
        elif ext == '.pdf' and formato in ['png', 'jpg', 'jpeg']:
            paginas = convert_from_path(arquivo, poppler_path=POPPLER_PATH)

            for i, pagina in enumerate(paginas):
                pagina.save(f"{nome}_pagina_{i+1}.{formato}", formato.upper())

        # csv e xlsx
        elif ext == '.csv' and formato == 'xlsx':
            pd.read_csv(arquivo).to_excel(saida, index=False)

        elif ext == '.xlsx' and formato == 'csv':
            pd.read_excel(arquivo).to_csv(saida, index=False)

        # docx para pdf
        elif ext == '.docx' and formato == 'pdf':
            doc = Document(arquivo)
            pdf = FPDF()
            pdf.add_page()
            pdf.set_font("Arial", size=12)

            for p in doc.paragraphs:
                pdf.multi_cell(0, 8, p.text)

            pdf.output(saida)

        #zip para zip
        elif ext == '.zip' and formato == 'zip':
            temp_dir = nome + "_temp"

            with zipfile.ZipFile(arquivo, 'r') as z:
                z.extractall(temp_dir)

            with zipfile.ZipFile(saida, 'w') as z:
                for root, _, files in os.walk(temp_dir):
                    for f in files:
                        z.write(os.path.join(root, f))

        # rar para zip
        elif ext == '.rar' and formato == 'zip':
            temp_dir = nome + "_temp"

            with rarfile.RarFile(arquivo) as r:
                r.extractall(temp_dir)

            with zipfile.ZipFile(saida, 'w') as z:
                for root, _, files in os.walk(temp_dir):
                    for f in files:
                        z.write(os.path.join(root, f))
        # docx para txt
        elif ext == '.docx' and formato == 'txt':
            doc = Document(arquivo)
            texto = ""

            for p in doc.paragraphs:
                if p.text.strip():
                    texto += p.text + "\n"

            with open(saida, "w", encoding="utf-8") as f:
                f.write(texto)
        else:
            messagebox.showerror("Erro", "Conversão não suportada")
            return

        messagebox.showinfo("Sucesso", f"Convertido com sucesso!")

    except Exception as e:
        messagebox.showerror("Erro", str(e))


# interface

janela = tk.Tk()
janela.title("Conversor Universal")
janela.geometry("1000x1000")

tk.Button(janela, text="📎 Anexar arquivo", command=anexar_arquivo).pack(pady=8)

lbl_arquivo = tk.Label(janela, text="Nenhum arquivo selecionado")
lbl_arquivo.pack()

tk.Label(janela, text="Converter para (ex: pdf, mp3, zip):").pack(pady=6)
entrada_formato = tk.Entry(janela)
entrada_formato.pack()

tk.Button(janela, text="🔁 Converter", command=converter).pack(pady=15)

# fonte personalizada
fonte_info = font.Font(family="Segoe UI", size=9)

texto_tipos = """
Tipos de conversões suportadas:

Imagens:
- jpg, jpeg, png, webp ↔ entre si
- imagem → pdf

Áudio:
- mp3 ↔ wav

Vídeo:
- mp4, mkv, avi ↔ entre si
- vídeo → mp3

PDF:
- pdf → txt
- pdf → docx
- pdf → csv (tabela)
- pdf → imagem

Documentos:
- txt → pdf
- docx → pdf
- docx → txt

Planilhas:
- csv ↔ xlsx

Compactados:
- rar → zip
- zip → zip
"""

lbl_info = tk.Label(
    janela,
    text=texto_tipos,
    justify="left",
    font=fonte_info
)

lbl_info.pack(pady=5)


janela.mainloop()