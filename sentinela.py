import re
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox

import pymupdf
from openpyxl import Workbook

PERIODO = re.compile(r"\bPeríodo[^\n]*(?:\n[ \t]*)?", re.IGNORECASE)
ANO = re.compile(r"\b(?:19|20)\d{2}\b")
DATA = re.compile(r"(?<!\d)(\d{2})/(\d{2})(?:/\d{4})?(?!\d)")
HORAS = re.compile(r"Horas Trabalhadas:\s*(\d{2}):([0-5]\d)")


def processar(pdf, destino):
    destino.mkdir(parents=True, exist_ok=True)
    paginas_por_ano = {}
    with pymupdf.open(pdf) as documento:
        for pagina in documento:
            texto = pagina.get_text()
            periodo = PERIODO.search(texto)
            if periodo:
                linha = periodo.group().strip()
                ano = ANO.search(linha)
                if not ano and "\n" in periodo.group():
                    ano = ANO.search(texto[periodo.end():].split("\n", 1)[0])
                if ano:
                    paginas_por_ano.setdefault(ano.group(), []).append(pagina.number)

        if not paginas_por_ano:
            raise ValueError("Nenhuma página com ano no campo Período foi reconhecida.")

        consolidado = Workbook()
        resumo = consolidado.active
        resumo.title = "Consolidado"
        resumo.append(["Dia"])
        total = 0
        for indice, (ano, paginas) in enumerate(sorted(paginas_por_ano.items())):
            registros = {}
            with pymupdf.open() as separado:
                for numero in paginas:
                    separado.insert_pdf(documento, from_page=numero, to_page=numero)
                    blocos = DATA.split(documento[numero].get_text())
                    for posicao in range(1, len(blocos), 3):
                        dia, mes = map(int, blocos[posicao:posicao + 2])
                        horas = HORAS.search(blocos[posicao + 2])
                        if not horas or not (1 <= dia <= 31 and 1 <= mes <= 12):
                            continue
                        h, m = map(int, horas.groups())
                        if h * 60 + m > 480:
                            registros.setdefault((dia, mes), f"{h:02d}:{m:02d}")
                separado.save(destino / f"folhaponto_{ano}.pdf")

            anual = Workbook()
            planilha = anual.active
            planilha.title = ano
            planilha.append(["Dia", *range(1, 13)])
            for mes in range(1, 13):
                resumo.cell(1, 1 + indice * 12 + mes, f"{mes:02d}/{ano}")
            for dia in range(1, 32):
                planilha.append([dia, *(registros.get((dia, mes)) for mes in range(1, 13))])
                resumo.cell(dia + 1, 1, dia)
            for (dia, mes), duracao in registros.items():
                resumo.cell(dia + 1, 1 + indice * 12 + mes, duracao)
            anual.save(destino / f"folhaponto_{ano}.xlsx")
            total += len(registros)

        consolidado.save(destino / "Jornadas_Acima_de_8h_Consolidado.xlsx")
        paginas_ignoradas = len(documento) - sum(map(len, paginas_por_ano.values()))
    return total, paginas_ignoradas


def main():
    janela = tk.Tk()
    janela.title("Sentinela — Folhas de ponto")
    entrada = tk.StringVar()

    def selecionar():
        arquivo = filedialog.askopenfilename(filetypes=[("Arquivos PDF", "*.pdf")])
        if arquivo:
            entrada.set(arquivo)

    def executar():
        if not entrada.get().strip():
            messagebox.showerror("Sentinela", "Selecione uma folha de ponto em PDF.")
            return
        pasta = filedialog.askdirectory(title="Escolha a pasta de saída")
        if not pasta:
            return
        destino = Path(pasta) / f"sentinela_{Path(entrada.get()).stem}"
        try:
            total, ignoradas = processar(Path(entrada.get()), destino)
        except (OSError, RuntimeError, ValueError) as erro:
            messagebox.showerror("Sentinela", str(erro))
            return
        messagebox.showinfo(
            "Sentinela",
            f"Jornadas acima de oito horas: {total}\n"
            f"Páginas sem período reconhecido: {ignoradas}\n\n"
            f"Arquivos salvos em {destino}",
        )

    tk.Label(janela, text="Folha de ponto em PDF").grid(row=0, column=0, padx=10, pady=10)
    tk.Entry(janela, textvariable=entrada, width=45).grid(row=0, column=1)
    tk.Button(janela, text="Procurar", command=selecionar).grid(row=0, column=2, padx=10)
    tk.Button(janela, text="Executar", command=executar).grid(row=1, column=1, pady=12)
    janela.mainloop()


if __name__ == "__main__":
    main()
