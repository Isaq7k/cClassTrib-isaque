# Ibs_GUI.py
# SISTEMA IBS – INTERFACE GRÁFICA (Tkinter) - Versão consolidada
# Requisitos: requests, openpyxl (tkinter já incluso no Python Windows)

import os
import json
import requests
import textwrap
import tkinter as tk
from tkinter import ttk, messagebox
from openpyxl import Workbook

# ------------------------------------------------------------
# PARTE 1 — TABELA IBS (LC 132/2023) - alíquotas por capítulo NCM
# ------------------------------------------------------------
IBS = {
    "01": 4.0, "02": 4.0, "03": 4.0, "04": 4.0, "05": 4.0,
    "06": 5.5, "07": 5.5, "08": 5.5, "09": 5.5, "10": 5.5,
    "15": 7.0, "16": 7.0, "17": 7.0, "18": 7.0, "19": 7.0,
    "20": 8.5, "21": 8.5, "22": 8.5,
    "24": 9.5,
    "25": 6.0, "26": 6.0,
    "28": 6.5, "29": 6.5, "30": 6.5, "31": 6.5, "32": 6.5,
    "33": 7.5, "34": 7.5,
    "39": 8.0, "40": 8.0,
    "50": 8.5, "51": 8.5, "52": 8.5, "53": 8.5, "54": 8.5,
    "61": 9.0, "62": 9.0, "63": 9.0,
    "64": 9.5,
    "65": 8.5,
    "84": 9.0,
    "85": 9.0,
    "87": 9.5,
    "90": 8.5,
    "94": 8.5,
    "95": 8.5,
    "96": 8.5,
    "97": 0.0
}

def aliquota_ibs(ncm):
    """Retorna alíquota IBS (%) a partir dos 2 primeiros dígitos do NCM."""
    ncm = str(ncm).zfill(8)
    cap = ncm[:2]
    return IBS.get(cap, 8.5)   # default 8.5%

# ------------------------------------------------------------
# PARTE 5 — CARREGAMENTO DOS ARQUIVOS JSON EXTERNOS
# (cesta_basica.json, monofasicos.json, imunes.json, suspensao.json)
# ------------------------------------------------------------
def carregar_json(nome_arquivo):
    caminho = os.path.join("dados", nome_arquivo)
    try:
        with open(caminho, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception as e:
        print(f"[Aviso] Não foi possível carregar {nome_arquivo}: {e}")
        return {}

# Carrega os arquivos
cesta = carregar_json("cesta_basica.json").get("cesta_basica", [])
monofasicos = carregar_json("monofasicos.json") or {}
imunes = carregar_json("imunes.json").get("imunes", [])
suspensao = carregar_json("suspensao.json").get("suspensao", [])

# ------------------------------------------------------------
# Funções auxiliares para checar presença de NCMs nas listas
# ------------------------------------------------------------
def ncm_in(ncm, lista):
    """Verifica se ncm está na lista (lista de strings)."""
    if not ncm:
        return False
    return str(ncm).zfill(8) in [str(x).zfill(8) for x in lista]

def ncm_in_categoria(ncm, categoria):
    """Verifica se o NCM está em uma categoria do JSON monofasicos."""
    if not monofasicos:
        return False
    if categoria not in monofasicos:
        return False
    return str(ncm).zfill(8) in [str(x).zfill(8) for x in monofasicos.get(categoria, [])]

# ------------------------------------------------------------
# PARTE 5 — FUNÇÃO DE CLASSIFICAÇÃO TRIBUTÁRIA (CST IBS/CBS)
# ------------------------------------------------------------
def cst_reforma(ncm, aliquota):
    """
    Define CST oficial IBS/CBS (000..090) usando regras hierárquicas:
    1) Imunidade -> 040
    2) Cesta básica -> 060
    3) Monofásicos -> 010
    4) Suspensão -> 070
    5) Alíquota zero -> 060
    6) Padrão -> 000
    """
    ncm = str(ncm).zfill(8)

    # 1 — Imunidade
    if ncm_in(ncm, imunes):
        return "040"

    # 2 — Cesta básica
    if ncm_in(ncm, cesta):
        return "060"

    # 3 — Monofásicos (qualquer categoria)
    if any(ncm_in_categoria(ncm, cat) for cat in ("combustiveis", "bebidas", "cigarros", "farmaceuticos")):
        return "010"

    # 4 — Suspensão / diferimento
    if ncm_in(ncm, suspensao):
        return "070"

    # 5 — Alíquota zero (cap 97 etc)
    if aliquota == 0:
        return "060"

    # 6 — padrão
    return "000"

def classificar_ncm(ncm, descricao):
    """
    Retorna dicionário com ncm, descricao, aliquota e cst.
    Use sempre ncm como string (8 dígitos).
    """
    ncm_str = str(ncm).zfill(8)
    aliq = aliquota_ibs(ncm_str)
    cst = cst_reforma(ncm_str, aliq)
    return {
        "ncm": ncm_str,
        "descricao": descricao,
        "aliquota": aliq,
        "cst": cst
    }

# ------------------------------------------------------------
# FUNÇÕES DE BUSCA VIA BRASILAPI (utilizadas pelo GUI)
# ------------------------------------------------------------
def busca_ncm_por_nome(nome):
    """Consulta BrasilAPI para buscar NCMs a partir do nome do produto."""
    try:
        url = "https://brasilapi.com.br/api/ncm/v1"
        r = requests.get(url, params={"search": nome}, timeout=10)
        if r.status_code != 200:
            return []
        return r.json()
    except Exception:
        return []

def busca_ncm_por_codigo(ncm):
    """Consulta BrasilAPI para obter a descrição de um NCM específico."""
    try:
        url = f"https://brasilapi.com.br/api/ncm/v1/{str(ncm).zfill(8)}"
        r = requests.get(url, timeout=10)
        if r.status_code == 200:
            return r.json()
        return None
    except Exception:
        return None

# ------------------------------------------------------------
# PARTE 6 — INTERFACE TKINTER
# ------------------------------------------------------------
class IBSApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Sistema IBS – Reforma Tributária 2026")
        self.root.geometry("1000x650")
        # self.root.resizable(False, False)  # se preferir travar o redimensionamento

        # Frame topo (entradas)
        frame_top = tk.Frame(root)
        frame_top.pack(pady=10, padx=10, anchor="w")

        tk.Label(frame_top, text="Buscar por nome do produto:").grid(row=0, column=0, sticky="w")
        self.entrada_nome = tk.Entry(frame_top, width=55)
        self.entrada_nome.grid(row=0, column=1, padx=8)
        tk.Button(frame_top, text="Buscar", command=self.buscar_nome).grid(row=0, column=2, padx=6)

        tk.Label(frame_top, text="Inserir NCM manual (8 dígitos):").grid(row=1, column=0, sticky="w", pady=6)
        self.entrada_ncm = tk.Entry(frame_top, width=20)
        self.entrada_ncm.grid(row=1, column=1, sticky="w")
        tk.Button(frame_top, text="Adicionar NCM", command=self.buscar_ncm_manual).grid(row=1, column=2, padx=6)

        # Frame tabela
        frame_table = tk.Frame(root)
        frame_table.pack(fill="both", expand=True, padx=10, pady=5)

        colunas = ("NCM", "Descrição", "IBS (%)", "CST IBS/CBS")
        self.tabela = ttk.Treeview(frame_table, columns=colunas, show="headings", height=20)
        for col in colunas:
            self.tabela.heading(col, text=col)
            # Larguras dinâmicas
            if col == "Descrição":
                self.tabela.column(col, width=420, anchor="w")
            else:
                self.tabela.column(col, width=140, anchor="center")

        vsb = ttk.Scrollbar(frame_table, orient="vertical", command=self.tabela.yview)
        self.tabela.configure(yscrollcommand=vsb.set)
        self.tabela.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        # Frame inferior (botões)
        frame_bot = tk.Frame(root)
        frame_bot.pack(pady=8)

        tk.Button(frame_bot, text="Exportar Excel", command=self.exportar_excel,
                  bg="#4CAF50", fg="white", width=18).pack(side="left", padx=6)
        tk.Button(frame_bot, text="Limpar Tabela", command=self.limpar_tabela, width=18).pack(side="left", padx=6)
        tk.Button(frame_bot, text="Ajuda/Testes", command=self.ajuda, width=12).pack(side="left", padx=6)

    # ----------------------------------------------------------
    # BUSCA POR NOME (via BrasilAPI)
    # ----------------------------------------------------------
    def buscar_nome(self):
        nome = self.entrada_nome.get().strip()
        if not nome:
            messagebox.showwarning("Aviso", "Digite um nome de produto.")
            return

        resultados = busca_ncm_por_nome(nome)
        if not resultados:
            messagebox.showinfo("Sem resultados", "Nenhum NCM encontrado para esta descrição.")
            return

        # Inserir todos os candidatos retornados
        for item in resultados:
            codigo = item.get("codigo", "").zfill(8)
            descricao = item.get("descricao", "")
            self.adicionar_linha(codigo, descricao)

    # ----------------------------------------------------------
    # BUSCA POR NCM MANUAL
    # ----------------------------------------------------------
    def buscar_ncm_manual(self):
        ncm = self.entrada_ncm.get().strip()
        if not ncm or len(ncm) != 8 or not ncm.isdigit():
            messagebox.showwarning("Aviso", "Digite um NCM válido (8 dígitos).")
            return

        dados = busca_ncm_por_codigo(ncm)
        descricao = dados.get("descricao") if dados else "Descrição não encontrada"
        self.adicionar_linha(ncm.zfill(8), descricao)

    # ----------------------------------------------------------
    # ADICIONA LINHA NA TABELA
    # ----------------------------------------------------------
    def adicionar_linha(self, ncm, descricao):
        info = classificar_ncm(ncm, descricao)
        self.tabela.insert("", "end", values=(
            info["ncm"],
            textwrap.shorten(info["descricao"], width=80),
            f"{info['aliquota']:.1f}",
            info["cst"]
        ))

    # ----------------------------------------------------------
    # EXPORTAR PARA EXCEL
    # ----------------------------------------------------------
    def exportar_excel(self):
        linhas = self.tabela.get_children()
        if not linhas:
            messagebox.showwarning("Aviso", "A tabela está vazia.")
            return
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "IBS"

            ws.append(["NCM", "Descrição", "IBS (%)", "CST IBS/CBS"])
            for item in linhas:
                valores = self.tabela.item(item)["values"]
                ws.append(valores)

            caminho = os.path.join(os.getcwd(), "resultado_ibs.xlsx")
            wb.save(caminho)
            messagebox.showinfo("Sucesso", f"Arquivo salvo: {caminho}")
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao gerar Excel: {e}")

    # ----------------------------------------------------------
    # LIMPAR TABELA
    # ----------------------------------------------------------
    def limpar_tabela(self):
        for item in self.tabela.get_children():
            self.tabela.delete(item)

    # ----------------------------------------------------------
    # AJUDA / TESTE RÁPIDO
    # ----------------------------------------------------------
    def ajuda(self):
        txt = (
            "Testes sugeridos:\n\n"
            "1) NCM 97030000 -> IBS 0% / CST 040 (imune)\n"
            "2) NCM 10063021 -> cesta básica -> CST 060\n"
            "3) NCM 27101932 -> monofásico (combustível) -> CST 010\n"
            "4) Pesquisar por 'cerveja' -> retornará NCMs de bebidas e CST 010\n\n"
            "Certifique-se de ter os JSONs em ./dados/"
        )
        messagebox.showinfo("Ajuda / Testes", txt)

# ------------------------------------------------------------
# EXECUÇÃO
# ------------------------------------------------------------
if __name__ == "__main__":
    # Verifica existência da pasta dados (apenas aviso)
    if not os.path.isdir("dados"):
        messagebox.showwarning("Aviso", "Pasta 'dados' não encontrada. Crie a pasta 'dados' com os arquivos JSON necessários.")
    root = tk.Tk()
    app = IBSApp(root)
    root.mainloop()
