# -*- coding: utf-8 -*-
"""
Jarvis Job Hunter 1.0
Assistente local de busca e acompanhamento de vagas.
Requisitos: Python 3.10+ e openpyxl (para exportar XLSX).
Uso: python jarvis_job_hunter.py
"""
import csv
import os
import sqlite3
import webbrowser
from datetime import date, datetime, timedelta
from urllib.parse import quote_plus
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

APP_DIR = os.path.join(os.path.expanduser("~"), "JarvisJobHunter")
os.makedirs(APP_DIR, exist_ok=True)
DB_PATH = os.path.join(APP_DIR, "candidaturas.db")

PROFILE = {
    "nome": "Otavio Teixeira do Carmo",
    "cidade": "João Pessoa - PB",
    "email": "otaviotxx2807@gmail.com",
    "telefone": "(34) 99707-6676",
    "salario_minimo": 1800,
    "modalidade": "CLT | Presencial ou remoto",
    "resumo": ("Experiência em suporte de TI, vendas, atendimento ao cliente, "
               "estoque, reposição e operação/produção. Ensino médio completo; "
               "conhecimentos de informática, Microsoft Office e Google Workspace."),
}
ROLES = [
    "Auxiliar administrativo", "Estoquista", "Almoxarife",
    "Auxiliar de logística", "Auxiliar de expedição",
    "Suporte de TI", "Help desk", "Atendente",
    "Operador de telemarketing", "Vendedor", "Auxiliar comercial",
    "Auxiliar de produção"
]

def db():
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    con.execute("""CREATE TABLE IF NOT EXISTS jobs (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        empresa TEXT NOT NULL, vaga TEXT NOT NULL, local TEXT,
        salario TEXT, modalidade TEXT, telefone TEXT, email TEXT,
        link TEXT, data_candidatura TEXT, status TEXT, retorno TEXT,
        observacoes TEXT, proximo_contato TEXT, criado_em TEXT
    )""")
    con.commit()
    return con

def indeed_search_url(role, remote=False):
    location = "Brasil" if remote else "João Pessoa, PB"
    query = role + (" remoto" if remote else "")
    # Pesquisa no Indeed; não automatiza login, coleta protegida ou envio de candidatura.
    return "https://br.indeed.com/jobs?q=" + quote_plus(query) + "&l=" + quote_plus(location)

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Jarvis Job Hunter 1.0")
        self.geometry("1180x760")
        self.minsize(980, 650)
        self.configure(bg="#10151d")
        self.style = ttk.Style(self)
        try: self.style.theme_use("clam")
        except tk.TclError: pass
        self.style.configure("TFrame", background="#10151d")
        self.style.configure("TLabel", background="#10151d", foreground="#e8edf4")
        self.style.configure("Title.TLabel", font=("Segoe UI", 19, "bold"), foreground="#ffffff")
        self.style.configure("Sub.TLabel", font=("Segoe UI", 9), foreground="#aab6c5")
        self.style.configure("TButton", font=("Segoe UI", 9), padding=7)
        self.style.configure("Treeview", background="#192230", foreground="#e8edf4",
                             fieldbackground="#192230", rowheight=27)
        self.style.configure("Treeview.Heading", background="#263447", foreground="#ffffff")
        self.style.map("Treeview", background=[("selected", "#315b7d")])
        self.build_ui()
        self.refresh()

    def build_ui(self):
        header = ttk.Frame(self, padding=(18, 15))
        header.pack(fill="x")
        ttk.Label(header, text="JARVIS JOB HUNTER", style="Title.TLabel").pack(anchor="w")
        ttk.Label(header, text="Central de oportunidades • João Pessoa + vagas remotas em todo o Brasil",
                  style="Sub.TLabel").pack(anchor="w", pady=(3, 0))
        self.tabs = ttk.Notebook(self)
        self.tabs.pack(fill="both", expand=True, padx=15, pady=(0, 15))
        self.search_tab = ttk.Frame(self.tabs, padding=15)
        self.jobs_tab = ttk.Frame(self.tabs, padding=12)
        self.profile_tab = ttk.Frame(self.tabs, padding=18)
        self.tabs.add(self.search_tab, text="Buscar vagas")
        self.tabs.add(self.jobs_tab, text="Minhas candidaturas")
        self.tabs.add(self.profile_tab, text="Meu perfil")
        self.build_search()
        self.build_jobs()
        self.build_profile()

    def build_search(self):
        ttk.Label(self.search_tab, text="Pesquisa de oportunidades", font=("Segoe UI", 14, "bold")).pack(anchor="w")
        ttk.Label(self.search_tab, text="Escolha uma área. O botão abre a pesquisa correspondente no Indeed.",
                  style="Sub.TLabel").pack(anchor="w", pady=(3, 12))
        row = ttk.Frame(self.search_tab); row.pack(fill="x", pady=4)
        ttk.Label(row, text="Área profissional:").pack(side="left")
        self.role = tk.StringVar(value=ROLES[0])
        ttk.Combobox(row, textvariable=self.role, values=ROLES, width=34, state="readonly").pack(side="left", padx=8)
        self.remote = tk.BooleanVar(value=False)
        ttk.Checkbutton(row, text="Somente vagas remotas (Brasil inteiro)", variable=self.remote).pack(side="left", padx=12)
        ttk.Button(row, text="Pesquisar no Indeed", command=self.search).pack(side="left", padx=8)
        ttk.Label(self.search_tab, text="Atalhos de pesquisa", font=("Segoe UI", 11, "bold")).pack(anchor="w", pady=(22, 8))
        grid = ttk.Frame(self.search_tab); grid.pack(fill="x")
        for i, role in enumerate(ROLES):
            ttk.Button(grid, text=role, command=lambda r=role: self.quick_search(r)).grid(
                row=i//3, column=i%3, sticky="ew", padx=4, pady=4)
        for c in range(3): grid.columnconfigure(c, weight=1)
        note = ("Filtros definidos: salário desejado a partir de R$ 1.800; CLT; "
                "presencial em João Pessoa/região metropolitana e remoto em todo o Brasil. "
                "Confirme salário, vínculo e requisitos no anúncio, pois os filtros do site podem variar.")
        ttk.Label(self.search_tab, text=note, wraplength=900, style="Sub.TLabel").pack(anchor="w", pady=22)
        ttk.Button(self.search_tab, text="Cadastrar uma vaga encontrada", command=self.new_job).pack(anchor="w")

    def search(self):
        webbrowser.open(indeed_search_url(self.role.get(), self.remote.get()))

    def quick_search(self, role):
        self.role.set(role); self.remote.set(False); self.search()

    def build_jobs(self):
        bar = ttk.Frame(self.jobs_tab); bar.pack(fill="x", pady=(0, 8))
        ttk.Button(bar, text="＋ Nova candidatura", command=self.new_job).pack(side="left", padx=(0, 6))
        ttk.Button(bar, text="Editar selecionada", command=self.edit_selected).pack(side="left", padx=6)
        ttk.Button(bar, text="Excluir", command=self.delete_selected).pack(side="left", padx=6)
        ttk.Button(bar, text="Abrir link da vaga", command=self.open_selected).pack(side="left", padx=6)
        ttk.Button(bar, text="Exportar Excel", command=self.export_xlsx).pack(side="right", padx=6)
        ttk.Button(bar, text="Exportar TXT", command=self.export_txt).pack(side="right", padx=6)
        cols = ("empresa","vaga","local","salario","telefone","data_candidatura","status","proximo_contato")
        self.tree = ttk.Treeview(self.jobs_tab, columns=cols, show="headings", height=18)
        labels = {"empresa":"Empresa","vaga":"Vaga","local":"Local","salario":"Salário",
                  "telefone":"Telefone","data_candidatura":"Candidatura","status":"Status",
                  "proximo_contato":"Ligar em"}
        widths = {"empresa":145,"vaga":170,"local":135,"salario":90,"telefone":125,
                  "data_candidatura":105,"status":125,"proximo_contato":100}
        for c in cols:
            self.tree.heading(c, text=labels[c]); self.tree.column(c, width=widths[c], minwidth=70)
        self.tree.pack(fill="both", expand=True)
        self.tree.bind("<Double-1>", lambda e: self.edit_selected())
        self.summary = ttk.Label(self.jobs_tab, text="", style="Sub.TLabel")
        self.summary.pack(anchor="w", pady=(8, 0))

    def build_profile(self):
        ttk.Label(self.profile_tab, text="Perfil usado para avaliar oportunidades",
                  font=("Segoe UI", 14, "bold")).pack(anchor="w", pady=(0, 12))
        for label, value in [
            ("Nome", PROFILE["nome"]), ("Localidade", PROFILE["cidade"]),
            ("E-mail", PROFILE["email"]), ("Telefone", PROFILE["telefone"]),
            ("Pretensão mínima", "R$ 1.800"), ("Modalidade", PROFILE["modalidade"]),
            ("Experiência", PROFILE["resumo"])
        ]:
            ttk.Label(self.profile_tab, text=label, font=("Segoe UI", 9, "bold")).pack(anchor="w", pady=(7,0))
            ttk.Label(self.profile_tab, text=value, wraplength=850).pack(anchor="w")
        ttk.Label(self.profile_tab,
                  text="Áreas-alvo: administrativo, estoque/almoxarifado, logística, suporte de TI, "
                       "atendimento, telemarketing, vendas/comercial e produção.",
                  wraplength=850, style="Sub.TLabel").pack(anchor="w", pady=16)

    def refresh(self):
        for item in self.tree.get_children(): self.tree.delete(item)
        con = db()
        rows = con.execute("SELECT * FROM jobs ORDER BY id DESC").fetchall()
        for r in rows:
            self.tree.insert("", "end", iid=str(r["id"]), values=tuple(r[k] or "" for k in
                ("empresa","vaga","local","salario","telefone","data_candidatura","status","proximo_contato")))
        total = len(rows)
        pend = sum(1 for r in rows if (r["status"] or "").lower() in ("candidatado","aguardando retorno","entrevista"))
        self.summary.config(text=f"{total} registro(s) • {pend} em andamento • Banco local: {DB_PATH}")
        con.close()

    def selected_id(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Jarvis", "Selecione uma candidatura primeiro.")
            return None
        return int(sel[0])

    def new_job(self): self.job_dialog()

    def edit_selected(self):
        jid = self.selected_id()
        if jid is not None: self.job_dialog(jid)

    def delete_selected(self):
        jid = self.selected_id()
        if jid is None: return
        if messagebox.askyesno("Confirmar", "Excluir esta candidatura?"):
            con=db(); con.execute("DELETE FROM jobs WHERE id=?", (jid,)); con.commit(); con.close(); self.refresh()

    def open_selected(self):
        jid=self.selected_id()
        if jid is None: return
        con=db(); r=con.execute("SELECT link FROM jobs WHERE id=?", (jid,)).fetchone(); con.close()
        if r and r["link"]: webbrowser.open(r["link"])
        else: messagebox.showinfo("Jarvis", "Esta vaga não possui link cadastrado.")

    def job_dialog(self, jid=None):
        con=db()
        row=con.execute("SELECT * FROM jobs WHERE id=?", (jid,)).fetchone() if jid else None
        con.close()
        win=tk.Toplevel(self); win.title("Editar candidatura" if jid else "Nova candidatura")
        win.configure(bg="#10151d"); win.transient(self); win.grab_set(); win.geometry("570x650")
        fields = [
            ("Empresa","empresa"),("Nome da vaga","vaga"),("Local","local"),
            ("Salário anunciado","salario"),("Telefone público da empresa","telefone"),
            ("E-mail de recrutamento","email"),("Link da vaga","link"),
            ("Data da candidatura (AAAA-MM-DD)","data_candidatura"),
            ("Próxima data para contato (AAAA-MM-DD)","proximo_contato"),
            ("Observações","observacoes")
        ]
        vars={}
        for label,key in fields:
            ttk.Label(win,text=label).pack(anchor="w",padx=16,pady=(8,2))
            v=tk.StringVar(value=(row[key] or "") if row else (date.today().isoformat() if key=="data_candidatura" else ""))
            vars[key]=v
            ttk.Entry(win,textvariable=v,width=78).pack(fill="x",padx=16)
        ttk.Label(win,text="Modalidade").pack(anchor="w",padx=16,pady=(8,2))
        modality=tk.StringVar(value=(row["modalidade"] or "Presencial") if row else "Presencial")
        ttk.Combobox(win,textvariable=modality,values=["Presencial","Híbrido","Remoto"],state="readonly").pack(fill="x",padx=16)
        ttk.Label(win,text="Status").pack(anchor="w",padx=16,pady=(8,2))
        status=tk.StringVar(value=(row["status"] or "Candidatado") if row else "Candidatado")
        ttk.Combobox(win,textvariable=status,values=["Interessado","Candidatado","Aguardando retorno","Entrevista","Aprovado","Recusado","Encerrado"],state="readonly").pack(fill="x",padx=16)
        def save():
            data={k:v.get().strip() for k,v in vars.items()}
            if not data["empresa"] or not data["vaga"]:
                messagebox.showerror("Dados necessários","Preencha empresa e vaga.",parent=win); return
            for key in ("data_candidatura","proximo_contato"):
                if data[key]:
                    try: datetime.strptime(data[key],"%Y-%m-%d")
                    except ValueError:
                        messagebox.showerror("Data inválida",f"Use AAAA-MM-DD em {key}.",parent=win); return
            con=db()
            vals=[data[k] for k in ("empresa","vaga","local","salario","modalidade","telefone","email","link","data_candidatura")]
            vals += [status.get(), "", data["observacoes"], data["proximo_contato"]]
            if jid:
                con.execute("""UPDATE jobs SET empresa=?,vaga=?,local=?,salario=?,modalidade=?,telefone=?,email=?,link=?,
                    data_candidatura=?,status=?,retorno=?,observacoes=?,proximo_contato=? WHERE id=?""", vals+[jid])
            else:
                con.execute("""INSERT INTO jobs (empresa,vaga,local,salario,modalidade,telefone,email,link,
                    data_candidatura,status,retorno,observacoes,proximo_contato,criado_em)
                    VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)""", vals+[datetime.now().isoformat(timespec="seconds")])
            con.commit(); con.close(); win.destroy(); self.refresh()
        ttk.Button(win,text="Salvar candidatura",command=save).pack(pady=16)

    def all_rows(self):
        con=db(); rows=con.execute("SELECT * FROM jobs ORDER BY id DESC").fetchall(); con.close()
        return [dict(r) for r in rows]

    def export_txt(self):
        path=filedialog.asksaveasfilename(defaultextension=".txt",filetypes=[("Arquivo TXT","*.txt")],
                                          initialfile="Jarvis_Lista_de_Candidaturas.txt")
        if not path:return
        rows=self.all_rows()
        with open(path,"w",encoding="utf-8") as f:
            f.write("JARVIS JOB HUNTER - LISTA DE CANDIDATURAS\n")
            f.write(f"Gerado em: {datetime.now():%d/%m/%Y %H:%M}\n\n")
            for r in rows:
                f.write(f"Empresa: {r['empresa']}\nVaga: {r['vaga']}\nLocal: {r['local']}\n")
                f.write(f"Salário: {r['salario']}\nTelefone: {r['telefone']}\nE-mail: {r['email']}\n")
                f.write(f"Candidatura: {r['data_candidatura']}\nStatus: {r['status']}\n")
                f.write(f"Ligar em: {r['proximo_contato']}\nLink: {r['link']}\n")
                f.write(f"Observações: {r['observacoes']}\n{'-'*55}\n")
        messagebox.showinfo("Exportação concluída",f"Arquivo salvo em:\n{path}")

    def export_xlsx(self):
        try: from openpyxl import Workbook
        except ImportError:
            messagebox.showerror("Dependência ausente","Instale openpyxl com: python -m pip install openpyxl"); return
        path=filedialog.asksaveasfilename(defaultextension=".xlsx",filetypes=[("Planilha Excel","*.xlsx")],
                                          initialfile="Jarvis_Controle_de_Vagas.xlsx")
        if not path:return
        wb=Workbook(); ws=wb.active; ws.title="Candidaturas"
        headers=["Empresa","Vaga","Local","Salário","Modalidade","Telefone","E-mail","Link",
                 "Data candidatura","Status","Retorno","Observações","Próximo contato"]
        ws.append(headers)
        for r in self.all_rows():
            ws.append([r.get(k) for k in ("empresa","vaga","local","salario","modalidade","telefone","email","link",
                                          "data_candidatura","status","retorno","observacoes","proximo_contato")])
        ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
        for col in ws.columns:
            letter=col[0].column_letter
            ws.column_dimensions[letter].width=min(max(max(len(str(c.value or "")) for c in col)+2,14),42)
        wb.save(path)
        messagebox.showinfo("Exportação concluída",f"Planilha salva em:\n{path}")

if __name__ == "__main__":
    App().mainloop()
