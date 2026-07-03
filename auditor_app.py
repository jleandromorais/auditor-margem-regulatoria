"""
╔══════════════════════════════════════════════════════════════════╗
║  AUDITOR DE PLANILHAS — Margem Regulatória (interface gráfica)    ║
║                                                                    ║
║  Janela simples para auditar planilhas .xlsx sem usar o terminal: ║
║    1. Clique em "Selecionar planilha(s)"                          ║
║    2. Clique em "▶ Auditar"                                       ║
║    3. O resultado aparece na tela e numa CÓPIA do Excel           ║
║       (NomeDaPlanilha_auditada.xlsx), com a aba AUDITORIA.        ║
╚══════════════════════════════════════════════════════════════════╝

Para gerar o executável (.exe), use o arquivo build_exe.bat.
"""

import os
import sys
import threading
import traceback

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

# Reaproveita TODA a lógica de auditoria já validada do program.py
import program


# ── Cores da interface ──
COR_OK = "#1B7E3B"      # verde
COR_ERRO = "#C0392B"    # vermelho
COR_NEUTRO = "#555555"  # cinza
COR_FUNDO = "#F4F6F8"


def _resource_path(rel):
    """Resolve caminho de recurso (funciona no .exe gerado pelo PyInstaller)."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, rel)


class AuditorApp:
    def __init__(self, root):
        self.root = root
        self.arquivos = []  # lista de caminhos selecionados

        root.title("Auditor de Planilhas — Margem Regulatória")
        root.geometry("860x620")
        root.minsize(720, 520)
        root.configure(bg=COR_FUNDO)

        self._montar_topo()
        self._montar_lista()
        self._montar_opcoes()
        self._montar_botoes()
        self._montar_saida()

        # Desativa as cores ANSI do program.py (não fazem sentido na janela)
        program.Cor.desativar()

    # ──────────────────────────────────────────────
    # Layout
    # ──────────────────────────────────────────────
    def _montar_topo(self):
        topo = tk.Frame(self.root, bg="#44546A")
        topo.pack(fill="x")
        tk.Label(
            topo, text="  Auditor de Planilhas — Aba MARGEM",
            bg="#44546A", fg="white",
            font=("Segoe UI", 15, "bold"), anchor="w",
        ).pack(fill="x", pady=12, padx=8)

    def _montar_lista(self):
        frame = tk.LabelFrame(
            self.root, text=" Planilhas selecionadas ",
            bg=COR_FUNDO, font=("Segoe UI", 10, "bold"), padx=8, pady=6,
        )
        frame.pack(fill="x", padx=12, pady=(12, 6))

        self.lista = tk.Listbox(frame, height=5, font=("Consolas", 9))
        self.lista.pack(side="left", fill="both", expand=True)
        sb = ttk.Scrollbar(frame, command=self.lista.yview)
        sb.pack(side="right", fill="y")
        self.lista.config(yscrollcommand=sb.set)

    def _montar_opcoes(self):
        frame = tk.Frame(self.root, bg=COR_FUNDO)
        frame.pack(fill="x", padx=12, pady=2)

        self.var_excel = tk.BooleanVar(value=True)
        self.var_csv = tk.BooleanVar(value=False)

        tk.Checkbutton(
            frame, text="Gravar aba AUDITORIA numa cópia do Excel (.xlsx)",
            variable=self.var_excel, bg=COR_FUNDO, font=("Segoe UI", 9),
        ).pack(anchor="w")
        tk.Checkbutton(
            frame, text="Também gerar relatório CSV",
            variable=self.var_csv, bg=COR_FUNDO, font=("Segoe UI", 9),
        ).pack(anchor="w")

    def _montar_botoes(self):
        frame = tk.Frame(self.root, bg=COR_FUNDO)
        frame.pack(fill="x", padx=12, pady=8)

        self.btn_sel = tk.Button(
            frame, text="📂  Selecionar planilha(s)…",
            command=self.selecionar, font=("Segoe UI", 10),
            bg="#5B6B7F", fg="white", relief="flat", padx=12, pady=6,
            activebackground="#48566B", activeforeground="white", cursor="hand2",
        )
        self.btn_sel.pack(side="left")

        self.btn_aud = tk.Button(
            frame, text="▶  Auditar",
            command=self.auditar, font=("Segoe UI", 11, "bold"),
            bg=COR_OK, fg="white", relief="flat", padx=20, pady=6,
            activebackground="#15642F", activeforeground="white", cursor="hand2",
            state="disabled",
        )
        self.btn_aud.pack(side="left", padx=8)

        tk.Button(
            frame, text="🗑  Limpar",
            command=self.limpar, font=("Segoe UI", 10),
            bg="#8A8F98", fg="white", relief="flat", padx=12, pady=6,
            activebackground="#73787F", activeforeground="white", cursor="hand2",
        ).pack(side="left")

    def _montar_saida(self):
        frame = tk.LabelFrame(
            self.root, text=" Resultado ",
            bg=COR_FUNDO, font=("Segoe UI", 10, "bold"), padx=8, pady=6,
        )
        frame.pack(fill="both", expand=True, padx=12, pady=(6, 12))

        self.saida = scrolledtext.ScrolledText(
            frame, font=("Consolas", 10), wrap="word", state="disabled",
            bg="white", relief="flat",
        )
        self.saida.pack(fill="both", expand=True)

        # Tags de cor para o texto
        self.saida.tag_config("ok", foreground=COR_OK, font=("Consolas", 10, "bold"))
        self.saida.tag_config("erro", foreground=COR_ERRO, font=("Consolas", 10, "bold"))
        self.saida.tag_config("titulo", foreground="#2C3E50", font=("Consolas", 11, "bold"))
        self.saida.tag_config("neutro", foreground=COR_NEUTRO)

    # ──────────────────────────────────────────────
    # Ações
    # ──────────────────────────────────────────────
    def selecionar(self):
        caminhos = filedialog.askopenfilenames(
            title="Selecione uma ou mais planilhas",
            filetypes=[("Planilhas Excel", "*.xlsx"), ("Todos os arquivos", "*.*")],
        )
        if not caminhos:
            return
        self.arquivos = list(caminhos)
        self.lista.delete(0, tk.END)
        for c in self.arquivos:
            self.lista.insert(tk.END, os.path.basename(c))
        self.btn_aud.config(state="normal")

    def limpar(self):
        self.arquivos = []
        self.lista.delete(0, tk.END)
        self.btn_aud.config(state="disabled")
        self._limpar_saida()

    def auditar(self):
        if not self.arquivos:
            messagebox.showwarning("Atenção", "Selecione pelo menos uma planilha primeiro.")
            return
        # Desativa botões e roda em thread separada (não trava a janela)
        self.btn_aud.config(state="disabled", text="⏳  Auditando…")
        self.btn_sel.config(state="disabled")
        self._limpar_saida()
        threading.Thread(target=self._rodar, daemon=True).start()

    def _rodar(self):
        gerar_excel = self.var_excel.get()
        gerar_csv = self.var_csv.get()
        total_ok = 0

        for caminho in self.arquivos:
            nome = os.path.basename(caminho)
            self._escrever(f"\n{'═' * 60}\n", "titulo")
            self._escrever(f"  {nome}\n", "titulo")
            self._escrever(f"{'═' * 60}\n", "titulo")
            try:
                dados, checks = program.carregar_planilha(caminho)
                resultados, detalhe = program.executar_checks(dados, checks)

                # Resumo dos checks globais
                n_ok = sum(1 for r in resultados if r["ok"])
                for r in resultados:
                    tag = "ok" if r["ok"] else "erro"
                    marca = "✓" if r["ok"] else "✗"
                    self._escrever(f"  {marca} ", tag)
                    self._escrever(f"{r['check']}\n", None)
                    self._escrever(f"      {r['valor']}\n", "neutro")

                    if r["linhas_erro"]:
                        for linha, val in r["linhas_erro"][:5]:
                            self._escrever(f"        → Linha {linha}: diferença = {val:,.4f}\n", "erro")
                        if len(r["linhas_erro"]) > 5:
                            self._escrever(f"        … e mais {len(r['linhas_erro']) - 5} linha(s)\n", "erro")

                todas_ok = n_ok == len(resultados)
                if todas_ok:
                    total_ok += 1
                    self._escrever(f"\n  RESULTADO: {n_ok}/{len(resultados)} checks OK — planilha consistente\n", "ok")
                else:
                    self._escrever(f"\n  RESULTADO: {n_ok}/{len(resultados)} checks OK — {len(resultados) - n_ok} com problema\n", "erro")

                # Exportações
                if gerar_excel:
                    saida = program.exportar_excel(caminho, resultados, detalhe)
                    self._escrever(f"  → Excel gerado: {os.path.basename(saida)}\n", "neutro")
                if gerar_csv:
                    nome_csv = os.path.splitext(caminho)[0] + "_auditoria.csv"
                    program.exportar_csv(resultados, detalhe, nome_csv)
                    self._escrever(f"  → CSV gerado: {os.path.basename(nome_csv)}\n", "neutro")

            except Exception as e:
                self._escrever(f"  ✗ ERRO ao processar: {e}\n", "erro")
                self._escrever(traceback.format_exc() + "\n", "neutro")

        # Resumo geral
        self._escrever(f"\n{'═' * 60}\n", "titulo")
        tag = "ok" if total_ok == len(self.arquivos) else "erro"
        self._escrever(f"  CONCLUÍDO: {total_ok}/{len(self.arquivos)} planilha(s) consistente(s)\n", tag)

        self.root.after(0, self._restaurar_botoes)

    def _restaurar_botoes(self):
        self.btn_aud.config(state="normal", text="▶  Auditar")
        self.btn_sel.config(state="normal")

    # ──────────────────────────────────────────────
    # Helpers de saída (thread-safe via root.after)
    # ──────────────────────────────────────────────
    def _escrever(self, texto, tag):
        def _do():
            self.saida.config(state="normal")
            if tag:
                self.saida.insert(tk.END, texto, tag)
            else:
                self.saida.insert(tk.END, texto)
            self.saida.see(tk.END)
            self.saida.config(state="disabled")
        self.root.after(0, _do)

    def _limpar_saida(self):
        self.saida.config(state="normal")
        self.saida.delete("1.0", tk.END)
        self.saida.config(state="disabled")


def main():
    root = tk.Tk()
    AuditorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
