# -*- coding: utf-8 -*-
"""
batimento_gui.py
================
Interface desktop (Tkinter) do Batimento de Remessas.
A lógica de negócio fica em batimento_core.py.

Configuração opcional por variáveis de ambiente ou arquivo .env
(veja .env.example).
"""

import os
import sys
import subprocess
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from datetime import datetime

from PIL import Image, ImageTk

import batimento_core as core

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass


# ============================================================
# CAMINHOS / CONFIGURAÇÕES
# ============================================================

def pasta_base() -> str:
    """Pasta do executável (PyInstaller) ou do script .py."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def caminho_recurso(*partes) -> str:
    """Resolve arquivos empacotados (funciona no .py e no .exe do PyInstaller)."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, *partes)


PASTA_PADRAO = os.getenv(
    "BATIMENTO_PASTA_REMESSAS", os.path.join(pasta_base(), "exemplos", "remessas")
)
PASTA_SAIDA_PADRAO = os.getenv("BATIMENTO_PASTA_SAIDA", pasta_base())
LOGO_ESQUERDA = os.getenv("BATIMENTO_LOGO_ESQUERDA", caminho_recurso("assets", "logo_esquerda.png"))
LOGO_DIREITA = os.getenv("BATIMENTO_LOGO_DIREITA", caminho_recurso("assets", "logo_direita.png"))

# ============================================================
# CORES
# ============================================================

COR_FUNDO = "#F5F7FA"
COR_HEADER = "#FFFFFF"
COR_PRIMARIA = "#1F4E79"   # azul (mesmo tom do cabeçalho das tabelas no Excel)
COR_SUCESSO = "#2E7D32"
COR_PERIGO = "#B3261E"
COR_TEXTO = "#22303A"


class BatimentoApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Batimento de Remessas")
        self.configure(bg=COR_FUNDO)
        self.geometry("800x660")
        self.minsize(760, 620)

        self.stop_event = threading.Event()
        self.worker_thread = None

        self._montar_header()
        self._montar_formulario()
        self._montar_log()
        self._montar_rodape()

    # --------------------------------------------------------
    # HEADER (logos opcionais em assets/)
    # --------------------------------------------------------
    def _montar_header(self):
        header = tk.Frame(self, bg=COR_HEADER, height=118)
        header.pack(fill="x", side="top")
        header.pack_propagate(False)

        # Faixa de cor no topo (identidade visual)
        faixa = tk.Frame(self, bg=COR_PRIMARIA, height=4)
        faixa.pack(fill="x", side="top")
        self.tk.call("raise", faixa)  # garante que fique acima visualmente

        # Logo à esquerda (opcional)
        self.img_esquerda = self._carregar_logo(LOGO_ESQUERDA, altura=100)
        if self.img_esquerda:
            tk.Label(header, image=self.img_esquerda, bg=COR_HEADER).pack(
                side="left", padx=20, pady=4
            )

        # Logo à direita (opcional) — empacotada antes do título para ficar no canto
        self.img_direita = self._carregar_logo(LOGO_DIREITA, altura=78)
        if self.img_direita:
            tk.Label(header, image=self.img_direita, bg=COR_HEADER).pack(
                side="right", padx=20, pady=4
            )

        # Título central
        titulo_frame = tk.Frame(header, bg=COR_HEADER)
        titulo_frame.pack(side="left", expand=True, fill="both")
        tk.Label(
            titulo_frame, text="Batimento de Remessas", bg=COR_HEADER,
            fg=COR_TEXTO, font=("Segoe UI", 15, "bold")
        ).pack(anchor="center", pady=(18, 0))
        tk.Label(
            titulo_frame, text="Comparação diária de CPF/CNPJ ou Contrato",
            bg=COR_HEADER, fg="#5B6B75", font=("Segoe UI", 9)
        ).pack(anchor="center")

        tk.Frame(self, bg="#D9E0E5", height=1).pack(fill="x")

    def _carregar_logo(self, caminho: str, altura: int):
        if not caminho or not os.path.isfile(caminho):
            return None
        try:
            img = Image.open(caminho)
            largura = int(img.width * (altura / img.height))
            img = img.resize((largura, altura), Image.LANCZOS)
            return ImageTk.PhotoImage(img)
        except Exception as e:
            print(f"[AVISO] Falha ao carregar logo '{caminho}': {e}")
            return None

    # --------------------------------------------------------
    # FORMULÁRIO
    # --------------------------------------------------------
    def _montar_formulario(self):
        form = tk.Frame(self, bg=COR_FUNDO, padx=20, pady=16)
        form.pack(fill="x")

        # Tipo de batimento
        tk.Label(form, text="Tipo de batimento:", bg=COR_FUNDO, fg=COR_TEXTO,
                 font=("Segoe UI", 10, "bold")).grid(row=0, column=0, sticky="w", pady=(0, 6))

        self.tipo_var = tk.StringVar(value="cpf")
        radios = tk.Frame(form, bg=COR_FUNDO)
        radios.grid(row=0, column=1, columnspan=3, sticky="w")
        tk.Radiobutton(radios, text="Por CPF/CNPJ", variable=self.tipo_var, value="cpf",
                       bg=COR_FUNDO, font=("Segoe UI", 10)).pack(side="left", padx=(0, 20))
        tk.Radiobutton(radios, text="Por Contrato", variable=self.tipo_var, value="contrato",
                       bg=COR_FUNDO, font=("Segoe UI", 10)).pack(side="left")

        # Pasta de origem
        tk.Label(form, text="Pasta das remessas:", bg=COR_FUNDO, fg=COR_TEXTO,
                 font=("Segoe UI", 10, "bold")).grid(row=1, column=0, sticky="w", pady=(14, 4))
        self.pasta_var = tk.StringVar(value=PASTA_PADRAO)
        tk.Entry(form, textvariable=self.pasta_var, width=58, font=("Segoe UI", 9)).grid(
            row=1, column=1, columnspan=2, sticky="we", pady=(14, 4)
        )
        tk.Button(form, text="Procurar...", command=self._escolher_pasta,
                  font=("Segoe UI", 9)).grid(row=1, column=3, sticky="w", padx=(6, 0), pady=(14, 4))

        # Arquivo de saída
        tk.Label(form, text="Arquivo de saída (.xlsx):", bg=COR_FUNDO, fg=COR_TEXTO,
                 font=("Segoe UI", 10, "bold")).grid(row=2, column=0, sticky="w", pady=4)
        self.saida_var = tk.StringVar(value=os.path.join(PASTA_SAIDA_PADRAO, "Batimento_CPF.xlsx"))
        tk.Entry(form, textvariable=self.saida_var, width=58, font=("Segoe UI", 9)).grid(
            row=2, column=1, columnspan=2, sticky="we", pady=4
        )
        tk.Button(form, text="Salvar como...", command=self._escolher_saida,
                  font=("Segoe UI", 9)).grid(row=2, column=3, sticky="w", padx=(6, 0), pady=4)

        # Datas
        tk.Label(form, text="Data inicial:", bg=COR_FUNDO, fg=COR_TEXTO,
                 font=("Segoe UI", 10, "bold")).grid(row=3, column=0, sticky="w", pady=(14, 4))
        self.data_ini_var = tk.StringVar()
        tk.Entry(form, textvariable=self.data_ini_var, width=14, font=("Segoe UI", 10),
                 justify="center").grid(row=3, column=1, sticky="w", pady=(14, 4))
        tk.Label(form, text="(dd/mm/aaaa)", bg=COR_FUNDO, fg="#8291A0",
                 font=("Segoe UI", 8)).grid(row=3, column=1, sticky="w", padx=(110, 0), pady=(14, 4))

        tk.Label(form, text="Data final:", bg=COR_FUNDO, fg=COR_TEXTO,
                 font=("Segoe UI", 10, "bold")).grid(row=4, column=0, sticky="w", pady=4)
        self.data_fim_var = tk.StringVar(value=datetime.now().strftime("%d/%m/%Y"))
        tk.Entry(form, textvariable=self.data_fim_var, width=14, font=("Segoe UI", 10),
                 justify="center").grid(row=4, column=1, sticky="w", pady=4)
        tk.Label(form, text="(dd/mm/aaaa)", bg=COR_FUNDO, fg="#8291A0",
                 font=("Segoe UI", 8)).grid(row=4, column=1, sticky="w", padx=(110, 0), pady=4)

        # Encoding
        tk.Label(form, text="Encoding do CSV:", bg=COR_FUNDO, fg=COR_TEXTO,
                 font=("Segoe UI", 10, "bold")).grid(row=3, column=2, sticky="w", pady=(14, 4))
        self.encoding_var = tk.StringVar(value="latin-1")
        ttk.Combobox(form, textvariable=self.encoding_var, values=["latin-1", "utf-8", "cp1252"],
                     width=10, state="readonly").grid(row=3, column=3, sticky="w", pady=(14, 4))

        # Relatório completo
        self.relatorio_completo_var = tk.BooleanVar(value=True)
        tk.Checkbutton(
            form, text="Gerar relatório completo (todas as colunas originais da remessa)",
            variable=self.relatorio_completo_var, bg=COR_FUNDO, font=("Segoe UI", 9),
            anchor="w"
        ).grid(row=5, column=0, columnspan=4, sticky="w", pady=(10, 0))

        form.columnconfigure(1, weight=1)

        # Sincroniza sugestão de nome de saída com o tipo escolhido
        self.tipo_var.trace_add("write", self._atualizar_nome_saida_sugerido)

    def _atualizar_nome_saida_sugerido(self, *_):
        atual = self.saida_var.get()
        pasta = os.path.dirname(atual) or os.getcwd()
        novo_nome = "Batimento_CPF.xlsx" if self.tipo_var.get() == "cpf" else "Batimento_Contrato.xlsx"
        self.saida_var.set(os.path.join(pasta, novo_nome))

    def _escolher_pasta(self):
        caminho = filedialog.askdirectory(title="Selecione a pasta das remessas")
        if caminho:
            self.pasta_var.set(caminho)

    def _escolher_saida(self):
        caminho = filedialog.asksaveasfilename(
            title="Salvar arquivo de saída",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=os.path.basename(self.saida_var.get()),
        )
        if caminho:
            self.saida_var.set(caminho)

    # --------------------------------------------------------
    # LOG / PROGRESSO
    # --------------------------------------------------------
    def _montar_log(self):
        log_frame = tk.Frame(self, bg=COR_FUNDO, padx=20)
        log_frame.pack(fill="both", expand=True)

        tk.Label(log_frame, text="Andamento:", bg=COR_FUNDO, fg=COR_TEXTO,
                 font=("Segoe UI", 10, "bold")).pack(anchor="w")

        self.progress = ttk.Progressbar(log_frame, mode="determinate")
        self.progress.pack(fill="x", pady=(4, 8))

        texto_frame = tk.Frame(log_frame)
        texto_frame.pack(fill="both", expand=True)

        self.log_text = tk.Text(texto_frame, height=10, bg="#0F1B24", fg="#D7E4EC",
                                insertbackground="#D7E4EC", font=("Consolas", 9), wrap="word")
        self.log_text.pack(side="left", fill="both", expand=True)

        scroll = ttk.Scrollbar(texto_frame, command=self.log_text.yview)
        scroll.pack(side="right", fill="y")
        self.log_text.configure(yscrollcommand=scroll.set)
        self.log_text.configure(state="disabled")

    def _log(self, mensagem: str):
        def _escrever():
            self.log_text.configure(state="normal")
            self.log_text.insert("end", mensagem + "\n")
            self.log_text.see("end")
            self.log_text.configure(state="disabled")
        self.after(0, _escrever)

    def _atualizar_progresso(self, atual: int, total: int):
        def _atualizar():
            self.progress["maximum"] = total
            self.progress["value"] = atual
        self.after(0, _atualizar)

    # --------------------------------------------------------
    # RODAPÉ / BOTÕES
    # --------------------------------------------------------
    def _montar_rodape(self):
        rodape = tk.Frame(self, bg=COR_FUNDO, padx=20, pady=14)
        rodape.pack(fill="x")

        self.btn_iniciar = tk.Button(
            rodape, text="▶  Iniciar", command=self._iniciar, bg=COR_SUCESSO,
            fg="white", disabledforeground="white", font=("Segoe UI", 10, "bold"),
            relief="flat", padx=18, pady=8, cursor="hand2"
        )
        self.btn_iniciar.pack(side="left")

        self.btn_cancelar = tk.Button(
            rodape, text="■  Cancelar", command=self._cancelar, bg=COR_PERIGO,
            fg="white", disabledforeground="white", font=("Segoe UI", 10, "bold"),
            relief="flat", padx=18, pady=8, cursor="hand2", state="disabled"
        )
        self.btn_cancelar.pack(side="left", padx=(10, 0))

        self.btn_abrir = tk.Button(
            rodape, text="📂  Abrir arquivo de saída", command=self._abrir_saida,
            bg="#E8ECEF", fg=COR_TEXTO, disabledforeground="#A7B0B8",
            font=("Segoe UI", 10, "bold"), relief="flat", padx=18, pady=8,
            cursor="hand2"
        )
        self.btn_abrir.pack(side="left", padx=(10, 0))

        self.status_var = tk.StringVar(value="Pronto.")
        tk.Label(rodape, textvariable=self.status_var, bg=COR_FUNDO, fg="#5B6B75",
                 font=("Segoe UI", 9)).pack(side="right")

    def _abrir_saida(self):
        caminho = self.saida_var.get().strip()
        if not caminho or not os.path.isfile(caminho):
            messagebox.showwarning(
                "Arquivo não encontrado",
                "O arquivo de saída ainda não existe. Execute o batimento primeiro."
            )
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(caminho)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", caminho])
            else:
                subprocess.Popen(["xdg-open", caminho])
        except Exception as e:
            messagebox.showerror("Erro ao abrir arquivo", str(e))

    # --------------------------------------------------------
    # EXECUÇÃO
    # --------------------------------------------------------
    def _validar_data(self, texto: str) -> datetime:
        for fmt in ("%d/%m/%Y", "%d-%m-%Y"):
            try:
                return datetime.strptime(texto.strip(), fmt)
            except ValueError:
                continue
        raise ValueError(f"Data inválida: '{texto}'. Use o formato dd/mm/aaaa.")

    def _iniciar(self):
        try:
            data_inicial = self._validar_data(self.data_ini_var.get())
            data_final = self._validar_data(self.data_fim_var.get())
        except ValueError as e:
            messagebox.showwarning("Data inválida", str(e))
            return

        pasta = self.pasta_var.get().strip()
        arquivo_saida = self.saida_var.get().strip()
        encoding = self.encoding_var.get()
        tipo = self.tipo_var.get()
        gerar_completo = self.relatorio_completo_var.get()

        if not pasta or not os.path.isdir(pasta):
            messagebox.showwarning("Pasta inválida", "Selecione uma pasta de remessas válida.")
            return
        if not arquivo_saida:
            messagebox.showwarning("Arquivo de saída", "Informe o arquivo de saída (.xlsx).")
            return

        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")
        self.progress["value"] = 0

        self.stop_event.clear()
        self.btn_iniciar.configure(state="disabled")
        self.btn_cancelar.configure(state="normal")
        self.status_var.set("Executando...")

        self.worker_thread = threading.Thread(
            target=self._executar_batimento,
            args=(tipo, pasta, arquivo_saida, data_inicial, data_final, encoding, gerar_completo),
            daemon=True,
        )
        self.worker_thread.start()

    def _cancelar(self):
        self.stop_event.set()
        self.status_var.set("Cancelando...")

    def _executar_batimento(self, tipo, pasta, arquivo_saida, data_inicial, data_final, encoding, gerar_completo):
        try:
            funcao = core.comparar_remessas_cpf if tipo == "cpf" else core.comparar_remessas_contrato

            resultado = funcao(
                pasta=pasta,
                arquivo_saida=arquivo_saida,
                data_inicial=data_inicial,
                data_final=data_final,
                encoding=encoding,
                log=self._log,
                progress=self._atualizar_progresso,
                stop_event=self.stop_event,
                gerar_relatorio_completo=gerar_completo,
            )

            self._log("")
            self._log(f"Arquivos comparados: {resultado['arquivos_comparados']}")
            self._log(f"Registros que ENTRARAM: {resultado['entraram']}")
            self._log(f"Registros que SAÍRAM: {resultado['sairam']}")

            self.after(0, lambda: self.status_var.set("Concluído com sucesso."))
            self.after(0, lambda: messagebox.showinfo(
                "Batimento concluído",
                f"Histórico atualizado com sucesso!\n\nArquivo:\n{resultado['arquivo_saida']}"
            ))

        except core.BatimentoCancelado:
            self._log("Operação cancelada pelo usuário.")
            self.after(0, lambda: self.status_var.set("Cancelado."))

        except Exception as e:
            erro = str(e)
            self._log(f"[ERRO] {erro}")
            self.after(0, lambda: self.status_var.set("Erro na execução."))
            self.after(0, lambda: messagebox.showerror("Erro", erro))

        finally:
            self.after(0, lambda: self.btn_iniciar.configure(state="normal"))
            self.after(0, lambda: self.btn_cancelar.configure(state="disabled"))


if __name__ == "__main__":
    app = BatimentoApp()
    app.mainloop()
