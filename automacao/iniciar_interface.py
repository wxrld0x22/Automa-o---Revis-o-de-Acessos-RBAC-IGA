import customtkinter as ctk
from tkinter import filedialog, messagebox
from PIL import Image
import os
import subprocess
import threading
from gerar_acessos import executar_mapeamento_acessos
from gerar_grupos_telas_uxc import executar_grupos_uxc

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("dark-blue")


class App(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("MapSec Identity")
        self.geometry("800x600")
        self.configure(fg_color="#3A0FED")

        self.grupos_usuario_path = None
        self.dados_sistema_path = None
        self.acessos_mapeados_path = None
        self.arquivo_gerado = None

        self.fluxo = ctk.StringVar(value="acessos")
        self.fluxo.trace_add("write", self.atualizar_campos)

        self.scroll_container = ctk.CTkScrollableFrame(self, fg_color="#06071B")
        self.scroll_container.pack(fill="both", expand=True)

        self.create_widgets()
        self.atualizar_campos()

    def create_widgets(self):
        header_frame = ctk.CTkFrame(self.scroll_container, fg_color="#06071B")
        header_frame.pack(fill="x", padx=20, pady=(10, 5))

        ctk.CTkLabel(header_frame, text="MapSec Identity", font=("Arial Black", 50), text_color="#EEF0FF")\
            .pack(anchor="w")
        ctk.CTkLabel(header_frame, text="powered by RBAC/IGA", font=("Arial Black", 20), text_color="#227CFF")\
            .pack(anchor="w", pady=(0, 150))

        mao_img = ctk.CTkImage(light_image=Image.open("img/secshield.png"), size=(80, 80))
        ctk.CTkLabel(self.scroll_container, image=mao_img, text="").place(relx=0.92, rely=0.03)

        frame = ctk.CTkFrame(self.scroll_container, fg_color="#06071B")
        frame.pack(pady=5, padx=20, fill="both", expand=True)

        ctk.CTkLabel(frame, text="ANÁLISE DE PERMISSÕES", font=("Arial", 18, "bold"), text_color="#EEF0FF")\
            .pack(pady=(0, 10))

        steps_frame = ctk.CTkFrame(frame, fg_color="#06071B")
        steps_frame.pack(padx=0, pady=0, fill="x")

        passo1 = ctk.CTkFrame(steps_frame, fg_color="#3A0FED", corner_radius=0,
                              border_color="#227CFF", height=250)
        passo1.pack(side="left", expand=True, fill="both", padx=(0, 0))

        ctk.CTkLabel(passo1, text="🔍", font=("Arial", 26)).pack(pady=(10, 0))
        ctk.CTkLabel(passo1, text="1º PASSO", font=("Arial", 18, "bold"), text_color="#EEF0FF").pack()
        ctk.CTkLabel(passo1, text="CLIQUE PARA SELECIONAR O FLUXO:", font=("Arial", 12), text_color="#EEF0FF").pack(pady=(5, 15))

        fluxo_frame = ctk.CTkFrame(passo1, fg_color="#3A0FED")
        fluxo_frame.pack(pady=(0, 50))
        ctk.CTkRadioButton(fluxo_frame, text="GERAR PERMISSÕES BASEADAS EM PAPÉIS (RBAC)", variable=self.fluxo,
                           value="acessos", text_color="#EEF0FF", border_color="#EEF0FF", fg_color="#EEF0FF").pack(anchor="w", padx=20, pady=(2, 9))
        ctk.CTkRadioButton(fluxo_frame, text="GERAR PERMISSÕES NECESSÁRIAS PARA ANÁLISE DE RISCO (IGA)", variable=self.fluxo,
                           value="grupos", text_color="#EEF0FF", border_color="#EEF0FF", fg_color="#EEF0FF").pack(anchor="w", padx=20, pady=(2, 9))

        passo2 = ctk.CTkFrame(steps_frame, fg_color="#3A0FED", corner_radius=0,
                              border_color="#227CFF", height=250)
        passo2.pack(side="left", expand=True, fill="both", padx=(0, 0))

        ctk.CTkLabel(passo2, text="📂", font=("Arial", 26)).pack(pady=(10, 0))
        ctk.CTkLabel(passo2, text="2º PASSO", font=("Arial", 18, "bold"), text_color="#EEF0FF").pack()
        ctk.CTkLabel(passo2, text="CLIQUE PARA SELECIONAR OS ARQUIVOS:", font=("Arial", 12), text_color="#EEF0FF").pack(pady=(5, 10))

        self.btn_grupos_usuario = ctk.CTkButton(passo2, text="users_data.xlsx", fg_color="#EEF0FF",
text_color="#06071B", hover_color="#D9DCFF",
                                                command=self.selecionar_grupos_usuario)
        self.btn_grupos_usuario.pack(pady=5, padx=10)

        self.btn_dados_sistema = ctk.CTkButton(passo2, text="permissions_data.xlsx", fg_color="#EEF0FF",
text_color="#06071B", hover_color="#D9DCFF",
                                               command=self.selecionar_dados_sistema)
        self.btn_dados_sistema.pack(pady=5, padx=10)

        self.btn_acessos_mapeados = ctk.CTkButton(passo2, text="mapped_access.xlsx", fg_color="#EEF0FF",
text_color="#06071B", hover_color="#D9DCFF",
                                               command=self.selecionar_acessos_mapeados)
        self.btn_acessos_mapeados.pack(pady=(5, 20), padx=10)

        self.btn_iniciar = ctk.CTkButton(frame, text="INICIAR ANÁLISE DE ACESSOS ➞",
                                         fg_color="#3A0FED", text_color="#EEF0FF", hover_color="#227CFF",
                                         height=40, width=250, font=("Arial", 13, "bold"), command=self.iniciar_mapeamento)
        self.btn_iniciar.pack(pady=20)

        log_frame = ctk.CTkFrame(frame, fg_color="#1A1A1F", corner_radius=0)
        log_frame.pack(padx=10, pady=10, fill="x")

        ctk.CTkLabel(log_frame, text="LOGS", font=("Arial", 14, "bold"), text_color="#EEF0FF").pack(pady=(5, 0))
        ctk.CTkLabel(log_frame, text="RESULTADOS DA ANÁLISE:", text_color="#EEF0FF").pack()

        self.text_log = ctk.CTkTextbox(log_frame, height=80, fg_color="#1A1A1F", text_color="#EEF0FF")
        self.text_log.pack(padx=10, pady=5, fill="x")

        self.btn_abrir_arquivo = ctk.CTkButton(self.scroll_container, text="ABRIR ARQUIVO GERADO",
                                               command=self.abrir_arquivo, state="disabled",
                                               fg_color="#1A1A1F", text_color="#EEF0FF", hover_color="#3A0FED",
                                               height=40, width=250, font=("Arial", 13, "bold"))
        self.btn_abrir_arquivo.pack(pady=10)



        ctk.CTkLabel(self.scroll_container, text="Desenvolvido por Ielris Marques", font=("Arial", 11), text_color="#3A3A3A")\
            .pack(side="bottom")

    def atualizar_campos(self, *args):
        if self.fluxo.get() == "acessos":
            self.btn_grupos_usuario.configure(state="normal")
            self.btn_acessos_mapeados.configure(state="disabled")
        else:
            self.btn_grupos_usuario.configure(state="disabled")
            self.btn_acessos_mapeados.configure(state="normal")

    def log(self, mensagem):
        self.text_log.insert("end", mensagem + "\n")
        self.text_log.see("end")

    def selecionar_grupos_usuario(self):
        path = filedialog.askopenfilename(title="Selecionar grupos_usuario.xlsx", filetypes=[("Excel files", "*.xlsx")])
        if path:
            self.grupos_usuario_path = path
            self.log(f"Arquivo grupos_usuario selecionado: {path}")

    def selecionar_dados_sistema(self):
        path = filedialog.askopenfilename(title="Selecionar dados_sistema.xlsx", filetypes=[("Excel files", "*.xlsx")])
        if path:
            self.dados_sistema_path = path
            self.log(f"Arquivo dados_sistema selecionado: {path}")

    def selecionar_acessos_mapeados(self):
        path = filedialog.askopenfilename(title="Selecionar acessos_mapeados.xlsx", filetypes=[("Excel files", "*.xlsx")])
        if path:
            self.acessos_mapeados_path = path
            self.log(f"Arquivo acessos_mapeados selecionado: {path}")

    def iniciar_mapeamento(self):
        if self.fluxo.get() == "acessos":
            if not all([self.grupos_usuario_path, self.dados_sistema_path]):
                messagebox.showerror("Erro", "Por favor, selecione os arquivos: grupos_usuario.xlsx e dados_sistema.xlsx.")
                return
        else:
            if not all([self.dados_sistema_path, self.acessos_mapeados_path]):
                messagebox.showerror("Erro", "Por favor, selecione os arquivos: dados_sistema.xlsx e acessos_mapeados.xlsx.")
                return

        self.text_log.delete("1.0", "end")
        self.log("Iniciando mapeamento dos acessos...")

        thread = threading.Thread(target=self.executar_fluxo)
        thread.start()

    def executar_fluxo(self):
        try:
            if self.fluxo.get() == "acessos":
                self.arquivo_gerado = executar_mapeamento_acessos(
                    self.grupos_usuario_path,
                    self.dados_sistema_path
                )
                self.log("Mapeamento completo dos acessos concluído!")
                self.log(f"Arquivo gerado em: {self.arquivo_gerado}")
            else:
                self.arquivo_gerado = "grupos_das_telas_uxc.xlsx"
                logs = executar_grupos_uxc(
                    self.acessos_mapeados_path,
                    self.dados_sistema_path
                )
                for linha_log in logs:
                    self.log(linha_log)

            self.btn_abrir_arquivo.configure(state="normal")
        except Exception as e:
            self.log(f"Erro: {str(e)}")

    def abrir_arquivo(self):
        if self.arquivo_gerado and os.path.exists(self.arquivo_gerado):
            subprocess.Popen(["explorer", os.path.dirname(self.arquivo_gerado)])
        else:
            messagebox.showwarning("Arquivo não encontrado", "O arquivo gerado não foi encontrado.")


if __name__ == "__main__":
    app = App()
    app.mainloop()
