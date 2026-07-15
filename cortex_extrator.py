#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Nome do Arquivo: cortex_extractor.py
Projeto: Cortex Contact Extractor v1.0
Descrição: Automatizador desktop para extração de dados comerciais (Celulares,
           Fixos, Emails e Sites) a partir de estruturas complexas de planilhas Excel.
Requisitos: Python 3.13+, pandas, openpyxl, xlrd
Organização: Programação Orientada a Objetos (POO), Single-file.
"""

import csv
import os
import queue
import re
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

# =====================================================================
# EXPRESSÕES REGULARES COMPILADAS (PERFORMANCE)
# =====================================================================
# Captura padrões genéricos de e-mails
EMAIL_REGEX = re.compile(
    r"[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+", re.IGNORECASE
)

# Captura URLs com http, https ou www
URL_REGEX = re.compile(
    r"(https?://(?:www\.)?|www\.)[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", re.IGNORECASE
)

# Captura sequências numéricas longas que possam representar telefones formatados ou puros
# Remove os falsos positivos de datas ou IDs depois na etapa de processamento fino
TELEFONE_BRUTO_REGEX = re.compile(r"[\+\d\s\-\(\)]{8,20}")


class ContactExtractorEngine:
    """Classe responsável pelo processamento lógico, leitura do Excel e Regex."""

    def __init__(self, pasta_raiz, queue_comunicacao):
        self.pasta_raiz = os.path.abspath(pasta_raiz)
        self.queue = queue_comunicacao

        # Estrutura Geral de Armazenamento Único (Sets para evitar duplicidade global)
        self.global_celulares = set()
        self.global_fixos = set()
        self.global_emails = set()
        self.global_sites = set()

        # Estruturas por Nicho: { 'Nicho_Nome': { 'celulares': set(), ... } }
        self.nichos_dados = {}

        # Contadores estatísticos brutos encontrados (incluindo duplicados)
        self.total_cel_encontrados = 0
        self.total_fixo_encontrados = 0
        self.total_email_encontrados = 0
        self.total_site_encontrados = 0

    def normalizar_telefone(self, texto):
        """Remove caracteres não numéricos e valida o padrão brasileiro (DDD + Número)."""
        numeros = re.sub(r"\D", "", texto)

        # Se possuir o prefixo do país (55), remove para padronizar
        if len(numeros) in [13, 12] and numeros.startswith("55"):
            numeros = numeros[2:]

        # Validação de Celular (Ex: 21999998888 -> 11 dígitos, 3º dígito sendo 9)
        if len(numeros) == 11 and numeros[2] == "9":
            return "celular", numeros
        # Celular sem DDD digitado na planilha (Ex: 999998888 -> 9 dígitos iniciado com 9)
        elif len(numeros) == 9 and numeros.startswith("9"):
            return "celular", numeros

        # Validação de Fixo com DDD (Ex: 2125556666 -> 10 dígitos, 3º dígito iniciado em 2, 3, 4 ou 5)
        elif len(numeros) == 10 and numeros[2] in ["2", "3", "4", "5"]:
            return "fixo", numeros
        # Fixo sem DDD (Ex: 25556666 ou 35556666 -> 8 dígitos)
        elif len(numeros) == 8 and numeros[0] in ["2", "3", "4", "5"]:
            return "fixo", numeros

        return None, None

    def limpar_url(self, url):
        """Normaliza e extrai apenas o domínio principal ou formato limpo."""
        url_limpa = url.lower().strip()
        url_limpa = re.sub(r"^https?://", "", url_limpa)
        url_limpa = re.sub(r"^www\.", "", url_limpa)
        return url_limpa

    def descobrir_nicho_subnicho(self, caminho_arquivo):
        """Determina dinamicamente o Nicho e o Subnicho baseado nas pastas."""
        caminho_relativo = os.path.relpath(caminho_arquivo, self.pasta_raiz)
        partes = caminho_relativo.split(os.sep)

        nicho = "DESCONHECIDO"
        subnicho = "GERAL"

        if len(partes) > 1:
            nicho = partes[0].upper()
        if len(partes) > 2:
            subnicho = partes[1].upper()

        return nicho, subnicho

    def processar_celula(self, conteudo, nicho):
        """Aplica filtros e Regex para categorizar o dado de uma célula única."""
        texto = str(conteudo).strip()
        if not texto or texto.lower() in ["nan", "null", "none"]:
            return

        # Inicializa o nicho na memória se não existir
        if nicho not in self.nichos_dados:
            self.nichos_dados[nicho] = {
                "celulares": set(),
                "fixos": set(),
                "emails": set(),
                "sites": set(),
            }

        # 1. Procurar por E-mails
        emails_achados = EMAIL_REGEX.findall(texto)
        if emails_achados:
            for email in emails_achados:
                em = email.lower().strip()
                self.total_email_encontrados += 1
                self.global_emails.add(em)
                self.nichos_dados[nicho]["emails"].add(em)
            return  # Se achou e-mail, otimiza pulando checagens conflitantes

        # 2. Procurar por Sites / URLs
        sites_achados = URL_REGEX.findall(texto)
        if sites_achados or texto.lower().startswith("www."):
            # Garante a captura mesmo se o regex de prefixo falhar mas iniciar com www
            url_completa = texto
            url_tratada = self.limpar_url(url_completa)
            if url_tratada:
                self.total_site_encontrados += 1
                self.global_sites.add(url_tratada)
                self.nichos_dados[nicho]["sites"].add(url_tratada)
            return

        # 3. Procurar por Números de Telefone (Fixo / Celular)
        # Se contiver letras misturadas sem padrão de URL/Email, evita falsos positivos
        if any(c.isalpha() for c in texto) and not (
            "(" in texto or ")" in texto or "-" in texto
        ):
            return

        telefones_brutos = TELEFONE_BRUTO_REGEX.findall(texto)
        for tel_bruto in telefones_brutos:
            tipo, num_normalizado = self.normalizar_telefone(tel_bruto)
            if tipo == "celular":
                self.total_cel_encontrados += 1
                self.global_celulares.add(num_normalizado)
                self.nichos_dados[nicho]["celulares"].add(num_normalizado)
            elif tipo == "fixo":
                self.total_fixo_encontrados += 1
                self.global_fixos.add(num_normalizado)
                self.nichos_dados[nicho]["fixos"].add(num_normalizado)

    def executar(self):
        """Varre os diretórios, processa as planilhas e exporta os consolidados."""
        import pandas as pd

        tempo_inicio_total = time.time()

        # Passo 1: Mapeamento inicial de arquivos para calcular a barra de progresso
        arquivos_excel = []
        for raiz, _, arquivos in os.walk(self.pasta_raiz):
            for arquivo in arquivos:
                if arquivo.endswith((".xlsx", ".xls")):
                    arquivos_excel.append(os.path.join(raiz, arquivo))

        total_arquivos = len(arquivos_excel)
        self.queue.put(("START", total_arquivos))

        if total_arquivos == 0:
            self.queue.put(("LOG", "Nenhum arquivo .xls ou .xlsx localizado."))
            self.queue.put(("FINISH", {}))
            return

        arquivos_processados_sucesso = 0

        # Passo 2: Varredura e Processamento do Conteúdo
        for index, caminho_completo in enumerate(arquivos_excel, start=1):
            nome_arquivo = os.path.basename(caminho_completo)
            nicho, subnicho = self.descobrir_nicho_subnicho(caminho_completo)

            self.queue.put(
                (
                    "LOG",
                    f"[{index}/{total_arquivos}] Processando: {nome_arquivo} | Nicho: {nicho}",
                )
            )

            tempo_arq_inicio = time.time()

            try:
                # Carrega o Excel como string puro prevenindo quebras e ignorando indexações vazias
                df = pd.read_excel(caminho_completo, dtype=str)
                df = df.fillna("")

                linhas, colunas = df.shape

                # Varre todas as células da tabela mapeada pelo DataFrame
                for col in df.columns:
                    for celula in df[col]:
                        self.processar_celula(celula, nicho)

                arquivos_processados_sucesso += 1
                tempo_arq_fim = time.time() - tempo_arq_inicio

                # Atualiza contadores em tempo real na Interface
                self.queue.put(
                    (
                        "UPDATE_COUNTERS",
                        {
                            "encontrados": total_arquivos,
                            "processados": arquivos_processados_sucesso,
                            "celulares": len(self.global_celulares),
                            "fixos": len(self.global_fixos),
                            "emails": len(self.global_emails),
                            "sites": len(self.global_sites),
                        },
                    )
                )

                self.queue.put(
                    (
                        "LOG",
                        f" Sucesso: {linhas} Linhas X {colunas} Colunas | Tempo: {tempo_arq_fim:.2f}s",
                    )
                )

            except Exception as e:
                self.queue.put(
                    (
                        "LOG",
                        f"⚠️ ERRO ao ler arquivo {nome_arquivo}: {str(e)}. Pulando...",
                    )
                )
                continue

        # Passo 3: Escrita física dos Arquivos de Resultados
        self.queue.put(("LOG", "💾 Gerando relatórios físicos e exportações..."))
        pasta_resultados = os.path.join(self.pasta_raiz, "RESULTADOS")
        os.makedirs(pasta_resultados, exist_ok=True)

        # 3.1 - Exportação dos Dados do Bloco GERAL
        pasta_geral = os.path.join(pasta_resultados, "GERAL")
        self._exportar_midias(
            pasta_geral,
            self.global_celulares,
            self.global_fixos,
            self.global_emails,
            self.global_sites,
        )

        # 3.2 - Exportação Separada por Cada Nicho Mapeado
        for nicho_nome, colecoes in self.nichos_dados.items():
            pasta_nicho = os.path.join(pasta_resultados, nicho_nome)
            self._exportar_midias(
                pasta_nicho,
                colecoes["celulares"],
                colecoes["fixos"],
                colecoes["emails"],
                colecoes["sites"],
            )

        tempo_total_gasto = time.time() - tempo_inicio_total

        # Cálculo de itens duplicados removidos pelo tratamento em Sets
        total_bruto = (
            self.total_cel_encontrados
            + self.total_fixo_encontrados
            + self.total_email_encontrados
            + self.total_site_encontrados
        )
        total_unico = (
            len(self.global_celulares)
            + len(self.global_fixos)
            + len(self.global_emails)
            + len(self.global_sites)
        )
        duplicados_removidos = total_bruto - total_unico

        estatisticas_finais = {
            "encontrados": total_arquivos,
            "processados": arquivos_processados_sucesso,
            "celulares": len(self.global_celulares),
            "fixos": len(self.global_fixos),
            "emails": len(self.global_emails),
            "sites": len(self.global_sites),
            "duplicados": max(0, duplicados_removidos),
            "tempo_total": f"{tempo_total_gasto:.2f}s",
        }

        self.queue.put(("FINISH", estatisticas_finais))

    def _exportar_midias(self, diretorio, cels, fixos, emails, sites):
        """Gera automaticamente arquivos .txt e .csv para o escopo fornecido."""
        os.makedirs(diretorio, exist_ok=True)

        mapeamento = {
            "celulares": sorted(list(cels)),
            "fixos": sorted(list(fixos)),
            "emails": sorted(list(emails)),
            "sites": sorted(list(sites)),
        }

        for chave, lista_itens in mapeamento.items():
            # Exportação TXT
            caminho_txt = os.path.join(diretorio, f"{chave}.txt")
            with open(caminho_txt, "w", encoding="utf-8") as txt_file:
                for item in lista_itens:
                    txt_file.write(f"{item}\n")

            # Exportação CSV
            caminho_csv = os.path.join(diretorio, f"{chave}.csv")
            with open(
                caminho_csv, "w", encoding="utf-8", newline=""
            ) as csv_file:
                writer = csv.writer(csv_file, delimiter=";")
                # Define o cabeçalho correspondente no singular
                writer.writerow([chave[:-1].upper()])
                for item in lista_itens:
                    writer.writerow([item])


class CortexExtractorGUI:
    """Classe responsável pelo desenho do layout, escuta de eventos e Threading."""

    def __init__(self, root):
        self.root = root
        self.root.title("Cortex Contact Extractor v1.0")
        self.root.geometry("780x560")
        self.root.minimum_size = (700, 500)

        self.queue = queue.Queue()
        self.pasta_selecionada = ""

        # Aplicação de Estilo Visual Moderno
        self.style = ttk.Style()
        self.style.theme_use("clam")

        self._construir_interface()
        self._verificar_fila_mensagens()

    def _construir_interface(self):
        # Frame de Cabeçalho / Título principal do Sistema
        header_frame = ttk.Frame(self.root, padding=10)
        header_frame.pack(fill=tk.X)

        title_label = ttk.Label(
            header_frame,
            text="CORTEX CONTACT EXTRACTOR v1.0",
            font=("Helvetica", 14, "bold"),
            foreground="#106eae",
        )
        title_label.pack(anchor=tk.W)

        subtitle_label = ttk.Label(
            header_frame,
            text="Módulo de Prospecção Automatizada e Normalização de Leads",
            font=("Helvetica", 9, "italic"),
        )
        subtitle_label.pack(anchor=tk.W)

        # Painel de Seleção de Pastas
        dir_frame = ttk.LabelFrame(
            self.root, text=" Configurações de Diretório ", padding=10
        )
        dir_frame.pack(fill=tk.X, padx=10, pady=5)

        self.btn_selecionar = ttk.Button(
            dir_frame, text="Selecionar Pasta", command=self._selecionar_pasta
        )
        self.btn_selecionar.pack(side=tk.LEFT, padx=(0, 10))

        self.entry_pasta = ttk.Entry(dir_frame, width=70)
        self.entry_pasta.pack(side=tk.LEFT, fill=tk.X, expand=True)

        self.btn_processar = ttk.Button(
            dir_frame,
            text="PROCESSAR",
            state=tk.DISABLED,
            command=self._iniciar_processamento,
        )
        self.btn_processar.pack(side=tk.RIGHT, padx=(10, 0))

        # Painel de Indicadores e Contadores em Tempo Real
        counter_frame = ttk.LabelFrame(
            self.root, text=" Estatísticas em Tempo Real ", padding=10
        )
        counter_frame.pack(fill=tk.X, padx=10, pady=5)

        # Grid de contadores internos
        labels_config = [
            ("Arquivos Encontrados:", "lbl_enc", 0, 0),
            ("Arquivos Processados:", "lbl_pro", 0, 2),
            ("Celulares Únicos:", "lbl_cel", 1, 0),
            ("Telefones Fixos:", "lbl_fix", 1, 2),
            ("E-mails Extraídos:", "lbl_ema", 2, 0),
            ("Sites Mapeados:", "lbl_sit", 2, 2),
        ]

        self.widgets_contadores = {}

        for texto, var_nome, row, col in labels_config:
            lbl_tit = ttk.Label(
                counter_frame, text=texto, font=("Helvetica", 9, "bold")
            )
            lbl_tit.grid(row=row, column=col, sticky=tk.W, padx=5, pady=4)

            lbl_val = ttk.Label(
                counter_frame, text="0", font=("Helvetica", 10), foreground="green"
            )
            lbl_val.grid(row=row, column=col + 1, sticky=tk.W, padx=(2, 20), pady=4)
            self.widgets_contadores[var_nome] = lbl_val

        # Barra de Progresso do Lote
        progress_frame = ttk.Frame(self.root, padding=10)
        progress_frame.pack(fill=tk.X)

        self.progress_bar = ttk.Progressbar(
            progress_frame, orient="horizontal", mode="determinate"
        )
        self.progress_bar.pack(fill=tk.X)

        # Terminal interno / Área de LOGs dinâmicos
        log_frame = ttk.LabelFrame(self.root, text=" Log de Execução ", padding=5)
        log_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        self.txt_log = tk.Text(
            log_frame, height=12, bg="#1e1e1e", fg="#d4d4d4", font=("Consolas", 9)
        )
        self.txt_log.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        scrollbar = ttk.Scrollbar(log_frame, command=self.txt_log.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.txt_log.config(yscrollcommand=scrollbar.set)

    def _selecionar_pasta(self):
        pasta = filedialog.askdirectory(title="Selecione a pasta PROSPECÇÃO")
        if pasta:
            self.pasta_selecionada = pasta
            self.entry_pasta.delete(0, tk.END)
            self.entry_pasta.insert(0, pasta)
            self.btn_processar.config(state=tk.NORMAL)
            self._adicionar_log(f"Pasta selecionada com sucesso: {pasta}")

    def _adicionar_log(self, mensagem):
        self.txt_log.insert(tk.END, f"{mensagem}\n")
        self.txt_log.see(tk.END)

    def _iniciar_processamento(self):
        if not self.pasta_selecionada:
            return

        # Desativa controles para travar dupla execução concorrente
        self.btn_selecionar.config(state=tk.DISABLED)
        self.btn_processar.config(state=tk.DISABLED)
        self.entry_pasta.config(state=tk.DISABLED)

        self.txt_log.delete("1.0", tk.END)
        self._adicionar_log("🚀 Iniciando Motor de Extração Cortex...")

        # Instancia a Engine lógica e delega a atividade para Thread paralela
        engine = ContactExtractorEngine(self.pasta_selecionada, self.queue)
        thread_trabalho = threading.Thread(target=engine.executar, daemon=True)
        thread_trabalho.start()

    def _verificar_fila_mensagens(self):
        """Fica checando periodicamente por atualizações emitidas pela thread secundária."""
        while not self.queue.empty():
            try:
                tipo, carga = self.queue.get_nowait()

                if tipo == "START":
                    self.progress_bar["maximum"] = carga
                    self.progress_bar["value"] = 0
                    self.widgets_contadores["lbl_enc"].config(text=str(carga))

                elif tipo == "LOG":
                    self._adicionar_log(carga)

                elif tipo == "UPDATE_COUNTERS":
                    self.progress_bar["value"] = carga["processados"]
                    self.widgets_contadores["lbl_pro"].config(
                        text=str(carga["processados"])
                    )
                    self.widgets_contadores["lbl_cel"].config(
                        text=str(carga["celulares"])
                    )
                    self.widgets_contadores["lbl_fix"].config(text=str(carga["fixos"]))
                    self.widgets_contadores["lbl_ema"].config(
                        text=str(carga["emails"])
                    )
                    self.widgets_contadores["lbl_sit"].config(text=str(carga["sites"]))

                elif tipo == "FINISH":
                    self._finalizar_fluxo(carga)

            except queue.Empty:
                pass

        # Executa o loop de escuta a cada 100ms sem gerar sobrecarga na CPU
        self.root.after(100, self._verificar_fila_mensagens)

    def _finalizar_fluxo(self, estatisticas):
        # Libera os controles da Interface Gráfica
        self.btn_selecionar.config(state=tk.NORMAL)
        self.btn_processar.config(state=tk.NORMAL)
        self.entry_pasta.config(state=tk.NORMAL)

        if not estatisticas:
            messagebox.showwarning(
                "Aviso", "Processamento concluído. Nenhuma planilha encontrada."
            )
            return

        self._adicionar_log("\n" + "=" * 50)
        self._adicionar_log("🏁 PROCESSO TOTALMENTE CONCLUÍDO!")
        self._adicionar_log(f" Planilhas Processadas: {estatisticas['processados']}")
        self._adicionar_log(f" Celulares Únicos: {estatisticas['celulares']}")
        self._adicionar_log(f" Fixos Únicos: {estatisticas['fixos']}")
        self._adicionar_log(f" E-mails Únicos: {estatisticas['emails']}")
        self._adicionar_log(f" Domínios de Sites Únicos: {estatisticas['sites']}")
        self._adicionar_log(f" Contatos Duplicados Removidos: {estatisticas['duplicados']}")
        self._adicionar_log(f" Tempo de Execução Total: {estatisticas['tempo_total']}")
        self._adicionar_log("=" * 50 + "\n")

        # Exibe mensagem informativa final em caixa de diálogo flutuante
        msg_texto = (
            f"Processamento concluído com sucesso!\n\n"
            f"Planilhas analisadas: {estatisticas['processados']}\n"
            f"Contatos únicos coletados:\n"
            f"- Celulares: {estatisticas['celulares']}\n"
            f"- Fixos: {estatisticas['fixos']}\n"
            f"- E-mails: {estatisticas['emails']}\n"
            f"- Sites: {estatisticas['sites']}\n\n"
            f"Duplicados eliminados: {estatisticas['duplicados']}\n"
            f"Tempo total: {estatisticas['tempo_total']}\n\n"
            f"Os relatórios foram gerados na pasta 'RESULTADOS' dentro do diretório alvo."
        )
        messagebox.showinfo("Sucesso - Cortex Extractor", msg_texto)


# =====================================================================
# BLOCO DE INICIALIZAÇÃO DA APLICAÇÃO
# =====================================================================
if __name__ == "__main__":
    # Garante que a aplicação inicie corretamente
    root_window = tk.Tk()
    app = CortexExtractorGUI(root_window)
    root_window.mainloop()