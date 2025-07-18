# gerador.py
"""
Módulo principal contendo a classe GeradorListasProvas,
responsável por orquestrar todo o processo de alocação e geração de listas.
"""
import os
import pandas as pd
from shutil import copyfile
from openpyxl import load_workbook

# Importa as configurações e as funções utilitárias
import config
from utils import aplicar_borda_em_grade

class GeradorListasProvas:
    """
    Classe que encapsula todo o processo de geração de listas de provas.
    """
    def __init__(self):
        """Inicializa a classe, carregando os dados de entrada."""
        print("1. Carregando arquivos de configuração e entrada...")
        self._carregar_dados_entrada()
        self.dados_alocacao = []
        self.relatorio_alocacao = []
        self.alunos_nao_alocados = pd.DataFrame()

    def _carregar_dados_entrada(self):
        """Carrega as planilhas do arquivo de entrada para DataFrames."""
        try:
            self.df_alunos = pd.read_excel(config.ARQUIVO_ENTRADA, sheet_name=config.ABA_ALUNOS)
            self.df_salas = pd.read_excel(config.ARQUIVO_ENTRADA, sheet_name=config.ABA_SALAS)
            self.df_provas = pd.read_excel(config.ARQUIVO_ENTRADA, sheet_name=config.ABA_PROVAS)
        except FileNotFoundError:
            raise FileNotFoundError(f"Erro: O arquivo de entrada '{config.ARQUIVO_ENTRADA}' não foi encontrado.")
        except Exception as e:
            raise Exception(f"Erro ao ler as abas do arquivo de entrada: {e}")

    def alocar_alunos(self):
        """
        Executa a Etapa 1: Randomiza e aloca alunos nas salas por bloco,
        gerando um arquivo auxiliar (AUX.xlsx) com os resultados.
        """
        print("2. Iniciando alocação de alunos...")
        alunos_disponiveis = self.df_alunos.copy()

        with pd.ExcelWriter(config.ARQUIVO_AUX, engine="xlsxwriter") as writer:
            for _, sala in self.df_salas.iterrows():
                nome_sala = str(sala[config.COL_SALA])[:31]
                capacidade = int(sala[config.COL_QTDE_SALA])
                bloco = sala[config.COL_BLOCO]

                alunos_bloco = alunos_disponiveis[alunos_disponiveis[config.COL_BLOCO] == bloco]
                selecionados = alunos_bloco.sample(frac=1).head(capacidade)
                
                alunos_disponiveis = alunos_disponiveis[~alunos_disponiveis[config.COL_RA].isin(selecionados[config.COL_RA])]

                df_resultado = pd.DataFrame()
                if not selecionados.empty:
                    selecionados_final = selecionados.copy()
                    selecionados_final.loc[:, "Nº"] = range(1, len(selecionados_final) + 1)
                    selecionados_final["Nº"] = selecionados_final["Nº"].astype(str) + "º"
                    df_resultado = selecionados_final[["Nº", config.COL_RA, "ALUNO", config.COL_SERIE, "TURMA"]]
                
                df_resultado.to_excel(writer, sheet_name=nome_sala, index=False)
                self.dados_alocacao.append((nome_sala, df_resultado))
                
                self.relatorio_alocacao.append({
                    "SALA": nome_sala, "BLOCO": bloco, "CAPACIDADE": capacidade,
                    "ALUNOS_ALOCADOS": len(df_resultado),
                    "INCOMPLETA": "SIM" if len(df_resultado) < capacidade else "NÃO"
                })

        self.alunos_nao_alocados = alunos_disponiveis
        if not self.alunos_nao_alocados.empty:
            print("\n⚠️  ATENÇÃO: Existem alunos que não foram alocados!")
        
        print("✅ Alocação concluída e arquivo AUX.xlsx gerado.")

    def gerar_listas_assinatura(self):
        """

        Executa a Etapa 2: Gera os arquivos Excel formatados para cada prova.
        """
        print("3. Iniciando geração das listas de assinatura...")
        if not os.path.exists(config.PASTA_SAIDA_LISTAS):
            os.makedirs(config.PASTA_SAIDA_LISTAS)

        wb_entrada = load_workbook(config.ARQUIVO_ENTRADA, data_only=True)
        aba_provas = wb_entrada[config.ABA_PROVAS]
        tipo_prova = aba_provas["E1"].value or "AVALIAÇÃO TRIMESTRAL"
        trimestre = aba_provas["E2"].value or ""
        titulo = f"{tipo_prova} - {trimestre}" if trimestre else tipo_prova
        
        wb_aux = pd.read_excel(config.ARQUIVO_AUX, sheet_name=None)
        salas = list(wb_aux.keys())

        for _, prova in self.df_provas.iterrows():
            try:
                disciplina = str(prova[config.COL_DISCIPLINA]).strip().replace(" ", "_").replace(",", "")
                data_formatada = pd.to_datetime(prova[config.COL_DATA]).strftime("%d_%m_%Y")
                caminho_saida = os.path.join(config.PASTA_SAIDA_LISTAS, f"{disciplina}_{data_formatada}.xlsx")

                copyfile(config.ARQUIVO_MODELO, caminho_saida)
                wb = load_workbook(caminho_saida)

                aba_modelo = wb.worksheets[0]
                aba_modelo.title = salas[0]
                for nome_sala in salas[1:]:
                    wb.copy_worksheet(aba_modelo).title = nome_sala
                
                for nome_sala in salas:
                    aba = wb[nome_sala]
                    df_sala = wb_aux[nome_sala]
                    
                    if "B3" in [str(r) for r in aba.merged_cells.ranges]:
                        aba.unmerge_cells("B3:F3")
                    aba.merge_cells("B3:F3")
                    aba["B3"] = titulo

                    for i, row in enumerate(df_sala.values, start=6):
                        for j, value in enumerate(row, start=1):
                            aba.cell(row=i, column=j).value = value
                    
                    aplicar_borda_em_grade(aba, 5, 5 + len(df_sala), 1, df_sala.shape[1])

                wb.save(caminho_saida)
                print(f"  📄 Lista gerada: {caminho_saida}")

            except Exception as e:
                print(f"  ❌ Erro ao gerar lista para a prova de {prova.get(config.COL_DISCIPLINA, 'N/A')}: {e}")

        print("✅ Geração de listas de assinatura concluída.")

    def gerar_relatorio_geral(self):
        """Executa a Etapa 3: Gera o relatório consolidado."""
        print("4. Iniciando geração do relatório geral...")
        df_relatorio = pd.DataFrame(self.relatorio_alocacao)
        
        series_disponiveis = sorted(list(self.df_alunos[config.COL_SERIE].unique()))
        linhas_qtde = []
        for nome_sala, df_sala in self.dados_alocacao:
            linha = {"SALA": nome_sala}
            contagem = df_sala[config.COL_SERIE].value_counts().to_dict() if not df_sala.empty else {}
            for serie in series_disponiveis:
                linha[serie] = contagem.get(serie, 0)
            linhas_qtde.append(linha)
        df_qtde_series = pd.DataFrame(linhas_qtde)
        
        with pd.ExcelWriter(config.ARQUIVO_RELATORIO, engine="xlsxwriter") as writer:
            df_relatorio.to_excel(writer, sheet_name=config.ABA_RELATORIO_ALOCACAO, index=False)
            df_qtde_series.to_excel(writer, sheet_name=config.ABA_RELATORIO_QTDE_SERIE, index=False)
            if not self.alunos_nao_alocados.empty:
                self.alunos_nao_alocados.to_excel(writer, sheet_name=config.ABA_RELATORIO_NAO_ALOCADOS, index=False)
        
        print(f"✅ Relatório geral salvo em '{config.ARQUIVO_RELATORIO}'.")

    def executar(self):
        """
        Método público para executar todo o processo na ordem correta.
        """
        self.alocar_alunos()
        self.gerar_listas_assinatura()
        self.gerar_relatorio_geral()