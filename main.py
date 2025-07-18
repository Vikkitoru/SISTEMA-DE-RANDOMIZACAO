# main.py
"""
Ponto de entrada para a execução do processo de geração de listas de provas.
"""
from gerador import GeradorListasProvas
import time

if __name__ == "__main__":
    print("🚀 Iniciando processo de Geração de Listas de Provas...")
    start_time = time.time()
    
    try:
        # 1. Cria uma instância do nosso gerador
        processo = GeradorListasProvas()
        
        # 2. Executa o processo completo
        processo.executar()
        
        end_time = time.time()
        print(f"\n✅✨ Processo concluído com sucesso em {end_time - start_time:.2f} segundos! ✨✅")
        
    except Exception as e:
        print(f"\n❌ ERRO FATAL: Ocorreu um problema que impediu a conclusão do processo.")
        print(f"   Detalhes: {e}")