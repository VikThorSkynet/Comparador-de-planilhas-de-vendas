import pandas as pd
import sys
from datetime import datetime
from pathlib import Path
import tkinter as tk
from tkinter import filedialog
from tkinter import messagebox

def comparar_planilhas_excel(arquivo1, arquivo2, sheet1='Sheet1', sheet2='Sheet1'):
    """
    Compara a coluna A de duas planilhas Excel e identifica diferenças.
    
    Args:
        arquivo1 (str): C:\\Users\\numbe\\OneDrive\\Área de Trabalho\\Comparar vendas\\vendas1.xlsx
        arquivo2 (str): C:\\Users\\numbe\\OneDrive\\Área de Trabalho\\Comparar vendas\\vendas2.xlsx
        sheet1 (str): Table 1
        sheet2 (str): Table 1
    """
    
    print("="*60)
    print("COMPARADOR DE PLANILHAS EXCEL - COLUNA A")
    print("="*60)
    print(f"Iniciado em: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}")
    print()
    
    try:
        # Lê os arquivos Excel
        print(f"📊 Lendo arquivo 1: {arquivo1}")
        df1 = pd.read_excel(arquivo1, sheet_name=sheet1)
        
        print(f"📊 Lendo arquivo 2: {arquivo2}")
        df2 = pd.read_excel(arquivo2, sheet_name=sheet2)
        
        # Verifica se existem dados na coluna A
        if df1.empty or df2.empty:
            print("❌ ERRO: Um ou ambos os arquivos estão vazios!")
            return
        
        # Extrai a coluna A (primeira coluna) e remove valores nulos/vazios
        coluna_a1 = df1.iloc[:, 0].dropna().astype(str).str.strip()
        coluna_a2 = df2.iloc[:, 0].dropna().astype(str).str.strip()
        
        # Remove strings vazias
        coluna_a1 = coluna_a1[coluna_a1 != '']
        coluna_a2 = coluna_a2[coluna_a2 != '']
        
        print(f"✅ Arquivo 1: {len(coluna_a1)} registros válidos na coluna A")
        print(f"✅ Arquivo 2: {len(coluna_a2)} registros válidos na coluna A")
        print()
        
        # Converte para sets para facilitar comparação
        set1 = set(coluna_a1.unique())
        set2 = set(coluna_a2.unique())
        
        # Encontra as diferenças
        apenas_no_arquivo1 = set1 - set2  # Nomes que estão apenas no arquivo 1
        apenas_no_arquivo2 = set2 - set1  # Nomes que estão apenas no arquivo 2
        em_ambos = set1 & set2            # Nomes que estão em ambos
        
        # Exibe estatísticas
        print("📈 ESTATÍSTICAS DA COMPARAÇÃO:")
        print("-" * 40)
        print(f"Nomes únicos no Arquivo 1: {len(set1)}")
        print(f"Nomes únicos no Arquivo 2: {len(set2)}")
        print(f"Nomes em comum: {len(em_ambos)}")
        print(f"Nomes apenas no Arquivo 1: {len(apenas_no_arquivo1)}")
        print(f"Nomes apenas no Arquivo 2: {len(apenas_no_arquivo2)}")
        print()
        
        # Log dos nomes que estão apenas no arquivo 1
        if apenas_no_arquivo1:
            print("🔴 NOMES ENCONTRADOS APENAS NO ARQUIVO 1:")
            print("-" * 50)
            for i, nome in enumerate(sorted(apenas_no_arquivo1), 1):
                print(f"{i:3d}. {nome}")
            print()
        else:
            print("✅ Todos os nomes do Arquivo 1 também existem no Arquivo 2")
            print()
        
        # Log dos nomes que estão apenas no arquivo 2
        if apenas_no_arquivo2:
            print("🔵 NOMES ENCONTRADOS APENAS NO ARQUIVO 2:")
            print("-" * 50)
            for i, nome in enumerate(sorted(apenas_no_arquivo2), 1):
                print(f"{i:3d}. {nome}")
            print()
        else:
            print("✅ Todos os nomes do Arquivo 2 também existem no Arquivo 1")
            print()
        
        # Salva relatório em arquivo de texto na mesma pasta do script
        diretorio_script = Path(__file__).resolve().parent
        nome_relatorio = diretorio_script / f"relatorio_comparacao_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"

        with open(nome_relatorio, 'w', encoding='utf-8') as f:
            f.write("RELATÓRIO DE COMPARAÇÃO DE PLANILHAS EXCEL\n")
            f.write("="*60 + "\n")
            f.write(f"Data/Hora: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}\n")
            f.write(f"Arquivo 1: {arquivo1}\n")
            f.write(f"Arquivo 2: {arquivo2}\n\n")
            
            f.write("ESTATÍSTICAS:\n")
            f.write("-" * 20 + "\n")
            f.write(f"Nomes únicos no Arquivo 1: {len(set1)}\n")
            f.write(f"Nomes únicos no Arquivo 2: {len(set2)}\n")
            f.write(f"Nomes em comum: {len(em_ambos)}\n")
            f.write(f"Nomes apenas no Arquivo 1: {len(apenas_no_arquivo1)}\n")
            f.write(f"Nomes apenas no Arquivo 2: {len(apenas_no_arquivo2)}\n\n")
            
            if apenas_no_arquivo1:
                f.write("NOMES APENAS NO ARQUIVO 1:\n")
                f.write("-" * 30 + "\n")
                for nome in sorted(apenas_no_arquivo1):
                    f.write(f"- {nome}\n")
                f.write("\n")
            
            if apenas_no_arquivo2:
                f.write("NOMES APENAS NO ARQUIVO 2:\n")
                f.write("-" * 30 + "\n")
                for nome in sorted(apenas_no_arquivo2):
                    f.write(f"- {nome}\n")
                f.write("\n")
        
        print(f"💾 Relatório salvo em: {nome_relatorio}")
        print()
        print("="*60)
        print("COMPARAÇÃO CONCLUÍDA!")
        print("="*60)
        
    except FileNotFoundError as e:
        print(f"❌ ERRO: Arquivo não encontrado - {e}")
    except Exception as e:
        print(f"❌ ERRO: {str(e)}")

def main():
    """
    Função principal - permite entrada manual dos caminhos dos arquivos
    """
    print("COMPARADOR DE PLANILHAS EXCEL")
    print("="*40)
    print()
    
    # Solicita os caminhos dos arquivos
    messagebox.showinfo("Informação", "Escolha o primeiro arquivo para comparar.")
    arquivo1 = filedialog.askopenfilename(
    title="Selecione um Arquivo",
    filetypes=(("Planilhas Excel", "*.xlsx;*.xls"), ("Todos os Arquivos", "*.*"))
)

    if arquivo1:
        messagebox.showinfo("Sucesso", "Primeiro arquivo selecionado com sucesso!")
        print("Arquivo selecionado:", arquivo1)
    else:
        messagebox.showwarning("Aviso", "Nenhum arquivo selecionado. O programa será encerrado.")
        print("Nenhum arquivo selecionado.")
        return


    messagebox.showinfo("Informação", "Escolha o segundo arquivo para comparar.")
    arquivo2 = filedialog.askopenfilename(
    title="Selecione um Arquivo",
    filetypes=(("Planilhas Excel", "*.xlsx;*.xls"), ("Todos os Arquivos", "*.*"))
)
    
    if arquivo2:
        messagebox.showinfo("Sucesso", "Segundo arquivo selecionado com sucesso!")
        print("Arquivo selecionado:", arquivo2)
    else:
        messagebox.showwarning("Aviso", "Nenhum arquivo selecionado. O programa será encerrado.")
        print("Nenhum arquivo selecionado.")
        return
    
    # Opcionalmente solicita nomes das abas (sheets)
    sheet1 = "Table 1" #input("Nome da aba do primeiro arquivo (Enter para 'Sheet1'): ").strip()
    sheet2 = "Table 1" #input("Nome da aba do segundo arquivo (Enter para 'Sheet1'): ").strip()
    
    if not sheet1:
        sheet1 = 'Sheet1'
    if not sheet2:
        sheet2 = 'Sheet1'
    
    print()
    
    # Executa a comparação
    comparar_planilhas_excel(arquivo1, arquivo2, sheet1, sheet2)

# Exemplo de uso direto (descomente as linhas abaixo para teste)
"""
# Para testar diretamente com arquivos específicos:
arquivo1 = "planilha1.xlsx"
arquivo2 = "planilha2.xlsx"
comparar_planilhas_excel(arquivo1, arquivo2)
"""

if __name__ == "__main__":
    main()