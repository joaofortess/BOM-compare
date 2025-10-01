import os
import webbrowser
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter import filedialog
from tkinter import simpledialog
import pandas as pd
from datetime import datetime
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import inch
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side

class BOMsreporter:
    def __init__(self):

        self.define_dictionaries()

        root = tk.Tk()
        root.title("BOMCompare")
        root.geometry("600x400")
        root.resizable(False, False)

        # Centralizar a janela na tela Tkinder
        screen_width = root.winfo_screenwidth()
        screen_height = root.winfo_screenheight()
        window_width = 500
        window_height = 310
        x = (screen_width - window_width) // 2
        y = (screen_height - window_height) // 2
        root.geometry(f"{window_width}x{window_height}+{x}+{y}")

        botton_bom1 = tk.Button(root, text='Selecionar 1ª BOM', command=self.select_bom1_file)
        botton_bom1.pack(pady=25)

        botton_bom2 = tk.Button(root, text='Selecionar 2ª BOM', command=self.select_bom2_file)
        botton_bom2.pack(pady=25)
        
        self.botton_format_report = tk.StringVar()
        self.botton_format_report = ttk.Combobox(root, textvariable=self.botton_format_report)
        self.botton_format_report['values'] = ['Excel', 'PDF']
        self.botton_format_report.pack(pady=15)

        # Criado para exibir o resultado da geração do relatório
        self.result_label = tk.Label(root)
        self.result_label.pack(pady=10)


        botton_generate_report = tk.Button(root, text='Gerar relatório', command = self.execute)
        botton_generate_report.pack(pady=15)

        botton_help = tk.Button(root, text='Ajuda', command=self.help_msg)
        botton_help.pack(padx=5, pady=5)
        botton_help.place(x=window_width -50, y=window_height-27, anchor="se")

        # Inicializar as variáveis self.bom1 e self.bom2 como listas vazias
        self.bom1 = []
        self.bom2 = []


        # Adicionar coluna "Origem" aos DataFrames
        self.df_bom1 = pd.DataFrame()
        self.df_bom2 = pd.DataFrame()
        
        root.mainloop()

    def define_dictionaries(self):

        self.WS_dictionary = {
            "BLD1_WS11": "WS11 - Plataforma",
            "BLD1_WS12": "WS12 - Linha Principal",
            "BLD1_WS12A": "WS12A - Estuf. Cabines",
            "BLD1_WS13": "WS13 - Acabamento",
            "BLD1_WS226": "WS226 - Compressor",
            "BLD2_WS22B": "WS22B - Compressor",
            "BLD2_WS22C": "WS22C - Truque",
            "BLD3_VPI": "WS36_B3 - VPI/Acabamento",
            "BLD3_WS31": "WS31_B3 - Centro Usinagem",
            "BLD3_WS34": "WS34_B3 - Fabricação Carcaça",
            "BLD3_WS34A": "WS34_B3 - Bobina GY",
            "BLD3_WS37": "WS37_B3 - Balanc Acab Arm",
            "BLD3_WS38": "WS38_B3 - Mont. Motor DC",
            "BLD3_WS70": "WS70_B3 - Mont. Motor AC",
            "BLD3_WS71": "WS71_B3 - Estator AC",
            "BLD3_WS71A": "WS71A_B3 - Bobina Estator AC",
            "BLD3_WS72": "WS72_B3 - Rotor AC",
            "BLD3_WS73": "WS73_B3 - Rodeiro",
            "BLD4_WS40": "WS40 - Pintura Loco",
            "BLD4_WS42": "WS42 - Fab. de Cabines",
            "BLD4_WS50": "WS50 - Teste Final",
            "BLD5_WS-55": "WS55 / Chicotes",
            "FGI": "FGI",
            "METALFISA": "METALFISA",
            "OVP_FAB": "OVP",
            "MFG": "MFG - ANALISAR"}
        
        return 

    def select_bom1_file(self):
        try:   
            self.bom1 = filedialog.askopenfilenames(filetypes=[("xlsx files", "*.xlsx")])
            
            if self.bom1:
                if isinstance(self.bom1, tuple):
                    # Caso seja uma tupla, obter o primeiro elemento
                    file_path = self.bom1[0]
                else:
                    # Caso seja uma string, usar diretamente
                    file_path = self.bom1

                file_name = os.path.basename(file_path)
                self.result_label.config(text=f'Arquivo "{file_name}" selecionado')

                # Solicitar o nome do cliente
                root = tk.Tk()
                root.withdraw()
                self.client_name_1 = simpledialog.askstring("Nome", "Digite o nome da planilha:")
                root.destroy()

                if self.client_name_1:
                    # Carregar o arquivo selecionado em um DataFrame
                    self.df_bom1 = pd.read_excel(file_path)

                    # Adicionar a coluna "Cliente" ao DataFrame
                    self.df_bom1['Cliente'] = self.client_name_1
                else:
                    messagebox.showwarning("Aviso", "Nenhum nome da planilha foi fornecido.")
            else:    
                self.result_label.config(text='Nenhum arquivo selecionado')
        
        except PermissionError:
            messagebox.showerror("Erro", "O arquivo selecionado está sendo usado por outro processo. Feche-o e tente novamente.")
            return

    def select_bom2_file(self):
        try:
            self.bom2 = filedialog.askopenfilenames(filetypes=[("xlsx files", "*.xlsx")])
            
            if self.bom2:
                if isinstance(self.bom2, tuple):
                    # Caso seja uma tupla, obter o primeiro elemento
                    file_path = self.bom2[0]
                else:
                    # Caso seja uma string, usar diretamente
                    file_path = self.bom2

                file_name = os.path.basename(file_path)
                self.result_label.config(text=f'Arquivo "{file_name}" selecionado')

                # Solicitar o nome do cliente
                root = tk.Tk()
                root.withdraw()
                self.client_name_2 = simpledialog.askstring("Nome", "Digite o nome da planilha:")
                root.destroy()

                if self.client_name_2:
                    # Carregar o arquivo selecionado em um DataFrame
                    self.df_bom2 = pd.read_excel(file_path)

                    # Adicionar a coluna "Cliente" ao DataFrame
                    self.df_bom2['Cliente'] = self.client_name_2
                else:
                    messagebox.showwarning("Aviso", "Nenhum nome da planilha foi fornecido.")
            else:    
                self.result_label.config(text='Nenhum arquivo selecionado')
        
        except PermissionError:
            messagebox.showerror("Erro", "O arquivo selecionado está sendo usado por outro processo. Feche-o e tente novamente.")
            return
    
    def check_files_selected(self):
        
        if not self.bom1 and not self.bom2 and not self.botton_format_report.get():
            messagebox.showwarning("Aviso", "Você precisa selecionar os arquivos das BOMs e o formato do relatório antes de gerar o relatório.")
            return False
        elif not self.bom1 and not self.bom2:
            messagebox.showwarning("Aviso", "Você precisa selecionar os arquivos das BOMs antes de gerar o relatório.")
            return False
        elif not self.bom1:
            messagebox.showwarning("Aviso", "Você precisa selecionar o arquivo da 1ª BOM antes de gerar o relatório.")
            return False
        elif not self.bom2:
            messagebox.showwarning("Aviso", "Você precisa selecionar o arquivo da 2ª BOM antes de gerar o relatório.")
            return False
        elif not self.botton_format_report.get():
            messagebox.showwarning("Aviso", "Você precisa selecionar o formato do relatório antes de gerá-lo.")
            return False
        else:
            return True

    def validate_dataframes(self):
        # Verificar se os DataFrames foram carregados corretamente
        if self.df_bom1.empty or self.df_bom2.empty:
            messagebox.showerror("Erro", "Não foi possível carregar os arquivos de BOM. Verifique se os arquivos estão corretos.")
            return False

        # Verificar se as colunas esperadas estão presentes nos DataFrames
        expected_columns = ['PARENT (DRS)', 'Item', 'Extended Quantity', 'Subinventory', 'Locator']
        for df, name in [(self.df_bom1, 'BOM1'), (self.df_bom2, 'BOM2')]:
            missing_columns = [col for col in expected_columns if col not in df.columns]
            if missing_columns:
                messagebox.showerror("Erro", f"O arquivo da {name} não possui as colunas esperadas: {', '.join(missing_columns)}.                               Favor selecionar novamente.")
                return False

        return True

    def read_files(self):
        required_columns = ['PARENT (DRS)', 'Item', 'Extended Quantity', 'Subinventory','Locator']
        
        try:
            self.df_bom2 = pd.read_excel(self.bom2[0], usecols=required_columns)
            self.df_bom1 = pd.read_excel(self.bom1[0], usecols=required_columns)
        except ValueError as e:
            messagebox.showerror("Erro", f"Erro ao ler os arquivos: {e}")
            return

        # Adicionar coluna "Cliente" aos DataFrames
        self.df_bom1['Cliente'] = self.client_name_1
        self.df_bom2['Cliente'] = self.client_name_2
        return 

    def rename_data_columns(self):
        try:
            self.df_bom2.rename(columns={'PARENT (DRS)':'Parent','Item':'Component','Extended Quantity':'Qtd','Subinventory':'Factory location'}, inplace=True)
            self.df_bom1.rename(columns={'PARENT (DRS)':'Parent','Item':'Component','Extended Quantity':'Qtd','Subinventory':'Factory location'}, inplace=True)
        except (AttributeError, KeyError) as e:
            text_help = f"Erro ao renomear as colunas: {e}. Excluir colunas vazias da planilha"
            tk.messagebox.showinfo("Erro", text_help)
        return
    
    def change_values_columns(self):
        self.df_bom2['Factory location'] = self.df_bom2['Factory location'].map(self.WS_dictionary).fillna('N/A')
        self.df_bom1['Factory location'] = self.df_bom1['Factory location'].map(self.WS_dictionary).fillna('N/A')
        return

    def df_logica(self):
        # Combinar as BOM1 com a BOM2
        self.df_boms_completo = pd.concat([self.df_bom2,self.df_bom1])

         # Remover todas as linhas duplicadas
        self.df_boms_completo = self.df_boms_completo.drop_duplicates(subset=['Parent','Component', 'Qtd', 'Factory location', 'Locator'], keep=False)

        # Manter todas as colunas no DataFrame final
        self.df_boms_completo = self.df_boms_completo[['Parent','Component', 'Qtd', 'Factory location', 'Locator', 'Cliente']]
        
        return
   
    def generate_excel(self):
        self.excel_file = f"Divergências entre BOM's_{datetime.now().strftime("%d-%m-%Y_(%H-%M)")}.xlsx"
                
        if not self.df_boms_completo.empty:
            # Selecionar as colunas desejadas
            desired_columns = ['Parent', 'Component', 'Qtd', 'Factory location', 'Locator', 'Cliente']
            self.df_excel = self.df_boms_completo[desired_columns]

            # Redefinir o índice do DataFrame
            self.df_excel = self.df_excel.reset_index(drop=True)

            # Agrupar as linhas com valores iguais, exceto a coluna "Locator"
            self.df_excel = self.df_excel.sort_values(['Parent', 'Component', 'Qtd', 'Factory location', 'Cliente', 'Locator'])
            self.df_excel = self.df_excel.reset_index(drop=True)

            # Obter o comprimento do DataFrame
            num_rows = len(self.df_excel)

            # Salvar o dataframe em um arquivo Excel
            with pd.ExcelWriter(self.excel_file, engine='xlsxwriter') as writer:
                # Criar a folha antes de tentar acessá-la
                writer.book.add_worksheet("Divergências entre BOM's")
                worksheet = writer.sheets["Divergências entre BOM's"]

                # Escrever o dataframe na folha
                self.df_excel.to_excel(writer, index=True, index_label='ID', sheet_name="Divergências entre BOM's")

    def generate_pdf(self):
        self.pdf_file = SimpleDocTemplate(f"Divergências entre BOM's_{datetime.now().strftime("%d-%m-%Y")}.pdf", pagesize=letter)
        self.elements = []

        if not self.df_boms_completo.empty:
            self.elements.append(Paragraph("Relatório de Divergências entre BOM's", getSampleStyleSheet()['Heading2']))
            self.elements.append(Paragraph(f'Gerado em: {datetime.now().strftime("%d/%m/%Y %H:%M:%S")}', getSampleStyleSheet()['BodyText']))
            self.elements.append(Paragraph('As seguintes alterações foram encontradas:', getSampleStyleSheet()['BodyText']))

            num_alteracoes = len(self.df_boms_completo)
            self.elements.append(Paragraph(f'Foram encontradas {num_alteracoes} alterações.', getSampleStyleSheet()['BodyText']))

            self.elements.append(Paragraph('', getSampleStyleSheet()['BodyText']))  # Adiciona um espaçamento
            self.elements.append(Paragraph('', getSampleStyleSheet()['BodyText']))  # Adiciona um espaçamento

            # Selecionar as colunas desejadas
            desired_columns = ['Parent','Component', 'Qtd', 'Factory location','Locator','Cliente']
            data = [['ID'] + desired_columns]  # Adiciona a coluna 'Índice' ao cabeçalho

            # Ordenar o dataframe pelo índice da linha, do menor para o maior
            self.df_boms_completo = self.df_boms_completo.sort_index()

            for index, row in self.df_boms_completo.iterrows():
                row_data = [index] + [row[col] for col in desired_columns]
                data.append(row_data)
            
            # Definir tamanho das colunas
            col_widths = [0.4*inch, 1.9*inch, 1.9*inch, 0.4*inch, 1.5*inch,1.7*inch,0.6*inch]

            self.table = Table(data, colWidths=col_widths)
            table_style = TableStyle([('BACKGROUND', (0,0), (-1,0), colors.grey),
                                    ('TEXTCOLOR', (0,0), (-1,0), colors.whitesmoke),
                                    ('ALIGN', (0,0), (-1,-1), 'CENTER'),
                                    ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
                                    ('FONTSIZE', (0,0), (-1,0), 12),
                                    ('BOTTOMPADDING', (0,0), (-1,0), 8),
                                    ('BACKGROUND', (0,1), (-1,-1), colors.beige),
                                    ('GRID', (0,0), (-1,-1), 1, colors.black)])
            self.table.setStyle(table_style)
            self.elements.append(self.table)
        
        self.pdf_file.build(self.elements)

    def generate_report(self):
        self.report_format = self.botton_format_report.get()
    
        if not self.df_boms_completo.empty:
            if self.report_format == "PDF":
                self.generate_pdf()
            elif self.report_format == "Excel":
                self.generate_excel()

            if self.report_format == "PDF":
                self.result_label.config(text="O relatório em formato PDF foi gerado com sucesso!")
                self.result_label.pack(pady=15)
            elif self.report_format == "Excel":
                self.result_label.config(text="O relatório em formato Excel foi gerado com sucesso!")
                self.result_label.pack(pady=15)
        else:
            tk.messagebox.showinfo("Sem Alterações", "Não aconteceram alterações entre as BOMs.")
            self.result_label.pack()
        return

    def help_msg(self):
        text_help = """
        Desenvolvido por João Eduardo Fortes em parceria com 
        o Time de Inovação Wabtec.
        
        Ferramenta para fazer a comparação e analisar as
        divergências de duas listas de materiais. 
                Exemplo (BOM MRS X BOM RUMO)

                Última atualização em Outubro/2024.
                Para mais informações, acesse:
                https://wabtec.sharepoint.com/:w:/s/LeanTeam/EVx3KiCoFVxDo2sN4rjcDfUBT1VISoaoOa5xkCqesDnJlQ?e=AsPlCP

            """
        tk.messagebox.showinfo("Help", text_help)
        webbrowser.open("https://wabtec.sharepoint.com/:w:/s/LeanTeam/EVx3KiCoFVxDo2sN4rjcDfUBT1VISoaoOa5xkCqesDnJlQ?e=AsPlCP")

    def execute(self):
        if self.check_files_selected():    
            if self.validate_dataframes():
                self.read_files()
                self.rename_data_columns()
                self.change_values_columns()
                self.df_logica()
                self.generate_report()

if __name__ == "__main__":
    app = BOMsreporter()
