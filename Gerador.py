from main import Ui_Form
from PyQt6.QtWidgets import (
    QApplication, QWidget, QFileDialog, QMessageBox
)
from PyQt6.QtCore import QStringListModel
import xml.etree.ElementTree as ET
import pandas as pd
import os
import sys
from openpyxl.styles import Font, Border, Side, Alignment
from openpyxl.utils import get_column_letter


class Gerador(QWidget, Ui_Form):
    def __init__(self):
        super(Gerador, self).__init__()
        self.setupUi(self)
        self.setFixedWidth(543)
        self.setFixedHeight(662)
        # Conexões de botões
        self.pushButton.clicked.connect(self.importar_dados)
        self.pushButton_2.clicked.connect(self.gerar_dados)             # gera todos juntos
        self.pushButton_3.clicked.connect(self.gerar_dados_individual)  # gera separadamente
        self.pushButton_4.clicked.connect(self.limpar)

        # Variáveis de controle
        self.xml_files = []
        self.dados = []

        # Modelo da QListView
        self.model = QStringListModel()
        self.listView.setModel(self.model)

    def limpar(self):
        """Limpa os dados importados e a lista exibida"""
        self.xml_files = []
        self.dados = []
        self.model.setStringList([])
        self.listView.setModel(self.model)

    def importar_dados(self):
        """Abre diálogo para escolher arquivos XML"""
        files, _ = QFileDialog.getOpenFileNames(
            self,
            "Selecionar arquivos XML",
            "",
            "Arquivos XML (*.xml)"
        )
        if files:
            self.xml_files = files
            QMessageBox.information(
                self, "Importação", f"{len(files)} arquivo(s) XML selecionado(s)."
            )
            self.preencher()

    def preencher(self):
        """Lê os XMLs e mostra os produtos na QListView"""
        if not self.xml_files:
            QMessageBox.warning(self, "Aviso", "Nenhum arquivo XML foi selecionado.")
            return

        self.dados.clear()
        lista_exibicao = []

        ns = {"nfe": "http://www.portalfiscal.inf.br/nfe"}

        for file in self.xml_files:
            try:
                tree = ET.parse(file)
                root = tree.getroot()

                for det in root.findall(".//nfe:det", ns):
                    prod = det.find("nfe:prod", ns)
                    if prod is not None:
                        codigo = prod.findtext("nfe:cProd", default="", namespaces=ns)
                        descricao = prod.findtext("nfe:xProd", default="", namespaces=ns)
                        quantidade = prod.findtext("nfe:qCom", default="", namespaces=ns)

                        self.dados.append({
                            "Arquivo": os.path.basename(file),
                            "Código": codigo,
                            "Descrição": descricao,
                            "Quantidade": float(quantidade) if quantidade else 0
                        })

                        linha = f"{codigo} | {descricao} | {quantidade}"
                        lista_exibicao.append(linha)

            except Exception as e:
                QMessageBox.warning(self, "Erro ao ler XML", f"{file}\n\n{str(e)}")

        self.model.setStringList(lista_exibicao)
        self.listView.setModel(self.model)

    def aplicar_formatacao_excel(self, caminho_excel):
        """Aplica formatação ao arquivo Excel gerado"""
        from openpyxl import load_workbook

        wb = load_workbook(caminho_excel)
        ws = wb.active

        # Estilos
        bold_font = Font(bold=True, size=13)
        normal_font = Font(size=12)
        border = Border(
            left=Side(style="thin"),
            right=Side(style="thin"),
            top=Side(style="thin"),
            bottom=Side(style="thin")
        )

        # Centralizar cabeçalhos
        alignment_center = Alignment(horizontal="center", vertical="center")

        # Aplicar formatação no cabeçalho
        for cell in ws[1]:
            cell.font = bold_font
            cell.border = border
            cell.alignment = alignment_center

        # Aplicar bordas e fonte normal no restante
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.font = normal_font
                cell.border = border

        # Ajustar largura das colunas automaticamente
        for col in ws.columns:
            max_length = 0
            column = col[0].column
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = max_length + 2
            ws.column_dimensions[get_column_letter(column)].width = adjusted_width

        wb.save(caminho_excel)
        wb.close()

    def gerar_dados(self):
        """Gera um Excel com todos os XMLs combinados"""
        if not self.dados:
            QMessageBox.warning(self, "Aviso", "Nenhum dado para exportar.")
            return

        file, _ = QFileDialog.getSaveFileName(
            self,
            "Salvar planilha combinada",
            "",
            "Planilha Excel (*.xlsx)"
        )
        if file:
            try:
                df = pd.DataFrame(self.dados)
                df_grouped = df.groupby(["Código", "Descrição"], as_index=False)["Quantidade"].sum()
                soma_total = df_grouped["Quantidade"].sum()
                df_grouped.loc[len(df_grouped)] = ["Total", "", soma_total]
                df_grouped.to_excel(file, index=False)

                # Aplicar formatação
                self.aplicar_formatacao_excel(file)

                QMessageBox.information(self, "Exportação", f"Total gerado")
            except Exception as e:
                QMessageBox.critical(self, "Erro", f"Erro ao exportar: {str(e)}")

    def gerar_dados_individual(self):

        if not self.xml_files:
            QMessageBox.warning(self, "Aviso", "Nenhum XML importado.")
            return

        pasta, _ = QFileDialog.getSaveFileName(
            self,
            "Escolher local de salvamento base (a pasta será usada)",
            "",
            "Planilha Excel (*.xlsx)"
        )

        if not pasta:
            return

        pasta_base = os.path.dirname(pasta)
        ns = {"nfe": "http://www.portalfiscal.inf.br/nfe"}

        for file in self.xml_files:
            try:
                tree = ET.parse(file)
                root = tree.getroot()

                dados_xml = []
                for det in root.findall(".//nfe:det", ns):
                    prod = det.find("nfe:prod", ns)
                    if prod is not None:
                        fornecedor = root.findtext(".//nfe:emit/nfe:xNome", default="", namespaces=ns)
                        codigo = prod.findtext("nfe:cProd", default="", namespaces=ns)
                        descricao = prod.findtext("nfe:xProd", default="", namespaces=ns)
                        quantidade = prod.findtext("nfe:qCom", default="", namespaces=ns)
                        nota_fiscal = root.findtext(".//nfe:ide/nfe:nNF", default="", namespaces=ns)    

                        dados_xml.append({
                            "Código": codigo,
                            "Nota Fiscal": nota_fiscal,
                            "Descrição": descricao,
                            "Quantidade": float(quantidade) if quantidade else 0
                        })

                if not dados_xml:
                    continue

                caminho_saida = os.path.join(pasta_base, f"{nota_fiscal}.xlsx")
                soma = sum(item["Quantidade"] for item in dados_xml)

                df = pd.DataFrame(dados_xml)
                # Adicionar titulo do fornecedor    
                
                # Adicionar linha de total
                df.loc[len(df)] = ["Total", "", "", soma]   
        
                df.to_excel(caminho_saida, index=False)

                # Aplicar formatação
                self.aplicar_formatacao_excel(caminho_saida)

            except Exception as e:
                QMessageBox.warning(self, "Erro ao gerar ", f"{file}\n\n{str(e)}")

        QMessageBox.information(self, "Exportação", f"Arquivos individuais exportados ")


if __name__ == "__main__":
    app = QApplication(sys.argv)
    gerador = Gerador()
    gerador.show()
    sys.exit(app.exec())
