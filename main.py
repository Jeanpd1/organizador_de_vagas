import sys
import pandas as pd
from datetime import datetime
import webbrowser

# Módulos necessários do PyQt6
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QGridLayout, QLabel, QLineEdit, QTextEdit, QPushButton,
    QTableWidget, QTableWidgetItem, QHeaderView, QGroupBox, QMessageBox,
    QFileDialog, QDateEdit, QDialog, QDialogButtonBox
)
from PyQt6.QtCore import QDate
from PyQt6.QtGui import QColor, QFont

# --- Janela de Diálogo para Adicionar e Editar Vagas ---
class AddEditDialog(QDialog):
    """
    Uma janela de diálogo separada para cadastrar ou editar os detalhes de uma vaga.
    """
    def __init__(self, vacancy_data=None, parent=None):
        super().__init__(parent)
        
        # Define o título da janela dependendo se está editando ou adicionando
        self.setWindowTitle("Editar Vaga" if vacancy_data else "Cadastrar Nova Vaga")
        self.setMinimumWidth(500)
        
        # Layouts e widgets do formulário
        layout = QVBoxLayout(self)
        self.source_input = QLineEdit()
        self.title_input = QLineEdit()
        self.company_input = QLineEdit()
        self.link_input = QLineEdit()
        self.post_date_input = QDateEdit(calendarPopup=True)
        self.apply_date_input = QDateEdit(calendarPopup=True)
        self.description_input = QTextEdit()
        
        form_layout = QGridLayout()
        form_layout.addWidget(QLabel("Local da Divulgação:"), 0, 0); form_layout.addWidget(self.source_input, 0, 1)
        form_layout.addWidget(QLabel("Nome da Vaga:"), 1, 0); form_layout.addWidget(self.title_input, 1, 1)
        form_layout.addWidget(QLabel("Nome da Empresa:"), 2, 0); form_layout.addWidget(self.company_input, 2, 1)
        form_layout.addWidget(QLabel("Link da Vaga:"), 3, 0); form_layout.addWidget(self.link_input, 3, 1)
        form_layout.addWidget(QLabel("Data da Postagem:"), 4, 0); form_layout.addWidget(self.post_date_input, 4, 1)
        form_layout.addWidget(QLabel("Data da Inscrição:"), 5, 0); form_layout.addWidget(self.apply_date_input, 5, 1)
        form_layout.addWidget(QLabel("Descrição:"), 6, 0); form_layout.addWidget(self.description_input, 6, 1)
        layout.addLayout(form_layout)

        # Botões padrão "OK" e "Cancelar"
        self.button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        self.button_box.accepted.connect(self.accept)
        self.button_box.rejected.connect(self.reject)
        layout.addWidget(self.button_box)

        # Se estiver no modo de edição, preenche o formulário com os dados existentes
        if vacancy_data:
            self.source_input.setText(vacancy_data.get("Local da Divulgação", ""))
            self.title_input.setText(vacancy_data.get("Nome da Vaga", ""))
            self.company_input.setText(vacancy_data.get("Nome da Empresa", ""))
            self.link_input.setText(vacancy_data.get("Link da Vaga", ""))
            self.description_input.setText(vacancy_data.get("Descrição", ""))
            post_date = QDate.fromString(vacancy_data.get("Data da Postagem", ""), "dd/MM/yyyy")
            apply_date = QDate.fromString(vacancy_data.get("Data da Inscrição", ""), "dd/MM/yyyy")
            self.post_date_input.setDate(post_date if post_date.isValid() else QDate.currentDate())
            self.apply_date_input.setDate(apply_date if apply_date.isValid() else QDate.currentDate())
        else: # Modo de cadastro
            self.post_date_input.setDate(QDate.currentDate())
            self.apply_date_input.setDate(QDate.currentDate())
            
    def get_data(self):
        """Retorna os dados preenchidos no formulário como um dicionário."""
        return {
            "Local da Divulgação": self.source_input.text(), "Nome da Vaga": self.title_input.text(),
            "Nome da Empresa": self.company_input.text(), "Descrição": self.description_input.toPlainText(),
            "Link da Vaga": self.link_input.text(), "Data da Postagem": self.post_date_input.date().toString("dd/MM/yyyy"),
            "Data da Inscrição": self.apply_date_input.date().toString("dd/MM/yyyy")
        }

# --- Janela Principal da Aplicação ---
class JobTrackerApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Monitor de Vagas de Emprego")
        self.setGeometry(100, 100, 1400, 800)
        self.data_file = "dados_vagas.xlsx"
        
        self.saved_columns = [
            "Local da Divulgação", "Nome da Vaga", "Nome da Empresa", 
            "Descrição", "Link da Vaga", "Data da Postagem", "Data da Inscrição",
            "Ultima_Verificacao"
        ]
        self.display_columns = self.saved_columns[:-1] + ["Aberta à", "Inscrito à", "Ação"]
        
        self.load_data()
        self.init_ui()
        self.check_reminders_on_startup()

    def init_ui(self):
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)

        menu_group = QGroupBox("Ações"); menu_layout = QHBoxLayout()
        self.add_button = QPushButton("➕ Cadastrar Vaga"); self.add_button.clicked.connect(self.open_add_dialog)
        self.edit_button = QPushButton("✏️ Editar Vaga"); self.edit_button.clicked.connect(self.open_edit_dialog)
        self.delete_button = QPushButton("❌ Excluir Vaga"); self.delete_button.clicked.connect(self.delete_vaga)
        self.toggle_status_button = QPushButton("📊 Mostrar/Ocultar Vagas"); self.toggle_status_button.clicked.connect(self.toggle_vagas_view)
        self.export_button = QPushButton("💾 Exportar Cópia"); self.export_button.clicked.connect(self.export_excel)
        menu_layout.addWidget(self.add_button); menu_layout.addWidget(self.edit_button)
        menu_layout.addWidget(self.delete_button); menu_layout.addWidget(self.toggle_status_button)
        menu_layout.addWidget(self.export_button)
        menu_group.setLayout(menu_layout)
        main_layout.addWidget(menu_group)

        self.status_group = QGroupBox("Status de Vagas"); status_layout = QVBoxLayout()
        self.table = QTableWidget(); self.table.setColumnCount(len(self.display_columns))
        self.table.setHorizontalHeaderLabels(self.display_columns)
        header = self.table.horizontalHeader(); header.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        header.setSectionsMovable(True)
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.table.cellDoubleClicked.connect(self.handle_link_double_click)
        status_layout.addWidget(self.table)
        self.status_group.setLayout(status_layout)
        main_layout.addWidget(self.status_group)
        self.status_group.hide()

    def find_rows_to_check(self):
        rows_to_notify = []
        today = datetime.now().date()
        for index, row in self.df.iterrows():
            try:
                apply_date = datetime.strptime(row["Data da Inscrição"], "%d/%m/%Y").date()
                last_check_date_str = row.get("Ultima_Verificacao", "")
                
                days_since_application = (today - apply_date).days
                
                if not last_check_date_str or pd.isna(last_check_date_str):
                    if days_since_application >= 3:
                        rows_to_notify.append(index)
                else:
                    last_check_date = datetime.strptime(str(last_check_date_str), "%d/%m/%Y").date()
                    days_since_last_check = (today - last_check_date).days
                    if days_since_last_check >= 3 and days_since_application >= 3:
                        rows_to_notify.append(index)
            except (ValueError, TypeError):
                continue
        return rows_to_notify
    
    def check_reminders_on_startup(self):
        self.rows_to_check = self.find_rows_to_check()
        if self.rows_to_check:
            QMessageBox.information(self, "Lembrete de Vagas", "Há vagas para você checar o retorno na plataforma.")

    def update_table(self):
        self.rows_to_check = self.find_rows_to_check()
        self.table.setRowCount(len(self.df))
        today = datetime.now()

        for i, row in self.df.iterrows():
            is_row_to_check = i in self.rows_to_check
            color = QColor("lightcoral") if is_row_to_check else QColor("white")

            for j, col_name in enumerate(self.saved_columns[:-1]):
                value = str(row.get(col_name, ""))
                item = QTableWidgetItem(value)
                item.setBackground(color)
                if col_name == "Link da Vaga" and ("http" in value or "www" in value):
                    font = QFont(); font.setUnderline(True); item.setFont(font)
                    item.setForeground(QColor("blue"))
                self.table.setItem(i, j, item)
            
            try:
                post_date = datetime.strptime(row["Data da Postagem"], "%d/%m/%Y")
                days_open_item = QTableWidgetItem(f"{(today - post_date).days} dias")
                days_open_item.setBackground(color)
                self.table.setItem(i, self.display_columns.index("Aberta à"), days_open_item)
            except: self.table.setItem(i, self.display_columns.index("Aberta à"), QTableWidgetItem("N/A"))
            
            try:
                apply_date = datetime.strptime(row["Data da Inscrição"], "%d/%m/%Y")
                days_applied_item = QTableWidgetItem(f"{(today - apply_date).days} dias")
                days_applied_item.setBackground(color)
                self.table.setItem(i, self.display_columns.index("Inscrito à"), days_applied_item)
            except: self.table.setItem(i, self.display_columns.index("Inscrito à"), QTableWidgetItem("N/A"))

            if is_row_to_check:
                verify_button = QPushButton("✔ Marcar como Verificado")
                verify_button.clicked.connect(lambda checked, r=i: self.mark_as_verified(r))
                self.table.setCellWidget(i, self.display_columns.index("Ação"), verify_button)
            else:
                action_item = QTableWidgetItem("")
                action_item.setBackground(color)
                self.table.setItem(i, self.display_columns.index("Ação"), action_item)

        self.table.resizeColumnsToContents()

    def mark_as_verified(self, row_index):
        today_str = datetime.now().strftime("%d/%m/%Y")
        self.df.loc[row_index, 'Ultima_Verificacao'] = today_str
        self.save_data()
        self.update_table()

    def load_data(self):
        try:
            self.df = pd.read_excel(self.data_file)
            if 'Ultima_Verificacao' not in self.df.columns:
                self.df['Ultima_Verificacao'] = ''
            self.df = self.df.astype(str).replace('nan', '')
        except FileNotFoundError:
            self.df = pd.DataFrame(columns=self.saved_columns)

    def save_data(self):
        try: self.df[self.saved_columns].to_excel(self.data_file, index=False)
        except Exception as e: QMessageBox.critical(self, "Erro de Salvamento", f"Não foi possível salvar os dados:\n{e}")

    def toggle_vagas_view(self):
        if self.status_group.isVisible(): self.status_group.hide()
        else: self.update_table(); self.status_group.show()

    def open_add_dialog(self):
        dialog = AddEditDialog(parent=self)
        if dialog.exec():
            new_data = dialog.get_data()
            if not new_data["Nome da Vaga"] or not new_data["Nome da Empresa"]:
                QMessageBox.warning(self, "Campos Vazios", "O Nome da Vaga e o Nome da Empresa são obrigatórios."); return
            new_df = pd.DataFrame([new_data]); self.df = pd.concat([self.df, new_df], ignore_index=True)
            self.save_data(); self.update_table()

    def open_edit_dialog(self):
        selected_row = self.table.currentRow()
        if selected_row < 0:
            QMessageBox.warning(self, "Nenhuma Vaga Selecionada", "Por favor, selecione uma vaga na tabela para editar."); return
        vacancy_data = self.df.iloc[selected_row].to_dict()
        dialog = AddEditDialog(vacancy_data=vacancy_data, parent=self)
        if dialog.exec():
            updated_data = dialog.get_data()
            for key, value in updated_data.items(): self.df.loc[selected_row, key] = value
            self.save_data(); self.update_table()

    def delete_vaga(self):
        selected_row = self.table.currentRow()
        if selected_row < 0:
            QMessageBox.warning(self, "Nenhuma Vaga Selecionada", "Por favor, selecione uma vaga na tabela para excluir."); return
        reply = QMessageBox.question(self, 'Confirmar Exclusão', 
                                     'Tem certeza que deseja excluir a vaga selecionada?', 
                                     QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, QMessageBox.StandardButton.No)
        if reply == QMessageBox.StandardButton.Yes:
            self.df.drop(selected_row, inplace=True); self.df.reset_index(drop=True, inplace=True)
            self.save_data(); self.update_table()
    
    def export_excel(self):
        if self.df.empty:
            QMessageBox.information(self, "Nenhum dado", "Não há vagas para exportar.")
            return
        
        path, _ = QFileDialog.getSaveFileName(self, "Salvar Cópia da Planilha", "minha_copia_vagas.xlsx", "Excel Files (*.xlsx)")
        
        if path:
            try:
                df_export = self.df.copy()
                columns_to_export = self.saved_columns[:-1]
                df_export = df_export[columns_to_export]

                with pd.ExcelWriter(path, engine='xlsxwriter') as writer:
                    df_export.to_excel(writer, sheet_name='Vagas', index=False, header=False, startrow=1)

                    workbook  = writer.book
                    worksheet = writer.sheets['Vagas']

                    header_format = workbook.add_format({
                        'bold': True, 'text_wrap': True, 'valign': 'top',
                        'fg_color': '#D7E4BC', 'border': 1 })
                    
                    for col_num, value in enumerate(df_export.columns.values):
                        worksheet.write(0, col_num, value, header_format)

                    for i, col in enumerate(df_export.columns):
                        column_len = df_export[col].astype(str).str.len().max()
                        column_len = max(column_len, len(col)) + 2
                        worksheet.set_column(i, i, column_len)

                    worksheet.autofilter(0, 0, len(df_export), len(df_export.columns) - 1)

                QMessageBox.information(self, "Sucesso", f"Cópia da planilha salva com sucesso em:\n{path}")

            except Exception as e:
                QMessageBox.critical(self, "Erro", f"Ocorreu um erro ao exportar o arquivo:\n{e}")

    def handle_link_double_click(self, row, column):
        column_title = self.display_columns[column]
        if column_title == "Link da Vaga":
            item = self.table.item(row, column)
            if item and item.text():
                url = item.text().strip()
                if url.startswith("www.") or url.startswith("http"):
                    if not url.startswith("http"): url = f"https://{url}"
                    try: webbrowser.open(url)
                    except Exception as e: QMessageBox.warning(self, "Erro", f"Não foi possível abrir o link:\n{e}")

# --- Ponto de Entrada da Aplicação ---
if __name__ == "__main__":
    app = QApplication(sys.argv)
    main_win = JobTrackerApp()
    main_win.show()
    sys.exit(app.exec())
