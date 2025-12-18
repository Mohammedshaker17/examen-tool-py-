import sys
from datetime import datetime
from PyQt5.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                             QLabel, QLineEdit, QPushButton, QMessageBox, QFileDialog)
from PyQt5.QtCore import Qt
from docx import Document

class ExamenformulierApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.initUI()
        
    def initUI(self):
        self.setWindowTitle('Examenformulier Generator')
        self.setGeometry(100, 100, 500, 700)
        
        # Central widget
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        
        # Layout
        layout = QVBoxLayout()
        layout.setSpacing(10)
        
        # Titel
        title = QLabel('Examenformulier Generator')
        title.setStyleSheet('font-size: 20px; font-weight: bold; margin-bottom: 10px;')
        layout.addWidget(title)
        
        # Velden
        self.fields = {}
        
        field_labels = [
            ('naam_student', 'Naam student *', True),
            ('studenten_nummer', 'Studentnummer *', True),
            ('opleiding', 'Opleiding *', True),
            ('code_opleiding', 'Code opleiding', False),
            ('niveau', 'Niveau', False),
            ('cohort', 'Cohort', False),
            ('toetsen_code', 'Toetscode', False),
            ('toets_naam', 'Toetsnaam', False),
            ('resultaat', 'Resultaat', False),
            ('datum', 'Datum', False),
            ('naam_docent', 'Naam docent', False),
            ('handtekening', 'Handtekening', False),
        ]
        
        for field_name, label_text, required in field_labels:
            label = QLabel(label_text)
            label.setStyleSheet('font-weight: bold;')
            layout.addWidget(label)
            
            line_edit = QLineEdit()
            
            # Standaard datum
            if field_name == 'datum':
                line_edit.setText(datetime.now().strftime('%d-%m-%Y'))
            
            self.fields[field_name] = line_edit
            layout.addWidget(line_edit)
        
        # Genereer button
        generate_btn = QPushButton('Genereer Document')
        generate_btn.setStyleSheet('''
            QPushButton {
                background-color: black;
                color: white;
                padding: 10px;
                font-size: 14px;
                font-weight: bold;
                border: none;
            }
            QPushButton:hover {
                background-color: #333;
            }
        ''')
        generate_btn.clicked.connect(self.generate_document)
        layout.addWidget(generate_btn)
        
        layout.addStretch()
        central_widget.setLayout(layout)
    
    def generate_document(self):
        # Validatie
        if not self.fields['naam_student'].text():
            QMessageBox.warning(self, 'Fout', 'Naam student is verplicht!')
            return
        if not self.fields['studenten_nummer'].text():
            QMessageBox.warning(self, 'Fout', 'Studentnummer is verplicht!')
            return
        if not self.fields['opleiding'].text():
            QMessageBox.warning(self, 'Fout', 'Opleiding is verplicht!')
            return
        
        # Template laden
        try:
            doc = Document('examenformulier.docx')
        except FileNotFoundError:
            QMessageBox.critical(self, 'Fout', 
                'Template bestand "examenformulier.docx" niet gevonden!\n\n'
                'Zorg dat het bestand in dezelfde map staat als dit programma.')
            return
        
        # Placeholders vervangen
        replacements = {}
        for field_name, line_edit in self.fields.items():
            replacements[field_name] = line_edit.text()
        
        # Door alle paragrafen
        for paragraph in doc.paragraphs:
            for key, value in replacements.items():
                placeholder = '${' + key + '}'
                if placeholder in paragraph.text:
                    for run in paragraph.runs:
                        if placeholder in run.text:
                            run.text = run.text.replace(placeholder, value)
        
        # Door alle tabellen
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        for key, value in replacements.items():
                            placeholder = '${' + key + '}'
                            if placeholder in paragraph.text:
                                for run in paragraph.runs:
                                    if placeholder in run.text:
                                        run.text = run.text.replace(placeholder, value)
        
        # Opslaan dialoog
        naam = self.fields['naam_student'].text().replace(' ', '_')
        default_filename = f'examenformulier_{naam}_{datetime.now().strftime("%Y%m%d")}.docx'
        
        filename, _ = QFileDialog.getSaveFileName(
            self, 
            'Document opslaan',
            default_filename,
            'Word Document (*.docx)'
        )
        
        if filename:
            doc.save(filename)
            QMessageBox.information(self, 'Succes', 
                f'Document succesvol opgeslagen!\n\n{filename}')

if __name__ == '__main__':
    app = QApplication(sys.argv)
    window = ExamenformulierApp()
    window.show()
    sys.exit(app.exec_())