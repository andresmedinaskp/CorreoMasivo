import sys
import time
import json
import os
import random
import smtplib
import base64
from datetime import datetime
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email import encoders
from threading import Event

from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QLineEdit, QPushButton, QSpinBox, QTimeEdit, QTextEdit,
    QFileDialog, QTableWidget, QTableWidgetItem, QHeaderView,
    QGroupBox, QProgressBar, QMessageBox, QComboBox, QTabWidget,
    QCheckBox, QToolBar, QColorDialog, QFontComboBox, QListWidget,
    QListWidgetItem, QDialog, QStackedWidget, QInputDialog, QAction
)
from PyQt5.QtCore import Qt, QThread, pyqtSignal, QTime
from PyQt5.QtGui import QTextCharFormat, QFont, QColor
from openpyxl import load_workbook

try:
    from instrucciones import crear_pestana_instrucciones
    INSTRUCCIONES_DISPONIBLE = True
except ImportError:
    INSTRUCCIONES_DISPONIBLE = False
    print("[ADVERTENCIA] No se encontró 'instrucciones.py'. La pestaña de instrucciones no estará disponible.")

# Después de los otros imports
try:
    from licencia import verificar_licencia_global
    LICENCIA_DISPONIBLE = True
except ImportError:
    LICENCIA_DISPONIBLE = False
    print("[ADVERTENCIA] Módulo 'licencia.py' no encontrado. La verificación de licencia no está disponible.")
# ------------------------- CONFIGURACIÓN POR DEFECTO -------------------------
CONFIG_FILE = "config.json"
DEFAULT_CONFIG = {
    "email": "",
    "password": "",
    "smtp_server": "smtp.gmail.com",
    "smtp_port": 587,
    "smtp_security": "TLS",
    "daily_limit": 400,
    "start_time": "09:00",
    "last_excel": "",
    "subject_mode": "multiple",
    "subject_single": "Cumpla la Resolución 2275 de 2023 antes de las fechas límite",
    "subjects_list": [
        "Cumpla la Resolución 2275 de 2023 antes de las fechas límite",
        "Asesoría experta para la implementación de RIPS en formato JSON en su IPS",
        "Evite sanciones: Adaptación a la Resolución 2275 de 2023",
        "Soporte técnico y normativo para la implementación RIPS en formato JSON– Resolución 2275",
        "Transición segura a los nuevos RIPS en formato JSON – Resolución 2275 de 2023",
        "Acompañamiento integral en la adopción del nuevo estándar RIPS en formato JSON"
    ],
    "html_body": """<p>Cordial saludo,</p>
<p>Me permito enviar este mensaje con el fin de ofrecer mis servicios como asesor especializado...</p>""",
    "attachments": []
}

# ------------------------- WORKER (envío de correos) -------------------------
class EmailSenderWorker(QThread):
    log_signal = pyqtSignal(str)
    progress_signal = pyqtSignal(int, int)
    finished_signal = pyqtSignal()
    error_signal = pyqtSignal(str)

    def __init__(self, excel_path, email_from, password, smtp_server, smtp_port, smtp_security,
                 daily_limit, start_time, subject_mode, subject_single, subjects_list, html_body, attachments):
        super().__init__()
        self.excel_path = excel_path
        self.email_from = email_from
        self.password = password
        self.smtp_server = smtp_server
        self.smtp_port = smtp_port
        self.smtp_security = smtp_security
        self.daily_limit = daily_limit
        self.start_time = start_time
        self.subject_mode = subject_mode
        self.subject_single = subject_single
        self.subjects_list = subjects_list
        self.html_body = html_body
        self.attachments = attachments
        self._stop_event = Event()
        self._pause_event = Event()
        self._pause_event.set()

    def stop(self):
        self._stop_event.set()

    def pause(self):
        self._pause_event.clear()

    def resume(self):
        self._pause_event.set()

    def run(self):
        # Esperar hora de inicio
        if self.start_time:
            now = QTime.currentTime()
            if self.start_time > now:
                wait_seconds = now.secsTo(self.start_time)
                self.log_signal.emit(f"🕒 Esperando hasta las {self.start_time.toString()} para comenzar...")
                for _ in range(wait_seconds):
                    if self._stop_event.is_set():
                        self.log_signal.emit("⏹️ Envío cancelado antes de comenzar.")
                        self.finished_signal.emit()
                        return
                    time.sleep(1)

        # Cargar Excel
        try:
            self.log_signal.emit("📂 Leyendo archivo Excel...")
            wb = load_workbook(self.excel_path, data_only=True, read_only=True)
            ws = wb.active
        except Exception as e:
            self.error_signal.emit(f"Error al abrir Excel: {e}")
            self.finished_signal.emit()
            return

        hoy_str = datetime.now().strftime("%Y-%m-%d")
        enviados_hoy = 0
        pendientes = []
        # Detectar si hay encabezado
        first_cell = ws.cell(row=1, column=1).value
        start_row = 2 if first_cell and "correo" in str(first_cell).lower() else 1
        self.log_signal.emit(f"🔍 Filas a revisar desde {start_row} hasta {ws.max_row}")
        for row in range(start_row, ws.max_row + 1):
            correo = ws.cell(row=row, column=1).value
            if not correo:
                continue
            estado = ws.cell(row=row, column=2).value if ws.max_column >= 2 else None
            fecha = ws.cell(row=row, column=3).value if ws.max_column >= 3 else None
            if estado == "ENVIADO" and fecha and hoy_str in str(fecha):
                enviados_hoy += 1
            if estado != "ENVIADO":
                pendientes.append((correo, row))

        envios_permitidos = max(0, self.daily_limit - enviados_hoy)
        if envios_permitidos == 0:
            self.log_signal.emit("⚠️ Límite diario ya alcanzado. No se enviarán más correos hoy.")
            self.finished_signal.emit()
            return

        if not pendientes:
            self.log_signal.emit("✅ No hay correos pendientes para enviar.")
            self.finished_signal.emit()
            return

        lista_enviar = pendientes[:envios_permitidos]
        total = len(lista_enviar)
        self.log_signal.emit(f"📋 Se enviarán {total} correos (límite diario: {self.daily_limit}, ya enviados hoy: {enviados_hoy})")

        # Preparar lista de asuntos
        if self.subject_mode == "single":
            asuntos_lista = [self.subject_single] * total
        else:
            asuntos_lista = [random.choice(self.subjects_list) for _ in range(total)]

        enviados = 0
        for idx, (correo, row) in enumerate(lista_enviar, 1):
            if self._stop_event.is_set():
                self.log_signal.emit("⏹️ Envío detenido por el usuario.")
                break

            while not self._pause_event.is_set():
                if self._stop_event.is_set():
                    break
                time.sleep(0.5)
            if self._stop_event.is_set():
                break

            try:
                asunto = asuntos_lista[idx-1]
                msg = MIMEMultipart()
                msg["Subject"] = asunto
                msg["From"] = self.email_from
                msg["To"] = correo
                msg.attach(MIMEText(self.html_body, "html"))

                for file_path in self.attachments:
                    if os.path.exists(file_path):
                        with open(file_path, "rb") as f:
                            part = MIMEBase("application", "octet-stream")
                            part.set_payload(f.read())
                            encoders.encode_base64(part)
                            part.add_header(
                                "Content-Disposition",
                                f"attachment; filename={os.path.basename(file_path)}"
                            )
                            msg.attach(part)

                # Conexión SMTP
                if self.smtp_security == "SSL":
                    server = smtplib.SMTP_SSL(self.smtp_server, self.smtp_port)
                else:
                    server = smtplib.SMTP(self.smtp_server, self.smtp_port)
                    server.starttls()
                server.login(self.email_from, self.password)
                server.send_message(msg)
                server.quit()

                # Marcar como enviado
                wb = load_workbook(self.excel_path)
                ws = wb.active
                ws.cell(row=row, column=2).value = "ENVIADO"
                ws.cell(row=row, column=3).value = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                wb.save(self.excel_path)

                enviados += 1
                self.log_signal.emit(f"✅ [{enviados}/{total}] Enviado a {correo} | Asunto: {asunto}")
                self.progress_signal.emit(enviados, total)
                time.sleep(5)
            except Exception as e:
                self.log_signal.emit(f"❌ [{idx}/{total}] Error a {correo}: {e}")
                self.error_signal.emit(str(e))
                time.sleep(2)

        self.log_signal.emit(f"🏁 Proceso finalizado. Enviados: {enviados} de {total}")
        self.finished_signal.emit()


# ------------------------- VENTANA PRINCIPAL -------------------------
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        print("[DEBUG] Iniciando ventana principal")
        self.setWindowTitle("Envío Masivo de Correos")
        self.setMinimumSize(1200, 800)

        self.worker = None
        self.config = self.load_config()
        self.attachments_list = []

        # Configurar editor enriquecido primero
        self.setup_rich_text_editor()
        print("[DEBUG] Editor enriquecido configurado")

        # Construir interfaz
        self.init_ui()
        print("[DEBUG] Interfaz construida")

        # Aplicar configuración guardada (sin cargar Excel automáticamente para evitar bloqueos)
        self.apply_config_to_ui()
        print("[DEBUG] Configuración aplicada")

    def load_config(self):
        print("[DEBUG] Cargando configuración desde", CONFIG_FILE)
        if os.path.exists(CONFIG_FILE):
            with open(CONFIG_FILE, "r") as f:
                return json.load(f)
        return DEFAULT_CONFIG.copy()

    def save_config(self):
        self.config["email"] = self.txt_email.text().strip()
        self.config["password"] = self.txt_password.text().strip()
        self.config["smtp_server"] = self.txt_smtp_server.text().strip()
        self.config["smtp_port"] = self.spin_smtp_port.value()
        self.config["smtp_security"] = self.combo_smtp_security.currentText()
        self.config["daily_limit"] = self.spin_limit.value()
        self.config["start_time"] = self.time_start.time().toString("HH:mm")
        self.config["last_excel"] = self.txt_excel.text().strip()
        self.config["subject_mode"] = self.combo_subject_mode.currentData()
        self.config["subject_single"] = self.txt_subject_single.text().strip()
        subjects_text = self.txt_subjects_list.toPlainText().strip()
        self.config["subjects_list"] = [s.strip() for s in subjects_text.split(";") if s.strip()]
        if self.check_html_mode.isChecked():
            html = self.html_editor_advanced.toPlainText()
        else:
            html = self.html_editor_rich.toHtml()
        self.config["html_body"] = html
        self.config["attachments"] = self.attachments_list
        with open(CONFIG_FILE, "w") as f:
            json.dump(self.config, f, indent=4)
        QMessageBox.information(self, "Configuración", "Configuración guardada correctamente.")

    def apply_config_to_ui(self):
        print("[DEBUG] Aplicando configuración a la UI")
        self.txt_email.setText(self.config.get("email", ""))
        self.txt_password.setText(self.config.get("password", ""))
        self.txt_smtp_server.setText(self.config.get("smtp_server", "smtp.gmail.com"))
        self.spin_smtp_port.setValue(self.config.get("smtp_port", 587))
        idx = self.combo_smtp_security.findText(self.config.get("smtp_security", "TLS"))
        if idx >= 0:
            self.combo_smtp_security.setCurrentIndex(idx)
        self.spin_limit.setValue(self.config.get("daily_limit", 400))
        if self.config.get("start_time"):
            self.time_start.setTime(QTime.fromString(self.config["start_time"], "HH:mm"))
        if self.config.get("last_excel") and os.path.exists(self.config["last_excel"]):
            self.txt_excel.setText(self.config["last_excel"])
            # No cargar automáticamente para evitar bloqueos
        mode = self.config.get("subject_mode", "multiple")
        idx_mode = self.combo_subject_mode.findData(mode)
        if idx_mode >= 0:
            self.combo_subject_mode.setCurrentIndex(idx_mode)
        self.txt_subject_single.setText(self.config.get("subject_single", ""))
        subjects_list = self.config.get("subjects_list", DEFAULT_CONFIG["subjects_list"])
        self.txt_subjects_list.setPlainText("; ".join(subjects_list))
        html = self.config.get("html_body", DEFAULT_CONFIG["html_body"])
        self.html_editor_rich.setHtml(html)
        self.html_editor_advanced.setPlainText(html)
        self.attachments_list = self.config.get("attachments", [])
        self.update_attachments_list()
        
        if LICENCIA_DISPONIBLE:
            ok, msg = verificar_licencia_global("GestorCorreo")
            self.label_licencia.setText(msg)
        else:
            self.label_licencia.setText("⚠️ Verificación de licencia no disponible")

    def update_attachments_list(self):
        self.list_attachments.clear()
        for path in self.attachments_list:
            item = QListWidgetItem(os.path.basename(path))
            item.setData(Qt.UserRole, path)
            self.list_attachments.addItem(item)

    # ------------------------- Editor enriquecido -------------------------
    def setup_rich_text_editor(self):
        self.html_editor_rich = QTextEdit()
        self.html_editor_rich.setAcceptRichText(True)

        toolbar = QToolBar("Formato")
        self.addToolBar(toolbar)

        action_bold = QAction("B", self)
        action_bold.setToolTip("Negrita")
        action_bold.triggered.connect(self.apply_bold)
        toolbar.addAction(action_bold)

        action_italic = QAction("I", self)
        action_italic.setToolTip("Cursiva")
        action_italic.triggered.connect(self.apply_italic)
        toolbar.addAction(action_italic)

        action_underline = QAction("U", self)
        action_underline.setToolTip("Subrayado")
        action_underline.triggered.connect(self.apply_underline)
        toolbar.addAction(action_underline)

        toolbar.addSeparator()
        action_color = QAction("Color", self)
        action_color.setToolTip("Color de texto")
        action_color.triggered.connect(self.apply_color)
        toolbar.addAction(action_color)
        toolbar.addSeparator()

        self.font_combo = QFontComboBox()
        self.font_combo.currentFontChanged.connect(self.apply_font)
        toolbar.addWidget(self.font_combo)

        self.font_size_combo = QComboBox()
        for size in ["8", "9", "10", "11", "12", "14", "16", "18", "20", "24", "28", "32", "36", "48", "72"]:
            self.font_size_combo.addItem(size)
        self.font_size_combo.setCurrentText("12")
        self.font_size_combo.currentTextChanged.connect(self.apply_font_size)
        toolbar.addWidget(self.font_size_combo)

        toolbar.addSeparator()
        action_image = QAction("Insertar imagen", self)
        action_image.triggered.connect(self.insert_image)
        toolbar.addAction(action_image)

        action_link = QAction("Insertar enlace", self)
        action_link.triggered.connect(self.insert_link)
        toolbar.addAction(action_link)

        action_align_left = QAction("Izquierda", self)
        action_align_left.triggered.connect(lambda: self.html_editor_rich.setAlignment(Qt.AlignLeft))
        toolbar.addAction(action_align_left)

        action_align_center = QAction("Centro", self)
        action_align_center.triggered.connect(lambda: self.html_editor_rich.setAlignment(Qt.AlignCenter))
        toolbar.addAction(action_align_center)

        action_align_right = QAction("Derecha", self)
        action_align_right.triggered.connect(lambda: self.html_editor_rich.setAlignment(Qt.AlignRight))
        toolbar.addAction(action_align_right)

        toolbar.addSeparator()
        action_list_bullet = QAction("Viñetas", self)
        action_list_bullet.triggered.connect(lambda: self.html_editor_rich.insertHtml("<ul><li>Elemento</li></ul>"))
        toolbar.addAction(action_list_bullet)

        action_list_number = QAction("Numeración", self)
        action_list_number.triggered.connect(lambda: self.html_editor_rich.insertHtml("<ol><li>Elemento</li></ol>"))
        toolbar.addAction(action_list_number)

    def apply_bold(self):
        fmt = QTextCharFormat()
        fmt.setFontWeight(QFont.Bold)
        self.html_editor_rich.mergeCurrentCharFormat(fmt)

    def apply_italic(self):
        fmt = QTextCharFormat()
        fmt.setFontItalic(True)
        self.html_editor_rich.mergeCurrentCharFormat(fmt)

    def apply_underline(self):
        fmt = QTextCharFormat()
        fmt.setFontUnderline(True)
        self.html_editor_rich.mergeCurrentCharFormat(fmt)

    def apply_color(self):
        color = QColorDialog.getColor()
        if color.isValid():
            fmt = QTextCharFormat()
            fmt.setForeground(color)
            self.html_editor_rich.mergeCurrentCharFormat(fmt)

    def apply_font(self, font):
        fmt = QTextCharFormat()
        fmt.setFont(font)
        self.html_editor_rich.mergeCurrentCharFormat(fmt)

    def apply_font_size(self, size):
        fmt = QTextCharFormat()
        fmt.setFontPointSize(int(size))
        self.html_editor_rich.mergeCurrentCharFormat(fmt)

    def insert_image(self):
        file_path, _ = QFileDialog.getOpenFileName(self, "Seleccionar imagen", "", "Imágenes (*.png *.jpg *.jpeg *.gif *.bmp)")
        if file_path:
            with open(file_path, "rb") as f:
                img_data = base64.b64encode(f.read()).decode()
            ext = os.path.splitext(file_path)[1][1:].lower()
            mime = f"image/{ext}" if ext in ["png", "jpg", "jpeg", "gif", "bmp"] else "image/png"
            html_img = f'<img src="data:{mime};base64,{img_data}" alt="Imagen" style="max-width:100%;">'
            self.html_editor_rich.insertHtml(html_img)

    def insert_link(self):
        url, ok = QInputDialog.getText(self, "Insertar enlace", "URL:")
        if ok and url:
            texto, ok2 = QInputDialog.getText(self, "Texto del enlace", "Texto a mostrar:")
            if not ok2 or not texto:
                texto = url
            self.html_editor_rich.insertHtml(f'<a href="{url}">{texto}</a>')

    # ------------------------- Funciones de la interfaz -------------------------
    def seleccionar_excel(self):
        print("[DEBUG] Botón 'Examinar...' presionado")
        archivo, _ = QFileDialog.getOpenFileName(self, "Seleccionar archivo Excel", "", "Excel files (*.xlsx *.xls)")
        if archivo:
            print(f"[DEBUG] Archivo seleccionado: {archivo}")
            self.txt_excel.setText(archivo)
            # No cargar automáticamente; el usuario debe hacer clic en "Cargar Excel"
            # self.cargar_excel()  # Lo cargamos manualmente con el botón
        else:
            print("[DEBUG] No se seleccionó ningún archivo")

    def cargar_excel(self):
        print("[DEBUG] Botón 'Cargar Excel y pendientes' presionado")
        ruta = self.txt_excel.text().strip()
        if not ruta or not os.path.exists(ruta):
            QMessageBox.warning(self, "Error", "Seleccione un archivo Excel válido.")
            return

        # Deshabilitar botones durante la carga
        self.btn_cargar.setEnabled(False)
        self.btn_excel.setEnabled(False)
        self.log_text.append("⏳ Cargando archivo Excel... Esto puede tomar unos segundos.")

        # Crear y conectar el hilo
        self.loader_thread = ExcelLoaderThread(ruta)
        self.loader_thread.progress_signal.connect(self.log_text.append)
        self.loader_thread.finished_signal.connect(self.on_excel_loaded)
        self.loader_thread.error_signal.connect(lambda e: QMessageBox.critical(self, "Error", f"No se pudo leer el Excel:\n{e}"))
        self.loader_thread.start()

    def on_excel_loaded(self, pendientes, ruta):
        """Callback cuando el hilo termina de cargar el Excel."""
        self.table_pendientes.setRowCount(len(pendientes))
        for i, (correo, fila) in enumerate(pendientes):
            self.table_pendientes.setItem(i, 0, QTableWidgetItem(correo))
            self.table_pendientes.setItem(i, 1, QTableWidgetItem(str(fila)))

        self.log_text.append(f"📂 Archivo cargado: {ruta}")
        self.log_text.append(f"📧 Pendientes encontrados: {len(pendientes)}")
        self.btn_iniciar.setEnabled(True)
        self.btn_cargar.setEnabled(True)
        self.btn_excel.setEnabled(True)

    def add_attachment(self):
        files, _ = QFileDialog.getOpenFileNames(self, "Seleccionar archivos adjuntos")
        for f in files:
            if f not in self.attachments_list:
                self.attachments_list.append(f)
        self.update_attachments_list()

    def remove_attachment(self):
        current = self.list_attachments.currentItem()
        if current:
            path = current.data(Qt.UserRole)
            if path in self.attachments_list:
                self.attachments_list.remove(path)
            self.update_attachments_list()

    def toggle_html_mode(self, checked):
        self.stacked_editor.setCurrentIndex(1 if checked else 0)
        if checked:
            self.html_editor_advanced.setPlainText(self.html_editor_rich.toHtml())
        else:
            self.html_editor_rich.setHtml(self.html_editor_advanced.toPlainText())

    def previsualizar_html(self):
        try:
            from PyQt5.QtWebEngineWidgets import QWebEngineView
            preview = QDialog(self)
            preview.setWindowTitle("Previsualización del correo")
            preview.resize(800, 600)
            layout = QVBoxLayout(preview)
            web_view = QWebEngineView()
            if self.check_html_mode.isChecked():
                html = self.html_editor_advanced.toPlainText()
            else:
                html = self.html_editor_rich.toHtml()
            web_view.setHtml(html)
            layout.addWidget(web_view)
            preview.exec_()
        except ImportError:
            QMessageBox.information(self, "Previsualización limitada", "Instale PyQtWebEngine para vista previa completa.\n\nMostrando código HTML:")
            dlg = QDialog(self)
            dlg.setWindowTitle("Código HTML")
            dlg.resize(700, 500)
            layout = QVBoxLayout(dlg)
            text_edit = QTextEdit()
            if self.check_html_mode.isChecked():
                text_edit.setPlainText(self.html_editor_advanced.toPlainText())
            else:
                text_edit.setPlainText(self.html_editor_rich.toHtml())
            layout.addWidget(text_edit)
            dlg.exec_()

    def cargar_plantilla(self):
        archivo, _ = QFileDialog.getOpenFileName(self, "Cargar plantilla HTML", "", "HTML files (*.html);;All files (*.*)")
        if archivo:
            with open(archivo, "r", encoding="utf-8") as f:
                contenido = f.read()
            if self.check_html_mode.isChecked():
                self.html_editor_advanced.setPlainText(contenido)
            else:
                self.html_editor_rich.setHtml(contenido)
            self.log_text.append(f"📄 Plantilla cargada desde {archivo}")

    def guardar_plantilla(self):
        archivo, _ = QFileDialog.getSaveFileName(self, "Guardar plantilla HTML", "plantilla.html", "HTML files (*.html)")
        if archivo:
            if self.check_html_mode.isChecked():
                contenido = self.html_editor_advanced.toPlainText()
            else:
                contenido = self.html_editor_rich.toHtml()
            with open(archivo, "w", encoding="utf-8") as f:
                f.write(contenido)
            self.log_text.append(f"💾 Plantilla guardada en {archivo}")

    def iniciar_envio(self):
        if self.worker and self.worker.isRunning():
            QMessageBox.information(self, "Aviso", "Ya hay un proceso de envío en curso.")
            return

        ruta_excel = self.txt_excel.text().strip()
        email = self.txt_email.text().strip()
        password = self.txt_password.text().strip()
        smtp_server = self.txt_smtp_server.text().strip()
        smtp_port = self.spin_smtp_port.value()
        smtp_security = self.combo_smtp_security.currentText()
        limite = self.spin_limit.value()
        hora_inicio = self.time_start.time()

        if not ruta_excel or not os.path.exists(ruta_excel):
            QMessageBox.warning(self, "Error", "Seleccione un archivo Excel válido.")
            return
        if not email or not password:
            QMessageBox.warning(self, "Error", "Ingrese el correo emisor y su contraseña.")
            return
        if not smtp_server:
            QMessageBox.warning(self, "Error", "Ingrese el servidor SMTP.")
            return

        subject_mode = self.combo_subject_mode.currentData()
        subject_single = self.txt_subject_single.text().strip()
        subjects_text = self.txt_subjects_list.toPlainText().strip()
        subjects_list = [s.strip() for s in subjects_text.split(";") if s.strip()]
        if subject_mode == "multiple" and not subjects_list:
            QMessageBox.warning(self, "Error", "Debe ingresar al menos un asunto en la lista.")
            return
        if subject_mode == "single" and not subject_single:
            QMessageBox.warning(self, "Error", "Debe ingresar un asunto único.")
            return

        if self.check_html_mode.isChecked():
            html_body = self.html_editor_advanced.toPlainText()
        else:
            html_body = self.html_editor_rich.toHtml()
        if not html_body.strip():
            QMessageBox.warning(self, "Error", "El cuerpo del mensaje no puede estar vacío.")
            return

        self.save_config()

        self.worker = EmailSenderWorker(
            ruta_excel, email, password, smtp_server, smtp_port, smtp_security,
            limite, hora_inicio, subject_mode, subject_single, subjects_list,
            html_body, self.attachments_list
        )
        self.worker.log_signal.connect(self.log_text.append)
        self.worker.progress_signal.connect(self.actualizar_progreso)
        self.worker.finished_signal.connect(self.envio_finalizado)
        self.worker.error_signal.connect(lambda e: self.log_text.append(f"⚠️ Error general: {e}"))

        self.btn_iniciar.setEnabled(False)
        self.btn_cargar.setEnabled(False)
        self.btn_excel.setEnabled(False)
        self.btn_guardar_config.setEnabled(False)
        self.btn_pausar.setEnabled(True)
        self.btn_reanudar.setEnabled(True)
        self.btn_detener.setEnabled(True)

        self.worker.start()

    def pausar_envio(self):
        if self.worker and self.worker.isRunning():
            self.worker.pause()
            self.log_text.append("⏸️ Envío pausado.")

    def reanudar_envio(self):
        if self.worker and self.worker.isRunning():
            self.worker.resume()
            self.log_text.append("▶️ Envío reanudado.")

    def detener_envio(self):
        if self.worker and self.worker.isRunning():
            self.worker.stop()
            self.log_text.append("🛑 Deteniendo envío...")

    def actualizar_progreso(self, enviados, total):
        if total > 0:
            self.progress_bar.setMaximum(total)
            self.progress_bar.setValue(enviados)

    def envio_finalizado(self):
        self.btn_iniciar.setEnabled(True)
        self.btn_cargar.setEnabled(True)
        self.btn_excel.setEnabled(True)
        self.btn_guardar_config.setEnabled(True)
        self.btn_pausar.setEnabled(False)
        self.btn_reanudar.setEnabled(False)
        self.btn_detener.setEnabled(False)
        self.progress_bar.setValue(0)
        self.log_text.append("🔁 Proceso de envío terminado.")
        self.cargar_excel()   # Recargar pendientes después del envío

    # ------------------------- Construcción de la UI -------------------------
    def init_ui(self):
        print("[DEBUG] Construyendo la interfaz de usuario...")
        central = QWidget()
        self.setCentralWidget(central)
        main_layout = QVBoxLayout(central)

        tabs = QTabWidget()
        main_layout.addWidget(tabs)

        # ----- Pestaña Configuración General -----
        tab_config = QWidget()
        config_layout = QVBoxLayout(tab_config)

        group_basic = QGroupBox("Datos básicos")
        basic_layout = QVBoxLayout()

        excel_layout = QHBoxLayout()
        excel_layout.addWidget(QLabel("Archivo Excel:"))
        self.txt_excel = QLineEdit()
        self.btn_excel = QPushButton("Examinar...")
        self.btn_excel.clicked.connect(self.seleccionar_excel)
        excel_layout.addWidget(self.txt_excel)
        excel_layout.addWidget(self.btn_excel)
        basic_layout.addLayout(excel_layout)

        email_layout = QHBoxLayout()
        email_layout.addWidget(QLabel("Correo emisor:"))
        self.txt_email = QLineEdit()
        email_layout.addWidget(self.txt_email)
        basic_layout.addLayout(email_layout)

        pwd_layout = QHBoxLayout()
        pwd_layout.addWidget(QLabel("Contraseña:"))
        self.txt_password = QLineEdit()
        self.txt_password.setEchoMode(QLineEdit.Password)
        pwd_layout.addWidget(self.txt_password)
        basic_layout.addLayout(pwd_layout)

        smtp_layout = QHBoxLayout()
        smtp_layout.addWidget(QLabel("Servidor SMTP:"))
        self.txt_smtp_server = QLineEdit()
        self.txt_smtp_server.setPlaceholderText("smtp.gmail.com")
        smtp_layout.addWidget(self.txt_smtp_server)
        basic_layout.addLayout(smtp_layout)

        port_layout = QHBoxLayout()
        port_layout.addWidget(QLabel("Puerto:"))
        self.spin_smtp_port = QSpinBox()
        self.spin_smtp_port.setRange(1, 65535)
        self.spin_smtp_port.setValue(587)
        port_layout.addWidget(self.spin_smtp_port)
        port_layout.addStretch()
        port_layout.addWidget(QLabel("Seguridad:"))
        self.combo_smtp_security = QComboBox()
        self.combo_smtp_security.addItems(["TLS", "SSL"])
        port_layout.addWidget(self.combo_smtp_security)
        basic_layout.addLayout(port_layout)

        limit_layout = QHBoxLayout()
        limit_layout.addWidget(QLabel("Límite diario de envíos:"))
        self.spin_limit = QSpinBox()
        self.spin_limit.setRange(1, 2000)
        limit_layout.addWidget(self.spin_limit)
        limit_layout.addStretch()
        limit_layout.addWidget(QLabel("Hora de inicio:"))
        self.time_start = QTimeEdit()
        self.time_start.setTime(QTime.currentTime())
        limit_layout.addWidget(self.time_start)
        basic_layout.addLayout(limit_layout)

        group_basic.setLayout(basic_layout)
        config_layout.addWidget(group_basic)

        action_layout = QHBoxLayout()
        self.btn_cargar = QPushButton("Cargar Excel y pendientes")
        self.btn_cargar.clicked.connect(self.cargar_excel)
        self.btn_iniciar = QPushButton("Iniciar envío")
        self.btn_iniciar.clicked.connect(self.iniciar_envio)
        self.btn_pausar = QPushButton("Pausar")
        self.btn_pausar.clicked.connect(self.pausar_envio)
        self.btn_reanudar = QPushButton("Reanudar")
        self.btn_reanudar.clicked.connect(self.reanudar_envio)
        self.btn_detener = QPushButton("Detener")
        self.btn_detener.clicked.connect(self.detener_envio)
        self.btn_guardar_config = QPushButton("Guardar configuración")
        self.btn_guardar_config.clicked.connect(self.save_config)
        action_layout.addWidget(self.btn_cargar)
        action_layout.addWidget(self.btn_iniciar)
        action_layout.addWidget(self.btn_pausar)
        action_layout.addWidget(self.btn_reanudar)
        action_layout.addWidget(self.btn_detener)
        action_layout.addWidget(self.btn_guardar_config)
        config_layout.addLayout(action_layout)

        self.table_pendientes = QTableWidget()
        self.table_pendientes.setColumnCount(2)
        self.table_pendientes.setHorizontalHeaderLabels(["Correo", "Fila en Excel"])
        self.table_pendientes.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        config_layout.addWidget(QLabel("Destinatarios pendientes:"))
        config_layout.addWidget(self.table_pendientes)

        self.progress_bar = QProgressBar()
        self.progress_bar.setVisible(False)
        config_layout.addWidget(self.progress_bar)

        self.log_text = QTextEdit()
        self.log_text.setReadOnly(True)
        config_layout.addWidget(QLabel("Registro de envíos:"))
        config_layout.addWidget(self.log_text)

        tabs.addTab(tab_config, "Configuración y envío")

        # ----- Pestaña Personalización de correo -----
        tab_email = QWidget()
        email_custom_layout = QVBoxLayout(tab_email)

        group_subject = QGroupBox("Configuración del asunto")
        subject_layout = QVBoxLayout()
        mode_layout = QHBoxLayout()
        mode_layout.addWidget(QLabel("Modo:"))
        self.combo_subject_mode = QComboBox()
        self.combo_subject_mode.addItem("Asunto único", "single")
        self.combo_subject_mode.addItem("Asuntos rotativos (aleatorio)", "multiple")
        self.combo_subject_mode.currentIndexChanged.connect(self.on_subject_mode_changed)
        mode_layout.addWidget(self.combo_subject_mode)
        mode_layout.addStretch()
        subject_layout.addLayout(mode_layout)

        self.txt_subject_single = QLineEdit()
        self.txt_subject_single.setPlaceholderText("Escriba el asunto único aquí")
        subject_layout.addWidget(QLabel("Asunto único:"))
        subject_layout.addWidget(self.txt_subject_single)

        subject_layout.addWidget(QLabel("Lista de asuntos (separados por punto y coma ;):"))
        self.txt_subjects_list = QTextEdit()
        self.txt_subjects_list.setMaximumHeight(100)
        subject_layout.addWidget(self.txt_subjects_list)
        group_subject.setLayout(subject_layout)
        email_custom_layout.addWidget(group_subject)

        group_body = QGroupBox("Cuerpo del mensaje")
        body_layout = QVBoxLayout()

        self.check_html_mode = QCheckBox("Modo HTML avanzado (editar código)")
        self.check_html_mode.toggled.connect(self.toggle_html_mode)
        body_layout.addWidget(self.check_html_mode)

        self.stacked_editor = QStackedWidget()
        self.stacked_editor.addWidget(self.html_editor_rich)
        self.html_editor_advanced = QTextEdit()
        self.html_editor_advanced.setPlainText("")
        self.stacked_editor.addWidget(self.html_editor_advanced)
        body_layout.addWidget(self.stacked_editor)

        btn_layout = QHBoxLayout()
        btn_preview = QPushButton("Previsualizar HTML")
        btn_preview.clicked.connect(self.previsualizar_html)
        btn_load = QPushButton("Cargar plantilla...")
        btn_load.clicked.connect(self.cargar_plantilla)
        btn_save = QPushButton("Guardar plantilla...")
        btn_save.clicked.connect(self.guardar_plantilla)
        btn_layout.addWidget(btn_preview)
        btn_layout.addWidget(btn_load)
        btn_layout.addWidget(btn_save)
        body_layout.addLayout(btn_layout)

        attachments_group = QGroupBox("Archivos adjuntos")
        attachments_layout = QVBoxLayout()
        self.list_attachments = QListWidget()
        attachments_layout.addWidget(self.list_attachments)
        btn_attach_layout = QHBoxLayout()
        btn_add_attach = QPushButton("Agregar archivo(s)")
        btn_add_attach.clicked.connect(self.add_attachment)
        btn_remove_attach = QPushButton("Quitar seleccionado")
        btn_remove_attach.clicked.connect(self.remove_attachment)
        btn_attach_layout.addWidget(btn_add_attach)
        btn_attach_layout.addWidget(btn_remove_attach)
        attachments_layout.addLayout(btn_attach_layout)
        attachments_group.setLayout(attachments_layout)
        body_layout.addWidget(attachments_group)

        group_body.setLayout(body_layout)
        email_custom_layout.addWidget(group_body)

        tabs.addTab(tab_email, "Personalizar correo")

        self.btn_iniciar.setEnabled(False)
        self.btn_pausar.setEnabled(False)
        self.btn_reanudar.setEnabled(False)
        self.btn_detener.setEnabled(False)
        self.on_subject_mode_changed()
        self.stacked_editor.setCurrentIndex(0)
        print("[DEBUG] Interfaz construida correctamente")
        
        self.label_licencia = QLabel()
        self.label_licencia.setAlignment(Qt.AlignCenter)
        self.label_licencia.setStyleSheet("color: gray; margin-top: 5px;")
        main_layout.addWidget(self.label_licencia)
        
        if INSTRUCCIONES_DISPONIBLE:
            tab_instrucciones = crear_pestana_instrucciones()
            tabs.addTab(tab_instrucciones, "📘 Instrucciones")
        else:
            # Opcional: crear una pestaña de texto simple si no está disponible
            tab_fallback = QWidget()
            layout_fallback = QVBoxLayout(tab_fallback)
            label = QLabel("Módulo de instrucciones no encontrado.\nAsegúrese de que 'instrucciones.py' esté en la misma carpeta.")
            label.setWordWrap(True)
            layout_fallback.addWidget(label)
            tabs.addTab(tab_fallback, "Instrucciones")

    def on_subject_mode_changed(self):
        mode = self.combo_subject_mode.currentData()
        if mode == "single":
            self.txt_subject_single.setEnabled(True)
            self.txt_subjects_list.setEnabled(False)
        else:
            self.txt_subject_single.setEnabled(False)
            self.txt_subjects_list.setEnabled(True)
class ExcelLoaderThread(QThread):
    finished_signal = pyqtSignal(list, str)  # pendientes, ruta
    error_signal = pyqtSignal(str)
    progress_signal = pyqtSignal(str)

    def __init__(self, excel_path):
        super().__init__()
        self.excel_path = excel_path

    def run(self):
        try:
            self.progress_signal.emit("📂 Abriendo archivo...")
            wb = load_workbook(self.excel_path, data_only=True, read_only=True)
            ws = wb.active
            self.progress_signal.emit(f"✅ Archivo abierto. Procesando hasta fila {ws.max_row}...")

            pendientes = []
            first_cell = ws.cell(row=1, column=1).value
            start_row = 2 if first_cell and "correo" in str(first_cell).lower() else 1
            total = ws.max_row - start_row + 1
            for idx, row in enumerate(range(start_row, ws.max_row + 1)):
                if idx % 500 == 0:
                    self.progress_signal.emit(f"📊 Procesando fila {row}...")
                correo = ws.cell(row=row, column=1).value
                if not correo:
                    continue
                estado = ws.cell(row=row, column=2).value if ws.max_column >= 2 else None
                if estado != "ENVIADO":
                    pendientes.append((correo, row))
            self.finished_signal.emit(pendientes, self.excel_path)
        except Exception as e:
            self.error_signal.emit(str(e))


# ------------------------- PUNTO DE ENTRADA -------------------------
if __name__ == "__main__":
    app = QApplication(sys.argv)

    # Verificar licencia (si el módulo está disponible)
    if LICENCIA_DISPONIBLE:
        ok, mensaje = verificar_licencia_global("GestorCorreo")
        if not ok:
            QMessageBox.critical(None, "Licencia inválida", 
                f"El programa no puede ejecutarse:\n{mensaje}\n\n"
                "Por favor, contacte al administrador para obtener una licencia válida.")
            sys.exit(1)
        else:
            # Mostrar mensaje de licencia válida en consola (opcional)
            print(mensaje)
    else:
        print("⚠️ Ejecutando sin verificación de licencia (módulo no encontrado)")

    window = MainWindow()
    window.show()
    sys.exit(app.exec_())
    #pyinstaller --onefile --icon=gmail.ico --name="Gestor de Correos" --noconsole  enviar_correos.py  