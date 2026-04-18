"""
Módulo de instrucciones paso a paso para el aplicativo de envío masivo de correos.
Se puede importar y agregar como una pestaña en la interfaz principal.
"""

from PyQt5.QtWidgets import QWidget, QVBoxLayout, QTextEdit, QLabel, QFrame
from PyQt5.QtCore import Qt

def crear_pestana_instrucciones():
    """Crea un widget con las instrucciones del aplicativo."""
    widget = QWidget()
    layout = QVBoxLayout(widget)

    # Título
    titulo = QLabel("📘 GUÍA PASO A PASO - ENVÍO MASIVO DE CORREOS")
    titulo.setStyleSheet("font-size: 16px; font-weight: bold; margin: 10px;")
    layout.addWidget(titulo)

    # Área de texto con instrucciones
    instrucciones = QTextEdit()
    instrucciones.setReadOnly(True)
    instrucciones.setStyleSheet("font-size: 12px; line-height: 1.5;")
    instrucciones.setPlainText("""
1. CONFIGURACIÓN BÁSICA (Pestaña "Configuración y envío")
   - Archivo Excel: Seleccione el archivo con los correos. Debe tener tres columnas: 
     "correo", "estado", "fecha_envio". Los correos deben empezar en la fila 2.
   - Correo emisor: Dirección de correo que usará para enviar (ej. su cuenta Gmail).
   - Contraseña: Para Gmail debe usar una "Contraseña de aplicación" (no la normal). 
     Se genera en: Seguridad de Google > Contraseñas de aplicaciones.
   - Servidor SMTP: Para Gmail es "smtp.gmail.com". Para otros proveedores, consulte su
     configuración de correo saliente.
   - Puerto: 587 para TLS, 465 para SSL (Gmail usa 587 con TLS).
   - Seguridad: TLS o SSL según su servidor.
   - Límite diario: Máximo de correos a enviar por día (recomendado 400-500 para Gmail).
   - Hora de inicio: El programa esperará hasta esa hora para comenzar (útil para evitar horas pico).

2. PERSONALIZACIÓN DEL CORREO (Pestaña "Personalizar correo")
   - Asunto: Puede elegir un asunto único o una lista de asuntos separados por punto y coma.
   - Cuerpo del mensaje: Editor de texto enriquecido (WYSIWYG) con formato (negrita, color, 
     tamaño de fuente, imágenes, enlaces). También puede cambiar a "Modo HTML avanzado" 
     para editar el código directamente.
   - Archivos adjuntos: Agregue documentos, imágenes, PDF, etc. (tamaño máximo recomendado: 5-10 MB).

3. CARGAR DESTINATARIOS
   - Haga clic en "Cargar Excel y pendientes". El programa mostrará la lista de correos que 
     aún no han sido enviados (columna "estado" diferente de "ENVIADO").
   - Si el archivo es muy grande (miles de filas), puede tardar unos segundos, pero no bloqueará
     la interfaz gracias al procesamiento en segundo plano.

4. INICIAR ENVÍO
   - Revise que todos los datos estén correctos.
   - Presione "Iniciar envío". El programa esperará la hora programada (si es futura) y luego
     comenzará a enviar uno por uno.
   - Durante el envío, puede:
        * Pausar (⏸️) para detener temporalmente.
        * Reanudar (▶️) para continuar.
        * Detener (🛑) para cancelar definitivamente.
   - La barra de progreso muestra el avance.
   - El registro de envíos muestra cada correo enviado o errores.

5. DESPUÉS DEL ENVÍO
   - Los correos enviados se marcan automáticamente como "ENVIADO" en el Excel, con la fecha y hora.
   - Puede volver a cargar el Excel para actualizar la lista de pendientes.
   - La configuración se guarda automáticamente en "config.json" para la próxima ejecución.

⚠️ CONSEJOS IMPORTANTES:
   - Use siempre una "Contraseña de aplicación" para Gmail (no su contraseña normal).
   - No exceda los límites de envío de su proveedor (Gmail: 500/día, Outlook: 300/día).
   - Si tiene muchos correos (más de 500), programe el envío en varios días usando el límite diario.
   - Los archivos adjuntos aumentan el tamaño del mensaje; asegúrese de no superar los 25 MB (límite Gmail).
   - Si la carga del Excel es lenta, reduzca el número de filas (elimine filas vacías al final).

📞 SOPORTE:
   - Para problemas técnicos, verifique su conexión a internet y la configuración SMTP.
   - Si los correos no llegan, revise la bandeja de spam o los límites de su proveedor.
""")

    layout.addWidget(instrucciones)

    # Créditos
    creditos = QLabel("© 2025 - Desarrollado para la implementación de la Resolución 2275 de 2023")
    creditos.setAlignment(Qt.AlignCenter)
    creditos.setStyleSheet("margin-top: 10px; color: gray;")
    layout.addWidget(creditos)

    return widget