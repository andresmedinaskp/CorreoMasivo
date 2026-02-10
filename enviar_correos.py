import smtplib
import time
import os
import random
from datetime import datetime
from email.mime.text import MIMEText
from openpyxl import load_workbook

# ---------------- CONFIGURACIÓN ----------------
GMAIL_USER = "ripsjson2275@gmail.com"
GMAIL_PASSWORD = "zyra nkek yszv jjpt"

ARCHIVO_EXCEL = "correos.xlsx"

LIMITE_DIARIO = 400
TIEMPO_ENTRE_ENVIO = 5

ASUNTOS = [
    "Cumpla la Resolución 2275 de 2023 antes de las fechas límite",
    "Asesoría experta para la implementación de RIPS en formato JSON en su IPS",
    "Evite sanciones: Adaptación a la Resolución 2275 de 2023",
    "Soporte técnico y normativo para la implementación RIPS en formato JSON– Resolución 2275",
    "Transición segura a los nuevos RIPS en formato JSON – Resolución 2275 de 2023",
    "Acompañamiento integral en la adopción del nuevo estándar RIPS en formato JSON"
]

MENSAJE_HTML = """
<p>Cordial saludo,</p>
<p>Me permito enviar este mensaje con el fin de ofrecer mis servicios como asesor especializado en la implementación y radicación de los Registros Individuales de Prestación de Servicios de Salud (RIPS), conforme a lo establecido en la Resolución 2275 de 2023 del Ministerio de Salud y Protección Social.</p>

<p>Teniendo en cuenta que esta normativa será de obligatorio cumplimiento según el siguiente cronograma de implementación:</p>

<table border="1" cellpadding="5" cellspacing="0">
<tr><th>Grupo</th><th>Tipo de prestadores</th><th>Fecha de implementación</th></tr>
<tr><td>1</td><td>Prestadores de servicios de salud de alta complejidad</td><td>1 de febrero de 2025</td></tr>
<tr><td>2</td><td>Prestadores de servicios de salud de mediana complejidad</td><td>1 de abril de 2025</td></tr>
<tr><td>3</td><td>Prestadores de baja complejidad, profesionales independientes y entidades con objeto social diferente</td><td>1 de junio de 2025</td></tr>
</table>

<p>Considero fundamental iniciar desde ya el proceso de adecuación y alistamiento para garantizar una transición efectiva y sin contratiempos.</p>

<p>Mi experiencia en el manejo de normativas del sector salud me permite brindar acompañamiento técnico y estratégico durante todas las etapas del proceso de adopción de estos nuevos lineamientos, asegurando el cumplimiento oportuno y eficiente de los requisitos exigidos.</p>

<p>Adicionalmente, como desarrollador de software a la medida, puedo ofrecer soluciones tecnológicas personalizadas que faciliten la adaptación a la Resolución 2275 de 2023, optimizando los procesos internos y asegurando la correcta estructuración y validación de los archivos RIPS en el nuevo estándar JSON.</p>

<p>Quedo atento a cualquier inquietud o reunión que deseen agendar para ampliar la información sobre el servicio ofrecido.</p>

<p>Cordialmente,<br>
Carlos Andrés Camayo Medina<br>
📞 301 690 0750<br>
📧 camayoandrs@gmail.com</p>
"""

# ---------------- FUNCIONES ----------------
def escribir_log(mensaje):
    ruta_log = os.path.join(os.path.dirname(__file__), "log.txt")
    fecha_hora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    try:
        with open(ruta_log, "a", encoding="utf-8") as f:
            f.write(f"[{fecha_hora}] {mensaje}\n")
    except PermissionError:
        nombre_alt = f"log_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
        ruta_alt = os.path.join(os.path.dirname(__file__), nombre_alt)
        with open(ruta_alt, "a", encoding="utf-8") as f:
            f.write(f"[{fecha_hora}] {mensaje}\n")

def cargar_lista_y_contar_enviados_hoy():
    wb = load_workbook(ARCHIVO_EXCEL)
    ws = wb.active
    pendientes = []
    enviados_hoy = 0
    hoy_str = datetime.now().strftime("%Y-%m-%d")

    for fila in range(2, ws.max_row + 1):
        correo = ws.cell(row=fila, column=1).value
        estado = ws.cell(row=fila, column=2).value
        fecha_envio = ws.cell(row=fila, column=3).value

        if estado == "ENVIADO" and fecha_envio and hoy_str in str(fecha_envio):
            enviados_hoy += 1

        if correo and estado != "ENVIADO":
            pendientes.append((correo, fila))

    return wb, ws, pendientes, enviados_hoy

def enviar_correo(destinatario, asunto, mensaje_html):
    msg = MIMEText(mensaje_html, "html")
    msg["Subject"] = asunto
    msg["From"] = GMAIL_USER
    msg["To"] = destinatario

    with smtplib.SMTP("smtp.gmail.com", 587) as server:
        server.starttls()
        server.login(GMAIL_USER, GMAIL_PASSWORD)
        server.send_message(msg)

def marcar_enviado(ws, fila, wb):
    fecha_envio = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ws.cell(row=fila, column=2).value = "ENVIADO"      # columna B
    ws.cell(row=fila, column=3).value = fecha_envio    # columna C
    wb.save(ARCHIVO_EXCEL)

# ---------------- PROCESO PRINCIPAL ----------------
if __name__ == "__main__":
    escribir_log("---- INICIO EJECUCIÓN ----")

    wb, ws, lista_pendientes, enviados_hoy = cargar_lista_y_contar_enviados_hoy()

    envios_restantes = LIMITE_DIARIO - enviados_hoy
    if envios_restantes <= 0:
        escribir_log(f"Límite diario de {LIMITE_DIARIO} envíos alcanzado. No se enviarán más correos hoy.")
        exit()

    if not lista_pendientes:
        escribir_log("No hay correos pendientes para enviar.")
        exit()

    lista_a_enviar = lista_pendientes[:envios_restantes]
    errores = 0

    for i, (correo, fila) in enumerate(lista_a_enviar, start=1):
        try:
            asunto = random.choice(ASUNTOS)
            enviar_correo(correo, asunto, MENSAJE_HTML)
            marcar_enviado(ws, fila, wb)

            escribir_log(f"[{i}/{len(lista_a_enviar)}] ✅ Enviado a: {correo} | Asunto: {asunto}")

            time.sleep(TIEMPO_ENTRE_ENVIO)
        except Exception as e:
            escribir_log(f"[{i}/{len(lista_a_enviar)}] ❌ ERROR enviando a {correo}: {e}")
            errores += 1

    escribir_log(f"Total enviados hoy en esta ejecución: {len(lista_a_enviar) - errores} | Errores: {errores}")
    escribir_log("---- FIN EJECUCIÓN ----")
