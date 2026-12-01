<<<<<<< HEAD
# Analizador de Desempeño de Agentes (AHT)

Aplicación de escritorio en Python diseñada para analizar de forma sencilla los tiempos promedio de atención (**AHT / TMO**) de agentes de *call center* a partir de un archivo Excel, generar un informe ejecutivo con inteligencia artificial (OpenAI) y enviarlo por correo electrónico.

---

## ¿Qué hace este programa?

1. **Lee y valida datos desde Excel (`.xlsx`):**
   * Carga las métricas de cada agente (`agent_id`, `agent_name`, `calls_handled`, `talk_time_seconds`, `hold_time_seconds`, `wrapup_time_seconds` y `aht_threshold_seconds`).
   * Detecta automáticamente filas con `0` llamadas o datos faltantes y las marca como **Revisar datos**.
   * Si aún no tienes un archivo, incluye un botón para generar un Excel de ejemplo al instante.
2. **Calcula el AHT automáticamente:**
   * Suma los tiempos de conversación, espera y cierre, los divide entre las llamadas atendidas y compara el resultado contra la meta permitida.
   * Muestra tarjetas de resumen y una tabla filtrable por estado (**En meta**, **Fuera de meta** y **Revisar datos**), exportable a Excel.
3. **Genera un informe ejecutivo con IA (Opcional):**
   * Envía las métricas calculadas a OpenAI para redactar un análisis operativo estructurado para supervisores.
   * Permite copiar el texto o guardarlo en formato `.md` / `.txt`.
4. **Envía el informe por correo (Opcional):**
   * Permite enviar el reporte generado directamente al correo del supervisor mediante SMTP (por ejemplo, usando Gmail con una *Contraseña de aplicación*).

---

## Requisitos previos

* **Python 3.10 o superior** instalado en tu PC (con `pip` y `tkinter` habilitados; en Windows vienen incluidos en la instalación estándar de Python).
* **Librerías de Python:**
  * `pandas`
  * `openpyxl`
  * `openai`
  * `python-dotenv`
* **Opcional (solo si usarás IA o envío por correo):**
  * Una **API Key de OpenAI** activa para generar el informe escrito.
  * Una cuenta de correo con **Contraseña de aplicación** (App Password) habilitada para envíos por SMTP.

---

## Cómo iniciarlo de forma local en tu PC

1. **Abre una terminal** (CMD, PowerShell o la terminal integrada de VS Code) y ubícate en la carpeta donde guardaste `agent_performance_analyzer_2.py`.

2. **Instala las dependencias necesarias:**
   ```bash
   python -m pip install pandas openpyxl openai python-dotenv
   ```

3. **(Opcional) Configura un archivo `.env`:**
   Crea un archivo llamado `.env` en la misma carpeta si deseas que tus credenciales se carguen automáticamente al abrir la aplicación:
   ```env
   OPENAI_API_KEY=tu_api_key_de_openai
   OPENAI_MODEL=gpt-4o-mini

   SMTP_SERVER=smtp.gmail.com
   SMTP_PORT=587
   SMTP_USER=tu_correo@gmail.com
   SMTP_PASSWORD=tu_contrasena_de_aplicacion
   DEFAULT_RECIPIENT=supervisor@empresa.com
   ```

4. **Ejecuta el programa:**
   ```bash
   python agent_performance_analyzer_2.py
   ```

---

## Uso rápido dentro de la aplicación

1. Haz clic en **"Elegir Excel..."** (o en **"Probar con datos de ejemplo"** si quieres ver cómo funciona sin preparar un archivo).
2. Revisa los indicadores superiores y filtra la tabla en la pestaña **1. Resultados por Agente**.
3. Si deseas el análisis redactado, pega tu **Clave API** de OpenAI y presiona **"Crear Informe IA"**.
4. Guarda el informe o envíalo desde la pestaña **3. Enviar por Correo**.
=======
# Agent_Performance_Analyzer_-TMO-AHT-
>>>>>>> d0645e29a570292053a3bb15af2d764a5d7b4be1
