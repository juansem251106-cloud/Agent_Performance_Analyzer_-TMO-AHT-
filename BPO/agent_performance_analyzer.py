import json
import math
import os
import smtplib
import threading
import tkinter as tk
from email.message import EmailMessage
from tkinter import filedialog, messagebox, scrolledtext, ttk
from typing import Any

import pandas as pd
from dotenv import load_dotenv
from openai import OpenAI

# Carga variables desde .env si existe
load_dotenv()

BPO_SYSTEM_PROMPT = """You are a professional BPO operations analyst specializing in call center performance and Average Handling Time (AHT).

Analyze the agent data provided below and produce a professional report for a BPO supervisor.

Your report must include:

1. EXECUTIVE SUMMARY
Summarize overall team performance and the number of agents above and within their AHT thresholds.

2. TEAM PERFORMANCE
Explain the team's overall AHT and the main operational patterns supported by the data.

3. AGENT-LEVEL FINDINGS
List each agent, their calls handled, calculated AHT, threshold, and status.

4. OPERATIONAL PATTERNS
Compare talk time, hold time, and wrap-up time. Identify which components contribute most to high AHT.

5. RECOMMENDED ACTIONS
Recommend practical coaching, process improvements, and further investigation where appropriate.

6. DATA LIMITATIONS
Identify missing or invalid records and explain what cannot be concluded from AHT alone.

Rules:
- Use the supplied calculated metrics as the source of truth.
- Do not invent values or missing information.
- Distinguish facts from hypotheses.
- Do not assume an agent has poor attitude or low call quality simply because their AHT is high.
- Write in clear, professional English.
- Use headings, bullet points, and concise explanations."""


def _to_finite_number(value: Any) -> float | None:
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return None
    try:
        num = float(value)
        return num if math.isfinite(num) else None
    except (TypeError, ValueError):
        return None


def _format_seconds_human(seconds: float | None) -> str:
    if seconds is None or (isinstance(seconds, float) and math.isnan(seconds)):
        return "—"
    total_sec = int(round(seconds))
    mins, secs = divmod(abs(total_sec), 60)
    sign = "-" if total_sec < 0 else ""
    if mins > 0:
        return f"{sign}{total_sec}s ({mins}m {secs:02d}s)"
    return f"{sign}{total_sec}s"


def process_agent_record(row: dict[str, Any]) -> dict[str, Any]:
    """Valida métricas y calcula el AHT por agente."""
    calls = _to_finite_number(row.get("calls_handled"))
    talk = _to_finite_number(row.get("talk_time_seconds"))
    hold = _to_finite_number(row.get("hold_time_seconds"))
    wrap = _to_finite_number(row.get("wrapup_time_seconds"))
    threshold = _to_finite_number(row.get("aht_threshold_seconds"))

    valid = (
        calls is not None
        and calls > 0
        and all(n is not None and n >= 0 for n in (talk, hold, wrap, threshold))
    )

    record = dict(row)

    if not valid:
        reason = "Sin llamadas registradas" if calls == 0 else "Faltan tiempos en el Excel"
        record.update(
            {
                "data_valid": False,
                "status": "REVIEW_REQUIRED",
                "status_label": "Revisar datos",
                "validation_message": reason,
            }
        )
        return record

    total = talk + hold + wrap
    aht = total / calls
    difference = aht - threshold
    is_above = aht > threshold

    record.update(
        {
            "data_valid": True,
            "total_handling_time_seconds": round(total, 2),
            "calculated_aht_seconds": round(aht, 2),
            "aht_threshold_seconds": threshold,
            "aht_difference_seconds": round(difference, 2),
            "status": "ABOVE_THRESHOLD" if is_above else "WITHIN_THRESHOLD",
            "status_label": "Fuera de meta" if is_above else "En meta",
            "validation_message": "OK",
        }
    )
    return record


def load_and_calculate_aht(excel_path: str) -> tuple[pd.DataFrame, list[dict[str, Any]]]:
    if not excel_path:
        raise ValueError("Primero selecciona un archivo Excel (.xlsx).")
    if not os.path.exists(excel_path):
        raise FileNotFoundError(f"No se encontró el archivo:\n{excel_path}")

    df_raw = pd.read_excel(excel_path, engine="openpyxl")
    raw_records = df_raw.where(pd.notnull(df_raw), None).to_dict(orient="records")
    processed_records = [process_agent_record(r) for r in raw_records]
    df_processed = pd.DataFrame(processed_records)
    return df_processed, processed_records


def generate_bpo_report(
    agents_data: list[dict[str, Any]],
    api_key: str,
    model: str = "gpt-4o-mini",
) -> str:
    if not api_key or not api_key.strip():
        raise ValueError(
            "Falta tu clave de OpenAI.\n\n"
            "Pégala en el campo 'Clave API de OpenAI' (arriba a la derecha) antes de generar el informe."
        )

    client = OpenAI(api_key=api_key.strip())
    user_content = f"AGENT DATA:\n{json.dumps(agents_data, ensure_ascii=False, indent=2)}"

    response = client.chat.completions.create(
        model=model.strip() or "gpt-4o-mini",
        messages=[
            {"role": "system", "content": BPO_SYSTEM_PROMPT},
            {"role": "user", "content": user_content},
        ],
    )
    content = response.choices[0].message.content
    return content or "No se recibió contenido del modelo."


def send_report_email(
    smtp_server: str,
    smtp_port: int,
    smtp_user: str,
    smtp_password: str,
    to_email: str,
    subject: str,
    body: str,
) -> None:
    if not all([smtp_server, smtp_user, smtp_password, to_email]):
        raise ValueError("Completa tu correo, la contraseña de aplicación y el correo del destinatario.")

    msg = EmailMessage()
    msg["From"] = smtp_user
    msg["To"] = to_email
    msg["Subject"] = subject
    msg.set_content(body)

    with smtplib.SMTP(smtp_server, int(smtp_port), timeout=30) as server:
        server.starttls()
        server.login(smtp_user, smtp_password)
        server.send_message(msg)


class AgentPerformanceApp:
    COLORS = {
        "bg": "#F5F7FA",
        "card": "#FFFFFF",
        "border": "#DCE3EC",
        "text": "#0F172A",
        "muted": "#64748B",
        "primary": "#2563EB",
        "primary_hover": "#1D4ED8",
        "secondary_bg": "#EEF2F6",
        "success_bg": "#DCFCE7",
        "success_fg": "#166534",
        "danger_bg": "#FEE2E2",
        "danger_fg": "#991B1B",
        "warn_bg": "#FEF3C7",
        "warn_fg": "#92400E",
    }

    DISPLAY_COLUMNS = [
        ("agent_id", "ID", 75, tk.CENTER),
        ("agent_name", "Agente", 155, tk.W),
        ("status_label", "Estado", 125, tk.CENTER),
        ("calls_handled", "Llamadas", 85, tk.CENTER),
        ("calculated_aht_fmt", "Tiempo promedio (AHT)", 165, tk.CENTER),
        ("threshold_fmt", "Meta permitida", 145, tk.CENTER),
        ("difference_fmt", "Diferencia vs Meta", 145, tk.CENTER),
        ("talk_fmt", "Conversación", 110, tk.CENTER),
        ("hold_fmt", "En espera", 100, tk.CENTER),
        ("wrap_fmt", "Cierre", 100, tk.CENTER),
        ("validation_message", "Observación", 175, tk.W),
    ]

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Analizador de Tiempos de Agentes (AHT)")
        self.root.geometry("1240x790")
        self.root.minsize(1000, 660)
        self.root.configure(bg=self.COLORS["bg"])

        self.processed_records: list[dict[str, Any]] = []
        self.df_processed: pd.DataFrame | None = None
        self.filter_var = tk.StringVar(value="ALL")

        self._setup_styles()
        self._build_ui()
        self._load_defaults()

    def _setup_styles(self) -> None:
        style = ttk.Style(self.root)
        if "clam" in style.theme_names():
            style.theme_use("clam")

        c = self.COLORS
        font = "Segoe UI"

        style.configure(".", background=c["bg"], foreground=c["text"], font=(font, 10))
        style.configure("App.TFrame", background=c["bg"])
        style.configure("Card.TFrame", background=c["card"])

        style.configure("Title.TLabel", background=c["bg"], foreground=c["text"], font=(font, 16, "bold"))
        style.configure("Subtitle.TLabel", background=c["bg"], foreground=c["muted"], font=(font, 10))
        style.configure("StepBadge.TLabel", background="#DBEAFE", foreground="#1E40AF", font=(font, 8, "bold"), padding=(8, 3))
        style.configure("CardTitle.TLabel", background=c["card"], foreground=c["text"], font=(font, 10, "bold"))
        style.configure("CardLabel.TLabel", background=c["card"], foreground=c["text"], font=(font, 9, "bold"))
        style.configure("MutedCard.TLabel", background=c["card"], foreground=c["muted"], font=(font, 9))

        style.configure(
            "TEntry",
            fieldbackground=c["card"],
            foreground=c["text"],
            bordercolor=c["border"],
            padding=6,
        )

        style.configure(
            "Secondary.TButton",
            background=c["secondary_bg"],
            foreground=c["text"],
            bordercolor=c["border"],
            padding=(12, 7),
            font=(font, 9, "bold"),
        )
        style.map(
            "Secondary.TButton",
            background=[("active", "#E2E8F0")],
        )

        style.configure(
            "Primary.TButton",
            background=c["primary"],
            foreground="#FFFFFF",
            bordercolor=c["primary"],
            padding=(16, 7),
            font=(font, 9, "bold"),
        )
        style.map(
            "Primary.TButton",
            background=[("active", c["primary_hover"]), ("disabled", "#93C5FD")],
            foreground=[("disabled", "#F8FAFC")],
        )

        style.configure("TNotebook", background=c["bg"], borderwidth=0)
        style.configure(
            "TNotebook.Tab",
            background=c["secondary_bg"],
            foreground=c["muted"],
            padding=(18, 9),
            font=(font, 10, "bold"),
        )
        style.map(
            "TNotebook.Tab",
            background=[("selected", c["card"]), ("active", "#E2E8F0")],
            foreground=[("selected", c["primary"]), ("active", c["text"])],
        )

        style.configure(
            "Treeview",
            background=c["card"],
            foreground=c["text"],
            fieldbackground=c["card"],
            rowheight=32,
            bordercolor=c["border"],
            font=(font, 9),
        )
        style.configure(
            "Treeview.Heading",
            background=c["secondary_bg"],
            foreground=c["text"],
            relief="flat",
            padding=(6, 8),
            font=(font, 9, "bold"),
        )

    def _create_kpi_card(
        self,
        parent: tk.Widget,
        title: str,
        helper: str,
        accent_color: str,
        last: bool = False,
    ) -> tk.StringVar:
        c = self.COLORS
        card = tk.Frame(
            parent,
            bg=c["card"],
            highlightbackground=c["border"],
            highlightthickness=1,
            padx=14,
            pady=10,
        )
        card.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 0 if last else 10))

        tk.Frame(card, bg=accent_color, height=3).pack(fill=tk.X, pady=(0, 6))
        tk.Label(card, text=title, bg=c["card"], fg=c["text"], font=("Segoe UI", 9, "bold")).pack(anchor=tk.W)

        val_var = tk.StringVar(value="0")
        tk.Label(card, textvariable=val_var, bg=c["card"], fg=accent_color, font=("Segoe UI", 18, "bold")).pack(
            anchor=tk.W, pady=(1, 1)
        )
        tk.Label(card, text=helper, bg=c["card"], fg=c["muted"], font=("Segoe UI", 8)).pack(anchor=tk.W)
        return val_var

    def _build_ui(self) -> None:
        c = self.COLORS
        main_frame = ttk.Frame(self.root, style="App.TFrame", padding=16)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # --- Título ---
        header = ttk.Frame(main_frame, style="App.TFrame")
        header.pack(fill=tk.X, pady=(0, 12))
        ttk.Label(header, text="Analizador de Desempeño de Agentes (AHT)", style="Title.TLabel").pack(anchor=tk.W)
        ttk.Label(
            header,
            text="Carga tu archivo Excel para ver al instante qué agentes cumplen la meta de atención y generar un informe ejecutivo.",
            style="Subtitle.TLabel",
        ).pack(anchor=tk.W, pady=(2, 0))

        # --- Bloque superior en 2 tarjetas lado a lado (Paso 1 y Paso 2) ---
        steps_row = tk.Frame(main_frame, bg=c["bg"])
        steps_row.pack(fill=tk.X, pady=(0, 12))

        # Paso 1: Archivo Excel
        step1_card = tk.Frame(
            steps_row,
            bg=c["card"],
            highlightbackground=c["border"],
            highlightthickness=1,
            padx=14,
            pady=12,
        )
        step1_card.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 10))

        s1_top = tk.Frame(step1_card, bg=c["card"])
        s1_top.pack(fill=tk.X, pady=(0, 8))
        ttk.Label(s1_top, text="PASO 1", style="StepBadge.TLabel").pack(side=tk.LEFT, padx=(0, 8))
        ttk.Label(s1_top, text="Selecciona tu archivo Excel (.xlsx)", style="CardTitle.TLabel").pack(side=tk.LEFT)

        s1_controls = tk.Frame(step1_card, bg=c["card"])
        s1_controls.pack(fill=tk.X)
        self.file_var = tk.StringVar()
        file_entry = ttk.Entry(s1_controls, textvariable=self.file_var, state="readonly")
        file_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))

        ttk.Button(s1_controls, text="Elegir Excel...", style="Primary.TButton", command=self.browse_file).pack(
            side=tk.LEFT, padx=(0, 6)
        )
        ttk.Button(s1_controls, text="Recalcular", style="Secondary.TButton", command=self.run_calculation).pack(
            side=tk.LEFT
        )

        # Paso 2: Informe IA
        step2_card = tk.Frame(
            steps_row,
            bg=c["card"],
            highlightbackground=c["border"],
            highlightthickness=1,
            padx=14,
            pady=12,
        )
        step2_card.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        s2_top = tk.Frame(step2_card, bg=c["card"])
        s2_top.pack(fill=tk.X, pady=(0, 8))
        ttk.Label(s2_top, text="PASO 2 (OPCIONAL)", style="StepBadge.TLabel").pack(side=tk.LEFT, padx=(0, 8))
        ttk.Label(s2_top, text="Genera el análisis escrito con IA", style="CardTitle.TLabel").pack(side=tk.LEFT)

        s2_controls = tk.Frame(step2_card, bg=c["card"])
        s2_controls.pack(fill=tk.X)
        ttk.Label(s2_controls, text="Clave API:", style="MutedCard.TLabel").pack(side=tk.LEFT, padx=(0, 6))
        self.api_key_var = tk.StringVar()
        ttk.Entry(s2_controls, textvariable=self.api_key_var, show="*", width=26).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8)
        )
        self.model_var = tk.StringVar(value="gpt-4o-mini")
        self.btn_generate = ttk.Button(
            s2_controls, text="Crear Informe IA", style="Primary.TButton", command=self.run_ai_report
        )
        self.btn_generate.pack(side=tk.LEFT)

        # --- Tarjetas de Resumen (KPIs en español claro) ---
        kpi_row = tk.Frame(main_frame, bg=c["bg"])
        kpi_row.pack(fill=tk.X, pady=(0, 12))

        self.kpi_total = self._create_kpi_card(
            kpi_row, "Total de agentes", "Registros leídos del archivo", c["primary"]
        )
        self.kpi_within = self._create_kpi_card(
            kpi_row, "En meta", "Tiempo promedio dentro del límite", "#16A34A"
        )
        self.kpi_above = self._create_kpi_card(
            kpi_row, "Fuera de meta", "Superan el tiempo permitido", "#DC2626"
        )
        self.kpi_review = self._create_kpi_card(
            kpi_row, "Revisar datos", "Filas con 0 llamadas o datos vacíos", "#D97706", last=True
        )

        # --- Pestañas ---
        self.notebook = ttk.Notebook(main_frame)
        self.notebook.pack(fill=tk.BOTH, expand=True)

        # Pestaña 1: Resultados por Agente
        tab_data = ttk.Frame(self.notebook, style="Card.TFrame", padding=12)
        self.notebook.add(tab_data, text="  1. Resultados por Agente  ")

        # Barra de filtros rápidos
        filter_bar = tk.Frame(tab_data, bg=c["card"])
        filter_bar.pack(fill=tk.X, pady=(0, 8))
        tk.Label(filter_bar, text="Mostrar:", bg=c["card"], fg=c["muted"], font=("Segoe UI", 9, "bold")).pack(
            side=tk.LEFT, padx=(0, 8)
        )

        filters = [
            ("Todos", "ALL"),
            ("Fuera de meta", "ABOVE_THRESHOLD"),
            ("En meta", "WITHIN_THRESHOLD"),
            ("Revisar datos", "REVIEW_REQUIRED"),
        ]
        for label, value in filters:
            rb = tk.Radiobutton(
                filter_bar,
                text=label,
                variable=self.filter_var,
                value=value,
                command=self._apply_filter,
                bg=c["card"],
                fg=c["text"],
                selectcolor="#DBEAFE",
                activebackground=c["card"],
                font=("Segoe UI", 9),
                indicatoron=False,
                padx=10,
                pady=3,
                relief=tk.GROOVE,
                bd=1,
            )
            rb.pack(side=tk.LEFT, padx=(0, 6))

        tk.Label(
            filter_bar,
            text="Verde = En meta   |   Rojo = Fuera de meta   |   Amarillo = Revisar datos",
            bg=c["card"],
            fg=c["muted"],
            font=("Segoe UI", 8),
        ).pack(side=tk.RIGHT)

        tree_container = ttk.Frame(tab_data, style="Card.TFrame")
        tree_container.pack(fill=tk.BOTH, expand=True)

        self.tree = ttk.Treeview(tree_container, show="headings")
        vsb = ttk.Scrollbar(tree_container, orient=tk.VERTICAL, command=self.tree.yview)
        hsb = ttk.Scrollbar(tree_container, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.tag_configure("within", background=c["success_bg"], foreground=c["success_fg"])
        self.tree.tag_configure("above", background=c["danger_bg"], foreground=c["danger_fg"])
        self.tree.tag_configure("review", background=c["warn_bg"], foreground=c["warn_fg"])

        self.tree.grid(row=0, column=0, sticky=tk.NSEW)
        vsb.grid(row=0, column=1, sticky=tk.NS)
        hsb.grid(row=1, column=0, sticky=tk.EW)
        tree_container.rowconfigure(0, weight=1)
        tree_container.columnconfigure(0, weight=1)

        # Estado vacío inicial
        self.empty_state = tk.Frame(tree_container, bg=c["card"], padx=28, pady=24)
        tk.Label(
            self.empty_state,
            text="Empieza cargando un archivo Excel",
            bg=c["card"],
            fg=c["text"],
            font=("Segoe UI", 13, "bold"),
        ).pack(pady=(0, 4))
        tk.Label(
            self.empty_state,
            text="El programa calculará automáticamente el tiempo promedio de cada agente y marcará quién necesita atención.",
            bg=c["card"],
            fg=c["muted"],
            font=("Segoe UI", 9),
        ).pack(pady=(0, 14))

        empty_btns = tk.Frame(self.empty_state, bg=c["card"])
        empty_btns.pack()
        ttk.Button(
            empty_btns, text="Elegir mi archivo Excel", style="Primary.TButton", command=self.browse_file
        ).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(
            empty_btns, text="Probar con datos de ejemplo", style="Secondary.TButton", command=self.create_sample_excel
        ).pack(side=tk.LEFT)
        self.empty_state.place(relx=0.5, rely=0.5, anchor=tk.CENTER)

        data_actions = ttk.Frame(tab_data, style="Card.TFrame")
        data_actions.pack(fill=tk.X, pady=(10, 0))
        ttk.Button(
            data_actions, text="Generar Excel de ejemplo", style="Secondary.TButton", command=self.create_sample_excel
        ).pack(side=tk.LEFT)
        ttk.Button(
            data_actions, text="Guardar tabla en Excel", style="Secondary.TButton", command=self.export_calculated_excel
        ).pack(side=tk.RIGHT)

        # Pestaña 2: Informe Ejecutivo IA
        tab_report = ttk.Frame(self.notebook, style="Card.TFrame", padding=12)
        self.notebook.add(tab_report, text="  2. Informe Ejecutivo (IA)  ")

        text_border = tk.Frame(tab_report, bg=c["border"], padx=1, pady=1)
        text_border.pack(fill=tk.BOTH, expand=True)

        self.report_text = scrolledtext.ScrolledText(
            text_border,
            wrap=tk.WORD,
            font=("Segoe UI", 10),
            bg="#FAFBFD",
            fg=c["text"],
            insertbackground=c["text"],
            relief=tk.FLAT,
            padx=14,
            pady=14,
        )
        self.report_text.insert(
            tk.END,
            "Aquí aparecerá el informe redactado por la inteligencia artificial.\n\n"
            "1. Primero carga tu archivo Excel.\n"
            "2. Ingresa tu Clave API en la parte superior y presiona 'Crear Informe IA'.",
        )
        self.report_text.pack(fill=tk.BOTH, expand=True)

        report_actions = ttk.Frame(tab_report, style="Card.TFrame")
        report_actions.pack(fill=tk.X, pady=(10, 0))
        ttk.Button(report_actions, text="Copiar texto", style="Secondary.TButton", command=self.copy_report).pack(
            side=tk.LEFT
        )
        ttk.Button(report_actions, text="Guardar informe (.md)", style="Primary.TButton", command=self.save_report).pack(
            side=tk.RIGHT
        )

        # Pestaña 3: Enviar por Correo
        tab_mail = ttk.Frame(self.notebook, style="Card.TFrame", padding=18)
        self.notebook.add(tab_mail, text="  3. Enviar por Correo  ")

        ttk.Label(
            tab_mail,
            text="Envía el informe generado directamente al correo del supervisor.",
            style="MutedCard.TLabel",
        ).pack(anchor=tk.W, pady=(0, 14))

        mail_grid = ttk.Frame(tab_mail, style="Card.TFrame")
        mail_grid.pack(fill=tk.X)

        self.smtp_server_var = tk.StringVar()
        self.smtp_port_var = tk.StringVar(value="587")
        self.smtp_user_var = tk.StringVar()
        self.smtp_pass_var = tk.StringVar()
        self.to_email_var = tk.StringVar()
        self.subject_var = tk.StringVar(value="Reporte de Desempeño de Agentes (AHT)")

        fields = [
            ("Tu correo (remitente)", self.smtp_user_var, False, 46),
            ("Contraseña de aplicación", self.smtp_pass_var, True, 46),
            ("Correo del destinatario", self.to_email_var, False, 46),
            ("Asunto del mensaje", self.subject_var, False, 56),
            ("Servidor de correo (SMTP)", self.smtp_server_var, False, 32),
            ("Puerto", self.smtp_port_var, False, 12),
        ]
        for idx, (label, var, is_secret, width) in enumerate(fields):
            ttk.Label(mail_grid, text=label, style="CardLabel.TLabel").grid(
                row=idx, column=0, sticky=tk.W, pady=6, padx=(0, 14)
            )
            entry = ttk.Entry(mail_grid, textvariable=var, width=width, show="*" if is_secret else "")
            entry.grid(row=idx, column=1, sticky=tk.W, pady=6)

        ttk.Button(
            tab_mail, text="Enviar informe ahora", style="Primary.TButton", command=self.run_send_email
        ).pack(anchor=tk.W, pady=(16, 0))

        # --- Barra de estado inferior ---
        status_bar = tk.Frame(
            main_frame,
            bg=c["card"],
            highlightbackground=c["border"],
            highlightthickness=1,
            padx=12,
            pady=6,
        )
        status_bar.pack(fill=tk.X, pady=(12, 0))

        self.status_dot = tk.Canvas(status_bar, width=10, height=10, bg=c["card"], highlightthickness=0)
        self.status_dot.create_oval(1, 1, 9, 9, fill="#16A34A", outline="")
        self.status_dot.pack(side=tk.LEFT, padx=(0, 8))

        self.status_var = tk.StringVar(value="Listo — Haz clic en 'Elegir Excel...' o prueba con datos de ejemplo.")
        tk.Label(status_bar, textvariable=self.status_var, bg=c["card"], fg=c["muted"], font=("Segoe UI", 9)).pack(
            side=tk.LEFT
        )

    def _set_status(self, message: str, level: str = "ready") -> None:
        color_map = {"ready": "#16A34A", "busy": "#2563EB", "error": "#DC2626"}
        self.status_dot.delete("all")
        self.status_dot.create_oval(1, 1, 9, 9, fill=color_map.get(level, "#16A34A"), outline="")
        self.status_var.set(message)

    def _load_defaults(self) -> None:
        default_excel = r"C:\n8n-data\call_center_agent_aht_data.xlsx"
        if os.path.exists(default_excel):
            self.file_var.set(default_excel)
            self.run_calculation()

        self.api_key_var.set(os.getenv("OPENAI_API_KEY", ""))
        self.model_var.set(os.getenv("OPENAI_MODEL", "gpt-4o-mini"))
        self.smtp_server_var.set(os.getenv("SMTP_SERVER", "smtp.gmail.com"))
        self.smtp_port_var.set(os.getenv("SMTP_PORT", "587"))
        self.smtp_user_var.set(os.getenv("SMTP_USER", ""))
        self.smtp_pass_var.set(os.getenv("SMTP_PASSWORD", ""))
        self.to_email_var.set(os.getenv("DEFAULT_RECIPIENT", ""))

    def browse_file(self) -> None:
        path = filedialog.askopenfilename(
            title="Seleccionar archivo Excel de agentes",
            filetypes=[("Archivos Excel", "*.xlsx"), ("Todos los archivos", "*.*")],
        )
        if path:
            self.file_var.set(path)
            self.run_calculation()  # Calcula automáticamente al elegir el archivo

    def create_sample_excel(self) -> None:
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Archivos Excel", "*.xlsx")],
            initialfile="datos_agentes_ejemplo.xlsx",
            title="Guardar archivo Excel de ejemplo",
        )
        if not path:
            return

        sample_data = [
            {
                "agent_id": "AG-001",
                "agent_name": "Laura Gómez",
                "calls_handled": 45,
                "talk_time_seconds": 8100,
                "hold_time_seconds": 1350,
                "wrapup_time_seconds": 1800,
                "aht_threshold_seconds": 260,
            },
            {
                "agent_id": "AG-002",
                "agent_name": "Carlos Ruiz",
                "calls_handled": 38,
                "talk_time_seconds": 9120,
                "hold_time_seconds": 2280,
                "wrapup_time_seconds": 1900,
                "aht_threshold_seconds": 260,
            },
            {
                "agent_id": "AG-003",
                "agent_name": "Sofía Méndez",
                "calls_handled": 50,
                "talk_time_seconds": 8500,
                "hold_time_seconds": 900,
                "wrapup_time_seconds": 1500,
                "aht_threshold_seconds": 260,
            },
            {
                "agent_id": "AG-004",
                "agent_name": "Andrés Torres",
                "calls_handled": 0,
                "talk_time_seconds": 1200,
                "hold_time_seconds": 300,
                "wrapup_time_seconds": 200,
                "aht_threshold_seconds": 260,
            },
        ]
        pd.DataFrame(sample_data).to_excel(path, index=False, engine="openpyxl")
        self.file_var.set(path)
        self.run_calculation()

    def run_calculation(self) -> None:
        try:
            df_processed, records = load_and_calculate_aht(self.file_var.get().strip())
            self.df_processed = df_processed
            self.processed_records = records
            self.filter_var.set("ALL")

            self._populate_table(records)

            above = sum(1 for r in records if r.get("status") == "ABOVE_THRESHOLD")
            within = sum(1 for r in records if r.get("status") == "WITHIN_THRESHOLD")
            review = sum(1 for r in records if r.get("status") == "REVIEW_REQUIRED")

            self.kpi_total.set(str(len(records)))
            self.kpi_within.set(str(within))
            self.kpi_above.set(str(above))
            self.kpi_review.set(str(review))

            self._set_status(
                f"Listo: {len(records)} agentes analizados ({within} en meta, {above} fuera de meta, {review} por revisar).",
                "ready",
            )
            self.notebook.select(0)
        except Exception as exc:
            messagebox.showerror("No se pudo leer el archivo", str(exc))
            self._set_status("Error al leer el archivo Excel.", "error")

    def _apply_filter(self) -> None:
        if not self.processed_records:
            return
        selected = self.filter_var.get()
        if selected == "ALL":
            filtered = self.processed_records
        else:
            filtered = [r for r in self.processed_records if r.get("status") == selected]
        self._populate_table(filtered)

    def _format_row_for_display(self, rec: dict[str, Any]) -> list[str]:
        calls = _to_finite_number(rec.get("calls_handled"))
        diff = _to_finite_number(rec.get("aht_difference_seconds"))
        diff_str = "—"
        if diff is not None:
            prefix = "+" if diff > 0 else ""
            diff_str = f"{prefix}{int(round(diff))}s"

        mapped = {
            "agent_id": str(rec.get("agent_id") or "—"),
            "agent_name": str(rec.get("agent_name") or "Sin nombre"),
            "status_label": str(rec.get("status_label") or "—"),
            "calls_handled": str(int(calls)) if calls is not None else "—",
            "calculated_aht_fmt": _format_seconds_human(_to_finite_number(rec.get("calculated_aht_seconds"))),
            "threshold_fmt": _format_seconds_human(_to_finite_number(rec.get("aht_threshold_seconds"))),
            "difference_fmt": diff_str,
            "talk_fmt": _format_seconds_human(_to_finite_number(rec.get("talk_time_seconds"))),
            "hold_fmt": _format_seconds_human(_to_finite_number(rec.get("hold_time_seconds"))),
            "wrap_fmt": _format_seconds_human(_to_finite_number(rec.get("wrapup_time_seconds"))),
            "validation_message": str(rec.get("validation_message") or ""),
        }
        return [mapped[col_key] for col_key, _, _, _ in self.DISPLAY_COLUMNS]

    def _populate_table(self, records: list[dict[str, Any]]) -> None:
        self.tree.delete(*self.tree.get_children())
        if not self.processed_records:
            self.empty_state.place(relx=0.5, rely=0.5, anchor=tk.CENTER)
            return

        self.empty_state.place_forget()
        col_keys = [c[0] for c in self.DISPLAY_COLUMNS]
        self.tree["columns"] = col_keys

        for col_key, col_title, col_width, col_anchor in self.DISPLAY_COLUMNS:
            self.tree.heading(col_key, text=col_title)
            self.tree.column(col_key, width=col_width, minwidth=65, anchor=col_anchor)

        for rec in records:
            values = self._format_row_for_display(rec)
            status = rec.get("status")
            if status == "WITHIN_THRESHOLD":
                tag = "within"
            elif status == "ABOVE_THRESHOLD":
                tag = "above"
            else:
                tag = "review"
            self.tree.insert("", tk.END, values=values, tags=(tag,))

    def run_ai_report(self) -> None:
        if not self.processed_records:
            messagebox.showinfo("Primero carga un archivo", "Selecciona primero un archivo Excel para analizar.")
            return

        api_key = self.api_key_var.get()
        model = self.model_var.get()

        self.btn_generate.config(state=tk.DISABLED)
        self._set_status("Redacting informe con inteligencia artificial... por favor espera.", "busy")

        def worker() -> None:
            try:
                report = generate_bpo_report(self.processed_records, api_key=api_key, model=model)
                self.root.after(0, lambda: self._on_report_success(report))
            except Exception as exc:
                self.root.after(0, lambda err=exc: self._on_report_error(str(err)))

        threading.Thread(target=worker, daemon=True).start()

    def _on_report_success(self, report: str) -> None:
        self.btn_generate.config(state=tk.NORMAL)
        self.report_text.delete("1.0", tk.END)
        self.report_text.insert(tk.END, report)
        self._set_status("Informe generado correctamente.", "ready")
        self.notebook.select(1)

    def _on_report_error(self, error_msg: str) -> None:
        self.btn_generate.config(state=tk.NORMAL)
        messagebox.showerror("No se pudo generar el informe", error_msg)
        self._set_status("Error al generar el informe.", "error")

    def copy_report(self) -> None:
        content = self.report_text.get("1.0", tk.END).strip()
        if not content:
            messagebox.showwarning("Sin informe", "Primero genera un informe para poder copiarlo.")
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(content)
        self._set_status("Informe copiado al portapapeles.", "ready")

    def save_report(self) -> None:
        content = self.report_text.get("1.0", tk.END).strip()
        if not content:
            messagebox.showwarning("Sin informe", "Primero genera un informe para poder guardarlo.")
            return

        path = filedialog.asksaveasfilename(
            defaultextension=".md",
            filetypes=[("Markdown", "*.md"), ("Texto plano", "*.txt")],
            initialfile="informe_desempeno_agentes.md",
        )
        if path:
            with open(path, "w", encoding="utf-8") as f:
                f.write(content)
            self._set_status(f"Informe guardado en: {path}", "ready")

    def export_calculated_excel(self) -> None:
        if self.df_processed is None or self.df_processed.empty:
            messagebox.showwarning("Sin datos", "Primero carga un archivo Excel.")
            return

        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Archivos Excel", "*.xlsx")],
            initialfile="resultados_aht_calculados.xlsx",
        )
        if path:
            self.df_processed.to_excel(path, index=False, engine="openpyxl")
            self._set_status(f"Resultados guardados en: {path}", "ready")

    def run_send_email(self) -> None:
        body = self.report_text.get("1.0", tk.END).strip()
        if not body or body.startswith("Aquí aparecerá el informe"):
            messagebox.showwarning("Sin informe", "Genera primero el informe en el Paso 2 antes de enviarlo.")
            return

        try:
            send_report_email(
                smtp_server=self.smtp_server_var.get().strip(),
                smtp_port=int(self.smtp_port_var.get().strip() or "587"),
                smtp_user=self.smtp_user_var.get().strip(),
                smtp_password=self.smtp_pass_var.get(),
                to_email=self.to_email_var.get().strip(),
                subject=self.subject_var.get().strip() or "Reporte de Desempeño de Agentes",
                body=body,
            )
            messagebox.showinfo("Correo enviado", "El informe fue enviado correctamente.")
            self._set_status("Correo enviado correctamente.", "ready")
        except Exception as exc:
            messagebox.showerror("No se pudo enviar el correo", str(exc))
            self._set_status("Error al enviar el correo.", "error")


if __name__ == "__main__":
    root = tk.Tk()
    app = AgentPerformanceApp(root)
    root.mainloop()  