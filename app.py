import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from docx import Document
from docx2txt import process as docx2txt_process
from pypdf import PdfReader
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas


SUPPORTED_EXTENSIONS = [".pdf", ".txt", ".md", ".docx"]


class ConversionError(Exception):
    pass


def read_text_from_file(file_path: Path) -> str:
    suffix = file_path.suffix.lower()

    if suffix == ".txt" or suffix == ".md":
        return file_path.read_text(encoding="utf-8", errors="ignore")

    if suffix == ".pdf":
        try:
            reader = PdfReader(str(file_path))
            chunks = []
            for page in reader.pages:
                chunks.append(page.extract_text() or "")
            return "\n\n".join(chunks).strip()
        except Exception as exc:
            raise ConversionError(f"Falha ao ler PDF: {exc}") from exc

    if suffix == ".docx":
        try:
            return docx2txt_process(str(file_path)).strip()
        except Exception as exc:
            raise ConversionError(f"Falha ao ler DOCX: {exc}") from exc

    raise ConversionError(f"Formato de entrada nao suportado: {suffix}")


def save_text_as_txt(text: str, output_path: Path) -> None:
    output_path.write_text(text, encoding="utf-8")


def save_text_as_md(text: str, output_path: Path) -> None:
    output_path.write_text(text, encoding="utf-8")


def save_text_as_docx(text: str, output_path: Path) -> None:
    try:
        doc = Document()
        for paragraph in text.split("\n"):
            doc.add_paragraph(paragraph)
        doc.save(str(output_path))
    except Exception as exc:
        raise ConversionError(f"Falha ao criar DOCX: {exc}") from exc


def save_text_as_pdf(text: str, output_path: Path) -> None:
    try:
        c = canvas.Canvas(str(output_path), pagesize=A4)
        width, height = A4

        margin_x = 48
        margin_y = 50
        line_height = 14

        text_object = c.beginText(margin_x, height - margin_y)
        text_object.setFont("Helvetica", 11)

        max_chars = 95
        for raw_line in text.splitlines() or [""]:
            line = raw_line
            while len(line) > max_chars:
                text_object.textLine(line[:max_chars])
                line = line[max_chars:]

                if text_object.getY() <= margin_y:
                    c.drawText(text_object)
                    c.showPage()
                    text_object = c.beginText(margin_x, height - margin_y)
                    text_object.setFont("Helvetica", 11)

            text_object.textLine(line)

            if text_object.getY() <= margin_y:
                c.drawText(text_object)
                c.showPage()
                text_object = c.beginText(margin_x, height - margin_y)
                text_object.setFont("Helvetica", 11)

        c.drawText(text_object)
        c.save()
    except Exception as exc:
        raise ConversionError(f"Falha ao criar PDF: {exc}") from exc


def convert_file(input_path: Path, output_path: Path) -> None:
    input_ext = input_path.suffix.lower()
    output_ext = output_path.suffix.lower()

    if input_ext not in SUPPORTED_EXTENSIONS:
        raise ConversionError(f"Formato de entrada nao suportado: {input_ext}")

    if output_ext not in SUPPORTED_EXTENSIONS:
        raise ConversionError(f"Formato de saida nao suportado: {output_ext}")

    if input_ext == output_ext:
        raise ConversionError("Escolha um formato de saida diferente do formato de entrada.")

    text = read_text_from_file(input_path)

    if output_ext == ".txt":
        save_text_as_txt(text, output_path)
        return

    if output_ext == ".md":
        save_text_as_md(text, output_path)
        return

    if output_ext == ".docx":
        save_text_as_docx(text, output_path)
        return

    if output_ext == ".pdf":
        save_text_as_pdf(text, output_path)
        return

    raise ConversionError(f"Conversao nao implementada para: {output_ext}")


class FileConverterApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Conversor de Arquivos")
        self.root.geometry("980x620")
        self.root.minsize(900, 560)

        self.input_path = tk.StringVar()
        self.output_dir = tk.StringVar(value=str(Path.home() / "Desktop"))
        self.output_format = tk.StringVar(value=".txt")
        self.status_text = tk.StringVar(value="Selecione um arquivo para iniciar.")
        self.progress_value = tk.IntVar(value=0)

        self._configure_theme()
        self._build_ui()

    def _configure_theme(self) -> None:
        style = ttk.Style(self.root)
        style.theme_use("clam")

        self.root.configure(bg="#f0f4fa")
        style.configure("Root.TFrame", background="#f0f4fa")
        style.configure("Sidebar.TFrame", background="#0f2741")
        style.configure("MainCard.TFrame", background="#ffffff")
        style.configure("SoftCard.TFrame", background="#eaf2ff")

        style.configure("Header.TLabel", font=("Trebuchet MS", 22, "bold"), background="#0f2741", foreground="#f5fbff")
        style.configure("SubHeader.TLabel", font=("Trebuchet MS", 10), background="#0f2741", foreground="#bad3ec")
        style.configure("Badge.TLabel", font=("Trebuchet MS", 10, "bold"), background="#17395d", foreground="#f0f7ff", padding=(10, 5))

        style.configure("MainTitle.TLabel", font=("Trebuchet MS", 18, "bold"), background="#ffffff", foreground="#162a3c")
        style.configure("Title.TLabel", font=("Trebuchet MS", 11, "bold"), background="#ffffff", foreground="#1f3b52")
        style.configure("Body.TLabel", font=("Trebuchet MS", 10), background="#ffffff", foreground="#48657d")
        style.configure("Hint.TLabel", font=("Trebuchet MS", 9), background="#eaf2ff", foreground="#31506b")

        style.configure("Primary.TButton", font=("Trebuchet MS", 10, "bold"), padding=(14, 10), background="#ff7a31", foreground="white", borderwidth=0)
        style.map("Primary.TButton", background=[("active", "#e26622")])

        style.configure("Secondary.TButton", font=("Trebuchet MS", 10), padding=(12, 9), background="#e5edf7", foreground="#244154", borderwidth=0)
        style.map("Secondary.TButton", background=[("active", "#d5e2f0")])

        style.configure("Accent.Horizontal.TProgressbar", troughcolor="#d9e5f4", background="#ff7a31", bordercolor="#d9e5f4", lightcolor="#ff7a31", darkcolor="#ff7a31")
        style.configure("Accent.TCombobox", padding=8)
        style.configure("Path.TEntry", padding=8)

    def _build_ui(self) -> None:
        root_wrap = ttk.Frame(self.root, style="Root.TFrame", padding=18)
        root_wrap.pack(fill="both", expand=True)
        root_wrap.columnconfigure(0, weight=0)
        root_wrap.columnconfigure(1, weight=1)
        root_wrap.rowconfigure(0, weight=1)

        sidebar = ttk.Frame(root_wrap, style="Sidebar.TFrame", padding=22)
        sidebar.grid(row=0, column=0, sticky="ns", padx=(0, 16))

        ttk.Label(sidebar, text="Conversor\nMultiformato", style="Header.TLabel", justify="left").pack(anchor="w", pady=(6, 4))
        ttk.Label(sidebar, text="Transforme documentos em segundos\ncom fluxo simples e claro.", style="SubHeader.TLabel", justify="left").pack(anchor="w", pady=(0, 14))
        ttk.Label(sidebar, text="PDF  TXT  MD  DOCX", style="Badge.TLabel").pack(anchor="w", pady=(0, 18))

        tips = ttk.Frame(sidebar, style="SoftCard.TFrame", padding=12)
        tips.pack(anchor="w", fill="x")
        ttk.Label(tips, text="Fluxo recomendado", style="Hint.TLabel").pack(anchor="w")
        ttk.Label(tips, text="1. Selecione o arquivo\n2. Escolha formato de saida\n3. Clique em Converter", style="Hint.TLabel", justify="left").pack(anchor="w", pady=(6, 0))

        main_card = ttk.Frame(root_wrap, style="MainCard.TFrame", padding=24)
        main_card.grid(row=0, column=1, sticky="nsew")
        main_card.columnconfigure(0, weight=1)
        main_card.columnconfigure(1, weight=1)
        main_card.columnconfigure(2, weight=0)

        ttk.Label(main_card, text="Painel de Conversao", style="MainTitle.TLabel").grid(row=0, column=0, columnspan=3, sticky="w")
        ttk.Label(main_card, text="Escolha origem e destino para gerar seu novo arquivo.", style="Body.TLabel").grid(row=1, column=0, columnspan=3, sticky="w", pady=(2, 16))

        ttk.Label(main_card, text="Arquivo de entrada", style="Title.TLabel").grid(row=2, column=0, sticky="w", pady=(4, 6))
        self.input_entry = ttk.Entry(main_card, textvariable=self.input_path, style="Path.TEntry")
        self.input_entry.grid(row=3, column=0, columnspan=2, sticky="ew", padx=(0, 10))
        ttk.Button(main_card, text="Buscar", style="Secondary.TButton", command=self.select_input_file).grid(row=3, column=2, sticky="ew")

        ttk.Label(main_card, text="Pasta de saida", style="Title.TLabel").grid(row=4, column=0, sticky="w", pady=(16, 6))
        self.output_entry = ttk.Entry(main_card, textvariable=self.output_dir, style="Path.TEntry")
        self.output_entry.grid(row=5, column=0, columnspan=2, sticky="ew", padx=(0, 10))
        ttk.Button(main_card, text="Pasta", style="Secondary.TButton", command=self.select_output_dir).grid(row=5, column=2, sticky="ew")

        ttk.Label(main_card, text="Formato de saida", style="Title.TLabel").grid(row=6, column=0, sticky="w", pady=(16, 6))
        format_box = ttk.Combobox(main_card, textvariable=self.output_format, values=SUPPORTED_EXTENSIONS, state="readonly", style="Accent.TCombobox", width=14)
        format_box.grid(row=7, column=0, sticky="w")

        preview_card = ttk.Frame(main_card, style="SoftCard.TFrame", padding=10)
        preview_card.grid(row=7, column=1, columnspan=2, sticky="ew")
        ttk.Label(preview_card, text="Previa do arquivo final", style="Hint.TLabel").pack(anchor="w")
        self.result_name_label = ttk.Label(preview_card, text="Arquivo final: --", style="Hint.TLabel")
        self.result_name_label.pack(anchor="w", pady=(4, 0))

        self.progress = ttk.Progressbar(main_card, orient="horizontal", mode="determinate", maximum=100, variable=self.progress_value, style="Accent.Horizontal.TProgressbar")
        self.progress.grid(row=8, column=0, columnspan=3, sticky="ew", pady=(22, 8))

        self.status = ttk.Label(main_card, textvariable=self.status_text, style="Body.TLabel")
        self.status.grid(row=9, column=0, columnspan=3, sticky="w", pady=(2, 12))

        action_row = ttk.Frame(main_card, style="MainCard.TFrame")
        action_row.grid(row=10, column=0, columnspan=3, sticky="ew")
        action_row.columnconfigure(0, weight=1)
        action_row.columnconfigure(1, weight=1)

        ttk.Button(action_row, text="Converter agora", style="Primary.TButton", command=self.start_conversion).grid(row=0, column=0, sticky="ew", padx=(0, 7))
        ttk.Button(action_row, text="Limpar campos", style="Secondary.TButton", command=self.clear_form).grid(row=0, column=1, sticky="ew", padx=(7, 0))

        self.input_path.trace_add("write", self._update_preview_name)
        self.output_format.trace_add("write", self._update_preview_name)

    def select_input_file(self) -> None:
        filetypes = [
            ("Documentos", "*.pdf *.txt *.md *.docx"),
            ("Todos os arquivos", "*.*"),
        ]
        selected = filedialog.askopenfilename(title="Escolha o arquivo", filetypes=filetypes)
        if selected:
            self.input_path.set(selected)
            self.status_text.set("Arquivo selecionado com sucesso.")

    def select_output_dir(self) -> None:
        selected = filedialog.askdirectory(title="Escolha a pasta de destino")
        if selected:
            self.output_dir.set(selected)
            self.status_text.set("Pasta de saida atualizada.")

    def _update_preview_name(self, *_args) -> None:
        raw_input = self.input_path.get().strip()
        if not raw_input:
            self.result_name_label.config(text="Arquivo final: --")
            return

        source = Path(raw_input)
        final_name = f"{source.stem}_convertido{self.output_format.get()}"
        self.result_name_label.config(text=f"Arquivo final: {final_name}")

    def clear_form(self) -> None:
        self.input_path.set("")
        self.output_format.set(".txt")
        self.progress_value.set(0)
        self.status_text.set("Campos limpos. Selecione um novo arquivo.")

    def start_conversion(self) -> None:
        raw_input = self.input_path.get().strip()
        raw_output_dir = self.output_dir.get().strip()
        out_format = self.output_format.get().strip().lower()

        if not raw_input:
            messagebox.showwarning("Atencao", "Selecione um arquivo de entrada.")
            return

        if not raw_output_dir:
            messagebox.showwarning("Atencao", "Selecione uma pasta de saida.")
            return

        input_path = Path(raw_input)
        output_dir = Path(raw_output_dir)

        if not input_path.exists() or not input_path.is_file():
            messagebox.showerror("Erro", "Arquivo de entrada invalido.")
            return

        if not output_dir.exists() or not output_dir.is_dir():
            messagebox.showerror("Erro", "Pasta de saida invalida.")
            return

        output_path = output_dir / f"{input_path.stem}_convertido{out_format}"

        self.progress_value.set(10)
        self.status_text.set("Preparando conversao...")

        worker = threading.Thread(target=self._run_conversion, args=(input_path, output_path), daemon=True)
        worker.start()

    def _run_conversion(self, input_path: Path, output_path: Path) -> None:
        try:
            self.root.after(100, lambda: self.progress_value.set(35))
            self.root.after(100, lambda: self.status_text.set("Convertendo arquivo..."))

            convert_file(input_path, output_path)

            self.root.after(100, lambda: self.progress_value.set(100))
            self.root.after(100, lambda: self.status_text.set(f"Sucesso! Arquivo salvo em: {output_path}"))
            self.root.after(100, lambda: messagebox.showinfo("Conversao concluida", f"Arquivo gerado:\n{output_path}"))
        except ConversionError as exc:
            self.root.after(100, lambda: self.progress_value.set(0))
            self.root.after(100, lambda: self.status_text.set("Falha na conversao."))
            self.root.after(100, lambda: messagebox.showerror("Erro na conversao", str(exc)))
        except Exception as exc:  # Unexpected fallback.
            self.root.after(100, lambda: self.progress_value.set(0))
            self.root.after(100, lambda: self.status_text.set("Erro inesperado durante a conversao."))
            self.root.after(100, lambda: messagebox.showerror("Erro inesperado", str(exc)))


def main() -> None:
    root = tk.Tk()
    app = FileConverterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
