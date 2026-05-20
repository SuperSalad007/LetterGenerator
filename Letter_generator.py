import os
import shutil
from datetime import datetime
from tkinter import *
from tkinter import ttk, messagebox
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH


# ------------------------------------------------------------
# Функции для работы с DOCX
# ------------------------------------------------------------

def set_default_styles(doc):
    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style.font.size = Pt(12)
    style.paragraph_format.space_after = Pt(0)
    style.paragraph_format.line_spacing = 1.15


def replace_placeholders_in_paragraph(paragraph, replacements):
    text = paragraph.text
    new_text = text
    for key, value in replacements.items():
        new_text = new_text.replace(f"{{{key}}}", value)
    if new_text != text:
        paragraph.clear()
        paragraph.add_run(new_text)


def process_paragraphs(element, replacements):
    if hasattr(element, 'paragraphs'):
        for para in element.paragraphs:
            replace_placeholders_in_paragraph(para, replacements)
    if hasattr(element, 'tables'):
        for table in element.tables:
            for row in table.rows:
                for cell in row.cells:
                    process_paragraphs(cell, replacements)
    if hasattr(element, 'sections'):
        for section in element.sections:
            for header in [section.header, section.first_page_header, section.even_page_header]:
                if header:
                    process_paragraphs(header, replacements)
            for footer in [section.footer, section.first_page_footer, section.even_page_footer]:
                if footer:
                    process_paragraphs(footer, replacements)


def add_appendix(doc, title, content, num, pages=None):
    doc.add_page_break()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    if pages and pages > 0:
        p.add_run(f"Приложение {num} на {pages} л.")
    else:
        p.add_run(f"Приложение {num}")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(title)
    run.bold = True
    run.font.size = Pt(14)
    doc.add_paragraph(content)


def generate_document(template_path, output_path, data, attachments):
    shutil.copy2(template_path, output_path)
    doc = Document(output_path)
    replacements = data.copy()
    if 'DATE' not in replacements or not replacements['DATE']:
        replacements['DATE'] = datetime.now().strftime("%d.%m.%Y")
    if attachments:
        attach_lines = []
        for i, att in enumerate(attachments, 1):
            pages_str = f" на {att['pages']} л." if att.get('pages') else ""
            attach_lines.append(f"{i}. {att['title']}{pages_str}")
        replacements['ATTACHMENTS_LIST'] = "\n".join(attach_lines)
    else:
        replacements['ATTACHMENTS_LIST'] = "отсутствуют"
    process_paragraphs(doc, replacements)
    doc.save(output_path)
    if attachments:
        doc = Document(output_path)
        for i, att in enumerate(attachments, 1):
            add_appendix(doc, att['title'], att['content'], i, att.get('pages'))
        doc.save(output_path)


def insert_logo(doc, logo_path):
    try:
        if os.path.exists(logo_path):
            paragraph = doc.paragraphs[0] if doc.paragraphs else doc.add_paragraph()
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = paragraph.add_run()
            run.add_picture(logo_path, width=Inches(1.5))
            doc.add_paragraph()
            return True
    except Exception as e:
        print(f"Не удалось вставить логотип: {e}")
    return False


def create_default_template(template_path):
    """Создаёт шаблон с нуля (перезаписывает существующий)"""
    doc = Document()
    set_default_styles(doc)

    # Логотип
    for logo_name in ["logo.png", "logo.jpg", "logo.jpeg"]:
        if insert_logo(doc, logo_name):
            break

    # Шапка организации
    heading = doc.add_paragraph()
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = heading.add_run("{SENDER_ORG}")
    run.bold = True
    run.font.size = Pt(16)
    doc.add_paragraph("{SENDER_INN_KPP_OGRN}", style='Normal')
    doc.add_paragraph("{SENDER_ADDRESS}", style='Normal')
    phone_fax = "{SENDER_PHONE}"
    if "{SENDER_FAX}" in locals():
        phone_fax += "   Факс: {SENDER_FAX}"
    doc.add_paragraph(phone_fax, style='Normal')
    doc.add_paragraph("E-mail: {SENDER_EMAIL}", style='Normal')
    doc.add_paragraph()


    # Разделительная линия
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run("______________________________________________")
    doc.add_paragraph()

    # Блок даты и исходящего номера
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.add_run(f"{'{DATE}'}   № {'{OUTGOING_NUMBER}'}")
    doc.add_paragraph()

    # Ссылка на входящий документ
    p = doc.add_paragraph()
    p.add_run(f"На № {'{INCOMING_NUMBER}'} от {'{INCOMING_DATE}'}")
    doc.add_paragraph()

    # Адресат
    doc.add_paragraph("Генеральному директору")
    doc.add_paragraph("{RECIPIENT_COMPANY}")
    doc.add_paragraph("{RECIPIENT_POST} {RECIPIENT_NAME}")
    doc.add_paragraph()

    # Текст письма
    doc.add_paragraph("Уважаемый {RECIPIENT_NAME}!")
    doc.add_paragraph()
    doc.add_paragraph("{BODY_TEXT}")
    doc.add_paragraph()
    doc.add_paragraph("С уважением,")
    doc.add_paragraph()

    # Подпись
    p = doc.add_paragraph()
    p.add_run("{SENDER_POST}").bold = True
    doc.add_paragraph()
    doc.add_paragraph("__________________   {SENDER_NAME}")
    doc.add_paragraph()

    # Приложение
    doc.add_paragraph(f"Приложение: {{ATTACHMENTS_LIST}}")

    doc.save(template_path)
    print(f"Шаблон создан: {template_path}")


# ------------------------------------------------------------
# GUI приложения с подсказками и редактируемой шапкой
# ------------------------------------------------------------

class PlaceholderEntry(ttk.Entry):
    """Поле ввода с серой подсказкой (placeholder)"""

    def __init__(self, parent, placeholder, *args, **kwargs):
        super().__init__(parent, *args, **kwargs)
        self.placeholder = placeholder
        self.default_fg = self['foreground']
        self.bind("<FocusIn>", self._clear_placeholder)
        self.bind("<FocusOut>", self._set_placeholder)
        self._set_placeholder()

    def _clear_placeholder(self, event=None):
        if self.get() == self.placeholder:
            self.delete(0, END)
            self['foreground'] = self.default_fg

    def _set_placeholder(self, event=None):
        if not self.get():
            self.insert(0, self.placeholder)
            self['foreground'] = 'gray'

    def get_value(self):
        """Возвращает введённое значение или пустую строку, если это placeholder"""
        val = super().get()
        return "" if val == self.placeholder else val


class LetterGeneratorApp:
    def __init__(self, root):
        self.root = root
        root.title("Генератор писем")
        root.geometry("1200x700")

        self.template_path = "template.docx"
        self.output_path = "generated_letter.docx"

        # Если шаблона нет – создаём
        if not os.path.exists(self.template_path):
            create_default_template(self.template_path)

        self.attachments = []
        self.create_widgets()
        self.update_preview()

    def reset_template(self):
        """Сбросить шаблон к заводскому состоянию"""
        if messagebox.askyesno("Сброс шаблона",
                               "Это действие перезапишет существующий шаблон документа.\nВы потеряете ручные правки в template.docx.\nПродолжить?"):
            create_default_template(self.template_path)
            messagebox.showinfo("Успех", "Шаблон сброшен до заводского")

    def create_widgets(self):
        main_pane = ttk.PanedWindow(self.root, orient=HORIZONTAL)
        main_pane.pack(fill=BOTH, expand=True)

        left_frame = ttk.Frame(main_pane)
        main_pane.add(left_frame, weight=3)
        right_frame = ttk.Frame(main_pane)
        main_pane.add(right_frame, weight=2)

        notebook = ttk.Notebook(left_frame)
        notebook.pack(fill=BOTH, expand=True, padx=5, pady=5)

        # --- Вкладка "Отправитель" (расширенная) ---
        sender_tab = ttk.Frame(notebook)
        notebook.add(sender_tab, text="Отправитель")

        row = 0
        ttk.Label(sender_tab, text="Название организации:*").grid(row=row, column=0, sticky=W, pady=2)
        self.sender_org = PlaceholderEntry(sender_tab, "ООО «Рога и копыта»", width=50)
        self.sender_org.grid(row=row, column=1, pady=2)
        row += 1

        ttk.Label(sender_tab, text="ИНН / КПП / ОГРН:").grid(row=row, column=0, sticky=W, pady=2)
        self.sender_inn = PlaceholderEntry(sender_tab, "ИНН 7712345678, КПП 771201001, ОГРН 1234567890123", width=50)
        self.sender_inn.grid(row=row, column=1, pady=2)
        row += 1

        ttk.Label(sender_tab, text="Адрес:").grid(row=row, column=0, sticky=W, pady=2)
        self.sender_address = PlaceholderEntry(sender_tab, "127000, г. Москва, ул. Примерная, д. 1", width=50)
        self.sender_address.grid(row=row, column=1, pady=2)
        row += 1

        ttk.Label(sender_tab, text="Телефон:").grid(row=row, column=0, sticky=W, pady=2)
        self.sender_phone = PlaceholderEntry(sender_tab, "(495) 123-45-67", width=50)
        self.sender_phone.grid(row=row, column=1, pady=2)
        row += 1

        ttk.Label(sender_tab, text="Факс:").grid(row=row, column=0, sticky=W, pady=2)
        self.sender_fax = PlaceholderEntry(sender_tab, "(495) 123-45-68", width=50)
        self.sender_fax.grid(row=row, column=1, pady=2)
        row += 1

        ttk.Label(sender_tab, text="E-mail:").grid(row=row, column=0, sticky=W, pady=2)
        self.sender_email = PlaceholderEntry(sender_tab, "info@company.ru", width=50)
        self.sender_email.grid(row=row, column=1, pady=2)
        row += 1

        ttk.Label(sender_tab, text="Должность отправителя:").grid(row=row, column=0, sticky=W, pady=2)
        self.sender_post = PlaceholderEntry(sender_tab, "Генеральный директор", width=50)
        self.sender_post.grid(row=row, column=1, pady=2)
        row += 1

        ttk.Label(sender_tab, text="ФИО отправителя:").grid(row=row, column=0, sticky=W, pady=2)
        self.sender_name = PlaceholderEntry(sender_tab, "Иванов И.И.", width=50)
        self.sender_name.grid(row=row, column=1, pady=2)
        row += 1

        ttk.Label(sender_tab, text="Исходящий номер:").grid(row=row, column=0, sticky=W, pady=2)
        self.outgoing_number = PlaceholderEntry(sender_tab, "12-05/2025", width=30)
        self.outgoing_number.grid(row=row, column=1, sticky=W, pady=2)

        # --- Вкладка "Получатель" ---
        recipient_tab = ttk.Frame(notebook)
        notebook.add(recipient_tab, text="Получатель")

        ttk.Label(recipient_tab, text="Компания получателя:").grid(row=0, column=0, sticky=W, pady=2)
        self.recipient_company = PlaceholderEntry(recipient_tab, "ООО «Интеграл»", width=50)
        self.recipient_company.grid(row=0, column=1, pady=2)

        ttk.Label(recipient_tab, text="Должность получателя:").grid(row=1, column=0, sticky=W, pady=2)
        self.recipient_post = PlaceholderEntry(recipient_tab, "Генеральному директору", width=50)
        self.recipient_post.grid(row=1, column=1, pady=2)

        ttk.Label(recipient_tab, text="ФИО получателя:*").grid(row=2, column=0, sticky=W, pady=2)
        self.recipient_name = PlaceholderEntry(recipient_tab, "Петров П.П.", width=50)
        self.recipient_name.grid(row=2, column=1, pady=2)

        ttk.Label(recipient_tab, text="Входящий номер:").grid(row=3, column=0, sticky=W, pady=2)
        self.incoming_number = PlaceholderEntry(recipient_tab, "05/03-2025", width=30)
        self.incoming_number.grid(row=3, column=1, sticky=W, pady=2)

        ttk.Label(recipient_tab, text="Входящая дата:").grid(row=4, column=0, sticky=W, pady=2)
        self.incoming_date = PlaceholderEntry(recipient_tab, "15.03.2025", width=30)
        self.incoming_date.grid(row=4, column=1, sticky=W, pady=2)

        # --- Вкладка "Текст письма" ---
        body_tab = ttk.Frame(notebook)
        notebook.add(body_tab, text="Текст письма")

        ttk.Label(body_tab, text="Тема письма:*").grid(row=0, column=0, sticky=W, pady=2)
        self.subject = PlaceholderEntry(body_tab, "О выполнении лабораторных работ", width=70)
        self.subject.grid(row=0, column=1, pady=2)

        ttk.Label(body_tab, text="Основной текст:*").grid(row=1, column=0, sticky=NW, pady=2)
        self.body_text = Text(body_tab, width=60, height=10)
        self.body_text.grid(row=1, column=1, pady=2)
        self.body_text_placeholder = "Введите текст письма... (например: Уважаемый коллега! Направляем вам...)"
        self.body_text.insert("1.0", self.body_text_placeholder)
        self.body_text.bind("<FocusIn>", self._clear_text_placeholder)
        self.body_text.bind("<FocusOut>", self._set_text_placeholder)
        self.body_text['foreground'] = 'gray'

        # --- Вкладка "Приложения" ---
        attach_tab = ttk.Frame(notebook)
        notebook.add(attach_tab, text="Приложения")

        reset_btn = ttk.Button(attach_tab, text="Сбросить шаблон к заводскому", command=self.reset_template)
        reset_btn.pack(pady=5, anchor=W, padx=10)

        self.attach_frame = ttk.Frame(attach_tab)
        self.attach_frame.pack(fill=BOTH, expand=True)

        self.attach_canvas = Canvas(self.attach_frame)
        self.attach_scroll = ttk.Scrollbar(self.attach_frame, orient=VERTICAL, command=self.attach_canvas.yview)
        self.attach_inner = ttk.Frame(self.attach_canvas)
        self.attach_canvas.configure(yscrollcommand=self.attach_scroll.set)
        self.attach_canvas.create_window((0, 0), window=self.attach_inner, anchor=NW,
                                         width=self.attach_canvas.winfo_reqwidth())
        self.attach_canvas.pack(side=LEFT, fill=BOTH, expand=True)
        self.attach_scroll.pack(side=RIGHT, fill=Y)

        self.attach_inner.bind("<Configure>",
                               lambda e: self.attach_canvas.configure(scrollregion=self.attach_canvas.bbox("all")))

        ttk.Button(attach_tab, text="+ Добавить приложение", command=self.add_attachment).pack(pady=5)

        btn_frame = ttk.Frame(left_frame)
        btn_frame.pack(pady=10)
        ttk.Button(btn_frame, text="Сгенерировать документ", command=self.generate).pack(side=LEFT, padx=5)
        ttk.Button(btn_frame, text="Открыть документ", command=self.open_doc).pack(side=LEFT, padx=5)

        # --- Правая панель: предпросмотр ---
        ttk.Label(right_frame, text="Предпросмотр письма", font=("Arial", 12, "bold")).pack(pady=5)
        self.preview_text = Text(right_frame, wrap=WORD, font=("Courier", 10))
        self.preview_text.pack(fill=BOTH, expand=True, padx=5, pady=5)

        self.bind_preview_updates()

    def _clear_text_placeholder(self, event):
        if self.body_text.get("1.0", END).strip() == self.body_text_placeholder:
            self.body_text.delete("1.0", END)
            self.body_text['foreground'] = 'black'

    def _set_text_placeholder(self, event):
        if not self.body_text.get("1.0", END).strip():
            self.body_text.insert("1.0", self.body_text_placeholder)
            self.body_text['foreground'] = 'gray'

    def bind_preview_updates(self):
        entries = [self.sender_org, self.sender_inn, self.sender_address, self.sender_phone,
                   self.sender_fax, self.sender_email, self.sender_post, self.sender_name,
                   self.outgoing_number, self.recipient_company, self.recipient_post,
                   self.recipient_name, self.incoming_number, self.incoming_date, self.subject]
        for w in entries:
            w.bind("<KeyRelease>", lambda e: self.update_preview())
        self.body_text.bind("<KeyRelease>", lambda e: self.update_preview())

    def update_preview(self):
        lines = []
        lines.append(f"Организация: {self.sender_org.get_value() or '(не указано)'}")
        lines.append(f"ИНН/КПП/ОГРН: {self.sender_inn.get_value() or '(не указано)'}")
        lines.append(f"Адрес: {self.sender_address.get_value() or '(не указано)'}")
        lines.append(f"Телефон: {self.sender_phone.get_value() or '(не указано)'}")
        lines.append(f"Факс: {self.sender_fax.get_value() or '(не указано)'}")
        lines.append(f"E-mail: {self.sender_email.get_value() or '(не указано)'}")
        lines.append(f"Должность отправителя: {self.sender_post.get_value() or '(не указано)'}")
        lines.append(f"ФИО отправителя: {self.sender_name.get_value() or '(не указано)'}")
        lines.append(f"Исх. №: {self.outgoing_number.get_value() or '(не указано)'}")
        lines.append(
            f"Получатель: {self.recipient_company.get_value() or '(не указано)'}, {self.recipient_post.get_value() or ''} {self.recipient_name.get_value() or '(не указано)'}")
        lines.append(
            f"Вх. №: {self.incoming_number.get_value() or '(не указано)'} от {self.incoming_date.get_value() or '(не указано)'}")
        lines.append(f"Тема: {self.subject.get_value() or '(не указано)'}")
        lines.append("")
        body = self.body_text.get("1.0", END).strip()
        if body == self.body_text_placeholder:
            body = ""
        lines.append(body if body else "(текст не указан)")
        lines.append("")
        lines.append("Приложения:")
        if self.attachments:
            for i, att in enumerate(self.attachments, 1):
                title = att['title'].get_value()
                pages_str = att['pages'].get_value()
                if pages_str:
                    lines.append(f"{i}. {title if title else 'без названия'} на {pages_str} л.")
                else:
                    lines.append(f"{i}. {title if title else 'без названия'}")
        else:
            lines.append("отсутствуют")
        self.preview_text.delete("1.0", END)
        self.preview_text.insert("1.0", "\n".join(lines))

    def add_attachment(self):
        idx = len(self.attachments)
        frame = ttk.Frame(self.attach_inner, relief=GROOVE, borderwidth=2)
        frame.pack(fill=X, pady=5, padx=5)

        lbl = ttk.Label(frame, text=f"Приложение {idx + 1}")
        lbl.grid(row=0, column=0, columnspan=2, sticky=W)

        ttk.Label(frame, text="Заголовок:").grid(row=1, column=0, sticky=W)
        title_entry = PlaceholderEntry(frame, f"Приложение {idx + 1}", width=60)
        title_entry.grid(row=1, column=1, sticky=W)

        ttk.Label(frame, text="Кол-во листов (целое число):").grid(row=2, column=0, sticky=W)
        pages_entry = PlaceholderEntry(frame, "1", width=10)
        pages_entry.grid(row=2, column=1, sticky=W)

        ttk.Label(frame, text="Текст приложения:").grid(row=3, column=0, sticky=NW)
        text_widget = Text(frame, width=60, height=5)
        text_widget.grid(row=3, column=1, sticky=W)
        text_placeholder = "Содержание приложения..."
        text_widget.insert("1.0", text_placeholder)
        text_widget.bind("<FocusIn>",
                         lambda e, tw=text_widget, ph=text_placeholder: self._clear_text_placeholder_att(tw, ph))
        text_widget.bind("<FocusOut>",
                         lambda e, tw=text_widget, ph=text_placeholder: self._set_text_placeholder_att(tw, ph))
        text_widget['foreground'] = 'gray'

        def remove():
            frame.destroy()
            self.attachments.pop(idx)
            for i, child in enumerate(self.attach_inner.winfo_children()):
                if isinstance(child, ttk.Frame):
                    child.winfo_children()[0].config(text=f"Приложение {i + 1}")
            self.update_preview()

        btn_remove = ttk.Button(frame, text="Удалить", command=remove)
        btn_remove.grid(row=4, column=1, sticky=E, pady=2)

        self.attachments.append({
            'frame': frame,
            'title': title_entry,
            'pages': pages_entry,
            'text': text_widget,
            'text_placeholder': text_placeholder
        })
        self.update_preview()

    def _clear_text_placeholder_att(self, text_widget, placeholder):
        if text_widget.get("1.0", END).strip() == placeholder:
            text_widget.delete("1.0", END)
            text_widget['foreground'] = 'black'

    def _set_text_placeholder_att(self, text_widget, placeholder):
        if not text_widget.get("1.0", END).strip():
            text_widget.insert("1.0", placeholder)
            text_widget['foreground'] = 'gray'

    def validate(self):
        errors = []
        if not self.sender_org.get_value().strip():
            errors.append("Название организации-отправителя")
        if not self.recipient_name.get_value().strip():
            errors.append("ФИО получателя")
        if not self.subject.get_value().strip():
            errors.append("Тема письма")
        body = self.body_text.get("1.0", END).strip()
        if not body or body == self.body_text_placeholder:
            errors.append("Текст письма")
        if errors:
            messagebox.showerror("Ошибка валидации", f"Заполните следующие поля:\n" + "\n".join(errors))
            return False
        for i, att in enumerate(self.attachments):
            pages_str = att['pages'].get_value().strip()
            if pages_str:
                try:
                    int(pages_str)
                except:
                    messagebox.showerror("Ошибка",
                                         f"Для приложения {i + 1} количество листов должно быть целым числом.")
                    return False
        return True

    def collect_data(self):
        body = self.body_text.get("1.0", END).strip()
        if body == self.body_text_placeholder:
            body = ""
        data = {
            'SENDER_ORG': self.sender_org.get_value().strip(),
            'SENDER_INN_KPP_OGRN': self.sender_inn.get_value().strip(),
            'SENDER_ADDRESS': self.sender_address.get_value().strip(),
            'SENDER_PHONE': self.sender_phone.get_value().strip(),
            'SENDER_FAX': self.sender_fax.get_value().strip(),
            'SENDER_EMAIL': self.sender_email.get_value().strip(),
            'SENDER_POST': self.sender_post.get_value().strip(),
            'SENDER_NAME': self.sender_name.get_value().strip(),
            'OUTGOING_NUMBER': self.outgoing_number.get_value().strip(),
            'RECIPIENT_COMPANY': self.recipient_company.get_value().strip(),
            'RECIPIENT_POST': self.recipient_post.get_value().strip(),
            'RECIPIENT_NAME': self.recipient_name.get_value().strip(),
            'INCOMING_NUMBER': self.incoming_number.get_value().strip(),
            'INCOMING_DATE': self.incoming_date.get_value().strip(),
            'SUBJECT': self.subject.get_value().strip(),
            'BODY_TEXT': body,
            'DATE': datetime.now().strftime("%d.%m.%Y")
        }
        return data

    def collect_attachments(self):
        attachments = []
        for att in self.attachments:
            title = att['title'].get_value().strip()
            content = att['text'].get("1.0", END).strip()
            if content == att['text_placeholder']:
                content = ""
            pages_str = att['pages'].get_value().strip()
            pages = int(pages_str) if pages_str else None
            if title and content:
                attachments.append({'title': title, 'content': content, 'pages': pages})
        return attachments

    def generate(self):
        if not self.validate():
            return
        data = self.collect_data()
        attachments = self.collect_attachments()
        try:
            generate_document(self.template_path, self.output_path, data, attachments)
            messagebox.showinfo("Успех", f"Документ сохранён как {self.output_path}")
            self.open_doc()
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось сгенерировать документ:\n{str(e)}")

    def open_doc(self):
        if os.path.exists(self.output_path):
            os.startfile(self.output_path)
        else:
            messagebox.showerror("Ошибка", "Документ ещё не сгенерирован.")


if __name__ == "__main__":
    root = Tk()
    app = LetterGeneratorApp(root)
    root.mainloop()