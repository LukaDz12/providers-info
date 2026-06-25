import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from dataclasses import dataclass
from pathlib import Path
import re
from typing import List, Optional

from openpyxl import load_workbook


@dataclass
class CredentialRecord:
    provider: str
    integrations_raw: str
    integration1: str
    integration2: str
    link1: str
    user1: str
    pass1: str
    link2: str
    user2: str
    pass2: str
    link3: str
    user3: str
    pass3: str


class ProviderLookupApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Provider Lookup")
        self.root.geometry("980x620")

        self.excel_path: Optional[Path] = None
        self.records: List[CredentialRecord] = []
        self.filtered_records: List[CredentialRecord] = []
        self.agg_headers: dict = {}
        self.table_visible = False
        self.provider_options: List[str] = []

        self._build_ui()

    def _build_ui(self) -> None:
        container = ttk.Frame(self.root, padding=12)
        container.pack(fill="both", expand=True)

        top = ttk.Frame(container)
        top.pack(fill="x", pady=(0, 10))

        self.file_label = ttk.Label(top, text="Excel: nije odabran")
        self.file_label.pack(side="left", fill="x", expand=True)

        ttk.Button(top, text="Odaberi Excel", command=self.select_excel).pack(side="right")

        filters = ttk.LabelFrame(container, text="Pretraga", padding=10)
        filters.pack(fill="x")

        ttk.Label(filters, text="Provider:").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        self.provider_var = tk.StringVar()
        self.provider_entry = ttk.Entry(filters, textvariable=self.provider_var, width=36)
        self.provider_entry.grid(row=0, column=1, sticky="w", pady=4)
        self.provider_entry.bind("<KeyRelease>", self.on_provider_typing)
        self.provider_entry.bind("<Return>", lambda _event: self.apply_filter())

        self.suggestion_listbox = tk.Listbox(filters, height=6)
        self.suggestion_listbox.grid(row=1, column=1, sticky="we", pady=(0, 4))
        self.suggestion_listbox.bind("<ButtonRelease-1>", self.on_provider_selected)
        self.suggestion_listbox.bind("<Return>", self.on_provider_selected)
        self.suggestion_listbox.grid_remove()

        ttk.Button(filters, text="Trazi", command=self.apply_filter).grid(row=0, column=2, padx=(20, 0), pady=4)
        ttk.Button(filters, text="Ocisti", command=self.clear_filter).grid(row=0, column=3, padx=(8, 0), pady=4)
        self.toggle_btn = ttk.Button(filters, text="Prikazi tablicu", command=self.toggle_table, width=14)
        self.toggle_btn.grid(row=0, column=4, padx=(8, 0), pady=4)

        columns = (
            "provider",
            "integration",
            "link1",
            "user1",
            "pass1",
            "link2",
            "user2",
            "pass2",
            "link3",
            "user3",
            "pass3",
        )
        self.table_frame = ttk.Frame(container)
        self.table_frame.pack(fill="both", expand=True, pady=(12, 0))

        self.tree = ttk.Treeview(self.table_frame, columns=columns, show="headings")
        self.tree.pack(side="left", fill="both", expand=True)

        headers = {
            "provider": "Provider",
            "integration": "Integracija",
            "link1": "Link1",
            "user1": "User1",
            "pass1": "Pass1",
            "link2": "Link2",
            "user2": "User2",
            "pass2": "Pass2",
            "link3": "Link3",
            "user3": "User3",
            "pass3": "Pass3",
        }

        widths = {
            "provider": 180,
            "integration": 220,
            "link1": 210,
            "user1": 130,
            "pass1": 130,
            "link2": 210,
            "user2": 130,
            "pass2": 130,
            "link3": 210,
            "user3": 130,
            "pass3": 130,
        }

        for key in columns:
            self.tree.heading(key, text=headers[key])
            self.tree.column(key, width=widths[key], anchor="w")

        y_scroll = ttk.Scrollbar(self.table_frame, orient="vertical", command=self.tree.yview)
        x_scroll = ttk.Scrollbar(container, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscroll=y_scroll.set, xscroll=x_scroll.set)
        y_scroll.pack(side="right", fill="y")
        x_scroll.pack(fill="x", pady=(2, 0))

        # Keep table hidden by default; search flow uses popup first.
        self.table_frame.pack_forget()
        x_scroll.pack_forget()
        self.table_x_scroll = x_scroll

        self.status = ttk.Label(container, text="Ucitaj Excel pa pokreni pretragu.")
        self.status.pack(fill="x", pady=(8, 0))

    def select_excel(self) -> None:
        selected = filedialog.askopenfilename(
            title="Odaberi Excel datoteku",
            filetypes=[("Excel", "*.xlsx *.xlsm *.xltx *.xltm")],
        )
        if not selected:
            return

        self.excel_path = Path(selected)
        self.file_label.config(text=f"Excel: {self.excel_path}")

        try:
            self.records = self._load_records(self.excel_path)
            self.filtered_records = list(self.records)
            self.provider_options = sorted({item.provider for item in self.records if item.provider}, key=str.casefold)
            self._refresh_table()
            self.status.config(text=f"Ucitanih zapisa: {len(self.records)}")
        except Exception as exc:
            messagebox.showerror("Greska", f"Ne mogu ucitati Excel: {exc}")

    def on_provider_typing(self, _event=None) -> None:
        query = self.provider_var.get().strip().casefold()

        if not query:
            self.suggestion_listbox.grid_remove()
            return

        filtered = [name for name in self.provider_options if query in name.casefold()]
        self.suggestion_listbox.delete(0, tk.END)
        for name in filtered:
            self.suggestion_listbox.insert(tk.END, name)

        if filtered:
            self.suggestion_listbox.grid()
        else:
            self.suggestion_listbox.grid_remove()

    def on_provider_selected(self, _event=None) -> None:
        selection = self.suggestion_listbox.curselection()
        if not selection:
            return

        selected_name = self.suggestion_listbox.get(selection[0])
        self.provider_var.set(selected_name)
        self.suggestion_listbox.grid_remove()
        self.apply_filter()

    def toggle_table(self) -> None:
        if self.table_visible:
            self.table_frame.pack_forget()
            self.table_x_scroll.pack_forget()
            self.table_visible = False
            self.toggle_btn.config(text="Prikazi tablicu")
        else:
            self.table_frame.pack(fill="both", expand=True, pady=(12, 0))
            self.table_x_scroll.pack(fill="x", pady=(2, 0))
            self.table_visible = True
            self.toggle_btn.config(text="Sakrij tablicu")

    def _cell_text(self, worksheet, ref: str) -> str:
        value = worksheet[ref].value
        return "" if value is None else str(value).strip()

    def _normalize_key(self, value: str) -> str:
        # Normalize casing and whitespace for robust string matching.
        return " ".join(value.casefold().split())

    def _compact_key(self, value: str) -> str:
        return re.sub(r"[^a-z0-9]", "", self._normalize_key(value))

    def _find_aggregator_data(self, integration_name: str, agg_headers: dict) -> Optional[dict]:
        key = self._normalize_key(integration_name)
        compact = self._compact_key(integration_name)

        if key in agg_headers:
            return agg_headers[key]

        for header_name, data in agg_headers.items():
            header_compact = self._compact_key(header_name)
            if compact and (compact == header_compact or compact in header_compact or header_compact in compact):
                return data

        return None

    def _load_records(self, excel_path: Path) -> List[CredentialRecord]:
        workbook = load_workbook(excel_path, data_only=True)
        worksheet = workbook.active

        # Read aggregator header block C1:E4
        self.agg_headers = {}  # { "integration_name": {"link": ..., "user": ..., "pass": ...}, ... }
        for col_letter in ["C", "D", "E"]:
            integration_name = self._normalize_key(self._cell_text(worksheet, f"{col_letter}1"))
            if integration_name:
                self.agg_headers[integration_name] = {
                    "link": self._cell_text(worksheet, f"{col_letter}2"),
                    "user": self._cell_text(worksheet, f"{col_letter}3"),
                    "pass": self._cell_text(worksheet, f"{col_letter}4"),
                }

        loaded: List[CredentialRecord] = []
        current_provider = ""
        current_integrations_raw = ""
        current_integration1 = ""
        current_integration2 = ""

        for row in range(6, worksheet.max_row + 1):
            provider = self._cell_text(worksheet, f"A{row}")
            integrations_raw = self._cell_text(worksheet, f"B{row}")

            if provider:
                current_provider = provider
            if integrations_raw:
                current_integrations_raw = integrations_raw
                integrations = [part.strip() for part in integrations_raw.split(",") if part.strip()]
                current_integration1 = integrations[0] if len(integrations) > 0 else ""
                current_integration2 = integrations[1] if len(integrations) > 1 else ""
            else:
                current_integrations_raw = ""
                current_integration1 = ""
                current_integration2 = ""

            # Skip fully empty rows but keep scanning, because some sheets contain gaps.
            row_values = [
                current_provider,
                current_integration1,
                current_integration2,
                self._cell_text(worksheet, f"C{row}"),
                self._cell_text(worksheet, f"D{row}"),
                self._cell_text(worksheet, f"E{row}"),
                self._cell_text(worksheet, f"F{row}"),
                self._cell_text(worksheet, f"G{row}"),
                self._cell_text(worksheet, f"H{row}"),
                self._cell_text(worksheet, f"I{row}"),
                self._cell_text(worksheet, f"J{row}"),
                self._cell_text(worksheet, f"K{row}"),
            ]
            if not any(row_values):
                continue

            link1 = self._cell_text(worksheet, f"C{row}")
            user1 = self._cell_text(worksheet, f"D{row}")
            pass1 = self._cell_text(worksheet, f"E{row}")

            link2 = self._cell_text(worksheet, f"F{row}")
            user2 = self._cell_text(worksheet, f"G{row}")
            pass2 = self._cell_text(worksheet, f"H{row}")

            link3 = self._cell_text(worksheet, f"I{row}")
            user3 = self._cell_text(worksheet, f"J{row}")
            pass3 = self._cell_text(worksheet, f"K{row}")

            if link1 or user1 or pass1 or link2 or user2 or pass2 or link3 or user3 or pass3:
                loaded.append(
                    CredentialRecord(
                        provider=current_provider,
                        integrations_raw=current_integrations_raw,
                        integration1=current_integration1,
                        integration2=current_integration2,
                        link1=link1,
                        user1=user1,
                        pass1=pass1,
                        link2=link2,
                        user2=user2,
                        pass2=pass2,
                        link3=link3,
                        user3=user3,
                        pass3=pass3,
                    )
                )

        return loaded

    def _resolve_direct_credentials(self, item: CredentialRecord) -> List[tuple]:
        slots = []
        if item.link1 or item.user1 or item.pass1:
            slots.append((item.integration1 or "Slot 1", item.link1, item.user1, item.pass1))
        if item.link2 or item.user2 or item.pass2:
            slots.append((item.integration2 or "Slot 2", item.link2, item.user2, item.pass2))
        if item.link3 or item.user3 or item.pass3:
            slots.append(("Slot 3", item.link3, item.user3, item.pass3))
        return slots

    def _resolve_aggregator_credentials(self, item: CredentialRecord) -> List[tuple]:
        integration_names = [part.strip() for part in item.integrations_raw.split(",") if part.strip()]
        if not integration_names:
            integration_names = [item.integration1, item.integration2]

        slots = []
        for int_name in integration_names:
            if not int_name:
                continue
            data = self._find_aggregator_data(int_name, self.agg_headers)
            if data:
                slots.append((int_name, data["link"], data["user"], data["pass"]))
        return slots

    def _show_results_popup(self, results: List[CredentialRecord]) -> None:
        popup = tk.Toplevel(self.root)
        popup.title("Rezultati pretrage")
        popup.geometry("900x560")

        def copy_value(value: str) -> None:
            popup.clipboard_clear()
            popup.clipboard_append(value)
            popup_status.set("Kopirano u clipboard.")

        def draw_credentials_section(parent, title: str, slots: List[tuple], border_color: str) -> None:
            section_outer = tk.Frame(parent, bg=border_color, highlightthickness=0, bd=0)
            section_outer.pack(fill="x", pady=(0, 8))
            section_inner = ttk.Frame(section_outer, padding=8)
            section_inner.pack(fill="x", padx=1, pady=1)

            ttk.Label(section_inner, text=title).pack(anchor="w", pady=(0, 6))
            if not slots:
                ttk.Label(section_inner, text="Nema podataka.").pack(anchor="w")
                return

            for slot_idx, slot in enumerate(slots, start=1):
                slot_name, link, user, password = slot
                slot_frame = ttk.Frame(section_inner)
                slot_frame.pack(fill="x", pady=(0, 6))

                ttk.Label(slot_frame, text=f"Link: {link}").grid(row=0, column=0, sticky="w")
                ttk.Button(slot_frame, text="Copy Link", width=10, command=lambda v=link: copy_value(v)).grid(
                    row=0, column=1, padx=(8, 0), sticky="w"
                )

                ttk.Label(slot_frame, text=f"User: {user}").grid(row=1, column=0, sticky="w")
                ttk.Button(slot_frame, text="Copy User", width=10, command=lambda v=user: copy_value(v)).grid(
                    row=1, column=1, padx=(8, 0), sticky="w"
                )

                ttk.Label(slot_frame, text=f"Pass: {password}").grid(row=2, column=0, sticky="w")
                ttk.Button(slot_frame, text="Copy Pass", width=10, command=lambda v=password: copy_value(v)).grid(
                    row=2, column=1, padx=(8, 0), sticky="w"
                )

        wrapper = ttk.Frame(popup, padding=10)
        wrapper.pack(fill="both", expand=True)

        popup_status = tk.StringVar(value="")
        ttk.Label(wrapper, textvariable=popup_status).pack(fill="x", pady=(0, 6))

        canvas = tk.Canvas(wrapper, highlightthickness=0)
        canvas.pack(side="left", fill="both", expand=True)
        y_scroll = ttk.Scrollbar(wrapper, orient="vertical", command=canvas.yview)
        y_scroll.pack(side="right", fill="y")
        canvas.configure(yscrollcommand=y_scroll.set)

        content = ttk.Frame(canvas)
        canvas_window = canvas.create_window((0, 0), window=content, anchor="nw")

        def on_content_configure(_event) -> None:
            canvas.configure(scrollregion=canvas.bbox("all"))

        def on_canvas_configure(event) -> None:
            canvas.itemconfig(canvas_window, width=event.width)

        content.bind("<Configure>", on_content_configure)
        canvas.bind("<Configure>", on_canvas_configure)

        for idx, item in enumerate(results, start=1):
            card = ttk.LabelFrame(content, text=f"{idx}. {item.provider}", padding=10)
            card.pack(fill="x", pady=(0, 8))

            direct_slots = self._resolve_direct_credentials(item)
            draw_credentials_section(card, "Direktan pristup", direct_slots, "#2e7d32")

            aggregator_slots = self._resolve_aggregator_credentials(item)
            draw_credentials_section(card, "Agregator pristup", aggregator_slots, "#c62828")

            if "no direct link check aggregator bo" in self._normalize_key(item.link1):
                ttk.Label(
                    card,
                    text="Nema direktnog linka, koristi jedan od agregator linkova.",
                    foreground="#b36b00",
                ).pack(anchor="w", pady=(2, 0))

    def apply_filter(self) -> None:
        if not self.records:
            return

        provider_q = self.provider_var.get().strip().lower()

        visible: List[CredentialRecord] = []

        for item in self.records:
            provider_ok = provider_q in item.provider.lower()

            if provider_ok:
                visible.append(item)

        self.filtered_records = visible
        self._refresh_table()
        self.status.config(text=f"Pronadjeno zapisa: {len(visible)}")

        if provider_q and visible:
            self._show_results_popup(visible)
        elif provider_q and not visible:
            messagebox.showinfo("Rezultat", "Nema rezultata za trazeni provider.")

    def clear_filter(self) -> None:
        self.provider_var.set("")
        self.suggestion_listbox.grid_remove()
        self.filtered_records = list(self.records)
        self._refresh_table()
        self.status.config(text=f"Ukupno zapisa: {len(self.filtered_records)}")

    def _refresh_table(self) -> None:
        self.tree.delete(*self.tree.get_children())

        for item in self.filtered_records:
            integration_display = item.integrations_raw or ", ".join(filter(None, [item.integration1, item.integration2]))
            self.tree.insert(
                "",
                "end",
                values=(
                    item.provider,
                    integration_display,
                    item.link1,
                    item.user1,
                    item.pass1,
                    item.link2,
                    item.user2,
                    item.pass2,
                    item.link3,
                    item.user3,
                    item.pass3,
                ),
            )


def main() -> None:
    root = tk.Tk()
    app = ProviderLookupApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
