# -*- coding: utf-8 -*-
"""
Outlook Mail Arama ve Ek İndirme Uygulaması
============================================

Outlook'ta seçilen klasörde filtreleme yaparak arama yapar
ve ekleri (Excel, PDF veya tümü) indirir.

Gereksinimler:
    pip install pywin32
    Excel dosyalarını birleştirmek için bilgisayarda Microsoft Excel kurulu olmalıdır.

Kullanım:
    python outlook_mail_ekleri_gui.py
"""

from __future__ import annotations

import ctypes
import json
import os
import queue
import sys
import threading
import time
import tkinter as tk
from datetime import datetime, timedelta
from tkinter import filedialog, messagebox, ttk
from typing import Optional, List, Dict, Any

try:
    import win32com.client
    import pythoncom
except ImportError:
    win32com = None
    pythoncom = None

APP_VERSION = "2.0"
SETTINGS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "outlook_ayarlar.json")
HISTORY_FILE = os.path.join(os.path.dirname(SETTINGS_FILE), "indirilen_ekler.json")
EXCEL_EXTS = (".xls", ".xlsx", ".xlsm", ".xlsb", ".csv")
MERGED_PREFIX = "Birlestirilmis_"
IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".gif", ".bmp")
PR_HIDDEN = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B"
PR_CONTENT_ID = "http://schemas.microsoft.com/mapi/proptag/0x3712001F"

# --------------------------------------------------------------------------
# Tema - Mevcut uygulamayla aynı koyu tema
# --------------------------------------------------------------------------
class T:
    BG = "#16181d"
    BG_SOFT = "#272b34"
    CARD = "#1f2229"
    CARD_HI = "#2b303a"
    BORDER = "#2f343f"
    BORDER_HI = "#414855"
    TEXT = "#eef0f4"
    TEXT_SOFT = "#bcc3ce"
    MUTED = "#858e9d"
    ACCENT = "#2b88d8"
    ACCENT_HI = "#5aaeed"
    ACCENT_DIM = "#1c3a57"
    OK = "#2ecc71"
    OK_DIM = "#123524"
    WARN = "#f0b429"
    WARN_DIM = "#3a2b0a"
    ERR = "#f05252"
    ERR_DIM = "#3a1414"
    LOG_BG = "#1a1c22"

    FONT = "Segoe UI"
    FONT_SEMI = "Segoe UI Semibold"
    MONO = "Consolas"


def ui(size: int, weight: str = "normal") -> tuple:
    return (T.FONT_SEMI if weight == "bold" else T.FONT, size)


# --------------------------------------------------------------------------
# Yardımcı çizim fonksiyonları
# --------------------------------------------------------------------------
def round_rect(canvas: tk.Canvas, x1, y1, x2, y2, r, **kwargs):
    r = max(1, min(r, (x2 - x1) / 2, (y2 - y1) / 2))
    points = [
        x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r,
        x2, y2 - r, x2, y2, x2 - r, y2, x1 + r, y2,
        x1, y2, x1, y2 - r, x1, y1 + r, x1, y1,
    ]
    return canvas.create_polygon(points, smooth=True, **kwargs)


def normalize_text(value) -> str:
    """Türkçe uyumlu, büyük/küçük harf duyarsız karşılaştırma metni (İ, I, ı, i eşit sayılır)."""
    text = str(value or "").replace("İ", "i").replace("I", "i").replace("ı", "i")
    return " ".join(text.casefold().split())


def to_naive(value) -> Optional[datetime]:
    """Outlook tarihini (yerel saat) saat dilimsiz datetime'a çevirir."""
    try:
        return datetime(value.year, value.month, value.day, value.hour, value.minute, value.second)
    except Exception:
        return None


PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001F"


class RoundedButton(tk.Canvas):
    """Yumuşak köşeli, hover efektli düğme."""

    def __init__(self, master, text: str, command=None, kind: str = "primary",
                 width: int = 200, height: int = 44, radius: int = 10, font_size: int = 10, **kw):
        super().__init__(master, width=width, height=height, bg=kw.pop("bg", T.CARD),
                         highlightthickness=0, bd=0, cursor="hand2", **kw)
        self._text = text
        self._command = command
        self._kind = kind
        self._radius = radius
        self._bw, self._bh = width, height
        self._enabled = True
        self._hover = False
        self._pressed = False
        self._font = ui(font_size, "bold")
        self._shape = None
        self._label = None
        self._draw()
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<ButtonPress-1>", self._on_press)
        self.bind("<ButtonRelease-1>", self._on_release)
        self.bind("<Configure>", self._on_configure)

    def _palette(self):
        if not self._enabled:
            fill = T.CARD if self._kind == "ghost" else T.CARD_HI
            return fill, "#4c5a6d", T.BORDER
        if self._kind == "primary":
            fill = T.ACCENT_HI if self._hover else T.ACCENT
            if self._pressed:
                fill = "#2f6fd0"
            return fill, "#ffffff", fill
        if self._kind == "danger":
            fill = "#ff6b6b" if self._hover else T.ERR
            if self._pressed:
                fill = "#c93f3f"
            return fill, "#ffffff", fill
        if self._kind == "ghost":
            if self._hover:
                return T.CARD_HI, T.TEXT, T.BORDER_HI
            return T.CARD, T.TEXT, T.BORDER_HI
        fill = T.BORDER_HI if self._hover else T.CARD_HI
        return fill, T.TEXT, T.BORDER_HI if self._hover else T.BORDER

    def _draw(self):
        self.delete("all")
        fill, fg, outline = self._palette()
        self._shape = round_rect(self, 1, 1, self._bw - 1, self._bh - 1, self._radius,
                                 fill=fill, outline=outline)
        self._label = self.create_text(self._bw / 2, self._bh / 2 + 1, text=self._text,
                                       fill=fg, font=self._font)

    def _on_configure(self, event):
        self._bw, self._bh = event.width, event.height
        self._draw()

    def _on_enter(self, _):
        self._hover = True
        self._draw()

    def _on_leave(self, _):
        self._hover = False
        self._pressed = False
        self._draw()

    def _on_press(self, _):
        if not self._enabled:
            return
        self._pressed = True
        self._draw()

    def _on_release(self, _):
        if not self._enabled:
            return
        was = self._pressed
        self._pressed = False
        self._draw()
        if was and self._command:
            self._command()

    def set_enabled(self, enabled: bool) -> None:
        self._enabled = enabled
        self.configure(cursor="hand2" if enabled else "arrow")
        self._draw()

    def set_text(self, text: str) -> None:
        self._text = text
        self._draw()


class Switch(tk.Frame):
    """Modern aç/kapa anahtarı + etiket."""

    def __init__(self, master, text: str, value: bool = False, command=None, bg: str = T.CARD, **kw):
        super().__init__(master, bg=bg, **kw)
        self._value = value
        self._command = command
        self._bgcolor = bg
        self._onvar = tk.BooleanVar(value=value)

        self.canvas = tk.Canvas(self, width=48, height=26, bg=bg, highlightthickness=0, cursor="hand2")
        self.canvas.pack(side="left", pady=2)
        self.label = tk.Label(self, text=text, bg=bg, fg=T.TEXT_SOFT, font=ui(9), cursor="hand2")
        self.label.pack(side="left", padx=(10, 0))

        for w in (self.canvas, self.label):
            w.bind("<Button-1>", self._toggle)
        self._draw()

    def _draw(self):
        self.canvas.delete("all")
        track = T.ACCENT if self._value else T.BORDER_HI
        round_rect(self.canvas, 1, 2, 47, 24, 11, fill=track, outline=track)
        x = 35 if self._value else 13
        self.canvas.create_oval(x - 9, 4, x + 9, 20, fill="#ffffff", outline="")

    def _toggle(self, _=None):
        self._value = not self._value
        self._onvar.set(self._value)
        self._draw()
        if self._command:
            self._command(self._value)

    def get(self) -> bool:
        return self._value

    def set(self, value: bool) -> None:
        self._value = value
        self._draw()


class Card(tk.Frame):
    """Başlıklı, ince çerçeveli kart."""

    def __init__(self, master, title: str = "", subtitle: str = "", **kw):
        super().__init__(master, bg=T.CARD, highlightthickness=1, highlightbackground=T.BORDER, **kw)
        self.body = tk.Frame(self, bg=T.CARD)
        self.body.pack(fill="both", expand=True, padx=18, pady=14)

        if title:
            head = tk.Frame(self.body, bg=T.CARD)
            head.pack(fill="x", pady=(0, 12))
            tk.Label(head, text=title, bg=T.CARD, fg=T.TEXT, font=ui(11, "bold")).pack(side="left")
            if subtitle:
                tk.Label(head, text=subtitle, bg=T.CARD, fg=T.MUTED, font=ui(9)).pack(side="left", padx=(10, 0), pady=(2, 0))


class ProgressBar(tk.Canvas):
    def __init__(self, master, height: int = 8, bg: str = T.CARD, **kw):
        super().__init__(master, height=height, bg=bg, highlightthickness=0, **kw)
        self._mode = "idle"
        self._value = 0.0
        self._offset = 0.0
        self._job = None
        self.bind("<Configure>", lambda e: self.redraw())
        self.after(50, self.redraw)

    def set_mode(self, mode: str) -> None:
        self._mode = mode
        if mode == "indeterminate":
            self._animate()
        self.redraw()

    def set_value(self, value: float) -> None:
        self._value = max(0.0, min(1.0, value))
        self.redraw()

    def redraw(self):
        if not self.winfo_exists():
            return
        self.delete("all")
        w = self.winfo_width()
        h = self.winfo_height()
        if w <= 1:
            return
        round_rect(self, 0, 0, w, h, h / 2, fill=T.BG_SOFT, outline=T.BG_SOFT)
        if self._mode == "indeterminate":
            seg = max(60, w * 0.28)
            x = -seg + (w + seg) * self._offset
            round_rect(self, x, 0, x + seg, h, h / 2, fill=T.ACCENT, outline=T.ACCENT)
        elif self._mode == "determinate" and self._value > 0:
            round_rect(self, 0, 0, max(h, w * self._value), h, h / 2, fill=T.ACCENT, outline=T.ACCENT)

    def _animate(self):
        if not self.winfo_exists() or self._mode != "indeterminate":
            return
        self._offset += 0.012
        if self._offset > 1.0:
            self._offset = 0.0
        self.redraw()
        self._job = self.after(25, self._animate)


# --------------------------------------------------------------------------
# Outlook Klasör Seçim Dialogu
# --------------------------------------------------------------------------
class FolderSelectDialog(tk.Toplevel):
    """Outlook klasör hiyerarşisinden klasör seçme dialogu."""

    def __init__(self, master, namespace, current_folder_entry_id: str = "", current_store_id: str = ""):
        super().__init__(master)
        self.title("Outlook Klasörü Seç")
        self.configure(bg=T.BG)
        self.geometry("520x650")
        self.minsize(480, 500)
        self.resizable(True, True)
        self.transient(master)
        self.namespace = namespace
        self.result = None
        self.result_entry_id = current_folder_entry_id
        self.current_store_id = current_store_id
        self.folder_map = {}  # tree item id -> (folder, entry_id)
        self._loaded = set()  # alt klasörleri okunmuş düğümler
        self._com_initialized = False
        self._master = master  # Store master for centering
        self._build_ui()
        self.configure(cursor="watch")
        self.update()  # pencere, klasörler okunmadan önce ekrana gelsin
        self._load_folders()
        self._select_current()
        self.configure(cursor="")
        self.grab_set()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.wait_window()

    def _on_close(self):
        if self._com_initialized:
            pythoncom.CoUninitialize()
        self.destroy()

    def _build_ui(self):
        wrap = tk.Frame(self, bg=T.BG, padx=16, pady=16)
        wrap.pack(fill="both", expand=True)
        wrap.rowconfigure(1, weight=1)
        wrap.columnconfigure(0, weight=1)

        # Başlık
        tk.Label(wrap, text="Arama yapılacak Outlook klasörünü seçin",
                 bg=T.BG, fg=T.TEXT, font=ui(12, "bold")).grid(row=0, column=0, sticky="w", pady=(0, 12))

        # Treeview
        tree_frame = tk.Frame(wrap, bg=T.CARD, highlightthickness=1, highlightbackground=T.BORDER)
        tree_frame.grid(row=1, column=0, sticky="nsew")
        tree_frame.rowconfigure(0, weight=1)
        tree_frame.columnconfigure(0, weight=1)

        self.tree = ttk.Treeview(tree_frame, show="tree", selectmode="browse")
        self.tree.grid(row=0, column=0, sticky="nsew", padx=4, pady=4)

        # Scrollbar
        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview)
        vsb.grid(row=0, column=1, sticky="ns", pady=4)
        self.tree.configure(yscrollcommand=vsb.set)

        # Style
        style = ttk.Style()
        style.theme_use("default")
        style.configure("Treeview",
                        background=T.CARD,
                        foreground=T.TEXT,
                        fieldbackground=T.CARD,
                        borderwidth=0,
                        font=ui(9))
        style.configure("Treeview.Heading",
                        background=T.CARD_HI,
                        foreground=T.TEXT,
                        font=ui(9, "bold"))
        style.map("Treeview",
                  background=[("selected", T.ACCENT_DIM)],
                  foreground=[("selected", T.ACCENT_HI)])

        # Butonlar
        btn_frame = tk.Frame(wrap, bg=T.BG)
        btn_frame.grid(row=2, column=0, sticky="ew", pady=(16, 0))
        RoundedButton(btn_frame, "Vazgeç", self._on_close, kind="secondary", width=110, height=38, font_size=10, bg=T.BG).pack(side="right", padx=(8, 0))
        RoundedButton(btn_frame, "Seç", self._on_select, kind="primary", width=110, height=38, font_size=10, bg=T.BG).pack(side="right")

        # Çift tıkla seç
        self.tree.bind("<Double-1>", self._on_double_click)
        # Alt klasörler yalnızca düğüm açıldığında okunur
        self.tree.bind("<<TreeviewOpen>>", self._on_open)

        self.update_idletasks()
        self._center(self._master)

    def _center(self, master):
        w, h = self.winfo_width(), self.winfo_height()
        x = master.winfo_rootx() + (master.winfo_width() - w) // 2
        y = master.winfo_rooty() + (master.winfo_height() - h) // 3
        self.geometry(f"+{max(0, x)}+{max(0, y)}")

    def _load_folders(self):
        """Yalnızca posta kutularını ve varsayılan kutunun ilk seviyesini yükler."""
        try:
            pythoncom.CoInitialize()
            self._com_initialized = True

            try:
                default_store_id = self.namespace.DefaultStore.StoreID
            except Exception:
                default_store_id = ""

            # Kök depoları (Store'lar) al
            stores = self.namespace.Stores
            for i in range(1, stores.Count + 1):
                try:
                    store = stores.Item(i)
                    item_id = self._add_node("", store.GetRootFolder())
                    if item_id and store.StoreID == default_store_id:
                        self._expand(item_id)
                        self.tree.item(item_id, open=True)
                except Exception as e:
                    print(f"Store yükleme hatası: {e}")
                    continue
        except Exception as e:
            print(f"Klasör yükleme hatası: {e}")
            # Hata durumunda boş tree kalır, kullanıcı kapatır

    def _add_node(self, parent_id: str, folder) -> Optional[str]:
        """Tek bir klasörü ağaca ekler; alt klasörlerini henüz okumaz."""
        try:
            name = folder.Name
            entry_id = folder.EntryID
            item_id = self.tree.insert(parent_id, "end", text=f"📁 {name}", open=False)
            self.folder_map[item_id] = (folder, entry_id)
            # Açma oku görünsün diye geçici alt satır
            self.tree.insert(item_id, "end", text="Yükleniyor…")
            return item_id
        except Exception as e:
            print(f"Klasör ekleme hatası: {e}")
            return None

    def _expand(self, item_id: str):
        """Düğümün alt klasörlerini ilk açılışta okur."""
        if item_id in self._loaded or item_id not in self.folder_map:
            return
        self._loaded.add(item_id)
        self.tree.delete(*self.tree.get_children(item_id))
        try:
            for subfolder in self.folder_map[item_id][0].Folders:
                self._add_node(item_id, subfolder)
        except Exception as e:
            print(f"Alt klasörler okunamadı: {e}")

    def _on_open(self, _event=None):
        item_id = self.tree.focus()
        if item_id in self._loaded:
            return
        self.configure(cursor="watch")
        self.update_idletasks()
        self._expand(item_id)
        self.configure(cursor="")

    def _on_double_click(self, event):
        # Açma okuna çift tıklamak klasörü seçmesin
        if "indicator" in self.tree.identify_element(event.x, event.y):
            return
        if self.tree.identify_row(event.y):
            self._on_select()

    def _select_current(self):
        """Kayıtlı klasörün yalnızca kendi yolunu açıp vurgular."""
        if not self.result_entry_id:
            return
        try:
            if self.current_store_id:
                folder = self.namespace.GetFolderFromID(self.result_entry_id, self.current_store_id)
            else:
                folder = self.namespace.GetFolderFromID(self.result_entry_id)
            path = []  # kökten seçili klasöre EntryID listesi
            while getattr(folder, "Class", None) == 2:  # 2 = olFolder
                path.insert(0, folder.EntryID)
                folder = folder.Parent

            item_id = ""
            for entry_id in path:
                if item_id:
                    self._expand(item_id)
                    self.tree.item(item_id, open=True)
                item_id = next((child for child in self.tree.get_children(item_id)
                                if self.folder_map.get(child, (None, None))[1] == entry_id), None)
                if item_id is None:
                    return
            if item_id:
                self.tree.selection_set(item_id)
                self.tree.focus(item_id)
                self.tree.see(item_id)
        except Exception as e:
            print(f"Kayıtlı klasör gösterilemedi: {e}")

    def _on_select(self):
        selection = self.tree.selection()
        if selection and selection[0] in self.folder_map:
            item_id = selection[0]
            folder, entry_id = self.folder_map[item_id]
            self.result = folder
            self.result_entry_id = entry_id
        if self._com_initialized:
            pythoncom.CoUninitialize()
            self._com_initialized = False
        self.destroy()


# --------------------------------------------------------------------------
# Outlook İşlemci
# --------------------------------------------------------------------------
class OutlookProcessor:
    """Outlook bağlantısı ve mail/ek işlemlerini yönetir."""

    def __init__(self, reporter):
        self.reporter = reporter
        self.skip_inline = True
        self.outlook = None
        self.namespace = None

    def connect(self) -> bool:
        """Outlook'a bağlanır."""
        if win32com is None:
            self.reporter.log("pywin32 kütüphanesi yüklü değil. 'pip install pywin32' çalıştırın.", "error")
            return False

        try:
            pythoncom.CoInitialize()
            self.outlook = win32com.client.Dispatch("Outlook.Application")
            self.namespace = self.outlook.GetNamespace("MAPI")
            self.reporter.log("Outlook'a başarıyla bağlanıldı.", "ok")
            return True
        except Exception as e:
            self.reporter.log(f"Outlook bağlantı hatası: {e}", "error")
            return False

    def get_sent_folder(self):
        """Gönderilenler klasörünü döndürür (varsayılan)."""
        try:
            return self.namespace.GetDefaultFolder(5)  # 5 = olFolderSentMail
        except Exception as e:
            self.reporter.log(f"Gönderilenler klasörü alınamadı: {e}", "error")
            return None

    def get_folder_by_entry_id(self, entry_id: str, store_id: str = ""):
        """EntryID (ve varsa StoreID) ile klasör getir."""
        try:
            if store_id:
                return self.namespace.GetFolderFromID(entry_id, store_id)
            return self.namespace.GetFolderFromID(entry_id)
        except Exception as e:
            self.reporter.log(f"Klasör alınamadı (EntryID): {e}", "error")
            return None

    def _recipient_text(self, mail) -> str:
        """Alıcı (To) adları ve e-posta adresleri."""
        parts = [getattr(mail, "To", "") or ""]
        try:
            for r in mail.Recipients:
                if r.Type != 1:  # 1 = olTo
                    continue
                parts.append(r.Name or "")
                parts.append(r.Address or "")
                try:
                    parts.append(r.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS) or "")
                except Exception:
                    pass
        except Exception as e:
            self.reporter.debug(f"Alıcı bilgisi okunamadı: {e}")
        return " ; ".join(parts)

    def _sender_text(self, mail) -> str:
        """Gönderen adı ve e-posta adresi (Exchange dahil)."""
        parts = [getattr(mail, "SenderName", "") or "", getattr(mail, "SenderEmailAddress", "") or ""]
        try:
            if mail.SenderEmailType == "EX":
                parts.append(mail.Sender.GetExchangeUser().PrimarySmtpAddress or "")
        except Exception:
            pass
        return " ; ".join(parts)

    def search_mails(self, folder, filters: Dict[str, Any]) -> List:
        """Filtrelere uyan ve istenen türde eki olan mailleri döndürür."""
        mails = []
        items = folder.Items
        # Gönderilen maillerde de ReceivedTime dolu olduğu için tek alan kullanılır
        try:
            items.Sort("[ReceivedTime]", True)  # En yeni önce
            is_sorted = True
        except Exception:
            is_sorted = False

        date_from = filters.get("date_from")
        date_to = filters.get("date_to")
        if date_to:
            date_to = date_to.replace(second=59)  # bitiş dakikası dahil

        subject_filter = normalize_text(filters.get("subject"))
        to_filter = normalize_text(filters.get("to"))
        sender_filter = normalize_text(filters.get("sender"))
        attachment_filter = filters.get("attachment_filter", "all")
        max_mails = filters.get("max_mails", 500)

        self.reporter.log(
            f"Filtreler - Konu: '{subject_filter}', Alıcı: '{to_filter}', Gönderen: '{sender_filter}', "
            f"Tarih: {date_from} / {date_to}, Ek: {attachment_filter}", "info")

        checked = skipped_date = skipped_text = skipped_attachment = errors = 0
        for item in items:
            if self.reporter.cancelled():
                raise CancelledError()
            if len(mails) >= max_mails:
                self.reporter.log(f"Maksimum mail sayısına ({max_mails}) ulaşıldı.", "warning")
                break
            try:
                if item.Class != 43:  # olMail
                    continue
                checked += 1

                # Tarih: Outlook Restrict yerine burada (bölge ayarından bağımsız)
                if date_from or date_to:
                    when = to_naive(item.ReceivedTime)
                    if when is None:
                        skipped_date += 1
                        continue
                    if date_to and when > date_to:
                        skipped_date += 1
                        continue
                    if date_from and when < date_from:
                        skipped_date += 1
                        if is_sorted:
                            break  # kalanların hepsi daha eski
                        continue

                if subject_filter and subject_filter not in normalize_text(item.Subject):
                    skipped_text += 1
                    continue
                if sender_filter and sender_filter not in normalize_text(self._sender_text(item)):
                    skipped_text += 1
                    continue
                if to_filter and to_filter not in normalize_text(self._recipient_text(item)):
                    skipped_text += 1
                    continue

                if not self.filter_attachments(self.get_attachments_info(item), attachment_filter):
                    skipped_attachment += 1
                    continue

                mails.append(item)
            except Exception as e:
                errors += 1
                self.reporter.debug(f"Mail okunamadı: {e}")

        self.reporter.log(
            f"Taranan: {checked}, tarih dışı: {skipped_date}, metin filtresine uymayan: {skipped_text}, "
            f"uygun eki olmayan: {skipped_attachment}, okunamayan: {errors}", "info")
        return mails

    def _is_inline(self, mail, att) -> bool:
        """İmza logosu gibi metne gömülü resim mi?"""
        if os.path.splitext(att.FileName)[1].lower() not in IMAGE_EXTS:
            return False
        try:
            if att.PropertyAccessor.GetProperty(PR_HIDDEN):
                return True
        except Exception:
            pass
        try:
            cid = att.PropertyAccessor.GetProperty(PR_CONTENT_ID)
            return bool(cid) and f"cid:{cid}" in (mail.HTMLBody or "")
        except Exception:
            return False

    def search_tree(self, folder, filters: Dict[str, Any]) -> List:
        """Klasörü, istenirse alt klasörleriyle birlikte tarar."""
        mails, stack = [], [folder]
        limit = filters.get("max_mails", 500)
        while stack and len(mails) < limit:
            if self.reporter.cancelled():
                raise CancelledError()
            current = stack.pop()
            try:
                if current.DefaultItemType == 0:  # yalnızca posta klasörleri
                    self.reporter.log(f"Taranıyor: {current.Name}", "info")
                    mails += self.search_mails(current, dict(filters, max_mails=limit - len(mails)))
                if filters.get("include_subfolders"):
                    stack.extend(reversed(list(current.Folders)))
            except CancelledError:
                raise
            except Exception as e:
                self.reporter.log(f"Klasör taranamadı: {e}", "warning")
        return mails

    def get_attachments_info(self, mail) -> List[Dict]:
        """Mailin ek bilgilerini döndürür."""
        attachments = []
        try:
            for att in mail.Attachments:
                if att.Type == 1:  # olByValue = normal dosya eki
                    if self.skip_inline and self._is_inline(mail, att):
                        continue
                    attachments.append({
                        "filename": att.FileName,
                        "size": att.Size,
                        "index": att.Index,
                        "attachment": att
                    })
        except Exception as e:
            self.reporter.debug(f"Ek bilgisi alma hatası: {e}")
        return attachments

    def filter_attachments(self, attachments: List[Dict], filter_type: str) -> List[Dict]:
        """Ekleri dosya türüne göre filtreler."""
        if filter_type == "all":
            return attachments

        filtered = []
        for att in attachments:
            ext = os.path.splitext(att["filename"])[1].lower()
            if filter_type == "excel" and ext in [".xls", ".xlsx", ".xlsm", ".xlsb", ".csv"]:
                filtered.append(att)
            elif filter_type == "pdf" and ext == ".pdf":
                filtered.append(att)
        return filtered

    def download_attachments(self, mails: List, download_folder: str, attachment_filter: str,
                             create_subfolders: bool, progress_callback=None,
                             skip_downloaded: bool = False) -> Dict[str, int]:
        """Ekleri indirir."""
        stats = {"total": 0, "downloaded": 0, "skipped": 0, "errors": 0, "excel_files": []}
        pythoncom.CoInitialize()
        try:
            with open(HISTORY_FILE, "r", encoding="utf-8") as fh:
                history = json.load(fh)
        except Exception:
            history = {}

        try:
            for i, mail in enumerate(mails):
                if progress_callback:
                    progress_callback(i + 1, len(mails), mail.Subject or "Konu yok")

                try:
                    attachments = self.get_attachments_info(mail)
                    filtered_atts = self.filter_attachments(attachments, attachment_filter)

                    if not filtered_atts:
                        continue

                    # Alt klasör oluştur (tarih + konu)
                    if create_subfolders:
                        # SentOn veya ReceivedTime
                        mail_date = getattr(mail, 'SentOn', None) or getattr(mail, 'ReceivedTime', None)
                        if hasattr(mail_date, 'strftime'):
                            date_str = mail_date.strftime("%Y-%m-%d")
                        else:
                            date_str = str(mail_date)[:10] if mail_date else "tarih_yok"
                        subject_clean = "".join(c for c in (mail.Subject or "KonuYok") if c.isalnum() or c in " -_")[:50]
                        subfolder = os.path.join(download_folder, f"{date_str}_{subject_clean}")
                    else:
                        subfolder = download_folder

                    os.makedirs(subfolder, exist_ok=True)
                    mail_key = f"{to_naive(getattr(mail, 'ReceivedTime', None))}|{getattr(mail, 'SenderName', '')}|{mail.Subject}"

                    for att_info in filtered_atts:
                        stats["total"] += 1
                        try:
                            att = att_info["attachment"]
                            filename = att_info["filename"]
                            filepath = os.path.join(subfolder, filename)
                            key = f"{mail_key}|{filename}|{att.Size}"
                            old = history.get(key)
                            if skip_downloaded and old and os.path.exists(old):
                                stats["skipped"] += 1
                                if filename.lower().endswith(EXCEL_EXTS):
                                    stats["excel_files"].append(old)  # birleştirmeye yine de girsin
                                self.reporter.log(f"Atlandı (daha önce indirildi): {filename}", "info")
                                continue

                            # Aynı isimde dosya varsa yeniden adlandır
                            base, ext = os.path.splitext(filename)
                            counter = 1
                            while os.path.exists(filepath):
                                filepath = os.path.join(subfolder, f"{base}_{counter}{ext}")
                                counter += 1

                            att.SaveAsFile(filepath)
                            history[key] = os.path.abspath(filepath)
                            stats["downloaded"] += 1
                            if filename.lower().endswith(EXCEL_EXTS):
                                stats["excel_files"].append(os.path.abspath(filepath))
                            self.reporter.log(f"İndirildi: {os.path.basename(filepath)}", "ok")
                        except Exception as e:
                            stats["errors"] += 1
                            self.reporter.log(f"İndirme hatası ({att_info['filename']}): {e}", "error")

                except Exception as e:
                    self.reporter.log(f"Mail işleme hatası: {e}", "error")
                    stats["errors"] += 1

        finally:
            try:
                with open(HISTORY_FILE, "w", encoding="utf-8") as fh:
                    json.dump(history, fh, ensure_ascii=False)
            except Exception as e:
                self.reporter.log(f"İndirme geçmişi kaydedilemedi: {e}", "warning")
            pythoncom.CoUninitialize()

        return stats


# --------------------------------------------------------------------------
# Excel Birleştirme
# --------------------------------------------------------------------------
EXCEL_ERRORS = {
    -2146826288: "#NULL!", -2146826281: "#DIV/0!", -2146826273: "#VALUE!",
    -2146826265: "#REF!", -2146826259: "#NAME?", -2146826252: "#NUM!", -2146826246: "#N/A",
}


def clean_cell(value):
    """Excel'den okunan değeri, yeni dosyaya bozulmadan yazılacak hale getirir."""
    if value is None:
        return None
    if isinstance(value, str):
        # Baştaki ' işareti metni metin olarak tutar (00123 -> 123 olmaz, = ile başlayan formül olmaz)
        return "'" + value if value.strip() else None
    if isinstance(value, datetime):
        delta = value.replace(tzinfo=None) - datetime(1899, 12, 30)
        return delta.total_seconds() / 86400
    if isinstance(value, bool):
        return value
    if isinstance(value, int) and value in EXCEL_ERRORS:
        return "'" + EXCEL_ERRORS[value]
    return float(value)  # para birimi hücreleri Decimal gelebilir


def find_header_row(rows) -> Optional[int]:
    """Üstteki başlık/açıklama satırlarını atlayıp sütun başlığı satırını bulur."""
    counts = [sum(1 for v in row if v not in (None, "")) for row in rows[:15]]
    if not counts or max(counts) == 0:
        return None
    limit = max(1, max(counts) * 0.6)
    return next(i for i, count in enumerate(counts) if count >= limit)


def merge_excel_files(files: List[str], output_path: str, reporter, first_sheet_only: bool = False) -> Dict[str, int]:
    """Dosyaları tek sayfada alt alta birleştirir. Sütunlar başlık adına göre eşleştirilir."""
    result = {"files": 0, "rows": 0, "errors": 0}
    columns: List[str] = ["Kaynak Dosya", "Kaynak Sayfa"]
    keys: Dict[Any, int] = {}      # (başlık, kaçıncı tekrar) -> sütun sırası
    formats: Dict[int, str] = {}   # sütun sırası -> sayı/tarih biçimi
    data: List[Dict[int, Any]] = []
    excel = None

    pythoncom.CoInitialize()
    try:
        excel = win32com.client.DispatchEx("Excel.Application")  # açık Excel'inize dokunmaz
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.AskToUpdateLinks = False
        excel.AutomationSecurity = 3  # mailden gelen dosyalardaki makrolar çalışmaz

        for number, path in enumerate(files, 1):
            if reporter.cancelled():
                raise CancelledError()
            name = os.path.basename(path)
            reporter.progress(number, len(files), f"Birleştiriliyor: {name}")
            book = None
            try:
                # Password="" : şifreli dosyada pencere açıp beklemek yerine hata verir
                book = excel.Workbooks.Open(os.path.abspath(path), UpdateLinks=0, ReadOnly=True,
                                            Password="", Local=True)
                added = 0
                for sheet in book.Worksheets:
                    if sheet.Visible != -1:  # gizli sayfalar alınmaz
                        continue
                    used = sheet.UsedRange
                    values = used.Value
                    if not isinstance(values, tuple):
                        values = ((values,),)
                    header_index = find_header_row(values)
                    if header_index is None:
                        continue

                    targets, seen = [], {}
                    for col, title in enumerate(values[header_index]):
                        title = " ".join(str(title).split()) if title not in (None, "") else f"Sütun {col + 1}"
                        base = normalize_text(title)
                        seen[base] = seen.get(base, 0) + 1
                        key = (base, seen[base])
                        has_data = any(row[col] not in (None, "") for row in values[header_index + 1:])
                        if not has_data and values[header_index][col] in (None, ""):
                            targets.append(None)  # tamamen boş sütun
                            continue
                        if key not in keys:
                            keys[key] = len(columns)
                            columns.append(title)
                        targets.append(keys[key])

                    header = values[header_index]
                    for row_index in range(header_index + 1, len(values)):
                        row = values[row_index]
                        if row == header or all(v in (None, "") for v in row):
                            continue
                        record = {0: "'" + name, 1: "'" + sheet.Name}
                        for col, target in enumerate(targets):
                            if target is None:
                                continue
                            raw = row[col]
                            record[target] = clean_cell(raw)
                            if target not in formats and raw not in (None, "") and not isinstance(raw, str):
                                fmt = used.Cells(row_index + 1, col + 1).NumberFormat
                                if isinstance(raw, datetime) and fmt in (None, "General"):
                                    fmt = "dd.mm.yyyy"
                                if fmt and fmt != "General":
                                    formats[target] = fmt
                        data.append(record)
                        added += 1

                    if first_sheet_only:
                        break

                result["files"] += 1
                reporter.log(f"Birleştirmeye eklendi: {name} ({added} satır)", "ok")
            except CancelledError:
                raise
            except Exception as e:
                result["errors"] += 1
                reporter.log(f"Birleştirilemedi ({name}): {e}", "error")
            finally:
                if book is not None:
                    book.Close(SaveChanges=False)

        if not data:
            reporter.log("Birleştirilecek veri bulunamadı.", "warning")
            return result
        if len(data) > 1048575:
            raise ValueError("Toplam satır sayısı Excel sınırını aşıyor. Tarih aralığını daraltın.")

        book = excel.Workbooks.Add()
        try:
            sheet = book.Worksheets(1)
            sheet.Name = "Birleştirilmiş"
            width = len(columns)

            def block(first_row, last_row):
                return sheet.Range(sheet.Cells(first_row, 1), sheet.Cells(last_row, width))

            block(1, 1).Value = [["'" + c for c in columns]]
            for start in range(0, len(data), 5000):
                if reporter.cancelled():
                    raise CancelledError()
                chunk = [[r.get(i) for i in range(width)] for r in data[start:start + 5000]]
                block(start + 2, start + 1 + len(chunk)).Value = chunk

            for index, fmt in formats.items():
                try:
                    sheet.Range(sheet.Cells(2, index + 1), sheet.Cells(len(data) + 1, index + 1)).NumberFormat = fmt
                except Exception as e:
                    reporter.debug(f"Biçim uygulanamadı ({columns[index]}): {e}")

            head = block(1, 1)
            head.Font.Bold = True
            head.Interior.Color = 0xF7EBDD  # açık mavi (BGR)
            block(1, len(data) + 1).AutoFilter()
            sheet.Activate()
            excel.ActiveWindow.SplitRow = 1
            excel.ActiveWindow.SplitColumn = 0
            excel.ActiveWindow.FreezePanes = True
            sheet.Columns.AutoFit()
            for i in range(1, width + 1):
                if sheet.Columns(i).ColumnWidth > 60:
                    sheet.Columns(i).ColumnWidth = 60

            book.SaveAs(os.path.abspath(output_path), FileFormat=51)  # 51 = .xlsx
            result["rows"] = len(data)
        finally:
            book.Close(SaveChanges=False)
        return result
    finally:
        if excel is not None:
            excel.Quit()
        excel = None
        pythoncom.CoUninitialize()


# --------------------------------------------------------------------------
# Bildirim (Reporter) - GUI ile iletişim
# --------------------------------------------------------------------------
class GuiReporter:
    def __init__(self, events: queue.Queue, cancel_event: threading.Event, verbose: bool = False):
        self.events = events
        self.cancel_event = cancel_event
        self.verbose = verbose

    def log(self, msg: str, level: str = "info") -> None:
        self.events.put(("log", level, msg))

    def debug(self, msg: str) -> None:
        if self.verbose:
            self.events.put(("log", "debug", msg))

    def progress(self, current: int, total: int, subject: str = "") -> None:
        self.events.put(("progress", current, total, subject))

    def finished(self, stats: Dict) -> None:
        self.events.put(("finished", stats))

    def error(self, msg: str) -> None:
        self.events.put(("error", msg))

    def cancelled(self) -> bool:
        return self.cancel_event.is_set()


# --------------------------------------------------------------------------
# Tarih seçici yardımcıları
# --------------------------------------------------------------------------
class DateEntry(tk.Frame):
    """Tarih ve saat girişi için bileşik widget."""

    def __init__(self, master, label: str, default_days_ago: int = 0, **kw):
        super().__init__(master, bg=T.CARD, **kw)
        self.var_date = tk.StringVar()
        self.var_time = tk.StringVar()

        default_date = datetime.now() - timedelta(days=default_days_ago)
        self.var_date.set(default_date.strftime("%d.%m.%Y"))
        self.var_time.set("00:00" if default_days_ago > 0 else "23:59")

        tk.Label(self, text=label, bg=T.CARD, fg=T.MUTED, font=ui(9)).pack(anchor="w")

        row = tk.Frame(self, bg=T.CARD)
        row.pack(fill="x", pady=(4, 0))

        date_frame = tk.Frame(row, bg=T.BG_SOFT, highlightthickness=1, highlightbackground=T.BORDER)
        date_frame.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.entry_date = tk.Entry(date_frame, textvariable=self.var_date, width=12,
                                   bg=T.BG_SOFT, fg=T.TEXT, insertbackground=T.TEXT,
                                   relief="flat", font=ui(9), bd=0, justify="center")
        self.entry_date.pack(padx=10, pady=6)

        time_frame = tk.Frame(row, bg=T.BG_SOFT, highlightthickness=1, highlightbackground=T.BORDER)
        time_frame.pack(side="left", fill="x", expand=True)
        self.entry_time = tk.Entry(time_frame, textvariable=self.var_time, width=8,
                                   bg=T.BG_SOFT, fg=T.TEXT, insertbackground=T.TEXT,
                                   relief="flat", font=ui(9), bd=0, justify="center")
        self.entry_time.pack(padx=10, pady=6)

    def get_datetime(self) -> Optional[datetime]:
        try:
            date_str = self.var_date.get().strip()
            time_str = self.var_time.get().strip()
            return datetime.strptime(f"{date_str} {time_str}", "%d.%m.%Y %H:%M")
        except Exception:
            return None

    def set_datetime(self, dt: datetime) -> None:
        self.var_date.set(dt.strftime("%d.%m.%Y"))
        self.var_time.set(dt.strftime("%H:%M"))


class PreviewDialog(tk.Toplevel):
    """Bulunan mailleri listeler; işaretlenenler indirilir."""

    def __init__(self, master, rows: List[Dict]):
        super().__init__(master)
        self.title("Önizleme - indirilecek mailleri işaretleyin")
        self.configure(bg=T.BG, padx=14, pady=14)
        self.geometry("1050x560")
        self.transient(master)
        self.rows = rows
        self.result: List[Dict] = []
        self.checked = [True] * len(rows)

        bar = tk.Frame(self, bg=T.BG)
        bar.pack(side="bottom", fill="x", pady=(12, 0))
        for text, cmd, kind, side in (("Tümünü Seç", lambda: self._set_all(True), "secondary", "left"),
                                      ("Seçimi Kaldır", lambda: self._set_all(False), "secondary", "left"),
                                      ("Seçilenleri İndir", self._apply, "primary", "right"),
                                      ("Vazgeç", self.destroy, "secondary", "right")):
            RoundedButton(bar, text, cmd, kind=kind, width=150, height=38, bg=T.BG).pack(side=side, padx=4)
        self.info = tk.Label(bar, bg=T.BG, fg=T.TEXT_SOFT, font=ui(9))
        self.info.pack(side="left", padx=12)

        columns = (("sec", "✓", 40), ("date", "Tarih", 120), ("sender", "Gönderen", 150),
                   ("subject", "Konu", 340), ("files", "Ekler", 360))
        self.tree = ttk.Treeview(self, columns=[c[0] for c in columns], show="headings")
        for key, title, width in columns:
            self.tree.heading(key, text=title)
            self.tree.column(key, width=width, stretch=key in ("subject", "files"))
        scroll = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        self.tree.pack(side="left", fill="both", expand=True)
        for i, r in enumerate(rows):
            self.tree.insert("", "end", iid=str(i),
                             values=("☑", r["date"], r["sender"], r["subject"], r["files"]))
        self.tree.bind("<Button-1>", self._click)
        self.tree.bind("<space>", lambda e: [self._toggle(i) for i in self.tree.selection()])
        self._update_info()
        self.grab_set()

    def _click(self, event):
        item = self.tree.identify_row(event.y)
        if item and self.tree.identify_column(event.x) == "#1":
            self._toggle(item)

    def _toggle(self, item, value=None):
        i = int(item)
        self.checked[i] = not self.checked[i] if value is None else value
        self.tree.set(item, "sec", "☑" if self.checked[i] else "☐")
        self._update_info()

    def _set_all(self, value: bool):
        for item in self.tree.get_children():
            self._toggle(item, value)

    def _update_info(self):
        self.info.configure(text=f"{sum(self.checked)} / {len(self.rows)} mail seçili")

    def _apply(self):
        self.result = [r for r, c in zip(self.rows, self.checked) if c]
        self.destroy()


# --------------------------------------------------------------------------
# Ana Pencere
# --------------------------------------------------------------------------
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Outlook Mail Arama ve Ek İndirme")
        self.configure(bg=T.BG)
        self.minsize(980, 640)
        self._center_window(1180, 800)

        self.events: queue.Queue = queue.Queue()
        self.cancel_event = threading.Event()
        self.worker: Optional[threading.Thread] = None
        self.started_at: Optional[float] = None
        self._running = False
        self.processor = None
        self.namespace = None  # Outlook namespace (klasör seçimi için)

        # Ayarlar
        self.download_folder = tk.StringVar(value=os.path.join(os.path.expanduser("~"), "Downloads", "Outlook_Ekler"))
        self.subject_filter = tk.StringVar()
        self.to_filter = tk.StringVar()
        self.sender_filter = tk.StringVar()
        self.max_mails = tk.IntVar(value=200)
        self.attachment_filter = tk.StringVar(value="all")
        self.create_subfolders = tk.BooleanVar(value=True)
        self.open_folder_after = tk.BooleanVar(value=True)
        self.debug_mode = tk.BooleanVar(value=False)
        # Klasör seçimi ayarları
        self.selected_folder_entry_id = tk.StringVar(value="")
        self.selected_folder_name = tk.StringVar(value="Gönderilenler (Varsayılan)")
        self.selected_folder_store_id = tk.StringVar(value="")

        self.include_subfolders = tk.BooleanVar(value=False)
        self.skip_inline = tk.BooleanVar(value=True)
        self.skip_downloaded = tk.BooleanVar(value=True)
        self.merge_excel = tk.BooleanVar(value=True)
        self.first_sheet_only = tk.BooleanVar(value=False)

        self._load_settings()
        self._build()
        self._append_log("Hazır. Klasör seçin, filtreleri ayarlayıp 'Ara ve Önizle' butonuna basın.", "info")
        self.after(80, self._drain_events)
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _center_window(self, w: int, h: int) -> None:
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.geometry(f"{w}x{h}+{max(0, (sw - w) // 2)}+{max(0, (sh - h) // 3)}")

    def _on_close(self) -> None:
        if self._running:
            if not messagebox.askyesno("İşlem sürüyor", "İndirme işlemi devam ediyor. İptal edip çıkmak istiyor musunuz?"):
                return
            self.cancel_event.set()
        self._save_settings()
        self.destroy()

    def _build(self) -> None:
        self._setup_style()
        root = tk.Frame(self, bg=T.BG, padx=20, pady=16)
        root.pack(fill="both", expand=True)
        self._build_header(root)
        body = tk.Frame(root, bg=T.BG)
        body.pack(fill="both", expand=True, pady=(16, 0))
        body.columnconfigure(0, minsize=440)
        body.columnconfigure(1, weight=1)
        body.rowconfigure(0, weight=1)
        left = tk.Frame(body, bg=T.CARD, highlightthickness=1, highlightbackground=T.BORDER)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 16))
        self._build_sidebar(left)
        right = tk.Frame(body, bg=T.BG)
        right.grid(row=0, column=1, sticky="nsew")
        self._build_summary(right)
        self._build_progress(right)
        self._build_log(right)
        self.bind("<Control-Return>", lambda e: self._start())

    def _setup_style(self) -> None:
        style = ttk.Style(self)
        style.theme_use("default")
        style.configure("Treeview", background=T.CARD, fieldbackground=T.CARD, foreground=T.TEXT,
                        borderwidth=0, rowheight=30, font=ui(9))
        style.configure("Treeview.Heading", background=T.CARD_HI, foreground=T.TEXT,
                        relief="flat", padding=6, font=ui(9, "bold"))
        style.map("Treeview", background=[("selected", T.ACCENT_DIM)], foreground=[("selected", T.TEXT)])

    def _build_header(self, parent) -> None:
        head = tk.Frame(parent, bg=T.BG)
        head.pack(fill="x")
        tk.Label(head, text="Mail Ek İndirici", bg=T.BG, fg=T.TEXT, font=ui(18, "bold")).pack(side="left")
        tk.Label(head, text=f"v{APP_VERSION}   Outlook açık olmalıdır", bg=T.BG, fg=T.MUTED,
                 font=ui(9)).pack(side="left", padx=14, pady=(8, 0))
        self.status_pill = tk.Canvas(head, width=180, height=32, bg=T.BG, highlightthickness=0)
        self.status_pill.pack(side="right")
        self._draw_pill("Hazır", T.MUTED, T.CARD_HI)

    def _draw_pill(self, text: str, fg: str, bg: str) -> None:
        c = self.status_pill
        c.delete("all")
        round_rect(c, 1, 1, 179, 31, 15, fill=bg, outline=bg)
        c.create_oval(14, 12, 22, 20, fill=fg, outline="")
        c.create_text(96, 16, text=text, fill=T.TEXT, font=ui(9, "bold"))

    def _label(self, parent, text):
        tk.Label(parent, text=text, bg=T.CARD, fg=T.TEXT_SOFT, font=ui(9)).pack(anchor="w", pady=(10, 4))

    def _input(self, parent, var, button=None, command=None, **kw) -> tk.Entry:
        row = tk.Frame(parent, bg=T.CARD)
        row.pack(fill="x")
        if button:
            RoundedButton(row, button, command, kind="secondary", width=100, height=36,
                          font_size=9).pack(side="right", padx=(8, 0))
        wrap = tk.Frame(row, bg=T.BG_SOFT, highlightthickness=1, highlightbackground=T.BG_SOFT,
                        highlightcolor=T.ACCENT)
        wrap.pack(side="left", fill="x", expand=True)
        entry = tk.Entry(wrap, textvariable=var, bg=T.BG_SOFT, fg=T.TEXT, insertbackground=T.TEXT,
                         readonlybackground=T.BG_SOFT, disabledbackground=T.BG_SOFT,
                         relief="flat", bd=0, font=ui(10), **kw)
        entry.pack(fill="x", padx=10, pady=7)
        return entry

    def _segment(self, parent, options, command) -> dict:
        row = tk.Frame(parent, bg=T.CARD)
        row.pack(fill="x", pady=(0, 2))
        buttons = {}
        for i, (key, text) in enumerate(options):
            row.columnconfigure(i, weight=1, uniform="seg")
            buttons[key] = RoundedButton(row, text, lambda k=key: command(k), kind="secondary",
                                         width=60, height=32, font_size=9)
            buttons[key].grid(row=0, column=i, sticky="ew", padx=2)
        return buttons

    @staticmethod
    def _highlight(buttons, selected) -> None:
        for key, button in buttons.items():
            button._kind = "primary" if key == selected else "secondary"
            button._draw()

    def _set_att_filter(self, key) -> None:
        if not self._running:
            self.attachment_filter.set(key)
            self._highlight(self.att_buttons, key)

    def _build_sidebar(self, parent) -> None:
        bottom = tk.Frame(parent, bg=T.CARD, padx=16, pady=14)
        bottom.pack(side="bottom", fill="x")
        self.start_btn = RoundedButton(bottom, "Ara ve Önizle", self._start, height=46, width=270, font_size=11)
        self.start_btn.pack(side="left", fill="x", expand=True)
        self.cancel_btn = RoundedButton(bottom, "İptal", self._cancel, kind="secondary", width=100, height=46)
        self.cancel_btn.pack(side="left", padx=(10, 0))
        self.cancel_btn.set_enabled(False)

        tabbar = tk.Frame(parent, bg=T.CARD, padx=14, pady=12)
        tabbar.pack(fill="x")
        holder = tk.Frame(parent, bg=T.CARD)
        holder.pack(fill="both", expand=True)
        canvas = tk.Canvas(holder, bg=T.CARD, highlightthickness=0, width=400, height=100)
        scroll = ttk.Scrollbar(holder, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        pages = {k: tk.Frame(canvas, bg=T.CARD, padx=16) for k in ("search", "options")}
        window = canvas.create_window(0, 0, window=pages["search"], anchor="nw")

        def resize(_=None):
            canvas.itemconfigure(window, width=canvas.winfo_width())
            canvas.configure(scrollregion=canvas.bbox("all"))
        canvas.bind("<Configure>", resize)
        for page in pages.values():
            page.bind("<Configure>", resize)

        def wheel(e):
            if canvas.yview() != (0.0, 1.0):
                canvas.yview_scroll(int(-e.delta / 120), "units")
        canvas.bind("<Enter>", lambda e: canvas.bind_all("<MouseWheel>", wheel))
        canvas.bind("<Leave>", lambda e: canvas.unbind_all("<MouseWheel>"))

        def show(key):
            canvas.itemconfigure(window, window=pages[key])
            canvas.yview_moveto(0)
            self._highlight(tabs, key)
        tabs = self._segment(tabbar, (("search", "Arama"), ("options", "Seçenekler")), show)
        self._highlight(tabs, "search")
        self._build_search_page(pages["search"])
        self._build_options_page(pages["options"])

    def _build_search_page(self, page) -> None:
        self._label(page, "Outlook klasörü")
        self.folder_entry = self._input(page, self.selected_folder_name, "Seç…", self._pick_folder,
                                        state="readonly")
        self._label(page, "Konu içeriyor")
        self.entry_subject = self._input(page, self.subject_filter)
        self._label(page, "Alıcı içeriyor")
        self.entry_to = self._input(page, self.to_filter)
        self._label(page, "Gönderen içeriyor")
        self.entry_sender = self._input(page, self.sender_filter)

        self._label(page, "Tarih aralığı")
        self.date_buttons = self._segment(page, [(n, n) for n in ("Bugün", "Dün", "Bu hafta", "Bu ay", "30 gün")],
                                          self._quick_date)
        dates = tk.Frame(page, bg=T.CARD)
        dates.pack(fill="x", pady=(6, 0))
        dates.columnconfigure((0, 1), weight=1)
        self.date_from = DateEntry(dates, "Başlangıç", default_days_ago=30)
        self.date_from.grid(row=0, column=0, sticky="ew", padx=(0, 6))
        self.date_to = DateEntry(dates, "Bitiş")
        self.date_to.grid(row=0, column=1, sticky="ew", padx=(6, 0))
        self._highlight(self.date_buttons, "30 gün")
        for var in (self.date_from.var_date, self.date_to.var_date):
            var.trace_add("write", lambda *_: self._highlight(self.date_buttons, None))

        self._label(page, "Ek türü")
        self.att_buttons = self._segment(page, (("all", "Tümü"), ("excel", "Excel"), ("pdf", "PDF")),
                                         self._set_att_filter)
        self._highlight(self.att_buttons, self.attachment_filter.get())
        self._label(page, "İndirme klasörü")
        self.entry_folder = self._input(page, self.download_folder, "Gözat…", self._browse_folder)

    def _build_options_page(self, page) -> None:
        groups = (
            ("Arama", (("Alt klasörleri de tara", self.include_subfolders),
                       ("İmza logolarını atla", self.skip_inline),
                       ("Daha önce indirilenleri atla", self.skip_downloaded))),
            ("İndirme", (("Her mail için alt klasör oluştur", self.create_subfolders),
                         ("Bitince klasörü aç", self.open_folder_after))),
            ("Excel", (("Dosyaları tek dosyada birleştir", self.merge_excel),
                       ("Sadece ilk sayfayı al", self.first_sheet_only))),
            ("Gelişmiş", (("Ayrıntılı kayıt", self.debug_mode),)),
        )
        for title, items in groups:
            tk.Label(page, text=title, bg=T.CARD, fg=T.TEXT, font=ui(11, "bold")).pack(anchor="w", pady=(12, 6))
            for text, var in items:
                Switch(page, text, var.get(), var.set).pack(anchor="w", pady=3)
        self._label(page, "Maksimum mail sayısı")
        tk.Spinbox(page, from_=10, to=2000, textvariable=self.max_mails, width=8, bg=T.BG_SOFT, fg=T.TEXT,
                   buttonbackground=T.CARD_HI, insertbackground=T.TEXT, relief="flat",
                   font=ui(10)).pack(anchor="w", pady=(0, 12))

    def _build_summary(self, parent) -> None:
        grid = tk.Frame(parent, bg=T.BG)
        grid.pack(fill="x")
        self.summary_values = {}
        for i, (key, label) in enumerate((("mails_found", "Bulunan mail"), ("attachments", "Ek"),
                                          ("downloaded", "İndirilen"), ("errors", "Hata"))):
            grid.columnconfigure(i, weight=1, uniform="stat")
            card = Card(grid)
            card.grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else 5, 0 if i == 3 else 5))
            self.summary_values[key] = tk.Label(card.body, text="—", bg=T.CARD, fg=T.TEXT, font=ui(22, "bold"))
            self.summary_values[key].pack(anchor="w")
            tk.Label(card.body, text=label, bg=T.CARD, fg=T.MUTED, font=ui(9)).pack(anchor="w")

    def _build_progress(self, parent) -> None:
        card = Card(parent)
        card.pack(fill="x", pady=12)
        top = tk.Frame(card.body, bg=T.CARD)
        top.pack(fill="x")
        self.elapsed_label = tk.Label(top, text="00:00", bg=T.CARD, fg=T.MUTED, font=(T.MONO, 10))
        self.elapsed_label.pack(side="right")
        self.activity = tk.Label(top, text="Filtreleri ayarlayıp aramayı başlatın (Ctrl+Enter).",
                                 bg=T.CARD, fg=T.TEXT, font=ui(10), anchor="w")
        self.activity.pack(side="left", fill="x", expand=True)
        self.bar = ProgressBar(card.body, height=6)
        self.bar.pack(fill="x", pady=10)
        self.progress_detail = tk.Label(card.body, text="", bg=T.CARD, fg=T.TEXT_SOFT, font=ui(8), anchor="w")
        self.progress_detail.pack(fill="x")
        row = tk.Frame(card.body, bg=T.CARD)
        row.pack(fill="x")
        self.open_dir_btn = RoundedButton(row, "Klasörü Aç", self._open_folder, kind="ghost", width=120, height=34)
        self.open_dir_btn.pack(side="right")
        self.open_dir_btn.set_enabled(False)
        self.summary_note = tk.Label(row, text="Henüz arama yapılmadı.", bg=T.CARD, fg=T.MUTED,
                                     font=ui(9), anchor="w", justify="left", wraplength=360)
        self.summary_note.pack(side="left", fill="x", expand=True)

    def _build_log(self, parent) -> None:
        card = Card(parent)
        card.pack(fill="both", expand=True)
        head = tk.Frame(card.body, bg=T.CARD)
        head.pack(fill="x", pady=(0, 8))
        tk.Label(head, text="İşlem günlüğü", bg=T.CARD, fg=T.TEXT, font=ui(11, "bold")).pack(side="left")
        RoundedButton(head, "Temizle", self._clear_log, kind="ghost", width=80, height=28,
                      font_size=9).pack(side="right")
        self.log = tk.Text(card.body, bg=T.LOG_BG, fg=T.TEXT_SOFT, relief="flat", bd=0, height=8, width=40,
                           font=(T.MONO, 9), wrap="word", padx=12, pady=10, state="disabled")
        scroll = ttk.Scrollbar(card.body, command=self.log.yview)
        self.log.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        self.log.pack(side="left", fill="both", expand=True)
        for tag, color in (("time", T.MUTED), ("info", T.TEXT_SOFT), ("ok", T.OK), ("warning", T.WARN),
                           ("error", T.ERR), ("step", T.ACCENT_HI), ("debug", T.MUTED)):
            self.log.tag_configure(tag, foreground=color)

    def _quick_date(self, name: str) -> None:
        if self._running:
            return
        today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
        start = {"Bugün": today, "Dün": today - timedelta(days=1),
                 "Bu hafta": today - timedelta(days=today.weekday()),
                 "Bu ay": today.replace(day=1), "30 gün": today - timedelta(days=30)}[name]
        end = start if name == "Dün" else today
        self.date_from.set_datetime(start)
        self.date_to.set_datetime(end.replace(hour=23, minute=59))
        self._highlight(self.date_buttons, name)

    def _browse_folder(self) -> None:
        current = self.download_folder.get().strip()
        path = filedialog.askdirectory(title="İndirme Klasörü Seç", initialdir=current or os.path.expanduser("~"))
        if path:
            self.download_folder.set(path)

    def _pick_folder(self) -> None:
        """Outlook klasör seçim dialogunu aç."""
        if win32com is None:
            messagebox.showerror("Eksik kütüphane", "pywin32 yüklü değil.\n'pip install pywin32' çalıştırın.")
            return

        # Outlook'a bağlanıp namespace al - CoUninitialize YAPMAYIZ, dialog kullanacak
        try:
            pythoncom.CoInitialize()
            outlook = win32com.client.Dispatch("Outlook.Application")
            namespace = outlook.GetNamespace("MAPI")
        except Exception as e:
            messagebox.showerror("Bağlantı hatası", f"Outlook'a bağlanılamadı:\n{e}")
            pythoncom.CoUninitialize()
            return

        # Dialog aç - dialog kapanınca CoUninitialize yapacak
        dlg = FolderSelectDialog(self, namespace, self.selected_folder_entry_id.get(),
                                 self.selected_folder_store_id.get())
        if dlg.result is not None:
            self.namespace = namespace  # Worker için sakla
            self.selected_folder_entry_id.set(dlg.result_entry_id)
            try:
                self.selected_folder_store_id.set(dlg.result.StoreID)
            except Exception:
                self.selected_folder_store_id.set("")
            self.selected_folder_name.set(dlg.result.Name)
            self.folder_entry.configure(state="normal")
            self.folder_entry.delete(0, tk.END)
            self.folder_entry.insert(0, dlg.result.Name)
            self.folder_entry.configure(state="readonly")
            self._append_log(f"Klasör seçildi: {dlg.result.Name}", "ok")
        else:
            # İptal edildiyse COM'u temizle
            pythoncom.CoUninitialize()

    def _clear_log(self) -> None:
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")

    def _open_folder(self) -> None:
        path = self.download_folder.get().strip()
        if not path or not os.path.isdir(path):
            messagebox.showwarning("Klasör yok", "İndirme klasörü bulunamadı.")
            return
        try:
            os.startfile(path)
        except Exception:
            import subprocess
            subprocess.Popen(["explorer", path])

    def _append_log(self, message: str, level: str = "info", stamp: Optional[str] = None) -> None:
        stamp = stamp or datetime.now().strftime("%H:%M:%S")
        self.log.configure(state="normal")
        self.log.insert("end", f"{stamp}  ", ("time",))
        self.log.insert("end", f"{message}\n", (level,))
        self.log.configure(state="disabled")
        self.log.see("end")

    def _set_running(self, running: bool) -> None:
        self._running = running
        self.start_btn.set_enabled(not running)
        self.cancel_btn.set_enabled(running)
        self.start_btn.set_text("İşlem sürüyor…" if running else "Ara ve Önizle")
        self.entry_folder.configure(state="disabled" if running else "normal")
        self.entry_subject.configure(state="disabled" if running else "normal")
        self.entry_to.configure(state="disabled" if running else "normal")
        self.entry_sender.configure(state="disabled" if running else "normal")
        self.folder_entry.configure(state="disabled" if running else "readonly")

    def _reset_ui(self) -> None:
        self.bar.set_mode("idle")
        self.bar.set_value(0)
        self.elapsed_label.configure(text="00:00")
        self.progress_detail.configure(text="")
        self.open_dir_btn.set_enabled(False)
        for key in self.summary_values:
            self.summary_values[key].configure(text="—")
        self.summary_note.configure(text="Arama ve indirme işlemi başlatılıyor…", fg=T.MUTED)

    def _start(self) -> None:
        if self._running:
            return

        folder = self.download_folder.get().strip()
        if not folder:
            messagebox.showwarning("Eksik bilgi", "Lütfen indirme klasörünü seçin.")
            return

        os.makedirs(folder, exist_ok=True)

        date_from = self.date_from.get_datetime()
        date_to = self.date_to.get_datetime()

        for entry, value in ((self.date_from, date_from), (self.date_to, date_to)):
            text = entry.var_date.get().strip() + entry.var_time.get().strip()
            if value is None and entry.var_date.get().strip():
                messagebox.showwarning("Tarih hatası", f"Geçersiz tarih/saat: {text}\nBiçim: GG.AA.YYYY ve SS:DD")
                return

        if date_from and date_to and date_from > date_to:
            messagebox.showwarning("Tarih hatası", "Başlangıç tarihi bitiş tarihinden sonra olamaz.")
            return

        if win32com is None:
            messagebox.showerror("Eksik kütüphane", "pywin32 yüklü değil.\nKomut satırında 'pip install pywin32' çalıştırın.")
            return

        filters = {
            "subject": self.subject_filter.get().strip() or None,
            "to": self.to_filter.get().strip() or None,
            "sender": self.sender_filter.get().strip() or None,
            "date_from": date_from,
            "date_to": date_to,
            "max_mails": self.max_mails.get(),
            "attachment_filter": self.attachment_filter.get(),
            "store_id": self.selected_folder_store_id.get(),
            "include_subfolders": self.include_subfolders.get(),
            "skip_inline": self.skip_inline.get(),
        }

        self.cancel_event.clear()
        self._reset_ui()
        self._set_running(True)
        self._draw_pill("Çalışıyor", T.ACCENT, T.ACCENT_DIM)
        self.activity.configure(text="Outlook'a bağlanılıyor…", fg=T.TEXT_SOFT)
        self.bar.set_mode("indeterminate")
        self.started_at = time.time()
        self._append_log("İşlem başlatıldı.", "step")
        self._tick_elapsed()

        # Seçili klasör EntryID'sini worker'a geç
        selected_entry_id = self.selected_folder_entry_id.get().strip() or None
        self.worker = threading.Thread(target=self._worker, args=(filters, selected_entry_id), daemon=True)
        self.worker.start()

    def _worker(self, filters: Dict, selected_folder_entry_id: Optional[str]) -> None:
        reporter = GuiReporter(self.events, self.cancel_event, verbose=self.debug_mode.get())
        processor = OutlookProcessor(reporter)
        self.processor = processor
        processor.skip_inline = filters["skip_inline"]

        try:
            if not processor.connect():
                reporter.error("Outlook'a bağlanılamadı.")
                return

            # Klasörü belirle
            if selected_folder_entry_id:
                target_folder = processor.get_folder_by_entry_id(
                    selected_folder_entry_id, filters.get("store_id", ""))
                if target_folder is None:
                    # Yanlış klasörde arama yapmamak için dur
                    reporter.error("Seçili klasör bulunamadı. Lütfen klasörü yeniden seçin.")
                    return
            else:
                target_folder = processor.get_sent_folder()

            if target_folder is None:
                reporter.error("Hiçbir klasör seçilemedi.")
                return

            reporter.log(f"Seçili klasör: {target_folder.Name}", "info")

            # Arama
            reporter.log("Mailler aranıyor…", "step")
            mails = processor.search_tree(target_folder, filters)

            if not mails:
                reporter.log("Filtreye uygun ve eki olan mail bulunamadı.", "warning")
                reporter.finished({"mails_found": 0, "attachments": 0, "downloaded": 0, "errors": 0})
                return

            rows = []
            for mail in mails:
                names = [a["filename"] for a in processor.filter_attachments(
                    processor.get_attachments_info(mail), filters["attachment_filter"])]
                when = to_naive(mail.ReceivedTime)
                rows.append({"id": mail.EntryID, "store": mail.Parent.StoreID,
                             "date": f"{when:%d.%m.%Y %H:%M}" if when else "",
                             "sender": mail.SenderName or "", "subject": mail.Subject or "",
                             "files": ", ".join(names), "count": len(names)})
            reporter.events.put(("preview", rows))

        except CancelledError:
            reporter.events.put(("cancelled", None))
        except Exception as e:
            reporter.error(f"Beklenmeyen hata: {e}")

    def _show_preview(self, rows: List[Dict]) -> None:
        dlg = PreviewDialog(self, rows)
        self.wait_window(dlg)
        if not dlg.result:
            self.activity.configure(text="İndirme yapılmadı.", fg=T.MUTED)
            self.summary_note.configure(text="Önizleme kapatıldı, dosya indirilmedi.", fg=T.MUTED)
            self._draw_pill("Hazır", T.MUTED, T.CARD_HI)
            return
        options = (self.download_folder.get().strip(), self.attachment_filter.get(),
                   self.create_subfolders.get(), self.skip_downloaded.get(),
                   self.skip_inline.get(), self.debug_mode.get(),
                   self.merge_excel.get(), self.first_sheet_only.get())
        self.cancel_event.clear()
        self._set_running(True)
        self._draw_pill("Çalışıyor", T.ACCENT, T.ACCENT_DIM)
        self.started_at = time.time()
        self._tick_elapsed()
        self.worker = threading.Thread(target=self._download_worker, args=(dlg.result, options), daemon=True)
        self.worker.start()

    def _download_worker(self, rows: List[Dict], options: tuple) -> None:
        folder, att_filter, subfolders, skip_old, skip_inline, debug, merge, first_only = options
        reporter = GuiReporter(self.events, self.cancel_event, verbose=debug)
        processor = OutlookProcessor(reporter)
        processor.skip_inline = skip_inline

        def progress_cb(current, total, subject):
            if reporter.cancelled():
                raise CancelledError()
            reporter.progress(current, total, subject)

        try:
            if not processor.connect():
                reporter.error("Outlook'a bağlanılamadı.")
                return
            mails = [processor.namespace.GetItemFromID(r["id"], r["store"]) for r in rows]
            stats = processor.download_attachments(mails, folder, att_filter, subfolders,
                                                   progress_cb, skip_old)
            stats["mails_found"] = len(mails)
            stats["attachments"] = stats["total"]

            excel_files = list(dict.fromkeys(stats["excel_files"]))
            if merge and excel_files:
                reporter.log(f"{len(excel_files)} Excel dosyası birleştiriliyor…", "step")
                output = os.path.join(folder, f"{MERGED_PREFIX}{datetime.now():%Y-%m-%d_%H%M%S}.xlsx")
                try:
                    merged = merge_excel_files(excel_files, output, reporter, first_only)
                    stats["errors"] += merged["errors"]
                    if merged["rows"]:
                        stats["merged_path"] = output
                        stats["merged_rows"] = merged["rows"]
                except CancelledError:
                    raise
                except Exception as e:
                    stats["errors"] += 1
                    reporter.log(f"Birleştirme hatası: {e}", "error")
            reporter.finished(stats)
        except CancelledError:
            reporter.events.put(("cancelled", None))
        except Exception as e:
            reporter.error(f"Beklenmeyen hata: {e}")

    def _cancel(self) -> None:
        if not self._running:
            return
        self.cancel_event.set()
        self.cancel_btn.set_enabled(False)
        self._append_log("İptal isteği gönderildi…", "warning")
        self.activity.configure(text="İptal ediliyor…", fg=T.WARN)

    def _drain_events(self) -> None:
        try:
            while True:
                event = self.events.get_nowait()
                self._handle_event(event)
        except queue.Empty:
            pass
        self.after(70, self._drain_events)

    def _handle_event(self, event: tuple) -> None:
        kind = event[0]
        if kind == "log":
            _, level, msg = event
            self._append_log(msg, level)
        elif kind == "progress":
            _, current, total, subject = event
            self.bar.set_mode("determinate")
            self.bar.set_value(current / total if total > 0 else 0)
            self.activity.configure(text=f"İşleniyor: {current}/{total}", fg=T.TEXT_SOFT)
            self.progress_detail.configure(text=f"{subject[:60]}" + ("…" if len(subject) > 60 else ""))
        elif kind == "preview":
            rows = event[1]
            self._set_running(False)
            self.bar.set_mode("idle")
            self.started_at = None
            self._draw_pill("Seçim bekliyor", T.WARN, T.WARN_DIM)
            self.activity.configure(text=f"{len(rows)} mail bulundu. İndirilecekleri seçin.", fg=T.WARN)
            self.summary_values["mails_found"].configure(text=str(len(rows)))
            self.summary_values["attachments"].configure(text=str(sum(r["count"] for r in rows)))
            self.after(50, lambda: self._show_preview(rows))
        elif kind == "finished":
            self._on_finished(event[1])
        elif kind == "cancelled":
            self._finish("İptal edildi", T.WARN, T.WARN_DIM)
            self._append_log("İşlem kullanıcı tarafından iptal edildi.", "warning")
        elif kind == "error":
            self._finish("Hata", T.ERR, T.ERR_DIM)
            for line in str(event[1]).splitlines():
                self._append_log(line, "error")
            self.summary_note.configure(text="İşlem tamamlanamadı. Ayrıntı için günlüğe bakın.", fg=T.ERR)

    def _on_finished(self, stats: Dict) -> None:
        self._finish("Tamamlandı", T.OK, T.OK_DIM)
        self.bar.set_mode("determinate")
        self.bar.set_value(1.0)

        self.summary_values["mails_found"].configure(text=str(stats.get("mails_found", 0)))
        self.summary_values["attachments"].configure(text=str(stats.get("attachments", 0)))
        self.summary_values["downloaded"].configure(text=str(stats.get("downloaded", 0)))
        self.summary_values["errors"].configure(text=str(stats.get("errors", 0)))

        downloaded = stats.get("downloaded", 0)
        errors = stats.get("errors", 0)
        if errors == 0:
            note = f"{downloaded} dosya başarıyla indirildi."
            color = T.OK
        else:
            note = f"{downloaded} dosya indirildi, {errors} hata oluştu."
            color = T.WARN if downloaded > 0 else T.ERR

        merged_path = stats.get("merged_path")
        if merged_path:
            note += f" Birleştirildi: {stats['merged_rows']} satır."
            self._append_log(f"Birleştirilmiş dosya: {merged_path}", "ok")

        self.summary_note.configure(
            text=f"{note} · {datetime.now():%d.%m.%Y %H:%M}",
            fg=color,
        )
        self._append_log(f"İşlem tamamlandı: {downloaded} indirildi, {errors} hata.", "ok" if errors == 0 else "warning")
        self.open_dir_btn.set_enabled(True)
        skipped = stats.get("skipped", 0)
        if skipped:
            self._append_log(f"{skipped} ek daha önce indirildiği için atlandı.", "info")
        if self.open_folder_after.get() and (downloaded or merged_path):
            self._open_folder()

    def _finish(self, pill: str, color: str, bg: str, duration: Optional[float] = None) -> None:
        if duration is None and self.started_at is not None:
            duration = time.time() - self.started_at
        self._set_running(False)
        self.bar.set_mode("idle")
        self._draw_pill(pill, color, bg)
        self.started_at = None
        if duration is not None:
            self.elapsed_label.configure(text=self._fmt_duration(duration))
        self.activity.configure(
            text={"Tamamlandı": "İşlem başarıyla tamamlandı.",
                  "Hata": "İşlem sırasında hata oluştu.",
                  "İptal edildi": "İşlem iptal edildi."}.get(pill, pill),
            fg=color,
        )
        self._save_settings()

    def _tick_elapsed(self) -> None:
        if self.started_at is None:
            return
        elapsed = time.time() - self.started_at
        self.elapsed_label.configure(text=self._fmt_duration(elapsed))
        self.after(200, self._tick_elapsed)

    @staticmethod
    def _fmt_duration(seconds: float) -> str:
        seconds = int(max(0, seconds))
        if seconds < 60:
            return f"{seconds} sn"
        return f"{seconds // 60:02d}:{seconds % 60:02d}"

    def _load_settings(self) -> None:
        try:
            with open(SETTINGS_FILE, "r", encoding="utf-8") as fh:
                data = json.load(fh)
            self.download_folder.set(data.get("download_folder") or self.download_folder.get())
            self.subject_filter.set(data.get("subject_filter", ""))
            self.to_filter.set(data.get("to_filter", ""))
            self.sender_filter.set(data.get("sender_filter", ""))
            self.max_mails.set(int(data.get("max_mails", 200)))
            self.attachment_filter.set(data.get("attachment_filter", "all"))
            self.create_subfolders.set(bool(data.get("create_subfolders", True)))
            self.open_folder_after.set(bool(data.get("open_folder_after", True)))
            self.debug_mode.set(bool(data.get("debug_mode", False)))
            for name in ("include_subfolders", "skip_inline", "skip_downloaded",
                         "merge_excel", "first_sheet_only"):
                var = getattr(self, name)
                var.set(bool(data.get(name, var.get())))
            self.selected_folder_entry_id.set(data.get("selected_folder_entry_id", ""))
            self.selected_folder_name.set(data.get("selected_folder_name", "Gönderilenler (Varsayılan)"))
            self.selected_folder_store_id.set(data.get("selected_folder_store_id", ""))
        except Exception:
            pass

    def _save_settings(self) -> None:
        try:
            with open(SETTINGS_FILE, "w", encoding="utf-8") as fh:
                json.dump({
                    "download_folder": self.download_folder.get().strip(),
                    "subject_filter": self.subject_filter.get().strip(),
                    "to_filter": self.to_filter.get().strip(),
                    "sender_filter": self.sender_filter.get().strip(),
                    "max_mails": int(self.max_mails.get()),
                    "attachment_filter": self.attachment_filter.get(),
                    "create_subfolders": self.create_subfolders.get(),
                    "open_folder_after": self.open_folder_after.get(),
                    "debug_mode": self.debug_mode.get(),
                    "include_subfolders": self.include_subfolders.get(),
                    "skip_inline": self.skip_inline.get(),
                    "skip_downloaded": self.skip_downloaded.get(),
                    "merge_excel": self.merge_excel.get(),
                    "first_sheet_only": self.first_sheet_only.get(),
                    "selected_folder_entry_id": self.selected_folder_entry_id.get(),
                    "selected_folder_name": self.selected_folder_name.get(),
                    "selected_folder_store_id": self.selected_folder_store_id.get(),
                }, fh, ensure_ascii=False, indent=2)
        except Exception:
            pass


class CancelledError(Exception):
    """Kullanıcı işlemi iptal etti."""
    pass


def enable_dpi() -> None:
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def apply_dark_titlebar(window) -> None:
    """Windows başlık çubuğunu koyu temaya çevirir."""
    try:
        hwnd = ctypes.windll.user32.GetParent(window.winfo_id())
        enabled = ctypes.c_int(1)
        for attribute in (20, 19):
            ctypes.windll.dwmapi.DwmSetWindowAttribute(
                hwnd, attribute, ctypes.byref(enabled), ctypes.sizeof(enabled)
            )
        color = ctypes.c_int(0x00000000 | (0x1d << 16) | (0x18 << 8) | 0x16)
        ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 34, ctypes.byref(color), ctypes.sizeof(color))
    except Exception:
        pass


def apply_icon(window) -> None:
    """Pencere ikonunu çizer."""
    try:
        from PIL import Image, ImageDraw, ImageTk
    except Exception:
        return
    size = 64
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle((2, 2, size - 2, size - 2), radius=16, fill=(59, 130, 246, 255))
    draw.text((16, 14), "📧", fill=(255, 255, 255, 255), font_size=28)
    photo = ImageTk.PhotoImage(img)
    window.iconphoto(True, photo)
    window._icon_ref = photo


def main() -> None:
    enable_dpi()
    app = App()
    apply_dark_titlebar(app)
    apply_icon(app)
    app.mainloop()


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        pass