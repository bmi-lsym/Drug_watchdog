from __future__ import annotations

import json
import logging
import math
import numbers
import os
import sys
from dataclasses import dataclass
from datetime import datetime, time, timedelta
from logging.handlers import RotatingFileHandler
from pathlib import Path
import tkinter as tk
from tkinter import ttk

import pandas as pd

import queue
import threading

import pystray
from PIL import Image, ImageDraw


APP_NAME = "Drug_Watchdog"
CHECK_TIME = time(9, 0)
WARNING_DAYS = 3

# Checking every 15 seconds makes scheduling tolerant of sleep/wake,
# system-clock changes and daylight-saving changes.
SCHEDULER_POLL_MS = 15_000


def application_directory() -> Path:
    """Directory containing the executable, or the script during development."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


APP_DIR = application_directory()
CONFIG_PATH = APP_DIR / "config.json"
LOG_PATH = APP_DIR / "drug_watchdog.log"

# PyWhatKit writes a small log in its current working directory.
# Use a writable deployment directory such as C:\VialMonitor.
os.chdir(APP_DIR)

# Some third-party libraries print messages. Prevent problems in a windowed
# PyInstaller executable where stdout/stderr can be None.
if sys.stdout is None:
    sys.stdout = open(os.devnull, "w", encoding="utf-8")
if sys.stderr is None:
    sys.stderr = open(os.devnull, "w", encoding="utf-8")


logger = logging.getLogger("drug_watchdog")
logger.setLevel(logging.INFO)

try:
    log_handler = RotatingFileHandler(
        LOG_PATH,
        maxBytes=1_000_000,
        backupCount=3,
        encoding="utf-8",
    )
    log_handler.setFormatter(
        logging.Formatter("%(asctime)s %(levelname)s %(message)s")
    )
    logger.addHandler(log_handler)
except OSError:
    logger.addHandler(logging.NullHandler())


class DataError(Exception):
    """The configuration or workbook contains unusable data."""


@dataclass(frozen=True)
class Config:
    excel_path: Path
    whatsapp_group_id: str
    check_time_h: int
    check_time_m: int
    browser_wait_seconds: int
    close_tab_after_send: bool
    tab_close_delay_seconds: int


def load_config() -> Config:
    with CONFIG_PATH.open("r", encoding="utf-8") as stream:
        raw = json.load(stream)

    if not isinstance(raw, dict):
        raise DataError("config.json must contain a JSON object.")

    excel_value = str(raw.get("excel_path", "input.xls")).strip()
    if not excel_value:
        raise DataError("excel_path cannot be empty.")

    excel_path = Path(excel_value).expanduser()
    if not excel_path.is_absolute():
        excel_path = APP_DIR / excel_path

    group_id = str(raw.get("whatsapp_group_id", "")).strip()

    # Accept either the group ID or a complete invite URL.
    if "chat.whatsapp.com/" in group_id:
        group_id = group_id.rstrip("/").rsplit("/", 1)[-1]
        
    checktime = str(raw.get("check_time", "9:00")).strip()
    
    try:
        checktime_h = int(checktime.rsplit(":", 1)[-2])
        checktime_m = int(checktime.rsplit(":", 1)[-1])
    except (TypeError, ValueError) as exc:
        raise DataError(
            "Check time must be provided in h:m format."
        ) from exc
    
    if checktime_h < 0 or checktime_h > 23 :
        raise DataError("Check time hour must be 0 to 23.")
    if checktime_m < 0 or checktime_m > 59 :
        raise DataError("Check time minutes must be 0 to 59.")

    if not group_id:
        raise DataError("whatsapp_group_id is required in config.json.")

    try:
        wait_seconds = int(raw.get("browser_wait_seconds", 30))
        close_delay = int(raw.get("tab_close_delay_seconds", 5))
    except (TypeError, ValueError) as exc:
        raise DataError(
            "Browser wait/close settings must be integers."
        ) from exc

    if wait_seconds < 15:
        raise DataError("browser_wait_seconds must be at least 15.")
    if close_delay < 1:
        raise DataError("tab_close_delay_seconds must be at least 1.")

    close_tab = raw.get("close_tab_after_send", True)
    if not isinstance(close_tab, bool):
        raise DataError("close_tab_after_send must be true or false.")

    return Config(
        excel_path=excel_path.resolve(),
        whatsapp_group_id=group_id,
        check_time_h=checktime_h,
        check_time_m=checktime_m,
        browser_wait_seconds=wait_seconds,
        close_tab_after_send=close_tab,
        tab_close_delay_seconds=close_delay,
    )


def is_blank(value: object) -> bool:
    if value is None:
        return True

    try:
        if pd.isna(value):
            return True
    except (TypeError, ValueError):
        pass

    return isinstance(value, str) and not value.strip()


def as_text(value: object) -> str:
    """Convert an Excel cell to display text without turning 123 into 123.0."""
    if is_blank(value):
        return ""

    if isinstance(value, numbers.Integral):
        return str(int(value))

    if isinstance(value, numbers.Real) and float(value).is_integer():
        return str(int(value))

    return str(value).strip()


def parse_excel_date(
    value: object,
    field: str,
    excel_row: int,
    required: bool = False,
):
    if is_blank(value):
        if required:
            raise DataError(
                f"Accounting row {excel_row}: {field} is required."
            )
        return None

    try:
        # Also support an Excel date serial stored in an unformatted
        # numeric cell. Properly formatted Excel dates are preferable.
        if (
            isinstance(value, numbers.Real)
            and not isinstance(value, bool)
        ):
            stamp = pd.to_datetime(
                value,
                unit="D",
                origin="1899-12-30",
            )
        else:
            stamp = pd.to_datetime(value, errors="raise")

        if pd.isna(stamp):
            raise ValueError("Blank or invalid date")

        return stamp.date()

    except Exception as exc:
        raise DataError(
            f"Accounting row {excel_row}: invalid {field}: {value!r}. "
            "Use an Excel date or an ISO date such as YYYY-MM-DD."
        ) from exc


def try_parse_excel_date(value: object):
    """
    Return a date for a parseable Excel/date value, otherwise return None.

    Unlike parse_excel_date(), this function deliberately does not raise an
    exception for invalid values. It is intended for Stop/return date, where
    an invalid value means that the vial must still be checked.
    """
    if is_blank(value):
        return None

    try:
        if (
            isinstance(value, numbers.Real)
            and not isinstance(value, bool)
        ):
            stamp = pd.to_datetime(
                value,
                unit="D",
                origin="1899-12-30",
            )
        else:
            stamp = pd.to_datetime(value, errors="raise")

        if pd.isna(stamp):
            return None

        return stamp.date()

    except Exception:
        # Invalid Stop/return dates must not prevent the inspection.
        return None



def prepare_frame(
    frame: pd.DataFrame,
    sheet: str,
    required_columns: set[str],
) -> pd.DataFrame:
    result = frame.copy()
    result.columns = [
        str(column).strip()
        for column in result.columns
    ]

    duplicated = result.columns[
        result.columns.duplicated()
    ].tolist()

    if duplicated:
        raise DataError(
            f"{sheet}: duplicate column(s): {duplicated}"
        )

    missing = required_columns.difference(result.columns)
    if missing:
        raise DataError(
            f"{sheet}: missing column(s): {sorted(missing)}"
        )

    return result

def read_workbook(
    path: Path,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    if not path.is_file():
        raise FileNotFoundError(
            f"Excel workbook not found: {path}"
        )

    # Open the underlying file read-only. The outer context manager
    # guarantees that the file handle is closed, including when
    # pd.read_excel() raises an exception.
    with path.open("rb") as binary_stream:
        # Passing several sheet names returns a dictionary:
        # {
        #     "Accounting": accounting_dataframe,
        #     "Validity": validity_dataframe
        # }
        #
        # engine=None enables automatic format detection:
        # - legacy .xls  -> xlrd
        # - modern .xlsx -> openpyxl
        #
        # Detection is based on the file contents, so this also works
        # when an xlsx workbook has incorrectly been named input.xls.
        sheets = pd.read_excel(
            binary_stream,
            sheet_name=[
                "Accounting",
                "Validity",
            ],
            engine=None,
        )

    # The file is closed at this point. Only in-memory DataFrames
    # are returned, so Excel remains available for editing during
    # subsequent analysis and WhatsApp automation.
    accounting = sheets["Accounting"]
    validity = sheets["Validity"]

    return accounting, validity






def parse_validity_days(value: object, excel_row: int) -> int:
    if is_blank(value):
        raise DataError(
            f"Validity row {excel_row}: "
            "Days valid after opened is required."
        )

    try:
        number = float(value)
    except (TypeError, ValueError) as exc:
        raise DataError(
            f"Validity row {excel_row}: "
            f"invalid validity period {value!r}."
        ) from exc

    if (
        not math.isfinite(number)
        or number < 0
        or not number.is_integer()
    ):
        raise DataError(
            f"Validity row {excel_row}: validity must be a "
            "non-negative whole number of days."
        )

    return int(number)


def relative_time(limit, today) -> str:
    difference = (limit - today).days

    if difference < 0:
        return f"OVERDUE by {-difference} day(s)"
    if difference == 0:
        return "TODAY"
    return f"in {difference} day(s)"


def find_alerts(
    accounting: pd.DataFrame,
    validity: pd.DataFrame,
    today,
) -> list[str]:
    accounting = prepare_frame(
        accounting,
        "Accounting",
        {
            "Vial ID",
            "Drug",
            "Expiry date",
            "Open date",
            "Stop/return date",
        },
    )

    validity = prepare_frame(
        validity,
        "Validity",
        {
            "Drug",
            "Days valid after opened",
        },
    )

    # Case-insensitive drug matching, with surrounding whitespace ignored.
    validity_by_drug: dict[str, int] = {}

    for index, row in validity.iterrows():
        excel_row = int(index) + 2

        if (
            is_blank(row["Drug"])
            and is_blank(row["Days valid after opened"])
        ):
            continue

        drug = as_text(row["Drug"])

        if not drug:
            raise DataError(
                f"Validity row {excel_row}: Drug is required."
            )

        key = drug.casefold()

        if key in validity_by_drug:
            raise DataError(
                f"Validity row {excel_row}: "
                f"duplicate Drug {drug!r}."
            )

        validity_by_drug[key] = parse_validity_days(
            row["Days valid after opened"],
            excel_row,
        )

    alerts: list[tuple[object, str]] = []
    horizon = today + timedelta(days=WARNING_DAYS)

    for index, row in accounting.iterrows():
        excel_row = int(index) + 2

        # Ignore a completely empty row.
        if all(
            is_blank(row[column])
            for column in (
                "Vial ID",
                "Drug",
                "Expiry date",
                "Open date",
                "Stop/return date",
            )
        ):
            continue

        # ---------------------------------------------------------
        # Historical-vial filter
        # ---------------------------------------------------------
        stop_value = row["Stop/return date"]
        stop_date = try_parse_excel_date(stop_value)

        # A valid disposal/return date of today or earlier means that
        # this row is historical. Skip it before validating or checking
        # any of its other fields.
        if stop_date is not None and stop_date <= today:
            continue

        # Empty, invalid and future Stop/return dates all leave the vial
        # eligible for alarms. Invalid non-empty values are logged as a
        # data-quality warning, but do not raise an exception.
        if not is_blank(stop_value) and stop_date is None:
            logger.warning(
                "Accounting row %d: invalid Stop/return date %r; "
                "treating the vial as active.",
                excel_row,
                stop_value,
            )

        vial_id = as_text(row["Vial ID"])
        drug = as_text(row["Drug"])

        if not vial_id:
            raise DataError(
                f"Accounting row {excel_row}: Vial ID is required."
            )

        if not drug:
            raise DataError(
                f"Accounting row {excel_row}: Drug is required."
            )

        # Expiry applies to both open and closed vials.
        expiry = parse_excel_date(
            row["Expiry date"],
            "Expiry date",
            excel_row,
            required=True,
        )

        if expiry <= horizon:
            alerts.append((
                expiry,
                f"{vial_id} | {drug} | "
                f"expiry {expiry.isoformat()} "
                f"({relative_time(expiry, today)})",
            ))

        # A blank Open date means that the vial is closed.
        open_date = parse_excel_date(
            row["Open date"],
            "Open date",
            excel_row,
            required=False,
        )

        if open_date is not None:
            key = drug.casefold()

            if key not in validity_by_drug:
                raise DataError(
                    f"Accounting row {excel_row}: open vial "
                    f"{vial_id!r} uses {drug!r}, which has no "
                    "entry on the Validity sheet."
                )

            open_limit = open_date + timedelta(
                days=validity_by_drug[key]
            )

            if open_limit <= horizon:
                alerts.append((
                    open_limit,
                    f"{vial_id} | {drug} | "
                    f"open-vial limit {open_limit.isoformat()} "
                    f"({relative_time(open_limit, today)})",
                ))

    alerts.sort(key=lambda item: (item[0], item[1]))
    return [line for _, line in alerts]



def send_whatsapp(config: Config, message: str) -> None:
    # Lazy import ensures that startup, network and browser-related import
    # errors also reach the GUI retry dialog.
    import pywhatkit

    pywhatkit.sendwhatmsg_to_group_instantly(
        config.whatsapp_group_id,
        message,
        wait_time=config.browser_wait_seconds,
        tab_close=config.close_tab_after_send,
        close_time=config.tab_close_delay_seconds,
    )


def perform_check(config: Config, on_alerts_found=None,) -> tuple[int, bool]:

    today = datetime.now().date()

    accounting, validity = read_workbook(config.excel_path)

    # Excel is closed now. All further work uses in-memory DataFrames.
    alert_lines = find_alerts(
        accounting,
        validity,
        today,
    )

    if not alert_lines:
        logger.info("Check completed: no alerts.")
        return 0, False
        
    # Restore the application window as soon as alerts are detected.
    # No callback is made for a no-alert check, so an application hidden
    # in the tray remains hidden.
    if on_alerts_found is not None:
        on_alerts_found()


    # One consolidated message avoids opening a browser tab for every vial.
    message = "\n".join([
        "*Laboratory Drug Watchdog message*",
        f"VIAL ALARM {today.isoformat()}: {len(alert_lines)} alert line(s)",
        *alert_lines,
        "Check ´"+config.excel_path.name+"´ and follow the drug return procedure.",
    ])

    send_whatsapp(config, message)

    logger.info(
        "Check completed: %d alert line(s); "
        "WhatsApp automation returned.",
        len(alert_lines),
    )

    return len(alert_lines), True


class WatchDog:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.config: Config | None = None
        self.busy = False
        self.shutting_down = False
        self.last_daily_date = None
        # Communication between the pystray thread and Tkinter's main thread.
        self.tray_commands = queue.Queue()
        self.tray_icon = None
        self.tray_thread = None


        self.status_var = tk.StringVar(
            value="Starting..."
        )
        self.last_check_var = tk.StringVar(
            value="Last check: none"
        )
        self.next_check_var = tk.StringVar(
            value="Next daily check: calculating"
        )

        root.title(APP_NAME)
        root.geometry("680x245")
        root.minsize(680, 245)
        # Closing the window hides it; Quit remains available through the
        # Quit button and the tray menu.
        root.protocol("WM_DELETE_WINDOW", self.hide_to_tray)
        
        icon_img = tk.PhotoImage(file="watchcorgi.png")
        root.iconphoto(False, icon_img)


        frame = ttk.Frame(root, padding=14)
        frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            frame,
            text=APP_NAME,
            font=("Segoe UI", 14, "bold"),
        ).pack(anchor=tk.W)

        ttk.Label(
            frame,
            text=(
                "Checks at startup and daily at 09:00 local time. "
                "Excel is read-only and closed before WhatsApp sending."
            ),
            wraplength=540,
        ).pack(anchor=tk.W, pady=(5, 12))

        ttk.Label(
            frame,
            textvariable=self.status_var,
            wraplength=540,
        ).pack(anchor=tk.W, pady=3)

        ttk.Label(
            frame,
            textvariable=self.last_check_var,
        ).pack(anchor=tk.W, pady=3)

        ttk.Label(
            frame,
            textvariable=self.next_check_var,
        ).pack(anchor=tk.W, pady=3)

        buttons = ttk.Frame(frame)
        buttons.pack(anchor=tk.E, pady=(12, 0))
        
        self.tray_button = ttk.Button(
            buttons,
            text="Reload config",
            command=self.reload_config,
        )
        self.tray_button.pack(
            side=tk.LEFT,
            padx=(0, 8),
        )
        
        self.tray_button = ttk.Button(
            buttons,
            text="Minimize to tray",
            command=self.hide_to_tray,
        )
        self.tray_button.pack(
            side=tk.LEFT,
            padx=(0, 8),
        )

        self.check_button = ttk.Button(
            buttons,
            text="Check now",
            command=self.manual_check,
        )
        self.check_button.pack(
            side=tk.LEFT,
            padx=(0, 8),
        )

        ttk.Button(
            buttons,
            text="Quit",
            command=self.quit,
        ).pack(side=tk.LEFT)

        root.after(100, self.initialize)
        
        self.setup_tray()

        # Poll commands coming from the tray-icon thread. Tkinter widgets
        # themselves are only accessed from Tkinter's main thread.
        self.root.after(200, self.process_tray_commands)
    
    
    @staticmethod
    def create_tray_image():
        """Load the tray icon from an external PNG file."""
        icon_path = APP_DIR / "watchcorgi.png"

        if not icon_path.is_file():
            raise FileNotFoundError(
                f"Tray icon image not found: {icon_path}"
            )

        # The context manager closes the BMP file before returning.
        with Image.open(icon_path) as image:
            return image.convert("RGBA").resize(
                (64, 64),
                Image.Resampling.LANCZOS,
            )


    def setup_tray(self) -> None:
        menu = pystray.Menu(
            pystray.MenuItem(
                "Open Vial Monitor",
                self.tray_open,
                default=True,
            ),
            pystray.MenuItem(
                "Check now",
                self.tray_check_now,
            ),
            pystray.MenuItem(
                "Quit",
                self.tray_quit,
            ),
        )

        self.tray_icon = pystray.Icon(
            name="vial_monitor",
            icon=self.create_tray_image(),
            title=f"{APP_NAME} - running",
            menu=menu,
        )

        # Icon.run() is blocking. Running it in another thread is safe
        # for the Windows-only pystray backend.
        self.tray_thread = threading.Thread(
            target=self.run_tray_icon,
            name="VialMonitorTray",
            daemon=True,
        )
        self.tray_thread.start()

    def run_tray_icon(self) -> None:
        try:
            self.tray_icon.run()
        except Exception:
            logger.exception("System tray icon failed")

            # If the tray fails, attempt to restore the main window so
            # that the application does not become inaccessible.
            self.tray_commands.put("open")

    def tray_open(self, icon=None, item=None) -> None:
        # Do not manipulate Tkinter directly from the pystray thread.
        self.tray_commands.put("open")

    def tray_check_now(self, icon=None, item=None) -> None:
        self.tray_commands.put("check")

    def tray_quit(self, icon=None, item=None) -> None:
        self.tray_commands.put("quit")

    def process_tray_commands(self) -> None:
        if self.shutting_down:
            return

        try:
            while True:
                command = self.tray_commands.get_nowait()

                if command == "open":
                    self.show_window()

                elif command == "check":
                    self.show_window()
                    self.manual_check()

                elif command == "quit":
                    self.quit()
                    return

        except queue.Empty:
            pass

        if not self.shutting_down:
            self.root.after(
                200,
                self.process_tray_commands,
            )

    def hide_to_tray(self) -> None:
        """Hide the window without stopping scheduling or Excel checks."""
        if self.shutting_down:
            return

        try:
            self.root.attributes("-topmost", False)
        except tk.TclError:
            pass

        self.root.withdraw()

    def show_window(self) -> None:
        """Restore the window and leave it open until explicitly hidden."""
        if self.shutting_down:
            return

        self.root.deiconify()
        self.root.state("normal")
        self.root.lift()

        # Briefly use topmost to make an alert visible even when another
        # application currently has focus. The window itself remains open
        # after topmost is removed.
        self.root.attributes("-topmost", True)
        self.root.focus_force()

        self.root.after(
            800,
            self.clear_window_topmost,
        )

    def clear_window_topmost(self) -> None:
        if self.shutting_down:
            return

        try:
            self.root.attributes("-topmost", False)
        except tk.TclError:
            pass



    def initialize(self) -> None:
        # Configuration errors receive the same OK/retry and Quit treatment.
        while self.config is None and not self.shutting_down:
            try:
                self.config = load_config()
            except Exception as exc:
                logger.exception("Configuration loading failed")

                if not self.show_error(
                    "Loading configuration",
                    exc,
                ):
                    self.quit()
                    return

        # Immediate startup check.
        if not self.run_check_with_retry():
            return
            
        global CHECK_TIME
        CHECK_TIME = time(self.config.check_time_h, self.config.check_time_m)

        # A startup check completed at/after 09:00 serves as that day's
        # daily check. Otherwise, another check occurs at 09:00.
        now = datetime.now()
        self.last_daily_date = (
            now.date()
            if now.time() >= CHECK_TIME
            else None
        )

        self.update_next_check_text()
        self.root.after(
            SCHEDULER_POLL_MS,
            self.scheduler_tick,
        )

    def manual_check(self) -> None:
        if self.busy or self.config is None:
            return

        if self.run_check_with_retry():
            now = datetime.now()

            # Avoid an immediate duplicate scheduled check if a manual
            # check was performed just after 09:00.
            if now.time() >= CHECK_TIME:
                self.last_daily_date = now.date()

            self.update_next_check_text()
    
    def reload_config(self) -> None:
        """Reload all configuration data without restarting the application."""
        if self.busy:
            self.status_var.set(
                "A check is currently running. "
                "Please reload the configuration after it finishes."
            )
            return
        # This loads config.json again and, on success, replaces self.config
        # with a completely new Config object. If loading fails, the existing
        # OK/Quit error handling is used and the old configuration is retained.
        if not self.reload_config_with_retry():
            return
        self.status_var.set(
            "Configuration reloaded successfully. "
            f"Future checks will use: {self.config.excel_path}"
        )
        
        global CHECK_TIME
        CHECK_TIME = time(self.config.check_time_h, self.config.check_time_m)
        
        self.update_next_check_text()
        logger.info(
            "Configuration manually reloaded; Excel path: %s",
            self.config.excel_path,
        )

    def scheduler_tick(self) -> None:
        if self.shutting_down:
            return

        now = datetime.now()

        if (
            now.time() >= CHECK_TIME
            and self.last_daily_date != now.date()
        ):
            # Set this first so a retry dialog cannot cause overlapping
            # scheduled checks.
            self.last_daily_date = now.date()

            if not self.run_check_with_retry():
                return

            # If a retry dialog remained open for a very long time, do not
            # immediately run another check after its eventual success.
            after_retry = datetime.now()
            if after_retry.time() >= CHECK_TIME:
                self.last_daily_date = after_retry.date()

        self.update_next_check_text()

        self.root.after(
            SCHEDULER_POLL_MS,
            self.scheduler_tick,
        )

    def update_next_check_text(self) -> None:
        now = datetime.now()
        today_target = datetime.combine(
            now.date(),
            CHECK_TIME,
        )

        if now < today_target:
            target = today_target
        elif self.last_daily_date != now.date():
            self.next_check_var.set(
                "Next daily check: due now"
            )
            return
        else:
            target = today_target + timedelta(days=1)

        self.next_check_var.set(
            "Next daily check: "
            + target.strftime("%Y-%m-%d %H:%M")
        )

    def reload_config_with_retry(self) -> bool:
        """
        Reload config.json and replace self.config.

        If reloading fails, display the usual OK/Quit dialog:
        OK   - try loading config.json again.
        Quit - terminate the application.
        """
        while not self.shutting_down:
            try:
                self.config = load_config()
                logger.info("Configuration reloaded successfully.")
                return True

            except Exception as exc:
                logger.exception("Configuration reloading failed")

                self.status_var.set(
                    "Configuration reload failed: "
                    "waiting for OK (retry) or Quit."
                )

                if not self.show_error(
                    "Reloading configuration",
                    exc,
                ):
                    self.quit()
                    return False

        return False



    def run_check_with_retry(self) -> bool:
        if (
            self.busy
            or self.config is None
            or self.shutting_down
        ):
            return False

        self.busy = True
        self.check_button.configure(state=tk.DISABLED)

        try:
            while not self.shutting_down:
                try:
                    self.status_var.set(
                        "Checking the input Excel file..."
                    )                    
                    self.root.update_idletasks()

                    # self.config is replaced after a successful
                    # configuration reload, so this always uses the
                    # most recently loaded configuration.
                    alert_count, sent = perform_check(
                        self.config,
                        on_alerts_found=self.show_window,
                    )

                    checked_at = datetime.now().strftime(
                        "%Y-%m-%d %H:%M:%S"
                    )
                    self.last_check_var.set(
                        f"Last check: {checked_at}"
                    )

                    if sent:
                        self.status_var.set(
                            f"{alert_count} alert line(s); WhatsApp "
                            "automation returned. "
                            "Delivery is not confirmed."
                        )
                    else:
                        self.status_var.set(
                            "Check successful: no alerts; "
                            "no WhatsApp message sent."
                        )

                    return True

                except FileNotFoundError as exc:
                    logger.exception(
                        "A required file was not found"
                    )

                    self.status_var.set(
                        "File not found: waiting for OK or Quit. "
                        "OK will reload config.json before retrying."
                    )

                    # Quit: terminate without retrying.
                    if not self.show_error(
                        "Excel workbook/required file not found",
                        exc,
                    ):
                        self.quit()
                        return False

                    # The user pressed OK.
                    #
                    # Reload the configuration before performing another
                    # check. If config.json is missing or invalid, the
                    # helper displays its own OK/Quit error dialog.
                    if not self.reload_config_with_retry():
                        return False

                    self.status_var.set(
                        "Configuration reloaded; "
                        "retrying with the new Excel path..."
                    )

                    # Return to the start of the loop. perform_check()
                    # will now receive the updated self.config.
                    continue

                except Exception as exc:
                    # Other exceptions retain the original behaviour:
                    # OK retries with the currently loaded configuration.
                    logger.exception("Vial check failed")

                    self.status_var.set(
                        "Error: waiting for OK (retry) or Quit."
                    )

                    if not self.show_error(
                        "Reading Excel/sending WhatsApp",
                        exc,
                    ):
                        self.quit()
                        return False

                    # OK was pressed: retry the complete check.
                    continue

            return False

        finally:
            self.busy = False

            if not self.shutting_down:
                self.check_button.configure(
                    state=tk.NORMAL
                )


    def show_error(
        self,
        action: str,
        exc: Exception,
    ) -> bool:
        self.show_window()
        dialog = tk.Toplevel(self.root)
        dialog.title(f"{APP_NAME} - Error")
        dialog.geometry("650x285")
        dialog.minsize(650, 285)
        dialog.transient(self.root)
        dialog.attributes("-topmost", True)

        result = {"retry": False}

        body = ttk.Frame(dialog, padding=16)
        body.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            body,
            text=f"{action} failed:",
            font=("Segoe UI", 11, "bold"),
        ).pack(anchor=tk.W)

        ttk.Label(
            body,
            text=f"{type(exc).__name__}: {exc}",
            wraplength=610,
        ).pack(anchor=tk.W, pady=(10, 12))

        ttk.Label(
            body,
            text=(
                "OK retries the complete check now. Quit terminates "
                "the application. Technical details are logged to "
                f"{LOG_PATH}."
            ),
            wraplength=610,
        ).pack(anchor=tk.W)

        def choose_retry() -> None:
            result["retry"] = True
            dialog.destroy()

        def choose_quit() -> None:
            result["retry"] = False
            dialog.destroy()

        buttons = ttk.Frame(body)
        buttons.pack(
            side=tk.BOTTOM,
            anchor=tk.E,
            pady=(18, 0),
        )

        ok_button = ttk.Button(
            buttons,
            text="OK",
            command=choose_retry,
        )
        ok_button.pack(
            side=tk.LEFT,
            padx=(0, 8),
        )

        ttk.Button(
            buttons,
            text="Quit",
            command=choose_quit,
        ).pack(side=tk.LEFT)

        dialog.protocol(
            "WM_DELETE_WINDOW",
            choose_quit,
        )
        dialog.bind(
            "<Escape>",
            lambda _event: choose_quit(),
        )

        dialog.grab_set()
        ok_button.focus_set()
        self.root.wait_window(dialog)

        return result["retry"]

    def quit(self) -> None:
        if self.shutting_down:
            return

        self.shutting_down = True

        if self.tray_icon is not None:
            try:
                self.tray_icon.stop()
            except Exception:
                logger.exception("Failed to stop the tray icon cleanly")

        try:
            self.root.destroy()
        except tk.TclError:
            pass
   

def main() -> None:
    root = tk.Tk()

    try:
        ttk.Style().theme_use("vista")
    except tk.TclError:
        pass

    WatchDog(root)
    root.mainloop()


if __name__ == "__main__":
    main()
