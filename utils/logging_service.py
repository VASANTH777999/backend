import json
import os
from pathlib import Path

LOG_FILE = Path("corrections_data.json")

def reset_log():
    """Initializes or clears the corrections log file."""
    try:
        with open(LOG_FILE, "w", encoding="utf-8") as f:
            json.dump([], f)
    except Exception as e:
        print(f"Error resetting log: {e}")

def log_batch_corrections(entries):
    """Appends a batch of correction entries to the log file."""
    if not entries:
        return

    try:
        # Load existing entries
        if LOG_FILE.exists():
            with open(LOG_FILE, "r", encoding="utf-8") as f:
                try:
                    all_entries = json.load(f)
                except json.JSONDecodeError:
                    all_entries = []
        else:
            all_entries = []

        all_entries.extend(entries)

        with open(LOG_FILE, "w", encoding="utf-8") as f:
            json.dump(all_entries, f, indent=2)

    except Exception as e:
        print(f"Error logging corrections: {e}")
