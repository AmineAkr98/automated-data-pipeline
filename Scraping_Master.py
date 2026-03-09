import subprocess
import os
import time
import json
import sys
from datetime import datetime, timedelta


BASE_DIR = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA"
EXTRACTION_DIR = os.path.join(BASE_DIR, "Extraction")


STATE_FILE = os.path.join(BASE_DIR, "last_run.json")

def load_state():
    if os.path.exists(STATE_FILE):
        with open(STATE_FILE, "r") as f:
            try:
                return json.load(f)
            except json.JSONDecodeError:
                print(" last_run.json corrompu. Réinitialisation.", flush=True)
                return {}
    return {}

def save_state(state):
    with open(STATE_FILE, "w") as f:
        json.dump(state, f, indent=2)

def run_script(script_path, key):
    """Exécute un script Python et capture la sortie"""
    try:
        print(f"\n>>> Lancement {key}: {script_path}", flush=True)
        result = subprocess.run(
            [sys.executable, script_path],
            capture_output=True,
            text=True,
            timeout=3600  
        )
        print(f" [{key}] exécuté (code {result.returncode})", flush=True)

        print(f"--- stdout {key} ---", flush=True)
        if result.stdout and result.stdout.strip():
            print(result.stdout, flush=True)
        else:
            print("(aucune sortie standard)", flush=True)

        print(f"--- stderr {key} ---", flush=True)
        if result.stderr and result.stderr.strip():
            print(result.stderr, flush=True)
        else:
            print("(aucune erreur)", flush=True)

        return result.returncode
    except subprocess.TimeoutExpired:
        print(f" Timeout pour {key}", flush=True)
        return -1
    except Exception as e:
        print(f" Erreur d’exécution {key}: {e}", flush=True)
        return -1


TASKS = {
    "BMC": {
        "path": os.path.join(BASE_DIR, "BMC.py"),
        "freq": "daily",
        "interval": 21600,  
    },
    "ChangesBct": {
        "path": os.path.join(BASE_DIR, "ChangesBct.py"),
        "freq": "daily",
        "interval": 21600,  
    },
    "AvoirBct": {
        "path": os.path.join(BASE_DIR, "AvoirBct.py"),
        "freq": "daily",
        "interval": 21600,  
    },
    "VGR": {
        "path": os.path.join(BASE_DIR, "VGR.py"),
        "freq": "daily",
        "interval": 21600,  
    },  
    "INS-PIB": {
        "path": os.path.join(BASE_DIR, "INS-PIB.py"),
        "freq": "quarterly",
        "month_days": [(2,12), (5,12), (9,16), (12,11)],
        "interval": 21600,
    },
     "Chomage": {
        "path": os.path.join(BASE_DIR, "Chomage.py"),
        "freq": "quarterly",
        "month_days": [(2,12), (5,12), (9,16), (12,11)],
        "interval": 21600,  
    },
    "MF": {
        "path": os.path.join(BASE_DIR, "MF.py"),
        "freq": "monthly",
        "day": 16,
        "interval": 21600,
    },
    "Monnaie": {
        "path": os.path.join(BASE_DIR, "Monnaie.py"),
        "freq": "monthly",
        "day": 16,
        "interval": 21600,
    },
    "Taux_Interet": {
        "path": os.path.join(BASE_DIR, "Taux_Interet.py"),
        "freq": "monthly",
        "day": 18,
        "interval": 21600,
    },
    "INS-Balance": {
        "path": os.path.join(BASE_DIR, "INS-Balance.py"),
        "freq": "monthly",
        "day": 19,
        "interval": 21600,
    },
    "INS-Inflation": {
        "path": os.path.join(BASE_DIR, "INS-Inflation.py"),
        "freq": "monthly",
        "day": 18,
        "interval": 21600,
    },
    "Deficit": {
        "path": os.path.join(BASE_DIR, "Deficit.py"),
        "freq": "monthly",
        "day": 18,
        "interval": 21600,
    },
    "Detail_Deficit": {
        "path": os.path.join(BASE_DIR, "Detail_Deficit.py"),
        "freq": "monthly",
        "day": 18,
        "interval": 21600,
    },
    "Extraction_avoirs": {
        "path": os.path.join(EXTRACTION_DIR, "Extraction_avoirs.py"),
        "freq": "monthly",
        "day": 11,
        "interval": 21600,
    },
    "Extraction_changes": {
        "path": os.path.join(EXTRACTION_DIR, "Extraction_changes.py"),
        "freq": "monthly",
        "day": 16,
        "interval": 21600,
    },
}

def in_period(task):
    """Vérifie si on est dans la période d’exécution"""
    now = datetime.now()

    if task["freq"] == "daily":
        return True

    if task["freq"] == "monthly":
        
        day = task.get("day", 1)
        return now.day == day

    if task["freq"] == "quarterly":
        
        month_day_list = task.get("month_days", [])
        return (now.month, now.day) in month_day_list

    return False

def current_quarter_label(dt: datetime) -> str:
    q = (dt.month - 1) // 3 + 1
    return f"{dt.year}-Q{q}"

def main():
    state = load_state()

    while True:
        now = datetime.now()

        for key, task in TASKS.items():
            task_state = state.get(key, {})

            last_success = task_state.get("last_success")  
            next_try = task_state.get("next_try")

            
            if not in_period(task):
                continue

            
            if next_try:
                try:
                    try_time = datetime.fromisoformat(next_try)
                    if now < try_time:
                        
                        continue
                except Exception:
                    
                    print(f" next_try corrompu pour {key}, on réessaie.", flush=True)

            
            freq = task.get("freq")

            
            if freq == "daily":
                if last_success == now.strftime("%Y-%m-%d"):
                    
                    continue

            
            elif freq == "monthly":
                if last_success == now.strftime("%Y-%m"):
                    
                    continue

            
            elif freq == "quarterly":
                if last_success == current_quarter_label(now):
                    
                    continue

            
            result = run_script(task["path"], key)

            if result == 0:
                
                if freq == "daily":
                    new_success = now.strftime("%Y-%m-%d")
                elif freq == "monthly":
                    new_success = now.strftime("%Y-%m")
                elif freq == "quarterly":
                    new_success = current_quarter_label(now)
                else:
                    
                    new_success = now.strftime("%Y-%m-%d")

                state[key] = {
                    "last_success": new_success,
                    "next_try": None
                }
                save_state(state)
                print(f" {key} exécuté avec succès. last_success={new_success}", flush=True)

            else:
                
                next_time = now + timedelta(seconds=task.get("interval", 21600))
                state[key] = {
                    "last_success": last_success,
                    "next_try": next_time.isoformat()
                }
                save_state(state)
                print(f" ❌ {key} a échoué (code {result}), sera réessayé à {next_time}", flush=True)

            time.sleep(2)  

        
        time.sleep(60)

if __name__ == "__main__":
    main()
