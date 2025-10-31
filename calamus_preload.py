# calamus_preload.py
import os
import sys
import time
import json
import subprocess
import psutil
from pathlib import Path
import signal

# === Chemins (relatifs au dossier du script) ===
script_dir = Path(__file__).parent.resolve()
command_file = script_dir / "command.json"
log_file = script_dir / "logs" / f"preload_{int(time.time())}.log"
main_script = script_dir / "calamus_py_mail.py"

# Créer le dossier logs s'il n'existe pas
log_file.parent.mkdir(exist_ok=True)


def log(msg):
    timestamp = time.strftime("%Y-%m-%d %H:%M:%S")
    entry = f"[{timestamp}] {msg}\n"
    print(entry.strip())
    with open(log_file, "a", encoding="utf-8") as f:
        f.write(entry)


def kill_existing_daemon():
    """Tue tout processus calamus_preload.py ou calamus_py_mail.py existant"""
    current_pid = os.getpid()
    for proc in psutil.process_iter(['pid', 'name', 'cmdline']):
        try:
            cmd = ' '.join(proc.info['cmdline'] or [])
            if 'calamus_preload.py' in cmd or 'calamus_py_mail.py' in cmd:
                pid = proc.info['pid']
                if pid != current_pid:
                    proc.terminate()
                    proc.wait(timeout=3)
                    log(f"Processus existant terminé : PID {pid}")
        except (psutil.NoSuchProcess, psutil.AccessDenied, psutil.TimeoutExpired):
            pass


def open_mail_window():
    """Lance calamus_py_mail.py en mode preload open"""
    log("Ouverture de la fenêtre de mail...")
    try:
        subprocess.Popen([
            sys.executable, str(main_script), "--preload", "open"
        ], creationflags=subprocess.CREATE_NO_WINDOW if os.name == 'nt' else 0)
    except Exception as e:
        log(f"Erreur lancement fenêtre : {e}")


def wait_for_command():
    """Boucle principale : écoute command.json"""
    log("Daemon préchargé démarré. En attente de commandes...")
    while True:
        if command_file.exists():
            try:
                with open(command_file, "r", encoding="utf-8") as f:
                    cmd = json.load(f)
                command_file.unlink()  # Supprime le fichier

                action = cmd.get("action", "").lower()
                log(f"Commande reçue : {action}")

                if action == "open":
                    open_mail_window()
                elif action == "exit":
                    log("Arrêt du daemon demandé par VBA.")
                    return
                else:
                    log(f"Action inconnue : {action}")

            except Exception as e:
                log(f"Erreur lecture commande : {e}")

        time.sleep(0.3)  # Réactivité sans surcharger le CPU


def main():
    # Nettoyage au démarrage
    kill_existing_daemon()

    # Gestion propre de l'arrêt (Ctrl+C ou fermeture VBA)
    def signal_handler(sig, frame):
        log("Arrêt forcé du daemon.")
        sys.exit(0)

    signal.signal(signal.SIGINT, signal_handler)
    if os.name == 'nt':
        signal.signal(signal.SIGTERM, signal_handler)

    # Boucle principale
    try:
        wait_for_command()
    except KeyboardInterrupt:
        log("Arrêt par interruption clavier.")
    except Exception as e:
        log(f"ERREUR FATALE : {e}")
    finally:
        log("Daemon arrêté.")


if __name__ == "__main__":
    main()