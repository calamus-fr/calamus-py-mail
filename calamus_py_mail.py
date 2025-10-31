import tkinter as tk
from tkinter import messagebox, filedialog
import webview
import configparser
import sys
import os
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
import imaplib
import smtplib
import re
import datetime
import time
import msal
import json
import base64
import logging
import urllib.parse
import sys
import argparse

# Safe print corrigé
def safe_print(*args):
    try:
        output = []
        logged = ""
        for arg in args:
            if isinstance(arg, str):
                logged = arg.encode('utf-8', errors='replace').decode('utf-8', errors='replace')
            else:
                logged = str(arg)
            output.append(logged)
            logging.info(logged)
        print(*output)
    except Exception as e:
        print(f"[ERREUR SAFE_PRINT] {str(e)}")

class Api:
    def __init__(self, client_mail):
        self.client_mail = client_mail

    def set_html(self, html):
        """Met à jour le contenu HTML du mail"""
        self.client_mail.html_content = html
        safe_print(f"HTML mis à jour : {len(html)} caractères")

    def send_mail(self):
        """Récupère les données du formulaire et envoie le mail"""
        js_code = """
        JSON.stringify(getFormData());
        """
        import json
        form_data_json = self.client_mail.webview_window.evaluate_js(js_code)
        form_data = json.loads(form_data_json)

        # Switch compte expédition
        self.client_mail.load_account(form_data['account'])

        # Switch compte stockage Sent
        self.client_mail.load_storage_account(form_data['storage_account'])

        # Mettre à jour les champs du mail
        self.client_mail.subject_entry = form_data['subject']
        self.client_mail.to_entry = form_data['to']
        self.client_mail.cc_entry = form_data['cc']
        self.client_mail.html_content = form_data['html']

        # Mettre à jour le message
        self.client_mail.update_msg()

        # Envoyer le mail
        self.client_mail.envoyer_et_fermer()

class ClientMail:
    def __init__(self, eml_path):
        self.sent_folder = None
        self.eml_path = eml_path
        self.config = configparser.ConfigParser()
        # Chemin absolu INI dans dossier exe
        exe_dir = os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) else os.path.dirname(__file__)
        self.config_file = os.path.join(exe_dir, "config.ini")
        safe_print(f"Chemin INI : {self.config_file}")

        # Charge custom.ini
        self.custom_config_file = os.path.join(exe_dir, "custom.ini")
        self.custom_config = configparser.ConfigParser()
        if os.path.exists(self.custom_config_file):
            self.custom_config.read(self.custom_config_file, encoding='utf-8')
            safe_print(f"Custom INI chargé : {self.custom_config_file}")
        else:
            safe_print("custom.ini non trouvé - utilisation des valeurs par défaut")

        # --- MODE PRELOAD ---
        parser = argparse.ArgumentParser()
        parser.add_argument("--preload", choices=["open", "send"], help="Mode préchargé")
        args, _ = parser.parse_known_args()

        self.preload_mode = self.custom_config.getboolean('PRELOAD', 'preload_mode', fallback=False)
        self.is_preload_open = (args.preload == "open")
        self.is_preload_send = (args.preload == "send")

        if self.preload_mode and not (self.is_preload_open or self.is_preload_send):
            # Mode daemon silencieux : on ne fait rien, on attend
            import time
            while True:
                time.sleep(1)
            return

        log_dir = os.path.join(exe_dir, "logs")
        if not os.path.exists(log_dir):
            os.makedirs(log_dir)
        log_file = os.path.join(log_dir, f"calamus_log_{datetime.datetime.now().strftime('%Y-%m-%d_%H-%M-%S')}.txt")
        logging.basicConfig(filename=log_file, level=logging.DEBUG, format='%(asctime)s - %(levelname)s - %(message)s')

        self.current_account = "ACCOUNT1"
        self.current_storage_account = "ACCOUNT1"
        self.load_or_ask_creds()
        
        self.msg = self.parse_eml(eml_path) if eml_path else self.create_empty_msg()
        self.html_content = self.get_body_html()
        self.subject_entry = self.msg['Subject'] or ""
        self.to_entry = self.msg['To'] or ""
        self.cc_entry = self.msg['Cc'] or ""

        # Dossier pour sauver .eml envoyés
        self.sent_eml_dir = os.path.join(exe_dir, "sent_eml")
        if not os.path.exists(self.sent_eml_dir):
            os.makedirs(self.sent_eml_dir)

        # Initialiser la WebView
        # Seulement si on doit ouvrir l'interface
        if not self.preload_mode or self.is_preload_open:
            window_title = self.custom_config.get('UI', 'window_title', fallback="Calamus Mail")
            self.webview_window = webview.create_window(
                window_title,
                html=self.get_html_template(),
                js_api=Api(self),
                width=900,
                height=700,
            )
            webview.start()
        else:
            # Mode envoi rapide sans UI
            self.update_msg()
            self.envoyer_sans_ui()  # à implémenter

    def get_html_template(self):
        """Génère le template HTML avec CKEditor"""
        email_account1 = self.config.get('ACCOUNT1', 'email', fallback='Compte 1')
        email_account2 = self.config.get('ACCOUNT2', 'email', fallback='Compte 2')
        return f"""
        <!DOCTYPE html>
        <html>
        <head>
            <meta charset="UTF-8">
            <title>Calamus Mail</title>
            <script src="https://cdn.ckeditor.com/ckeditor5/40.0.0/classic/ckeditor.js"></script>
            <style>
                body {{ font-family: Arial, sans-serif; margin: 20px; }}
                .form-group {{ margin-bottom: 10px; }}
                label {{ display: block; font-weight: bold; }}
                input[type="text"] {{ width: 100%; padding: 5px; }}
                button {{ padding: 8px 15px; margin-top: 10px; }}
                #editor {{ min-height: 300px; }}
            </style>
        </head>
        <body>
            <div class="form-group">
                <label for="subject">Sujet :</label>
                <input type="text" id="subject" value="{self.subject_entry}">
            </div>
            <div class="form-group">
                <label for="to">À :</label>
                <input type="text" id="to" value="{self.to_entry}">
            </div>
            <div class="form-group">
                <label for="cc">CC :</label>
                <input type="text" id="cc" value="{self.cc_entry}">
            </div>
            <div class="form-group">
                <table><tr><td width="20%">
                <label>Expédition :</label>
                </td><td width="40%">
                    <input type="radio" id="account1" name="account" value="ACCOUNT1" checked>
                    <label for="account1">{email_account1}</label>
                </td><td width="40%">
                    <input type="radio" id="account2" name="account" value="ACCOUNT2">
                    <label for="account2">{email_account2}</label>
                </td></tr></table>
            </div>
            <div class="form-group">
                <table><tr><td width="20%">
                <label>Stockage :</label>
                </td><td width="40%">
                    <input type="radio" id="storage_account1" name="storage_account" value="ACCOUNT1" checked>
                    <label for="storage_account1">{email_account1}</label>
                </td><td width="40%">
                    <input type="radio" id="storage_account2" name="storage_account" value="ACCOUNT2">
                    <label for="storage_account2">{email_account2}</label>
                </td></tr></table>
            </div>
            <div class="form-group">
                <label for="editor">Corps du mail :</label>
                <div id="editor">{self.html_content}</div>
            </div>
            <button onclick="window.pywebview.api.send_mail()">Envoyer et Fermer</button>
            <script>
                ClassicEditor
                    .create(document.querySelector('#editor'), {{
                        toolbar: ['undo', 'redo', 'bold', 'italic', 'link', 'imageUpload', 'code'],
                    }})
                    .then(editor => {{
                        editor.setData(`{self.html_content}`);
                        editor.model.document.on('change', () => {{
                            window.pywebview.api.set_html(editor.getData());
                        }});
                    }})
                    .catch(error => {{
                        console.error(error);
                    }});
                function getFormData() {{
                    return {{
                        subject: document.getElementById('subject').value,
                        to: document.getElementById('to').value,
                        cc: document.getElementById('cc').value,
                        html: document.querySelector('#editor').innerHTML,
                        account: document.querySelector('input[name="account"]:checked').value,
                        storage_account: document.querySelector('input[name="storage_account"]:checked').value
                    }};
                }}
            </script>
        </body>
        </html>
        """

    def start(self):
        """Démarre la WebView"""
        webview.start(
            http_server=True,
            private_mode=False,
            debug=False
        )

    def get_body_html(self):
        """Récupère le corps HTML du message avec support des images base64"""
        try:
            html_content = None
            embedded_images = {}

            if self.msg.is_multipart():
                for part in self.msg.walk():
                    content_id = part.get('Content-ID')
                    content_type = part.get_content_type()
                    if content_id and content_type.startswith('image/'):
                        cid = content_id.strip('<>')
                        image_data = part.get_payload(decode=True)
                        if image_data:
                            b64_image = base64.b64encode(image_data).decode('utf-8')
                            embedded_images[cid] = f"data:{content_type};base64,{b64_image}"
                            safe_print(f"[get_body_html] Image trouvée : cid:{cid} ({len(b64_image)} bytes)")

                for part in self.msg.walk():
                    if part.get_content_type() == 'text/html':
                        html_content = part.get_payload(decode=True).decode('utf-8', errors='replace')
                        break
                    if not html_content and part.get_content_type() == 'text/plain':
                        plain_text = part.get_payload(decode=True).decode('utf-8', errors='replace')
                        html_content = f"<pre>{plain_text}</pre>"
            else:
                html_content = self.msg.get_payload(decode=True).decode('utf-8', errors='replace')
                if not html_content.strip().startswith('<'):
                    html_content = f"<pre>{html_content}</pre>"

            if html_content and embedded_images:
                for cid, data_uri in embedded_images.items():
                    html_content = re.sub(
                        rf'src=["\']cid:{re.escape(cid)}["\']',
                        f'src="{data_uri}"',
                        html_content,
                        flags=re.IGNORECASE
                    )
                    safe_print(f"[get_body_html] Image remplacée : cid:{cid}")

            if html_content:
                inline_images = re.findall(r'src=["\']data:image/[^"\']+["\']', html_content, re.IGNORECASE)
                if inline_images:
                    safe_print(f"[get_body_html] {len(inline_images)} images base64 inline trouvées")

            return html_content or "<p>Corps vide</p>"

        except Exception as e:
            safe_print("ERREUR get_body_html:", str(e))
            import traceback
            safe_print(traceback.format_exc())
            return "<p style='color:red;'>Erreur de chargement du corps du mail</p>"

    def parse_eml(self, filepath: str):
        """Lit un fichier .eml et renvoie un objet Message."""
        try:
            with open(filepath, 'rb') as f:
                raw = f.read()

            import chardet
            detected = chardet.detect(raw)
            enc = detected['encoding'] or 'utf-8'
            safe_print(f"[parse_eml] Encodage détecté : {enc}")

            if enc.lower().startswith('utf-16'):
                text_content = raw.decode(enc, errors='replace')
                raw = text_content.encode('utf-8', errors='replace')

            from email.parser import BytesParser
            from email import policy

            msg = BytesParser(policy=policy.default).parsebytes(raw)
            safe_print(f"[parse_eml] Message parsé : Subject={msg.get('Subject', 'N/A')}")

            return msg

        except Exception as e:
            safe_print(f"[parse_eml] ERREUR : {type(e).__name__} - {str(e)}")
            import traceback
            safe_print(traceback.format_exc())
            raise

    def get_oauth_token(self, account):
        """Obtient token OAuth pour compte (ACCOUNT2)"""
        if account != "ACCOUNT2":
            return None  # Seulement pour Outlook
        
        client_id = self.config[account].get('oauth_client_id', '')
        client_secret = self.config[account].get('oauth_client_secret', '')
        authority = self.config[account].get('oauth_authority', 'https://login.microsoftonline.com/consumers')
        scopes = ["https://outlook.office.com/.default"]
        
        if not client_id or not client_secret:
            safe_print(f"[{account}] OAuth non configuré (client_id/secret manquant)")
            return None

        token_cache_file = self.config_file.replace(".ini", f"_{account}_token.json")
        
        app = msal.ConfidentialClientApplication(
            client_id, authority=authority,
            client_credential=client_secret,
            token_cache=msal.SerializableTokenCache()
        )
        
        if os.path.exists(token_cache_file):
            with open(token_cache_file, 'r', encoding='utf-8') as f:
                app.token_cache.deserialize(f.read())
        
        result = app.acquire_token_silent(scopes, account=None)
        if result:
            safe_print(f"[{account}] Token refreshé OK")
            return result['access_token']
        
        result = app.acquire_token_interactive(scopes)
        if "access_token" in result:
            with open(token_cache_file, 'w', encoding='utf-8') as f:
                f.write(app.token_cache.serialize())
            safe_print(f"[{account}] Token obtenu et sauvé")
            return result['access_token']
        
        safe_print(f"[{account}] Erreur OAuth:", result.get("error_description"))
        return None

    def authenticate_outlook_imap(self):
        """Auth IMAP pour Outlook via OAuth"""
        token = self.get_oauth_token(self.current_storage_account)
        if not token:
            raise Exception("Token OAuth échoué")
        
        mail = imaplib.IMAP4_SSL(self.imap_server, int(self.imap_port))
        auth_string = f"user={self.email_user}\1auth=Bearer {token}\1\1"
        mail.authenticate('XOAUTH2', lambda x: base64.b64encode(auth_string.encode('utf-8')).decode('utf-8'))
        return mail

    def load_or_ask_creds(self):
        default_config_file = os.path.join(os.path.dirname(__file__), "default_config.ini")
        if os.path.exists(self.config_file):
            self.config.read(self.config_file, encoding='utf-8')
            if 'ACCOUNT1' in self.config:
                self.load_account("ACCOUNT1")
                self.load_storage_account("ACCOUNT1")
                if 'ACCOUNT2' in self.config:
                    safe_print("Comptes 1 et 2 chargés OK")
                else:
                    safe_print("Compte 1 chargé, compte 2 manquant")
                # Debug IMAP
                self.list_imap_folders("ACCOUNT1")
                self.list_imap_folders("ACCOUNT2")
                return
            else:
                safe_print("INI existe mais vide – demande creds")
        elif os.path.exists(default_config_file):
            self.config.read(default_config_file, encoding='utf-8')
            safe_print(f"Chargé default_config.ini depuis {default_config_file}")
        
        # GUI creds pour 2 comptes
        cred_root = tk.Tk()
        cred_root.title("Configuration Comptes")
        cred_root.geometry("400x500")
        
        tk.Label(cred_root, text="Compte 1 (Principal)").pack(pady=5)
        self.add_account_fields(cred_root, "ACCOUNT1")
        
        tk.Label(cred_root, text="Compte 2 (Secondaire)").pack(pady=5)
        self.add_account_fields(cred_root, "ACCOUNT2")
        
        def save_creds():
            self.save_account("ACCOUNT1")
            self.save_account("ACCOUNT2")
            with open(self.config_file, 'w', encoding='utf-8') as f:
                self.config.write(f)
            safe_print("INI sauvegardé dans exe dir")
            cred_root.destroy()
        
        tk.Button(cred_root, text="Sauvegarder", command=save_creds).pack(pady=10)
        cred_root.mainloop()
        
        # Charge compte 1 par défaut
        self.load_account("ACCOUNT1")
        self.load_storage_account("ACCOUNT1")

    def list_imap_folders(self, account):
        try:
            safe_print(f"Debug IMAP pour {account}:")
            imap_server = self.config[account].get('imap_server', '')
            imap_port = self.config[account].get('imap_port', '993')
            email_user = self.config[account].get('email', '')
            email_pass = self.config[account].get('password', '')

            if not imap_server:
                safe_print("  IMAP non configuré – skip.")
                return

            if account == "ACCOUNT2" and self.config[account].get('oauth_client_id'):
                token = self.get_oauth_token(account)
                if not token:
                    safe_print(f"  [{account}] OAuth token échoué, skip list dossiers")
                    return
                mail = imaplib.IMAP4_SSL(imap_server, int(imap_port))
                auth_string = f"user={email_user}\1auth=Bearer {token}\1\1"
                mail.authenticate('XOAUTH2', lambda x: base64.b64encode(auth_string.encode('utf-8')).decode('utf-8'))
            else:
                mail = imaplib.IMAP4_SSL(imap_server, int(imap_port))
                mail.login(email_user, email_pass)

            status, folders = mail.list()
            if status == 'OK':
                safe_print("  Dossiers trouvés :")
                for folder_line in folders:
                    if isinstance(folder_line, bytes):
                        folder_line = folder_line.decode('utf-8', errors='replace')
                    match = re.search(r'\(([^)]+)\)\s*"[.]"\s*"([^"]+)"$', folder_line)
                    if match:
                        folder_name = match.group(2).strip()
                        safe_print(f"    - {folder_name}")
                    else:
                        safe_print(f"    - (Non parsé) {folder_line}")
            else:
                safe_print("  Erreur list dossiers:", folders)

            mail.logout()
        except Exception as e:
            safe_print("  ERREUR list_imap_folders:", str(e))

    def add_account_fields(self, parent, account):
        smtp_label = tk.Label(parent, text="SMTP Server:")
        smtp_label.pack()
        smtp_entry = tk.Entry(parent, width=40)
        smtp_entry.pack()
        setattr(self, f"{account}_smtp_entry", smtp_entry)
        
        smtp_port_label = tk.Label(parent, text="SMTP Port:")
        smtp_port_label.pack()
        smtp_port_entry = tk.Entry(parent, width=40)
        smtp_port_entry.pack()
        setattr(self, f"{account}_smtp_port_entry", smtp_port_entry)
        
        imap_label = tk.Label(parent, text="IMAP Server (optionnel):")
        imap_label.pack()
        imap_entry = tk.Entry(parent, width=40)
        imap_entry.pack()
        setattr(self, f"{account}_imap_entry", imap_entry)
        
        imap_port_label = tk.Label(parent, text="IMAP Port (optionnel):")
        imap_port_label.pack()
        imap_port_entry = tk.Entry(parent, width=40)
        imap_port_entry.pack()
        setattr(self, f"{account}_imap_port_entry", imap_port_entry)
        
        email_label = tk.Label(parent, text="Email:")
        email_label.pack()
        email_entry = tk.Entry(parent, width=40)
        email_entry.pack()
        setattr(self, f"{account}_email_entry", email_entry)
        
        pass_label = tk.Label(parent, text="Mot de passe:")
        pass_label.pack()
        pass_entry = tk.Entry(parent, show="*", width=40)
        pass_entry.pack()
        setattr(self, f"{account}_pass_entry", pass_entry)
        
        # Champs OAuth pour ACCOUNT2
        if account == "ACCOUNT2":
            oauth_client_id_label = tk.Label(parent, text="OAuth Client ID (optionnel):")
            oauth_client_id_label.pack()
            oauth_client_id_entry = tk.Entry(parent, width=40)
            oauth_client_id_entry.pack()
            setattr(self, f"{account}_oauth_client_id_entry", oauth_client_id_entry)
            
            oauth_client_secret_label = tk.Label(parent, text="OAuth Client Secret (optionnel):")
            oauth_client_secret_label.pack()
            oauth_client_secret_entry = tk.Entry(parent, show="*", width=40)
            oauth_client_secret_entry.pack()
            setattr(self, f"{account}_oauth_client_secret_entry", oauth_client_secret_entry)

    def save_account(self, account):
        smtp = getattr(self, f"{account}_smtp_entry").get()
        smtp_port = getattr(self, f"{account}_smtp_port_entry").get()
        imap = getattr(self, f"{account}_imap_entry").get()
        imap_port = getattr(self, f"{account}_imap_port_entry").get()
        email = getattr(self, f"{account}_email_entry").get()
        password = getattr(self, f"{account}_pass_entry").get()
        
        self.config[account] = {
            'smtp_server': smtp,
            'smtp_port': smtp_port,
            'imap_server': imap,
            'imap_port': imap_port,
            'email': email,
            'password': password,
            'sent_folder': self.config.get(account, 'sent_folder', fallback='')
        }
        
        if account == "ACCOUNT2":
            oauth_client_id = getattr(self, f"{account}_oauth_client_id_entry", tk.Entry()).get()
            oauth_client_secret = getattr(self, f"{account}_oauth_client_secret_entry", tk.Entry()).get()
            if oauth_client_id:
                self.config[account]['oauth_client_id'] = oauth_client_id
            if oauth_client_secret:
                self.config[account]['oauth_client_secret'] = oauth_client_secret

    def load_account(self, account):
        self.current_account = account
        self.smtp_server = self.config[account]['smtp_server']
        self.smtp_port = self.config[account].get('smtp_port', '465')
        self.imap_server = self.config[account].get('imap_server', '')
        self.imap_port = self.config[account].get('imap_port', '993')
        self.email_user = self.config[account]['email']
        self.email_pass = self.config[account]['password']
        self.sent_folder = self.config[account].get('sent_folder', '')
        
        if self.imap_server and not self.sent_folder:
            self.sent_folder = self.get_sent_folders_interactive()
            self.config[account]['sent_folder'] = self.sent_folder
            with open(self.config_file, 'w', encoding='utf-8') as f:
                self.config.write(f)
        
        safe_print(f"Compte {account} chargé, sent_folder: {self.sent_folder}")

    def load_storage_account(self, account):
        self.current_storage_account = account
        self.imap_server = self.config[account].get('imap_server', '')
        self.imap_port = self.config[account].get('imap_port', '993')
        self.sent_folder = self.config[account].get('sent_folder', '')
        self.email_user = self.config[account]['email']
        self.email_pass = self.config[account]['password']
        safe_print(f"Compte stockage {account} chargé, sent_folder: {self.sent_folder}")

    def get_sent_folders_interactive(self):
        try:
            mail = imaplib.IMAP4_SSL(self.imap_server, int(self.imap_port))
            mail.login(self.email_user, self.email_pass)
            status, folders = mail.list()
            folder_list = []
            safe_print("=== Liste des dossiers IMAP bruts ===")
            for folder_line in folders:
                if isinstance(folder_line, bytes):
                    folder_line = folder_line.decode('utf-8', errors='replace')
                safe_print(f"Dossier brut : {folder_line}")
                # Utiliser une regex plus permissive pour capturer le nom du dossier
                match = re.search(r'\(([^)]+)\)\s*"[.]"\s*"([^"]+)"$', folder_line)
                if match:
                    flags, folder_name = match.groups()
                    folder_name = folder_name.strip()
                    safe_print(f"Dossier extrait : {folder_name}")
                    # Vérifier uniquement la dernière partie du nom (après le délimiteur)
                    last_part = folder_name.split('.')[-1].lower()
                    if any(keyword in last_part for keyword in
                           ['sent', 'envoyé', 'outbox', 'sent items', 'messages envoyés']):
                        folder_list.append(folder_name)
            mail.logout()

            if not folder_list:
                safe_print(
                    "Aucun dossier 'Envoyés' trouvé avec les mots-clés : ['sent', 'envoyé', 'outbox', 'sent items', 'messages envoyés']")
                safe_print("Tous les dossiers disponibles :")
                for folder_line in folders:
                    if isinstance(folder_line, bytes):
                        folder_line = folder_line.decode('utf-8', errors='replace')
                    match = re.search(r'\(([^)]+)\)\s*"[.]"\s*"([^"]+)"$', folder_line)
                    if match:
                        safe_print(f"  - {match.group(2).strip()}")
                return ""

            root = tk.Tk()
            root.title("Choisir dossier Envoyés")
            root.geometry("300x200")

            tk.Label(root, text="Sélectionnez le dossier pour les messages envoyés:").pack(pady=5)
            selected_folder = tk.StringVar(value=folder_list[0])

            for folder in folder_list:
                tk.Radiobutton(root, text=folder, variable=selected_folder, value=folder).pack(anchor="w")

            def confirm():
                root.destroy()

            tk.Button(root, text="Confirmer", command=confirm).pack(pady=10)
            root.mainloop()

            return selected_folder.get()
        except Exception as e:
            safe_print("ERREUR get_sent_folders_interactive:", str(e))
            return ""

    def get_body_text(self):
        try:
            if self.msg.is_multipart():
                for part in self.msg.walk():
                    if part.get_content_type() == 'text/html':
                        return part.get_payload(decode=True).decode('utf-8', errors='replace')
                    if part.get_content_type() == 'text/plain':
                        return part.get_payload(decode=True).decode('utf-8', errors='replace')
            return self.msg.get_payload(decode=True).decode('utf-8', errors='replace')
        except Exception as e:
            safe_print("ERREUR get_body_text:", str(e))
            return "Corps vide ou corrompu"

    def debug_email_structure(self):
        """Affiche la structure de l'email pour debugging"""
        safe_print("\n=== STRUCTURE DE L'EMAIL ===")
        if self.msg.is_multipart():
            safe_print("Email multipart")
            for i, part in enumerate(self.msg.walk()):
                content_type = part.get_content_type()
                content_id = part.get('Content-ID', 'N/A')
                disposition = part.get_content_disposition()
                safe_print(f"  Part {i}: {content_type} | CID: {content_id} | Disposition: {disposition}")
        else:
            safe_print(f"Email simple : {self.msg.get_content_type()}")
        safe_print("=== FIN STRUCTURE ===\n")

    def create_empty_msg(self):
        """Crée un message vide"""
        msg = MIMEMultipart()
        msg['From'] = self.email_user
        msg['To'] = ""
        msg['Cc'] = ""
        msg['Subject'] = "Sujet vide pour test"
        msg.attach(MIMEText("<p>Corps vide pour test – éditez-moi !</p>", 'html', 'utf-8'))
        return msg

    def update_msg(self):
        try:
            """Met à jour le message avec les valeurs actuelles"""
            to_addresses = self.to_entry if isinstance(self.to_entry, str) else ', '.join(self.to_entry)
            self.msg.replace_header('Subject', self.subject_entry)
            self.msg.replace_header('To', to_addresses)
            self.msg.replace_header('From', self.email_user)
            # Ajoute ou remplace header Date
            from email.utils import formatdate
            formatted_date = formatdate(time.time(), localtime=True)
            self.msg.replace_header('Date', formatted_date) if 'Date' in self.msg else self.msg.add_header(
                'Date', formatted_date)

            # Ajout du pixel traqueur (check custom.ini pour pixel_url)
            tracking_url = self.custom_config.get('TRACKING', 'pixel_url', fallback=None)
            client_id = self.custom_config.get('TRACKING', 'client_id', fallback="0")
            if tracking_url:
                unique_id = datetime.datetime.now().strftime("%Y%m%d%H%M%S")
                params = {
                    'id': unique_id,
                    'subject': self.subject_entry,
                    'to': self.to_entry,
                    'from': self.email_user,
                    'date': formatted_date
                }
                if client_id!="0":
                    params['idc'] = client_id
                encoded_params = urllib.parse.urlencode(params)  # Encode tout : espaces → %20, accents → %C3%A9, etc.
                tracking_url_with_params = f"{tracking_url}?{encoded_params}"
                tracking_img = f'<img src="{tracking_url_with_params}" width="1" height="1" style="display:none;" alt="" />'
                body_content = self.html_content + tracking_img
                safe_print(f"Pixel de tracking ajouté : {tracking_url_with_params}")
            else:
                body_content = self.html_content
                safe_print("Pas de pixel de tracking configuré")

            if not self.msg.is_multipart():
                self.msg.set_type('multipart/mixed')
            self.msg.set_payload([])
            new_body = MIMEText(body_content, 'html', 'utf-8')
            self.msg.attach(new_body)

            self.debug_email_structure()
            safe_print("update_msg terminé")
        except Exception as e:
            safe_print("ERREUR update_msg:", str(e))
            import traceback
            safe_print(traceback.format_exc())

    def envoyer_et_fermer(self):
        self.update_msg()
        try:
            port = int(self.smtp_port)
            if "outlook" in self.smtp_server.lower() or "hotmail" in self.smtp_server.lower():
                use_ssl = False
                safe_print(f"Utilisation port {port} avec STARTTLS pour {self.smtp_server}")
                server = smtplib.SMTP(self.smtp_server, port)
                server.starttls()
            else:
                use_ssl = True
                safe_print(f"Utilisation port {port} avec SSL pour {self.smtp_server}")
                server = smtplib.SMTP_SSL(self.smtp_server, port)

            server.login(self.email_user, self.email_pass)
            server.send_message(self.msg)
            server.quit()

            if self.imap_server and self.sent_folder:
                if self.current_storage_account == "ACCOUNT2" and self.config['ACCOUNT2'].get('oauth_client_id'):
                    mail = self.authenticate_outlook_imap()
                else:
                    mail = imaplib.IMAP4_SSL(self.imap_server, int(self.imap_port))
                    mail.login(self.email_user, self.email_pass)
                safe_print(f"Archive dans dossier: {self.sent_folder}")
                status, response = mail.append(self.sent_folder, '\\Seen', imaplib.Time2Internaldate(time.time()),
                                               self.msg.as_bytes())
                safe_print(f"Append status: {status}, response: {response}")  # Ajoute ça pour debug
                mail.logout()

            import os
            timestamp = datetime.datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
            saved_eml = os.path.join(self.sent_eml_dir, f"mail_envoye_{timestamp}.eml")
            with open(saved_eml, 'wb') as f:
                f.write(self.msg.as_bytes())
            safe_print(f"EML sauvé : {saved_eml}")

            messagebox.showinfo("Succès", "Mail envoyé !")
            self.webview_window.destroy()
            import webview
            webview.windows.clear()
            import threading
            if threading.current_thread() is threading.main_thread():
                sys.exit(0)
            else:
                import os
                os._exit(0)
        except Exception as e:
            messagebox.showerror("Erreur", str(e))
            import traceback
            traceback.print_exc()

if __name__ == "__main__":
    eml_path = sys.argv[1] if len(sys.argv) > 1 else None
    app = ClientMail(eml_path)
    app.start()
