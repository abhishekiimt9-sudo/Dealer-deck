import base64
import json
import os
import tempfile
import traceback
from http.server import BaseHTTPRequestHandler, HTTPServer
from tkinter import Tk, messagebox

HOST = "127.0.0.1"
PORT = 8765
MAX_BODY = 25 * 1024 * 1024

class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        print("[DealerDeck Outlook]", fmt % args)

    def send_cors_headers(self, status=200):
        origin = self.headers_origin
        self.send_response(status)
        if origin and origin.startswith("https://"):
            self.send_header("Access-Control-Allow-Origin", origin)
            self.send_header("Vary", "Origin")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.send_header("Access-Control-Allow-Private-Network", "true")
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.end_headers()

    @property
    def headers_origin(self):
        return self.headers.get("Origin", "")

    def do_OPTIONS(self):
        self.send_cors_headers(204)

    def respond(self, payload, status=200):
        raw = json.dumps(payload).encode("utf-8")
        self.send_cors_headers(status)
        self.wfile.write(raw)

    def do_GET(self):
        if self.path != "/health":
            return self.respond({"ok": False, "error": "Not found"}, 404)
        try:
            import win32com.client
            outlook = win32com.client.Dispatch("Outlook.Application")
            _ = outlook.GetNamespace("MAPI")
            self.respond({"ok": True, "outlook": "connected"})
        except Exception as exc:
            self.respond({"ok": False, "error": "Outlook desktop is not available: " + str(exc)}, 503)

    def do_POST(self):
        if self.path != "/send":
            return self.respond({"ok": False, "error": "Not found"}, 404)
        try:
            length = int(self.headers.get("Content-Length", "0"))
            if length <= 0 or length > MAX_BODY:
                return self.respond({"ok": False, "error": "Invalid request size."}, 413)
            payload = json.loads(self.rfile.read(length).decode("utf-8"))
            emails = payload.get("emails", [])
            if not isinstance(emails, list) or not emails:
                return self.respond({"ok": False, "error": "No emails supplied."}, 400)
            if len(emails) > 500:
                return self.respond({"ok": False, "error": "Maximum 500 emails per batch."}, 400)

            root = Tk()
            root.withdraw()
            approved = messagebox.askyesno(
                "Dealer Deck - Outlook Send Confirmation",
                "You are about to send " + str(len(emails)) +
                " individual dealer email(s) using Outlook.\n\nContinue?"
            )
            root.destroy()
            if not approved:
                return self.respond({"ok": False, "cancelled": True, "error": "Sending cancelled by user."}, 200)

            import win32com.client
            outlook = win32com.client.Dispatch("Outlook.Application")
            results = []
            for item in emails:
                code = str(item.get("dealerCode", ""))
                temp_path = None
                try:
                    to_addr = str(item.get("to", "")).strip()
                    if not to_addr:
                        raise ValueError("Recipient email is missing.")
                    mail = outlook.CreateItem(0)
                    mail.To = to_addr
                    mail.CC = str(item.get("cc", "")).strip()
                    mail.Subject = str(item.get("subject", ""))
                    mail.HTMLBody = str(item.get("bodyHtml", ""))
                    attachment = item.get("attachment")
                    if attachment and attachment.get("base64"):
                        safe_name = os.path.basename(str(attachment.get("name", "attachment.bin")))
                        raw_file = base64.b64decode(attachment["base64"], validate=True)
                        with tempfile.NamedTemporaryFile(delete=False, suffix="_" + safe_name) as f:
                            f.write(raw_file)
                            temp_path = f.name
                        mail.Attachments.Add(temp_path)
                    mail.Send()
                    results.append({"dealerCode": code, "status": "Submitted to Outlook"})
                except Exception as exc:
                    results.append({"dealerCode": code, "status": "Failed", "error": str(exc)})
                finally:
                    if temp_path and os.path.exists(temp_path):
                        try: os.remove(temp_path)
                        except OSError: pass
            self.respond({"ok": True, "results": results})
        except Exception as exc:
            self.respond({"ok": False, "error": str(exc)}, 500)

if __name__ == "__main__":
    print("Dealer Deck Outlook Sender starting at http://127.0.0.1:8765")
    print("Keep this window open while sending emails. Close it to stop.")
    try:
        HTTPServer((HOST, PORT), Handler).serve_forever()
    except KeyboardInterrupt:
        print("\nStopped.")
