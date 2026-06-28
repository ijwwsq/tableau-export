#!/usr/bin/env python3
"""Simple local server for the Tableau extension. Run: python3 server.py"""
import http.server
import os

PORT = 8765
os.chdir(os.path.dirname(os.path.abspath(__file__)))

class Handler(http.server.SimpleHTTPRequestHandler):
    def end_headers(self):
        # Required for Tableau Extensions API
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Access-Control-Allow-Methods', 'GET')
        super().end_headers()
    def log_message(self, fmt, *args):
        print(f"  {args[0]} {args[1]}")

print(f"Excel Exporter running at http://localhost:{PORT}")
print("Press Ctrl+C to stop.\n")
http.server.HTTPServer(('', PORT), Handler).serve_forever()
