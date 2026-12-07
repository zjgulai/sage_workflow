#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Xpert 表单附件上传用本地静态服务。

mark 页面为 https，fetch http://localhost 属于 Private Network Access，
需返回 Access-Control-Allow-Private-Network 及 CORS 头，否则浏览器拦截。

用法: python3 scripts/local_static_server.py <root_dir> [port]
默认 port=18923。每次切换题目需重启并把 root_dir 指到 answers/<tid>/。
"""
import os
import sys
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from socketserver import ThreadingMixIn
import socket

ROOT = os.path.abspath(sys.argv[1]) if len(sys.argv) > 1 else os.getcwd()
PORT = int(sys.argv[2]) if len(sys.argv) > 2 else 18923


class Handler(SimpleHTTPRequestHandler):
    def __init__(self, *a, **kw):
        super().__init__(*a, directory=ROOT, **kw)

    def end_headers(self):
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Private-Network", "true")
        self.send_header("Access-Control-Allow-Headers", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, OPTIONS")
        super().end_headers()

    def do_OPTIONS(self):
        self.send_response(204)
        self.end_headers()

    def log_message(self, fmt, *args):
        sys.stderr.write("%s - %s\n" % (self.address_string(), fmt % args))


if __name__ == "__main__":
    print(f"serving {ROOT} on http://localhost:{PORT}", file=sys.stderr)
    # 双栈监听：Chrome 对 localhost 可能优先解析 ::1，IPv4-only 会导致 fetch 失败
    class DualStackServer(ThreadingHTTPServer):
        address_family = socket.AF_INET6
        daemon_threads = True

        def server_bind(self):
            self.socket.setsockopt(socket.IPPROTO_IPV6, socket.IPV6_V6ONLY, 0)
            super().server_bind()

    try:
        DualStackServer(("::1", PORT), Handler).serve_forever()
    except OSError:
        ThreadingHTTPServer(("127.0.0.1", PORT), Handler).serve_forever()
