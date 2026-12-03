"""Start the shared attendance interface and its Python engine on loopback."""

import argparse
import json
import os
import sqlite3
import sys
import threading
import traceback
import webbrowser
from contextlib import closing, contextmanager
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, quote, urlsplit


HERE = Path(__file__).resolve().parent
FROZEN = bool(getattr(sys, 'frozen', False))
SITE = HERE / 'site' if FROZEN else HERE.parent
if not FROZEN:
    sys.path.insert(0, str(SITE / 'engine'))

from web_store import LIMIT_WEB_BACKUP, VERSION, WebStore


MAX_REQUEST = (LIMIT_WEB_BACKUP + 2) // 3 * 4 + 2 * 1024 * 1024
STATIC_FILES = {
    '/': (SITE / 'index.html', 'text/html; charset=utf-8'),
    '/index.html': (SITE / 'index.html', 'text/html; charset=utf-8'),
    '/app.js': (SITE / 'app.js', 'text/javascript; charset=utf-8'),
    '/styles.css': (SITE / 'styles.css', 'text/css; charset=utf-8'),
    '/client.js': (SITE / 'client.js' if FROZEN else HERE / 'client.js',
                   'text/javascript; charset=utf-8'),
}
READ_ROUTES = {'overview', 'records', 'issues', 'source', 'export'}
WRITE_ROUTES = {'import', 'imports', 'audit', 'review', 'restore'}
DOWNLOAD_TYPES = {
    '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    '.xlsm': 'application/vnd.ms-excel.sheet.macroEnabled.12',
    '.zip': 'application/zip',
    '.txt': 'text/plain; charset=utf-8',
}
CSP = (
    "default-src 'self'; script-src 'self'; style-src 'self'; img-src 'self' data:; "
    "connect-src 'self'; worker-src 'none'; object-src 'none'; base-uri 'none'; "
    "frame-ancestors 'none'; form-action 'none'"
)


class LocalServer(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = False

    def __init__(self, port, store):
        super().__init__(('127.0.0.1', port), Handler)
        self.store = store
        self.local_host = f'127.0.0.1:{self.server_address[1]}'
        self.local_origin = f'http://{self.local_host}'


class Handler(BaseHTTPRequestHandler):
    server_version = 'AttendanceLocal/2.0'
    sys_version = ''
    timeout = 60

    def log_message(self, *_):
        # Query strings may contain personnel search terms.
        return

    def _response(self, status, content_type, content, filename=None):
        self.send_response(status)
        self.send_header('Content-Type', content_type)
        self.send_header('Content-Length', str(len(content)))
        self.send_header('Cache-Control', 'no-store')
        self.send_header('Referrer-Policy', 'no-referrer')
        self.send_header('Cross-Origin-Resource-Policy', 'same-origin')
        self.send_header('X-Content-Type-Options', 'nosniff')
        self.send_header('X-Frame-Options', 'DENY')
        self.send_header('Content-Security-Policy', CSP)
        if filename:
            self.send_header('Content-Disposition', "attachment; filename*=UTF-8''" + quote(filename, safe=''))
        self.end_headers()
        if self.command != 'HEAD':
            try:
                self.wfile.write(content)
            except (BrokenPipeError, ConnectionResetError, ConnectionAbortedError):
                pass

    def _json(self, content, status=HTTPStatus.OK):
        self._response(status, 'application/json; charset=utf-8',
                       json.dumps(content, ensure_ascii=False).encode('utf-8'))

    def _download(self, result):
        name, content, *optional = result
        inferred = DOWNLOAD_TYPES.get(Path(name).suffix.lower(), 'application/octet-stream')
        self._response(HTTPStatus.OK, optional[0] if optional else inferred, content, name)

    def _validate_origin(self):
        if self.headers.get_all('Host') != [self.server.local_host]:
            raise PermissionError('此工具只在本机地址提供服务。')
        origin = self.headers.get_all('Origin')
        if origin not in (None, [self.server.local_origin]) or self.headers.get('Sec-Fetch-Site') == 'cross-site':
            raise PermissionError('请通过本机审核工具发起操作。')

    def _body(self):
        if self.headers.get('X-Requested-With') != 'AttendanceLocal':
            raise PermissionError('请通过本机审核工具发起操作。')
        if self.headers.get_content_type() != 'application/json' or self.headers.get('Transfer-Encoding'):
            raise ValueError('请求须为带固定长度的 JSON。')
        lengths = self.headers.get_all('Content-Length')
        if not lengths or len(lengths) != 1 or not lengths[0].isdigit():
            raise ValueError('请求长度格式无效。')
        length = int(lengths[0])
        if not 0 < length <= MAX_REQUEST:
            raise ValueError('请求为空或超出本版本的大小限制，请拆分导入批次。')
        content = self.rfile.read(length)
        if len(content) != length:
            raise ValueError('请求未完整接收，请重试。')
        try:
            payload = json.loads(content)
        except (UnicodeError, json.JSONDecodeError) as error:
            raise ValueError('请求不是有效的 JSON。') from error
        if not isinstance(payload, dict):
            raise ValueError('请求格式无效。')
        return payload

    def _dispatch(self):
        self._validate_origin()
        request = urlsplit(self.path)
        if request.scheme or request.netloc:
            raise PermissionError('请使用本机页面地址。')
        path = request.path
        if self.command in {'GET', 'HEAD'}:
            if path in STATIC_FILES:
                file, mime = STATIC_FILES[path]
                return self._response(HTTPStatus.OK, mime, file.read_bytes())
            if path == '/api/health':
                return self._json({'application': 'attendance-local', 'version': VERSION,
                                   'backend': 'desktop', 'transport': 'loopback'})
        route = path.removeprefix('/api/') if path.startswith('/api/') else ''
        writing = self.command == 'POST'
        if not route or route not in (WRITE_ROUTES if writing else READ_ROUTES):
            return self._json({'error': '找不到该页面或操作。'}, HTTPStatus.NOT_FOUND)
        params = {key: values[-1] for key, values in parse_qs(
            request.query, keep_blank_values=True, max_num_fields=100,
        ).items()}
        result = self.server.store.dispatch(route, params, self._body() if writing else None)
        if isinstance(result, tuple):
            return self._download(result)
        return self._json(result)

    def _handle(self):
        try:
            self._dispatch()
        except PermissionError as error:
            self._json({'error': str(error)}, HTTPStatus.FORBIDDEN)
        except (ValueError, KeyError) as error:
            self._json({'error': str(error) if isinstance(error, ValueError) else '缺少必要的请求字段。'},
                       HTTPStatus.BAD_REQUEST)
        except TimeoutError:
            self._json({'error': '本机请求超时，请重试。'}, HTTPStatus.REQUEST_TIMEOUT)
        except sqlite3.Error:
            self._json({'error': '无法读取或写入本机数据库，请确认数据目录及可用空间。'},
                       HTTPStatus.INTERNAL_SERVER_ERROR)
        except Exception:
            traceback.print_exc()
            self._json({'error': '本机处理失败，请检查工作簿及数据目录。'}, HTTPStatus.INTERNAL_SERVER_ERROR)

    do_GET = _handle
    do_HEAD = _handle
    do_POST = _handle


@contextmanager
def instance_lock(folder):
    folder.mkdir(parents=True, exist_ok=True)
    with (folder / '.instance.lock').open('a+b') as lock:
        if sys.platform == 'win32':
            import msvcrt

            if lock.seek(0, os.SEEK_END) == 0:
                lock.write(b'0')
                lock.flush()
            lock.seek(0)
            try:
                msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
            except OSError as error:
                raise RuntimeError('此数据目录的考勤工具已在运行，请使用已开启的页面。') from error
        else:
            import fcntl

            try:
                fcntl.flock(lock.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
            except OSError as error:
                raise RuntimeError('此数据目录的考勤工具已在运行，请使用已开启的页面。') from error
        yield


def validate_existing_store(folder):
    database = folder / 'attendance.sqlite3'
    if not database.is_file() or not database.stat().st_size:
        return
    with closing(sqlite3.connect(database.as_uri() + '?mode=ro', uri=True)) as connection:
        browser_schema = connection.execute(
            "SELECT 1 FROM sqlite_master WHERE type='table' AND name='web_runs'",
        ).fetchone()
    try:
        WebStore._validate_web_backup(database, VERSION if browser_schema else 1)
    except ValueError as error:
        raise RuntimeError('现有数据库结构不兼容或校验失败。请保留该文件，或用 --data-dir 指定新目录。') from error


def main(argv=None):
    default_data = Path(os.environ.get('LOCALAPPDATA') or Path.home()) / 'GoertekAttendanceLocal'
    parser = argparse.ArgumentParser(description='考勤审核助手本机版')
    parser.add_argument('--data-dir', type=Path, default=default_data)
    parser.add_argument('--port', type=int, default=0)
    parser.add_argument('--no-open', action='store_true')
    args = parser.parse_args(argv)
    if not 0 <= args.port <= 65535:
        parser.error('--port 应在 0 至 65535 之间。')
    if any(not file.is_file() for file, _ in STATIC_FILES.values()):
        raise RuntimeError('启动包缺少界面文件，请重新解压完整的交付包。')
    folder = args.data_dir.expanduser().resolve()
    with instance_lock(folder):
        validate_existing_store(folder)
        with LocalServer(args.port, WebStore(folder)) as server:
            url = server.local_origin + '/'
            print(f'考勤审核助手本机版已启动\n{url}\n数据目录：{folder}\n关闭此窗口即可退出。', flush=True)
            if not args.no_open:
                threading.Thread(target=webbrowser.open, args=(url,), daemon=True).start()
            try:
                server.serve_forever()
            except KeyboardInterrupt:
                pass


if __name__ == '__main__':
    try:
        main()
    except (OSError, RuntimeError, sqlite3.Error) as error:
        print(f'无法启动考勤审核助手：{error}', file=sys.stderr)
        if FROZEN and sys.stdin is not None and sys.stdin.isatty():
            try:
                input('按回车关闭。')
            except EOFError:
                pass
        sys.exit(1)
