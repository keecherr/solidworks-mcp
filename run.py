#!/usr/bin/env python3
"""
Установка и запуск SolidWorks MCP Server.
Запусти SolidWorks перед использованием.
"""

import os
import subprocess
import sys

SERVER_DIR = os.path.dirname(os.path.abspath(__file__))
SERVER_SCRIPT = os.path.join(SERVER_DIR, "solidworks_mcp_server.py")


def check_deps():
    try:
        import mcp
        import win32com.client

        print("✓ Все зависимости установлены")
        return True
    except ImportError as e:
        print(f"✗ Ошибка: {e}")
        print("  Установи: pip install mcp pywin32 python-dotenv")
        return False


def test_connection():
    """Быстрый тест: подключение к SolidWorks."""
    sys.path.insert(0, SERVER_DIR)
    from solidworks_mcp.automation.base import SolidWorksBase

    sb = SolidWorksBase()
    ok = sb.connect()
    if ok:
        ver = sb.app.RevisionNumber
        print(f"✓ SolidWorks подключён. Версия: {ver}")
        return True
    else:
        print("✗ Не удалось подключиться к SolidWorks")
        return False


def start_server():
    """Запустить MCP сервер через stdio."""
    print(f"Запуск MCP сервера: {SERVER_SCRIPT}")
    print("Режим: stdio (для Claude Desktop / Code)")
    subprocess.run([sys.executable, SERVER_SCRIPT])


def show_config():
    print("\n=== Конфигурация для Claude Desktop ===")
    print(f"""
{{
  "mcpServers": {{
    "solidworks": {{
      "command": "python",
      "args": ["{SERVER_SCRIPT.replace(chr(92), "/")}"]
    }}
  }}
}}
""")


if __name__ == "__main__":
    action = sys.argv[1] if len(sys.argv) > 1 else ""

    if action == "test":
        check_deps() and test_connection()
    elif action == "start":
        check_deps() and start_server()
    elif action == "config":
        show_config()
    else:
        print(f"Использование: python {os.path.basename(__file__)} [test|start|config]")
        check_deps()
        show_config()
