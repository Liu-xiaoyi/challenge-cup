# -*- coding: utf-8 -*-
"""启动器：由 bat 用绝对路径调用，负责切换到本目录并启动服务。
把中文路径处理放在 Python 里，避免 bat 因编码问题丢失中文目录名。"""
import os
import sys
import subprocess

HERE = os.path.dirname(os.path.abspath(__file__))
os.chdir(HERE)

print("Working directory:", HERE)
print("Starting server...")

# 直接用当前 Python 解释器启动同目录的 server.py
subprocess.run([sys.executable, os.path.join(HERE, "server.py")], cwd=HERE)
