# -*- coding: utf-8 -*-
"""先杀进程 → 删 pyc → 再启动签到器，把所有输出重定向到 debug.log"""
import os, sys, subprocess, time

BASE_DIR = r"C:\Users\依塔娜\Desktop\签到器\测试2\1.DB\1.0.0.10.7"

# 1. 杀掉所有相关 python 进程
print("=== 杀进程 ===")
os.system('taskkill /F /IM python.exe 2>nul')
os.system('taskkill /F /IM pythonw.exe 2>nul')
time.sleep(1)

# 2. 删所有 pyc
print("=== 删 pyc ===")
for root, dirs, files in os.walk(BASE_DIR):
    for d in dirs:
        if d == '__pycache__':
            p = os.path.join(root, d)
            try:
                import shutil
                shutil.rmtree(p, ignore_errors=True)
                print(f"  删了 {p}")
            except Exception as e:
                print(f"  删不掉 {p}: {e}")
    break  # 只删根目录，嵌套的 10.6 不碰

# 3. 启动签到器，捕获输出
print("=== 启动签到器（输出到 debug.log）===")
log_path = os.path.join(BASE_DIR, "debug.log")
exe = sys.executable
cmd = [exe, os.path.join(BASE_DIR, "1.0.0.10.1.py")]
proc = subprocess.Popen(
    cmd,
    cwd=BASE_DIR,
    stdout=open(log_path, 'w', encoding='utf-8'),
    stderr=subprocess.STDOUT,
    creationflags=0,  # 不用 CREATE_NO_WINDOW，保持有控制台方便看
)
print(f"签到器 PID={proc.pid}, 输出在 {log_path}")
print("\n现在操作：")
print("  1. 把明日之后手动最小化")
print("  2. 点扫描按钮")
print("  3. 操作完告诉我，我读 debug.log")

# 等进程结束
proc.wait()
print(f"\n签到器退出，返回码={proc.returncode}")
