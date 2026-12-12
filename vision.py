"""按需加载的视觉模型会话。

要点：
- 只有真正要判断图片时才启动 llama-server；用完立刻终止进程，显存归还。
- 如果 18080 上已经有用户在跑的本地服务，就直接复用它，不再起第二个（避免显存打架）。
- 退出时确认进程真的没了，并打印显存变化，便于核对“用完是否真的释放”。
"""
from __future__ import annotations

import base64
import json
import os
import socket
import subprocess
import time
import urllib.request

DEFAULT_EXE = r"D:\千问\runtime\llama\llama-server.exe"
DEFAULT_MODEL = r"D:\千问\models\Qwen3.5-4B-Q8_0.gguf"
DEFAULT_MMPROJ = r"D:\千问\models\mmproj-4B-F16.gguf"

PROMPT = (
    "用一句不超过 20 字的中文描述这张图的主体内容，用于给文件命名。"
    "如果是统计图、流程图、示意图、公式截图或照片，先点明类型再写内容。"
    "只输出这一句话，不要标点结尾，不要解释。"
)


def _port_open(port, host="127.0.0.1", timeout=0.4):
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(timeout)
        return s.connect_ex((host, port)) == 0


def _healthy(base):
    try:
        with urllib.request.urlopen(base.rstrip("/") + "/health", timeout=2) as resp:
            return json.loads(resp.read().decode("utf-8")).get("status") == "ok"
    except Exception:  # noqa: BLE001
        return False


def _vram():
    try:
        out = subprocess.run(
            ["nvidia-smi", "--query-gpu=memory.used,memory.free", "--format=csv,noheader"],
            capture_output=True, text=True, timeout=10,
        ).stdout.strip()
        used, free = [int(x.split()[0]) for x in out.split(",")]
        return used, free
    except Exception:  # noqa: BLE001
        return None, None


class VisionSession:
    """with VisionSession() as v: v.describe(path)"""

    def __init__(self, exe=DEFAULT_EXE, model=DEFAULT_MODEL, mmproj=DEFAULT_MMPROJ,
                 port=18099, reuse="http://127.0.0.1:18080/v1", ctx=8192, timeout=180):
        self.exe, self.model, self.mmproj = exe, model, mmproj
        self.port, self.reuse, self.ctx, self.timeout = port, reuse, ctx, timeout
        self.base = None
        self.proc = None
        self.owned = False
        self.log = []

    def __enter__(self):
        if _healthy(self.reuse):
            self.base = self.reuse
            self.owned = False
            self.log.append(f"复用已在运行的服务 {self.reuse}")
            return self

        if not (os.path.isfile(self.exe) and os.path.isfile(self.model)):
            raise FileNotFoundError("找不到 llama-server 或视觉模型文件")

        used, free = _vram()
        if free is not None and free < 5200:
            self.log.append(f"警告：可用显存只有 {free} MiB，可能加载失败")

        args = [
            self.exe, "-m", self.model,
            "--mmproj", self.mmproj, "--no-mmproj-offload",
            "-ngl", "99", "-c", str(self.ctx), "-np", "1",
            "-fa", "on", "--jinja", "--reasoning-budget", "0",
            "--host", "127.0.0.1", "--port", str(self.port),
        ]
        kwargs = {"stdout": subprocess.DEVNULL, "stderr": subprocess.DEVNULL}
        if os.name == "nt":
            kwargs["creationflags"] = subprocess.CREATE_NO_WINDOW
        self.proc = subprocess.Popen(args, **kwargs)
        self.owned = True
        self.base = f"http://127.0.0.1:{self.port}/v1"
        self.log.append(f"启动视觉服务 :{self.port}（pid {self.proc.pid}）")

        deadline = time.time() + self.timeout
        while time.time() < deadline:
            if self.proc.poll() is not None:
                raise RuntimeError("视觉服务启动失败（进程已退出），检查显存是否够用")
            if _healthy(self.base):
                used, free = _vram()
                self.log.append(f"就绪，显存 已用 {used} MiB / 空闲 {free} MiB")
                return self
            time.sleep(1)
        self._stop()
        raise TimeoutError("视觉服务启动超时")

    def describe(self, image_path):
        with open(image_path, "rb") as fh:
            b64 = base64.b64encode(fh.read()).decode()
        ext = os.path.splitext(image_path)[1].lower()
        mime = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg",
                ".webp": "image/webp", ".bmp": "image/bmp", ".gif": "image/gif"}.get(ext, "image/png")
        body = json.dumps({
            "messages": [{
                "role": "user",
                "content": [
                    {"type": "text", "text": PROMPT},
                    {"type": "image_url", "image_url": {"url": f"data:{mime};base64,{b64}"}},
                ],
            }],
            "max_tokens": 60,
            "temperature": 0.2,
        }).encode("utf-8")
        req = urllib.request.Request(
            self.base.rstrip("/") + "/chat/completions", data=body,
            headers={"Content-Type": "application/json"}, method="POST",
        )
        with urllib.request.urlopen(req, timeout=180) as resp:
            payload = json.loads(resp.read().decode("utf-8"))
        text = payload["choices"][0]["message"]["content"].strip()
        return "".join(ch for ch in text.splitlines()[0] if ch not in '。！？，、；：""''')[:30]

    def _stop(self):
        if self.proc is None:
            return
        self.proc.terminate()
        try:
            self.proc.wait(timeout=15)
        except subprocess.TimeoutExpired:
            self.proc.kill()
            self.proc.wait(timeout=10)
        self.proc = None

    def __exit__(self, *exc):
        if not self.owned:
            return False
        self._stop()
        # 确认端口释放、显存归还
        for _ in range(20):
            if not _port_open(self.port):
                break
            time.sleep(0.5)
        time.sleep(1.5)
        used, free = _vram()
        self.log.append(f"已停止，显存 已用 {used} MiB / 空闲 {free} MiB")
        return False


def describe_many(paths, **kwargs):
    """批量描述；没有图片就直接返回空，不加载模型。"""
    if not paths:
        return {}, []
    result, log = {}, []
    with VisionSession(**kwargs) as session:
        for p in paths:
            try:
                result[p] = session.describe(p)
            except Exception as exc:  # noqa: BLE001
                result[p] = None
                log.append(f"{os.path.basename(p)}: {exc}")
        log.extend(session.log)
    return result, log