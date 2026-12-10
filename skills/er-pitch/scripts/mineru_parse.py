#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
MinerU 云端精准解析：本地 PDF -> 申请上传地址 -> 上传 -> 轮询 -> 下载 markdown

用法：
    python mineru_parse.py <pdf1> [pdf2 ...] --out <输出目录> [--ocr]

Token 读取顺序：环境变量 MINERU_TOKEN_FILE → 从脚本目录向上最多 4 层找 .mineru_token（一行纯文本）。

接口契约对齐内部 MinerU 解析服务：
- 建批任务：POST {BASE}/file-urls/batch，body 带 files[].name + data_id + model_version
- 上传：PUT 预签名地址，**不加任何请求头**（额外 Content-Type 会改变签名导致 403）
- 轮询：GET {BASE}/extract-results/batch/{batch_id}，按 data_id 认领结果
- 下载：优先用系统 curl（部分 Python/OpenSSL 组合连不上结果 CDN）

设计原则：
- 只用标准库，不依赖 requests / httpx
- 不做无限重试，失败就把服务端原始返回打出来，由人决定下一步
- 输出目录只写本次结果
"""

import argparse
import http.client
import json
import os
import pathlib
import shutil
import subprocess
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import zipfile

BASE = "https://mineru.net/api/v4"
MODEL_VERSION = "vlm"  # 与练习项目 .env 一致
def _find_token_file() -> pathlib.Path:
    """Token 查找顺序：环境变量 MINERU_TOKEN_FILE → 从脚本目录向上最多 4 层找 .mineru_token。

    脚本装在 skill 包内（er-pitch/scripts/），token 通常放在上两层的项目目录里，
    所以不能写死 parent.parent。
    """
    env = os.environ.get("MINERU_TOKEN_FILE")
    if env:
        return pathlib.Path(env).expanduser()
    here = pathlib.Path(__file__).resolve().parent
    for _ in range(4):
        cand = here / ".mineru_token"
        if cand.exists():
            return cand
        here = here.parent
    return pathlib.Path(__file__).resolve().parent.parent / ".mineru_token"


TOKEN_FILE = _find_token_file()


def read_token(path: pathlib.Path) -> str:
    """读取 token，空文件或缺失直接退出，不猜。"""
    if not path.exists():
        sys.exit(f"[错误] 找不到 token 文件：{path}\n请把 mineru.net 的 API Token 写进这个文件（一行即可）。")
    token = path.read_text(encoding="utf-8").strip()
    if not token:
        sys.exit(f"[错误] token 文件是空的：{path}")
    return token


def api(method: str, url: str, token: str, payload=None, timeout: int = 60) -> dict:
    """调用 MinerU 接口，返回解析后的 JSON。"""
    data = json.dumps(payload).encode("utf-8") if payload is not None else None
    req = urllib.request.Request(url, data=data, method=method)
    req.add_header("Authorization", f"Bearer {token}")
    req.add_header("Content-Type", "application/json")
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        body = e.read().decode("utf-8", errors="replace")
        sys.exit(f"[错误] {method} {url} 返回 HTTP {e.code}\n{body}")
    except urllib.error.URLError as e:
        sys.exit(f"[错误] 网络不可达 {url}\n{e.reason}")


def upload_file(url: str, path: pathlib.Path) -> None:
    """
    上传原始字节到预签名地址。

    关键：必须用 http.client 而不是 urllib。
    urllib 只要请求带 body 就会自动加 Content-Type: application/x-www-form-urlencoded，
    而 OSS 预签名是按「空 Content-Type」算的，多这个头会直接 SignatureDoesNotMatch 403。
    也不加 Authorization —— 预签名 URL 自带凭证。
    """
    data = path.read_bytes()
    u = urllib.parse.urlparse(url)
    target = u.path + (f"?{u.query}" if u.query else "")
    conn = http.client.HTTPSConnection(u.hostname, u.port or 443, timeout=600)
    try:
        conn.request("PUT", target, body=data)
        resp = conn.getresponse()
        body = resp.read().decode("utf-8", errors="replace")
        if resp.status not in (200, 201, 204):
            sys.exit(f"[错误] 上传 {path.name} 失败 HTTP {resp.status}\n{body}")
        print(f"    上传完成 HTTP {resp.status}：{path.name}（{len(data)/1024/1024:.1f} MB）")
    finally:
        conn.close()


def download_zip(url: str, dest: pathlib.Path) -> None:
    """下载结果压缩包：优先系统 curl，失败再用 urllib。"""
    curl = shutil.which("curl")
    if curl:
        # 用 --config - 传 URL，避免签名 URL 出现在进程参数里
        proc = subprocess.run(
            [curl, "--location", "--fail", "--silent", "--show-error",
             "--max-time", "180", "--max-filesize", str(200 * 1024 * 1024),
             "--config", "-", "-o", str(dest)],
            input=f'url = "{url.replace(chr(92), chr(92)*2).replace(chr(34), chr(92)+chr(34))}"\n'.encode(),
            capture_output=True,
        )
        if proc.returncode == 0:
            print(f"    下载完成（curl）：{dest.name} {dest.stat().st_size/1024/1024:.1f} MB")
            return
        print(f"    curl 下载失败（exit={proc.returncode}），改用 urllib 重试")
    try:
        with urllib.request.urlopen(url, timeout=600) as resp:
            dest.write_bytes(resp.read())
        print(f"    下载完成（urllib）：{dest.name} {dest.stat().st_size/1024/1024:.1f} MB")
    except urllib.error.URLError as e:
        sys.exit(f"[错误] 下载结果失败：{e}")


def main() -> None:
    parser = argparse.ArgumentParser(description="MinerU 云端解析 PDF")
    parser.add_argument("pdfs", nargs="+", help="PDF 文件路径")
    parser.add_argument("--out", required=True, help="输出目录")
    parser.add_argument("--ocr", action="store_true", help="强制 OCR（扫描件才需要）")
    parser.add_argument("--interval", type=int, default=15, help="轮询间隔秒数（默认 15）")
    parser.add_argument("--timeout", type=int, default=2400, help="最长等待秒数（默认 2400）")
    args = parser.parse_args()

    token = read_token(TOKEN_FILE)
    out_dir = pathlib.Path(args.out).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    pdfs = [pathlib.Path(p).resolve() for p in args.pdfs]
    for p in pdfs:
        if not p.exists():
            sys.exit(f"[错误] 文件不存在：{p}")

    # data_id 用于在轮询结果里认领自己提交的文件
    data_ids = {p.name: f"erpitch-{i}" for i, p in enumerate(pdfs)}

    print(f"申请上传地址（{len(pdfs)} 个文件，model_version={MODEL_VERSION}）")
    payload = {
        "model_version": MODEL_VERSION,
        "files": [
            {"name": p.name, "data_id": data_ids[p.name], **({"is_ocr": True} if args.ocr else {})}
            for p in pdfs
        ],
    }
    resp = api("POST", f"{BASE}/file-urls/batch", token, payload)
    if resp.get("code") != 0:
        sys.exit(f"[错误] 申请上传地址失败：\n{json.dumps(resp, ensure_ascii=False, indent=2)}")

    batch_id = resp["data"]["batch_id"]
    urls = resp["data"]["file_urls"]
    print(f"    batch_id = {batch_id}")

    print("开始上传")
    for p, url in zip(pdfs, urls):
        upload_file(url, p)

    print("等待解析（MinerU 侧排队 + 解析）")
    started = time.time()
    done = {}
    while True:
        if time.time() - started > args.timeout:
            sys.exit(f"[错误] 等待超过 {args.timeout} 秒，batch_id={batch_id} 可手动续查。")
        r = api("GET", f"{BASE}/extract-results/batch/{batch_id}", token)
        if r.get("code") != 0:
            sys.exit(f"[错误] 查询状态失败：\n{json.dumps(r, ensure_ascii=False, indent=2)}")

        rows = r["data"].get("extract_result") or r["data"].get("extract_results") or []
        if isinstance(rows, dict):
            rows = [rows]
        by_id = {item.get("data_id"): item for item in rows if isinstance(item, dict)}

        states = []
        for name, did in data_ids.items():
            item = by_id.get(did)
            state = item.get("state") if item else "排队中"
            states.append(f"{name}={state}")
            if item and state == "done" and name not in done:
                done[name] = item.get("full_zip_url")
            elif item and state == "failed":
                sys.exit(f"[错误] {name} 解析失败：{item.get('err_msg')}")

        elapsed = int(time.time() - started)
        print(f"    [{elapsed:>4}s] " + " | ".join(states))
        if len(done) == len(pdfs):
            break
        time.sleep(args.interval)

    print("下载并解压结果")
    for name, zip_url in done.items():
        stem = pathlib.Path(name).stem
        target_dir = out_dir / stem
        target_dir.mkdir(parents=True, exist_ok=True)
        zip_path = out_dir / f"{stem}.zip"
        download_zip(zip_url, zip_path)
        with zipfile.ZipFile(zip_path) as zf:
            zf.extractall(target_dir)
        # MinerU 的结果里正文通常是 full.md
        md = target_dir / "full.md"
        if md.exists():
            final = target_dir / f"{stem}.md"
            md.rename(final)
            print(f"    完成：{final}")
        else:
            print(f"    完成：{target_dir}（未找到 full.md，目录内容如下）")
            for f in sorted(target_dir.rglob("*")):
                if f.is_file():
                    print(f"      {f.relative_to(target_dir)}")

    print("\n全部完成。输出目录：", out_dir)


if __name__ == "__main__":
    main()
