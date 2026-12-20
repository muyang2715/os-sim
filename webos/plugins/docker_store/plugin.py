from __future__ import annotations

import json
import os
import re
import shlex
import subprocess
from pathlib import Path
from typing import Any, Dict, List, Optional

from fastapi import APIRouter, HTTPException
from pydantic import BaseModel

router = APIRouter()

PLUGINS_ROOT = Path(__file__).resolve().parent.parent
DOCKER_HOST = os.getenv("OS_SIM_SWAP_HOST", "192.168.1.158")
DOCKER_SSH_USER = os.getenv("OS_SIM_DOCKER_USER", "root")

NAME_RE = re.compile(r"^[a-zA-Z0-9][a-zA-Z0-9_.-]{0,63}$")
IMAGE_RE = re.compile(r"^[a-zA-Z0-9][a-zA-Z0-9_./:-]{1,127}$")
PID_RE = re.compile(r"^[a-z][a-z0-9_]{1,31}$")

CATALOG: List[Dict[str, Any]] = [
    {
        "id": "openlist",
        "name": "OpenList 网盘挂载",
        "category": "存储",
        "image": "openlistteam/openlist:latest",
        "port": 5244,
        "cport": 5244,
        "volume": "/mnt/data/docker_data/openlist:/opt/openlist/data",
        "desc": "把阿里云盘、夸克、WebDAV、本地 128G 统一挂载为私人网盘。",
    },
    {
        "id": "gopeed",
        "name": "Gopeed 高速下载器",
        "category": "下载",
        "image": "liwei2633/gopeed:latest",
        "port": 9999,
        "cport": 9999,
        "volume": "/mnt/data/downloads:/app/Download",
        "desc": "轻量原生多协议下载器，支持 HTTP / BitTorrent / Magnet 离线下载到 128G 盘。",
    },
    {
        "id": "memos",
        "name": "Memos 轻笔记",
        "category": "效率",
        "image": "neosmemo/memos:0.22.5",
        "port": 5230,
        "cport": 5230,
        "volume": "/mnt/data/docker_data/memos:/var/opt/memos",
        "desc": "极简隐私自托管卡片笔记（支持 Markdown、标签与碎片灵感记录）。",
    },
    {
        "id": "openspeedtest",
        "name": "OpenSpeedTest 测速",
        "category": "网络",
        "image": "openspeedtest/latest",
        "port": 3000,
        "cport": 3000,
        "volume": "",
        "desc": "局域网 HTML5 吞吐量测速服务，实测手机/电脑到玩客云的真实带宽。",
    },
    {
        "id": "navidrome",
        "name": "Navidrome 私人音乐库",
        "category": "影音",
        "image": "deluan/navidrome:latest",
        "port": 4533,
        "cport": 4533,
        "volume": "/mnt/data/music:/music:ro",
        "desc": "超轻量个人音乐流媒体服务器，兼容 Subsonic/音流客户端，1GB 内存流畅跑。",
    },
    {
        "id": "uptime-kuma",
        "name": "Uptime Kuma 监控",
        "category": "运维",
        "image": "louislam/uptime-kuma:1",
        "port": 3001,
        "cport": 3001,
        "volume": "/mnt/data/docker_data/uptime-kuma:/app/data",
        "desc": "高颜值自托管服务监控面板，实时监测路由器、云主机与个人网站在线率。",
    },
    {
        "id": "nginx-site",
        "name": "Nginx 个人静态站",
        "category": "开发",
        "image": "nginx:alpine",
        "port": 8090,
        "cport": 80,
        "volume": "/mnt/data/www:/usr/share/nginx/html",
        "desc": "仅 40MB 的极简 Web 服务器，放 HTML 到 128G 盘即可托管静态博客/简历。",
    },
]


class DeployRequest(BaseModel):
    name: str
    image: str
    host_port: int
    container_port: int
    volume: str = ""


class ContainerAction(BaseModel):
    name: str
    action: str  # start | stop | restart | rm


class ScaffoldRequest(BaseModel):
    id: str
    name: str
    icon: str = "⚡"
    description: str = "我的 MuyokOS 自定义插件"


def _run_docker(remote_cmd: str, timeout: int = 25) -> Dict[str, Any]:
    """Run docker command on OneCloud via SSH key, or locally if host is localhost."""
    use_ssh = bool(DOCKER_HOST and DOCKER_HOST not in ("127.0.0.1", "localhost"))
    if use_ssh:
        cmd = [
            "ssh",
            "-o", "BatchMode=yes",
            "-o", "ConnectTimeout=4",
            "-o", "StrictHostKeyChecking=no",
            f"{DOCKER_SSH_USER}@{DOCKER_HOST}",
            remote_cmd,
        ]
    else:
        cmd = ["sh", "-c", remote_cmd]
    try:
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
        return {
            "ok": res.returncode == 0,
            "code": res.returncode,
            "stdout": res.stdout.strip(),
            "stderr": res.stderr.strip(),
            "host": DOCKER_HOST if use_ssh else "127.0.0.1",
        }
    except subprocess.TimeoutExpired:
        return {"ok": False, "code": -1, "stdout": "", "stderr": "命令执行超时（镜像拉取较大时可稍后刷新容器列表）", "host": DOCKER_HOST}
    except Exception as exc:
        return {"ok": False, "code": -1, "stdout": "", "stderr": str(exc), "host": DOCKER_HOST}


@router.get("/catalog")
async def get_catalog():
    ps = _run_docker("docker ps -a --format '{{.Names}}|{{.Image}}|{{.Status}}|{{.Ports}}'", timeout=18)
    containers: List[Dict[str, Any]] = []
    by_name: Dict[str, Dict[str, Any]] = {}
    if ps["ok"] and ps["stdout"]:
        for line in ps["stdout"].splitlines():
            parts = line.split("|")
            if len(parts) < 4:
                continue
            item = {
                "name": parts[0],
                "image": parts[1],
                "status": parts[2],
                "ports": parts[3],
                "running": parts[2].lower().startswith("up"),
            }
            containers.append(item)
            by_name[parts[0].lower()] = item

    return {
        "ok": ps["ok"],
        "host": ps["host"],
        "error": "" if ps["ok"] else ps["stderr"],
        "catalog": CATALOG,
        "containers": containers,
        "installed_map": by_name,
    }


@router.post("/deploy")
async def deploy_container(req: DeployRequest):
    if not NAME_RE.match(req.name):
        raise HTTPException(status_code=400, detail="容器名仅允许字母、数字、下划线、短横线")
    if not IMAGE_RE.match(req.image):
        raise HTTPException(status_code=400, detail="镜像名格式不合法")
    if not (1 <= req.host_port <= 65535 and 1 <= req.container_port <= 65535):
        raise HTTPException(status_code=400, detail="端口号必须在 1~65535 之间")

    vol_flag = ""
    if req.volume.strip():
        v = req.volume.strip()
        if not re.match(r"^/[a-zA-Z0-9_./:-]+$", v):
            raise HTTPException(status_code=400, detail="卷挂载路径不合法")
        host_dir = v.split(":")[0]
        vol_flag = f"mkdir -p {shlex.quote(host_dir)} && "
        vol_arg = f"-v {shlex.quote(v)}"
    else:
        vol_arg = ""

    # Run in background if image needs pulling so UI responds smoothly, or pull+run
    docker_cmd = (
        f"{vol_flag}"
        f"docker rm -f {shlex.quote(req.name)} >/dev/null 2>&1 || true; "
        f"nohup sh -c 'docker run -d --name {shlex.quote(req.name)} --restart unless-stopped "
        f"-p {req.host_port}:{req.container_port} {vol_arg} {shlex.quote(req.image)}' "
        f">/tmp/docker_deploy_{shlex.quote(req.name)}.log 2>&1 &"
    )
    res = _run_docker(docker_cmd, timeout=10)
    if not res["ok"]:
        raise HTTPException(status_code=500, detail=res["stderr"] or "部署指令下发失败")
    return {
        "ok": True,
        "name": req.name,
        "host": res["host"],
        "url": f"http://{res['host']}:{req.host_port}",
        "message": f"已在 {res['host']} 后台启动拉取与部署 {req.name}，请 10~30 秒后刷新容器列表。",
    }


@router.post("/action")
async def container_action(req: ContainerAction):
    if not NAME_RE.match(req.name):
        raise HTTPException(status_code=400, detail="容器名不合法")
    if req.action not in ("start", "stop", "restart", "rm"):
        raise HTTPException(status_code=400, detail="不支持的操作")
    sub = "rm -f" if req.action == "rm" else req.action
    res = _run_docker(f"docker {sub} {shlex.quote(req.name)}", timeout=15)
    if not res["ok"]:
        raise HTTPException(status_code=500, detail=res["stderr"] or "操作失败")
    return {"ok": True, "name": req.name, "action": req.action}


@router.get("/logs")
async def container_logs(name: str):
    if not NAME_RE.match(name):
        raise HTTPException(status_code=400, detail="容器名不合法")
    res = _run_docker(f"docker logs --tail 60 {shlex.quote(name)} 2>&1", timeout=10)
    return {"ok": res["ok"], "logs": res["stdout"] or res["stderr"] or "(暂无日志)"}


@router.post("/scaffold")
async def create_plugin_scaffold(req: ScaffoldRequest):
    if not PID_RE.match(req.id):
        raise HTTPException(status_code=400, detail="插件 ID 需为小写字母开头，2~32 位字母/数字/下划线")
    target = PLUGINS_ROOT / req.id
    if target.exists():
        raise HTTPException(status_code=409, detail=f"插件目录 {req.id} 已存在")
    target.mkdir(parents=True, exist_ok=False)
    manifest = {
        "id": req.id,
        "name": req.name.strip() or req.id,
        "icon": req.icon.strip() or "⚡",
        "description": req.description.strip() or "自定义插件",
        "entry": "index.html",
        "width": 680,
        "height": 460,
    }
    (target / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8" />
<style>
  body {{ margin:0; padding:20px; background:#16171a; color:#eceef2; font-family:-apple-system,BlinkMacSystemFont,"PingFang SC",sans-serif; }}
  .card {{ background:#1e2025; border:1px solid rgba(255,255,255,0.09); border-radius:10px; padding:16px; }}
</style>
</head>
<body>
  <div class="card">
    <h3 style="margin-top:0;">{manifest['icon']} {manifest['name']}</h3>
    <p style="color:#a1a7b3;font-size:13px;">{manifest['description']}</p>
    <p style="color:#6e7582;font-size:12px;">编辑 <code>webos/plugins/{req.id}/index.html</code> 即可自由定制你的应用！</p>
  </div>
</body>
</html>
"""
    (target / "index.html").write_text(html, encoding="utf-8")
    return {"ok": True, "id": req.id, "path": f"webos/plugins/{req.id}/"}
