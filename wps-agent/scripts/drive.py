#!/usr/bin/env python3
"""列出团队盘（团队空间）与文件夹内容。

分享链接只能定位一个文件；批量下载或盘点时，先用本脚本从团队盘根目录逐层遍历：

  python3 scripts/drive.py drives                       # 列出密钥可见的团队盘
  python3 scripts/drive.py ls --drive 数字孪生           # 递归列出整个团队盘
  python3 scripts/drive.py ls --drive 3031258394 --folder-id 0 --depth 1
  python3 scripts/drive.py ls --link 'https://www.kdocs.cn/l/xxxx' --json tree.json

接口：
  GET /v7/doclibs                                        团队盘列表（含 group/user_role）
  GET /v7/drives/{drive_id}/files/{parent_id}/children   目录成员，page_token 分页

只返回当前 Agent 助理有权限看到的团队盘；没有列目录能力时多为助理授权范围问题，
不是密钥失效（密钥失效会在换票阶段报错）。
"""
from __future__ import annotations

import argparse
import collections
import json
import sys
from pathlib import Path

import _wps


PAGE_SIZE = 50


def _pages(path, timeout, operation):
    """按 next_page_token 翻完所有页；令牌重复时停止，避免服务端异常导致死循环。"""
    items: list[dict] = []
    token = None
    seen: set[str] = set()
    while True:
        query = {"page_size": PAGE_SIZE}
        if token:
            query["page_token"] = token
        data = _wps.client.api("GET", path, timeout=timeout, query=query, operation=operation)
        items.extend(item for item in (data.get("items") or []) if isinstance(item, dict))
        token = data.get("next_page_token")
        if not token or token in seen:
            return items
        seen.add(token)


def list_drives(timeout: int = 60) -> list[dict]:
    """当前密钥可见的团队盘。"""
    items = _pages("/v7/doclibs", timeout, "列出团队盘")
    drives = []
    for item in items:
        drive = item.get("drive") if isinstance(item.get("drive"), dict) else {}
        group = item.get("group") if isinstance(item.get("group"), dict) else {}
        drive_id = str(drive.get("id") or "")
        if not drive_id:
            continue
        drives.append({
            "id": drive_id,
            "name": drive.get("name") or group.get("name") or "",
            "allotee_type": drive.get("allotee_type") or "",
            "group_id": str(group.get("id") or drive.get("allotee_id") or ""),
            "group_name": group.get("name") or "",
            "role": item.get("user_role"),
        })
    return drives


def resolve_drive(value: str, timeout: int = 60) -> dict:
    """按团队盘 ID 或名称定位；名称重名时要求改用 ID。"""
    drives = list_drives(timeout)
    value = value.strip()
    for drive in drives:
        if drive["id"] == value:
            return drive
    matched = [drive for drive in drives if drive["name"] == value]
    if len(matched) == 1:
        return matched[0]
    names = "、".join(f"{d['name']}({d['id']})" for d in drives) or "（无）"
    if matched:
        raise ValueError(f"有 {len(matched)} 个同名团队盘「{value}」，请改用 ID：" + "、".join(d["id"] for d in matched))
    raise ValueError(f"未找到团队盘「{value}」。可见的团队盘：{names}")


def list_children(drive_id: str, parent_id: str, timeout: int = 60) -> list[dict]:
    """列出一个文件夹的直接成员（文件夹和文件），自动翻页。"""
    path = f"/v7/drives/{_wps.segment(drive_id)}/files/{_wps.segment(parent_id)}/children"
    return _pages(path, timeout, "列出文件夹")


def _node(item: dict, path: list[str]) -> dict:
    name = str(item.get("name") or "")
    kind = str(item.get("type") or "")
    node = {
        "id": str(item.get("id") or ""),
        "name": name,
        "type": kind or "file",
        "size": item.get("size") if isinstance(item.get("size"), int) else None,
        "mtime": item.get("mtime"),
        "parent_id": str(item.get("parent_id") or ""),
        "path": [*path, name],
    }
    return node


def walk(drive_id: str, parent_id: str, timeout: int = 60, *, depth: int | None = None,
         prefix: list[str] | None = None) -> list[dict]:
    """递归列出目录树。depth=1 只列当前层，None 表示不限层数。"""
    nodes: list[dict] = []
    for item in list_children(drive_id, parent_id, timeout):
        node = _node(item, prefix or [])
        if node["type"] == "folder" and (depth is None or depth > 1):
            node["children"] = walk(drive_id, node["id"], timeout,
                                    depth=None if depth is None else depth - 1,
                                    prefix=node["path"])
        elif node["type"] == "folder":
            node["children"] = []
        nodes.append(node)
    return nodes


def iter_files(nodes: list[dict]):
    """把目录树展平成文件节点。"""
    for node in nodes:
        if node["type"] == "folder":
            yield from iter_files(node.get("children") or [])
        else:
            yield node


def print_tree(nodes: list[dict], out=sys.stdout) -> None:
    def show(items, level):
        for node in items:
            pad = "  " * level
            if node["type"] == "folder":
                children = node.get("children") or []
                print(f"{pad}[目录] {node['name']}  ({len(children)} 项)  id={node['id']}", file=out)
                show(children, level + 1)
            else:
                size = node.get("size")
                size_text = f"{size} B" if isinstance(size, int) else "-"
                print(f"{pad}- {node['name']}  ({size_text})  id={node['id']}", file=out)
    show(nodes, 0)


def summarize(nodes: list[dict]) -> dict:
    files = list(iter_files(nodes))
    folders = 0
    stack = list(nodes)
    while stack:
        node = stack.pop()
        if node["type"] == "folder":
            folders += 1
            stack.extend(node.get("children") or [])
    kinds = collections.Counter()
    total = 0
    for node in files:
        suffix = Path(node["name"]).suffix.lower()
        kinds[suffix or "(无扩展名)"] += 1
        total += node.get("size") or 0
    return {"folders": folders, "files": len(files), "bytes": total, "kinds": dict(kinds)}


def main() -> None:
    parser = argparse.ArgumentParser(description="列出 WPS 团队盘与文件夹内容")
    sub = parser.add_subparsers(dest="action", required=True)

    p_drives = sub.add_parser("drives", help="列出当前密钥可见的团队盘")
    p_drives.add_argument("--json", type=Path, help="把团队盘列表写入 JSON 文件")
    p_drives.add_argument("--timeout", type=int, default=60)

    p_ls = sub.add_parser("ls", help="列出文件夹内容（可递归）")
    target = p_ls.add_mutually_exclusive_group(required=True)
    target.add_argument("--drive", help="团队盘 ID 或名称")
    target.add_argument("--link", help="文件夹或文件的 WPS 分享链接")
    p_ls.add_argument("--folder-id", default="0", help="起始文件夹 ID，默认根目录 0")
    p_ls.add_argument("--depth", type=int, default=None,
                      help="只看前几层（1 为只列当前层）；默认不限")
    p_ls.add_argument("--json", type=Path, help="把目录树写入 JSON 文件")
    p_ls.add_argument("--quiet", action="store_true", help="不打印目录树，只输出汇总")
    p_ls.add_argument("--timeout", type=int, default=60)

    args = parser.parse_args()

    if args.action == "drives":
        drives = list_drives(args.timeout)
        for drive in drives:
            print(f"{drive['id']}\t{drive['name']}\t{drive['allotee_type']}\t{drive['role'] or '-'}")
        if not drives:
            print("（没有可见的团队盘）", file=sys.stderr)
        if args.json:
            args.json.write_text(json.dumps(drives, ensure_ascii=False, indent=1), encoding="utf-8")
        return

    if args.depth is not None and args.depth < 1:
        parser.error("--depth 至少为 1")
    if args.link:
        meta = _wps.resolve_link(args.link, args.timeout)
        drive_id, folder_id = str(meta["drive_id"]), str(meta["file_id"])
        if args.folder_id != "0":
            parser.error("--link 已指定起点文件夹，不能再加 --folder-id")
    else:
        drive = resolve_drive(args.drive, args.timeout)
        drive_id, folder_id = drive["id"], args.folder_id

    nodes = walk(drive_id, folder_id, args.timeout, depth=args.depth)
    if not args.quiet:
        print_tree(nodes)
        stats = summarize(nodes)
        kinds = "、".join(f"{k} {v}" for k, v in sorted(stats["kinds"].items(), key=lambda kv: -kv[1]))
        print(f"\n目录 {stats['folders']} 个，文件 {stats['files']} 个，合计 {stats['bytes'] / 1e6:.1f} MB"
              + (f"；类型：{kinds}" if kinds else ""))
    if args.json:
        args.json.write_text(json.dumps(nodes, ensure_ascii=False, indent=1), encoding="utf-8")


if __name__ == "__main__":
    _wps.use_utf8_stdio()
    _wps.run(main)
