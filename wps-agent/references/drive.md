# 团队盘与目录

`wps-agent` 的其余脚本只认分享链接或文件 ID；盘点、批量下载整个团队盘或文件夹时，先用 `drive.py` 遍历目录。以下示例在 skill 目录运行，把大写占位符替换为实际值。

```sh
python3 scripts/drive.py drives
python3 scripts/drive.py ls --drive 数字孪生
python3 scripts/drive.py ls --drive 数字孪生 --depth 2 --json /tmp/tree.json
python3 scripts/drive.py ls --link 'https://plus.wps.cn/fab/ent/fl/FOLDER_LINK_ID'
```

接口是 V7 的 `GET /v7/doclibs`（密钥可见的团队盘，返回 `drive.id`、`drive.name`、`group`、`user_role`）和 `GET /v7/drives/{drive_id}/files/{parent_id}/children`（目录成员，`type` 为 `folder` 或 `file`，用 `next_page_token` 分页）。`--drive` 接受盘 ID 或名称，重名时要求改用 ID；`--folder-id` 默认 `0`（根目录）。

只返回当前 Agent 助理有权限看到的团队盘。没有列目录能力通常是助理授权范围问题，不是密钥失效——密钥失效在换票阶段就会报错。`--link` 可用分享链接定位起点文件夹：企业团队盘的文件夹链接形如 `https://plus.wps.cn/fab/ent/fl/<id>`，文件链接仍是 `https://www.kdocs.cn/l/<id>`，脚本会把它们解析成 `drive_id` 与文件夹 ID。

`--json` 写出 `id/name/type/size/mtime/parent_id/path/children` 的目录树，文件节点的 `path` 是从起点算起的名称数组；末尾汇总目录数、文件数、总大小和扩展名分布。只看一层用 `--depth 1`，`--quiet` 只抑制目录树输出。

## 批量下载与导出

按目录树逐项处理，本地目录结构与云端保持一致：

- 智能文档 `.otl`：`otl_fetch.py` 抓取模型与图片，再用 `otl_docx.py` 导出 Word，见[智能文档](airpage.md#导出为-word)；
- `.docx`、`.xlsx`、`.pptx`、`.pdf`：`file_fetch.py --file-id ID --drive-id DRIVE --out DIR --original-only` 下载原件，脚本会核对云端 SHA-1；
- 在线表格 `.xlsx`/`.ksheet` 需要单元格值和公式时走 `sheets.py`；`.dbt` 走 `dbsheet.py`。

批量任务先把清单落盘（`--json tree.json`），再逐个文件抓取、转换并校验；单个失败项单独重试，不要把整份目录树一次读进上下文。
