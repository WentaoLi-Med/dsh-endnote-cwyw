# dsh-endnote-cwyw

让 DeepSeek Harness（DSH）直接使用你电脑上的 **EndNote**：检索本地文献库，把题录作为**活引文**插入 Word，并调用 EndNote 的 Cite While You Write（CWYW）自动格式化出编号与文末文献表。

> 定位：补上现有 DSH/EndNote 插件缺的那一步——不只是“读库”，而是把**可更新**的 EndNote 引文真正写进 Word，并让 EndNote 自己渲染。

## 能力

- `endnote_refresh`：读取 EndNote 库（`.Data/sdb/sdb.eni`）建本地索引，只读、不锁库；
- `endnote_search` / `endnote_get`：按标题、作者、期刊、关键词、摘要、DOI、年份检索；
- `endnote_cite`：在正文写 EndNote 临时引文 `{作者, 年份 #记录号}`，再运行 `ENFormatBibliography` 让 CWYW 把它转成带结果区的 `ADDIN EN.CITE` 活引文域，同时生成文末文献表；
- `endnote_docs`：列出 Word 已打开的文档；
- `endnote_format`：手动重跑格式化（通常插入时已自动完成）；
- `endnote_status`：后端、库路径、索引条数、Word 状态。

## 两种后端

| 后端 | 场景 | 配置 |
|---|---|---|
| `local` | DSH 与 Word、EndNote 装在同一台 Windows（DSH 桌面版） | 默认自动选，无需 SSH |
| `ssh` | DSH 跑在 Linux/macOS/服务器，Word 在另一台 Windows | 填 `ssh.host` 等；Windows 需开 OpenSSH Server |

Linux 没有 EndNote 和 Word（两家都没有 Linux 版），所以 Linux 上的 DSH 只能用 `ssh` 后端连一台 Windows 机器。**macOS 暂未支持**（EndNote for Mac 的自动化接口不同，后续再说）。

## 环境要求

- EndNote 21 或更新（CWYW 模板 `EndNote Cwyw.dotm` 随安装包提供）；
- Microsoft Word（Windows）；
- DSH `>= 0.2.2-rc.2`（插件随 DSH 使用其自带 Node 24，无需 Python）。

## 安装

```bash
dsh plugin --profile <你的 profile> add dsh-endnote-cwyw
```

或在 DSH 侧栏「插件」页里添加本包。装完重启 profile。

## 配置

```yaml
- id: dsh-endnote-cwyw
  config:
    backend: auto                     # auto | local | ssh
    library:
      dataPath: ''                    # 例：C:\Users\你\Documents\My EndNote Library.Data
                                      # 留空则自动发现：先读 EndNote 自己的「最近使用的库」列表
                                      # （与库放在哪个盘、是否 OneDrive 都无关），
                                      # 再扫系统「文档」文件夹（自动跟随 OneDrive/文件夹重定向）
    ssh:                              # backend=ssh 时必填
      host: 192.168.1.10
      port: 22
      user: yourname
      keyPath: ''                     # 私钥路径；留空用 ssh-agent
      knownHosts: ''
      extraArgs: []
    word:
      cwywTemplate: 'C:\Program Files\Common Files\ResearchSoft\Cwyw\21\EndNote Cwyw.dotm'
      autoFormat: true                # 插入后自动跑 ENFormatBibliography
```

## 使用

新会话里直接说：

> 刷新 EndNote 库，搜一下 Dravet，然后把那条插到当前 Word 文档末尾

模型会依次调用 `endnote_refresh` → `endnote_search` → `endnote_cite`。插入完成后，Word 里按当前输出样式出现编号或作者年（例如数字样式的 `[1]`），文末自动生成对应文献表。

## 使用须知

踩过的坑都记在 [docs/使用须知.md](https://github.com/WentaoLi-Med/dsh-endnote-cwyw/blob/main/docs/使用须知.md)：EndNote 同时开着多个库、Word 先于 EndNote 启动、Word 被脚本拉起导致格式化宏空转、`{Author, Year #N}` 不转编号、重复格式化等，症状 → 原因 → 做法一条条对应。

## 已知限制

- 先启动 EndNote、打开目标库，再启动 Word（CWYW 的连接在 Word 启动时建立）。
- EndNote 里**只保留目标库一个库窗口**（其它库用 File → Close Library 关掉）；开着多个库时 CWYW 会反复弹 “Select a Reference Library”，临时引文也匹配不上。

- 只能操作**已经打开**的 Word 文档；格式化时 EndNote 需在运行且库已打开。
- 引文是 EndNote 自己建的域，所以之后在 Word 里反复「Update Citations and Bibliography」（或再跑 `endnote_format`）是安全的，不会重复编号；这条路径 2026-12-03 实测三次格式化结果一致。
- `ssh` 后端会在 Windows 上建一个名为 `DSH-ENDNOTE-CWYW` 的计划任务（交互会话），用于跨 session 调 Word COM；不需要时可手动删除。
- 临时引文按 `#记录号` 匹配 **EndNote 当前打开的库**：库必须和配置里的 `library.dataPath` 一致，否则 CWYW 会停在“Select Matching Reference”等对话框上，转不出引文（`endnote_status` 会返回 EndNote 窗口标题，可用来核对；`endnote_cite` 遇到库不一致会直接给出提示）。
- macOS 未支持；Linux 只能通过 `ssh` 后端使用。

## 隐私

- EndNote 库快照与索引只落在本机 `$DSH_HOME/storages/dsh-endnote-cwyw/`；
- 除你与模型的正常对话外，插件不向外发送任何数据；
- 所有写操作只发生在 Word 文档与 EndNote 库里，插件不删改库。

## 许可

MIT
