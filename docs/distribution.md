# Windows 分发与 WPS 原生入口

## 当前桌面交付（1.0.0）

客户入口统一为无控制台窗口的管理 exe。豆包独立版使用 `OfficeBridge-Doubao.exe`（47631），标准版使用 `OfficeBridge.exe`（47632，仅 Codex / WorkBuddy）。双击管理安装、启动、停止和卸载，管理窗口关闭后后台继续工作。安装窗口可选择登录 Windows 时自动启动后台。安装在当前用户 LocalAppData，不修改 WPS 安装目录。

- 构建豆包版：`npm run package:desktop:doubao`。
- 发布豆包版：推送与 `package.json` 版本一致的 `v` 标签。Windows CI 构建并验证 EXE，将 EXE、SHA-256 校验文件和第三方许可发布到 GitHub Release。
- 构建标准版：`npm run package:desktop`。
- 两版隔离生命周期检查：`npm run test:exe -- --desktop --both --versioned`。
- `package:win` 默认构建桌面标准版；开发/历史便携构建须显式传 `--legacy`，旧快速规划及 MCP 试验参数继续保留为开发入口。
- 桌面版 EXE 内嵌办公桥图标，支持 16–256 像素。在注入 SEA 运行资源前写入图标，独立检查同时校验 EXE 内的图标及生命周期。

管理界面使用 Windows 自带 PowerShell / .NET Windows Forms，后台与资源由 exe 内嵌，无需外部 Node.js。用户只操作 exe，不需要手工执行脚本；后台与辅助进程隐藏运行。企业禁用 PowerShell 的环境需要另行适配。本测试版无代码签名。

安装使用 WPS 自带 58890 发布接口，该端口属于 WPS，未改变。办公桥运行端口已独立，不能把两者混为一谈。卸载调用 WPS 官方 disable 操作并回读，可能保留一条禁用的登记记录，但不再加载本产品。已运行的 WPS 页面需要重新打开。

卸载只处理本安装拥有的后台、启动项及程序文件；未知文件和用户数据保留。若正在运行安装目录中的管理程序，最后的 exe 文件在窗口退出后由隐藏清理进程删除。旧便携版、旧 XLL 不属于新安装，需从旧入口移除，不能按进程名批量结束。流程与验证边界见 [桌面生命周期](desktop-lifecycle.md)。

## 历史便携与原生 XLL 交付

以下是旧入口的历史说明，不是当前客户安装步骤。

## 交付范围

快速规划测试版 `0.12.13-fast.4` 提供 `OfficeBridge-fast.exe`，构建使用 `npm run package:win -- --versioned --fast`，验证使用 `npm run test:exe -- --versioned --fast`。运行时先退出旧后台。订单由豆包结合真实表格示例判断，本地提供候选和格式继承，模型确认或修正后生成待应用方案。具体完成规则和验证边界见 `docs/releases/v0.12.13-fast.4.md`。

原生 MCP 试验分支版本为 `0.12.11-mcp.4`，专用 `OfficeBridge-mcp.exe` 双击即启用。通过 `npm run package:win -- --versioned --mcp` 构建，`npm run test:exe -- --versioned --mcp` 验证。侧栏支持读取豆包当前账号的可选模型和推理强度档位，并用所选参数新建对话。试验构建使用版本目录，0.12.10 的 WPS 安装包保留为回退基线。此分支未发布 Release。

当前本地测试版本 0.12.10 提供 WPS 原生入口包、独立 exe 和 npm 三个入口。独立 `OfficeBridge.exe` 内置 Node.js、桥接代码和 WPS 静态资源，无需安装 Node.js、npm 或下载源码。开发者继续使用 `npm run dev`，也可 `npm run build` 后 `npm start`。

这些入口使用同一份服务和端口（默认 4318）。exe 默认打开 WPS 安装页面，窗口提示保持运行；关闭窗口或 Ctrl+C 停止服务。加载项安装仍由用户在页面点击完成，不自动修改 WPS 配置。此版是带控制台的便携程序，不是安装向导或托盘程序。

重复启动时，只有健康检查确认该端口已运行兼容的 OfficeBridge 服务，才复用现有服务并退出新进程；其他端口冲突清楚报错，不停止已有进程，不自动换端口，避免已安装加载项地址失效。

## WPS 原生入口包

产物为 `release/wps/OfficeBridge-WPS-0.12.10.zip`，构建目录为 `release/wps/0.12.10/WPS/`：

```text
WPS/
  OfficeBridgeWPS.xll
  OfficeBridgeService.exe
  THIRD-PARTY-NOTICES.txt
  使用说明.txt
```

用户先完整解压，再在 WPS 表格的 **工具 → 加载项 → 浏览** 选择 `OfficeBridgeWPS.xll`，无需单独打开 exe 或脚本；同目录后台必须保留。如 WPS 提示信任并安装，由用户确认。该原生包匹配本次验证的 Windows x64 与 32 位 WPS 表格。

XLL 在 WPS 内运行本机引导线程，监听 `127.0.0.1:43192`。完整后台单独运行于 `127.0.0.1:4318`：启动前核验同目录固定文件的 SHA-256，用普通 `CreateProcessW` 创建 `OfficeBridgeService.exe`，不经 `OAAssist.ShellExecute`、命令解释器或其他进程代理。参数固定，不从表格或 Agent 回复接收可执行路径。健康检查确认服务身份和协议后才打开完整对话侧栏，表格仍由 WPS 执行器操作。

兼容后台已运行时可复用；端口被其他服务占用、文件缺失/不匹配或系统拒绝创建进程时，显示真实阶段和错误码，不自动重试。停止等待不代表已经启动的独立后台会退出，关闭 WPS 也不保证退出；使用期间保留整个版本目录。

原生包后台以 Windows GUI 子系统运行，内嵌与独立 exe 相同的完整桥接功能和资源。构建只改变副本的 PE 子系统字段，并以修改后的文件计算哈希；不覆盖原独立 exe。每个版本输出到独立目录，不覆盖当前加载的旧 XLL 或运行中的后台。新版本目录隔离不等于会话或服务自动升级，已有服务是否复用仍按健康检查判断。

## 打包约定

当前豆包版从 [GitHub Releases](https://github.com/wjianglong001/OfficeBridge/releases/latest) 下载。历史原生 XLL 可通过 `npm run package:wps` 在本地构建，产物保存在 `release/wps/`，ZIP 内入口为 `WPS/OfficeBridgeWPS.xll`。Microsoft Excel 宿主适配计划独立分发。

使用 Node.js 官方 Single Executable Application（SEA）、esbuild 和 postject。在 Windows x64、Node.js 24 LTS 上运行 `npm ci`、`npm run package:win`，生成 `release/OfficeBridge.exe` 和 SHA-256 校验文件。只打包列出的加载项资源，不能包含工作区、用户数据、Agent 配置或凭证。

旧服务仍运行时可执行 `npm run package:win -- --versioned`，输出到 `release/<package.json 版本>/`，不覆盖旧 exe；使用 `npm run test:exe -- --versioned` 验证对应版本。执行器脚本及生成的同源 Worker 必须内嵌，离开源码目录仍可使用；打包不会停止或替换旧进程。

exe 的 Agent 临时工作目录放在 `%LOCALAPPDATA%\OfficeBridge\agent-workspace`，不依赖 exe 所在目录或启动目录可写；npm 默认继续使用项目 `.officebridge/agent-workspace`。可用 `OFFICEBRIDGE_DATA_DIR` 覆盖。WPS、Codex 等外部应用仍需用户自行安装和登录。

支持 `--no-open` 禁止自动打开浏览器、`--open` 显式打开浏览器、`--port <端口>` 覆盖环境变量端口，以及 `--help`。端口更改后需在新地址重新安装加载项。

0.12.2 起豆包连接准备集成于 WPS 侧栏，不再分发 `启用豆包连接.cmd`。用户选择豆包时自动检查并在未运行时启动；需要重启正在运行的豆包时由侧栏确认，再自动重启和连接。单文件 exe 与 npm 入口共用同一实现，不依赖额外脚本或修改客户端配置。详细行为见 [豆包适配](doubao.md)。

生成完整原生入口包：

```powershell
npm run package:wps
npm run test:wps-package
```

`package:wps` 先生成完整 exe，再调用 `scripts/package-wps-native.mjs`。直接调用该脚本要求已有 `release/OfficeBridge.exe`；编译器可用 `--zig <zig.exe>` 指定，默认查找项目内 Zig 0.13 工具目录。ZIP 只打包上述四个文件，不扫入输出目录中的其他文件；后台及 cJSON 的许可证随包提供并内嵌 XLL。构建不加载 WPS、重启已有服务或发送模型请求。

## GitHub Release

更新 `package.json`、`package-lock.json` 版本和安装说明，并新增 `docs/releases/v<版本>.md`。提交源码后推送同版本标签（例如 `v0.12.9`），`.github/workflows/release.yml` 会在 Windows 上执行项目检查、exe 打包与独立运行检查，再用校验过的 Zig 0.13.0 构建 WPS 包并验证。全部通过后发布 ZIP 与 `SHA256SUMS.txt`；失败时不会发布 Release。发布流程不调用真实 Agent。

GitHub 自动附加的 Source code 压缩包仅用于开发；安装时下载 `OfficeBridge-WPS-<版本>.zip`。校验文件记录发行 ZIP 的 SHA-256，不包含用户配置、工作簿或构建时的临时认证信息。

## 验收

原生最小验证的侧栏和真实选区读取已由用户确认，历史过程见 [验证记录](../experiments/xll-bootstrap/RESULTS.md)。这不代表完整后台、Agent 和实际写入已经通过。

- 独立 exe / GUI 后台检查覆盖项目外中文路径、无外部 Node.js、内嵌资源和 API 认证；不请求真实模型。
- 原生 API 的独立宿主和本机替身检查与 WPS 实机检查分开报告。
- 当前排查中直接启动的 4318 后台属于开发诊断，不能算作 WPS 自动启动成功。复用已运行的兼容服务同样不能代替冷启动验收。
- 完整包仍需实际从 WPS 加载、确认安装、启动后台、打开完整侧栏，以及使用真实 Agent 预览/应用的验收。
- 打包和结构检查不等于实际处理结果验证。本构建未配置代码签名；系统拒绝时保留错误，不承诺签名或换入口即可解决。

参考：[Node.js SEA](https://nodejs.org/download/release/v24.13.1/docs/api/single-executable-applications.html)。
