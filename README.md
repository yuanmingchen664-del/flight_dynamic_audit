# 航班动态维护督查工具

本工具读取航班动态 Excel 表，按规则分类输出检查结果，支持 `.xls` 和 `.xlsx` 文件，可在 macOS 和 Windows 上运行。

## 检查规则

所有检查先排除以下航班：

- `性质` 为 `滑回`、`训练`
- `取消` 列有标识
- `备降` 列有标识，包括备降、返航及对应编码标识

1. `晚关舱门` 列出现 `***`：输出到 `晚关舱未录入原因`。
2. `起飞站` 为 `天府` 或 `双流`：`通知上客`、`开始上客`、`关客舱门`、`关货舱门` 必须填写，缺失则输出到 `始发关键时间缺失`。
3. 所有航班：`关客舱门`、`推出`、`滑出`、`滑入`、`开客舱门` 必须填写，缺失则输出到 `通用关键时间缺失`。
4. `航班延误` 列标注了 `延误`，且满足以下任一条件：输出到 `临界延误航班`，并输出 `备注` 列内容；备注为空时输出 `无备注`。
   - 落地临界：`实达-计达 <= 30` 分钟
   - 起飞临界：`实飞-计飞-起飞机场滑行时间 <= 10` 分钟

起飞机场滑行时间优先读取程序目录下的 `机场滑行时间.xls`；未匹配机场时，国内其他机场默认 10 分钟，境外机场默认 30 分钟。

## 安装

先安装 Python 3.9 或以上版本，然后在当前文件夹打开终端。

macOS:

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

Windows PowerShell:

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

## 使用

macOS:

```bash
python flight_monitor_audit.py "运行监控TEST.xls"
```

Windows PowerShell:

```powershell
python .\flight_monitor_audit.py ".\运行监控TEST.xls"
```

也可以指定输出路径：

```bash
python flight_monitor_audit.py "运行监控TEST.xls" -o "航班动态督查结果.xlsx"
```

## 网页界面

安装依赖后，可以启动本地网页界面：

macOS:

```bash
source .venv/bin/activate
python web_app.py
```

Windows PowerShell:

```powershell
.\.venv\Scripts\Activate.ps1
python .\web_app.py
```

启动后在浏览器打开：

```text
http://127.0.0.1:5000
```

在页面选择航班动态 Excel 文件，点击 `开始督查`，完成后可直接下载结果 Excel。

页面结果表支持点击任意列标题排序。检查完成后会自动生成 `督查报告` 文本，可在页面复制或下载；结果 Excel 中也会包含 `督查报告` 工作表。报告格式为：

```text
X月X日 EUXXXX（起飞站-落地站） 检查说明，责任人 XXX
```

其中 `临界延误航班未备注协调过程` 只写入备注为空的航班。

结果明细会保留原始关键时间节点字段，便于复核 IOPS 系统维护情况。页面和结果 Excel 均提供 `IOPS 系统时间节点维护问题` 饼图，其中临界延误航班只统计备注为空的航班。

## Windows 打包 exe

需要在 Windows 电脑上打包。为了兼容旧 Windows，建议在打包电脑上安装 Python 3.8.10 64-bit，然后把整个文件夹复制到 Windows 后，推荐在 PowerShell 中运行：

```powershell
.\build_windows.ps1
```

如果系统禁止运行 ps1，可改用批处理：

```powershell
.\build_windows.bat
```

完成后 exe 会生成在：

```text
dist\flight_dynamic_audit.exe
```

双击 exe 后会自动启动本地服务并打开浏览器页面。上传和输出文件会保存在 exe 同级目录下的 `web_uploads`、`web_outputs` 文件夹中。

如果 Windows 提示找不到 `py` 命令，请先安装 Python 3.8.10 64-bit，并在安装时勾选 `Add python.exe to PATH`。

如果某台电脑运行 exe 时提示缺少 `api-ms-win-core-path-l1-1-0.dll`，说明该电脑 Windows 版本偏旧，不能运行较新 Python 打包出的 exe。请用 Python 3.8.10 重新打包，再把新的 `dist\flight_dynamic_audit.exe` 拷贝到那台电脑运行。

## GitHub Actions 云端打包

项目已内置 `.github/workflows/build-windows-exe.yml`。把项目推送到 GitHub 私有仓库后，可以用 GitHub 的 Windows x64 环境自动打包 exe。

建议只上传程序文件和 `机场滑行时间.xls`，不要上传真实航班动态表。`.gitignore` 已默认排除测试航班表、输出结果、上传缓存和本地虚拟环境。

首次使用：

```bash
git add .gitignore .github README.md flight_monitor_audit.py web_app.py requirements.txt requirements-build.txt build_windows.bat build_windows.ps1 flight_audit_web.spec templates static 机场滑行时间.xls
git commit -m "Add Windows exe GitHub Actions build"
git branch -M main
git remote add origin https://github.com/你的用户名/你的私有仓库名.git
git push -u origin main
```

下载 exe：

1. 打开 GitHub 仓库页面。
2. 进入 `Actions`。
3. 选择 `Build Windows EXE`。
4. 点击最新一次运行，或点击 `Run workflow` 手动运行。
5. 运行完成后，在页面底部 `Artifacts` 下载 `flight_dynamic_audit_windows_x64`。
6. 解压后得到 `flight_dynamic_audit.exe`。
