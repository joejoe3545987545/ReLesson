# ReLesson macOS 安装说明

这是给在 Mac 上第一次用 ReLesson 的朋友看的。按顺序做就行。

## 1. 先看你的 Mac 是什么芯片

- 点左上角  →「关于本机」；
- 「芯片」写着 **Apple M1 / M2 / M3 / M4** → 用 **arm64** 安装包；
- 「处理器」写着 **Intel** → 用 **x64** 安装包；
- 拿不准就选 **x64**：Apple 芯片的 Mac 会提示安装 Rosetta，装完也能跑（只是慢一点）。

安装包文件名长这样：`ReLesson-0.2.5-arm64.dmg` / `ReLesson-0.2.5-x64.dmg`，在 [Releases 页面](https://github.com/joejoe3545987545/ReLesson/releases/latest) 下载（Windows 用户下 `ReLesson-Setup-0.2.5.exe`）。

## 2. 安装

1. 双击 dmg，等它挂载；
2. 把 **ReLesson** 拖进「应用程序」（Applications）；
3. 在启动台或「应用程序」里打开 ReLesson。

## 3. 第一次打开会被 macOS 拦一下（正常现象）

这个包是个人工具，没有花钱做 Apple 开发者签名和公证，所以 macOS 会提示「无法打开，因为无法验证开发者」。**不是病毒**，放行一次就好。

### 方法 A（推荐）：终端一行命令

打开「终端」（Terminal），粘贴下面这一行回车，可能要输入开机密码：

```bash
xattr -dr com.apple.quarantine /Applications/ReLesson.app
```

然后再打开 ReLesson，就不会再拦了。这个方法会把 app 里内置的 Python 服务一起放行，最省事。

### 方法 B：系统设置里放行

1. 双击 ReLesson，弹窗里点「完成」（不要点「移到废纸篓」）；
2. 打开「系统设置」→「隐私与安全性」，往下找到 Security（安全性）区域；
3. 看到「ReLesson 已被阻止…」时点「仍要打开」，输入密码确认；
4. 再打开一次 ReLesson。

> 如果方法 B 之后仍然提示「本地服务没能启动」，用方法 A 再执行一次终端命令。

## 4. 打开后检查一下

1. 看到「老师管理」主页，默认老师卡片上显示课时统计；
2. 点「进入」→ 看到课时表；
3. 在输入框里说一句「11月3号下午2点到3点半教了张三初二数学」，点「识别并记录课时」；
4. 点「报销」页签，加一条路费；
5. 点「打开总表 Excel」，会用 Numbers 或 Excel 打开生成的表格；
6. 退出 ReLesson 再打开，数据还在。

## 5. 数据、备份、卸载

- 数据目录：`~/Library/Application Support/ReLesson`
  （Finder 里按 `Cmd + Shift + G`，粘贴这个路径回车即可打开）
- 日志：同目录下的 `logs/main.log`（应用菜单「帮助 → 打开日志」也能直接打开）
- 备份：把整个 `ReLesson` 文件夹复制一份即可；换电脑时把它拷到新 Mac 的同一位置
- 卸载：删除「应用程序」里的 ReLesson，再删掉上面那个数据文件夹

## 6. 常见问题

**Q：打开后页面空白 / 提示「本地服务没能启动」？**
先看 `logs/main.log`。多半是第一步的放行没做全，重新执行方法 A 的终端命令再打开。

**Q：对话点了没反应？**
对话需要模型 API Key：点右上角「设置」，填入 DeepSeek 的 Key（默认接口 `https://api.deepseek.com/v1`）。不填也能正常记课时、报销、导出。

**Q：提示系统版本太旧？**
这个包要求 macOS 11（Big Sur）或更新版本（安装包里写的是 `LSMinimumSystemVersion 11.0`）。更老的系统需要自己用源码跑。

**Q：想直接从源码运行（不装 app）？**
需要 Python 3 和 `openpyxl`。仓库根目录有 `启动课时表-mac.command`，双击即可（或在终端里执行）：

```bash
cd <仓库目录>/lesson-tracker
python3 -m pip install --user openpyxl
python3 lesson.py serve --open
```

浏览器会打开 `http://127.0.0.1:8765/`，功能和桌面版一样。
