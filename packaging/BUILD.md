# 构建与检查

在仓库根目录执行。构建脚本使用 Python 3.8 或以上，需具备 Tk 模块。脚本从 src 读取相同的应用代码、样表和依赖模块，生成完整离线说明。请使用干净的源码目录，勿在其中放真实业务文件。

## UOS

```bash
python3 -B -S packaging/build.py --uos
```

脚本按 Debian 包格式写入控制信息、校验清单和程序文件，不需要本机有 dpkg。输出位于 dist 目录。发布前可以在 UOS 上用 `dpkg-deb -I dist/excel-merge_2.7.2_all.deb` 查看包信息。安装后在图形桌面运行 `excel-merge --selftest`。

## Windows

准备一份与本版本一致的便携运行环境。可将已发布的 Windows 便携包完整解压，指定其中包含 python.exe、Lib 和 DLLs 的 app 目录。脚本只读取 runtime.json 中列出的运行时文件并逐一检查 SHA-256，应用代码始终取自本仓库 src。

```powershell
python -B -S packaging/build.py --windows-runtime "D:\ExcelMerge-2.7.2\app"
```

输出 ZIP 位于 dist 目录。解压后运行「运行自检.bat」，再双击「启动.bat」核对首页和使用说明。更新 Python 运行时需要单独审核来源、依赖与授权，不能直接复用旧清单。

## 测试

```bash
python -B -S tests/regression.py
python -B -S tests/stress.py src 2048 4
python -B -S tests/chaos.py src 96
python -B -S tests/multibook.py src 20
python -B -S tests/volume.py src 12000
python -B -S src/merge_tool.py --selftest
```

第一项在临时目录内运行样表、回填、归集、模板、拆分、追加、数据处理、冲突和乱序测试。压力测试的后两个参数是随机组数和并行进程数。多人冲突测试和多页测试可指定轮数。上述大表命令使用 12,000 条原表记录。最后一项需要可用的图形桌面。

## 显示检查

在图形桌面上逐项运行，前三项模拟 1920×1080 下的 100%、125% 和 150% 缩放，最后一项使用当前桌面的设置。每个命令独立启动一个进程。测试将打开透明窗口并检查控件，使用自带的练习文件。

```bash
python -B -S tests/display.py src 1
python -B -S tests/display.py src 1.25
python -B -S tests/display.py src 1.5
python -B -S tests/display.py src 0
```
