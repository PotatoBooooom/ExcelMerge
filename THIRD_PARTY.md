# 作者和第三方组件

本程序的作者署名沿用 TQM。原程序尚未指定开源许可证。第三方组件保留各自的版权和授权条款。

## 表格处理

Windows 的 Python 模块位于 `app` 下，UOS 位于 `/opt/apps/excel-merge/files`，源码位于 `src`。下列许可证文件随模块分发。

| 组件 | 版本 | 许可文件 |
| --- | --- | --- |
| openpyxl | 3.1.5 | `openpyxl-3.1.5.dist-info/LICENCE.rst` |
| et_xmlfile | 2.0.0 | `et_xmlfile-2.0.0.dist-info/LICENCE.rst`、`LICENCE.python` |
| xlrd | 2.0.1 | `xlrd/LICENSE.txt` |

## Windows 便携运行环境

- Python 3.8.10 x86。许可文本见 `app/LICENSE.txt`。
- Tcl/Tk 8.6.12 x86。许可文本见 `app/tcl/tcllicense.terms` 和 `app/tcl/tklicense.terms`。
- 便携包包含随 Python 提供的 VC 运行库和来自 Microsoft Windows SDK 的 x86 通用 C 运行库。具体来源和许可链接见便携包中的 `app/运行库来源.txt` 或源码内的 `packaging/windows/runtime.txt`。

UOS 包使用系统的 Python 和 Tk 组件。源码包中没有 Windows 可执行环境。
