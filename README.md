# CAD & Office 智能自动保存助手 (AutoSaveHelper)

[![Platform](https://img.shields.io/badge/Platform-Windows-blue.svg)](https://microsoft.com/windows)
[![Python](https://img.shields.io/badge/Python-3.8+-green.svg)](https://www.python.org)
[![Version](https://img.shields.io/badge/Version-v1.1.0-brightgreen.svg)]()
[![License](https://img.shields.io/badge/License-Copyright%20©%202026-orange.svg)]()

专为工程设计与职场办公打造的 Windows 智能后台自动保存守护助手。支持 AutoCAD、国产 CAD（中望/浩辰）、WPS Office 以及 Microsoft Office 的静默自动保存与空闲态检测。

---

## 🌟 核心特性

- **🛡️ 纯净安全挂载 (Zero-Side-Effect OLE ROT)**：
  - 100% 仅挂载用户已在桌面打开的活动实例，彻底剔除 `Dispatch` 盲目调用，杜绝拉起空白后台进程或幽灵空白标签页。
- **🔍 全注册表单遍动态嗅探 (Single-Pass HKCR Scan)**：
  - 启动时毫秒级遍历 `HKEY_CLASSES_ROOT`，自适应发现当前机器已注册的历史与未来新版 CAD/Office/WPS 版本号，终身无需频繁硬编码。
- **⚡ 空闲态防打扰静默保存**：
  - 严格校验 CAD `CMDACTIVE == 0`（绘图执行命令时不打断）与 Excel `Ready` 状态。
  - 严格校验文件已落盘路径，未首次保存的新建文档绝不误弹“另存为”对话框。
- **🎨 现代 Windows 工业感卡片 UI**：
  - 4 标签页设计（监控与状态、活动日志、偏好设置、关于与支持）。
  - 大类总开关与子项微调联动，总开关关闭时子项优雅置灰禁用并保留配置记忆。
  - 支持开机自启、托盘守护、日志循环滚动（1MB 防膨胀）与增量日志流渲染。

---

## 🖥️ 支持软件清单

| 分类 | 支持软件 | 支持说明 |
| :--- | :--- | :--- |
| **CAD 制图平台** | **AutoCAD** | 支持各主流版本 (.dwg / .dxf)，兼容天正、探索者等插件 |
| | **中望CAD (ZWCAD)** | 自动嗅探版本号优先链 |
| | **浩辰CAD (GstarCAD)** | 支持 GstarCAD / GRX 等多前缀自适应 |
| **WPS Office** | **WPS 文字 / 表格 / 演示** | 支持新版 WPS 单进程标签页及旧版独立模式 |
| **Microsoft Office** | **Word / Excel / PowerPoint** | 支持独立子项微调与工作簿防锁死 |

---

## 📦 依赖安装与打包

### 1. 运行依赖
```bash
pip install psutil pywin32 pystray pillow
```

### 2. 打包为 Windows 单文件/目录版 EXE
```bash
pip install pyinstaller
pyinstaller -w -F autosave_helper.py -i icon.ico --name "CAD_Office_AutoSaveHelper"
```

---

## 📄 版权声明

Copyright © 2026 AutoSaveHelper. All Rights Reserved.

