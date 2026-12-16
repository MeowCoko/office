# -*- coding: utf-8 -*-
"""officekit - office skill 共享内核（库，非 CLI）。

跨格式通用能力的统一实现：
- console : 控制台编码兼容（GBK 终端等）
- backup  : 统一 .bak 备份
- ooxml   : OOXML 包（zip）字节保真解包与打包、完整性检查、富特性探测
- lo      : LibreOffice 集成（隔离 profile、格式转换、强制重算、PDF 转 PNG）
- cjk     : CJK 字体探测（matplotlib 与系统 fontconfig 双通道）

实现原则：正确性约束优先在代码层保证，不依赖文档提示。
"""
__version__ = "2.1.0"
