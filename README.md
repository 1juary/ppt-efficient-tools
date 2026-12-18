# ppt-efficient-tools · M0.1

PowerPoint Windows 桌面版实验插件。功能区沿用 PRD 中的 Juary。M0 已验证等宽和恢复。M0.1 待实测。运行 python build.py --prepare 生成导入文件，使用全新母稿。停用 M0 后再加载 M01。默认先点 B，按 Ctrl 依次点 C、A，确认显示自动 A，再等宽。恢复后清空选择，按 A、C、B 顺序复测，应全部变为 20 mm 宽。框选三张应拒绝。手动设为基准后用「恢复自动基准」退出手动模式。

## 构建

在项目目录运行 python build.py。需要 Windows、简体中文系统代码页、Python 3.9+、pywin32、PowerPoint。脚本先生成 build 下的 GBK 导入文件，再尝试通过 COM 向新建的空白文稿导入两个模块。不修改安全设置。重复构建前请移走旧的 build/source-M01.pptm。

若 COM 或 VBA 工程访问被拒绝，保留现有安全策略，使用手动流程。

1. 在 PowerPoint 新建空白文稿，按 Alt+F11，选中新文稿工程。通过「文件 → 导入文件」依次导入 build 下的 JTEvents.cls 和 JTCore.bas。不要导入根目录的 UTF-8 源文件。
2. 执行「调试 → 编译 VBAProject」，另存为项目目录下的 build/source-M01.pptm，关闭这份文稿。
3. 运行 python build.py build/source-M01.pptm。脚本保留 VBA 二进制内容，添加功能区，生成 build/ppt-efficient-tools-M01.pptm 和同名 PPAM。仅使用本项目新建的无签名母稿，重新打包会影响签名。

## 加载和卸载

遵循本机宏和签名策略。文件 → 选项 → 加载项 → 管理 PowerPoint 加载项 → 转到 → 添加新的，选择生成的 PPAM。若策略阻止加载，停止并记录提示。取消勾选可停用，选中后点击删除可解除注册。重启确认 Juary 已消失。不要同时打开带功能区的开发母稿。

## 测试

安装 python-pptx 和 Pillow 后运行 python test_m0.py。会生成 build/M01-test.pptx，并使用临时模拟包检查 XML、回调名与宏数据保留。该测试不执行 VBA。

- 第 1 页选 A 设基准，多选 A、B、C 等宽。B 应为 40 × 60 mm，C 应为 40 × 20 mm，A 保持 40 × 20 mm，左上角不动。分别重做测试插件恢复、Ctrl+Z、手动移动后拒绝恢复。
- 第 2、3 页分别重新设 A 为基准，选 B、C 等宽。应分别提示越界、裁剪，B 和 C 均不变。
- 换页、切换窗口后检查状态清空。恢复仅保留本页最近一批，检查 ID、名称、尺寸、位置、比例锁和图片类型。无法识别同名同尺寸的原位换图或仅样式变化。请在副本上试用。
- 按 PRD 第 7 节测量启动耗时，记录原始数据。未完成实测前不勾选验收项。
