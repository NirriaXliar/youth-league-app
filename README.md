# 入团志愿书模拟填写（纯原生桌面软件 · Windows / macOS）

纯原生桌面程序（**Python + PySide6 / Qt**，彻底不含 HTML 与浏览器），内置原版 `填写模板.xlsx` 与定制应用图标，直接通过 `openpyxl` 100% 保留原表格字体与框线导出 `<学号><姓名>.xlsx`。

## 一、一键云端生成 Windows 安装向导（`.exe`）和 macOS 安装包（`.dmg`）

发给同学的成品安装包**零前置门槛**（不需要装 Python 或任何运行环境，双击直接安装使用）：

1. 在 GitHub 新建仓库，将本文件夹内**全部文件（含 `.github` 文件夹）**上传到 `main` 分支。
2. 点击仓库顶部 **Actions** → 左侧选择 **Build Windows Setup & macOS DMG (Pure Native Qt)** → 点击右侧 **Run workflow**。
3. 等待约 3–5 分钟，在运行结果页底部 **Artifacts** 下载：
   - **Windows-安装程序**：`入团志愿书模拟填写_Windows安装程序.exe`（标准安装向导，自动创建桌面快捷方式与应用图标）
   - **macOS-安装包**：`入团志愿书模拟填写_macOS安装包.dmg`（打开后拖入“应用程序”即可使用）

## 二、在自己电脑上直接运行源码（可选）

如果电脑已安装 Python 3.10+：

```bash
pip install -r requirements.txt
python app.py
```

## 三、同学首次打开的常规系统提示（个人未签名软件通用）

- **Windows**：如弹出“Windows 已保护你的电脑”，点击 **更多信息 → 仍要运行**。
- **macOS**：拖入“应用程序”后如提示“无法验证开发者”，前往 **系统设置 → 隐私与安全性 → 仍要打开**，或在终端执行：
  ```bash
  xattr -cr /Applications/入团志愿书模拟填写.app
  ```
