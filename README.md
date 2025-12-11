# CSDN 博文批量导出 Word（GUI 可视化工具）

本项目是一个基于 Python + Playwright 的可视化桌面工具，用于将任意 CSDN 博文内容（包括文字、图片、超链接）完整导出为 Word 文档。
主要功能如下：

- 支持单条 URL 或批量 URL 导入
- 原位保持文字样式、混合中英文自动处理字体
- 支持带 Referer 的图片下载，确保图文还原
- 保留所有超链接
- 图文按顺序导出 Word（.docx）
- GUI 操作界面（tkinter）
- 实时日志、进度条、可清空日志

适合存档自己的文章、搬运资料、撰写文档、离线阅读等场景。

---

## 一、运行环境

- Python 3.9+
- Windows / macOS / Linux
- 需要安装 Playwright（用于浏览器加载 CSDN 页面）
- 需要 Microsoft Word 或支持 .docx 打开的办公软件

---

## 二、安装依赖

### 1. 克隆项目

```
git clone https://github.com/JaRyonZL/csdn-to-word-gui.git
cd csdn-to-word-gui
```

### 2. 安装 Python 依赖

```
pip install -r requirements.txt
```

### 3. 安装 Playwright 浏览器驱动

```
playwright install
```

---

## 三、启动 GUI 程序

```
python src/csdn_to_word_gui.py
```

**出现图形界面即可使用。**

---

## 四、打包成可执行文件（可选）

如果你希望给他人使用，可使用 PyInstaller：

```
pyinstaller --noconsole --onefile src/csdn_to_word_gui.py
```

---

## 五、常见问题 FAQ

### 1. 图片无法下载？

请确保你的网络可以正常访问 CSDN；脚本已携带 Referer，如仍失败可能为反爬问题。

### 2. Word 显示乱码？

确保系统安装了「SimSun」字体（默认 Windows 自带）。

### 3. 出现 Playwright 错误？

可能是 chromium 未安装，执行：

```
playwright install chromium
```

---

## 六、版权 & 协议

本项目遵循 MIT License，可自由使用与修改。

作者：JaRyon233

