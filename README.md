# 📘 **CSV / XLSX / VCF 联系人转换工具**

一个轻量级的桌面小程序，用于在 **CSV、XLSX、VCF（vCard）** 三种联系人格式之间进行转换。
 支持 Windows 单文件运行，无需安装 Python 环境。

本项目旨在解决手机通讯录导入困难、格式不兼容、Excel 文件无法直接导入等问题。

------

## ✨ **功能特性**

### ✔ 支持三种格式互转

- **XLSX → VCF（vCard 3.0）**
- **CSV → VCF（vCard 3.0）**
- **VCF → CSV**

### ✔ 完全兼容手机通讯录

生成的 VCF 文件符合 **vCard 3.0 标准**，可直接导入：

- 安卓手机（华为、小米、OPPO、三星等）
- iPhone（iOS）
- 各类通讯录管理工具

### ✔ 自动编码识别

自动检测 CSV 文件编码，避免乱码问题。

### ✔ 图形界面（GUI）

- 使用 Tkinter 构建
- 支持文件选择、目录选择
- 支持进度条显示
- 背景图片自动缩放
- 图标与资源文件兼容 PyInstaller 打包

### ✔ 单文件 EXE 打包支持

- 所有资源可内嵌到 EXE
- 用户无需安装 Python
- 双击即可运行

------

## 📦 **安装与运行**

### **方式一：直接运行 EXE（推荐）**

如果你下载的是打包好的版本：

```
双击运行 csv_vcf_converter.exe
```

无需安装 Python 或任何依赖。

------

### **方式二：从源码运行**

#### 1. 克隆项目

```bash
git clone https://github.com/liy159872/CSV_-XLSX-_VCFConverter.git
cd yourrepo
```

#### 2. 安装依赖

```bash
pip install -r requirements.txt
```

> **注意：需要安装 openpyxl**
>
> ```bash
> pip install openpyxl
> ```

python

依赖包括：

- `openpyxl`
- `Pillow`

#### 3. 运行程序

```bash
python csv_vcf_converter.pyw
```

------

## 🛠 **使用说明**

### 1. 选择输入文件

支持：

- `.xlsx`
- `.csv`
- `.vcf`

### 2. 选择输出目录

转换后的文件将保存到该目录。

### 3. 点击“转换”

程序会自动识别输入格式并执行对应转换。

------

## 📄 **VCF 输出格式说明**

生成的 vCard 文件遵循 **vCard 3.0 标准**：

```
BEGIN:VCARD
VERSION:3.0
FN:张三
N:张三;;;;
TEL;TYPE=CELL:13800000000
END:VCARD
```

确保可被所有主流手机正常导入。

------

## 🧩 **项目结构**

```
├── csv_vcf_converter.pyw   # 主程序
├── 001.png                 # 背景图
├── favicon.ico             # 程序图标
├── README.md               # 项目说明
└── requirements.txt        # 依赖列表
```

------

## 🧪 **测试情况**

已覆盖以下测试场景：

- XLSX → VCF（安卓/iOS 导入成功）
- CSV → VCF（多编码测试）
- VCF → CSV（字段完整）
- 多联系人批量转换
- 中文姓名/电话支持
- PyInstaller 单文件运行测试

测试环境：

- Windows 10 / 11
- Python 3.8–3.12
- 单文件 EXE（无 Python 环境）

------

## 🔧 **打包说明（PyInstaller）**

如果你需要自行打包：

```bash
pyinstaller --onefile --noconsole --icon=favicon.ico \
  --add-data "001.png;." --add-data "favicon.ico;." csv_vcf_converter.pyw
```

打包后生成：

```
dist/csv_vcf_converter.exe
```

可直接运行。

------

## 🤝 **贡献方式**

欢迎提交：

- Bug 反馈
- 新功能建议
- 代码优化
- UI 美化方案

提交方式：

1. Fork 本仓库
2. 创建新分支
3. 提交 PR

------

## 📜 **许可证（License）**

本项目采用 MIT License
 你可以自由使用、修改、分发本项目。

------

如果你愿意，我还可以帮你：

- 生成 `requirements.txt`
- 生成 `.gitignore`
- 生成项目 Logo
- 生成更美观的 README（带徽章、截图、GIF 演示）

你想继续完善开源项目的内容吗？