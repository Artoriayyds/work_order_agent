# 实物工单预处理工具 (Work Order Agent)

本工具专为实物工单预处理流程设计，旨在通过自动化手段整合多源 TXT 工单与 Excel 台账，解决原始数据中存在的错位、缺失、编码不统一等问题，生成高质量的标准化预处理结果。

---

## 🚀 核心功能

1. **多源数据整合**：支持 4 种系统导出 TXT 工单（BRM、集团类、账务授权书、ASP）与 4 种 Excel 表格（物联网台账、线下台账、集团关系表、工号信息表）的深度融合。
2. **智能纠错与对齐**：针对原始 TXT 文件中常见的列错位、行内容混乱（如 1641-13694 行错位问题）进行自动解析与修正。
3. **字段自动补全 (Fallback Logic)**：
   - **区县补全**：若“实际归属人所在区县”缺失，优先使用“所示区县”，最后通过工号信息表进行二次匹配。
   - **人员补全**：智能处理创建人、申请人、归属人之间的逻辑覆盖规则，确保关键岗位人员信息完整。
4. **工号与姓名转换**：自动识别工号并匹配姓名，统一人员识别标准。
5. **集团信息精准匹配**：强制使用集团关系表 B 列（编码）与 D 列（名称）进行映射，规避列名歧义。

---

## 🛠️ 环境部署

### 1. 开发环境要求
- **Python**: 3.8 或以上版本。
- **依赖库**: 
  - `pandas`: 核心数据处理。
  - `openpyxl`: Excel 文件读写。
  - `PyQt5`: GUI 界面。
  - `pyinstaller`: 打包 exe（可选）。

### 2. 快速安装
```powershell
# 克隆或进入项目目录
cd d:\study\work\develop\work_order_agent

# 创建并激活虚拟环境 (推荐)
python -m venv wo_clean_env
.\wo_clean_env\Scripts\activate

# 安装依赖
pip install -r requirements.txt
```

---

## 📖 运行说明

### 1. 启动 GUI 工具
在虚拟环境中运行：
```powershell
python app_gui.py
```
或者直接双击生成的 `实物工单预处理工具.exe`。

### 2. 操作流程
1. **选择文件**：依次点击界面上的“浏览”按钮，选择对应的 8 个原始数据文件。
2. **执行处理**：点击“开始智能处理”按钮。
3. **查看日志**：界面底部的日志区域会实时显示处理进度及异常警告。
4. **获取结果**：处理完成后，结果文件 `YYYYMM预处理_Result.xlsx` 将自动保存在输出目录并尝试自动打开。

---

## 📦 打包与发布

若需分发给没有 Python 环境的用户，可运行打包脚本：
```powershell
python build_exe.py
```
打包完成后，`dist/` 目录下将生成单文件版本的 `实物工单预处理工具.exe`。

---

## 📂 项目结构与文件说明

```text
work_order_agent/
├── app_gui.py          # GUI 界面实现 (PyQt5)，负责文件选择与交互
├── backend.py          # 核心业务逻辑，包含数据清洗、合并与补全规则
├── agent_logger.py     # 日志模块，记录程序运行状态与异常信息
├── build_exe.py        # EXE 打包脚本，配置 PyInstaller 打包参数
├── requirements.txt    # 项目依赖清单
├── README.md           # 项目说明文档
├── 实物工单预处理涉及表格资料/  # 样例数据与原始资料目录
│   ├── IT工单系统：..._1BRM.txt  # 原始工单 TXT 样例
│   ├── 202511物联网台账.xlsx      # 物联网 Excel 样例
│   └── ...
├── build/              # PyInstaller 打包过程产生的临时文件
└── wo_clean_env/       # 项目专用 Python 虚拟环境 (venv)
```

### 关键文件夹说明：
- **实物工单预处理涉及表格资料/**:
  - 存放了开发与测试所需的 8 类原始文件样例。
  - 包含人工整理的结果对比表（如 `202511预处理.xlsx`），用于程序结果校验。
- **build/ & dist/**:
  - 执行 `python build_exe.py` 后生成的目录。
  - `dist/` 下的 `实物工单预处理工具.exe` 即为最终分发给用户的程序。
- **wo_clean_env/**:
  - 隔离的开发环境，确保依赖库（如 PyQt5, pandas）版本一致，避免打包时引入多余模块。

### 关键文件详细说明：
- **[app_gui.py](file:///d:/study/work/develop/work_order_agent/app_gui.py)**:
  - 构建了基于 8 个文件选择器的用户界面。
  - 管理后台线程 (`BackendThread`) 的启动与日志回调，确保界面在处理大数据量时不卡顿。
- **[backend.py](file:///d:/study/work/develop/work_order_agent/backend.py)**:
  - **Data Ingestion**: 针对不同 TXT 编码（GBK/UTF-8）和异构列结构的自动识别读取。
  - **Core Step 3.6**: 实现了复杂的业务补全逻辑，包括申请人/创建人回填、跨表区县反查等。
  - **iloc 映射**: 专门处理集团关系表等存在重名列风险的表格，通过物理位置索引确保数据准确。
- **[agent_logger.py](file:///d:/study/work/develop/work_order_agent/agent_logger.py)**:
  - 封装了统一的日志输出格式，支持 GUI 实时展示和控制台输出。
- **[build_exe.py](file:///d:/study/work/develop/work_order_agent/build_exe.py)**:
  - 预设了 `--onefile`（单文件）和 `--windowed`（无黑窗口）参数，并排除了 matplotlib 等无关库以减小体积。

---

## 🧠 核心逻辑说明

- **集团匹配**：通过 `iloc` 索引锁定集团关系表，忽略表头重名风险。
- **区县二次查找**：在生成汇总表后，对 AD 列空值进行“回马枪”式检查，根据 AC 列姓名反查工号表 C 列部门。
- **分而治之解析**：对 4 种不同结构的 TXT 采用独立的列映射配置，解决异构数据读取难题。

---

## ❓ 常见问题 (FAQ)

- **Q: 为什么运行提示找不到文件？**
  - A: 请确保所有 8 个输入文件都已选中，且没有被 Excel 占用。
- **Q: 为什么打包后的 exe 启动慢？**
  - A: `--onefile` 模式在启动时需要解压，属于正常现象。
- **Q: 如何修改补全规则？**
  - A: 规则核心实现在 `backend.py` 的 `process_files` 方法中，可根据需求修改 Step 3.6 的逻辑。

---

## 📅 版本记录
- **v3.2**: 完善 8 文件选择机制，增加最终区县回查补全逻辑。
- **v3.1**: 引入 Pandas `iloc` 机制解决集团关系表列名重复导致的匹配错误。
- **v3.0**: 修复大规模行错位与内容错乱问题，实现 TXT 解析重构。
