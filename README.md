# Folder Scanner

> 扫描任意目录，把所有子文件夹整理成层级化的 Excel 表格。带 GUI。

![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux-lightgrey)
![Python](https://img.shields.io/badge/python-3.6%2B-blue)
![License](https://img.shields.io/badge/license-MIT-green)

## 它是干啥的

选一个硬盘 / 文件夹 → 自动遍历所有子目录 → 输出一份 `.xlsx`（可选 `.csv`），
每一级目录占一列，按层级对齐：

| 一级目录 | 二级目录 | 三级目录 | 完整路径 |
|---|---|---|---|
| app |  |  | D:\projects\app |
| app | src |  | D:\projects\app\src |
| app | src | utils | D:\projects\app\src\utils |
| docs |  |  | D:\projects\docs |

最深层级自动推断，表头自动生成。

## 特性

- 🖱 **GUI 操作**：点按钮选目录、点开始，不用记命令
- 📊 **Excel 原生输出**：默认 `.xlsx`，表头加粗 + 蓝底 + 冻结首行 + 列宽自适应
- 📑 **可选 CSV**：勾选即额外输出同名 `.csv`（utf-8-sig 编码，Excel 双击不乱码）
- 🚫 **排除规则**：默认跳过 `node_modules` / `.git` / `$RECYCLE.BIN` 等 10 项废物目录，可在 GUI 里编辑
- 🔒 **权限容错**：无权限访问的目录自动跳过，程序不中断
- 🧵 **后台线程扫描**：扫整个 D 盘也不卡 UI，状态栏实时显示当前位置
- ⏹ **可取消**：大目录跑到一半想停，点「取消」立即跳出
- 🔤 **大小写不敏感排序**：跨平台一致（Windows / macOS / Linux 行为统一）

## 截图

> 自己启动看一眼就懂。`python scan_folders_gui.py`

## 安装

```bash
# 1. 克隆仓库
git clone https://github.com/guan858/folder-scanner.git
cd folder-scanner

# 2. 安装依赖（只有 openpyxl 一个）
pip install openpyxl

# 3. 启动
python scan_folders_gui.py
```

需要 Python 3.6+。`tkinter` 是 Python 自带，不用装。

## 用法

1. 点「浏览…」选要扫描的根目录（也可以直接手输路径，比如 `D:\`）
2. （可选）改输出文件位置和格式
3. （可选）编辑排除规则
4. 点「开始扫描」，看日志滚动
5. 弹窗「完成」后，文件已写到指定位置

### 命令行版

仓库里还有个 `scan_folders.py`，适合写脚本或定时任务：

```bash
python scan_folders.py "D:\projects" -o "D:\projects\folders.csv"
```

## 排除规则说明

GUI 里默认填充：

```
node_modules
.git
.svn
.hg
$RECYCLE.BIN
System Volume Information
Recycled
.Trashes
.Spotlight-V100
.fseventsd
```

- 一行一项，**整行 `#` 开头视为注释**
- 匹配规则：**按 basename 大小写不敏感匹配**，命中就跳过整个子树（不会 listdir 子目录）
- 不想排除某项？删掉那一行即可
- 误伤了？日志里会显示被排除的路径，方便排查

## 依赖

- Python 3.6+
- `tkinter`（Python 自带）
- `openpyxl`（仅 xlsx 输出时需要）

## License

MIT