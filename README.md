# POC 出入库录单助手（华恒玻璃厂 POY）

配合 **POC 原料管理 V3.1.2** 使用的 Windows 桌面助手：读当日库存报表 → 生成入库/出库候选清单 → 自动在 POC 里开单录入 → 录完按日期回查核对件数与重量。

界面 Tkinter，自动化靠 `uiautomation` + `pywin32`（走控件的 Automation 树）与 `pyautogui`（少量坐标点击）。

---

## 一、目录结构

```
poc_assistant.py            主程序（界面 + 流程编排），入口
poc_core.py                 核心：配置加载、报表读取解析、供应商/存货匹配
poc_outbound.py             出库（原料领用出库列表 → 新增）
poc_inbound_v2.py           采购入库（原料采购入库列表 → 新增）
poc_transfer_v2.py          其他入库 / 调拨转入（原料其它入库列表 → 新增）
poc_preflight.py            开单前预检（窗口状态、残留草稿、未保存单据）
poc_ledger.py               当日台账（防重复）
poc_paths.py                配置路径统一入口（data/ ↔ config.example/）
poc_ui.py                   界面组件
poc_com.py                  COM 通道（部分表格取值）
poc_enhance.py              页面增强与核对
adaptive_tuner.py           自适应等待参数（正式/预演独立档位）
poc_control_memory.py       页面控件位置/类型/下拉值记忆库（data/poc_control_memory.json）

config.example/             配置模板（仓库里只有模板，可安全入库）
data/                       本机真实配置（.gitignore 已排除，不随 git 走）

启动POC出入库助手.bat        双击启动
安装依赖.bat                 双击装第三方库
一键更新.bat                 双击从远端拉最新代码

说明.md / 优化说明_20261211.md / 调拨入库v2_代码对照.md   业务规则与实测记录
```

---

## 二、新电脑部署（4 步）

### 1. 装 Python 3.12
<https://www.python.org/downloads/release/python-3120/>，安装时**勾选 Add python.exe to PATH**。

### 2. 拉代码
```bat
git clone https://gitee.com/xiaoyiiiyiii/poc-inventory-entry-and-exit.git D:\poc-inventory-entry-and-exit
```
GitHub 镜像：
```bat
git clone https://github.com/XiaoYiiiYiii/POC-.git D:\poc-inventory-entry-and-exit
```
仓库是 **Private**，clone 时会要求账号 + 令牌：Gitee 用「私人令牌」，GitHub 用 PAT（勾 repo）。
没装 git 就网页 `Code → Download ZIP` 解压。**路径别放桌面、别含中文**。

> 本机 git 用的是免安装 MinGit，放在 `E:\Tools\git`，已加入用户 PATH；安装软件统一放 E 盘，C 盘只放系统。

### 3. 装依赖
双击 **`安装依赖.bat`**。

### 4. 准备 POC 环境后启动
- POC 原料管理 **V3.1.2** 已安装、能登录；
- 屏幕 **1920×1080**、缩放 100%；
- **POC 窗口最大化**（控件坐标按最大化实测）；
- 双击 **`启动POC出入库助手.bat`**。

首次启动时 `data/` 是空的，程序会自动从 `config.example/` 复制模板生成默认配置，直接可用。登录由本人完成，助手不接触账号密码。

---

## 三、配置怎么存（关键）

程序读配置的规则在 `poc_paths.py`：

1. 真实配置一律读 **`data/`** 下的文件；
2. `data/` 里没有，就自动从 **`config.example/<原名>.example.json`** 复制一份过去；
3. 旧版本放在程序根目录的配置，首次运行会自动搬进 `data/`（复制，不删原件）。

| 配置 | 内容 |
| --- | --- |
| `poc_outbound_config.json` | 控件坐标、列宽、页签、锚点等主配置 |
| `poc_supplier_map.json` | 报表品牌 → POC 供应商档案 对照 |
| `poc_ledger.json` | 已录单据台账（防重复） |
| `poc_tuner.json` | 自适应等待参数（运行中自动微调） |
| `poc_archive_field_map.json` | 档案字段映射 |
| `poc_adjust_ledger.json` | 补平/调整台账 |

`data/` 在 `.gitignore` 中，**`git pull` 永远不会覆盖**你在这台电脑上调好的参数。要恢复出厂：删掉 `data/` 里对应文件，重新启动即可。

---

## 四、更新

双击 **`一键更新.bat`**。它会依次处理：

- 打印当前版本 → `git fetch` → 显示远端有多少新提交；
- 本机有未提交改动时先 `git stash`（拉完自动 `stash pop` 恢复）；
- `git pull --ff-only`；
- 网络不通、拉取冲突、没装 git、目录不是 git 仓库，都会给出中文提示和下一步命令，不会一闪而过。

git 本身不会主动监听远端，所以更新是"要用时点一下"，不是后台自动。

### 改完代码怎么发回两个仓库

双击 **`推送.bat`**：列出改动 → 让你输一句提交说明（直接回车用「更新」）→ 自动 `git add` + `commit` → 一条命令同时推 Gitee 和 GitHub（`origin` 上配了两个 pushurl）。

命令行等价：`git push origin master`，或别名 `git sync`。

---

## 五、业务口径（详见 `说明.md`）

- 仓库固定「华茂原料仓库-玻璃厂」；操作人固定「玻璃厂生产公用」。
- 正常入库 → 原料采购入库列表 → 新增；备注含「转入」→ 原料其它入库列表 → 新增。
- 出库统一 → 原料领用出库列表 → 新增。
- AA / 试AA 是定重，录件数后系统自动带出重量；A/B/C 等级不是定重，有件数无重量必须停下问。
- 新增前按日期查重，同 批号+规格 当天已有单据则跳过，记「已存在」。
- 录完按日期回查，汇总件数/重量与报表合计行核对，**不平就逐行比对，禁止改数调平**。

---

## 六、注意

仓库含公司内部供应商档案名与单据口径，**请保持 Private**，不要转公开。
