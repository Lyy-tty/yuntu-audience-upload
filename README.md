# 巨量云图一方数据上传助手

面向品牌数据运营的 Codex Skill。按产品型号、品类或人群类型拆分 Excel 与 CSV，生成可校验的上传包和 Excel 验收清单。在用户授权和浏览器工具可用时，助手可以操作巨量云图后台，跟进人群计算与画像生成。

**Yuntu Audience Upload** · A Codex skill for preparing first-party audience files, checking ZIP batches and tracking Ocean Engine Yuntu audience uploads and profile generation.

> 独立开发，非巨量云图官方产品。请仅处理已获授权的数据。首次使用建议先做离线预检。

## 安装

复制此 GitHub 仓库的网址，在 Codex 中发送下面的指令，将第一行的占位内容替换为仓库地址。

```text
仓库地址：<粘贴此仓库的 GitHub 地址>
请用 $skill-installer 安装这个仓库中 skills/yuntu-audience-upload 目录下的技能。
检查 Python 3.10 以上版本及 openpyxl 是否可用。只安装，不读取业务数据。
```

也可以下载仓库 ZIP，将 `skills/yuntu-audience-upload` 整个文件夹复制到个人技能目录 `$CODEX_HOME/skills/`（默认 `~/.codex/skills/`）。打开新对话，输入 `$yuntu-audience-upload` 调用。

Python 脚本使用 `openpyxl` 读写 Excel。若缺少依赖，可在仓库根目录运行 `python -m pip install -r requirements.txt`。读取旧版 `.xls` 另需 `xlrd`。

## 三种用法

### 1. 只做本地检查

```text
请用 $yuntu-audience-upload 检查指定 Excel 的全部工作表。
按型号统计手机号的缺失、无效和重复情况。
只返回汇总及待确认的表和列，不登录、不上传。
```

### 2. 上传并跟进画像

```text
请用 $yuntu-audience-upload 处理我指定的一方数据文件。
品牌及云图账号：【填写目标账号】
数据周期：【填写起止日期，并注明文件是否已按日期筛选】
拆包维度：产品型号
字段说明：【填写标识类型、列名及明文或摘要算法】
规则：同一型号内去重，保留不同型号之间的交集。
包名：时间周期_分类名称_一方
核对品牌和页面格式后，上传这批 ZIP，跟进计算，生成符合条件的画像并交付 Excel。
```

### 3. 续查上次提交

```text
请用 $yuntu-audience-upload 读取我指定的上次批次目录，
按人群 ID 核实进度，更新验收清单。只查询，不创建、上传或发起画像。
```

## 结果怎么看

| 工作表 | 用途 |
| --- | --- |
| 任务概览 | 分开统计本次上传、历史复用、失败、待核和本次发起画像的包数 |
| 分类清洗 | 核对每个分类的原始量、无效量、待核量、重复量、唯一数和打包行数 |
| 人群包明细 | 按 ZIP 跟踪云图人群包名称、ID、平台覆盖人数、计算状态、画像状态和异常原因 |

例如，同一个标识在型号 A 出现两次，在型号 B 出现一次。默认 A 和 B 各保留一条。同一分类混有来源不明的摘要时，暂缓该分类并说明原因。已隐藏的覆盖量保留为“隐藏”，不按零处理。

## 数据与运行边界

- `prepare.py` 和 `tracking.py` 只执行本地文件处理。平台操作由具备浏览器能力的助手在用户授权下执行，依赖可用的账号、权限和页面功能。登录验证请在官方页面本人完成。
- 上传前需要核对来源字段与平台要求。不能仅凭字符长度推断标识类型。CAID 版本由源数据和当次上传页面共同确定。
- 输入表格、配置、上传 ZIP、工作台账和验收清单请放在仓库外。ZIP 中的明文或摘要仍需保护。提问题时请勿粘贴真实标识、账号凭证或业务文件。
- 仓库提供合成数据离线测试，覆盖本地处理和记录逻辑。测试不会访问云图，不代表实盘上传或画像生成已经验证。

## 离线自测

在仓库根目录安装依赖后运行下列命令。测试数据在临时目录生成，结束后清理。

```sh
python -m unittest discover -s tests -v
```

[技能指令](skills/yuntu-audience-upload/SKILL.md) · [字段配置、分包校验与台账命令](skills/yuntu-audience-upload/references/operations.md)
