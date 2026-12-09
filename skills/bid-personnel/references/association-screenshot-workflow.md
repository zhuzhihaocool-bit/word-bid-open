---
name: cass-screenshot
description: 中国资产评估协会网站自动化截图技能，用于投标文件资质材料准备。支持批量查询资产评估师信息、智能翻页匹配目标机构、弹窗详情页截图、部分姓名兜底搜索、失败自动重试、生成 Word 文档（每人一页）。当用户需要为中国资产评估协会（及同类协会网站）人员查询截图作为投标资质材料时使用。
---

# cass-screenshot Skill

中国资产评估协会网站自动化截图技能，用于投标文件资质材料准备。

## 功能特性

- ✅ 自动查询资产评估师信息
- ✅ 智能翻页查找目标机构（最多 10 页）
- ✅ 验证所在机构名称
- ✅ 处理弹窗详情页
- ✅ 批量截图多人
- ✅ 部分姓名兜底搜索（精确姓名 0 结果时自动用去尾字重搜）
- ✅ 失败自动重试（重试后合并更新报告）
- ✅ 自动生成截图报告
- ✅ 生成 Word 文档（每人一页，由 bid-personnel 的资质 Word 组装模块经 officecli 完成）

## 适用场景

| 场景 | 网站 | 查询类型 |
|------|------|----------|
| 资产评估师 | 中国资产评估协会 | 个人会员查询 |
| 注册会计师 | 中国注册会计师协会 | 注册会计师查询 |
| 房地产估价师 | 中国房地产估价师协会 | 注册估价师查询 |
| 建造师 | 全国建筑市场监管平台 | 注册人员查询 |

## Commands

| Command | Description |
|---------|-------------|
| `截图` | 执行协会网站人员截图任务 |
| `验证` | 验证现有截图是否满足要求 |
| `清单` | 生成截图任务和完成状态清单 |
| `Word` | 由 bid-personnel 的资质 Word 组装模块用 officecli 生成 Word（每人一页） |

## 使用方法

### 1. 准备人员清单

在脚本中修改 `APPRAISERS` 列表：

```python
APPRAISERS = ["李四", "黄秀梅", "某某", ...]
```

或运行时传入：

```bash
python screenshot.py --names 某某 赵六 吴平玉
```

### 2. 设置目标机构

修改脚本中的 `TARGET_ORG`，或运行时传入：

```bash
python screenshot.py --org "某某资产评估土地房地产估价有限公司" --output D:\目标目录
```

### 3. 执行截图

```bash
python screenshot.py
```

### 4. 生成 Word（每人一页）

> 🔗 **交叉引用**：Word 组装步骤由本技能 **bid-personnel** 的资质 Word 组装模块完成（officecli 插入截图），不再单独提供 `make_word.py`（遵循项目 Office 文档约定，一律用 officecli）。

```text
调用 bid-personnel 资质 Word 组装模块 → 按 references/tender-workflow.md：
  1. 定位"人员资质截图"目标 Word + 本技能输出的截图目录
  2. officecli 按人插入证书大图 + 身份证小图（每人一页）
  3. 人名段落标题样式 + 逐人校验
```

### 5. 验证结果

检查生成的 PNG 文件是否包含：
- [ ] 资产评估师姓名
- [ ] 所在机构（投标单位全称）
- [ ] 会员类别（正式执业会员）
- [ ] 执业年限（≥10 年）

## 核心脚本

| 脚本 | 用途 |
|------|------|
| `screenshot.py` | 批量查询 + 截图（带重试与兜底搜索） |
| （Word 组装） | 由 bid-personnel 资质 Word 组装模块 + officecli 完成 |

`screenshot.py` 主要流程：
1. 自动打开浏览器访问协会网站
2. 输入姓名查询
3. 智能翻页查找目标机构
4. 点击详情弹窗
5. 验证机构名称
6. 截图保存

## 文本提取模式（简历数据）

截图之外，编制"人员信息汇总"简历表还需要**详情页文本**（学历/所学专业/职称/执业年限/执业经历/会员编号）。使用 `bid-personnel` 的人员信息汇总模块（同一网站导航逻辑，多详情弹窗文本提取 + 截图）：

```bash
python <CODEX_HOME>/skills/bid-personnel/scripts/extract_association.py --names 张华 李四 --org "某某资产评估土地房地产估价有限公司" --output <输出目录>
```

输出 `association_data.json`（姓名→详情全文）+ `资产评估师_姓名.png` 截图。出生年月协会不显示，需身份证OCR（`bid-personnel/scripts/ocr_idcard.py`）。

## 依赖安装

```bash
pip install playwright
playwright install firefox
# 注意：Word 组装由 officecli 完成，不依赖第三方文档库
```

## 输出文件

| 文件 | 说明 |
|------|------|
| `资产评估师_姓名.png` | 截图文件 |
| `screenshot_report.txt` | 执行报告（含重试结果与姓名差异备注） |
| `资产评估人员资质信息截图.docx` | Word 文档（每人一页，bid-personnel 资质 Word 组装模块经 officecli 生成） |

## 注意事项

1. **浏览器选择**：使用 Firefox 避免中文用户名问题
2. **翻页支持**：自动点击下一页查找人员，`MAX_PAGES` 默认 10（常见姓名如"张华"可能翻 3+ 页）
3. **机构验证**：截图前验证机构名称，避免错误
4. **弹窗处理**：正确处理详情页弹窗（可能开新标签页）
5. **部分姓名兜底**：精确姓名查不到（0 结果）时自动用"去尾字"重搜。
   已知案例：名单"卞婧孀"系统登记实为"卞婧嬏"（嬏 U+5B0F），用"卞婧"可定位。
   截图后请人工核对报告中"实际登记"备注与名单是否一致
6. **网络稳定**：确保网络连接正常
7. **失败重试**：首次失败的名单自动重试一次，报告标记为"重试后成功"

## 扩展其他协会

修改以下配置可适配其他协会网站：

```python
# 网站 URL
URL = "https://example.com/query"

# 输入框选择器
INPUT_SELECTOR = "#search-input"

# 查询按钮选择器
BUTTON_SELECTOR = "#search-btn"

# 结果表格选择器
TABLE_SELECTOR = ".results-table"

# 机构列选择器
ORG_SELECTOR = 'td[data-field="orgName"]'

# 详情按钮选择器
DETAIL_SELECTOR = '[lay-event="barA2"]'
```

---

**版本**: v1.1  
**更新日期**: 2026-08-12  
**更新内容**: 部分姓名兜底搜索、失败自动重试、MAX_PAGES=10、去掉"得分"文件名后缀、Word 组装改由 officecli + bid-personnel 完成、修复报告时间函数  
**来源**: 天津市党政机关办公用房管理服务中心投标项目
