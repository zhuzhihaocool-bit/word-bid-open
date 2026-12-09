# 协会网站截图技能使用指南

## 快速开始

### 1. 安装依赖

```bash
pip install playwright
playwright install firefox
```

### 2. 配置人员清单

编辑 `screenshot.py`，修改 `APPRAISERS` 列表：

```python
APPRAISERS = [
    "李四", "黄秀梅", "某某",  # 添加需要截图的人员
]
```

### 3. 设置目标机构

```python
TARGET_ORG = "某某资产评估土地房地产估价有限公司"
```

### 4. 执行截图

```bash
python screenshot.py
```

## 配置说明

### 核心配置项

| 配置项 | 说明 | 示例 |
|--------|------|------|
| `APPRAISERS` | 需要截图的人员名单 | `["张三", "李四"]` |
| `TARGET_ORG` | 目标机构名称（用于验证） | `"XX 有限公司"` |
| `URL` | 协会网站查询页面 | `https://...` |
| `SAVE_DIR` | 截图保存目录 | 默认脚本所在目录 |
| `MAX_PAGES` | 最大翻页数 | `5` |

### 适配其他协会网站

如需适配其他协会网站，需要修改以下选择器：

```python
# 在 find_target_row 函数中修改

# 输入框选择器
await page.fill("#tiaojian", name)  # 修改为实际选择器

# 查询按钮选择器
await page.evaluate('$("#btnSelect").click()')  # 修改为实际选择器

# 结果表格选择器
await page.wait_for_selector(".layui-table-body")  # 修改为实际选择器

# 机构列选择器
org_cell = await row.query_selector('td[data-field="orgName"]')  # 修改为实际选择器

# 详情按钮选择器
detail_btn = await row.query_selector('[lay-event="barA2"]')  # 修改为实际选择器

# 翻页按钮选择器
next_btn = await page.query_selector(".layui-laypage-next")  # 修改为实际选择器
```

## 工作流程

```
1. 打开浏览器
   ↓
2. 访问协会网站查询页面
   ↓
3. 输入人员姓名
   ↓
4. 点击查询按钮
   ↓
5. 自动翻页查找目标机构
   ↓
6. 点击详情按钮
   ↓
7. 等待弹窗打开
   ↓
8. 验证机构名称
   ↓
9. 截图保存
   ↓
10. 关闭弹窗，处理下一人
```

## 输出文件

### 截图文件

命名格式：`资产评估师_姓名_得分 2 分.png`

示例：
- `资产评估师_李四_得分 2 分.png`
- `资产评估师_赵六_得分 2 分.png`

### 执行报告

文件：`screenshot_report.txt`

内容示例：
```
截图报告
时间：1234567.89
成功：10/10

OK - 李四
OK - 黄秀梅
OK - 某某
...
```

## 验证截图质量

截图必须包含以下信息：

- [ ] **姓名**：资产评估师姓名
- [ ] **所在机构**：投标单位全称（如：某某资产评估土地房地产估价有限公司）
- [ ] **会员类别**：正式执业会员
- [ ] **执业年限**：≥10 年（2 分要求）

## 常见问题

### Q1: 浏览器启动失败

**原因**：未安装 Firefox 或路径问题

**解决**：
```bash
playwright install firefox
```

### Q2: 找不到目标机构

**原因**：
1. 该人员不在目标机构
2. 机构名称不匹配
3. 需要翻页查找

**解决**：
- 增加 `MAX_PAGES` 值
- 检查 `TARGET_ORG` 是否准确
- 手动访问网站确认

### Q3: 弹窗未打开

**原因**：网站使用非弹窗方式展示详情

**解决**：修改截图逻辑，直接截图当前页面

### Q4: 截图文件过小

**原因**：页面未完全加载

**解决**：增加等待时间
```python
await asyncio.sleep(5)  # 增加等待时间
```

## 最佳实践

### 1. 提前测试

先手动访问网站，确认：
- 查询功能正常
- 人员信息存在
- 机构名称显示正确

### 2. 分批执行

人员较多时，分批执行避免超时：
```python
# 第一批
APPRAISERS = ["李四", "黄秀梅", "某某"]

# 第二批
APPRAISERS = ["某某", "王素香", "陈松"]
```

### 3. 人工验证

自动化截图后，人工检查每张截图：
- 信息完整性
- 清晰度
- 机构名称准确性

### 4. 备份保存

截图文件多处备份：
- 本地目录
- 云盘
- 投标文件目录

## 扩展案例

### 案例 1：注册会计师截图

```python
URL = "http://cicpa.org.cn/query"
TARGET_ORG = "XX 会计师事务所"
APPRAISERS = ["张三", "李四"]

# 修改选择器
INPUT_SELECTOR = "#cpa-name"
BUTTON_SELECTOR = "#search-btn"
```

### 案例 2：建造师截图

```python
URL = "http://jzsc.mohurd.gov.cn/data/person"
TARGET_ORG = "XX 建设集团有限公司"
APPRAISERS = ["王五", "赵六"]

# 修改选择器
TABLE_SELECTOR = ".person-table"
ORG_SELECTOR = ".company-name"
```

## 技术细节

### 翻页原理

```python
# 查找下一页按钮
next_btn = await page.query_selector(".layui-laypage-next:not(.layui-disabled)")

# 点击翻页
await next_btn.evaluate('el => el.click()')

# 等待加载
await asyncio.sleep(3)
```

### 弹窗处理

```python
# 等待弹窗
async with page.expect_popup() as popup_info:
    await detail_btn.click()

popup = await popup_info.value

# 截图弹窗
await popup.screenshot(path=filepath)
```

### 机构验证

```python
# 获取页面文本
page_text = await popup.text_content("body")

# 检查机构名称
if TARGET_ORG in page_text:
    # 截图
    await popup.screenshot(path=filepath)
else:
    # 记录失败
    print("机构不匹配")
```

---

**版本**: v1.0  
**更新日期**: 2026-03-27  
**适用**: 投标文件资质材料准备
