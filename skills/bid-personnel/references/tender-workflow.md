# 人员资质整理 - 完整工作流

本文是 SKILL.md 的详细展开。按顺序执行；任何一步失败先定位原因，不要盲目重试。

## 1. 任务形态识别

典型需求：
- “把登记卡里每个人的证书和身份证图片，插入到人员资质截图 Word 文件对应人名下”
- “这个人名下应该有几张图？帮我核对”
- “把人名设置成标题2样式”

输入文件形态（本项目实践）：
- 目标文件：`人员\人员资质截图.docx` —— 每个“N. 姓名”段落下方已有一张协会截图。
- 源文件：`002-01-01资产评估师登记卡（...）.docx` —— 每人一段，含证书大图（约15.3cm宽）+ 身份证小图（正反两张或一张）。

## 2. 开始前：先备份

```
Copy-Item "目标文件.docx" "目标文件_备份.docx" -Force
```
任何批量修改前必须做。批处理失败、误操作都靠它恢复。

## 3. 提取源文件图片

只读提取（zipfile，不改文档），把 word/media 里所有图片按原名导出：

```
python scripts/extract_docx_media.py "登记卡.docx" "人员\_extracted_imgs"
```

导出后按“人名 → 图片”建立映射（用 officecli 或直接读文档结构定位每人的段落范围，记录该范围内的图片文件名与宽高）。

## 4. 建立插入计划

对每个目标人名（如34人），生成计划条目：
```
{ num, name, screenshot_idx, images: [ {media, w(cm), h(cm), dup} ... ] }
```
- `images[0]` = 证书（大图）；后续 = 身份证（小图）。
- width/height 取源文件里该图片的显示尺寸（cm），插入时按原值。
- dup=true 表示该图在源文件被引用两次（如李辉丽、许月连的身份证正反同图），照原样保留。

## 5. 用 officecli 插入图片

插入原则：
- 每张图一个独立居中段落，插在“原协会截图段落之后、分页符之前”。
- 顺序：先证书大图，再身份证小图。
- **分批执行**（如 1-6人 / 7-18人 / 19-34人），避免长循环把 officecli 常驻进程管道跑死。
- 每批操作前先查询当前段落索引/paraId，用相对定位插入，不要复用固定索引。

查询段落结构：
```
officecli query "目标.docx" p --json     # 输出含 format.paraId、children 类型 picture/run/break
```

插入图片（按 paraId 相对定位）：
```
officecli add "目标.docx" "/body/p[@paraId=XXXX]" --type picture --prop src=<图片全路径> --prop width=<w>cm --prop height=<h>cm --json
```

插入居中段落：
```
officecli add "目标.docx" /body --type paragraph --after "/body/p[N]" --prop align=center --json
```

批量执行用 batch（一个 JSON 数组一次 open/save 周期）：
```
# [{command:add,parent:"/body/p[@paraId=XXXX]",type:paragraph,props:{align:center}}, ...]
officecli batch "目标.docx" --input batch.json --json
```
默认原子模式：任一失败整批回滚。

## 6. 标题样式（用户要求时）

需求：“把人名设置成标题2样式，但保留原有文字格式”，即**只套样式不覆盖文字格式**。

```
officecli set "目标.docx" "/body/p[N]" --prop style=Heading2 --json
officecli set "目标.docx" "/body/p[N]/r[1]" --prop color=000000 --json   # 锁黑，避免标题样式蓝色生效
```
- 不要清除/覆盖原 run 的字号、字体、加粗。
- 一次性给34个段落做：用 batch 一次提交（style + color 各一条，共 2N 条命令）。
- 应用后 get 检查：style=Heading2 生效、size/font/bold 保留、color=#000000 为本段落直接值。

## 7. 校验清单（交付前必做）

1. `officecli validate "目标.docx" --json` → no errors found。
2. `officecli query "目标.docx" 'paragraph[style=Heading2]' --json` → 数量=人名数（如34），且文本就是各人名。
3. 逐人核对：每段范围内图片数量、文件名、宽高与插入计划 100% 一致（脚本比对，不要目测）。
4. `officecli view "目标.docx" outline` → 段落/图片计数符合预期（如 204 paragraphs / 132 images）。
5. `officecli view "目标.docx" issues` → 新引入问题为 0（原有 first-line indent 类提示若备份也有，则非新增）。
6. 图片总数 = 原截图数 + 新插入张数（如 34 + 98 = 132）。

**不要用查看图片文件的方式验收**（模型无视觉），以上结构/文本校验就是权威依据。

## 8. 故障排除

- **officecli 管道 busy / 卡死**：出现在长循环连续调用时。改为分批，每批之间重新查询段落索引，或改用 batch 一次提交。
- **批处理导致段落异常**：从备份恢复，重新分批执行。
- **插入位置错乱**：始终用 paraId 或 --after 相对定位；不要跨批复用固定 /body/p[N]。
- **标题颜色变蓝**：套 Heading2 后 run 无直接颜色时颜色会继承标题样式；对 run 显式 set color=000000 即可。

## 9. 本项目实例数据（供参考）

- 34 人中：30 人 = 1 证书 + 2 身份证；4 人（某某/胡厚荣/俞媚/谭鸿）= 1 证书 + 1 身份证。
- 插入后：204 段落 / 132 图片 / 0 表格，文件约 49MB。
- 备份文件命名习惯：`人员资质截图_备份.docx`（原始版）、`人员资质截图_格式化前备份.docx`（样式修改前）。