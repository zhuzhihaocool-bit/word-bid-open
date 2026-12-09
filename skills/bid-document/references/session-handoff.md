# 分模块会话编排（跨会话交接 SOP）

> 适用：单份投标文件需要跨多个会话完成（资质 / 人员 / 业绩 / 方案 / 汇编 / 终审）。
> 解决的不是"模型不够聪明"，而是**上下文窗口装不下整个标书工程**，且**换会话就丢进度**。

---

## 一、先分清两个概念（**这是本方法论最容易走错的地方**）

| 概念 | 承载什么 | 生命周期 |
|---|---|---|
| **技能（SKILL.md + references/）** | 角色方法论 + 工具链纪律 | 长期，跨项目复用 |
| **会话（conversation）** | 一次上下文窗口 | 短期，做完即归档 |
| **状态中枢（state.yaml）** | 进度 / 口径 / 产出路径 / 待决 | 长期，跟着项目走 |

### 已证伪的假设：`agents/*.yaml` 不会被注册成智能体

2026-11-05 核查结论（**不要再按旧认知写新文件**）：

- 官方内置技能的 agent 是 `agents/*.md` + YAML frontmatter，**不是 `.yaml`**
- 官方技能标准结构为 `SKILL.md` + `references/` + `scripts/` + `templates/`，**`agents/` 不在其中**
- `.workbuddy/.skill-list-cache.json`（70 个技能）中**没有任何一处**引用 `laplace/averroes/scheme-writer/performance-writer`
- 全盘宿主配置无任何引用

**推论：把纪律写进 `agents/*.yaml` 是无效动作。** 靠"派发子智能体"来分工，实质是主线程按提示词模板（`subagent-template.md`）临时派活，不是注册机制。

### 正确做法：角色 = 一个 md 文件 + 一套纪律

角色纪律放在 `references/role-*.md`，由 `SKILL.md` 的「第 1.5 步」按模块路由加载：

| 角色 | 模块 | 文件 |
|---|---|---|
| 资质填充 | M1 / M2 | `role-qualification.md` |
| 业绩整理 | M3 | `role-performance.md` |
| 方案撰写 | M4 | `role-scheme.md` |
| 收口（汇编+商务） | M6 / M5 | `role-assembly.md` |
| 文档审查 | M7 | `role-review.md` |

**收益**：SKILL.md 常驻正文不含角色细节，只留一张路由表；干 M4 就只加载 `role-scheme.md`，
另外 4 个角色的纪律不进上下文。拆分前 5 份纪律合计 25.8KB 全部常驻，现在按需取用。

### 智能体 / 会话 / 状态的正确分工

| 想做的事 | 该动哪一层 |
|---|---|
| 换项目类型、增删模块 | 模块库 `module_profiles/*.yaml` |
| 增删角色、改工具链纪律 | `references/role-*.md` |
| 记进度、口径、缺口 | 项目 `04-过程文档/state.yaml` |
| 拆上下文 | 开会话（一个会话只干一个模块） |

**不需要"一个模块配一个智能体注册"。** 一个会话干一个模块，换模块就换角色文件——这是唯一可靠的分工方式。

---

## 二、状态中枢：模块库 + 项目状态（两层）

模块定义**不写死在项目里**。固定骨架放模块库，项目只写差异——换项目类型时不用重写，只换一个 `profile`。

### 1. 模块库 `module_profiles/`（固定部分）

按项目类型组织，支持 `extends` 继承：

| 模块库 | 适用项目 | 提供模块 |
|---|---|---|
| `base` | 所有项目 | M0 解析 / M6 汇编 / M7 终审 |
| `appraisal-library` | 评估机构入库、框架协议、备选库 | + M1 资质 / M2 人员 / M3 业绩 / M4 方案 / M5 商务 |

**新增项目类型**：复制 `module_profiles/_template.yaml` → 改名 → 在 `modules` 下增删 → 项目 `state.yaml` 写 `profile: <名>`。
编号约定：**M0 解析 / M6 汇编 / M7 终审 为保留号**，业务模块占 M1–M5；超过 5 个业务模块时用 `add-module` 分配 M51、M52。

### 2. `04-过程文档/state.yaml`（项目层，灵活，单一事实源）

每个模块一个块，**只写与模板不同的部分**：

| 写法 | 效果 |
|---|---|
| 不写该模块 | 完全用模块库默认值 |
| 写同名 id（只填 `state` + `inputs`） | 覆盖这两个字段，其余继承模板 |
| 写模板里没有的 id | 项目独有模块（`add-module M51 "澄清答疑"`） |

模块六字段（全部可被项目覆盖）：

| 字段 | 作用 | 常见错误 |
|---|---|---|
| `state` | todo / doing / blocked / done | done 了但待决没关 → check 会报 |
| `inputs` | **本模块唯一允许读的上下文** | 写成"招标文件全文"，等于没设边界 |
| `outputs` | 交付物路径 | 空着就标 done → 无证据 |
| `handoff` | 交接单路径 | done 了但交接单没写 → 下一会话接不上 |
| `must_do` | 招标口径要点（不是流程描述） | 写成"整理人员材料"，等于没约束 |
| `open_questions` | 待决事项 + 归属模块 | 只写在聊天里 = 会丢 |

> `set` / `note` 打到模块库里的模块时，会自动把它物化进项目 `state.yaml` 再改，不必手动抄一遍。

### 3. `04-过程文档/modules/<MID>-<名称>.md`（交接单，≤60 行）
会话收尾时写。**下一会话优先读交接单，而不是重新读 inputs**。固定五段：

```markdown
# M2 人员 · 交接单（2026-11-04）
## 产出
- 绝对路径 + 页数 + 覆盖的 req_ids
## 已定口径（后续模块必须遵守，不要重新讨论）
- 例：项目负责人 = XXX；其他人员实配 11 人
## 未解决缺口
- 缺什么、卡在哪、谁能给
## 下一步（下一个会话从哪里开始）
## 踩过的坑
```

---

## 三、会话开场：默认自动，不必每次交代

**正常情况下你什么都不用发。** 三层保障会把它变成默认动作：

1. `SKILL.md` 顶部「会话启动检查（强制）」——技能一加载就先读到；
2. 每个 agent 的 `default_prompt` **第一行**是「第 0 步·强制」——不是写在末尾；
3. 工具本身能自动兜底：没 state 就 `init`，有 state 就 `slice` 并**自动附上上次交接单**。

只有一种情况需要你手动说话——agent 没按第 0 步走（比如你直接问了个小问题，它跳过了检查）。这时补一句：

```
先跑 bid_state.py status 看进度，再按 M2 的 slice 干活。
```

新项目第一次进来（工作区还没有 state），工具会自己建：

```bash
python ~/.workbuddy/skills/bid-document/scripts/bid_state.py init \
  --profile appraisal-library --name "<项目名>" --code "<编号>" --purchaser "<采购人>"
```

生成的是**完整骨架**：profile 里的模块全部展开，`must_do` 从模块库带出，`inputs` 留空等你说真话。
建完只要补两处：`project.open_time` 和 `project.main_docx`。

工具命令：

```bash
python ~/.workbuddy/skills/bid-document/scripts/bid_state.py init      # 建骨架（新项目）
python ~/.workbuddy/skills/bid-document/scripts/bid_state.py status      # 看板
python ~/.workbuddy/skills/bid-document/scripts/bid_state.py slice M2    # 开场包（含上次交接单）
python ~/.workbuddy/skills/bid-document/scripts/bid_state.py set M2 done # 回写
python ~/.workbuddy/skills/bid-document/scripts/bid_state.py note M2 "…" # 记待决
python ~/.workbuddy/skills/bid-document/scripts/bid_state.py check       # 体检
python ~/.workbuddy/skills/bid-document/scripts/bid_state.py profiles    # 列出模块库
python ~/.workbuddy/skills/bid-document/scripts/bid_state.py add-module M51 "澄清答疑" --agent 商务
```

`slice` 输出的内容可直接粘贴给新会话——这就是"把方法论固化成动作"的落地点。

---

## 四、什么时候必须开新会话（判断标准）

| 场景 | 处理 |
|---|---|
| 换模块（人员 → 业绩） | **必须新开**。上下文里残留上一个模块的材料会干扰判断 |
| 同模块内继续同一批材料 | 同会话继续，别来回切 |
| 主投标文件需要整册检查 | **必须新开**收口会话，禁止在模块会话里顺带做 |
| 方案改到第 3 轮以后 | 新开，只带交接单 + 上一版 PDF，不带前几轮讨论 |
| 中途用户改了范围（如剔除某业绩） | 同会话即可，但**必须立即回写 state + 交接单**，否则下轮会做反 |

---

## 五、收口会话的三不原则

汇编/终审会话最容易再次撞上下文墙，因为要"看全册"。纪律：

1. **不读模块正文**——只读 `state.yaml` 的 outputs 路径，用 `structure_setup` / `docx_merge` 直接操作文件，正文不进对话。
2. **不读招标全文**——只读 M0 产出的要求矩阵（它已经是压缩后的要求切片）。
3. **不重做模块内决策**——发现模块内容有问题，记入待决、回退给对应模块会话，不在收口会话里现场改内容（改了没人复核）。

收口会话的输入只有三样：`state.yaml`、各模块交接单、当前主文件路径。

---

## 六、交接契约落在哪里（2026-11-05 修正）

**不写进 `agents/*.yaml`**（宿主不解析，写了无效）。正确位置：

1. **`SKILL.md` 顶部「会话启动检查」**——技能一加载必读，这是唯一有保证的层
2. **`references/role-*.md` 每篇的「第 0 步·强制」+「收尾三项」**——干哪个模块读哪篇
3. **`bid_state.py` 本身**——`slice` 自动附上次交接单，不依赖对方"记得去读"

统一措辞（已在各 role 文件中落地）：

```
【第 0 步·强制】
python <skill>/scripts/bid_state.py status     # 确认模块
python <skill>/scripts/bid_state.py slice <MID>  # 取上下文包（含上次交接单）
没有 state.yaml → 先 init。未完成不得开始写内容。

【收尾三项·缺一不可】
1. 写交接单 04-过程文档/modules/<MID>-<名称>.md
2. python <skill>/scripts/bid_state.py set <MID> done
3. 未关闭的问题 → bid_state.py note <MID> "…"
禁止：替其他模块做决定；交接单未写就声称完成。
```

角色专属附加条款（已写进对应 role 文件）：

| 角色 | 附加条款 |
|---|---|
| 审查（M7） | **只审不改**，问题按模块 id 归类，改动回退模块会话 |
| 收口（M5/M6） | **不读模块正文与招标全文**，只读 state + 交接单 + 当前主文件 |
| 资质（M1/M2） | 记「哪个附件、第几页、多少张图」 |
| 业绩（M3） | 每份业绩给「文件路径 + 起止页 + 证据形态」 |
| 方案（M4） | 每章记「章节名 / 对应评分项 / 字数 / 页数」 |

---

## 七、MCP 层要不要动

**不需要新增业务工具。** 现有 23 个 word-bid 工具已经覆盖"操作文件"的能力，
缺的只是"操作状态"的能力，而状态用 CLI 脚本即可（改 state 是低频动作，不值得常驻服务）。

若后续要注册成 MCP 工具，只加一个 `bid_state`（status/slice/set/note/check），
参数与 CLI 一一对应，不要包更多语义——工具越薄，越好维护。

---

## 八、和既有方法论的关系

本 SOP 是**编排层**，不替代任何既有文档：

- 要求怎么拆 → `references/audit-methodology.md`（FR 二值判定）、要求矩阵
- 业绩怎么筛 → `references/performance-inventory-and-combination.md`
- 人员怎么核 → `references/personnel.md`、bid-personnel 技能
- 方案怎么写 → `references/service-plan-writing.md`
- 交付前怎么审 → `references/review-and-submission.md`

编排层只回答一个问题：**这次会话该读什么、该写什么、下一会话从哪接。**

---

## 九、为什么这些检查要"强制 + 放开头"

| 做法 | 原因 |
|---|---|
| 写进 `SKILL.md` 顶部而不是 `references/` | 技能加载时正文必读，`references/` 可能不被打开 |
| 放 agent 提示词的**第一行**而不是末尾 | 提示词已有 2000–3800 字，写在末尾会被淹没 |
| 没有 state 就自动 `init` | 靠人记得建 = 新项目启动必漏，漏了就等于没有 |
| `slice` 自动附上次交接单 | 交接单是**压缩后的判断**，比原始材料省几十倍上下文，应优先于 inputs |
| 收尾做成三项清单 | "我完成了" 和 "下一个人能接上" 是两件事 |

**已知局限（如实记录）**：这套机制只在 **bid-document 技能被加载**时生效。如果会话从一句闲聊或一个独立小问题开始，技能没加载，第 0 步不会触发——此时靠用户在需求里带上"投标/标书/资格审查"等词把技能拉起来。

要做到"任何会话都自动注入"，需要 host 级 session-start hook，但那会污染所有非投标会话（每次开新对话都跑一次投标检查），代价大于收益，暂不实施。
