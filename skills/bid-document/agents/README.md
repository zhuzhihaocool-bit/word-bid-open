# agents/ 目录说明（2026-11-05 起仅保留兜底入口）

## 现状

经核查，WorkBuddy 宿主并不会解析本目录下的 `laplace.yaml` / `averroes.yaml` /
`performance-writer.yaml` / `scheme-writer.yaml`——它们没有被注册成可调用的智能体：

- 官方内置技能的 agent 是 `agents/*.md` + YAML frontmatter 格式，不是 `.yaml`
- `.workbuddy/.skill-list-cache.json`（70 个技能）中没有任何一处引用这些文件名
- 全盘宿主配置无任何引用

因此**角色纪律已全部迁移到 `references/role-*.md`**，由 `SKILL.md` 的「第 1.5 步」按模块路由加载。
这才是有保证的生效路径——技能正文一定会被读取，未注册的 yaml 不会。

## 迁移对照

| 原文件 | 现位置 |
|---|---|
| `laplace.yaml` | `references/role-qualification.md` |
| `performance-writer.yaml` | `references/role-performance.md` |
| `scheme-writer.yaml` | `references/role-scheme.md` |
| `averroes.yaml` | `references/role-review.md` |
| （汇编/商务，原先无独立文件） | `references/role-assembly.md` |
| `openai.yaml` | 保留在本目录：技能入口卡片需要它 |

## 保留的 openai.yaml

`agents/openai.yaml` 是**技能选择器的入口卡片**（display_name / short_description /
default_prompt），这个位置是官方约定的，需保留。

**2026-12-03 调整**：default_prompt 原定"只写路由，不写业务纪律"，现改为**路由 + 三条最高优先级铁律**
（唯一工作副本 / 原文举证 / 版式先找历史件）。理由是这三条对应的是**代价最高的返工点**
（改错版本、按经验罗列要求被质询、自创版式被否），写在入口卡片能保证每次调用都先看到；
其余细节纪律仍在 `references/role-*.md`，不要往入口堆砌。

## 历史备份

迁移前的完整 yaml 存于 `../_backup_20261105/agents/`。
**不要再往本目录加 `.yaml` 角色文件**——宿主不认，写了也不会生效，还会造成"有两套纪律"的困惑。
