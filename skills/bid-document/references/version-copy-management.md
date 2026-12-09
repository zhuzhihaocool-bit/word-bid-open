# 投标文件版本副本管理规范

> 起因：2026-11-16 清理 D 盘，发现 `D:\工作\某某评估` 下累积 **132 个过程副本 / 6.84 GB**，
> 其中某国企单位一个项目就存了 50 个版本（6.4 GB），土地发展中心存了 62 个版本（2 GB）。
> 大模型每轮编辑都"先备份再改"，但从不清理，4 天吃掉 9.5 GB。

## 一、铁律：三层备份策略

**禁止"每次编辑都存一份完整副本"。** 按下面三层执行：

| 层级 | 存什么 | 存哪里 | 保留策略 |
|---|---|---|---|
| **L1 工作副本** | 当前正在编辑的**唯一**工作文件 | 项目根目录 `【项目名】...docx` | 始终只有 1 份，原地覆盖 |
| **L2 检查点** | 重要里程碑前的版本（定稿前、大批量替换前） | `_工作区\backup\` | **最多保留 3 份**，超出删最旧 |
| **L3 定稿** | 最终交付版 | 项目根目录 `...（定稿）.docx` | 永久保留，**必须有** |

### 关键区别

- **L1 是唯一可编辑的**。改完直接保存回 L1，不产生新文件。
- **L2 只在真正有风险的节点创建**：整章替换、批量改金额、人员大换血、格式重构。
- **L3 必须存在**，否则整个版本链失去锚点（土地发展中心就犯过这个错——62 个版本全在 outputs 里，项目根目录只有空模板）。

## 二、命名规范（强制）

### L2 检查点命名

```
_cp_<序号>_<动作简述>_<MMDD>.docx
```

✅ 正确示例：
```
_cp_01_插入资格审查材料_1113.docx
_cp_02_替换信用报告_1114.docx
_cp_03_定稿前_1116.docx
```

❌ 禁止的命名（历史上产生混乱的）：
```
_backup_用户版_20261103_1023.docx        ← 看不出改了什么
定稿_before_日期空页修_20261113.docx      ← "before"位置混乱
v7_backup_before_r8_20261018.docx        ← v7/r8 编号无意义
v8_work_backup_before_p678fix_20261019.docx  ← 过长且信息密度低
_backup_v2_1207.docx / _backup_v3_1214.docx  ← 只有数字，无法辨识
```

### L3 定稿命名

```
【某某评估】<项目全名>-<类型>-<日期>（定稿）.docx
```

**定稿必须同时存在 .docx 和 .pdf**，且放在项目根目录，不能只留在 `outputs/` 或 `_工作区/` 里。

## 三、绝对禁止删除的文件（正式文件）

文件名含以下关键词但**属于正式交付物**，任何清理脚本必须白名单排除：

| 关键词 | 真实含义 | 例子 |
|---|---|---|
| `正副本` | 证书正本+副本扫描件 | `矿业权资质-正副本-2023年已年检.pdf` |
| `副本-仅封面` | 投标文件的副本封面 | `【某某评估】...（副本-仅封面）.docx` |
| `副本` + 证照名 | 营业执照副本等法定证照 | `营业执照副本-法人变更后.pdf` |
| `定稿` 且无 `_before`/`_核对版` | 真正的定稿 | `...（定稿）.docx` |

**判据**：看文件是否在项目根目录或 `03-证明文件/`、`02-素材/` 下。这些目录里带"副本"字样的基本都是正式文件。

## 四、清理时的安全流程

### 第一步：dry-run 分类

```powershell
# 列出所有疑似副本
$ver = Get-ChildItem $proj -Recurse -File -Force |
  Where-Object { $_.Name -match 'before|_backup|_rollback|改.*前|定稿_|备份|副本' -and
                 $_.Extension -match '\.(docx|doc|pdf|xlsx|zip)$' }

# 白名单排除（关键！）
$safe = $ver | Where-Object {
  $_.Name -notmatch '正副本|副本-仅封面|营业执照副本'
}
```

### 第二步：确认定稿存在（硬门槛）

**删除任何版本前，必须先验证项目根目录有定稿文件。** 没有定稿 → 停止，先补定稿。

```powershell
$final = Join-Path $proj '【某某评估】...（定稿）.docx'
if (-not (Test-Path $final)) { Write-Error '定稿不存在，禁止清理'; exit 1 }
```

### 第三步：优先整目录删除

比起逐个文件删，**删整个备份目录更安全**：
```
_工作区\backup\      ← 整个删
_工作区\04-备份\      ← 整个删
.workbuddy\analysis\ ← 整个删
outputs\（保留最后一版，其余删）
```

### 第四步：清回收站

**本机 safe-delete 会把删除送进回收站**（连 `[System.IO.File]::Delete()` 也会）。
不清理回收站 = 空间没释放。必须执行：

```powershell
Get-ChildItem 'D:\$RECYCLE.BIN' -Directory -Force | ForEach-Object {
  $sid = $_.FullName
  Get-ChildItem $sid -Recurse -File -Force | ForEach-Object {
    try { if($_.Attributes -band [System.IO.FileAttributes]::ReadOnly){
      $_.Attributes = $_.Attributes -band (-bnot [System.IO.FileAttributes]::ReadOnly) } } catch {}
  }
  Get-ChildItem $sid -Recurse -File -Force | ForEach-Object { try{[System.IO.File]::Delete($_.FullName)}catch{} }
  Get-ChildItem $sid -Recurse -Directory -Force | Sort-Object { $_.FullName.Length } -Descending |
    ForEach-Object { try{[System.IO.Directory]::Delete($_.FullName,$false)}catch{} }
}
```

## 五、大模型执行纪律（写进每轮编辑循环）

### 编辑前

1. **检查 L1 是否存在**。存在 → 直接编辑它，**不创建新文件**。
2. 判断本次编辑是否属于"高风险节点"（整章替换/批量改金额/人员大换血/格式重构）。
   - 是 → 创建 L2 检查点，用规范命名。
   - 否 → **直接改 L1，不留副本**。

### 编辑后

3. **检查 L2 数量**。超过 3 份 → 删除最旧的，保持 ≤3。
4. 不要在 `outputs/`、`_工作区/` 里累积同名不同版本号的文件。

### 交付时

5. 生成 L3 定稿（.docx + .pdf），放项目根目录。
6. **清理 L2**：定稿确认无误后，`_工作区\backup\` 可整体删除。
7. `outputs/` 只保留最后一版，其余全删。

## 六、各项目当前状态（2026-11-16 清理后）

| 项目 | 定稿 | 已清理 |
|---|---|---|
| 某国企单位 | `【某某评估】某国企单位-投标文件-20261117（定稿）.docx` 211 MB | 删除 backup 18 个 + 04-备份 22 个 + 10 个散落副本 |
| 某化工集团 | `..._高清版v8.docx` 250 MB | 删除 `.workbuddy\analysis` 1,981 个文件（2.56 GB） |
| 土地发展中心 | `..._v1.73_20261026（定稿）.docx` 31 MB | 删除 outputs 中 v1.2~v1.72 共 141 个文件（2.26 GB） |

## 七、相关工具

- `scripts/` 下暂无专门的副本清理脚本，需要时按本文第四节的流程手写。
- 若要固化，建议做成 `scripts/prune_bid_copies.py`，参数：`--project <path> --dry-run --keep-final`。

## 八、历史教训

**2026-11-16**：D 盘 4 天从 27.36 GB 掉到 17.88 GB（-9.48 GB）。
- 回收站 4.50 GB（删了没清）
- 版本副本 6.84 GB（某国企单位 50 个、土地发展中心 62 个）
- 清理后回到 30.49 GB

**核心问题**：大模型把"备份"当成安全动作，但没意识到"备份也是要占空间的"。
**修正**：备份是**有成本的**，只在真正需要回滚的节点才做，且必须限数量。
