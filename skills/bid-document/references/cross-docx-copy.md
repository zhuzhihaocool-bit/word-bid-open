# 跨文档复制：三大坑与 scope 铁律

> 2026-11-16 沉淀｜某国企单位项目实测，排查 6 轮、踩坑 4 次
> 工具：`word-bid:copy_block`（scripts/copy_block.py）

---

## 一、什么时候用

用户说"把上次那份的营业执照搬过来""这章从国弘那个标书里整块拿过来""内控制度照搬"——
只要涉及**从一个 docx 搬整块内容到另一个 docx**，就用 `copy_block`，不要手写脚本。

```python
# 1) 先摸底，看源文档结构
copy_block(src="国弘投标文件.docx", dst="", list_only=True)
# → [{idx:168, kind:"para", style:"Normal", imgs:0, text:"内部控制制度"}, ...]

# 2) 干跑确认要复制什么
copy_block(src=..., dst=..., h2="内部控制制度", after_h2="十二、荣誉资质", dry_run=True)

# 3) 实跑
copy_block(src=..., dst=..., h2="内部控制制度", after_h2="十二、荣誉资质", dry_run=False)
```

复制对象可以是：
- `h1` — 复制整章（自动跳过 H1 标题本身，保留其下所有 H2 + 图片）
- `h2` / `h3` — 复制该小节（含标题自身）
- `range="171-174"` — 精确段落区间

插入位置建议用 `after_h2`（插到目标某 H2 小节的**末尾**），比 `after_h1` 更不容易插错。

---

## 二、三大坑（少处理一个，Word 就报"文件已损坏"）

### 坑① PAGEREF 域指向源文档书签

**现象**：复制后 Word 报「文件可能已经损坏」，用 OpenAndRepair 能修但内容丢失。

**原因**：源文档目录用的 `{ PAGEREF _Toc244614979 \h }` 域，书签 `_Toc244614979`
只存在于源文档。拷到目标后，域还在、书签没了 → Word 判定文档结构非法。

**处理**：删除所有含 `w:fldChar` / `w:instrText` 的 run 整段。

```python
def strip_fields(el):
    for r in list(el.iter(qn("w:r"))):
        if r.find(qn("w:fldChar")) is not None or r.find(qn("w:instrText")) is not None:
            r.getparent().remove(r)
```

**注意**：不要用正则正体匹配整个域区间（`begin` → `separate` → `end`），
跨段落时正则极易把 `</w:p>` 一起吃掉，导致 XML 标签不匹配。
**按 run 粒度删**最安全。

### 坑② 超链接 r:id 指向源文档外部关系

**现象**：同上，文件损坏。

**原因**：`<w:hyperlink r:id="rId16">` 里的 `rId16` 是源文档 `document.xml.rels`
里的外部链接关系。目标文档没有这个 rId → 悬空引用。

**处理**：把 `w:hyperlink` 解包，子 run 提升为普通顺位元素，丢掉 `r:id` / `w:anchor`。

```python
def unwrap_hyperlinks(el):
    for h in list(el.iter(qn("w:hyperlink"))):
        parent = h.getparent()
        idx = list(parent).index(h)
        for child in list(h):
            h.remove(child); parent.insert(idx, child); idx += 1
        parent.remove(h)
```

### 坑③ 图片挂载 + docPr 重号

**现象**：文件能生成，但 Word 打不开；或者图片全部丢失。

**三个子问题**：

**3.1 图片 part 必须真正注册进 package**

`OpcPackage.parts` 是**只读 property**，内部对 rels 图做深度遍历。
用 `Part(...) + pkg.parts.append(...)` 是**无效**的——`append` 不报错，
但 part 不会落盘，保存后 rels 指向不存在的 media 文件。

❌ 错误做法：
```python
from docx.opc.part import Part
new_part = Part(PackURI("/word/media/wc1.png"), ct, blob, pkg)
pkg.parts.append(new_part)          # 不报错，但没用
rid = td.part.relate_to(new_part, IMG_REL)
```

✅ 正确做法（走官方 API）：
```python
rid, img = td.part.get_or_add_image(io.BytesIO(blob))
```
`StoryPart.get_or_add_image()` 内部 = `package.image_parts.get_or_add_image_part()`
+ `relate_to()`，会正确把 ImagePart 挂到 rels 图上。

**附带好处**：它按 SHA1 去重。如果目标文档已有同内容图片（比如两家标书都用了
同一张营业执照扫描件），会复用原有 part，不重复占体积。

**3.2 docPr id 必须全局唯一**

`<wp:docPr id="5883">` deepcopy 后会带入源文档的 id，与目标文档已有 id 撞车。
Word 对重复 docPr id 的容忍度是 0。

处理：只给新增块里的 docPr 分配新 id，从 `max(现有id)+1` 起递增。

**3.3 w14:paraId / textId 冲突**

源段落的 `w14:paraId="0097A2D8"` 是文档内唯一标识。跨文档复制必然撞车。
处理：新增块内全部删掉这两个属性即可（Word 会自动补）。

---

## 三、scope 铁律（最贵的一课）

**后处理只能作用于本次新增的块，绝不能遍历整个 body。**

这次踩的坑：写了个"全文 docPr 重编号 + 全文 anchor 转 inline"的收尾函数，
看起来是"顺手清理一下"，实际上：

| 动作 | 后果 |
|---|---|
| 全文 docPr 重编号 | 原文档 510 张图的 id 全换 → 与 bookmark/节引用脱钩 |
| 全文 anchor → inline | 页眉 LOGO、红章的浮动图变内联 → 版面崩坏 |

结果：连**零图片的纯文字块**复制后文件都打不开。
排查了 6 轮（换图片 API、查 ContentTypes、查 rels 重复、查 pPr/rPr 顺序…）
才定位到"是后处理函数把原文档改坏了"。

最小可复现验证方法：
```python
# 只 deepcopy 一段纯文字，不做任何后处理，直接 addnext + save
# → 如果能打开，说明问题在收尾函数；打不开才查块本身
```

**正确写法**：
```python
added = []                      # 收集本次新增的元素
for j in range(a, b):
    new_el = copy.deepcopy(sitems[j]._element)
    ...清理...
    cur.addnext(new_el)
    added.append(new_el)

fix_anchors_to_inline(td, scope=added)   # 只处理新增块
renumber_docpr(td, scope=added)          # 只给新增块分配新 id
```

---

## 四、复制完必做的三项自检

```python
with zipfile.ZipFile(out) as z:
    names = z.namelist()

    # 1) zip 内不能有重名条目（relate_to 复用同名 media 的经典症状）
    dup = [x for x, c in Counter(names).items() if c > 1]

    # 2) PAGEREF 不能指向不存在的书签
    refs = set(re.findall(r"PAGEREF (\S+?)[ \\]", xml))
    bms  = set(re.findall(r'w:bookmarkStart[^>]*w:name="([^"]+)"', xml))
    dangling = [r for r in refs if r not in bms]

    # 3) 图片关系必须一一对应
    img_rels = dict(re.findall(r'Id="(rId\d+)"[^>]*Type="[^"]*image"[^>]*Target="([^"]+)"', rels))
    used = set(re.findall(r'r:embed="(rId\d+)"', xml))
    missing = used - set(img_rels)      # 引用但未声明
    bad_t  = [t for t in img_rels.values() if "word/" + t not in names]   # target 不存在
```

⚠️ **PAGEREF 本身不是问题**——目标文档自带目录也会有 PAGEREF。
只有「指向不存在的书签」才是问题。别一看 `count("PAGEREF") > 0` 就报警。

---

## 五、Word 可打开性验证的正确姿势

COM 环境有个大坑：**Word 进程残留会让好文件也打不开**，
报错信息全是 `远程过程调用失败` / `Open.ComputeStatistics` / `命令失败`，
跟文件本身毫无关系。

**错误排查姿势**（浪费了很多时间）：
```python
app = w.Dispatch('Word.Application')   # 可能复用到卡住的旧进程
doc = app.Documents.Open(path)         # 报"遇到错误" → 误判文件损坏
```

**正确姿势**：用 PowerShell 独立进程，每次新建 COM 对象、测完即 Quit：

```powershell
Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Seconds 3
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
try {
    $d = $w.Documents.Open($tmp, $false, $true)   # $true = ReadOnly
    Write-Output ("OK pages=" + $d.ComputeStatistics(2))
    $d.Close(0)
} catch { Write-Output ("FAIL: " + $_.Exception.Message) }
try { $w.Quit() } catch {}
```

**判读要点**：
- 报「文件可能已经损坏」→ 大概率真损坏
- 报「遇到错误」「命令失败」「远程过程调用失败」→ **先怀疑进程**，重启 Word 再测
- **必须同时测基线文件**：基线能开、新文件不能开，才是真问题

---

## 六、决策树

```
要跨文档搬内容
├─ 只是几张图 → extract_docx_images 提原图，再 insert_images 插入
├─ 是整个表格/章节 → copy_block（本工具）
└─ copy_block 后 Word 打不开
   ├─ 基线文件也打不开 → 进程问题，重启 Word 再测
   ├─ 基线能开、新文件不能开
   │  ├─ 纯文字块也失败 → 查后处理函数是否遍历了全文（本节第三条）
   │  ├─ 含图失败 → 查 services：get_or_add_image 是否真的调用了
   │  └─ 查 zip 重名 / 悬空书签 / 悬空 rId（本节第四条）
   └─ 都过了还是不行 → 用 OpenAndRepair 打开后另存，反查 Word 修了什么
```

---

## 七、重量级提醒

221MB / 557 页的文档做 python-docx 往返（读+原样存）**是安全的**，
往返后字节数不变、Word 能正常打开。不要因为文件大就怀疑往返有问题。

真正会出事的是「改了什么」。验证顺序永远是：
1. 原样往返 → 能开？
2. 只 copy 一段纯文字 → 能开？
3. 加图片 → 能开？
4. 加后处理 → 能开？

每一层都验，出问题立刻知道是哪一层引入的。
