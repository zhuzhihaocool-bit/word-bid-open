# 知识库上传/下载的坑与解法

## 下载（export）

```python
POST https://ima.qq.com/openapi/wiki/v1/export_media_for_ima_sandbox
headers: ima-openapi-clientid / ima-openapi-apikey
body: {"media_id": ...}
# 字段在 data.media_content_url_info.url + .headers（不是 export_url！）
# 用 curl -L -o out -H "X-IMA-...: ..." 下载
```

## 上传（upload_file.py 三步）

`create_media`（拿 media_id + cos_credential）→ COS PUT（自算签名）→ `add_knowledge`（关联到库/文件夹）。
支持 `--folder-id` 直接落文件夹；重名自动加时间戳。

### ⚠️ 单文件硬上限 100MiB

实测 100MB 成功、104MB 失败，COS 返回 **HTTP 403 AccessDenied**（凭证有效，服务端策略限制单次PUT大小）。

**解法（无损内容、实测省47MB）**：docx 是 zip 容器，解包后用 Pillow 重压缩 `word/media` 里的大图：
- JPEG：`Image.open(p).convert('RGB')`，长边>1600px 等比缩到1600，`save(JPEG, quality=82, optimize=True)`，仅当新文件更小时覆盖；
- PNG 保持不动（避免透明度/文字发糊）；
- 重打包 `zip -q -9 -r -X out.docx '[Content_Types].xml' _rels docProps word customXml`；
- 实测 104MB→68.8MB 一次通过。**重打包后再用 python-docx 打开校验完整性**。

### ⚠️ 不要走 multipart 分片

COS InitiateMultipartUpload 能 200 成功拿到 UploadId，但分片 PUT 签名始终 SignatureDoesNotMatch（url参数签名多次调试不通）——**不要在此浪费时间**，直接走图片压缩。

### ⚠️ create_media 不支持外部 cos_key

传 `"cos_key": ...` 字段会被忽略并重新发凭证；`add_knowledge` 也会报"文件未上传"。

## 跨库/跨文件夹移动（move_knowledge）

```python
POST openapi/wiki/v1/move_knowledge
body: {src_knowledge_base_id, dst_knowledge_base_id, dst_folder_id,
       src/dst_knowledge_base_name(校验用), infos:[{media_id}]}
# 最多10个/次；不可逆，移动前向用户报目标文件夹
```
上传到根目录后也可 move 到目标文件夹。移动后 `get_knowledge_list` 复核。

## 其他坑

- `search_knowledge_base` 返回字段是 `info_list[].kb_id`；
- 脚本内并发请求限流：间隔≥0.35s，失败重试；
- 媒体类型映射：1 PDF / 3 Word / 5 Excel / 9 图片 / 99 文件夹；
- 知识库 API 无删除能力——上传错文件只能请用户在客户端手动删。

## 复用底稿归档：批量上传"材料复用知识库"（项目收尾SOP）

场景：项目交付后，把可复用底稿（成果docx/xlsx、md筛选记录、工作脚本、知识库清单快照）归档到专门知识库，供下个项目直接检索复用。

### 步骤

1. **先建分类文件夹**再批量传（推荐4类：`01-文档成果` / `02-md清单与筛选记录` / `03-脚本工具` / `04-清单快照`），记下各 folder_id。
2. **扩展名预检**（check_file 白名单+魔数双重校验）：
   - 可直传：pdf / doc(x) / ppt(x) / xls(x) / csv / **md** / txt / 图片 / 音频 / html / epub / xmind
   - **不可直传：.py / .json / .zip**（报"无法识别的文件扩展名…且文件签名未知"，重试无用）
3. **不可传类型的转换规则**（保内容、防markdown渲染膨胀）：
   - .py → .md：把**文件头两行**（`#`注释/文档字符串首行）替换为 `# [tool-script, packaged for reuse]`，命名 `tool_<原名>.md`；否则 `# 注释` 行会被markdown渲染成一级标题堆。
   - .json → .md：行首插入一行 `# [kb-inventory snapshot; data not natural markdown offline]`，命名 `<原名>.md`（json内容不包装代码块，保证全文检索命中）。
   - .zip → 无法转换，写**《内容清单.md》**（目录结构+每个文件作用一段）替代上传；zip本体留在本地目录随复用包交付。
4. **批量上传**：用 `scripts/kb_batch_upload.py`（内核 = `import upload_file; upload_file.upload_file_to_knowledge_base(path, kb_id, None, folder_id)`；间隔0.35~0.4s；失败重试2次；`is_repeated`/文件夹不存在类错误不重试直接记失败清单）。
5. **复核**：get_knowledge_list 逐文件夹清点数量与文件名。参数坑：`limit` 必填且 ∈(0,50]；`cursor` 是**字符串**（首传 `""`，翻页传 `next_cursor`）；返回 `data.knowledge_list / next_cursor / is_end`；`folder_id` 可选（缺省=根目录）。

### 版本更替限制（重要）

- **重名不会覆盖**：自动加时间戳（如 `README_怎么复用_20260929_075554.md`），库中并存新旧两版；
- API 无删除（delete/remove_knowledge 均 404）→ 更新文件用新名重传（如 `_v2`），并提醒用户在客户端手动删旧版；
- 归档 README 是复用入口，必须包含：**kb_id + 各folder_id对照表、定稿版业绩组合**（防止下个项目误拿旧版组合）、复用三步法。

### 实测数据（2026-09-29 南开项目）

- 67个文件全部成功：11个docx/xlsx（最大38MB直传OK）+ 46个转md（10 py + 1 zip内容清单 + 42 json）+ 4个原生md；
- 100MiB 硬上限只对媒体/大文件是坑，常规docx/xlsx/md无感；
- 上传前后各跑一次清点脚本，防静默失败。
