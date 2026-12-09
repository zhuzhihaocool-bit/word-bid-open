# -*- coding: utf-8 -*-
"""身份证OCR取出生年月/身份证号（Windows.Media.Ocr）
用途：投标人员简历表需要"出生年月"，协会网站不显示，需从身份证图片读取。
流程：PIL放大3倍(必要时旋转90°) -> 复制到ASCII路径 -> PowerShell调用Windows.Media.Ocr识别 -> 解析输出。

依赖: 仅Windows + 系统中文OCR语言包（TryCreateFromUserProfileLanguages 成功即可）
用法:
    python ocr_idcard.py <图片1> [图片2 ...] [--out DIR] [--rotate90 图片3 ...]
    python ocr_idcard.py --dir C:/temp/idcards           # 目录内全部图片
输出:
    <out>/ocr_texts.json  文件 -> 识别文本
    <out>/ocr_<basename>.txt  每图文本（便于人工查看）
已知要点:
- Windows.Media.Ocr 对含中文路径的文件 GetFileFromPathAsync 可能失败 -> 先复制到ASCII临时目录
- 身份证正反面：正面含 姓名/性别/出生/公民身份号码；背面含 签发机关/有效期
- 竖版图片(如扫描件旋转)需 --rotate90 后再识别
"""
import os, sys, io, json, argparse, tempfile, subprocess, glob
try:
    from PIL import Image
except ImportError:
    sys.exit("需要 Pillow: pip install pillow")

PS_TEMPLATE = r"""
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Foundation, ContentType=WindowsRuntime]
$null = [Windows.Storage.StorageFile, Windows.Foundation, ContentType=WindowsRuntime]
function Await($WinRtTask, $ResultType) {
    $asTask = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]
    $netTask = $asTask.MakeGenericMethod($ResultType).Invoke($null, @($WinRtTask))
    $netTask.Wait(-1) | Out-Null
    $netTask.Result
}
$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
if (-not $engine) { Write-Output "NO_OCR_ENGINE"; exit 1 }
$dir = "%DIR%"
$out = "%OUT%"
New-Item -ItemType Directory -Path $out -Force | Out-Null
Get-ChildItem $dir -File | Where-Object { $_.Extension -match '^[.]?(png|jpe?g|bmp)$' } | Sort-Object Name | ForEach-Object {
    try {
        $file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($_.FullName)) ([Windows.Storage.StorageFile])
        $stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
        $decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
        $bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
        $result = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
        $txt = $result.Text
        $base = [System.IO.Path]::GetFileNameWithoutExtension($_.Name)
        Set-Content -Path (Join-Path $out ($base + ".txt")) -Value $txt -Encoding UTF8
        Write-Output ("{0} chars={1}" -f $_.Name, $txt.Length)
        $stream.Dispose()
    } catch { Write-Output ("{0} ERR {1}" -f $_.Name, $_.Exception.Message) }
}
Write-Output "DONE"
"""


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("images", nargs="*", help="图片路径或 --dir 指定目录")
    ap.add_argument("--dir", help="目录：处理其中全部图片")
    ap.add_argument("--out", default=os.path.join(tempfile.gettempdir(), "ocr_out"), help="输出目录(文本)")
    ap.add_argument("--tmp", default=os.path.join(tempfile.gettempdir(), "ocr_work"), help="ASCII中间目录")
    ap.add_argument("--rotate90", nargs="*", default=[], help="需旋转90°的图片(竖版身份证)")
    ap.add_argument("--scale", type=int, default=3, help="放大倍数(默认3)")
    args = ap.parse_args()

    files = list(args.images)
    if args.dir:
        for ext in ("*.jpg", "*.jpeg", "*.png", "*.bmp"):
            files += glob.glob(os.path.join(args.dir, ext))
    files = [f for f in files if os.path.exists(f)]
    if not files:
        sys.exit("未提供有效图片")

    # 1) 预处理：放大(可选旋转) -> ASCII临时目录
    work = args.tmp
    if os.path.exists(work):
        import shutil; shutil.rmtree(work)
    os.makedirs(work)
    mapping = {}
    for i, f in enumerate(files, 1):
        im = Image.open(f)
        if f in args.rotate90:
            im = im.transpose(Image.ROTATE_90)
        w, h = im.size
        im = im.resize((w * args.scale, h * args.scale), Image.LANCZOS)
        dst = os.path.join(work, f"img_{i:03d}.png")
        im.save(dst)
        mapping[os.path.basename(dst)] = f

    # 2) 写PS脚本并执行（脚本本身放ASCII路径）
    ps_path = os.path.join(work, "ocr.ps1")
    ps = PS_TEMPLATE.replace("%DIR%", work.replace("\\", "\\\\")).replace("%OUT%", args.out.replace("\\", "\\\\"))
    with open(ps_path, "w", encoding="utf-8") as fp:
        fp.write(ps)
    r = subprocess.run(["powershell", "-ExecutionPolicy", "Bypass", "-File", ps_path],
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    print(r.stdout[-1500:])
    if "NO_OCR_ENGINE" in r.stdout:
        sys.exit("系统无可用中文OCR语言包")

    # 3) 汇总结果
    texts = {}
    for name in sorted(os.listdir(args.out)):
        if name.endswith(".txt"):
            base = os.path.splitext(name)[0]
            src = mapping.get(base + ".png", base)
            texts[src] = open(os.path.join(args.out, name), encoding="utf-8").read()
    with open(os.path.join(args.out, "ocr_texts.json"), "w", encoding="utf-8") as fp:
        json.dump(texts, fp, ensure_ascii=False, indent=1)
    print("texts saved:", os.path.join(args.out, "ocr_texts.json"))


if __name__ == "__main__":
    main()
