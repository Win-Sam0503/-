"""把 index.html + data.js + img/ 打包成單一檔案。
用法：
  python build_single.py            → 手語字典_手機版.html（PNG 內嵌，可離線用手機瀏覽器開）
  python build_single.py --artifact → artifact_page.html（WebP 內嵌、拿掉 html/head/body 外框，給 Claude artifact 發佈用）
"""
import base64, io, json, os, re, sys

here = os.path.dirname(os.path.abspath(__file__))
art = "--artifact" in sys.argv
html = open(os.path.join(here, "index.html"), encoding="utf-8").read()
data = open(os.path.join(here, "data.js"), encoding="utf-8").read()

paths = sorted(set(re.findall(r'"img":\s*"([^"]+)"', data)))
imgs = {}
for p in paths:
    f = os.path.join(here, p)
    if not os.path.exists(f):
        print("缺圖：", p, file=sys.stderr)
        continue
    raw = open(f, "rb").read()
    if art and not p.lower().endswith(".svg"):
        from PIL import Image
        buf = io.BytesIO()
        Image.open(io.BytesIO(raw)).convert("L").save(buf, "WEBP", lossless=True, method=6)
        raw, mime = buf.getvalue(), "image/webp"
    else:
        mime = "image/svg+xml" if p.lower().endswith(".svg") else ("image/png" if p.lower().endswith(".png") else "image/jpeg")
    imgs[p] = "data:%s;base64,%s" % (mime, base64.b64encode(raw).decode())

inline = (
    "<script>\n" + data + "\n</script>\n"
    "<script>window.IMGS=" + json.dumps(imgs, ensure_ascii=False, separators=(",", ":")) + ";</script>"
)
assert '<script src="data.js"></script>' in html
out = html.replace('<script src="data.js"></script>', inline)

if art:  # artifact 會自己包外框：只留 <title>、<style>、內容
    out = re.sub(r"<!doctype html>\s*", "", out, flags=re.I)
    out = re.sub(r"</?html[^>]*>|</?head>|</?body>|<meta[^>]*>", "", out, flags=re.I)

dst = os.path.join(here, "artifact_page.html" if art else "手語字典_手機版.html")
open(dst, "w", encoding="utf-8", newline="\n").write(out)
print("完成：%s（%d 張圖，%.1f MB）" % (dst, len(imgs), os.path.getsize(dst) / 1048576))
