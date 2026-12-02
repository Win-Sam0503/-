"""把 index.html + data.js + img/ 打包成單一檔案（手語字典_手機版.html）。
用法：python build_single.py
產生的檔案可直接傳到手機，用 Chrome / Safari 開（不要用 LINE 或檔案預覽）。
"""
import base64, json, os, re, sys

here = os.path.dirname(os.path.abspath(__file__))
html = open(os.path.join(here, "index.html"), encoding="utf-8").read()
data = open(os.path.join(here, "data.js"), encoding="utf-8").read()

paths = sorted(set(re.findall(r'"img":\s*"([^"]+)"', data)))
imgs = {}
for p in paths:
    f = os.path.join(here, p)
    if not os.path.exists(f):
        print("缺圖：", p, file=sys.stderr)
        continue
    mime = "image/png" if p.lower().endswith(".png") else "image/jpeg"
    imgs[p] = "data:%s;base64,%s" % (mime, base64.b64encode(open(f, "rb").read()).decode())

inline = (
    "<script>\n" + data + "\n</script>\n"
    "<script>window.IMGS=" + json.dumps(imgs, ensure_ascii=False, separators=(",", ":")) + ";</script>"
)
assert '<script src="data.js"></script>' in html
out = html.replace('<script src="data.js"></script>', inline)
dst = os.path.join(here, "手語字典_手機版.html")
open(dst, "w", encoding="utf-8", newline="\n").write(out)
print("完成：%s（%d 張圖，%.1f MB）" % (dst, len(imgs), os.path.getsize(dst) / 1048576))
