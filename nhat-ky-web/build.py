"""Dựng trang Vercel (nhat-ky-web/index.html) từ trang thật nhat-ky-apps-script/Index.html.
Trang gọi API doPost của web app Apps Script → dữ liệu vẫn lưu vào Google Sheet.
Chạy: python3 nhat-ky-web/build.py (sau mỗi lần sửa Index.html), rồi commit + push."""
import pathlib, struct, zlib, json
root = pathlib.Path(__file__).resolve().parent.parent
web = root / 'nhat-ky-web'
API_URL = 'https://script.google.com/macros/s/AKfycbwBNWbRd0qU713XE3sohAnRiu77h6NoqdSvWdN7ohMgZUy0TRCvHjYWoEq0gG2p9Uq7nQ/exec'
head = ('<script>window.API_URL=' + json.dumps(API_URL) + '</script>\n'
        '<link rel="manifest" href="/manifest.webmanifest">\n'
        '<link rel="icon" href="/icon-192.png">\n'
        '<link rel="apple-touch-icon" href="/icon-192.png">\n'
        '<meta name="theme-color" content="#0b1f4b">\n'
        '<meta name="apple-mobile-web-app-title" content="Nhật ký">\n')
page = (root / 'nhat-ky-apps-script/Index.html').read_text(encoding='utf-8')
page = page.replace('</head>', head + '</head>', 1)
(web / 'index.html').write_text(page, encoding='utf-8')
(web / 'manifest.webmanifest').write_text(json.dumps({
    'name': 'Nhật ký công việc', 'short_name': 'Nhật ký', 'start_url': '/', 'display': 'standalone',
    'background_color': '#0b1f4b', 'theme_color': '#0b1f4b',
    'icons': [{'src': '/icon-192.png', 'sizes': '192x192', 'type': 'image/png'},
              {'src': '/icon-512.png', 'sizes': '512x512', 'type': 'image/png'}]}, ensure_ascii=False, indent=1), encoding='utf-8')

def icon(n, path):
    # nền xanh đậm, cuốn sổ trắng có 3 dòng kẻ
    navy, white, line, red = (11, 31, 75), (255, 255, 255), (185, 196, 228), (214, 51, 96)
    rows = []
    for y in range(n):
        r = bytearray([0])
        for x in range(n):
            u, v = x / n, y / n
            c = navy
            if 0.26 <= u <= 0.74 and 0.2 <= v <= 0.8:
                c = white
                if 0.26 <= u <= 0.34: c = red
                elif 0.4 <= u <= 0.68 and any(abs(v - k) < 0.018 for k in (0.36, 0.48, 0.6)): c = line
            r += bytes(c)
        rows.append(bytes(r))
    ch = lambda t, d: struct.pack('>I', len(d)) + t + d + struct.pack('>I', zlib.crc32(t + d) & 0xffffffff)
    path.write_bytes(b'\x89PNG\r\n\x1a\n' + ch(b'IHDR', struct.pack('>IIBBBBB', n, n, 8, 2, 0, 0, 0))
                     + ch(b'IDAT', zlib.compress(b''.join(rows), 9)) + ch(b'IEND', b''))
icon(192, web / 'icon-192.png'); icon(512, web / 'icon-512.png')
print('ok', len(page))
