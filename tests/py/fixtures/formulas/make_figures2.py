"""figures2.pdf: a circle with a tangent (curves) set beside the question text, and a function
graph with axes, arrows, a grey filled area and tick labels."""
import math
import pymupdf
L = "/usr/share/fonts/truetype/liberation/"
doc = pymupdf.open(); p = doc.new_page(width=595, height=842)
p.insert_font(fontname="T", fontfile=L + "LiberationSerif-Regular.ttf")
p.insert_font(fontname="TI", fontfile=L + "LiberationSerif-Italic.ttf")
p.insert_font(fontname="TB", fontfile=L + "LiberationSerif-Bold.ttf")
def t(x, y, s, f="T", z=12): p.insert_text((x, y), s, fontname=f, fontsize=z)
t(72, 80, "Câu 6.", "TB"); t(110, 80, "Cho đường tròn (O; R) và điểm M nằm ngoài")
t(72, 98, "đường tròn. Kẻ tiếp tuyến MA tới đường tròn")
t(72, 116, "(A là tiếp điểm). Biết OM = 2R, tính góc AMO.")
t(72, 134, "a) Chứng minh tam giác OAM vuông tại A.")
t(72, 152, "b) Tính độ dài MA theo R.")
# figure on the right of the text
O = (430, 120); R = 40; M = (510, 120)
p.draw_circle(O, R, width=0.8)
A = (O[0] + R * math.cos(math.radians(-60)), O[1] + R * math.sin(math.radians(-60)))
sh = p.new_shape(); sh.draw_line(O, A); sh.draw_line(A, M); sh.draw_line(O, M); sh.finish(width=0.8); sh.commit()
p.draw_circle(O, 1.5, fill=(0, 0, 0))
t(422, 136, "O", "TI"); t(A[0] - 3, A[1] - 5, "A", "TI"); t(514, 124, "M", "TI"); t(462, 135, "2R", "TI")
t(72, 200, "Câu 7.", "TB"); t(110, 200, "Đồ thị hàm số y = x² − 2x như hình bên dưới. Tính diện tích phần tô đậm.")
# graph: axes with arrows, parabola, shaded area
ox, oy, u = 300, 330, 28
ar = p.new_shape()
ar.draw_line((ox - 2 * u, oy), (ox + 4 * u, oy)); ar.draw_line((ox, oy + 1.6 * u), (ox, oy - 3.4 * u)); ar.finish(width=0.7)
ar.draw_polyline([(ox + 4 * u - 6, oy - 3), (ox + 4 * u, oy), (ox + 4 * u - 6, oy + 3)]); ar.finish(width=0.7, closePath=True, fill=(0, 0, 0))
ar.draw_polyline([(ox - 3, oy - 3.4 * u + 6), (ox, oy - 3.4 * u), (ox + 3, oy - 3.4 * u + 6)]); ar.finish(width=0.7, closePath=True, fill=(0, 0, 0))
ar.commit()
f = lambda x: x * x - 2 * x
pts = [(ox + x * u, oy - f(x) * u) for x in [i / 10 for i in range(-8, 31)]]
area = [(ox + x * u, oy - f(x) * u) for x in [i / 10 for i in range(0, 21)]]
sh = p.new_shape(); sh.draw_polyline(area); sh.finish(width=0, fill=(0.8, 0.8, 0.8), closePath=True, color=None); sh.commit()
sh = p.new_shape(); sh.draw_polyline(pts); sh.finish(width=0.9, closePath=False); sh.commit()
t(ox + 4 * u - 4, oy + 12, "x", "TI"); t(ox + 5, oy - 3.4 * u + 6, "y", "TI"); t(ox - 10, oy + 12, "O", "TI")
t(ox + 2 * u - 3, oy + 12, "2", z=10); t(ox + u - 3, oy + u + 10, "−1", z=10)
p.draw_line((ox + u, oy), (ox + u, oy + u), width=0.5, dashes="[1 1] 0"); p.draw_line((ox, oy + u), (ox + u, oy + u), width=0.5, dashes="[1 1] 0")
t(72, 400, "Lời giải. Diện tích bằng 4/3 (đơn vị diện tích).")
doc.subset_fonts(); doc.save("figures2.pdf", garbage=4, deflate=True)
