# MathType-style PDF: Times (Liberation) text, italic variables, Symbol Greek/operators,
# fraction bars as lines, radicals drawn as polylines (no √ glyph), big parens from glyph pieces.
import pymupdf
L="/usr/share/fonts/truetype/liberation/"
doc=pymupdf.open(); p=doc.new_page(width=595, height=842)
p.insert_font(fontname="TimesNewRoman", fontfile=L+"LiberationSerif-Regular.ttf")
p.insert_font(fontname="TimesNewRoman,Italic", fontfile=L+"LiberationSerif-Italic.ttf")
p.insert_font(fontname="TimesNewRoman,Bold", fontfile=L+"LiberationSerif-Bold.ttf")
def t(x,y,s,f="TimesNewRoman",z=12): p.insert_text((x,y),s,fontname=f,fontsize=z)
def it(x,y,s,z=12): t(x,y,s,"TimesNewRoman,Italic",z)
def sym(x,y,s,z=12): p.insert_text((x,y),s,fontname="symb",fontsize=z)
def bar(x0,x1,y): p.draw_line((x0,y),(x1,y),width=0.6)
t(72,80,"ĐỀ THI THỬ THPT – MÔN VẬT LÝ","TimesNewRoman,Bold",13)
t(72,110,"Câu 1: Con lắc lò xo dao động với tần số góc")
x=72+p.get_textlength if False else 300
it(305,110,"ω"); t(314,110,"=")
# sqrt(k/m) drawn: polyline radical
p.draw_polyline([(325,104),(328,102),(331,114),(335,96),(352,96)],width=0.6)
it(338,104,"k",10); bar(337,348,107); it(337,117,"m",10)
t(354,110,". Chu kỳ dao động là")
# display: T = 2π sqrt(m/k)
it(250,150,"T"); t(260,150,"="); t(271,150,"2"); sym(277,150,"p")
p.draw_polyline([(287,144),(290,142),(293,156),(297,134),(318,134)],width=0.6)
it(302,143,"m"); bar(300,315,147); it(304,160,"k")
t(72,190,"Câu 2: Một vật có khối lượng"); it(232,190,"m"); t(243,190,"= 200 g chuyển động với vận tốc"); it(410,190,"v"); t(416,193,"0",z=8); t(422,190,"= 10 m/s.")
t(72,212,"Động năng ban đầu"); it(170,212,"W"); it(181,215,"đ",8); t(188,212,"="); 
t(200,205,"1",z=12); bar(198,206,208); t(200,220,"2"); it(209,212,"mv"); t(223,215,"0",z=8); t(228,206,"2",z=8)
t(234,212,"= 10 J. Gia tốc trọng trường"); it(392,212,"g"); t(400,212,"= 9,8 m/s"); t(447,207,"2",z=8)
t(72,240,"Câu 3: Cho mạch RLC có"); it(206,240,"Z"); it(214,243,"L",8); t(222,240,"="); sym(232,240,"w"); it(241,240,"L"); t(250,240,"và")
it(270,240,"Z"); it(278,243,"C",8); t(286,240,"="); t(298,233,"1"); bar(296,316,236); sym(297,248,"w"); it(306,248,"C"); t(318,240,". Tổng trở:")
it(230,282,"Z"); t(240,282,"=")
p.draw_polyline([(252,276),(255,274),(258,288),(262,266),(360,266)],width=0.6)
it(264,282,"R"); t(272,277,"2",z=8); t(279,282,"+"); t(288,282,"("); it(293,282,"Z"); it(301,285,"L",8); sym(308,282,"-"); it(317,282,"Z"); it(325,285,"C",8); t(332,282,")"); t(337,277,"2",z=8)
t(72,320,"Câu 4: Biết"); sym(130,320,"D"); it(138,320,"t"); t(146,320,"= 0,5 s và"); sym(200,320,"D"); sym(208,320,"F"); t(219,320,"= 0,2 Wb.")
doc.subset_fonts(); doc.save("mathtype.pdf", garbage=4, deflate=True)
