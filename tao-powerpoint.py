"""Bài PowerPoint giới thiệu trí tuệ nhân tạo cho học sinh."""

import os

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

PAPER = RGBColor(0xF4, 0xF0, 0xE6)
INK = RGBColor(0x1A, 0x17, 0x14)
MUTED = RGBColor(0x5C, 0x56, 0x4C)
LIME = RGBColor(0xD2, 0xEC, 0x62)
CORAL = RGBColor(0xC1, 0x3B, 0x2A)
CARD = RGBColor(0xFF, 0xFC, 0xF6)
LINE = RGBColor(0xE3, 0xDB, 0xCC)
FONT = "Arial"

W, H = 13.333, 7.5


def style_run(run, size, color, bold=False):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = FONT
    rpr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        node = rpr.find(qn(tag))
        if node is None:
            node = etree.SubElement(rpr, qn(tag))
        node.set("typeface", FONT)


def paint(slide):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = PAPER


def rect(slide, l, t, w, h, color, radius=0.08):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(l), Inches(t), Inches(w), Inches(h)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    try:
        shape.adjustments[0] = radius
    except Exception:
        pass
    return shape


def box(slide, l, t, w, h, text, size, color, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    shape = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = shape.text_frame
    tf.word_wrap = True
    tf.anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    style_run(run, size, color, bold)
    return shape


def lines(slide, l, t, w, h, items, size, color, gap=8, bold=False):
    shape = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = shape.text_frame
    tf.word_wrap = True
    tf.anchor = MSO_ANCHOR.TOP
    for i, text in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(gap)
        run = p.add_run()
        run.text = text
        style_run(run, size, color, bold)
    return shape


def notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def footer(slide, page, total=12):
    rect(slide, 0, 7.28, W, 0.22, LIME, 0)
    box(slide, 0.55, 6.92, 8, 0.32, "Giới thiệu trí tuệ nhân tạo", 12, MUTED)
    box(slide, 11.2, 6.92, 1.5, 0.32, f"{page}  /  {total}", 12, MUTED, align=PP_ALIGN.RIGHT)


def kicker(slide, text):
    box(slide, 0.55, 0.38, 10, 0.32, text.upper(), 13, CORAL, bold=True)


def title(slide, text):
    box(slide, 0.55, 0.72, 12.2, 0.9, text, 36, INK, bold=True)
    rect(slide, 0.55, 1.68, 1.35, 0.07, CORAL, 0)


def new(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    paint(slide)
    return slide


def card(slide, l, t, w, h, head, body):
    shape = rect(slide, l, t, w, h, CARD, 0.12)
    shape.line.color.rgb = LINE
    shape.line.width = Pt(1.25)
    tf = shape.text_frame
    tf.word_wrap = True
    tf.anchor = MSO_ANCHOR.TOP
    tf.margin_left = Inches(0.22)
    tf.margin_right = Inches(0.2)
    tf.margin_top = Inches(0.22)
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = head
    style_run(run, 18, INK, True)
    p2 = tf.add_paragraph()
    p2.space_before = Pt(8)
    run2 = p2.add_run()
    run2.text = body
    style_run(run2, 15, MUTED, False)


def build():
    prs = Presentation()
    prs.slide_width = Inches(W)
    prs.slide_height = Inches(H)
    prs.core_properties.title = "Trí tuệ nhân tạo — bài thuyết trình cho học sinh"
    prs.core_properties.subject = "Giới thiệu AI"
    prs.core_properties.category = "Giáo dục"

    # 1 cover
    s = new(prs)
    rect(s, 0, 0, 0.22, H, LIME, 0)
    box(s, 0.75, 1.55, 11, 0.4, "BÀI THUYẾT TRÌNH", 16, CORAL, True)
    box(s, 0.75, 2.05, 11.5, 1.6, "Trí tuệ nhân tạo", 60, INK, True)
    box(
        s,
        0.75,
        3.8,
        10,
        0.9,
        "Hiểu AI trong vài phút — dành cho học sinh",
        24,
        MUTED,
    )
    rect(s, 0.75, 5.05, 3.5, 0.62, LIME, 0.2)
    box(s, 0.75, 5.12, 3.5, 0.48, "12 trang  ·  có ghi chú", 16, INK, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    notes(
        s,
        "Chào các bạn. Hôm nay mình nói về trí tuệ nhân tạo: nó là gì, học bằng cách nào, và mình nên dùng nó ra sao.",
    )

    # 2
    s = new(prs)
    kicker(s, "Khái niệm")
    title(s, "AI là gì?")
    lines(
        s,
        0.55,
        2.1,
        12,
        4.2,
        [
            "Trí tuệ nhân tạo (AI) là phần mềm làm được việc mà trước đây thường cần con người suy nghĩ.",
            "Ví dụ: dịch một câu, đọc chữ trong ảnh, gợi ý bài hát bạn có thể thích.",
            "AI không sống và không có cảm xúc. Nó không thay thế bạn bè hay thầy cô.",
        ],
        22,
        INK,
        gap=16,
    )
    footer(s, 2)
    notes(s, "Nhấn mạnh: AI là công cụ, không phải một người. Lấy ví dụ gần: dịch, ảnh, nhạc.")

    # 3
    s = new(prs)
    kicker(s, "Cách hoạt động")
    title(s, "AI học từ ví dụ")
    steps = [
        ("1", "Xem ví dụ", "Máy được cho xem rất nhiều ảnh, câu chữ hoặc âm thanh."),
        ("2", "Tìm quy luật", "Nó ghi nhớ những điểm giống nhau giữa các ví dụ."),
        ("3", "Nhận ra cái mới", "Lần sau gặp thứ chưa thấy, nó đoán dựa trên quy luật đó."),
    ]
    for i, (n, head, body) in enumerate(steps):
        x = 0.55 + i * 4.15
        rect(s, x, 2.15, 3.9, 3.55, CARD, 0.1)
        badge = rect(s, x + 0.28, 2.4, 0.62, 0.62, LIME, 0.4)
        # number over badge via separate textbox
        box(s, x + 0.28, 2.48, 0.62, 0.48, n, 20, INK, True, PP_ALIGN.CENTER)
        box(s, x + 0.28, 3.25, 3.3, 0.5, head, 22, INK, True)
        box(s, x + 0.28, 3.85, 3.3, 1.4, body, 16, MUTED)
    footer(s, 3)
    notes(
        s,
        "So sánh với việc nhận ra bạn: nhìn nhiều lần nên lần sau nhận ra. Tên của cách học này là học máy.",
    )

    # 4
    s = new(prs)
    kicker(s, "Khả năng")
    title(s, "Ba việc AI làm tốt")
    card(s, 0.55, 2.15, 3.9, 4.2, "Nhìn", "Nhận đồ vật trong ảnh và đọc chữ viết tay hoặc chữ in.")
    card(s, 4.7, 2.15, 3.9, 4.2, "Nghe và nói", "Đổi giọng nói thành chữ, hoặc đọc phụ đề giúp người xem.")
    card(s, 8.85, 2.15, 3.9, 4.2, "Đọc và viết", "Dịch ngôn ngữ, tóm tắt một đoạn, trả lời câu hỏi.")
    footer(s, 4)
    notes(s, "Mỗi thẻ một ví dụ ngắn. Không cần kể tên thuật toán.")

    # 5
    s = new(prs)
    kicker(s, "Đời sống")
    title(s, "AI quanh bạn mỗi ngày")
    items = [
        ("Bản đồ", "Gợi ý đường đi, tránh chỗ đang đông xe."),
        ("Video và nhạc", "Đề xuất nội dung gần với thứ bạn đã xem."),
        ("Hộp thư", "Lọc tin rác để hộp thư đỡ rối."),
        ("Trò chơi", "Đối thủ máy biết phản ứng theo nước đi của bạn."),
    ]
    for i, (head, body) in enumerate(items):
        col, row = i % 2, i // 2
        x = 0.55 + col * 6.35
        y = 2.15 + row * 2.15
        card(s, x, y, 6.05, 1.95, head, body)
    footer(s, 5)
    notes(s, "Hỏi cả lớp: ai đã thấy AI hôm nay? Bản đồ, video, game đều tính.")

    # 6
    s = new(prs)
    kicker(s, "Học tập")
    title(s, "AI giúp việc học")
    lines(
        s,
        0.55,
        2.15,
        12,
        4,
        [
            "AI có thể giải thích lại bài khó bằng lời dễ hiểu hơn.",
            "Bạn có thể luyện từ mới, hoặc nhờ tóm tắt ghi chú sau giờ học.",
            "Bạn vẫn phải tự hiểu bài. Chép nguyên câu trả lời không phải là học.",
        ],
        24,
        INK,
        gap=18,
    )
    footer(s, 6)
    notes(s, "Đây là ý giáo viên hay quan tâm. Nói rõ: dùng để hiểu, không dùng để nộp hộ.")

    # 7
    s = new(prs)
    kicker(s, "Giới hạn")
    title(s, "AI cũng có thể sai")
    lines(
        s,
        0.55,
        2.15,
        12,
        4,
        [
            "Đôi khi AI nói rất chắc một điều không đúng. Đó là thông tin bịa.",
            "Nếu dữ liệu lúc học bị lệch, câu trả lời cũng có thể không công bằng.",
            "Hãy kiểm tra lại sách, thầy cô, hoặc trang đáng tin trước khi tin.",
        ],
        24,
        INK,
        gap=18,
    )
    footer(s, 7)
    notes(s, "Kể một ví dụ nhẹ: AI có thể bịa năm sinh của một người nổi tiếng. Luôn đối chiếu.")

    # 8
    s = new(prs)
    kicker(s, "An toàn")
    title(s, "Dùng AI cho đúng")
    card(s, 0.55, 2.15, 3.9, 4.2, "Giữ kín", "Không gửi mật khẩu, địa chỉ nhà, số điện thoại hay ảnh giấy tờ.")
    card(s, 4.7, 2.15, 3.9, 4.2, "Trung thực", "Không dùng AI để gian lận bài kiểm tra hoặc bài làm trên lớp.")
    card(s, 8.85, 2.15, 3.9, 4.2, "Nói rõ", "Nếu bài cho phép dùng AI, hãy ghi là bạn có dùng.")
    footer(s, 8)
    notes(s, "Ba luật dễ nhớ: giữ kín, trung thực, nói rõ. Nhắc không chia sẻ thông tin riêng.")

    # 9
    s = new(prs)
    kicker(s, "Vai trò của bạn")
    title(s, "Con người vẫn quyết định")
    lines(
        s,
        0.55,
        2.15,
        12,
        4,
        [
            "AI giống máy tính hay từ điển: hữu ích khi bạn biết cách dùng.",
            "Bạn chọn câu hỏi. Bạn chọn có tin câu trả lời hay không.",
            "Sáng tạo, lòng tốt và trách nhiệm vẫn thuộc về con người.",
        ],
        24,
        INK,
        gap=18,
    )
    footer(s, 9)
    notes(s, "Kết lại bằng ý tích cực: công cụ mạnh, người dùng mới là người chịu trách nhiệm.")

    # 10
    s = new(prs)
    kicker(s, "Tiếp theo")
    title(s, "Muốn đi tiếp, bắt đầu từ đâu?")
    items = [
        ("Toán", "Tập chia việc lớn thành từng bước nhỏ."),
        ("Tiếng Anh", "Đọc tài liệu và đặt câu hỏi cho rõ."),
        ("Một dự án nhỏ", "Làm trò chơi, bài viết, hoặc một thí nghiệm."),
        ("Sau này", "Lập trình, thiết kế trò chơi, khoa học, hoặc dạy học."),
    ]
    for i, (head, body) in enumerate(items):
        col, row = i % 2, i // 2
        x = 0.55 + col * 6.35
        y = 2.15 + row * 2.15
        card(s, x, y, 6.05, 1.95, head, body)
    footer(s, 10)
    notes(s, "Không cần biết lập trình ngay. Toán, tiếng Anh và một dự án nhỏ là đủ để bắt đầu.")

    # 11
    s = new(prs)
    kicker(s, "Tóm tắt")
    title(s, "Bốn ý cần nhớ")
    remember = [
        ("01", "AI học từ dữ liệu, không phải từ cảm xúc."),
        ("02", "AI hữu ích, nhưng có thể sai."),
        ("03", "Dùng an toàn và trung thực."),
        ("04", "Con người dẫn dắt AI, không phải ngược lại."),
    ]
    for i, (n, text) in enumerate(remember):
        y = 2.05 + i * 1.15
        rect(s, 0.55, y, 12.2, 1.02, CARD, 0.15)
        rect(s, 0.75, y + 0.22, 0.9, 0.58, LIME, 0.3)
        box(s, 0.75, y + 0.3, 0.9, 0.44, n, 16, INK, True, PP_ALIGN.CENTER)
        box(s, 1.9, y + 0.28, 10.4, 0.5, text, 22, INK, True)
    footer(s, 11)
    notes(s, "Đọc chậm bốn ý. Đây là phần nên dừng lại để cả lớp nhắc lại.")

    # 12
    s = new(prs)
    rect(s, 0, 0, 0.22, H, CORAL, 0)
    box(s, 0.75, 2.15, 11, 0.4, "HẾT BÀI", 16, CORAL, True)
    box(s, 0.75, 2.65, 11, 1.3, "Cảm ơn các bạn", 54, INK, True)
    box(s, 0.75, 4.15, 10, 0.8, "Mình sẵn sàng trả lời câu hỏi.", 24, MUTED)
    notes(s, "Cảm ơn. Mời một hoặc hai câu hỏi. Nếu chưa ai hỏi, nhắc lại ý 'AI có thể sai'.")

    out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ai-gioi-thieu.pptx")
    prs.save(out)
    print(out, "slides", len(prs.slides))


if __name__ == "__main__":
    build()
