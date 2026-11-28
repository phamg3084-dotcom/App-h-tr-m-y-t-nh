from kivy.app import App
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.textinput import TextInput
from kivy.uix.button import Button
from kivy.uix.scrollview import ScrollView
from kivy.uix.label import Label
from kivy.core.window import Window

KB = {
    # PHÍM TẮT CHUNG
    "copy": "Ctrl+C", "paste": "Ctrl+V", "cut": "Ctrl+X",
    "undo": "Ctrl+Z", "save": "Ctrl+S", "select all": "Ctrl+A",
    "find": "Ctrl+F", "print": "Ctrl+P",
    "task manager": "Ctrl+Shift+Esc", "run": "Win+R",
    "rename": "F2", "refresh": "F5",
    "chụp màn hình": "Win+Shift+S | Mac: Cmd+Shift+4",
    "alt tab": "Alt+Tab", "zoom": "Ctrl+ / Ctrl-",
    "cmd": "Win+R → cmd",

    # LỖI MÁY TÍNH
    "màn hình xanh": "Khởi động lại → 'sfc /scannow' → kiểm tra RAM/driver",
    "không vào mạng": "ipconfig /renew → reset router → kiểm tra driver wifi",
    "máy chậm": "Task Manager tắt app ngốn RAM → tắt startup → dọn ổ C",
    "ổ c đầy": "Disk Cleanup → xóa Temp → gỡ app không dùng",
    "wifi yếu": "Gần router hơn → đổi kênh → dùng 5GHz",
    "usb không nhận": "Đổi cổng → Device Manager → update driver",

    # EXCEL - PHÍM TẮT
    "excel copy": "Ctrl+C", "excel dán": "Ctrl+V", "excel undo": "Ctrl+Z",
    "excel lưu": "Ctrl+S", "excel in": "Ctrl+P",
    "excel tìm": "Ctrl+F", "excel thay thế": "Ctrl+H",
    "excel chọn tất cả": "Ctrl+A",
    "excel xuống dòng trong ô": "Alt+Enter",
    "excel sang ô phải": "Tab", "excel sang ô trái": "Shift+Tab",
    "excel xuống ô dưới": "Enter", "excel lên ô trên": "Shift+Enter",
    "excel về đầu dòng": "Home", "excel về A1": "Ctrl+Home",
    "excel về ô cuối": "Ctrl+End",
    "excel chọn cả cột": "Ctrl+Space", "excel chọn cả dòng": "Shift+Space",
    "excel thêm dòng": "Ctrl+'+'", "excel xóa dòng": "Ctrl+'-'",
    "excel ẩn dòng": "Ctrl+9", "excel hiện dòng": "Ctrl+Shift+9",
    "excel ẩn cột": "Ctrl+0", "excel hiện cột": "Ctrl+Shift+0",
    "excel định dạng số": "Ctrl+Shift+1",
    "excel định dạng tiền": "Ctrl+Shift+4",
    "excel định dạng %": "Ctrl+Shift+5",
    "excel định dạng ngày": "Ctrl+Shift+3",
    "excel in đậm": "Ctrl+B", "excel in nghiêng": "Ctrl+I",
    "excel gạch chân": "Ctrl+U",
    "excel hyperlink": "Ctrl+K",
    "excel chèn ngày": "Ctrl+;", "excel chèn giờ": "Ctrl+Shift+;",
    "excel tính tổng": "Alt+= (AutoSum)",
    "excel sửa ô": "F2", "excel tính lại": "F9",
    "excel tạo bảng": "Ctrl+T", "excel lọc": "Ctrl+Shift+L",
    "excel paste đặc biệt": "Ctrl+Alt+V",
    "excel di chuyển sheet": "Ctrl+Page Up/Down",
    "excel sheet mới": "Shift+F11",
    "excel freeze": "Alt+W → F → F",
    "excel mở VBA": "Alt+F11", "excel xem công thức": "Ctrl+`",
    "excel xuống cuối dữ liệu": "Ctrl+↓",
    "excel chọn đến cuối": "Ctrl+Shift+↓ / →",

    # EXCEL - HÀM
    "excel hàm sum": "=SUM(A1:A10)",
    "excel hàm if": '=IF(A1>5,"Đạt","Không")',
    "excel hàm vlookup": "=VLOOKUP(A1, B:C, 2, FALSE)",
    "excel hàm countif": '=COUNTIF(A:A,"Đạt")',
    "excel hàm sumif": '=SUMIF(A:A,"Đạt",B:B)',
    "excel hàm hlookup": "=HLOOKUP(A1, B1:E5, 2, FALSE)",
    "excel hàm index match": "=INDEX(B:B, MATCH(A1,A:A,0))",
    "excel hàm left": "=LEFT(A1,5)",
    "excel hàm right": "=RIGHT(A1,5)",
    "excel hàm mid": "=MID(A1,3,5)",
    "excel hàm concatenate": "=A1&B1 hoặc =CONCATENATE(A1,B1)",
    "excel hàm today": "=TODAY()", "excel hàm now": "=NOW()",
    "excel hàm iferror": '=IFERROR(A1/B1,"Lỗi")',
    "excel cơ bản": (
        "1. Nhập liệu: gõ trực tiếp → Enter\n"
        "2. Công thức: bắt đầu '=' (VD: =A1+B1)\n"
        "3. Hàm: =SUM, =AVERAGE, =IF, =VLOOKUP\n"
        "4. Định dạng: chọn ô → Ctrl+1\n"
        "5. Lọc: chọn vùng → Ctrl+Shift+L\n"
        "6. Biểu đồ: chọn dữ liệu → Alt+F1"
    ),

    # WORD - PHÍM TẮT
    "word copy": "Ctrl+C", "word dán": "Ctrl+V", "word cắt": "Ctrl+X",
    "word undo": "Ctrl+Z", "word redo": "Ctrl+Y",
    "word lưu": "Ctrl+S", "word mở": "Ctrl+O", "word in": "Ctrl+P",
    "word tìm": "Ctrl+F", "word thay thế": "Ctrl+H",
    "word chọn tất cả": "Ctrl+A",
    "word in đậm": "Ctrl+B", "word in nghiêng": "Ctrl+I",
    "word gạch chân": "Ctrl+U",
    "word căn trái": "Ctrl+L", "word căn giữa": "Ctrl+E",
    "word căn phải": "Ctrl+R", "word căn đều": "Ctrl+J",
    "word tăng cỡ chữ": "Ctrl+Shift+>", "word giảm cỡ chữ": "Ctrl+Shift+<",
    "word tăng font": "Ctrl+]", "word giảm font": "Ctrl+[",
    "word chỉ số trên": "Ctrl+Shift+'+'", "word chỉ số dưới": "Ctrl+='",
    "word xóa định dạng": "Ctrl+Space",
    "word sao chép định dạng": "Ctrl+Shift+C → Ctrl+Shift+V",
    "word ngắt trang": "Ctrl+Enter", "word ngắt dòng": "Shift+Enter",
    "word hyperlink": "Ctrl+K",
    "word chèn ngày": "Alt+Shift+D", "word chèn giờ": "Alt+Shift+T",
    "word ghi chú chân trang": "Ctrl+Alt+F",
    "word ghi chú cuối": "Ctrl+Alt+E",
    "word comment": "Ctrl+Alt+M",
    "word track changes": "Ctrl+Shift+E",
    "word heading 1": "Ctrl+Alt+1", "word heading 2": "Ctrl+Alt+2",
    "word heading 3": "Ctrl+Alt+3",
    "word normal style": "Ctrl+Shift+N",
    "word bullet": "Ctrl+Shift+L",
    "word tăng lề trái": "Ctrl+M", "word giảm lề trái": "Ctrl+Shift+M",
    "word giãn dòng 1.0": "Ctrl+1", "word giãn dòng 1.5": "Ctrl+5",
    "word giãn dòng 2.0": "Ctrl+2",
    "word chọn từ": "Ctrl+Shift+← / →",
    "word chọn cả đoạn": "Ctrl+Shift+↓",
    "word lên đầu văn bản": "Ctrl+Home",
    "word xuống cuối văn bản": "Ctrl+End",
    "word di chuyển từng từ": "Ctrl+← / →",
    "word đổi hoa/thường": "Shift+F3",
    "word chèn bảng": "Insert → Table",
    "word chèn ảnh": "Insert → Pictures",
    "word chèn shape": "Insert → Shapes",
    "word chèn biểu đồ": "Insert → Chart",
    "word trang bìa": "Insert → Cover Page",
    "word header footer": "Insert → Header/Footer",
    "word đánh số trang": "Insert → Page Number",
    "word mục lục": "References → Table of Contents",
    "word xuất PDF": "File → Export → Create PDF/XPS",
    "word trộn thư": "Mailings → Mail Merge",
    "word cơ bản": (
        "1. Nhập văn bản trực tiếp\n"
        "2. Định dạng: chọn chữ → tab Home\n"
        "3. Căn: Ctrl+L/E/R/J\n"
        "4. Chèn ảnh/bảng: tab Insert\n"
        "5. Đánh số trang: Insert → Page Number\n"
        "6. Lưu: Ctrl+S | Xuất PDF: File → Export"
    ),

    # POWERPOINT - PHÍM TẮT
    "ppt slide mới": "Ctrl+M",
    "ppt trình chiếu": "F5 (từ đầu) | Shift+F5 (từ slide hiện tại)",
    "ppt thoát trình chiếu": "Esc",
    "ppt lưu": "Ctrl+S", "ppt mở": "Ctrl+O", "ppt in": "Ctrl+P",
    "ppt undo": "Ctrl+Z", "ppt redo": "Ctrl+Y",
    "ppt copy": "Ctrl+C", "ppt dán": "Ctrl+V", "ppt cắt": "Ctrl+X",
    "ppt chọn tất cả": "Ctrl+A", "ppt tìm": "Ctrl+F",
    "ppt chữ đậm": "Ctrl+B", "ppt chữ nghiêng": "Ctrl+I",
    "ppt gạch chân": "Ctrl+U",
    "ppt căn trái": "Ctrl+L", "ppt căn giữa": "Ctrl+E",
    "ppt căn phải": "Ctrl+R", "ppt căn đều": "Ctrl+J",
    "ppt phóng to chữ": "Ctrl+Shift+>", "ppt thu nhỏ chữ": "Ctrl+Shift+<",
    "ppt nhóm": "Ctrl+G", "ppt bỏ nhóm": "Ctrl+Shift+G",
    "ppt nhân bản": "Ctrl+D",
    "ppt xóa slide": "Chọn slide → Delete",
    "ppt chuyển slide": "Ctrl+Page Up/Down",
    "ppt chèn ảnh": "Insert → Pictures",
    "ppt chèn video": "Insert → Video",
    "ppt chèn bảng": "Insert → Table",
    "ppt chèn biểu đồ": "Insert → Chart",
    "ppt chèn shape": "Insert → Shapes",
    "ppt chèn text box": "Insert → Text Box",
    "ppt đổi theme": "Design → chọn theme",
    "ppt hiệu ứng": "Animations → chọn",
    "ppt chuyển slide effect": "Transitions → chọn",
    "ppt master": "View → Slide Master",
    "ppt ẩn slide": "Chuột phải slide → Hide Slide",
    "ppt đánh số slide": "Insert → Slide Number",
    "ppt xuất PDF": "File → Export → Create PDF",
    "ppt xuất video": "File → Export → Create a Video",
    "ppt in nhiều slide": "Print → Handouts (2/4/6 slide)",
    "ppt phím tắt khi chiếu": (
        "N: kế | P: trước | B: đen | W: trắng | "
        "Số+Enter: tới slide | Esc: thoát | Ctrl+P: bút"
    ),
    "ppt cơ bản": (
        "1. Slide mới: Ctrl+M\n"
        "2. Chữ: click placeholder / Insert → Text Box\n"
        "3. Ảnh/video/bảng: tab Insert\n"
        "4. Theme: tab Design\n"
        "5. Hiệu ứng: Animations / Transitions\n"
        "6. Trình chiếu: F5 / Shift+F5\n"
        "7. Lưu: Ctrl+S | Xuất PDF: File → Export"
    ),

    # GOOGLE SHEETS
    "sheets copy": "Ctrl+C", "sheets dán": "Ctrl+V", "sheets cắt": "Ctrl+X",
    "sheets undo": "Ctrl+Z", "sheets redo": "Ctrl+Y",
    "sheets lưu": "Tự động (Ctrl+S lưu ngay)",
    "sheets tìm": "Ctrl+F", "sheets thay thế": "Ctrl+H",
    "sheets in": "Ctrl+P", "sheets chọn tất cả": "Ctrl+A",
    "sheets về A1": "Ctrl+Home",
    "sheets sang ô phải": "Tab", "sheets sang ô trái": "Shift+Tab",
    "sheets xuống ô dưới": "Enter", "sheets lên ô trên": "Shift+Enter",
    "sheets xuống dòng trong ô": "Ctrl+Enter",
    "sheets chọn cả cột": "Ctrl+Space", "sheets chọn cả dòng": "Shift+Space",
    "sheets thêm dòng": "Ctrl+Alt+Shift+'+'",
    "sheets xóa dòng": "Ctrl+Alt+'-'",
    "sheets ẩn dòng": "Ctrl+Alt+9", "sheets hiện dòng": "Ctrl+Shift+9",
    "sheets ẩn cột": "Ctrl+Alt+0", "sheets hiện cột": "Ctrl+Shift+0",
    "sheets định dạng số": "Ctrl+Shift+1",
    "sheets định dạng tiền": "Ctrl+Shift+4",
    "sheets định dạng %": "Ctrl+Shift+5",
    "sheets định dạng ngày": "Ctrl+Shift+3",
    "sheets in đậm": "Ctrl+B", "sheets in nghiêng": "Ctrl+I",
    "sheets gạch chân": "Ctrl+U",
    "sheets hyperlink": "Ctrl+K",
    "sheets chèn ngày": "Ctrl+;", "sheets chèn giờ": "Ctrl+Shift+;",
    "sheets tính tổng": "Alt+= (AutoSum)",
    "sheets sửa ô": "F2", "sheets tạo bảng": "Ctrl+T",
    "sheets lọc": "Ctrl+Shift+L",
    "sheets sheet mới": "Shift+F11",
    "sheets di chuyển sheet": "Ctrl+Page Up/Down",
    "sheets freeze": "View → Freeze → Rows/Columns",
    "sheets xem công thức": "Ctrl+`",
    "sheets xuống cuối dữ liệu": "Ctrl+↓",
    "sheets chọn đến cuối": "Ctrl+Shift+↓ / →",
    "sheets hàm sum": "=SUM(A1:A10)",
    "sheets hàm if": '=IF(A1>5,"Đạt","Không")',
    "sheets hàm vlookup": "=VLOOKUP(A1, B:C, 2, FALSE)",
    "sheets hàm countif": '=COUNTIF(A:A,"Đạt")',
    "sheets hàm sumif": '=SUMIF(A:A,"Đạt",B:B)',
    "sheets hàm index match": "=INDEX(B:B, MATCH(A1,A:A,0))",
    "sheets hàm query": '=QUERY(A1:C10,"select A, sum(B) group by A",1)',
    "sheets hàm today": "=TODAY()", "sheets hàm now": "=NOW()",
    "sheets chia sẻ": "Nút Share → nhập email → chọn quyền",
    "sheets cơ bản": (
        "1. Nhập trực tiếp, Enter xuống dòng\n"
        "2. Công thức bắt đầu '='\n"
        "3. Hàm: =SUM, =IF, =VLOOKUP, =QUERY\n"
        "4. Định dạng: Format → Number\n"
        "5. Lọc: Ctrl+Shift+L\n"
        "6. Share: nút góc phải\n"
        "7. Tự động lưu"
    ),

    # GOOGLE SLIDES
    "slides slide mới": "Ctrl+M",
    "slides trình chiếu": "Ctrl+F5 (từ đầu) | Shift+F5 (từ slide hiện tại)",
    "slides thoát": "Esc",
    "slides undo": "Ctrl+Z", "slides redo": "Ctrl+Y",
    "slides copy": "Ctrl+C", "slides dán": "Ctrl+V", "slides cắt": "Ctrl+X",
    "slides chọn tất cả": "Ctrl+A", "slides tìm": "Ctrl+F",
    "slides in": "Ctrl+P",
    "slides chữ đậm": "Ctrl+B", "slides chữ nghiêng": "Ctrl+I",
    "slides gạch chân": "Ctrl+U",
    "slides căn trái": "Ctrl+Shift+L", "slides căn giữa": "Ctrl+Shift+E",
    "slides căn phải": "Ctrl+Shift+R", "slides căn đều": "Ctrl+Shift+J",
    "slides nhóm": "Ctrl+Alt+G", "slides bỏ nhóm": "Ctrl+Alt+Shift+G",
    "slides nhân bản": "Ctrl+D",
    "slides xóa slide": "Chọn slide → Delete",
    "slides chuyển slide": "Page Up/Down",
    "slides chèn ảnh": "Insert → Image",
    "slides chèn video": "Insert → Video",
    "slides chèn bảng": "Insert → Table",
    "slides chèn shape": "Insert → Shape",
    "slides chèn text box": "Insert → Text Box",
    "slides chèn chart": "Insert → Chart",
    "slides đổi theme": "Slide → Change theme",
    "slides hiệu ứng chuyển": "Slide → Transition",
    "slides hiệu ứng object": "Insert → Animation",
    "slides ghi chú": "View → Show speaker notes",
    "slides xuất file": "File → Download → PDF / PPTX",
    "slides phím tắt khi chiếu": (
        "→/Space: kế | ←: trước | B: đen | W: trắng | "
        "Esc: thoát | S: speaker notes"
    ),
    "slides chia sẻ": "Nút Share → nhập email → chọn quyền",
    "slides cơ bản": (
        "1. Slide mới: Ctrl+M\n"
        "2. Chữ: Insert → Text Box\n"
        "3. Ảnh/video/bảng: tab Insert\n"
        "4. Theme: Slide → Change theme\n"
        "5. Hiệu ứng: Slide → Transition / Insert → Animation\n"
        "6. Trình chiếu: Ctrl+F5 / Shift+F5\n"
        "7. Tự động lưu, chia sẻ qua nút Share"
    ),
}

def ask(q):
    q = q.lower().strip()
    for k in sorted(KB.keys(), key=len, reverse=True):
        if k in q:
            return KB[k]
    return "Không có trong dữ liệu."

class ComputerAIApp(App):
    def build(self):
        self.title = "AI Máy Tính"
        Window.clearcolor = (0.08, 0.08, 0.12, 1)

        root = BoxLayout(orientation='vertical', padding=12, spacing=10)

        self.inp = TextInput(
            hint_text="Hỏi: excel vlookup, ppt trình chiếu...",
            size_hint_y=0.12, multiline=False,
            background_color=(0.2, 0.2, 0.28, 1),
            foreground_color=(1, 1, 1, 1),
            cursor_color=(0.4, 0.7, 1, 1),
        )
        self.inp.bind(on_text_validate=self.on_ask)
        root.add_widget(self.inp)

        btn = Button(
            text="HỎI", size_hint_y=0.1,
            background_color=(0.2, 0.55, 1, 1), bold=True,
        )
        btn.bind(on_press=self.on_ask)
        root.add_widget(btn)

        scroll = ScrollView(size_hint_y=0.78)
        self.out = Label(
            text="Nhập câu hỏi để tra cứu...",
            size_hint_y=None, halign='left', valign='top',
            color=(0.9, 0.95, 1, 1), padding=(8, 8),
        )
        self.out.bind(
            width=lambda *_: setattr(self.out, 'text_size', (self.out.width - 16, None))
        )
        self.out.bind(
            texture_size=lambda *_: setattr(self.out, 'height', self.out.texture_size[1])
        )
        scroll.add_widget(self.out)
        root.add_widget(scroll)

        return root

    def on_ask(self, *_):
        q = self.inp.text.strip()
        if q:
            self.out.text = ask(q)
            self.inp.text = ""

if __name__ == "__main__":
    ComputerAIApp().run()
