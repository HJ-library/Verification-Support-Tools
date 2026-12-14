"""공통 시트 레이아웃과 변경 이력."""
from textwrap import wrap

from .history import label


class Layout:
    def __init__(self, book, project):
        self.book = book
        self.project = project
        self.title = f'{project["name"]}   {label(project["history"][0])}'

        def style(bg="white", color="#183450", align="left", **kw):
            return book.add_format(dict(font_name="Malgun Gothic", font_size=10,
                                        valign="vcenter", align=align, bg_color=bg,
                                        font_color=color) | kw)

        self.heading = style("#102D50", "white", bold=True, font_size=14, bottom=1,
                             bottom_color="#24B8AD")
        self.band = style("#115E66", "white", bold=True)
        self.header = style("#E5EFF2", align="center", bold=True)
        self.note = style(color="#405974")
        self.edit = style("#DFEFFF", "#114D99", "center", num_format="0", locked=False)
        self.text = style("#DFEFFF", "#114D99", "center", num_format="@", locked=False)
        self.calc = style("#F3F6FA", align="center")
        self.copy = style("#DCFAEE", "#074E46", text_wrap=True, bold=True)
        self.wrap = style("#F3F6FA", text_wrap=True)
        self.error = book.add_format({"font_color": "#9B2222", "bg_color": "#FFE3E3"})
        self.marker = style(color="#D5DDE7")

    def sheet(self, name, widths, note):
        sh = self.book.add_worksheet(name)
        sh.protect()
        sh.hide_gridlines(2)
        sh.set_landscape()
        sh.fit_to_pages(1, 0)
        sh.set_margins(.25, .25, .25, .25)
        # XlsxWriter의 폭 계산을 맑은 고딕 기본 글꼴의 숫자 폭에 맞춘다.
        sh.set_column("A:A", 1.9)
        for col, width in enumerate(widths, 1):
            sh.set_column(col, col, width)
        sh.set_tab_color("#157677" if name != "History" else "#8299AC")
        sh.set_row(1, 30)
        sh.merge_range(1, 1, 1, len(widths), self.title, self.heading)
        sh.set_row(2, 22)
        sh.write("B3", name, self.note)
        sh.merge_range(2, 2, 2, len(widths), note, self.note)
        sh.set_row(3, 6)
        return sh

    def section(self, sh, row, title, headers):
        sh.write(f"A{row}", "x", self.marker)
        sh.merge_range(row - 1, 1, row - 1, len(headers), title, self.band)
        sh.set_row(row - 1, 21)
        sh.write_row(row, 1, headers, self.header)
        sh.set_row(row, 19)

    def flag(self, sh, cells, condition):
        sh.conditional_format(cells, {"type": "formula", "criteria": condition,
                                      "format": self.error})

    def history(self):
        date = self.project["history"][0].get("date")
        status = f"배포일 {date}" if date else "미배포 버전은 개발 및 검토용입니다."
        sh = self.sheet("History", [17, 16, 12, 46, 41],
                        f'설정 형식 v{self.project["schema"]}    {status}')
        self.section(sh, 5, "변경 이력", ["버전", "배포일", "유형", "변경 내용", "사용자 영향"])
        sh.freeze_panes(6, 0)
        sh.repeat_rows(0, 5)
        row = 6
        for entry in self.project["history"]:
            for kind, change, impact in entry["changes"]:
                sh.write_row(row, 1, [label(entry), str(entry.get("date", "미배포")), kind], self.calc)
                sh.write_row(row, 4, [change, impact], self.wrap)
                sh.set_row(row, 19 * max(2, len(wrap(change, 20)), len(wrap(impact, 18))))
                row += 1


def whole(sh, cell, low, high):
    sh.data_validation(cell, {"validate": "integer", "criteria": "between",
                              "minimum": low, "maximum": high, "error_title": "입력 범위 확인",
                              "error_message": f"{low} 이상 {high} 이하의 정수를 입력하세요."})
