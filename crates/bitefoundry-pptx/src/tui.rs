//! A compact list of slides in presentation order.
use crate::SlideInfo;
use bitefoundry_theme::ThemeTokens;
use ratatui::{buffer::Buffer, layout::Rect, widgets::Widget};
use unicode_width::UnicodeWidthStr;
pub use {bitefoundry_theme, ratatui, unicode_width};

pub struct SlideDeckOutline<'a> {
    pub slides: &'a [SlideInfo],
    pub theme: &'a ThemeTokens,
    pub selected: Option<u32>,
}
impl<'a> SlideDeckOutline<'a> {
    pub fn new(slides: &'a [SlideInfo], theme: &'a ThemeTokens) -> Self {
        Self {
            slides,
            theme,
            selected: None,
        }
    }
    pub fn selected(mut self, slide_id: u32) -> Self {
        self.selected = Some(slide_id);
        self
    }
}
impl Widget for SlideDeckOutline<'_> {
    fn render(self, area: Rect, buf: &mut Buffer) {
        let area = area.intersection(buf.area);
        if area.is_empty() {
            return;
        }
        buf.set_style(area, self.theme.canvas_style());
        for (y, s) in (area.top()..area.bottom()).zip(self.slides) {
            let prefix = format!("{}{} ", s.index + 1, if s.hidden { "*" } else { "" });
            let style = if Some(s.slide_id) == self.selected {
                self.theme.selection_style()
            } else {
                self.theme.canvas_style()
            };
            let width = usize::from(area.width);
            buf.set_stringn(area.x, y, &prefix, width, style);
            let used = prefix.width();
            if used < width {
                let title = s
                    .title
                    .as_deref()
                    .or_else(|| {
                        s.layout_name
                            .as_deref()
                            .filter(|name| !name.trim().eq_ignore_ascii_case("Blank"))
                    })
                    .unwrap_or("Slide")
                    .replace(['\r', '\n'], " ");
                buf.set_stringn(area.x + used as u16, y, title, width - used, style);
            }
        }
    }
}

#[test]
fn outline_prefers_titles_and_skips_blank_layout_names() {
    let slide = |index, title: Option<&str>, layout: &str| SlideInfo {
        slide_id: index as u32 + 1,
        rel_id: String::new(),
        part_path: String::new(),
        index,
        hidden: false,
        layout_part: None,
        layout_name: Some(layout.into()),
        notes_part: None,
        section: None,
        title: title.map(String::from),
    };
    let slides = [
        slide(0, Some("Blank"), "Title Slide"),
        slide(1, None, "Blank"),
        slide(2, None, "  bLaNk "),
        slide(3, None, "Title Slide"),
    ];
    let area = Rect::new(0, 0, 16, 4);
    let mut buf = Buffer::empty(area);
    SlideDeckOutline::new(&slides, &bitefoundry_theme::midnight_dark()).render(area, &mut buf);
    for (y, expected) in (0..).zip(["1 Blank", "2 Slide", "3 Slide", "4 Title Slide"]) {
        let line: String = (0..area.width).map(|x| buf[(x, y)].symbol()).collect();
        assert_eq!(line.trim_end(), expected);
    }
}
