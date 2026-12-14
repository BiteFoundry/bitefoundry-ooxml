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
                    .or(s.layout_name.as_deref())
                    .unwrap_or("Slide")
                    .replace(['\r', '\n'], " ");
                buf.set_stringn(area.x + used as u16, y, title, width - used, style);
            }
        }
    }
}
