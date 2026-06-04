use super::AutoTitleDeleted;
use super::BackWall;
use super::DisplayBlanksAs;
use super::Floor;
use super::Formula;
use super::Legend;
use super::PlotArea;
use super::PlotVisibleOnly;
use super::ShowDataLabelsOverMaximum;
use super::SideWall;
use super::Title;
use super::View3D;
use crate::structs::Spreadsheet;
use crate::traits::AdjustmentCoordinateWithSheet;
use crate::writer::driver::*;
use crate::xml_read_loop;
use quick_xml::events::{BytesStart, Event};
use quick_xml::Reader;
use quick_xml::Writer;
use std::io::Cursor;

#[derive(Clone, Debug)]
pub struct Chart {
    title: Option<Title>,
    auto_title_deleted: AutoTitleDeleted,
    view_3d: Option<View3D>,
    floor: Option<Floor>,
    side_wall: Option<SideWall>,
    back_wall: Option<BackWall>,
    plot_area: PlotArea,
    legend: Legend,
    /// Tracks whether the source xlsx had a `<c:legend>` element (or the
    /// caller explicitly opted in via `set_legend` / `set_legend_present`).
    /// When `false`, `write_to` omits the legend block entirely — this is
    /// how Excel and rust_xlsxwriter signal "no legend on this chart"
    /// (vs. the `<c:legend><c:delete val="1"/></c:legend>` form). Without
    /// this guard, a read→write round-trip silently re-emits a default
    /// legend block on any chart whose source xlsx had none, undoing
    /// rust_xlsxwriter's `chart.legend().set_hidden()`.
    ///
    /// Default is `true` so programmatically-constructed Charts behave
    /// the same as before this field existed: a fresh `Chart::default()`
    /// still emits the legend on save.
    legend_present: bool,
    plot_visible_only: PlotVisibleOnly,
    display_blanks_as: DisplayBlanksAs,
    show_data_labels_over_maximum: ShowDataLabelsOverMaximum,
}

impl Default for Chart {
    fn default() -> Self {
        Self {
            title: None,
            auto_title_deleted: AutoTitleDeleted::default(),
            view_3d: None,
            floor: None,
            side_wall: None,
            back_wall: None,
            plot_area: PlotArea::default(),
            legend: Legend::default(),
            // Backwards-compat: `Chart::default()` historically wrote the
            // legend on save. Preserve that for code that constructs a
            // Chart and then mutates it via `get_legend_mut()`.
            legend_present: true,
            plot_visible_only: PlotVisibleOnly::default(),
            display_blanks_as: DisplayBlanksAs::default(),
            show_data_labels_over_maximum: ShowDataLabelsOverMaximum::default(),
        }
    }
}

impl Chart {
    pub const LANG_EN_GB: &'static str = "en_GB";
    pub const LANG_JA_JP: &'static str = "ja-JP";

    pub fn get_title(&self) -> Option<&Title> {
        self.title.as_ref()
    }

    pub fn get_title_mut(&mut self) -> Option<&mut Title> {
        self.title.as_mut()
    }

    pub fn set_title(&mut self, value: Title) -> &mut Self {
        self.title = Some(value);
        self
    }

    pub fn get_auto_title_deleted(&self) -> &AutoTitleDeleted {
        &self.auto_title_deleted
    }

    pub fn get_auto_title_deleted_mut(&mut self) -> &mut AutoTitleDeleted {
        &mut self.auto_title_deleted
    }

    pub fn set_auto_title_deleted(&mut self, value: AutoTitleDeleted) -> &mut Self {
        self.auto_title_deleted = value;
        self
    }

    pub fn get_view_3d(&self) -> Option<&View3D> {
        self.view_3d.as_ref()
    }

    pub fn get_view_3d_mut(&mut self) -> Option<&mut View3D> {
        self.view_3d.as_mut()
    }

    pub fn set_view_3d(&mut self, value: View3D) -> &mut Self {
        self.view_3d = Some(value);
        self
    }

    pub fn get_floor(&self) -> Option<&Floor> {
        self.floor.as_ref()
    }

    pub fn get_floor_mut(&mut self) -> Option<&mut Floor> {
        self.floor.as_mut()
    }

    pub fn set_floor(&mut self, value: Floor) -> &mut Self {
        self.floor = Some(value);
        self
    }

    pub fn get_side_wall(&self) -> Option<&SideWall> {
        self.side_wall.as_ref()
    }

    pub fn get_side_wall_mut(&mut self) -> Option<&mut SideWall> {
        self.side_wall.as_mut()
    }

    pub fn set_side_wall(&mut self, value: SideWall) -> &mut Self {
        self.side_wall = Some(value);
        self
    }

    pub fn get_back_wall(&self) -> Option<&BackWall> {
        self.back_wall.as_ref()
    }

    pub fn get_back_wall_mut(&mut self) -> Option<&mut BackWall> {
        self.back_wall.as_mut()
    }

    pub fn set_back_wall(&mut self, value: BackWall) -> &mut Self {
        self.back_wall = Some(value);
        self
    }

    pub fn get_plot_area(&self) -> &PlotArea {
        &self.plot_area
    }

    pub fn get_plot_area_mut(&mut self) -> &mut PlotArea {
        &mut self.plot_area
    }

    pub fn set_plot_area(&mut self, value: PlotArea) -> &mut Self {
        self.plot_area = value;
        self
    }

    pub fn get_legend(&self) -> &Legend {
        &self.legend
    }

    pub fn get_legend_mut(&mut self) -> &mut Legend {
        // Mutable access to the legend implies the caller wants the
        // legend to appear — flip the presence flag. Without this,
        // `Chart::default(); chart.get_legend_mut().set_position(...)`
        // after a read that cleared the flag would silently drop the
        // legend on save.
        self.legend_present = true;
        &mut self.legend
    }

    pub fn set_legend(&mut self, value: Legend) -> &mut Self {
        self.legend = value;
        // Explicit `set_legend` is the strongest "I want this legend"
        // signal — always mark it present.
        self.legend_present = true;
        self
    }

    /// Returns whether the legend block will be emitted on save.
    pub fn get_legend_present(&self) -> bool {
        self.legend_present
    }

    /// Override the legend-presence flag. Use `set_legend_present(false)`
    /// to suppress the `<c:legend>` element on save without modifying the
    /// legend's contents — matches Excel's "no legend" toggle and
    /// rust_xlsxwriter's `chart.legend().set_hidden()`. Call
    /// `set_legend_present(true)` to force emission (the default for
    /// programmatically-constructed Charts).
    pub fn set_legend_present(&mut self, value: bool) -> &mut Self {
        self.legend_present = value;
        self
    }

    pub fn get_plot_visible_only(&self) -> &PlotVisibleOnly {
        &self.plot_visible_only
    }

    pub fn get_plot_visible_only_mut(&mut self) -> &mut PlotVisibleOnly {
        &mut self.plot_visible_only
    }

    pub fn set_plot_visible_only(&mut self, value: PlotVisibleOnly) -> &mut Self {
        self.plot_visible_only = value;
        self
    }

    pub fn get_display_blanks_as(&self) -> &DisplayBlanksAs {
        &self.display_blanks_as
    }

    pub fn get_display_blanks_as_mut(&mut self) -> &mut DisplayBlanksAs {
        &mut self.display_blanks_as
    }

    pub fn set_display_blanks_as(&mut self, value: DisplayBlanksAs) -> &mut Self {
        self.display_blanks_as = value;
        self
    }

    pub fn get_show_data_labels_over_maximum(&self) -> &ShowDataLabelsOverMaximum {
        &self.show_data_labels_over_maximum
    }

    pub fn get_show_data_labels_over_maximum_mut(&mut self) -> &mut ShowDataLabelsOverMaximum {
        &mut self.show_data_labels_over_maximum
    }

    pub fn set_show_data_labels_over_maximum(
        &mut self,
        value: ShowDataLabelsOverMaximum,
    ) -> &mut Chart {
        self.show_data_labels_over_maximum = value;
        self
    }

    pub fn get_formula_mut(&mut self) -> Vec<&mut Formula> {
        self.get_plot_area_mut().get_formula_mut()
    }

    pub(crate) fn set_attributes<R: std::io::BufRead>(
        &mut self,
        reader: &mut Reader<R>,
        _e: &BytesStart,
    ) {
        // Reset legend presence so we can round-trip "no legend in source"
        // through the writer. Default-constructed Charts have
        // `legend_present == true` for backwards compatibility; on a real
        // read we have to start over and let the loop decide.
        self.legend_present = false;
        xml_read_loop!(
            reader,
            Event::Start(ref e) => match e.name().into_inner() {
                b"c:title" => {
                    let mut obj = Title::default();
                    obj.set_attributes(reader, e);
                    self.set_title(obj);
                }
                b"c:view3D" => {
                    let mut obj = View3D::default();
                    obj.set_attributes(reader, e);
                    self.set_view_3d(obj);
                }
                b"c:floor" => {
                    let mut obj = Floor::default();
                    obj.set_attributes(reader, e);
                    self.set_floor(obj);
                }
                b"c:sideWall" => {
                    let mut obj = SideWall::default();
                    obj.set_attributes(reader, e);
                    self.set_side_wall(obj);
                }
                b"c:backWall" => {
                    let mut obj = BackWall::default();
                    obj.set_attributes(reader, e);
                    self.set_back_wall(obj);
                }
                b"c:plotArea" => {
                    self.plot_area.set_attributes(reader, e);
                }
                b"c:legend" => {
                    self.legend.set_attributes(reader, e);
                    self.legend_present = true;
                }
                _ => (),
            },
            Event::Empty(ref e) => match e.name().into_inner() {
                b"c:autoTitleDeleted" => {
                    self.auto_title_deleted.set_attributes(reader, e);
                }
                b"c:plotVisOnly" => {
                    self.plot_visible_only.set_attributes(reader, e);
                }
                b"c:dispBlanksAs" => {
                    self.display_blanks_as.set_attributes(reader, e);
                }
                b"c:showDLblsOverMax" => {
                    self.show_data_labels_over_maximum.set_attributes(reader, e);
                }
                _ => (),
            },
            Event::End(ref e) => {
                if e.name().into_inner() == b"c:chart" {
                    return;
                }
            },
            Event::Eof => panic!("Error: Could not find {} end element", "c:chart"),
        );
    }

    pub(crate) fn write_to(&self, writer: &mut Writer<Cursor<Vec<u8>>>, spreadsheet: &Spreadsheet) {
        // c:chart
        write_start_tag(writer, "c:chart", vec![], false);

        // c:title
        if let Some(v) = &self.title {
            v.write_to(writer, spreadsheet);
        }

        // c:autoTitleDeleted
        self.auto_title_deleted.write_to(writer);

        // c:view3D
        if let Some(v) = &self.view_3d {
            v.write_to(writer);
        }

        // c:floor
        if let Some(v) = &self.floor {
            v.write_to(writer);
        }

        // c:sideWall
        if let Some(v) = &self.side_wall {
            v.write_to(writer);
        }

        // c:backWall
        if let Some(v) = &self.back_wall {
            v.write_to(writer);
        }

        // c:plotArea
        self.plot_area.write_to(writer, spreadsheet);

        // c:legend — gated on `legend_present` so a chart whose source
        // xlsx had no `<c:legend>` element (or whose author explicitly
        // hid the legend) round-trips faithfully without re-emitting a
        // default legend block.
        if self.legend_present {
            self.legend.write_to(writer);
        }

        // c:plotVisOnly
        self.plot_visible_only.write_to(writer);

        // c:dispBlanksAs
        self.display_blanks_as.write_to(writer);

        // c:showDLblsOverMax
        self.show_data_labels_over_maximum.write_to(writer);

        write_end_tag(writer, "c:chart");
    }
}
impl AdjustmentCoordinateWithSheet for Chart {
    fn adjustment_insert_coordinate_with_sheet(
        &mut self,
        sheet_name: &str,
        root_col_num: &u32,
        offset_col_num: &u32,
        root_row_num: &u32,
        offset_row_num: &u32,
    ) {
        self.plot_area.adjustment_insert_coordinate_with_sheet(
            sheet_name,
            root_col_num,
            offset_col_num,
            root_row_num,
            offset_row_num,
        );
    }

    fn adjustment_remove_coordinate_with_sheet(
        &mut self,
        sheet_name: &str,
        root_col_num: &u32,
        offset_col_num: &u32,
        root_row_num: &u32,
        offset_row_num: &u32,
    ) {
        self.plot_area.adjustment_remove_coordinate_with_sheet(
            sheet_name,
            root_col_num,
            offset_col_num,
            root_row_num,
            offset_row_num,
        );
    }
}
