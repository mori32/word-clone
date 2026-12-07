mod incremental;

use std::collections::{HashSet, VecDeque};
use wasm_bindgen::prelude::*;

const ROW: u32 = 0;
const PAGE_BREAK: u32 = 1;
const START_PAGE: u32 = 2;
const SECTION: u32 = 3;
const KEEP_LINES: u32 = 4;
const KEEP_NEXT: u32 = 8;
const WIDOW_CONTROL: u32 = 16;
const NOTE_ANCHOR: u32 = 32;
const NOTE_ROW: u32 = 64;
const TABLE_ROW: u32 = 128;
const TABLE_HEADER: u32 = 256;
const ITEM_WORDS: usize = 6;
const WORK_PENDING: u32 = 0;
const WAITING_FOR_INPUT: u32 = 1;
const COMPLETE: u32 = 2;

type Position = [u32; 2];
const END: Position = [0, 0];

#[derive(Clone, Copy)]
struct Item {
    position: Position,
    height: u32,
    kind: u32,
    before: u32,
    after: u32,
}

impl Item {
    fn from_words(words: &[u32]) -> Self {
        Self {
            position: [words[0], words[1]],
            height: words[2],
            kind: words[3],
            before: words[4],
            after: words[5],
        }
    }

    fn is_row(self) -> bool {
        self.kind
            & !(KEEP_LINES | KEEP_NEXT | WIDOW_CONTROL | NOTE_ANCHOR | TABLE_ROW | TABLE_HEADER)
            == ROW
    }

    fn takes_space(self) -> bool {
        self.is_row() || self.kind == NOTE_ROW
    }

    fn is_same_paragraph(self, other: Self) -> bool {
        self.is_row() && other.is_row() && self.position[0] == other.position[0]
    }
}

#[wasm_bindgen]
pub fn layout_interface_version() -> u32 {
    6
}

#[wasm_bindgen]
pub struct Paginator {
    page_height: u32,
    items: VecDeque<Item>,
    last_position: Position,
    seen_blocks: HashSet<u32>,
    page_start: Option<Position>,
    used_height: u32,
    after_spacing: u32,
    previous_item: Option<Item>,
    rows_in_paragraph: usize,
    table_header: Option<(u32, u32)>,
    break_after: bool,
    end_of_document: bool,
    complete: bool,
}

#[wasm_bindgen]
impl Paginator {
    #[wasm_bindgen(constructor)]
    pub fn new(page_height: u32) -> Self {
        Self {
            page_height: page_height.max(1),
            items: VecDeque::new(),
            last_position: END,
            seen_blocks: HashSet::new(),
            page_start: None,
            used_height: 0,
            after_spacing: 0,
            previous_item: None,
            rows_in_paragraph: 0,
            table_header: None,
            break_after: false,
            end_of_document: false,
            complete: false,
        }
    }

    /// Each record is (block ID, item index, height, kind, spacing before, spacing after).
    /// Heights and spacing use 1/64 CSS px.
    pub fn append(&mut self, data: &[u32], end_of_document: bool) -> bool {
        if self.end_of_document || !incremental::append_stream(self, data) {
            return false;
        }

        self.end_of_document = end_of_document;
        true
    }

    /// The status is followed by (start block, start item, end block, end item) records.
    pub fn step(&mut self, max_pages: u32, max_items: u32) -> Vec<u32> {
        let mut result = vec![WORK_PENDING];
        if self.complete {
            result[0] = COMPLETE;
            return result;
        }

        let max_pages = max_pages.max(1) as usize;
        let mut pages = 0;
        for _ in 0..max_items.max(1) {
            if pages == max_pages {
                break;
            }
            let Some(&item) = self.items.front() else {
                break;
            };
            let continuation = self
                .previous_item
                .is_some_and(|previous| previous.is_same_paragraph(item));
            let gap = if item.is_row() {
                item.before.max(self.after_spacing)
            } else {
                0
            };
            let available = self
                .page_height
                .saturating_sub(self.used_height.saturating_add(gap));
            let mut start_new_page = self.break_after;
            if self.used_height != 0 {
                start_new_page |= matches!(item.kind, START_PAGE | SECTION)
                    || (item.takes_space() && item.height > available);
                if item.is_row() && !start_new_page {
                    let Some(move_for_rules) = self.move_for_rules(item, continuation, available)
                    else {
                        result[0] = WAITING_FOR_INPUT;
                        return result;
                    };
                    start_new_page = move_for_rules;
                }
            }
            self.items.pop_front();
            if let Some(start) = self.page_start {
                if start_new_page {
                    result.extend([start[0], start[1], item.position[0], item.position[1]]);
                    pages += 1;
                    self.page_start = None;
                    self.used_height = 0;
                    self.after_spacing = 0;
                }
            }
            self.page_start.get_or_insert(item.position);
            if item.kind & TABLE_ROW != 0 {
                let id = item.position[0];
                let header_height = self
                    .table_header
                    .filter(|&(block, _)| block == id)
                    .map_or(0, |(_, height)| height);
                if item.kind & TABLE_HEADER != 0 {
                    self.table_header = Some((id, header_height.saturating_add(item.height)));
                } else if self.used_height == 0
                    && header_height.saturating_add(item.height) <= self.page_height
                {
                    self.used_height = header_height;
                }
            } else {
                self.table_header = None;
            }
            if item.kind == SECTION {
                self.page_height = item.height;
            } else {
                self.used_height = self.used_height.saturating_add(item.height);
            }
            if item.is_row() {
                self.used_height = self
                    .used_height
                    .saturating_add(item.before.max(self.after_spacing));
                self.after_spacing = item.after;
            } else if item.kind != NOTE_ROW {
                self.after_spacing = 0;
            }
            self.rows_in_paragraph = if !item.is_row() {
                0
            } else if continuation && !start_new_page {
                self.rows_in_paragraph + 1
            } else {
                1
            };
            self.previous_item = Some(item);
            self.break_after = item.kind == PAGE_BREAK;
        }

        if self.items.is_empty() {
            if self.end_of_document {
                while pages < max_pages && !self.complete {
                    let start = self.page_start.take().unwrap_or(END);
                    result.extend([start[0], start[1], END[0], END[1]]);
                    pages += 1;
                    self.complete = !self.break_after;
                    self.break_after = false;
                }
                if self.complete {
                    result[0] = COMPLETE;
                }
            } else {
                result[0] = WAITING_FOR_INPUT;
            }
        }
        result
    }
}

impl Paginator {
    fn move_for_rules(&self, item: Item, continuation: bool, available: u32) -> Option<bool> {
        if item.kind & NOTE_ANCHOR != 0 {
            let Some(&first_note) = self.items.get(1) else {
                return self.end_of_document.then_some(false);
            };
            let joined = item.height.saturating_add(first_note.height);
            if first_note.kind == NOTE_ROW && joined > available && joined <= self.page_height {
                return Some(true);
            }
        }
        if !continuation && item.kind & (KEEP_LINES | KEEP_NEXT) != 0 {
            let kept = self.kept_height(item)?;
            if (available + 1..=self.page_height).contains(&kept) {
                return Some(true);
            }
        }
        if item.kind & WIDOW_CONTROL == 0 {
            return Some(false);
        }
        let Some(&next) = self.items.get(1) else {
            return self.end_of_document.then_some(false);
        };
        let two_rows = item.height.saturating_add(next.height);
        if !item.is_same_paragraph(next) || two_rows > self.page_height {
            return Some(false);
        }
        if !continuation {
            if two_rows > available {
                return Some(true);
            }
            let Some(&third) = self.items.get(2) else {
                return self.end_of_document.then_some(false);
            };
            let three_rows = two_rows.saturating_add(third.height);
            if item.is_same_paragraph(third)
                && three_rows > available
                && three_rows <= self.page_height
            {
                return match self.items.get(3) {
                    Some(&fourth) => Some(!item.is_same_paragraph(fourth)),
                    None => self.end_of_document.then_some(true),
                };
            }
            return Some(false);
        }
        if two_rows <= available || self.rows_in_paragraph < 2 {
            return Some(false);
        }
        // If the next row ends the paragraph, move this one with it.
        match self.items.get(2) {
            Some(&third) => Some(!item.is_same_paragraph(third)),
            None => self.end_of_document.then_some(true),
        }
    }

    fn kept_height(&self, first: Item) -> Option<u32> {
        let mut paragraph = first.position[0];
        let mut keep_next = first.kind & KEEP_NEXT != 0;
        let mut height = 0u32;
        let mut after = 0;
        for &row in &self.items {
            if !row.takes_space() {
                return Some(height);
            }
            let gap = if !row.is_row() || row.position == first.position {
                0
            } else {
                after.max(row.before)
            };
            if row.position[0] != paragraph {
                if !keep_next {
                    return Some(height);
                }
                if row.kind & (KEEP_NEXT | KEEP_LINES) == 0 {
                    return Some(height.saturating_add(gap).saturating_add(row.height));
                }
                paragraph = row.position[0];
                keep_next = row.kind & KEEP_NEXT != 0;
            }
            height = height.saturating_add(gap).saturating_add(row.height);
            after = if row.is_row() { row.after } else { after };
            if height > self.page_height {
                return Some(height);
            }
        }
        self.end_of_document.then_some(height)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn append(engine: &mut Paginator, rows: &[u32], final_input: bool) -> bool {
        let packet: Vec<_> = rows
            .chunks_exact(4)
            .flat_map(|row| [row[0], row[1], row[2], row[3], 0, 0])
            .collect();
        engine.append(&packet, final_input)
    }

    #[test]
    fn note_reference_moves_with_the_first_note_line_and_the_remainder_continues() {
        let mut engine = Paginator::new(100);
        assert!(append(
            &mut engine,
            &[1, 0, 65, ROW, 2, 0, 20, NOTE_ANCHOR],
            false
        ));
        assert_eq!(engine.step(10, 20), vec![WAITING_FOR_INPUT]);
        assert!(append(
            &mut engine,
            &[
                2, 1, 20, NOTE_ROW, 2, 2, 50, NOTE_ROW, 2, 3, 30, NOTE_ROW, 3, 0, 25, ROW
            ],
            true
        ));
        assert_eq!(
            engine.step(10, 20),
            vec![COMPLETE, 1, 0, 2, 0, 2, 0, 2, 3, 2, 3, 0, 0]
        );
    }

    #[test]
    fn starts_a_section_with_its_own_body_height() {
        let mut engine = Paginator::new(100);
        assert!(append(
            &mut engine,
            &[
                1, 0, 65, ROW, 2, 0, 55, SECTION, 2, 1, 25, ROW, 3, 0, 40, ROW
            ],
            true
        ));
        assert_eq!(
            engine.step(10, 20),
            vec![COMPLETE, 1, 0, 2, 0, 2, 0, 3, 0, 3, 0, 0, 0]
        );
    }

    #[test]
    fn waits_for_the_following_paragraph_before_placing_a_kept_heading() {
        let mut engine = Paginator::new(100);
        assert!(append(
            &mut engine,
            &[1, 0, 60, ROW, 2, 0, 25, KEEP_NEXT],
            false
        ));
        assert_eq!(engine.step(10, 20), vec![WAITING_FOR_INPUT]);
        assert!(append(&mut engine, &[3, 0, 30, ROW], true));
        assert_eq!(engine.step(10, 20), vec![COMPLETE, 1, 0, 2, 0, 2, 0, 0, 0]);
    }

    #[test]
    fn widow_control_keeps_the_last_two_rows_together() {
        let mut engine = Paginator::new(100);
        let mut rows = vec![1, 0, 40, ROW];
        for index in 0..5 {
            rows.extend([2, index, 15, WIDOW_CONTROL]);
        }
        assert!(append(&mut engine, &rows, true));
        assert_eq!(engine.step(10, 20), vec![COMPLETE, 1, 0, 2, 3, 2, 3, 0, 0]);
    }

    #[test]
    fn collapses_adjacent_spacing_and_drops_unused_spacing_at_the_page_end() {
        let mut engine = Paginator::new(100);
        assert!(engine.append(&[1, 0, 40, ROW, 0, 35, 2, 0, 25, ROW, 30, 50], false));
        assert_eq!(engine.step(10, 20), [WAITING_FOR_INPUT]);
        assert!(engine.append(&[3, 0, 70, ROW, 6, 0, 4, 0, 24, ROW, 0, 80], true));
        assert_eq!(engine.step(10, 20), [COMPLETE, 1, 0, 3, 0, 3, 0, 0, 0]);
    }

    #[test]
    fn only_moves_a_kept_paragraph_whole_if_it_fits_and_honors_explicit_page_breaks() {
        let mut engine = Paginator::new(100);
        let rows = [
            1, 0, 50, ROW, 2, 0, 30, KEEP_LINES, 2, 1, 30, KEEP_LINES, 2, 2, 0, PAGE_BREAK, 2, 3,
            80, KEEP_LINES, 2, 4, 80, KEEP_LINES,
        ];
        assert!(append(&mut engine, &rows, true));
        assert_eq!(
            engine.step(10, 20),
            vec![COMPLETE, 1, 0, 2, 0, 2, 0, 2, 3, 2, 3, 2, 4, 2, 4, 0, 0]
        );
    }

    #[test]
    fn streams_boundaries_without_waiting_for_the_last_batch() {
        let mut engine = Paginator::new(100);
        assert!(append(&mut engine, &[2, 0, 50, ROW, 2, 1, 50, ROW], false));
        assert_eq!(engine.step(10, 100), [WAITING_FOR_INPUT]);
        assert!(append(&mut engine, &[2, 2, 30, ROW, 5, 0, 75, ROW], false));
        assert_eq!(
            engine.step(10, 100),
            [WAITING_FOR_INPUT, 2, 0, 2, 2, 2, 2, 5, 0]
        );
        assert!(append(&mut engine, &[], true));
        assert_eq!(engine.step(10, 100), [COMPLETE, 5, 0, 0, 0]);
        assert_eq!(engine.step(10, 100), [COMPLETE]);
    }

    #[test]
    fn honors_both_budgets_and_preserves_the_pending_page() {
        let mut engine = Paginator::new(80);
        assert!(append(
            &mut engine,
            &[1, 0, 80, ROW, 1, 1, 81, ROW, 3, 0, 80, ROW],
            true
        ));
        assert_eq!(engine.step(10, 1), [WORK_PENDING]);
        assert_eq!(engine.step(1, 100), [WORK_PENDING, 1, 0, 1, 1]);
        assert_eq!(engine.step(1, 100), [WORK_PENDING, 1, 1, 3, 0]);
        assert_eq!(engine.step(1, 100), [COMPLETE, 3, 0, 0, 0]);
    }

    #[test]
    fn keeps_explicit_breaks_ordered_and_represents_empty_pages() {
        let mut engine = Paginator::new(100);
        assert!(append(
            &mut engine,
            &[
                1, 0, 0, START_PAGE, 1, 1, 20, ROW, 1, 2, 0, PAGE_BREAK, 1, 3, 0, PAGE_BREAK, 3, 0,
                0, START_PAGE, 3, 1, 20, ROW, 3, 2, 0, PAGE_BREAK,
            ],
            true
        ));
        assert_eq!(
            engine.step(3, 100),
            [WORK_PENDING, 1, 0, 1, 3, 1, 3, 3, 0, 3, 0, 0, 0]
        );
        assert_eq!(engine.step(3, 100), [COMPLETE, 0, 0, 0, 0]);
    }

    #[test]
    fn closes_a_page_before_a_paragraph_with_a_start_page_marker() {
        let mut engine = Paginator::new(100);
        assert!(append(
            &mut engine,
            &[1, 0, 20, ROW, 3, 0, 0, START_PAGE, 3, 1, 20, ROW],
            true
        ));
        assert_eq!(engine.step(10, 100), [COMPLETE, 1, 0, 3, 0, 3, 0, 0, 0]);
    }

    #[test]
    fn empty_document_has_one_page() {
        let mut engine = Paginator::new(100);
        assert!(append(&mut engine, &[], true));
        assert_eq!(engine.step(1, 1), [COMPLETE, 0, 0, 0, 0]);
    }

    #[test]
    fn rejects_invalid_measurements_without_consuming_them() {
        let mut engine = Paginator::new(100);
        assert!(!append(&mut engine, &[1, 0, 40, ROW, 1, 2, 50, ROW], false));
        assert!(!append(&mut engine, &[0, 0, 50, ROW], true));
        assert!(!append(&mut engine, &[1, 0, 50, PAGE_BREAK], true));
        assert!(append(&mut engine, &[1, 0, 50, ROW], true));
        assert!(!append(&mut engine, &[2, 0, 20, ROW], true));
        assert_eq!(engine.step(10, 100), [COMPLETE, 1, 0, 0, 0]);
    }
}
