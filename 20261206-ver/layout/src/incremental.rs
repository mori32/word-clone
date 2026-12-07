use super::{
    COMPLETE, END, ITEM_WORDS, Item, KEEP_NEXT, Paginator, Position, SECTION, TABLE_HEADER,
    WAITING_FOR_INPUT, WORK_PENDING,
};
use std::collections::{HashMap, HashSet};
use std::rc::Rc;
use wasm_bindgen::prelude::*;

type Page = [u32; 4];

#[derive(Clone)]
struct Block {
    id: u32,
    items: Rc<Vec<Item>>,
}

struct Snapshot {
    blocks: Vec<Block>,
    pages: Vec<Page>,
    positions: HashMap<u32, usize>,
    page_starts: HashMap<Position, usize>,
}

impl Snapshot {
    fn new(blocks: Vec<Block>, pages: Vec<Page>) -> Self {
        let positions = block_positions(&blocks).expect("validated block IDs");
        let page_starts = pages
            .iter()
            .enumerate()
            .map(|(i, page)| (start(page), i))
            .collect();
        Self {
            blocks,
            pages,
            positions,
            page_starts,
        }
    }

    fn page_containing(&self, block: usize, index: usize) -> usize {
        self.pages
            .partition_point(|page| {
                let [id, item] = start(page);
                self.positions
                    .get(&id)
                    .is_some_and(|&at| (at, item as usize) <= (block, index))
            })
            .saturating_sub(1)
    }
}

fn start(page: &Page) -> Position {
    [page[0], page[1]]
}

fn block_positions(blocks: &[Block]) -> Option<HashMap<u32, usize>> {
    let mut positions = HashMap::with_capacity(blocks.len());
    for (index, block) in blocks.iter().enumerate() {
        if positions.insert(block.id, index).is_some() {
            return None;
        }
    }
    Some(positions)
}

fn append_blocks(blocks: &mut Vec<Block>, items: &[u32]) {
    for data in items.chunks_exact(ITEM_WORDS) {
        let id = data[0];
        if blocks.last().is_none_or(|block| block.id != id) {
            blocks.push(Block {
                id,
                items: Rc::new(Vec::new()),
            });
        }
        Rc::make_mut(&mut blocks.last_mut().expect("nonempty block list").items)
            .push(Item::from_words(data));
    }
}

struct Delta {
    positions: HashMap<u32, usize>,
    first_page: usize,
    old_tail: usize,
    suffix: usize,
    cursor: (usize, usize),
    waiting: bool,
}

struct Job {
    blocks: Vec<Block>,
    pages: Vec<Page>,
    paginator: Paginator,
    delta: Option<Delta>,
    finished: bool,
}

#[wasm_bindgen]
pub struct Layout {
    height: u32,
    base: Option<Snapshot>,
    job: Option<Job>,
}

#[wasm_bindgen]
impl Layout {
    #[wasm_bindgen(constructor)]
    pub fn new(height: u32) -> Self {
        Self {
            height,
            base: None,
            job: None,
        }
    }

    pub fn reset(&mut self) {
        self.job = Some(Job {
            blocks: Vec::new(),
            pages: Vec::new(),
            paginator: Paginator::new(self.height),
            delta: None,
            finished: false,
        });
    }

    pub fn append_measurements(&mut self, items: &[u32], final_input: bool) -> bool {
        let Some(job) = self.job.as_mut() else {
            return false;
        };
        if job.delta.is_some() || !job.paginator.append(items, final_input) {
            return false;
        }
        append_blocks(&mut job.blocks, items);
        true
    }

    /// Each range is (start block ordinal, removed block count, inserted item count).
    pub fn apply_changes(&mut self, ranges: &[u32], items: &[u32]) -> bool {
        let Some(base) = self.base.as_ref() else {
            return false;
        };
        if ranges.is_empty() || !ranges.len().is_multiple_of(3) {
            return false;
        }

        let first_change = ranges[0] as usize;
        let mut old_cursor = 0;
        let mut item_cursor = 0usize;
        let mut blocks = Vec::new();
        for range in ranges.chunks_exact(3) {
            let [at, removed, added] = [range[0] as usize, range[1] as usize, range[2] as usize];
            if at < old_cursor
                || at > base.blocks.len()
                || removed > base.blocks.len() - at
                || (removed == 0 && added == 0)
            {
                return false;
            }
            let Some(item_end) = added
                .checked_mul(ITEM_WORDS)
                .and_then(|n| item_cursor.checked_add(n))
            else {
                return false;
            };
            let Some(packet) = items.get(item_cursor..item_end) else {
                return false;
            };
            let mut seen = HashSet::new();
            if validate_items(packet, END, &mut seen).is_none() {
                return false;
            }
            blocks.extend_from_slice(&base.blocks[old_cursor..at]);
            let mut added_blocks = Vec::new();
            append_blocks(&mut added_blocks, packet);
            blocks.extend(added_blocks);
            old_cursor = at + removed;
            item_cursor = item_end;
        }
        if item_cursor != items.len() {
            return false;
        }
        let suffix = blocks.len();
        blocks.extend_from_slice(&base.blocks[old_cursor..]);
        let Some(positions) = block_positions(&blocks) else {
            return false;
        };

        let mut affected = first_change;
        while affected > 0
            && base.blocks[affected - 1]
                .items
                .last()
                .is_some_and(|item| item.is_row() && item.kind & KEEP_NEXT != 0)
        {
            affected -= 1;
        }
        // A changed item or keep-with-next group can now fit on the preceding page.
        let first_page = if affected == 0 {
            0
        } else {
            base.page_containing(affected - 1, base.blocks[affected - 1].items.len() - 1)
        };
        let cursor = if affected == 0 {
            (0, 0)
        } else {
            let [id, index] = start(&base.pages[first_page]);
            (positions[&id], index as usize)
        };

        let page_height = blocks
            .iter()
            .take(cursor.0 + 1)
            .rev()
            .find_map(|block| {
                block
                    .items
                    .first()
                    .filter(|item| item.kind == SECTION)
                    .map(|item| item.height)
            })
            .unwrap_or(self.height);
        let mut paginator = Paginator::new(page_height);
        if cursor.1 > 0 {
            let block = &blocks[cursor.0];
            paginator.previous_item = Some(block.items[cursor.1 - 1]);
            let height = block.items[..cursor.1]
                .iter()
                .filter(|item| item.kind & TABLE_HEADER != 0)
                .fold(0u32, |total, item| total.saturating_add(item.height));
            if height > 0 {
                paginator.table_header = Some((block.id, height));
            }
        }

        self.job = Some(Job {
            blocks,
            pages: Vec::new(),
            paginator,
            finished: false,
            delta: Some(Delta {
                positions,
                first_page,
                old_tail: base.pages.len(),
                suffix,
                cursor,
                waiting: false,
            }),
        });
        true
    }

    /// Full calculations stream page bounds. A differential calculation returns its patch when complete.
    pub fn step(&mut self, max_pages: u32, max_items: u32) -> Vec<u32> {
        let Some(job) = self.job.as_mut() else {
            return vec![COMPLETE];
        };
        if job.finished {
            return vec![COMPLETE];
        }
        if let Some(delta) = job.delta.as_mut() {
            if (job.paginator.items.is_empty() || delta.waiting) && !job.paginator.end_of_document {
                let (mut block, mut index) = delta.cursor;
                for _ in 0..max_items.max(1) {
                    let Some(next) = job.blocks.get(block) else {
                        break;
                    };
                    job.paginator.items.push_back(next.items[index]);
                    index += 1;
                    if index == next.items.len() {
                        block += 1;
                        index = 0;
                    }
                }
                delta.cursor = (block, index);
                job.paginator.end_of_document = block == job.blocks.len();
            }

            let result = job.paginator.step(max_pages, max_items);
            delta.waiting = result[0] == WAITING_FOR_INPUT;
            let base = self.base.as_ref().expect("delta has a base");
            for page in result[1..].chunks_exact(4) {
                let page = [page[0], page[1], page[2], page[3]];
                let end = [page[2], page[3]];
                job.pages.push(page);
                if delta
                    .positions
                    .get(&end[0])
                    .is_some_and(|&index| index >= delta.suffix)
                {
                    if let Some(&old_tail) = base.page_starts.get(&end) {
                        // A fresh page starts at this item in both versions. No carried state in B1.
                        delta.old_tail = old_tail;
                        job.finished = true;
                        return vec![COMPLETE];
                    }
                }
            }
            job.finished = result[0] == COMPLETE;
            return vec![if job.finished { COMPLETE } else { WORK_PENDING }];
        }

        let result = job.paginator.step(max_pages, max_items);
        job.pages.extend(
            result[1..]
                .chunks_exact(4)
                .map(|p| [p[0], p[1], p[2], p[3]]),
        );
        job.finished = result[0] == COMPLETE;
        result
    }

    pub fn page_patch(&self) -> Vec<u32> {
        let Some(job) = self.job.as_ref().filter(|job| job.finished) else {
            return Vec::new();
        };
        let Some(delta) = job.delta.as_ref() else {
            return Vec::new();
        };
        let mut patch = vec![
            delta.first_page as u32,
            (delta.old_tail - delta.first_page) as u32,
        ];
        patch.extend(job.pages.iter().flatten());
        patch
    }

    pub fn accept(&mut self) -> bool {
        if !self.job.as_ref().is_some_and(|job| job.finished) {
            return false;
        }
        let job = self.job.take().expect("finished job");
        let pages = if let Some(delta) = job.delta {
            let old = &self.base.as_ref().expect("delta has a base").pages;
            let mut pages = old[..delta.first_page].to_vec();
            pages.extend(job.pages);
            pages.extend_from_slice(&old[delta.old_tail..]);
            pages
        } else {
            job.pages
        };
        self.base = Some(Snapshot::new(job.blocks, pages));
        true
    }

    pub fn cancel(&mut self) {
        self.job = None;
    }
}

fn validate_items(
    data: &[u32],
    mut previous: Position,
    seen: &mut HashSet<u32>,
) -> Option<Position> {
    if !data.len().is_multiple_of(ITEM_WORDS) {
        return None;
    }

    // Do not change the stream state when a packet is invalid.
    let mut additions = HashSet::new();
    for row in data.chunks_exact(ITEM_WORDS) {
        let item = Item::from_words(row);
        let [block, index] = item.position;
        let (kind, height) = (item.kind, item.height);
        let is_next = if block == previous[0] {
            block != 0 && previous[1].checked_add(1) == Some(index)
        } else {
            block != 0 && index == 0 && !seen.contains(&block) && additions.insert(block)
        };
        let valid = item.takes_space() && height > 0
            || matches!((kind, height), (super::PAGE_BREAK | super::START_PAGE, 0))
            || (kind == SECTION && height > 0 && index == 0);
        if !is_next || !valid || (!item.is_row() && (item.before != 0 || item.after != 0)) {
            return None;
        }
        previous = [block, index];
    }
    seen.extend(additions);
    Some(previous)
}

pub(super) fn append_stream(paginator: &mut Paginator, data: &[u32]) -> bool {
    let Some(position) = validate_items(data, paginator.last_position, &mut paginator.seen_blocks)
    else {
        return false;
    };
    paginator
        .items
        .extend(data.chunks_exact(ITEM_WORDS).map(Item::from_words));
    paginator.last_position = position;
    true
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{PAGE_BREAK, ROW, START_PAGE};

    fn finish(engine: &mut Layout, pages: u32, items: u32) {
        for _ in 0..10000 {
            if engine.step(pages, items)[0] == COMPLETE {
                return;
            }
        }
        panic!("layout did not complete");
    }

    fn layout(blocks: &[Vec<u32>], height: u32) -> Layout {
        let mut engine = Layout::new(height);
        engine.reset();
        assert!(engine.append_measurements(&blocks.concat(), true));
        finish(&mut engine, 2, 3);
        assert!(engine.accept());
        engine
    }

    fn compare(
        engine: &mut Layout,
        existing: &[Vec<u32>],
        changes: &[(usize, usize, Vec<Vec<u32>>)],
        h: u32,
    ) -> Vec<u32> {
        let mut updated = Vec::new();
        let mut cursor = 0;
        let mut ranges = Vec::new();
        let mut data = Vec::new();
        for (start, removed, added) in changes {
            updated.extend_from_slice(&existing[cursor..*start]);
            updated.extend_from_slice(added);
            cursor = start + removed;
            let contents = added.concat();
            ranges.extend([
                *start as u32,
                *removed as u32,
                (contents.len() / ITEM_WORDS) as u32,
            ]);
            data.extend(contents);
        }
        updated.extend_from_slice(&existing[cursor..]);
        assert!(engine.apply_changes(&ranges, &data));
        finish(engine, 1, 2);
        let patch = engine.page_patch();
        let before = engine.base.as_ref().unwrap().pages.clone();
        assert!(engine.accept());
        let after = &engine.base.as_ref().unwrap().pages;
        let reference = layout(&updated, h);
        assert_eq!(after, &reference.base.unwrap().pages);
        let mut patched = before;
        let begin = patch[0] as usize;
        patched.splice(
            begin..begin + patch[1] as usize,
            patch[2..].chunks_exact(4).map(|p| [p[0], p[1], p[2], p[3]]),
        );
        assert_eq!(&patched, after);
        patch
    }

    fn row(id: u32, height: u32) -> Vec<u32> {
        vec![id, 0, height, ROW, 0, 0]
    }

    #[test]
    fn section_height_and_keep_chains_survive_incremental_restart() {
        let mut original = (1..=24).map(|id| row(id, 35)).collect::<Vec<_>>();
        original[6] = vec![7, 0, 85, SECTION, 0, 0, 7, 1, 33, ROW, 0, 0];
        original[16] = vec![17, 0, 35, KEEP_NEXT, 0, 0];
        original[17] = vec![18, 0, 22, KEEP_NEXT, 0, 0];
        for index in [7, 12, 18, 19] {
            compare(
                &mut layout(&original, 120),
                &original,
                &[(index, 1, vec![row(index as u32 + 1, 16)])],
                120,
            );
        }
    }

    #[test]
    fn head_middle_tail_and_empty_inputs_match_full_pagination() {
        let original: Vec<_> = (1..=40).map(|id| row(id, 25)).collect();
        for changes in [
            vec![(0, 0, vec![row(99, 25)])],
            vec![(12, 1, vec![])],
            vec![(40, 0, vec![row(98, 25)])],
            vec![(39, 1, vec![row(40, 90)])],
            vec![(0, 40, vec![])],
            vec![(0, 1, vec![row(70, 25)]), (24, 2, vec![row(40 + 1, 55)])],
        ] {
            compare(&mut layout(&original, 100), &original, &changes, 100);
        }
        compare(&mut layout(&[], 100), &[], &[(0, 0, vec![row(1, 1)])], 100);
    }

    #[test]
    fn reuses_untouched_tail_and_restarts_on_preceding_page() {
        let original: Vec<_> = (1..=100).map(|id| row(id, 50)).collect();
        let patch = compare(
            &mut layout(&original, 100),
            &original,
            &[(18, 1, vec![row(19, 50)])],
            100,
        );
        assert_eq!(patch[0], 8);
        assert_eq!(patch[1], 2);
    }

    #[test]
    fn handles_boundaries_inside_paragraphs_and_explicit_breaks() {
        let original = vec![
            vec![
                9, 0, 70, ROW, 0, 0, 9, 1, 40, ROW, 0, 0, 9, 2, 0, PAGE_BREAK, 0, 0, 9, 3, 30, ROW,
                0, 0,
            ],
            vec![3, 0, 0, START_PAGE, 0, 0, 3, 1, 20, ROW, 0, 0],
            row(10, 20),
            vec![18, 0, 0, PAGE_BREAK, 0, 0],
        ];
        for changes in [
            vec![(1, 1, vec![])],
            vec![(1, 0, vec![row(31, 20)])],
            vec![(3, 1, vec![row(18, 120)])],
            vec![(0, 1, vec![row(9, 105)])],
        ] {
            compare(&mut layout(&original, 100), &original, &changes, 100);
        }
    }

    #[test]
    fn cancellation_keeps_the_accepted_base_even_after_a_result_is_ready() {
        let original: Vec<_> = (1..=25).map(|id| row(id, 30)).collect();
        let mut engine = layout(&original, 100);
        let base = engine.base.as_ref().unwrap().pages.clone();
        for count in [0, 1, 100] {
            assert!(engine.apply_changes(&[1, 1, 1], &row(2, 5)));
            for _ in 0..count {
                engine.step(1, 1);
            }
            engine.cancel();
            assert!(!engine.accept());
            assert_eq!(engine.base.as_ref().unwrap().pages, base);
        }
        compare(
            &mut engine,
            &original,
            &[(1, 1, vec![row(2, 6)]), (20, 1, vec![])],
            100,
        );
    }

    #[test]
    fn malformed_ranges_and_duplicate_ids_leave_the_base_available() {
        let original = vec![row(1, 55), row(2, 45), row(3, 50)];
        let mut engine = layout(&original, 100);
        assert!(!engine.apply_changes(&[1, 2, 1, 2, 0, 0], &row(2, 10)));
        assert!(!engine.apply_changes(&[2, 0, 1], &row(1, 10)));
        assert!(!engine.apply_changes(&[1, 1, 2], &row(2, 10)));
        compare(&mut engine, &original, &[(2, 1, vec![row(3, 90)])], 100);
    }

    #[test]
    fn differential_and_full_agree_over_many_mixed_measurements() {
        let mut state = 15u32;
        let mut next = || {
            state = state.wrapping_mul(1664525).wrapping_add(1013904223);
            state
        };
        for run in 0..100 {
            let mut original = Vec::new();
            for id in 1..=20 {
                let mut block = Vec::new();
                for index in 0..(next() % 6 + 1) {
                    let value = next() >> 16;
                    let (kind, height) = match value % 9 {
                        0 => (PAGE_BREAK, 0),
                        1 => (START_PAGE, 0),
                        _ => (ROW, value % 150 + 1),
                    };
                    let (before, after) = if kind == ROW {
                        (value % 21, value % 13)
                    } else {
                        (0, 0)
                    };
                    block.extend([id, index, height, kind, before, after]);
                }
                original.push(block);
            }
            let at = (next() as usize) % 19;
            let removed = (next() as usize) % 3;
            let added = if removed == 0 || run % 2 == 0 {
                vec![row(99, 35)]
            } else {
                vec![]
            };
            compare(
                &mut layout(&original, 100),
                &original,
                &[(at, removed, added)],
                100,
            );
        }
    }
}
