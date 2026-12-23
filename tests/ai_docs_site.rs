//! The browsable AI documentation must list every page.
//!
//! `docs/ai/index.html` renders the pages listed in `docs/ai/index.json`.
//! A page that exists on disk but is missing from the index is invisible in
//! the browser — which is exactly the bug this test exists to prevent: the
//! first version of the index listed only the 37 group pages, so 96 of the
//! 133 pages (every individual function) could not be reached.
//!
//! Regenerate with `node scripts/gen-ai-index.js`.

use std::collections::HashSet;
use std::path::{Path, PathBuf};

fn docs_ai() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("docs")
        .join("ai")
}

/// Every `.md` / `.txt` file under `docs/ai/`, as `ai/…` paths relative to `docs/`
/// (the same form `index.json` uses).
fn files_on_disk() -> HashSet<String> {
    let root = docs_ai();
    let mut out = HashSet::new();
    fn walk(dir: &Path, root: &Path, out: &mut HashSet<String>) {
        let Ok(entries) = std::fs::read_dir(dir) else {
            return;
        };
        for e in entries.flatten() {
            let p = e.path();
            if p.is_dir() {
                walk(&p, root, out);
            } else if matches!(
                p.extension().and_then(|s| s.to_str()),
                Some("md") | Some("txt")
            ) {
                let rel = p.strip_prefix(root).unwrap();
                out.insert(format!("ai/{}", rel.to_string_lossy().replace('\\', "/")));
            }
        }
    }
    walk(&root, &root, &mut out);
    out
}

/// The paths listed in `index.json`, as `docs`-relative paths (`ai/...`).
fn listed_in_index() -> Vec<String> {
    let raw = std::fs::read_to_string(docs_ai().join("index.json"))
        .expect("docs/ai/index.json must exist (run scripts/gen-ai-index.js)");
    // A tiny extractor: the index is generated, so its shape is stable.
    let mut out = Vec::new();
    for line in raw.lines() {
        let line = line.trim();
        if let Some(rest) = line.strip_prefix("\"path\": \"") {
            if let Some(end) = rest.find('"') {
                out.push(rest[..end].to_string());
            }
        }
    }
    out
}

#[test]
fn every_ai_page_is_reachable_from_the_browser_index() {
    let on_disk = files_on_disk();
    let listed: HashSet<String> = listed_in_index().into_iter().collect();

    let missing: Vec<_> = on_disk.iter().filter(|p| !listed.contains(*p)).collect();
    assert!(
        missing.is_empty(),
        "{} page(s) exist under docs/ai/ but are not in index.json, so they \
         cannot be reached in the browser viewer. Run \
         `node scripts/gen-ai-index.js`.\nMissing:\n  {}",
        missing.len(),
        missing
            .iter()
            .map(|s| s.as_str())
            .collect::<Vec<_>>()
            .join("\n  ")
    );
}

#[test]
fn every_index_entry_points_at_a_real_file() {
    let on_disk = files_on_disk();
    let mut broken = Vec::new();
    for p in listed_in_index() {
        // both sets use the "ai/…" form
        if !on_disk.contains(&p) {
            broken.push(p);
        }
    }
    assert!(
        broken.is_empty(),
        "index.json lists {} page(s) that do not exist:\n  {}",
        broken.len(),
        broken.join("\n  ")
    );
}

/// The viewer must not swallow the `.md` prefix twice.
///
/// The page lives at `docs/ai/`, and the index paths start with `ai/`, so a
/// naive `fetch(slug)` requests `/ai/ai/…` and 404s. That was a live bug.
#[test]
fn viewer_strips_the_ai_prefix_before_fetching() {
    let html = std::fs::read_to_string(docs_ai().join("index.html"))
        .expect("docs/ai/index.html must exist");
    assert!(
        html.contains(r#"slug.indexOf("ai/") === 0 ? slug.slice(3) : slug"#),
        "index.html must strip a leading `ai/` from the slug before fetching, \
         otherwise every page 404s as /ai/ai/…"
    );
}

/// Sidebar highlighting compares the decoded slug, not the encoded one.
#[test]
fn viewer_decodes_the_slug_before_highlighting() {
    let html = std::fs::read_to_string(docs_ai().join("index.html"))
        .expect("docs/ai/index.html must exist");
    assert!(
        html.contains("decodeURIComponent"),
        "markActive must compare decoded slugs; data-slug is URL-encoded \
         (\"ai%2F…\") while the page slug is not (\"ai/…\")"
    );
}
