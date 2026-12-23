mod fs_retry;
mod metafile;
mod pdf_ops;
mod xlsx_charts;
mod xlsx_formula_excel;
mod xlsx_hidden;
mod xlsx_ops;
mod xlsx_patch;
mod xlsx_patch_charts;
mod xlsx_patch_formula;
mod xlsx_patch_styles;
mod xlsx_patch_xml;
mod xlsx_pivot;
mod xlsx_restruct;
mod xlsx_restruct_ref;
mod xlsx_restruct_xml;

use serde_json::json;
use std::env;
use std::process;

fn print_err(msg: &str) -> ! {
    eprintln!("{}", json!({ "error": msg }));
    process::exit(1);
}

fn main() {
    let args: Vec<String> = env::args().skip(1).collect();
    if args.is_empty() {
        print_err("Usage: patrufoi-core <pdf|xlsx> <subcommand> [args...]");
    }

    match args[0].as_str() {
        "version" => {
            println!("{}", json!({ "name": "patrufoi-core", "version": env!("CARGO_PKG_VERSION") }));
        }
        "pdf" => handle_pdf(&args[1..]),
        "xlsx" => handle_xlsx(&args[1..]),
        "image" => handle_image(&args[1..]),
        other => print_err(&format!("Unknown module: {other}")),
    }
}

fn handle_image(args: &[String]) {
    if args.len() < 4 || args[0] != "metafile" {
        print_err("Usage: patrufoi-core image metafile <input> <output.png> <max_width>");
    }
    let max_width: u32 = args[3].parse().unwrap_or_else(|_| print_err("Invalid max width"));
    match metafile::render(&args[1], &args[2], max_width) {
        Ok(res) => println!("{}", serde_json::to_string(&res).unwrap()),
        Err(e) => print_err(&e),
    }
}

fn handle_xlsx(args: &[String]) {
    if args.is_empty() {
        print_err("Usage: patrufoi-core xlsx <read|write|patch|pivot> ...");
    }

    match args[0].as_str() {
        "read" => {
            if args.len() < 2 {
                print_err("Usage: patrufoi-core xlsx read <input.xlsx>");
            }
            match xlsx_ops::xlsx_read(&args[1]) {
                Ok(wb) => println!("{}", serde_json::to_string(&wb).unwrap()),
                Err(e) => print_err(&e),
            }
        }
        "write" => {
            if args.len() < 3 {
                print_err("Usage: patrufoi-core xlsx write <input.json> <output.xlsx>");
            }
            match xlsx_ops::xlsx_write(&args[1], &args[2]) {
                Ok(res) => println!("{}", serde_json::to_string(&res).unwrap()),
                Err(e) => print_err(&e),
            }
        }
        "patch" => {
            if args.len() < 4 {
                print_err("Usage: patrufoi-core xlsx patch <original.xlsx> <model.json> <output.xlsx>");
            }
            match xlsx_patch::xlsx_patch(&args[1], &args[2], &args[3]) {
                Ok(res) => println!("{}", serde_json::to_string(&res).unwrap()),
                Err(e) => print_err(&e),
            }
        }
        "pivot" => {
            if args.len() < 4 {
                print_err("Usage: patrufoi-core xlsx pivot <input.xlsx> <job.json> <output.xlsx>");
            }
            match xlsx_pivot::xlsx_pivot(&args[1], &args[2], &args[3]) {
                Ok(res) => println!("{}", serde_json::to_string(&res).unwrap()),
                Err(e) => print_err(&e),
            }
        }
        other => print_err(&format!("Unknown xlsx subcommand: {other}")),
    }
}

fn handle_pdf(args: &[String]) {
    if args.is_empty() {
        print_err("Usage: patrufoi-core pdf <info|extract-text|export-markdown|rotate|reorder|merge> ...");
    }

    match args[0].as_str() {
        "info" => {
            if args.len() < 2 {
                print_err("Usage: patrufoi-core pdf info <input.pdf>");
            }
            match pdf_ops::pdf_info(&args[1]) {
                Ok(info) => println!("{}", serde_json::to_string(&info).unwrap()),
                Err(e) => print_err(&e),
            }
        }
        "extract-text" => {
            if args.len() < 2 {
                print_err("Usage: patrufoi-core pdf extract-text <input.pdf>");
            }
            match pdf_ops::pdf_extract_text(&args[1]) {
                Ok(res) => println!("{}", serde_json::to_string(&res).unwrap()),
                Err(e) => print_err(&e),
            }
        }
        "export-markdown" => {
            if args.len() < 3 {
                print_err("Usage: patrufoi-core pdf export-markdown <input.pdf> <output.md>");
            }
            match pdf_ops::pdf_export_markdown(&args[1], &args[2]) {
                Ok(res) => println!("{}", serde_json::to_string(&res).unwrap()),
                Err(e) => print_err(&e),
            }
        }
        "rotate" => {
            if args.len() < 5 {
                print_err("Usage: patrufoi-core pdf rotate <input.pdf> <output.pdf> <page|p1,p2,...|all> <degrees>");
            }
            let deg: i64 = args[4].parse().unwrap_or_else(|_| print_err("Invalid degrees"));
            let res = if args[3].eq_ignore_ascii_case("all") {
                pdf_ops::pdf_rotate_pages(&args[1], &args[2], None, deg)
            } else {
                let pages: Vec<u32> = args[3]
                    .split(',')
                    .filter(|s| !s.trim().is_empty())
                    .map(|s| s.trim().parse::<u32>().unwrap_or_else(|_| print_err("Invalid page number")))
                    .collect();
                pdf_ops::pdf_rotate_pages(&args[1], &args[2], Some(&pages), deg)
            };
            match res {
                Ok(out) => println!("{}", serde_json::to_string(&out).unwrap()),
                Err(e) => print_err(&e),
            }
        }
        "reorder" => {
            if args.len() < 4 {
                print_err("Usage: patrufoi-core pdf reorder <input.pdf> <output.pdf> <p1,p2,...>");
            }
            let pages: Vec<u32> = args[3]
                .split(',')
                .filter(|s| !s.trim().is_empty())
                .map(|s| s.trim().parse::<u32>().unwrap_or_else(|_| print_err("Invalid page list")))
                .collect();
            match pdf_ops::pdf_reorder_or_delete(&args[1], &args[2], &pages) {
                Ok(res) => println!("{}", serde_json::to_string(&res).unwrap()),
                Err(e) => print_err(&e),
            }
        }
        "insert-blank" => {
            if args.len() < 4 {
                print_err("Usage: patrufoi-core pdf insert-blank <input.pdf> <output.pdf> <after_page|end>");
            }
            let after_page = if args[3].eq_ignore_ascii_case("end") {
                None
            } else {
                Some(args[3].parse::<u32>().unwrap_or_else(|_| print_err("Invalid after_page")))
            };
            match pdf_ops::pdf_insert_blank(&args[1], &args[2], after_page) {
                Ok(res) => println!("{}", serde_json::to_string(&res).unwrap()),
                Err(e) => print_err(&e),
            }
        }
        "merge" => {
            if args.len() < 3 {
                print_err("Usage: patrufoi-core pdf merge <output.pdf> <in1.pdf> [in2.pdf ...]");
            }
            match pdf_ops::pdf_merge(&args[1], &args[2..]) {
                Ok(res) => println!("{}", serde_json::to_string(&res).unwrap()),
                Err(e) => print_err(&e),
            }
        }
        "set-meta" => {
            if args.len() < 4 {
                print_err("Usage: patrufoi-core pdf set-meta <input.pdf> <title> <producer>");
            }
            let title = if args[2].is_empty() { None } else { Some(args[2].as_str()) };
            let producer = if args[3].is_empty() { None } else { Some(args[3].as_str()) };
            match pdf_ops::pdf_set_meta(&args[1], title, producer) {
                Ok(res) => println!("{}", serde_json::to_string(&res).unwrap()),
                Err(e) => print_err(&e),
            }
        }
        "from-images" => {
            if args.len() < 4 {
                print_err("Usage: patrufoi-core pdf from-images <output.pdf> <a4|auto> (--json <paths.json> | <img1> [img2 ...])");
            }
            let image_paths: Vec<String> = if args.len() == 5 && args[3] == "--json" {
                let raw = std::fs::read_to_string(&args[4])
                    .unwrap_or_else(|e| print_err(&format!("Nu am putut citi lista de imagini: {e}")));
                serde_json::from_str(&raw)
                    .unwrap_or_else(|e| print_err(&format!("Listă de imagini JSON invalidă: {e}")))
            } else {
                args[3..].to_vec()
            };
            match pdf_ops::pdf_from_images(&args[1], &args[2], &image_paths) {
                Ok(res) => println!("{}", serde_json::to_string(&res).unwrap()),
                Err(e) => print_err(&e),
            }
        }
        other => print_err(&format!("Unknown pdf subcommand: {other}")),
    }
}
