//! Inspect VBA project: извлича модули от `.xlsm` / `vbaProject.bin`.
//!
//! Употреба:
//!   cargo run --example inspect_vba -- "<vbaProject.bin>" [--dump]
//!   cargo run --example inspect_vba -- "<xlsm>" [--dump]
//!
//! Ако е подаден `.xlsm`, примерът ще го разархивира автоматично (изисква
//! unzip/external tool). Затова по-добре подай директно `xl/vbaProject.bin`.

use std::env;
use std::fs;

use vba_emulator::extract::cfb::CompoundFile;
use vba_emulator::extract::extract_modules;

fn main() {
    let args: Vec<String> = env::args().collect();
    if args.len() < 2 {
        eprintln!("Usage: inspect_vba <vbaProject.bin> [--dump]");
        std::process::exit(2);
    }
    let path = &args[1];
    let dump = args.iter().any(|a| a == "--dump");
    let bytes = match fs::read(path) {
        Ok(b) => b,
        Err(e) => {
            eprintln!("Cannot read {}: {}", path, e);
            std::process::exit(1);
        }
    };

    println!("File: {} ({} bytes)", path, bytes.len());

    if dump {
        match CompoundFile::open(bytes.clone()) {
            Ok(cfb) => {
                println!("\n=== CFB streams ===");
                for s in cfb.streams() {
                    println!("{:<32} size={}", s.name, s.size);
                }
            }
            Err(e) => eprintln!("CFB error: {}", e),
        }
        return;
    }

    match extract_modules(&bytes) {
        Ok(modules) => {
            println!(
                "\n{} modules ({} decompressed):\n",
                modules.len(),
                modules.iter().filter(|m| m.decompressed_ok).count()
            );
            println!(
                "{:<24} {:<10} {:>10} {:>10} {}",
                "NAME", "KIND", "RAW", "DECODED", "STATUS"
            );
            println!("{}", "-".repeat(76));
            for m in &modules {
                let st = if m.decompressed_ok { "ok" } else { "FAILED" };
                println!(
                    "{:<24} {:<10} {:>10} {:>10} {}",
                    m.name,
                    format!("{:?}", m.kind),
                    m.raw_size,
                    m.source.len(),
                    st
                );
            }
            println!("\n=== First 40 lines of the first decompressed module ===\n");
            if let Some(m) = modules
                .iter()
                .find(|m| m.decompressed_ok && !m.source.is_empty())
            {
                println!("-- {} --", m.name);
                for line in m.source.lines().take(40) {
                    println!("{}", line);
                }
            } else {
                println!("(no successfully decompressed module)");
            }
        }
        Err(e) => {
            eprintln!("Error: {}", e);
            std::process::exit(1);
        }
    }
}
