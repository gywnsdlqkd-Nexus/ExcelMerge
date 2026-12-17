// Build identity for _native (design memo v4 1.2; review V1-04, R2-09).
// Every input arrives as an environment variable (set by native/build_native.py) or
// as a cargo build-script variable; each is declared rerun-if-env-changed so a change
// forces a rebuild. Output: two compile-time strings,
//   EXCELMERGE_NATIVE_IDENTITY  "key=value;key=value;..."  (parsed by build_identity())
//   EXCELMERGE_NATIVE_VERSION   readable "<crate>+<source hash>;variant=...;..."
use std::env;

const INPUTS: [&str; 7] = [
    "EXCELMERGE_NATIVE_SRC_HASH",
    "EXCELMERGE_NATIVE_LOCK_HASH",
    "EXCELMERGE_NATIVE_RUSTC_HASH",
    "EXCELMERGE_NATIVE_PY_VERSION",
    "EXCELMERGE_NATIVE_EXT_SUFFIX",
    "PYO3_USE_RAW_DYLIB",
    "CARGO_ENCODED_RUSTFLAGS",
];

fn var(k: &str) -> String {
    env::var(k).ok().filter(|v| !v.is_empty()).unwrap_or_else(|| "unknown".to_string())
}

fn main() {
    for v in INPUTS {
        println!("cargo:rerun-if-env-changed={}", v);
    }
    // Read port (read design memo v2, 4.3): the calamine version actually locked, so the
    // shim can check the pairing with the python-calamine binding the loader imports.
    println!("cargo:rerun-if-changed=Cargo.lock");
    let calamine_version = locked_version("calamine");
    let profile = var("PROFILE");
    let mut features: Vec<String> = env::vars()
        .filter_map(|(k, _)| k.strip_prefix("CARGO_FEATURE_").map(|f| f.to_lowercase().replace('_', "-")))
        .collect();
    features.sort();
    let test_hooks = features.iter().any(|f| f == "test-hooks");
    let variant = if test_hooks { "test" } else if profile == "release" { "release" } else { "debug" };
    let link_mode = match env::var("PYO3_USE_RAW_DYLIB") {
        Ok(v) if v != "1" => "import-lib",
        _ => "raw-dylib",
    };
    let rustflags = env::var("CARGO_ENCODED_RUSTFLAGS").unwrap_or_default();
    let flags_id = if rustflags.is_empty() { "-".to_string() } else { format!("{:016x}", fnv1a(rustflags.as_bytes())) };
    let feats = if features.is_empty() { "-".to_string() } else { features.join(",") };
    let fields = [
        ("crate_version", var("CARGO_PKG_VERSION")),
        ("source_hash", var("EXCELMERGE_NATIVE_SRC_HASH")),
        ("lock_hash", var("EXCELMERGE_NATIVE_LOCK_HASH")),
        ("rustc_hash", var("EXCELMERGE_NATIVE_RUSTC_HASH")),
        ("python_version", var("EXCELMERGE_NATIVE_PY_VERSION")),
        ("ext_suffix", var("EXCELMERGE_NATIVE_EXT_SUFFIX")),
        ("target", var("TARGET")),
        ("profile", profile.clone()),
        ("features", feats.clone()),
        ("variant", variant.to_string()),
        ("link_mode", link_mode.to_string()),
        ("rustflags", flags_id.clone()),
        ("calamine_version", calamine_version),
    ];
    let identity: Vec<String> = fields.iter().map(|(k, v)| format!("{}={}", k, v)).collect();
    println!("cargo:rustc-env=EXCELMERGE_NATIVE_IDENTITY={}", identity.join(";"));
    println!(
        "cargo:rustc-env=EXCELMERGE_NATIVE_VERSION={}+{};variant={};profile={};features={};link={};rustflags={}",
        var("CARGO_PKG_VERSION"), var("EXCELMERGE_NATIVE_SRC_HASH"), variant, profile, feats, link_mode, flags_id
    );
}

// Version of a package in Cargo.lock ("unknown" if absent or ambiguous).
fn locked_version(name: &str) -> String {
    let dir = env::var("CARGO_MANIFEST_DIR").unwrap_or_default();
    let text = std::fs::read_to_string(std::path::Path::new(&dir).join("Cargo.lock")).unwrap_or_default();
    let want = format!("name = \"{}\"", name);
    let mut found: Vec<String> = Vec::new();
    let mut lines = text.lines();
    while let Some(l) = lines.next() {
        if l.trim() == want {
            if let Some(v) = lines.next() {
                if let Some(rest) = v.trim().strip_prefix("version = \"") {
                    found.push(rest.trim_end_matches('"').to_string());
                }
            }
        }
    }
    if found.len() == 1 { found.remove(0) } else { "unknown".to_string() }
}

// Small stable hash for the rustflags string (no extra crate).
fn fnv1a(data: &[u8]) -> u64 {
    let mut h: u64 = 0xcbf29ce484222325;
    for b in data {
        h ^= *b as u64;
        h = h.wrapping_mul(0x100000001b3);
    }
    h
}
