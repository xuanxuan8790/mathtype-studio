#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

use std::env;
use std::fs;
use std::io::{BufRead, BufReader};
use std::path::{Path, PathBuf};
use std::process::{Command, Stdio};
use std::time::{Duration, SystemTime, UNIX_EPOCH};

use serde::{Deserialize, Serialize};
use serde_json::{json, Value};
use sha2::{Digest, Sha256};
use tauri::{AppHandle, Emitter, Manager};
use tauri_plugin_dialog::DialogExt;
use tauri_plugin_updater::UpdaterExt;

#[cfg(windows)]
use std::os::windows::process::CommandExt;
#[cfg(windows)]
const CREATE_NO_WINDOW: u32 = 0x08000000;

const PY_PROBE: &str = r#"
import sys, json, importlib.util
def has(name):
    try:
        return importlib.util.find_spec(name) is not None
    except Exception:
        return False
mods = ["lxml", "olefile", "PIL", "win32com", "fitz"]
print(json.dumps({
    "version": sys.version.split()[0],
    "packages": {m: has(m) for m in mods},
}))
"#;

#[derive(Debug, Deserialize, Clone)]
#[serde(rename_all = "camelCase", default)]
struct ConvertOptions {
    formula_size: f32,
    dpi: u32,
    normalize_spaces: bool,
    scale_previews: bool,
    render_check: bool,
    latex_preset: String,
}

impl Default for ConvertOptions {
    fn default() -> Self {
        Self {
            formula_size: 10.5,
            dpi: 600,
            normalize_spaces: true,
            scale_previews: true,
            render_check: true,
            latex_preset: String::new(),
        }
    }
}

#[derive(Clone, Debug)]
struct PythonRunner {
    program: String,
    prefix: Vec<String>,
    version: String,
    packages: Value,
}

impl PythonRunner {
    fn core_ok(&self) -> bool {
        self.pkg("lxml") && self.pkg("olefile")
    }

    fn pkg(&self, name: &str) -> bool {
        self.packages
            .get(name)
            .and_then(|v| v.as_bool())
            .unwrap_or(false)
    }

    fn display(&self) -> String {
        let prefix = if self.prefix.is_empty() {
            String::new()
        } else {
            format!(" {}", self.prefix.join(" "))
        };
        format!("{}{} ({})", self.program, prefix, self.version)
    }
}

#[derive(Serialize, Clone)]
#[serde(rename_all = "camelCase")]
struct RuntimeInfo {
    app_version: String,
    python: Option<String>,
    python_ok: bool,
    python_note: String,
    mathtype_rs: Option<String>,
    mathtype_version: String,
    scripts_dir: Option<String>,
    pandoc: Option<String>,
    word_available: bool,
    pdf_frontends: Vec<String>,
    pdf_command: String,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct FileMeta {
    path: String,
    name: String,
    ext: String,
    size: u64,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct ConvertResult {
    output_path: String,
    work_dir: String,
    route: String,
    summary: Value,
}

struct Ctx {
    app: AppHandle,
    python: PythonRunner,
    scripts: PathBuf,
    mathtype_rs: PathBuf,
    pandoc: Option<PathBuf>,
    options: ConvertOptions,
    work: PathBuf,
    pdf_command: String,
    word_ready: bool,
}

fn emit_log(app: &AppHandle, level: &str, message: impl Into<String>) {
    let _ = app.emit(
        "convert-log",
        json!({ "level": level, "message": message.into() }),
    );
}

fn emit_progress(app: &AppHandle, percent: u32, label: &str) {
    let _ = app.emit(
        "convert-progress",
        json!({ "percent": percent, "label": label }),
    );
}

fn emit_update_progress(app: &AppHandle, percent: u32, label: &str) {
    let _ = app.emit(
        "update-progress",
        json!({ "percent": percent, "label": label }),
    );
}

fn user_data_root() -> PathBuf {
    if let Ok(appdata) = env::var("APPDATA") {
        return PathBuf::from(appdata).join("MathTypeStudio");
    }
    if let Ok(home) = env::var("USERPROFILE") {
        return PathBuf::from(home).join(".mathtype-studio");
    }
    env::temp_dir().join("MathTypeStudio")
}

fn runtime_dir(_app: &AppHandle) -> PathBuf {
    user_data_root().join("runtime")
}

fn normalize_repo(input: &str) -> Option<String> {
    let mut text = input.trim();
    if text.is_empty() {
        return None;
    }
    for prefix in ["https://github.com/", "http://github.com/", "github.com/"] {
        if let Some(rest) = text.strip_prefix(prefix) {
            text = rest;
            break;
        }
    }
    let text = text.trim_end_matches('/').trim_end_matches(".git");
    let parts: Vec<&str> = text.split('/').filter(|p| !p.is_empty()).collect();
    if parts.len() == 2
        && parts
            .iter()
            .all(|p| p.chars().all(|c| c.is_ascii_alphanumeric() || matches!(c, '-' | '_' | '.')))
    {
        Some(format!("{}/{}", parts[0], parts[1]))
    } else {
        None
    }
}

fn update_raw_base(config: &Value) -> String {
    config
        .get("updateRawBase")
        .and_then(|v| v.as_str())
        .map(|s| s.trim().trim_end_matches('/'))
        .filter(|s| !s.is_empty())
        .unwrap_or("https://raw.githubusercontent.com")
        .to_string()
}

fn update_branch(config: &Value) -> String {
    config
        .get("updateBranch")
        .and_then(|v| v.as_str())
        .map(|s| s.trim())
        .filter(|s| !s.is_empty())
        .unwrap_or("main")
        .to_string()
}

fn update_route(config: &Value) -> Option<String> {
    config
        .get("networkRoute")
        .and_then(|v| v.as_str())
        .map(|s| s.trim().to_string())
        .filter(|s| !s.is_empty())
        .or_else(|| {
            env::var("HTTPS_PROXY")
                .ok()
                .or_else(|| env::var("https_proxy").ok())
                .map(|s| s.trim().to_string())
                .filter(|s| !s.is_empty())
        })
}

fn build_update_client(config: &Value, timeout: Duration) -> Result<reqwest::Client, String> {
    let mut builder = reqwest::Client::builder()
        .user_agent("MathTypeStudio-Updater/0.2")
        .timeout(timeout);
    if let Some(route) = update_route(config) {
        let route = reqwest::Proxy::all(&route).map_err(|e| format!("更新网络配置无效: {e}"))?;
        builder = builder.proxy(route);
    }
    builder
        .build()
        .map_err(|e| format!("初始化网络客户端失败: {e}"))
}

fn apply_updater_proxy(
    mut builder: tauri_plugin_updater::UpdaterBuilder,
    config: &Value,
) -> Result<tauri_plugin_updater::UpdaterBuilder, String> {
    if let Some(route) = update_route(config) {
        let url: reqwest::Url = route.parse().map_err(|e| format!("更新网络配置无效: {e}"))?;
        builder = builder.proxy(url);
    }
    Ok(builder)
}

fn sha256_hex(data: &[u8]) -> String {
    let mut hasher = Sha256::new();
    hasher.update(data);
    hasher.finalize().iter().map(|b| format!("{b:02x}")).collect()
}

fn which(name: &str) -> Option<PathBuf> {
    let path = env::var_os("PATH")?;
    let exts: Vec<String> = if name.to_ascii_lowercase().ends_with(".exe") {
        vec![String::new()]
    } else {
        vec![".exe".to_string(), String::new()]
    };
    for dir in env::split_paths(&path) {
        for ext in &exts {
            let candidate = dir.join(format!("{name}{ext}"));
            if candidate.is_file() {
                return Some(candidate);
            }
        }
    }
    None
}

fn probe_python(program: &str, prefix: &[String]) -> Option<PythonRunner> {
    let mut cmd = Command::new(program);
    cmd.args(prefix)
        .args(["-c", PY_PROBE])
        .stdout(Stdio::piped())
        .stderr(Stdio::null());
    #[cfg(windows)]
    cmd.creation_flags(CREATE_NO_WINDOW);
    let output = cmd.output().ok()?;
    if !output.status.success() {
        return None;
    }
    let stdout = String::from_utf8_lossy(&output.stdout);
    let line = stdout.lines().rev().find(|l| !l.trim().is_empty())?;
    let value: Value = serde_json::from_str(line.trim()).ok()?;
    Some(PythonRunner {
        program: program.to_string(),
        prefix: prefix.to_vec(),
        version: value
            .get("version")
            .and_then(|v| v.as_str())
            .unwrap_or("?")
            .to_string(),
        packages: value.get("packages").cloned().unwrap_or_else(|| json!({})),
    })
}

fn find_python() -> Option<PythonRunner> {
    let mut candidates: Vec<(String, Vec<String>)> = Vec::new();
    if let Ok(explicit) = env::var("MATHTYPE_STUDIO_PYTHON") {
        if !explicit.trim().is_empty() {
            candidates.push((explicit, Vec::new()));
        }
    }
    for version in ["-3.11", "-3.12", "-3.10", "-3"] {
        candidates.push(("py".to_string(), vec![version.to_string()]));
    }
    candidates.push(("python".to_string(), Vec::new()));
    candidates.push(("python3".to_string(), Vec::new()));

    let mut fallback = None;
    for (program, prefix) in candidates {
        if let Some(runner) = probe_python(&program, &prefix) {
            if runner.core_ok() {
                return Some(runner);
            }
            if fallback.is_none() {
                fallback = Some(runner);
            }
        }
    }
    fallback
}

fn resolve_pandoc() -> Option<PathBuf> {
    if let Ok(explicit) = env::var("PANDOC") {
        let path = PathBuf::from(explicit);
        if path.is_file() {
            return Some(path);
        }
    }
    which("pandoc")
}

fn resolve_scripts_dir(app: &AppHandle) -> Option<PathBuf> {
    let mut candidates = Vec::new();
    if let Ok(explicit) = env::var("MATHTYPE_STUDIO_SCRIPTS") {
        candidates.push(PathBuf::from(explicit));
    }
    candidates.push(runtime_dir(app).join("scripts"));
    if let Ok(legacy) = app.path().app_data_dir() {
        candidates.push(legacy.join("runtime").join("scripts"));
    }
    if let Ok(exe) = env::current_exe() {
        if let Some(dir) = exe.parent() {
            candidates.push(dir.join("resources").join("scripts"));
            candidates.push(dir.join("scripts"));
        }
    }
    if let Ok(resource) = app.path().resource_dir() {
        candidates.push(resource.join("resources").join("scripts"));
        candidates.push(resource.join("scripts"));
    }
    candidates.push(
        PathBuf::from(env!("CARGO_MANIFEST_DIR"))
            .join("resources")
            .join("scripts"),
    );
    if let Ok(home) = env::var("USERPROFILE") {
        candidates.push(
            PathBuf::from(&home)
                .join(".agent")
                .join("skills")
                .join("sugar-mathtype-docx")
                .join("scripts"),
        );
    }
    candidates
        .into_iter()
        .find(|dir| dir.join("convert_docx.py").is_file())
}

fn resolve_mathtype_rs(app: &AppHandle) -> Option<PathBuf> {
    if let Ok(explicit) = env::var("MATHTYPE_RS") {
        let path = PathBuf::from(explicit);
        if path.is_file() {
            return Some(path);
        }
    }
    let runtime_bin = runtime_dir(app).join("bin").join("mathtype-rs.exe");
    if runtime_bin.is_file() {
        return Some(runtime_bin);
    }
    if let Ok(legacy) = app.path().app_data_dir() {
        let legacy_bin = legacy.join("runtime").join("bin").join("mathtype-rs.exe");
        if legacy_bin.is_file() {
            return Some(legacy_bin);
        }
    }
    if let Ok(exe) = env::current_exe() {
        if let Some(dir) = exe.parent() {
            for rel in [
                PathBuf::from("resources").join("bin").join("mathtype-rs.exe"),
                PathBuf::from("bin").join("mathtype-rs.exe"),
            ] {
                let path = dir.join(rel);
                if path.is_file() {
                    return Some(path);
                }
            }
        }
    }
    if let Ok(resource) = app.path().resource_dir() {
        for rel in ["resources/bin/mathtype-rs.exe", "bin/mathtype-rs.exe"] {
            let path = resource.join(rel);
            if path.is_file() {
                return Some(path);
            }
        }
    }
    let bundled = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("resources")
        .join("bin")
        .join("mathtype-rs.exe");
    if bundled.is_file() {
        return Some(bundled);
    }
    if let Ok(home) = env::var("USERPROFILE") {
        let root = PathBuf::from(home)
            .join(".agents")
            .join("tools")
            .join("mathtype-rs");
        if root.is_dir() {
            let mut found: Vec<PathBuf> = fs::read_dir(&root)
                .ok()?
                .filter_map(|entry| entry.ok())
                .map(|entry| entry.path().join("mathtype-rs.exe"))
                .filter(|path| path.is_file())
                .collect();
            found.sort();
            if let Some(path) = found.pop() {
                return Some(path);
            }
        }
    }
    None
}

fn mathtype_version(converter: &Path) -> String {
    let mut cmd = Command::new(converter);
    cmd.arg("--version").stdout(Stdio::piped()).stderr(Stdio::null());
    #[cfg(windows)]
    cmd.creation_flags(CREATE_NO_WINDOW);
    match cmd.output() {
        Ok(out) if out.status.success() => String::from_utf8_lossy(&out.stdout).trim().to_string(),
        _ => "unknown".to_string(),
    }
}

fn word_executable_exists() -> bool {
    let candidates = [
        r"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE",
        r"C:\Program Files (x86)\Microsoft Office\root\Office16\WINWORD.EXE",
        r"C:\Program Files\Microsoft Office\Office16\WINWORD.EXE",
        r"C:\Program Files (x86)\Microsoft Office\Office16\WINWORD.EXE",
    ];
    candidates.iter().any(|p| Path::new(p).is_file())
}

fn detect_pdf_clis() -> Vec<(String, String)> {
    let defs = [
        ("mineru", "mineru -p \"{input}\" -o \"{outputDir}\""),
        (
            "magic-pdf",
            "magic-pdf -p \"{input}\" -o \"{outputDir}\" -m auto",
        ),
        (
            "marker_single",
            "marker_single \"{input}\" --output_dir \"{outputDir}\"",
        ),
        (
            "docling",
            "docling --from pdf --to md --output \"{outputDir}\" \"{input}\"",
        ),
    ];
    let mut found: Vec<(String, String)> = defs
        .iter()
        .filter(|(name, _)| which(name).is_some())
        .map(|(name, template)| (name.to_string(), template.to_string()))
        .collect();
    if Path::new(r"E:\software\mineru\run_mineru.cmd").is_file() {
        found.push((
            "mineru-local".to_string(),
            "cmd /c call \"E:\\software\\mineru\\run_mineru.cmd\" \"{input}\" \"{outputDir}\"".to_string(),
        ));
    }
    found
}

fn config_path(_app: &AppHandle) -> PathBuf {
    user_data_root().join("config.json")
}

fn load_config(app: &AppHandle) -> Value {
    let path = config_path(app);
    if let Ok(text) = fs::read_to_string(&path) {
        if let Ok(value) = serde_json::from_str(&text) {
            return value;
        }
    }
    // 兼容旧版本目录（升级安装不丢失设置）
    if let Ok(legacy_dir) = app.path().app_config_dir() {
        let legacy = legacy_dir.join("config.json");
        if let Ok(text) = fs::read_to_string(legacy) {
            if let Ok(value) = serde_json::from_str(&text) {
                return value;
            }
        }
    }
    json!({ "pdfCommand": "", "updateRepo": "", "networkRoute": "" })
}

fn collect_runtime_info(app: &AppHandle) -> RuntimeInfo {
    let python = find_python();
    let mathtype = resolve_mathtype_rs(app);
    let scripts = resolve_scripts_dir(app);
    let pandoc = resolve_pandoc();
    let config = load_config(app);
    let pdf_command = config
        .get("pdfCommand")
        .and_then(|v| v.as_str())
        .unwrap_or("")
        .trim()
        .to_string();
    let pdf_frontends = detect_pdf_clis()
        .into_iter()
        .map(|(name, _)| name)
        .collect::<Vec<_>>();
    let py_has_word = python
        .as_ref()
        .map(|p| p.pkg("win32com") && p.pkg("fitz"))
        .unwrap_or(false);
    let python_ok = python.as_ref().map(|p| p.core_ok()).unwrap_or(false);
    let missing = python
        .as_ref()
        .map(|p| {
            let mut list = Vec::new();
            if !p.pkg("lxml") {
                list.push("lxml");
            }
            if !p.pkg("olefile") {
                list.push("olefile");
            }
            if !p.pkg("PIL") {
                list.push("Pillow");
            }
            if !p.pkg("win32com") {
                list.push("pywin32");
            }
            if !p.pkg("fitz") {
                list.push("PyMuPDF");
            }
            list.join("、")
        })
        .unwrap_or_else(|| "未找到 Python".to_string());
    RuntimeInfo {
        app_version: app.package_info().version.to_string(),
        python: python.as_ref().map(|p| p.display()),
        python_ok,
        python_note: if missing.is_empty() {
            "依赖完整".to_string()
        } else {
            format!("缺少: {missing}")
        },
        mathtype_rs: mathtype.as_ref().map(|p| p.to_string_lossy().to_string()),
        mathtype_version: mathtype
            .as_ref()
            .map(|p| mathtype_version(p))
            .unwrap_or_else(|| "未找到".to_string()),
        scripts_dir: scripts.map(|p| p.to_string_lossy().to_string()),
        pandoc: pandoc.map(|p| p.to_string_lossy().to_string()),
        word_available: word_executable_exists() && py_has_word,
        pdf_frontends,
        pdf_command,
    }
}

fn unique_output_path(parent: &Path, stem: &str) -> PathBuf {
    let mut candidate = parent.join(format!("{stem}_MathType.docx"));
    let mut index = 2;
    while candidate.exists() {
        candidate = parent.join(format!("{stem}_MathType_{index}.docx"));
        index += 1;
    }
    candidate
}

fn run_process(
    app: &AppHandle,
    program: &Path,
    args: &[String],
    cwd: Option<&Path>,
) -> Result<Vec<String>, String> {
    run_process_str(app, &program.to_string_lossy(), args, cwd)
}

fn run_process_str(
    app: &AppHandle,
    program: &str,
    args: &[String],
    cwd: Option<&Path>,
) -> Result<Vec<String>, String> {
    emit_log(
        app,
        "cmd",
        format!("$ {} {}", program, args.join(" ")),
    );
    let mut cmd = Command::new(program);
    cmd.args(args);
    if let Some(dir) = cwd {
        cmd.current_dir(dir);
    }
    cmd.env("PYTHONIOENCODING", "utf-8")
        .env("PYTHONUTF8", "1")
        .stdout(Stdio::piped())
        .stderr(Stdio::piped());
    #[cfg(windows)]
    cmd.creation_flags(CREATE_NO_WINDOW);
    let mut child = cmd
        .spawn()
        .map_err(|e| format!("无法启动 {program}: {e}"))?;
    let stdout = child.stdout.take().ok_or("无法读取标准输出")?;
    let stderr = child.stderr.take().ok_or("无法读取错误输出")?;
    let app_out = app.clone();
    let app_err = app.clone();
    let out_thread = std::thread::spawn(move || {
        let mut reader = BufReader::new(stdout);
        let mut lines = Vec::new();
        let mut buf = Vec::new();
        loop {
            buf.clear();
            match reader.read_until(b'\n', &mut buf) {
                Ok(0) | Err(_) => break,
                Ok(_) => {
                    let text = String::from_utf8_lossy(&buf);
                    let line = text.trim_end_matches(&['\r', '\n'][..]).to_string();
                    emit_log(&app_out, "info", line.clone());
                    lines.push(line);
                }
            }
        }
        lines
    });
    let err_thread = std::thread::spawn(move || {
        let mut reader = BufReader::new(stderr);
        let mut lines = Vec::new();
        let mut buf = Vec::new();
        loop {
            buf.clear();
            match reader.read_until(b'\n', &mut buf) {
                Ok(0) | Err(_) => break,
                Ok(_) => {
                    let text = String::from_utf8_lossy(&buf);
                    let line = text.trim_end_matches(&['\r', '\n'][..]).to_string();
                    emit_log(&app_err, "error", line.clone());
                    lines.push(line);
                }
            }
        }
        lines
    });
    let status = child.wait().map_err(|e| format!("等待进程失败: {e}"))?;
    let out_lines = out_thread.join().unwrap_or_default();
    let err_lines = err_thread.join().unwrap_or_default();
    if !status.success() {
        let err_tail: Vec<String> = err_lines
            .iter()
            .rev()
            .take(10)
            .cloned()
            .collect::<Vec<_>>()
            .into_iter()
            .rev()
            .collect();
        let out_tail: Vec<String> = out_lines
            .iter()
            .rev()
            .take(6)
            .cloned()
            .collect::<Vec<_>>()
            .into_iter()
            .rev()
            .collect();
        let detail = if !err_tail.is_empty() {
            err_tail.join("\n")
        } else {
            out_tail.join("\n")
        };
        return Err(format!(
            "命令退出码 {}\n{}",
            status.code().unwrap_or(-1),
            detail
        ));
    }
    Ok(out_lines
        .into_iter()
        .chain(err_lines.into_iter())
        .collect())
}

fn run_python_script(
    ctx: &Ctx,
    script_name: &str,
    args: &[String],
    cwd: Option<&Path>,
) -> Result<Vec<String>, String> {
    let script = ctx.scripts.join(script_name);
    if !script.is_file() {
        return Err(format!("缺少脚本: {}", script.display()));
    }
    let mut all_args = ctx.python.prefix.clone();
    all_args.push(script.to_string_lossy().to_string());
    all_args.extend_from_slice(args);
    run_process_str(&ctx.app, &ctx.python.program, &all_args, cwd)
}

fn run_python_inline(ctx: &Ctx, code: &str, args: &[String]) -> Result<Vec<String>, String> {
    let mut all_args = ctx.python.prefix.clone();
    all_args.push("-c".to_string());
    all_args.push(code.to_string());
    all_args.extend_from_slice(args);
    run_process_str(&ctx.app, &ctx.python.program, &all_args, None)
}

fn read_json(path: &Path) -> Option<Value> {
    fs::read_to_string(path)
        .ok()
        .and_then(|text| serde_json::from_str(&text).ok())
}

fn convert_docx_source(
    ctx: &Ctx,
    source_docx: &Path,
    final_output: &Path,
    label: &str,
) -> Result<Value, String> {
    emit_progress(&ctx.app, 15, "正在转换 OMML → MathType OLE");
    let report_dir = ctx.work.join(format!("report-{label}"));
    let mut args = vec![
        source_docx.to_string_lossy().to_string(),
        final_output.to_string_lossy().to_string(),
        "--converter".to_string(),
        ctx.mathtype_rs.to_string_lossy().to_string(),
        "--size".to_string(),
        ctx.options.formula_size.to_string(),
        "--dpi".to_string(),
        ctx.options.dpi.to_string(),
        "--report-dir".to_string(),
        report_dir.to_string_lossy().to_string(),
    ];
    if ctx.options.normalize_spaces {
        args.push("--normalize-spaces".to_string());
    }
    if ctx.options.scale_previews {
        args.push("--scale-previews".to_string());
    }
    if ctx.options.render_check {
        if ctx.word_ready {
            args.push("--render-pdf".to_string());
            args.push(ctx.work.join("preview.pdf").to_string_lossy().to_string());
            args.push("--preview-dir".to_string());
            args.push(ctx.work.join("pages").to_string_lossy().to_string());
        } else {
            emit_log(
                &ctx.app,
                "warn",
                "未检测到可用的 Word / pywin32 / PyMuPDF，跳过 Word 版面渲染检查（结构校验与回读仍会执行）",
            );
        }
    }
    run_python_script(ctx, "convert_docx.py", &args, None)?;
    let summary_path = report_dir.join("summary.json");
    let summary = read_json(&summary_path).ok_or_else(|| {
        format!(
            "转换结束但未找到汇总报告: {}",
            summary_path.to_string_lossy()
        )
    })?;
    Ok(summary)
}

fn postprocess_direct_ole(ctx: &Ctx, work_docx: &Path) -> Result<Value, String> {
    let mut postprocess = json!({});
    if ctx.options.normalize_spaces {
        emit_progress(&ctx.app, 45, "清理小圆圈风险字符");
        let args = vec![
            work_docx.to_string_lossy().to_string(),
            "--in-place".to_string(),
        ];
        run_python_script(ctx, "normalize_text_spaces.py", &args, None)?;
        postprocess["spaces"] = json!(true);
    }
    if ctx.options.scale_previews {
        emit_progress(&ctx.app, 55, "裁剪预览并修正公式行距");
        let args = vec![
            work_docx.to_string_lossy().to_string(),
            "--in-place".to_string(),
            "--base-size".to_string(),
            ctx.options.formula_size.to_string(),
            "--dpi".to_string(),
            ctx.options.dpi.to_string(),
        ];
        run_python_script(ctx, "scale_previews.py", &args, None)?;
        postprocess["previews"] = json!(true);
    }

    emit_progress(&ctx.app, 70, "校验 OLE / MTEF 结构");
    let structure_path = ctx.work.join("structure.json");
    let _ = fs::remove_file(&structure_path);
    let verify_args = vec![
        work_docx.to_string_lossy().to_string(),
        "--ole-only".to_string(),
        "--json-out".to_string(),
        structure_path.to_string_lossy().to_string(),
    ];
    if let Err(err) = run_python_script(ctx, "verify_mathtype.py", &verify_args, None) {
        let detail = read_json(&structure_path)
            .map(|v| v.to_string())
            .unwrap_or_default();
        return Err(format!("OLE 结构校验失败：{err}\n{detail}"));
    }
    let structure = read_json(&structure_path).unwrap_or_else(|| json!({}));

    emit_progress(&ctx.app, 80, "反向导出 LaTeX 校验可读性");
    let export_dir = ctx.work.join("ole-latex");
    let _ = fs::create_dir_all(&export_dir);
    let batch_args = vec![
        "batch-convert".to_string(),
        work_docx.to_string_lossy().to_string(),
        "--to".to_string(),
        "latex".to_string(),
        "--mode".to_string(),
        "export".to_string(),
        "--out".to_string(),
        export_dir.to_string_lossy().to_string(),
        "--json".to_string(),
    ];
    run_process(&ctx.app, &ctx.mathtype_rs, &batch_args, None)?;
    let export_report = read_json(&export_dir.join("report.json")).unwrap_or_else(|| json!({}));
    let failures = export_report
        .get("failures")
        .and_then(|v| v.as_array())
        .map(|a| a.len())
        .unwrap_or(0);
    let export_total = export_report.get("total").and_then(|v| v.as_u64());
    let export_succeeded = export_report.get("succeeded").and_then(|v| v.as_u64());
    if export_report.get("aborted").and_then(|v| v.as_bool()) == Some(true)
        || failures > 0
        || export_total.is_none()
        || export_total != export_succeeded
    {
        return Err(format!("OLE 反向导出 LaTeX 失败: {export_report}"));
    }
    let roundtrip = json!({
        "total": export_total,
        "succeeded": export_succeeded,
        "failures": failures,
    });

    let render = if ctx.options.render_check && ctx.word_ready {
        emit_progress(&ctx.app, 88, "Word 打开并导出 PDF 检查版面");
        let render_path = ctx.work.join("render.json");
        let _ = fs::remove_file(&render_path);
        let render_args = vec![
            work_docx.to_string_lossy().to_string(),
            "--pdf".to_string(),
            ctx.work.join("preview.pdf").to_string_lossy().to_string(),
            "--preview-dir".to_string(),
            ctx.work.join("pages").to_string_lossy().to_string(),
            "--json-out".to_string(),
            render_path.to_string_lossy().to_string(),
        ];
        if let Err(err) = run_python_script(ctx, "render_and_check.py", &render_args, None) {
            let detail = read_json(&render_path)
                .map(|v| v.to_string())
                .unwrap_or_default();
            return Err(format!("Word 版面检查失败：{err}\n{detail}"));
        }
        let stats = read_json(&render_path).unwrap_or_else(|| json!({}));
        if stats.get("passed").and_then(|v| v.as_bool()) != Some(true) {
            return Err(format!("Word 版面检查未通过：{stats}"));
        }
        stats
    } else {
        if ctx.options.render_check && !ctx.word_ready {
            emit_log(
                &ctx.app,
                "warn",
                "未检测到可用的 Word / pywin32 / PyMuPDF，跳过 Word 版面渲染检查",
            );
        }
        Value::Null
    };

    Ok(json!({
        "conversion_total": structure.get("mathtype_ole"),
        "conversion_succeeded": structure.get("mathtype_ole"),
        "structure": structure,
        "roundtrip": roundtrip,
        "render": render,
        "postprocess": postprocess,
        "activation_tested": false,
    }))
}

fn collect_files_recursive(dir: &Path, out: &mut Vec<PathBuf>) {
    if let Ok(entries) = fs::read_dir(dir) {
        for entry in entries.filter_map(|e| e.ok()) {
            let path = entry.path();
            let name = entry.file_name().to_string_lossy().to_string();
            if name == "__MACOSX" || name == ".git" || name == "node_modules" {
                continue;
            }
            if path.is_dir() {
                collect_files_recursive(&path, out);
            } else if path.is_file() {
                out.push(path);
            }
        }
    }
}

fn find_main_tex(dir: &Path) -> Option<PathBuf> {
    let mut files = Vec::new();
    collect_files_recursive(dir, &mut files);
    let mut best: Option<(i64, PathBuf)> = None;
    for path in files {
        if path
            .extension()
            .and_then(|e| e.to_str())
            .map(|e| e.eq_ignore_ascii_case("tex"))
            != Some(true)
        {
            continue;
        }
        let mut score = 0i64;
        if path
            .file_name()
            .and_then(|n| n.to_str())
            .map(|n| n.eq_ignore_ascii_case("main.tex"))
            == Some(true)
        {
            score += 100;
        }
        if let Ok(text) = fs::read_to_string(&path) {
            if text.contains("\\documentclass") {
                score += 50;
            }
            score += (text.len() as i64).min(40) / 4;
        }
        if best.as_ref().map(|(s, _)| score > *s).unwrap_or(true) {
            best = Some((score, path));
        }
    }
    best.map(|(_, p)| p)
}

fn find_bib_file(tex_dir: &Path) -> Option<PathBuf> {
    let direct = tex_dir.join("refs.bib");
    if direct.is_file() {
        return Some(direct);
    }
    let mut bibs: Vec<PathBuf> = fs::read_dir(tex_dir)
        .ok()?
        .filter_map(|e| e.ok())
        .map(|e| e.path())
        .filter(|p| {
            p.is_file()
                && p.extension()
                    .and_then(|e| e.to_str())
                    .map(|e| e.eq_ignore_ascii_case("bib"))
                    == Some(true)
        })
        .collect();
    if bibs.len() == 1 {
        bibs.pop()
    } else {
        None
    }
}

fn extract_zip(ctx: &Ctx, zip_path: &Path, dest: &Path) -> Result<(), String> {
    fs::create_dir_all(dest).map_err(|e| e.to_string())?;
    let code = "import sys, zipfile; zipfile.ZipFile(sys.argv[1]).extractall(sys.argv[2])";
    let args = vec![
        zip_path.to_string_lossy().to_string(),
        dest.to_string_lossy().to_string(),
    ];
    run_python_inline(ctx, code, &args)?;
    Ok(())
}

fn convert_latex(
    ctx: &Ctx,
    tex_path: &Path,
    final_output: &Path,
) -> Result<Value, String> {
    emit_progress(&ctx.app, 15, "正在解析 LaTeX 并生成 MathType 嵌入对象");
    let intermediate = ctx.work.join("latex_direct.docx");
    let mut args = vec![
        "docx".to_string(),
        tex_path.to_string_lossy().to_string(),
        "-o".to_string(),
        intermediate.to_string_lossy().to_string(),
    ];
    if !ctx.options.latex_preset.trim().is_empty() {
        args.push("--preset".to_string());
        args.push(ctx.options.latex_preset.trim().to_string());
    }
    if let Some(pandoc) = &ctx.pandoc {
        args.push("--pandoc".to_string());
        args.push(pandoc.to_string_lossy().to_string());
    }
    let tex_dir = tex_path.parent().unwrap_or(Path::new("."));
    if let Some(bib) = find_bib_file(tex_dir) {
        args.push("--bibliography".to_string());
        args.push(bib.to_string_lossy().to_string());
    }
    run_process(&ctx.app, &ctx.mathtype_rs, &args, Some(tex_dir))?;
    if !intermediate.is_file() {
        return Err("mathtype-rs 未生成中间 DOCX".to_string());
    }
    let summary = postprocess_direct_ole(ctx, &intermediate)?;
    if let Some(parent) = final_output.parent() {
        fs::create_dir_all(parent).map_err(|e| e.to_string())?;
    }
    fs::copy(&intermediate, final_output).map_err(|e| format!("写入输出文件失败: {e}"))?;
    Ok(summary)
}

fn split_command_line(input: &str) -> Vec<String> {
    let mut args = Vec::new();
    let mut current = String::new();
    let mut quote: Option<char> = None;
    let mut chars = input.chars().peekable();
    while let Some(ch) = chars.next() {
        match quote {
            Some(q) => {
                if ch == q {
                    quote = None;
                } else if ch == '\\' && q == '"' {
                    if let Some(&next) = chars.peek() {
                        if next == '"' || next == '\\' {
                            current.push(chars.next().unwrap());
                        } else {
                            current.push(ch);
                        }
                    } else {
                        current.push(ch);
                    }
                } else {
                    current.push(ch);
                }
            }
            None => {
                if ch == '"' || ch == '\'' {
                    quote = Some(ch);
                } else if ch.is_whitespace() {
                    if !current.is_empty() {
                        args.push(std::mem::take(&mut current));
                    }
                } else {
                    current.push(ch);
                }
            }
        }
    }
    if !current.is_empty() {
        args.push(current);
    }
    args
}

fn rewrite_html_img_dims(html: &str) -> String {
    // Pandoc's Markdown→HTML writer turns image {width=..in height=..in} into
    // style="width:..in;height:..in", but its HTML→DOCX reader ignores CSS style.
    // Convert those style dimensions into HTML width/height pixel attributes.
    let needle = "style=\"";
    let mut out = String::with_capacity(html.len());
    let mut rest = html;
    while let Some(pos) = rest.find(needle) {
        out.push_str(&rest[..pos]);
        let after = &rest[pos + needle.len()..];
        if let Some(end_q) = after.find('"') {
            let style_body = &after[..end_q];
            let mut w_in: Option<f64> = None;
            let mut h_in: Option<f64> = None;
            for part in style_body.split(';') {
                let part = part.trim();
                if let Some(v) = part.strip_prefix("width:") {
                    if let Some(num) = v.strip_suffix("in") {
                        w_in = num.trim().parse().ok();
                    }
                } else if let Some(v) = part.strip_prefix("height:") {
                    if let Some(num) = v.strip_suffix("in") {
                        h_in = num.trim().parse().ok();
                    }
                }
            }
            if let (Some(w), Some(h)) = (w_in, h_in) {
                let w_px = (w * 96.0).round() as i64;
                let h_px = (h * 96.0).round() as i64;
                out.push_str(&format!("width=\"{}\" height=\"{}\"", w_px, h_px));
                rest = &after[end_q + 1..];
                continue;
            }
        }
        out.push_str(needle);
        rest = after;
    }
    out.push_str(rest);
    out
}

fn convert_pdf(ctx: &Ctx, pdf_path: &Path, final_output: &Path) -> Result<Value, String> {
    let template = if !ctx.pdf_command.trim().is_empty() {
        ctx.pdf_command.trim().to_string()
    } else if let Some((_, default_template)) = detect_pdf_clis().into_iter().next() {
        default_template
    } else {
        let msg = "未检测到 PDF 解析前端。\n请在右上角“设置”中填写 PDF 前端命令模板（支持 {input} 和 {outputDir} 占位符，例如 MinerU / Magic-PDF / 自定义 API 包装脚本），或先把 PDF 转成 LaTeX / DOCX 再拖入。";
        emit_log(&ctx.app, "error", msg);
        return Err(msg.to_string());
    };

    emit_progress(&ctx.app, 10, "PDF 前端解析中（可能需要较长时间）");
    let frontend_dir = ctx.work.join("pdf_frontend");
    fs::create_dir_all(&frontend_dir).map_err(|e| e.to_string())?;
    let parts = split_command_line(&template);
    if parts.is_empty() {
        return Err("PDF 前端命令模板为空".to_string());
    }
    let program = &parts[0];
    let args: Vec<String> = parts[1..]
        .iter()
        .map(|part| {
            part.replace("{input}", &pdf_path.to_string_lossy())
                .replace("{outputDir}", &frontend_dir.to_string_lossy())
        })
        .collect();
    run_process_str(&ctx.app, program, &args, Some(&frontend_dir))?;

    let mut files = Vec::new();
    collect_files_recursive(&frontend_dir, &mut files);
    let pick = |ext: &str| -> Option<PathBuf> {
        let mut matches: Vec<PathBuf> = files
            .iter()
            .filter(|p| {
                p.extension()
                    .and_then(|e| e.to_str())
                    .map(|e| e.eq_ignore_ascii_case(ext))
                    == Some(true)
            })
            .cloned()
            .collect();
        matches.sort_by_key(|p| std::cmp::Reverse(fs::metadata(p).map(|m| m.len()).unwrap_or(0)));
        matches.into_iter().next()
    };

    let mut summary = if let Some(docx) = pick("docx") {
        emit_log(&ctx.app, "info", format!("PDF 前端输出 DOCX: {}", docx.display()));
        convert_docx_source(ctx, &docx, final_output, "pdf-docx")?
    } else if let Some(zip) = pick("zip") {
        emit_log(&ctx.app, "info", format!("PDF 前端输出 ZIP: {}", zip.display()));
        let extracted = ctx.work.join("pdf_src");
        extract_zip(ctx, &zip, &extracted)?;
        let tex = find_main_tex(&extracted)
            .ok_or_else(|| "PDF 前端输出的压缩包中未找到 .tex 文件".to_string())?;
        convert_latex(ctx, &tex, final_output)?
    } else if let Some(tex) = pick("tex") {
        emit_log(&ctx.app, "info", format!("PDF 前端输出 TeX: {}", tex.display()));
        convert_latex(ctx, &tex, final_output)?
    } else if let Some(md) = pick("md") {
        emit_log(&ctx.app, "info", format!("PDF 前端输出 Markdown: {}", md.display()));
        let pandoc = ctx
            .pandoc
            .as_ref()
            .ok_or_else(|| "PDF 前端输出 Markdown，但未找到 Pandoc，无法转为 DOCX".to_string())?;
        let layout_docx = ctx.work.join("pdf_layout_omml.docx");
        let build_args = vec![
            "--md".to_string(),
            md.to_string_lossy().to_string(),
            "--pdf".to_string(),
            pdf_path.to_string_lossy().to_string(),
            "--output".to_string(),
            layout_docx.to_string_lossy().to_string(),
            "--pandoc".to_string(),
            pandoc.to_string_lossy().to_string(),
        ];
        emit_progress(&ctx.app, 12, "按期刊双栏版式重建 Word");
        let layout_result = run_python_script(ctx, "build_journal_docx.py", &build_args, None);
        let layout_ok = match layout_result {
            Ok(_) if layout_docx.is_file() => true,
            Ok(_) => {
                emit_log(
                    &ctx.app,
                    "warn",
                    "期刊版式重建未生成输出，回退到通用 Markdown 转换",
                );
                false
            }
            Err(err) => {
                emit_log(
                    &ctx.app,
                    "warn",
                    format!("期刊版式重建失败（{err}），回退到通用 Markdown 转换"),
                );
                false
            }
        };
        if layout_ok {
            emit_log(
                &ctx.app,
                "info",
                "已按期刊双栏版式生成论文 Word（双栏、页眉页脚、居中公式与编号、三线表）",
            );
            convert_docx_source(ctx, &layout_docx, final_output, "pdf-layout")?
        } else {
            convert_pdf_markdown_fallback(ctx, &md, pandoc, final_output)?
        }
    } else {
        return Err(
            "PDF 前端已运行，但输出目录中未找到 .docx / .tex / .zip / .md 文件".to_string(),
        );
    };
    if let Some(obj) = summary.as_object_mut() {
        obj.insert("pdf_frontend".to_string(), json!(template));
    }
    Ok(summary)
}

fn convert_pdf_markdown_fallback(
    ctx: &Ctx,
    md: &Path,
    pandoc: &Path,
    final_output: &Path,
) -> Result<Value, String> {
    let frontend_dir = ctx.work.join("pdf_frontend");
    let omml_docx = ctx.work.join("pdf_omml.docx");
    let md_dir = md.parent().unwrap_or(&frontend_dir);
    let resource_path = format!(
        "{};{}",
        md_dir.to_string_lossy(),
        frontend_dir.to_string_lossy()
    );
    let cleaned_md = ctx.work.join("pdf_cleaned.md");
    let sanitize_args = vec![
        md.to_string_lossy().to_string(),
        cleaned_md.to_string_lossy().to_string(),
    ];
    let md_for_pandoc =
        match run_python_script(ctx, "sanitize_mineru_md.py", &sanitize_args, None) {
            Ok(_) if cleaned_md.is_file() => cleaned_md.clone(),
            Ok(_) => md.to_path_buf(),
            Err(err) => {
                emit_log(
                    &ctx.app,
                    "warn",
                    format!("Markdown 公式预处理跳过（{err}），直接使用原始 Markdown"),
                );
                md.to_path_buf()
            }
        };
    let md_text = fs::read_to_string(&md_for_pandoc).unwrap_or_default();
    if md_text.to_ascii_lowercase().contains("<table") {
        emit_log(
            &ctx.app,
            "info",
            "检测到 HTML 表格，使用 Markdown→HTML→DOCX 两段转换以保留表格与公式",
        );
        let mid_html = ctx.work.join("pdf_mid.html");
        let args = vec![
            md_for_pandoc.to_string_lossy().to_string(),
            "-f".to_string(),
            "markdown".to_string(),
            "-t".to_string(),
            "html5".to_string(),
            "--mathml".to_string(),
            "-s".to_string(),
            "--resource-path".to_string(),
            resource_path.clone(),
            "-o".to_string(),
            mid_html.to_string_lossy().to_string(),
        ];
        run_process(&ctx.app, pandoc, &args, None)?;
        let mid_text = fs::read_to_string(&mid_html).unwrap_or_default();
        let fixed_html = ctx.work.join("pdf_mid_fixed.html");
        fs::write(&fixed_html, rewrite_html_img_dims(&mid_text))
            .map_err(|e| format!("无法写入中间 HTML: {e}"))?;
        let args2 = vec![
            fixed_html.to_string_lossy().to_string(),
            "-f".to_string(),
            "html".to_string(),
            "-o".to_string(),
            omml_docx.to_string_lossy().to_string(),
            "--resource-path".to_string(),
            resource_path,
        ];
        run_process(&ctx.app, pandoc, &args2, None)?;
    } else {
        let args = vec![
            md_for_pandoc.to_string_lossy().to_string(),
            "-o".to_string(),
            omml_docx.to_string_lossy().to_string(),
            "--resource-path".to_string(),
            resource_path,
        ];
        run_process(&ctx.app, pandoc, &args, None)?;
    }
    convert_docx_source(ctx, &omml_docx, final_output, "pdf-md")
}

fn run_convert(app: &AppHandle, input: PathBuf, options: ConvertOptions) -> Result<ConvertResult, String> {
    if !input.is_file() {
        return Err(format!("输入文件不存在: {}", input.display()));
    }
    let ext = input
        .extension()
        .and_then(|e| e.to_str())
        .unwrap_or("")
        .to_lowercase();
    if !matches!(ext.as_str(), "docx" | "tex" | "zip" | "pdf") {
        return Err(format!(
            "不支持的文件类型: .{ext}（支持 .docx / .tex / .zip / .pdf）"
        ));
    }
    emit_progress(app, 3, "检查运行环境");

    let python = find_python().ok_or_else(|| {
        "未找到可用的 Python。请安装 Python 3.11，并执行 pip install lxml olefile Pillow pywin32 PyMuPDF".to_string()
    })?;
    if !python.core_ok() {
        emit_log(
            app,
            "warn",
            format!(
                "当前 Python {} 缺少核心依赖（lxml / olefile），请执行 pip install -r requirements.txt",
                python.display()
            ),
        );
        return Err(format!(
            "Python {} 缺少核心依赖 lxml / olefile，请安装后重试",
            python.display()
        ));
    }
    let scripts = resolve_scripts_dir(app).ok_or_else(|| {
        "未找到内置转换脚本资源。请确认应用资源完整，或设置环境变量 MATHTYPE_STUDIO_SCRIPTS".to_string()
    })?;
    let mathtype_rs = resolve_mathtype_rs(app).ok_or_else(|| {
        "未找到 mathtype-rs.exe。请确认应用资源完整，或设置环境变量 MATHTYPE_RS".to_string()
    })?;
    let pandoc = resolve_pandoc();
    let config = load_config(app);
    let pdf_command = config
        .get("pdfCommand")
        .and_then(|v| v.as_str())
        .unwrap_or("")
        .trim()
        .to_string();
    let word_ready = word_executable_exists() && python.pkg("win32com") && python.pkg("fitz");

    let stamp = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .unwrap_or_default()
        .as_millis();
    let work = app
        .path()
        .app_cache_dir()
        .unwrap_or_else(|_| env::temp_dir().join("MathTypeStudio"))
        .join("runs")
        .join(format!("run-{stamp}"));
    fs::create_dir_all(&work).map_err(|e| format!("无法创建工作目录: {e}"))?;

    let parent = input.parent().unwrap_or(Path::new("."));
    let stem = input
        .file_stem()
        .unwrap_or_default()
        .to_string_lossy()
        .to_string();
    let final_output = unique_output_path(parent, &stem);
    emit_log(
        app,
        "info",
        format!("输入: {}", input.display()),
    );
    emit_log(
        app,
        "info",
        format!("输出: {}", final_output.display()),
    );

    let ctx = Ctx {
        app: app.clone(),
        python: python.clone(),
        scripts,
        mathtype_rs,
        pandoc,
        options,
        work: work.clone(),
        pdf_command,
        word_ready,
    };

    let summary = match ext.as_str() {
        "docx" => convert_docx_source(&ctx, &input, &final_output, "docx")?,
        "tex" => convert_latex(&ctx, &input, &final_output)?,
        "zip" => {
            emit_progress(app, 8, "解压 LaTeX 工程");
            let extracted = work.join("latex_src");
            extract_zip(&ctx, &input, &extracted)?;
            let tex = find_main_tex(&extracted)
                .ok_or_else(|| "压缩包中未找到包含 \\documentclass 的 .tex 文件".to_string())?;
            convert_latex(&ctx, &tex, &final_output)?
        }
        "pdf" => convert_pdf(&ctx, &input, &final_output)?,
        _ => unreachable!(),
    };

    if !final_output.is_file() {
        return Err(format!(
            "转换流程结束但未生成输出文件: {}",
            final_output.display()
        ));
    }
    emit_progress(app, 100, "转换完成");
    emit_log(app, "success", format!("转换完成：{}", final_output.display()));
    Ok(ConvertResult {
        output_path: final_output.to_string_lossy().to_string(),
        work_dir: work.to_string_lossy().to_string(),
        route: ext,
        summary,
    })
}

#[tauri::command]
fn pick_input_file(app: AppHandle) -> Option<String> {
    let file = app
        .dialog()
        .file()
        .add_filter("支持的文件", &["docx", "tex", "zip", "pdf"])
        .add_filter("Word 文档 (.docx)", &["docx"])
        .add_filter("LaTeX (.tex / .zip)", &["tex", "zip"])
        .add_filter("PDF (.pdf)", &["pdf"])
        .blocking_pick_file();
    file.and_then(|path| path.into_path().ok())
        .map(|path| path.to_string_lossy().to_string())
}

#[tauri::command]
fn path_meta(path: String) -> Result<FileMeta, String> {
    let path_buf = PathBuf::from(&path);
    let metadata = fs::metadata(&path_buf).map_err(|e| format!("无法读取文件信息: {e}"))?;
    let name = path_buf
        .file_name()
        .map(|n| n.to_string_lossy().to_string())
        .unwrap_or_default();
    let ext = path_buf
        .extension()
        .map(|e| e.to_string_lossy().to_lowercase())
        .unwrap_or_default();
    Ok(FileMeta {
        path,
        name,
        ext,
        size: metadata.len(),
    })
}

#[tauri::command]
async fn get_runtime_info(app: AppHandle) -> Result<RuntimeInfo, String> {
    tauri::async_runtime::spawn_blocking(move || collect_runtime_info(&app))
        .await
        .map_err(|e| e.to_string())
}

#[tauri::command]
fn get_config(app: AppHandle) -> Value {
    load_config(&app)
}

#[tauri::command]
fn save_config(app: AppHandle, config: Value) -> Result<(), String> {
    let path = config_path(&app);
    if let Some(parent) = path.parent() {
        fs::create_dir_all(parent).map_err(|e| e.to_string())?;
    }
    let text = serde_json::to_string_pretty(&config).map_err(|e| e.to_string())?;
    fs::write(&path, text).map_err(|e| e.to_string())
}

#[tauri::command]
async fn convert_file(
    app: AppHandle,
    input: String,
    options: ConvertOptions,
) -> Result<ConvertResult, String> {
    let app_clone = app.clone();
    tauri::async_runtime::spawn_blocking(move || {
        run_convert(&app_clone, PathBuf::from(input), options)
    })
    .await
    .map_err(|e| format!("转换线程异常: {e}"))?
}

#[tauri::command]
fn open_file(path: String) -> Result<(), String> {
    let path_buf = PathBuf::from(path);
    if !path_buf.is_file() {
        return Err("文件不存在".to_string());
    }
    let mut cmd = Command::new("rundll32");
    cmd.args(["url.dll,FileProtocolHandler"])
        .arg(&path_buf);
    #[cfg(windows)]
    cmd.creation_flags(CREATE_NO_WINDOW);
    cmd.spawn().map_err(|e| format!("无法打开文件: {e}"))?;
    Ok(())
}

#[tauri::command]
fn reveal_in_explorer(path: String) -> Result<(), String> {
    let path_buf = PathBuf::from(&path);
    if !path_buf.exists() {
        return Err("路径不存在".to_string());
    }
    let mut cmd = Command::new("explorer");
    if path_buf.is_file() {
        cmd.arg(format!("/select,{}", path_buf.to_string_lossy()));
    } else {
        cmd.arg(&path_buf);
    }
    #[cfg(windows)]
    cmd.creation_flags(CREATE_NO_WINDOW);
    cmd.spawn().map_err(|e| format!("无法打开资源管理器: {e}"))?;
    Ok(())
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct UpdateStatus {
    configured: bool,
    repo: Option<String>,
    current_version: String,
    current_runtime_version: Option<String>,
    app_update_available: bool,
    latest_app_version: Option<String>,
    app_notes: Option<String>,
    app_date: Option<String>,
    runtime_update_available: bool,
    latest_runtime_version: Option<String>,
    runtime_changed_files: Vec<String>,
    runtime_error: Option<String>,
    app_error: Option<String>,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct RuntimeUpdateResult {
    version: String,
    updated_files: Vec<String>,
    runtime_dir: String,
}

#[tauri::command]
async fn check_updates(app: AppHandle) -> Result<UpdateStatus, String> {
    let config = load_config(&app);
    let current_version = app.package_info().version.to_string();
    let local_runtime = read_json(&runtime_dir(&app).join("manifest.json"));
    let current_runtime_version = local_runtime
        .as_ref()
        .and_then(|v| v.get("version"))
        .and_then(|v| v.as_str())
        .map(String::from);
    let repo_raw = config.get("updateRepo").and_then(|v| v.as_str()).unwrap_or("");
    let Some(repo) = normalize_repo(repo_raw) else {
        return Ok(UpdateStatus {
            configured: false,
            repo: None,
            current_version,
            current_runtime_version,
            app_update_available: false,
            latest_app_version: None,
            app_notes: None,
            app_date: None,
            runtime_update_available: false,
            latest_runtime_version: None,
            runtime_changed_files: Vec::new(),
            runtime_error: None,
            app_error: None,
        });
    };

    let raw_base = update_raw_base(&config);
    let branch = update_branch(&config);
    let client = build_update_client(&config, Duration::from_secs(20))?;

    let mut runtime_error = None;
    let mut runtime_update_available = false;
    let mut latest_runtime_version = None;
    let mut runtime_changed_files = Vec::new();
    let manifest_url = format!("{raw_base}/{repo}/{branch}/updates/runtime-manifest.json");
    match client.get(&manifest_url).send().await {
        Ok(resp) => {
            if !resp.status().is_success() {
                runtime_error = Some(format!("获取脚本更新清单失败: HTTP {}", resp.status()));
            } else {
                match resp.json::<Value>().await {
                    Ok(remote) => {
                        latest_runtime_version = remote
                            .get("version")
                            .and_then(|v| v.as_str())
                            .map(String::from);
                        let active_scripts = resolve_scripts_dir(&app);
                        let active_converter = resolve_mathtype_rs(&app);
                        if let Some(files) = remote.get("files").and_then(|v| v.as_array()) {
                            for file in files {
                                let path = file
                                    .get("path")
                                    .and_then(|v| v.as_str())
                                    .unwrap_or("")
                                    .to_string();
                                let sha = file
                                    .get("sha256")
                                    .and_then(|v| v.as_str())
                                    .unwrap_or("")
                                    .to_lowercase();
                                let local_path: Option<PathBuf> = if let Some(rel) =
                                    path.strip_prefix("scripts/")
                                {
                                    active_scripts.as_ref().map(|dir| dir.join(rel))
                                } else if let Some(rel) = path.strip_prefix("bin/") {
                                    active_converter.as_ref().filter(|p| {
                                        p.file_name()
                                            .and_then(|n| n.to_str())
                                            .map(|n| n.eq_ignore_ascii_case(rel))
                                            == Some(true)
                                    }).cloned()
                                } else {
                                    None
                                };
                                let same = local_path
                                    .and_then(|p| fs::read(p).ok())
                                    .map(|bytes| sha256_hex(&bytes) == sha)
                                    .unwrap_or(false);
                                if !same {
                                    runtime_changed_files.push(path);
                                }
                            }
                        }
                        runtime_update_available = !runtime_changed_files.is_empty();
                    }
                    Err(e) => runtime_error = Some(format!("解析脚本更新清单失败: {e}")),
                }
            }
        }
        Err(e) => runtime_error = Some(format!("连接更新服务器失败: {e}")),
    }

    let endpoint = format!("https://github.com/{repo}/releases/latest/download/latest.json");
    let mut app_error = None;
    let mut app_update_available = false;
    let mut latest_app_version = None;
    let mut app_notes = None;
    let mut app_date = None;
    match endpoint.parse::<reqwest::Url>() {
        Ok(url) => match apply_updater_proxy(
            app.updater_builder().timeout(Duration::from_secs(12)),
            &config,
        )
        .and_then(|builder| {
            builder
                .endpoints(vec![url])
                .map_err(|e| format!("配置更新地址失败: {e}"))
        }) {
            Ok(builder) => match builder.build() {
                Ok(updater) => match updater.check().await {
                    Ok(Some(update)) => {
                        app_update_available = true;
                        latest_app_version = Some(update.version.clone());
                        app_notes = update.body.clone();
                        app_date = update
                            .raw_json
                            .get("pub_date")
                            .and_then(|v| v.as_str())
                            .map(String::from);
                    }
                    Ok(None) => {
                        latest_app_version = Some(current_version.clone());
                    }
                    Err(e) => app_error = Some(format!("检查软件更新失败: {e}")),
                },
                Err(e) => app_error = Some(format!("初始化更新器失败: {e}")),
            },
            Err(e) => app_error = Some(format!("配置更新地址失败: {e}")),
        },
        Err(e) => app_error = Some(format!("更新地址无效: {e}")),
    }

    Ok(UpdateStatus {
        configured: true,
        repo: Some(repo),
        current_version,
        current_runtime_version,
        app_update_available,
        latest_app_version,
        app_notes,
        app_date,
        runtime_update_available,
        latest_runtime_version,
        runtime_changed_files,
        runtime_error,
        app_error,
    })
}

#[tauri::command]
async fn apply_runtime_update(app: AppHandle) -> Result<RuntimeUpdateResult, String> {
    let config = load_config(&app);
    let repo = normalize_repo(config.get("updateRepo").and_then(|v| v.as_str()).unwrap_or(""))
        .ok_or_else(|| "请先在“设置”中填写有效的 GitHub 仓库（owner/repo）".to_string())?;
    let raw_base = update_raw_base(&config);
    let branch = update_branch(&config);
    let client = build_update_client(&config, Duration::from_secs(120))?;
    let manifest_url = format!("{raw_base}/{repo}/{branch}/updates/runtime-manifest.json");
    let remote: Value = client
        .get(&manifest_url)
        .send()
        .await
        .map_err(|e| format!("连接更新服务器失败: {e}"))?
        .error_for_status()
        .map_err(|e| format!("获取脚本更新清单失败: {e}"))?
        .json()
        .await
        .map_err(|e| format!("解析脚本更新清单失败: {e}"))?;
    let version = remote
        .get("version")
        .and_then(|v| v.as_str())
        .unwrap_or("unknown")
        .to_string();
    let files = remote
        .get("files")
        .and_then(|v| v.as_array())
        .ok_or_else(|| "更新清单缺少 files".to_string())?;
    let rdir = runtime_dir(&app);
    let staging = rdir.join(".staging");
    let _ = fs::remove_dir_all(&staging);
    fs::create_dir_all(&staging).map_err(|e| format!("创建临时目录失败: {e}"))?;

    let total = files.len().max(1);
    let mut prepared: Vec<(PathBuf, PathBuf)> = Vec::new();
    let mut updated_files = Vec::new();
    for (index, file) in files.iter().enumerate() {
        let rel = file.get("path").and_then(|v| v.as_str()).unwrap_or("");
        if rel.is_empty()
            || !(rel.starts_with("scripts/") || rel.starts_with("bin/"))
            || rel.contains("..")
            || rel.starts_with('/')
            || rel.contains('\\')
        {
            return Err(format!("更新清单包含非法路径: {rel}"));
        }
        let expected = file
            .get("sha256")
            .and_then(|v| v.as_str())
            .unwrap_or("")
            .to_lowercase();
        if expected.len() != 64 {
            return Err(format!("更新清单缺少有效 sha256: {rel}"));
        }
        let url = format!("{raw_base}/{repo}/{branch}/runtime/{rel}");
        let bytes = client
            .get(&url)
            .send()
            .await
            .map_err(|e| format!("下载 {rel} 失败: {e}"))?
            .error_for_status()
            .map_err(|e| format!("下载 {rel} 失败: {e}"))?
            .bytes()
            .await
            .map_err(|e| format!("读取 {rel} 失败: {e}"))?;
        let actual = sha256_hex(&bytes);
        if actual != expected {
            return Err(format!("文件校验失败 {rel}: expected {expected}, got {actual}"));
        }
        let staged = staging.join(rel);
        if let Some(parent) = staged.parent() {
            fs::create_dir_all(parent).map_err(|e| e.to_string())?;
        }
        fs::write(&staged, &bytes).map_err(|e| format!("写入暂存文件失败 {rel}: {e}"))?;
        prepared.push((staged, rdir.join(rel)));
        updated_files.push(rel.to_string());
        let percent = 10 + (((index + 1) as u32 * 80) / total as u32);
        emit_update_progress(&app, percent, &format!("正在下载脚本 {}/{}", index + 1, total));
    }

    fs::create_dir_all(&rdir).map_err(|e| e.to_string())?;
    for (staged, target) in &prepared {
        if let Some(parent) = target.parent() {
            fs::create_dir_all(parent).map_err(|e| e.to_string())?;
        }
        if target.exists() {
            let _ = fs::remove_file(target);
        }
        fs::rename(staged, target)
            .map_err(|e| format!("替换文件失败 {}: {e}", target.display()))?;
    }
    let _ = fs::remove_dir_all(&staging);
    fs::write(
        rdir.join("manifest.json"),
        serde_json::to_string_pretty(&remote).unwrap_or_default(),
    )
    .map_err(|e| e.to_string())?;
    emit_update_progress(&app, 100, "脚本更新完成");
    Ok(RuntimeUpdateResult {
        version,
        updated_files,
        runtime_dir: rdir.to_string_lossy().to_string(),
    })
}

#[tauri::command]
async fn install_app_update(app: AppHandle) -> Result<(), String> {
    let config = load_config(&app);
    let repo = normalize_repo(config.get("updateRepo").and_then(|v| v.as_str()).unwrap_or(""))
        .ok_or_else(|| "请先在“设置”中填写有效的 GitHub 仓库（owner/repo）".to_string())?;
    let endpoint = format!("https://github.com/{repo}/releases/latest/download/latest.json");
    let url: reqwest::Url = endpoint
        .parse()
        .map_err(|e| format!("更新地址无效: {e}"))?;
    let updater = apply_updater_proxy(
        app.updater_builder().timeout(Duration::from_secs(30)),
        &config,
    )?
    .endpoints(vec![url])
    .map_err(|e| format!("配置更新地址失败: {e}"))?
    .build()
    .map_err(|e| format!("初始化更新器失败: {e}"))?;
    let update = updater
        .check()
        .await
        .map_err(|e| format!("检查更新失败: {e}"))?
        .ok_or_else(|| "当前已是最新版本".to_string())?;
    let app_progress = app.clone();
    let app_finish = app.clone();
    update
        .download_and_install(
            move |chunk_len, content_len| {
                if let Some(total) = content_len {
                    if total > 0 {
                        let percent =
                            ((chunk_len as f64 / total as f64) * 100.0).round() as u32;
                        emit_update_progress(&app_progress, percent.min(99), "正在下载更新包");
                    }
                }
            },
            move || {
                emit_update_progress(&app_finish, 100, "下载完成，正在安装更新");
            },
        )
        .await
        .map_err(|e| format!("下载或安装更新失败: {e}"))?;
    emit_update_progress(&app, 100, "安装完成，即将重启");
    app.restart();
}

fn main() {
    tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_updater::Builder::new().build())
        .setup(|app| {
            if let Ok(mode) = env::var("MATHTYPE_STUDIO_SELFTEST_UPDATE") {
                let handle = app.handle().clone();
                let output_file = env::var("MATHTYPE_STUDIO_SELFTEST_OUT").ok();
                std::thread::spawn(move || {
                    let payload = tauri::async_runtime::block_on(async {
                        let first = match check_updates(handle.clone()).await {
                            Ok(v) => serde_json::to_value(v).unwrap_or(Value::Null),
                            Err(e) => json!({ "error": e }),
                        };
                        if mode == "apply" {
                            let applied = match apply_runtime_update(handle.clone()).await {
                                Ok(v) => serde_json::to_value(v).unwrap_or(Value::Null),
                                Err(e) => json!({ "error": e }),
                            };
                            let second = match check_updates(handle.clone()).await {
                                Ok(v) => serde_json::to_value(v).unwrap_or(Value::Null),
                                Err(e) => json!({ "error": e }),
                            };
                            json!({
                                "ok": true,
                                "first": first,
                                "applied": applied,
                                "second": second,
                            })
                        } else {
                            json!({ "ok": true, "first": first })
                        }
                    });
                    if let Some(out) = output_file {
                        if let Some(parent) = Path::new(&out).parent() {
                            let _ = fs::create_dir_all(parent);
                        }
                        let _ = fs::write(
                            out,
                            serde_json::to_string_pretty(&payload).unwrap_or_default(),
                        );
                    }
                    handle.exit(0);
                });
            }
            if let Ok(input) = env::var("MATHTYPE_STUDIO_SELFTEST_INPUT") {
                let handle = app.handle().clone();
                let output_file = env::var("MATHTYPE_STUDIO_SELFTEST_OUT").ok();
                let options = ConvertOptions {
                    render_check: env::var("MATHTYPE_STUDIO_SELFTEST_RENDER")
                        .map(|v| v != "0")
                        .unwrap_or(true),
                    ..ConvertOptions::default()
                };
                std::thread::spawn(move || {
                    let payload = match run_convert(&handle, PathBuf::from(&input), options) {
                        Ok(result) => json!({ "ok": true, "result": result }),
                        Err(error) => json!({ "ok": false, "error": error }),
                    };
                    if let Some(out) = output_file {
                        if let Some(parent) = Path::new(&out).parent() {
                            let _ = fs::create_dir_all(parent);
                        }
                        let _ = fs::write(
                            out,
                            serde_json::to_string_pretty(&payload).unwrap_or_default(),
                        );
                    }
                    handle.exit(0);
                });
            }
            Ok(())
        })
        .invoke_handler(tauri::generate_handler![
            pick_input_file,
            path_meta,
            get_runtime_info,
            get_config,
            save_config,
            convert_file,
            open_file,
            reveal_in_explorer,
            check_updates,
            apply_runtime_update,
            install_app_update
        ])
        .run(tauri::generate_context!())
        .expect("error while running MathType Studio");
}
