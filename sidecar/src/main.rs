// One conversion per process. The caller gives us a private session directory,
// never the user's destination. stdout is reserved for diagnostics.
use std::{env, fs, path::Path, process::Command};

fn xml(path: &Path) -> String {
    path.to_string_lossy()
        .replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
}
fn main() -> Result<(), Box<dyn std::error::Error>> {
    let native = env::current_exe()?
        .parent()
        .ok_or("missing root")?
        .join("Resources/binaries");
    let cwd = env::current_dir()?;
    let args: Vec<_> = env::args().collect();
    let fmt = match args.get(2).map(String::as_str) {
        Some("pdf") => 513,
        Some("docx") => 65,
        Some("xlsx") => 257,
        Some("pptx") => 129,
        _ => return Err("unsupported type".into()),
    };
    let (from, to, id) = match args[1].as_str() {
        "upgrade" => (
            format!("legacy.{}", args[2].trim_end_matches('x')),
            format!("input.{}", args[2]),
            fmt,
        ),
        "pdf" if fmt==513 => ("input.pdf".into(),"preview.pdf".into(),513),
        "open" => (format!("input.{}", args[2]), "Editor.bin".into(), 8192),
        "save" => ("Editor.bin".into(), format!("output.{}", args[2]), fmt),
        "print" => ("Editor.bin".into(), "preview.pdf".into(), 513),
        _ => return Err("unsupported operation".into()),
    };
    let temp = cwd.join(format!("tmp-{}", std::process::id()));
    fs::create_dir(&temp)?;
    let dest = cwd.join(to);
    if dest.exists() {
        fs::remove_file(&dest)?;
    }
    let config = cwd.join("task.xml");
    fs::write(
        &config,
        format!(
            r#"<?xml version="1.0" encoding="utf-8"?>
<TaskQueueDataConvert xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:xsd="http://www.w3.org/2001/XMLSchema">
<m_sFileFrom>{}</m_sFileFrom><m_sFileTo>{}</m_sFileTo>
<m_nFormatTo>{}</m_nFormatTo><m_sTempDir>{}</m_sTempDir><m_sFontDir>{}</m_sFontDir>
{}<options><allowPrivateIP>false</allowPrivateIP><allowNetworkRequest>false</allowNetworkRequest></options>
</TaskQueueDataConvert>"#,
            xml(&cwd.join(from)),
            xml(&dest),
            id,
            xml(&temp),
            xml(&native.join("fonts")),
            if fmt==513 {"<m_nFormatFrom>513</m_nFormatFrom><m_bFromChanges>true</m_bFromChanges><m_bDontSaveAdditional>true</m_bDontSaveAdditional><m_bEmbeddedFonts>true</m_bEmbeddedFonts>"}else{""}
        ),
    )?;
    let status = Command::new(native.join("x2t"))
        .arg(config)
        .env("APPLICATION_NAME", "Sparrow Office")
        .status()?;
    fs::remove_dir_all(temp)?;
    if !status.success() || fs::metadata(dest)?.len() == 0 {
        return Err(format!("x2t: {}", status).into());
    }
    Ok(())
}
