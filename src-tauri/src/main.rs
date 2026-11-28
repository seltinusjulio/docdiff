#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

use base64::{engine::general_purpose::STANDARD as BASE64_STANDARD, Engine as _};
use std::fs;
use tauri_plugin_dialog::DialogExt;

#[tauri::command]
async fn save_binary_file(
    app: tauri::AppHandle,
    default_name: String,
    filter_name: String,
    extensions: Vec<String>,
    base64_data: String,
) -> Result<Option<String>, String> {
    let bytes = BASE64_STANDARD
        .decode(base64_data.as_bytes())
        .map_err(|e| format!("Gagal memproses data berkas: {e}"))?;

    tauri::async_runtime::spawn_blocking(move || {
        let mut dialog = app.dialog().file().set_file_name(&default_name);
        if !extensions.is_empty() {
            let ext_refs: Vec<&str> = extensions.iter().map(String::as_str).collect();
            dialog = dialog.add_filter(&filter_name, &ext_refs);
        }

        let Some(file_path) = dialog.blocking_save_file() else {
            return Ok(None);
        };

        let path = file_path
            .into_path()
            .map_err(|e| format!("Lokasi penyimpanan tidak valid: {e}"))?;

        fs::write(&path, bytes).map_err(|e| format!("Gagal menyimpan berkas: {e}"))?;

        Ok(Some(path.to_string_lossy().into_owned()))
    })
    .await
    .map_err(|e| format!("Gagal menjalankan proses penyimpanan: {e}"))?
}

fn main() {
    tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .invoke_handler(tauri::generate_handler![save_binary_file])
        .run(tauri::generate_context!())
        .expect("Gagal menjalankan aplikasi DocDiff");
}
