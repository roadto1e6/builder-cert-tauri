use aes::cipher::{BlockDecryptMut, KeyIvInit};
use calamine::{open_workbook, Reader, Xlsx};
use chrono::{TimeZone, Utc};
use parking_lot::Mutex;
use rust_xlsxwriter::Workbook;
use serde::{Deserialize, Serialize};
use std::collections::HashSet;
use std::sync::atomic::{AtomicUsize, Ordering};
use std::sync::Arc;
use std::thread;
use std::time::Duration;
use tauri::{Emitter, State};

type Aes128CbcDec = cbc::Decryptor<aes::Aes128>;

const API_KEY: &str = "jo8j9wGw%6HbxfFn";
const API_IV: &str = "0123456789ABCDEF";
const API_BASE: &str = "https://jzsc.mohurd.gov.cn/APi/webApi/dataservice/query/staff";
const MAX_RETRY: u32 = 3;
const MAX_CONSECUTIVE_ERRORS: u32 = 5;
const SAVE_EVERY: usize = 20;

// ============================================================
// Data Structures
// ============================================================

#[derive(Default)]
pub struct AppState {
    pub running: Mutex<bool>,
    pub paused: Mutex<bool>,
    pub ids: Mutex<Vec<String>>,
    pub done: Mutex<HashSet<String>>,
    pub results: Mutex<Vec<QueryResult>>,
    pub input_file: Mutex<String>,
    pub consecutive_errors: Mutex<u32>,
}

#[derive(Clone, Serialize, Deserialize, Default)]
pub struct QueryResult {
    pub query_id: String,
    pub name: String,
    pub gender: String,
    pub education: String,
    pub id_card: String,
    pub cert_type: String,
    pub profession: String,
    pub company: String,
    pub credit_code: String,
    pub seal_code: String,
    pub cert_no: String,
    pub status: String,
    pub start_date: String,
    pub end_date: String,
    pub changes: Vec<String>,
    pub person_id: String,
    pub company_id: String,
    pub found: bool,
    pub remark: String,
}

#[derive(Clone, Serialize)]
pub struct Progress {
    pub total: usize,
    pub done: usize,
    pub found: usize,
    pub not_found: usize,
    pub speed: f64,
}

#[derive(Clone, Serialize)]
pub struct LoadResult {
    pub success: bool,
    pub count: usize,
    pub message: String,
    pub file_name: String,
}

// ============================================================
// Utility Functions
// ============================================================

fn decrypt_response(encrypted: &str) -> Option<serde_json::Value> {
    let data = hex::decode(encrypted).ok()?;
    let key = API_KEY.as_bytes();
    let iv = API_IV.as_bytes();

    let mut buf = data.clone();
    let decryptor = Aes128CbcDec::new(key.into(), iv.into());
    let decrypted = decryptor
        .decrypt_padded_mut::<aes::cipher::block_padding::Pkcs7>(&mut buf)
        .ok()?;

    let text = String::from_utf8(decrypted.to_vec()).ok()?;
    serde_json::from_str(&text).ok()
}

fn ts_to_date(ts: Option<i64>) -> String {
    match ts {
        Some(t) if t > 0 => Utc
            .timestamp_millis_opt(t)
            .single()
            .map(|dt| dt.format("%Y-%m-%d").to_string())
            .unwrap_or_default(),
        _ => String::new(),
    }
}

fn is_valid_id(id: &str) -> bool {
    let id = id.trim();
    if id.len() == 18 {
        id[..17].chars().all(|c| c.is_ascii_digit())
            && id
                .chars()
                .nth(17)
                .map(|c| c.is_ascii_digit() || c == 'X' || c == 'x')
                .unwrap_or(false)
    } else if id.len() == 15 {
        id.chars().all(|c| c.is_ascii_digit())
    } else {
        false
    }
}

fn is_network_error(remark: &str) -> bool {
    remark == "网络错误"
        || remark == "连接超时"
        || remark.contains("(403)")
        || remark.contains("(429)")
}

fn get_auto_output_path(input_file: &str) -> String {
    let input_path = std::path::Path::new(input_file);
    let stem = input_path
        .file_stem()
        .and_then(|s| s.to_str())
        .unwrap_or("查询");
    let parent = input_path
        .parent()
        .unwrap_or(std::path::Path::new("."));
    parent
        .join(format!("{}_结果.xlsx", stem))
        .to_str()
        .unwrap_or("结果.xlsx")
        .to_string()
}

// ============================================================
// API Layer (with retry)
// ============================================================

fn api_get(
    client: &reqwest::blocking::Client,
    endpoint: &str,
    params: &[(&str, &str)],
) -> Result<serde_json::Value, String> {
    for attempt in 0..MAX_RETRY {
        let resp = client
            .get(format!("{}/{}", API_BASE, endpoint))
            .query(params)
            .header(
                "User-Agent",
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
            )
            .header("Referer", "https://jzsc.mohurd.gov.cn/data/person")
            .header("Accept", "application/json, text/plain, */*")
            .send();

        match resp {
            Ok(r) => {
                let status = r.status();
                if status.as_u16() == 403 {
                    return Err("访问被禁止(403)".to_string());
                }
                if status.as_u16() == 429 {
                    return Err("请求过频(429)".to_string());
                }
                if !status.is_success() {
                    return Err(format!("HTTP {}", status.as_u16()));
                }
                match r.text() {
                    Ok(text) => match decrypt_response(&text) {
                        Some(data) => return Ok(data),
                        None => return Err("解密失败".to_string()),
                    },
                    Err(_) => {
                        if attempt < MAX_RETRY - 1 {
                            thread::sleep(Duration::from_secs(2));
                            continue;
                        }
                        return Err("响应读取失败".to_string());
                    }
                }
            }
            Err(e) => {
                if attempt < MAX_RETRY - 1 {
                    thread::sleep(Duration::from_secs(2));
                    continue;
                }
                return if e.is_timeout() {
                    Err("连接超时".to_string())
                } else {
                    Err("网络错误".to_string())
                };
            }
        }
    }
    Err("网络错误".to_string())
}

// ============================================================
// Query Logic
// ============================================================

fn query_single(client: &reqwest::blocking::Client, id_card: &str) -> QueryResult {
    let mut result = QueryResult {
        query_id: id_card.to_string(),
        ..Default::default()
    };

    let data = match api_get(
        client,
        "list",
        &[
            ("complexname", id_card),
            ("pg", "0"),
            ("pgsz", "15"),
            ("total", "0"),
        ],
    ) {
        Ok(d) => d,
        Err(e) => {
            result.remark = e;
            return result;
        }
    };

    let persons = data
        .get("data")
        .and_then(|d| d.get("list"))
        .and_then(|l| l.as_array());

    let persons = match persons {
        Some(p) if !p.is_empty() => p,
        _ => {
            result.remark = "无数据".to_string();
            return result;
        }
    };

    let p = &persons[0];
    result.name = p
        .get("RY_NAME")
        .and_then(|v| v.as_str())
        .unwrap_or("")
        .to_string();
    result.id_card = p
        .get("RY_CARDNO")
        .and_then(|v| v.as_str())
        .unwrap_or("")
        .to_string();
    result.cert_type = p
        .get("REG_TYPE_NAME")
        .and_then(|v| v.as_str())
        .unwrap_or("")
        .to_string();
    result.seal_code = p
        .get("REG_SEAL_CODE")
        .and_then(|v| v.as_str())
        .unwrap_or("")
        .to_string();
    result.company = p
        .get("REG_QYMC")
        .and_then(|v| v.as_str())
        .unwrap_or("")
        .to_string();
    result.start_date = ts_to_date(p.get("REG_SDATE").and_then(|v| v.as_i64()));
    result.person_id = p
        .get("RY_ID")
        .and_then(|v| v.as_str())
        .unwrap_or("")
        .to_string();
    result.company_id = p
        .get("REG_QYID")
        .and_then(|v| v.as_str())
        .unwrap_or("")
        .to_string();
    result.found = true;

    // Fetch detailed info
    if !result.person_id.is_empty() {
        if let Ok(detail_data) = api_get(
            client,
            "staffDetailAndTrack",
            &[("staffId", &result.person_id)],
        ) {
            if let Some(staff_map) = detail_data.get("data").and_then(|d| d.get("staffMap")) {
                result.gender = staff_map
                    .get("RY_SEX_NAME")
                    .and_then(|v| v.as_str())
                    .unwrap_or("")
                    .to_string();
                result.education = staff_map
                    .get("RY_HIGH_EDU_NAME")
                    .and_then(|v| v.as_str())
                    .unwrap_or("")
                    .to_string();
            }

            if let Some(certs) = detail_data
                .get("data")
                .and_then(|d| d.get("regCertList"))
                .and_then(|l| l.as_array())
            {
                if let Some(cert) = certs.first() {
                    result.profession = cert
                        .get("REG_PROF_NAME")
                        .and_then(|v| v.as_str())
                        .unwrap_or("")
                        .to_string();
                    result.cert_no = cert
                        .get("CERT_REG_NO")
                        .or_else(|| cert.get("REG_CERTNO"))
                        .and_then(|v| v.as_str())
                        .unwrap_or("")
                        .to_string();
                    result.status = cert
                        .get("REG_STATUS_NAME")
                        .and_then(|v| v.as_str())
                        .unwrap_or("")
                        .to_string();
                    result.credit_code = cert
                        .get("QY_ORG_CODE")
                        .and_then(|v| v.as_str())
                        .unwrap_or("")
                        .to_string();
                    result.end_date =
                        ts_to_date(cert.get("REG_EDATE").and_then(|v| v.as_i64()));

                    if let Some(tracks) =
                        cert.get("regTrackList").and_then(|l| l.as_array())
                    {
                        result.changes = tracks
                            .iter()
                            .map(|t| {
                                format!(
                                    "{} | {} | {}",
                                    ts_to_date(
                                        t.get("TRACK_TIME").and_then(|v| v.as_i64())
                                    ),
                                    t.get("REG_MODE_NAME")
                                        .and_then(|v| v.as_str())
                                        .unwrap_or(""),
                                    t.get("COMP_NAME")
                                        .and_then(|v| v.as_str())
                                        .unwrap_or("")
                                )
                            })
                            .collect();
                    }
                }
            }
        }
    }

    result
}

// ============================================================
// Excel Export Helper
// ============================================================

fn write_results_to_file(results: &[QueryResult], path: &str) -> Result<String, String> {
    let mut workbook = Workbook::new();
    let sheet = workbook.add_worksheet();

    let headers = [
        "查询身份证号",
        "姓名",
        "性别",
        "学历",
        "身份证号",
        "证书类型",
        "注册专业",
        "当前注册单位",
        "统一社会信用代码",
        "执业印章号",
        "证书编号",
        "注册状态",
        "注册开始日期",
        "注册有效期至",
        "变更次数",
        "变更记录",
        "人员ID",
        "企业ID",
    ];

    for (col, header) in headers.iter().enumerate() {
        sheet.write_string(0, col as u16, *header).ok();
    }

    for (row, r) in results.iter().enumerate() {
        let row = (row + 1) as u32;
        sheet.write_string(row, 0, &r.query_id).ok();
        sheet.write_string(row, 1, &r.name).ok();
        sheet.write_string(row, 2, &r.gender).ok();
        sheet.write_string(row, 3, &r.education).ok();
        sheet.write_string(row, 4, &r.id_card).ok();
        sheet.write_string(row, 5, &r.cert_type).ok();
        sheet.write_string(row, 6, &r.profession).ok();
        sheet.write_string(row, 7, &r.company).ok();
        sheet.write_string(row, 8, &r.credit_code).ok();
        sheet.write_string(row, 9, &r.seal_code).ok();
        sheet.write_string(row, 10, &r.cert_no).ok();
        sheet.write_string(row, 11, &r.status).ok();
        sheet.write_string(row, 12, &r.start_date).ok();
        sheet.write_string(row, 13, &r.end_date).ok();
        sheet.write_number(row, 14, r.changes.len() as f64).ok();
        sheet.write_string(row, 15, &r.changes.join("\n")).ok();
        sheet.write_string(row, 16, &r.person_id).ok();
        sheet.write_string(row, 17, &r.company_id).ok();
    }

    workbook
        .save(path)
        .map_err(|e| format!("保存失败: {}", e))?;
    Ok(format!("保存成功，共 {} 条数据", results.len()))
}

// ============================================================
// Tauri Commands
// ============================================================

#[tauri::command]
async fn load_excel(path: String, state: State<'_, Arc<AppState>>) -> Result<LoadResult, String> {
    let mut workbook: Xlsx<_> =
        open_workbook(&path).map_err(|e| format!("无法打开文件: {}", e))?;

    let sheet_name = workbook.sheet_names().first().cloned().unwrap_or_default();
    let range = workbook
        .worksheet_range(&sheet_name)
        .map_err(|e| format!("无法读取工作表: {}", e))?;

    let mut id_col_index: Option<usize> = None;
    let mut ids: Vec<String> = Vec::new();
    let mut invalid_count = 0u32;
    let mut dup_count = 0u32;
    let mut seen: HashSet<String> = HashSet::new();

    for (row_idx, row) in range.rows().enumerate() {
        if row_idx == 0 {
            for (col_idx, cell) in row.iter().enumerate() {
                let val = cell.to_string();
                if val.contains("身份证") {
                    id_col_index = Some(col_idx);
                    break;
                }
            }
            if id_col_index.is_none() {
                return Err("未找到「身份证号」列".to_string());
            }
            continue;
        }

        if let Some(col_idx) = id_col_index {
            if let Some(cell) = row.get(col_idx) {
                let id = cell.to_string().trim().to_string();
                if id.is_empty() || id == "nan" || id == "null" || id == "None" {
                    continue;
                }
                if !is_valid_id(&id) {
                    invalid_count += 1;
                    continue;
                }
                if seen.contains(&id) {
                    dup_count += 1;
                    continue;
                }
                seen.insert(id.clone());
                ids.push(id);
            }
        }
    }

    if ids.is_empty() {
        return Err("没有有效的身份证号".to_string());
    }

    let count = ids.len();
    let file_name = std::path::Path::new(&path)
        .file_name()
        .and_then(|n| n.to_str())
        .unwrap_or("未知文件")
        .to_string();

    // Build status message
    let mut msg = format!("加载成功，共 {} 条有效数据", count);
    let mut warnings = Vec::new();
    if invalid_count > 0 {
        warnings.push(format!("格式错误 {} 条", invalid_count));
    }
    if dup_count > 0 {
        warnings.push(format!("重复 {} 条", dup_count));
    }
    if !warnings.is_empty() {
        msg.push_str(&format!("（已过滤：{}）", warnings.join(", ")));
    }

    *state.ids.lock() = ids;
    *state.done.lock() = HashSet::new();
    *state.results.lock() = Vec::new();
    *state.input_file.lock() = path;
    *state.running.lock() = false;
    *state.paused.lock() = false;
    *state.consecutive_errors.lock() = 0;

    Ok(LoadResult {
        success: true,
        count,
        message: msg,
        file_name,
    })
}

#[tauri::command]
async fn test_connection() -> Result<String, String> {
    tokio::task::spawn_blocking(|| {
        let client = reqwest::blocking::Client::builder()
            .timeout(Duration::from_secs(10))
            .build()
            .map_err(|e| e.to_string())?;

        match api_get(
            &client,
            "list",
            &[
                ("complexname", "测试"),
                ("pg", "0"),
                ("pgsz", "1"),
                ("total", "0"),
            ],
        ) {
            Ok(data) => {
                if data
                    .get("success")
                    .and_then(|v| v.as_bool())
                    .unwrap_or(false)
                {
                    Ok("连接成功".to_string())
                } else {
                    Err("响应异常".to_string())
                }
            }
            Err(e) => Err(e),
        }
    })
    .await
    .map_err(|e| e.to_string())?
}

#[tauri::command]
async fn start_query(
    app: tauri::AppHandle,
    concurrency: u32,
    state: State<'_, Arc<AppState>>,
) -> Result<(), String> {
    if *state.running.lock() {
        return Err("查询已在运行中".to_string());
    }

    let ids = state.ids.lock().clone();
    if ids.is_empty() {
        return Err("请先加载数据文件".to_string());
    }

    let concurrency = concurrency.max(1) as usize;

    *state.running.lock() = true;
    *state.paused.lock() = false;
    *state.consecutive_errors.lock() = 0;

    let state_clone = Arc::clone(&state);
    let app_clone = app.clone();

    // Coordinator thread: spawns workers, waits for them, emits final events
    thread::spawn(move || {
        let client = reqwest::blocking::Client::builder()
            .timeout(Duration::from_secs(10))
            .build()
            .unwrap();

        let start_time = std::time::Instant::now();
        let total = ids.len();
        let input_file = state_clone.input_file.lock().clone();
        let auto_output = get_auto_output_path(&input_file);

        let ids = Arc::new(ids);
        let index = Arc::new(AtomicUsize::new(0));
        let start_time = Arc::new(start_time);
        // Counters for coordinating pause notification across workers
        let workers_paused = Arc::new(AtomicUsize::new(0));
        let workers_done = Arc::new(AtomicUsize::new(0));

        let mut handles = Vec::with_capacity(concurrency);

        for _ in 0..concurrency {
            let client = client.clone();
            let ids = Arc::clone(&ids);
            let index = Arc::clone(&index);
            let state_w = Arc::clone(&state_clone);
            let app_w = app_clone.clone();
            let start_time = Arc::clone(&start_time);
            let auto_output = auto_output.clone();
            let workers_paused = Arc::clone(&workers_paused);
            let workers_done = Arc::clone(&workers_done);

            handles.push(thread::spawn(move || {
                loop {
                    // Check if stopped
                    if !*state_w.running.lock() {
                        break;
                    }

                    // Pause-wait: enter wait and count. Last worker to arrive notifies frontend.
                    if *state_w.paused.lock() {
                        let paused_count = workers_paused.fetch_add(1, Ordering::SeqCst) + 1;
                        let done_count = workers_done.load(Ordering::SeqCst);
                        if paused_count + done_count == concurrency {
                            // All workers are now paused or done — safe to notify
                            let _ = app_w.emit("query-paused", ());
                        }
                        while *state_w.paused.lock() {
                            thread::sleep(Duration::from_millis(100));
                            if !*state_w.running.lock() {
                                break;
                            }
                        }
                        workers_paused.fetch_sub(1, Ordering::SeqCst);
                        if !*state_w.running.lock() {
                            break;
                        }
                    }

                    // Get next ID atomically
                    let i = index.fetch_add(1, Ordering::SeqCst);
                    if i >= ids.len() {
                        break;
                    }
                    let id = &ids[i];

                    // Skip already done
                    if state_w.done.lock().contains(id) {
                        continue;
                    }

                    // Execute query
                    let result = query_single(&client, id);
                    let found = result.found;
                    let is_error = !found && is_network_error(&result.remark);

                    // Update state
                    state_w.done.lock().insert(id.clone());
                    if found {
                        state_w.results.lock().push(result.clone());
                    }

                    // Track consecutive errors
                    let is_blocked;
                    if is_error {
                        let mut errors = state_w.consecutive_errors.lock();
                        *errors += 1;
                        is_blocked = *errors >= MAX_CONSECUTIVE_ERRORS;
                        if is_blocked {
                            *state_w.paused.lock() = true;
                            *errors = 0;
                        }
                    } else {
                        *state_w.consecutive_errors.lock() = 0;
                        is_blocked = false;
                    }

                    // Emit progress
                    let done_count = state_w.done.lock().len();
                    let found_count = state_w.results.lock().len();
                    let elapsed = start_time.elapsed().as_secs_f64();
                    let speed = if elapsed > 0.0 {
                        done_count as f64 / elapsed * 60.0
                    } else {
                        0.0
                    };

                    let _ = app_w.emit(
                        "query-progress",
                        Progress {
                            total,
                            done: done_count,
                            found: found_count,
                            not_found: done_count - found_count,
                            speed,
                        },
                    );

                    // Log message
                    let id_masked = if id.len() >= 6 {
                        format!("{}***", &id[..6])
                    } else {
                        id.clone()
                    };
                    let info = if found {
                        if result.cert_type.is_empty() {
                            result.name.clone()
                        } else {
                            format!("{}({})", result.name, result.cert_type)
                        }
                    } else {
                        result.remark.clone()
                    };
                    let mark = if found { "+" } else { "-" };
                    let _ = app_w.emit(
                        "query-log",
                        format!("[{}/{}] {} {} {}", done_count, total, mark, id_masked, info),
                    );

                    // Handle auto-block
                    if is_blocked {
                        let _ = app_w.emit(
                            "query-blocked",
                            format!(
                                "连续{}次网络错误，已自动暂停。请检查网络后点击「继续」",
                                MAX_CONSECUTIVE_ERRORS
                            ),
                        );
                        continue; // loop back to top where pause-wait handles it
                    }

                    // If stopped during the query, break
                    if !*state_w.running.lock() {
                        break;
                    }

                    // Auto-save periodically
                    if done_count % SAVE_EVERY == 0 {
                        let results_snapshot = state_w.results.lock().clone();
                        if !results_snapshot.is_empty() {
                            let _ = write_results_to_file(&results_snapshot, &auto_output);
                        }
                    }
                }
                // Mark this worker as done
                workers_done.fetch_add(1, Ordering::SeqCst);
            }));
        }

        // Wait for all workers to finish
        for h in handles {
            let _ = h.join();
        }

        // Final save & notify
        let was_stopped = !*state_clone.running.lock();
        *state_clone.running.lock() = false;
        let results_snapshot = state_clone.results.lock().clone();
        let done_count = state_clone.done.lock().len();
        let found_count = results_snapshot.len();

        if !results_snapshot.is_empty() {
            let _ = write_results_to_file(&results_snapshot, &auto_output);
        }

        if was_stopped {
            let _ = app_clone.emit("query-stopped", ());
        } else {
            let _ = app_clone.emit(
                "query-complete",
                serde_json::json!({
                    "found": found_count,
                    "not_found": done_count.saturating_sub(found_count),
                    "output_file": if !results_snapshot.is_empty() { &auto_output } else { "" },
                }),
            );
        }
    });

    Ok(())
}

#[tauri::command]
async fn pause_query(state: State<'_, Arc<AppState>>) -> Result<(), String> {
    *state.paused.lock() = true;
    Ok(())
}

#[tauri::command]
async fn resume_query(state: State<'_, Arc<AppState>>) -> Result<(), String> {
    *state.consecutive_errors.lock() = 0;
    *state.paused.lock() = false;
    Ok(())
}

#[tauri::command]
async fn stop_query(state: State<'_, Arc<AppState>>) -> Result<(), String> {
    *state.running.lock() = false;
    *state.paused.lock() = false;
    Ok(())
}

#[tauri::command]
async fn save_results(path: String, state: State<'_, Arc<AppState>>) -> Result<String, String> {
    let results = state.results.lock().clone();
    let final_path = if path.to_lowercase().ends_with(".xlsx") {
        path
    } else {
        format!("{}.xlsx", path)
    };
    write_results_to_file(&results, &final_path)
}

#[tauri::command]
fn get_state(state: State<'_, Arc<AppState>>) -> Progress {
    let done = state.done.lock().len();
    let found = state.results.lock().len();
    let total = state.ids.lock().len();

    Progress {
        total,
        done,
        found,
        not_found: done.saturating_sub(found),
        speed: 0.0,
    }
}

#[tauri::command]
fn get_output_path(state: State<'_, Arc<AppState>>) -> Result<String, String> {
    let input_file = state.input_file.lock().clone();
    if input_file.is_empty() {
        return Err("未加载文件".to_string());
    }
    Ok(get_auto_output_path(&input_file))
}

// ============================================================
// App Entry
// ============================================================

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    let state = Arc::new(AppState::default());

    tauri::Builder::default()
        .plugin(tauri_plugin_opener::init())
        .plugin(tauri_plugin_dialog::init())
        .manage(state)
        .invoke_handler(tauri::generate_handler![
            load_excel,
            test_connection,
            start_query,
            pause_query,
            resume_query,
            stop_query,
            save_results,
            get_state,
            get_output_path,
        ])
        .run(tauri::generate_context!())
        .expect("error while running tauri application");
}
