library(shiny)
library(readxl)
library(dplyr)
library(tibble)
library(gt)
library(scales)

# ==========================================
# 1. โหลดและเตรียมข้อมูลจาก Book3.xlsx
# ==========================================
find_excel_path <- function(file_path = "Book3.xlsx") {
  if (file.exists(file_path)) return(file_path)
  if (interactive()) {
    message("ไม่พบไฟล์ Book3.xlsx กรุณาเลือกไฟล์ Excel")
    return(file.choose())
  }
  stop(paste0("ไม่พบไฟล์: ", file_path, " ในโฟลเดอร์ปัจจุบัน (", getwd(), ")"))
}

load_data <- function(file_path = "Book3.xlsx") {
  resolved_path <- find_excel_path(file_path)
  df <- read_excel(resolved_path, sheet = 1)
  col_names <- names(df)
  
  get_col <- function(thai_name, idx) {
    if (thai_name %in% col_names) return(df[[thai_name]])
    if (idx <= length(col_names)) return(df[[idx]])
    rep(NA, nrow(df))
  }
  
  tibble(
    unit         = trimws(as.character(get_col("ชื่อหน่วยงาน", 1))),
    job_code     = as.character(get_col("รหัสงาน", 2)),
    job_type     = as.character(get_col("ลักษณะงาน", 3)),
    hwy_no       = as.character(get_col("หมายเลขทางหลวง", 4)),
    project      = as.character(get_col("ชื่อตอน/โครงการ", 5)),
    km_start     = as.character(get_col("กม. เริ่มต้น", 6)),
    km_end       = as.character(get_col("กม. สิ้นสุด", 7)),
    contract_no  = as.character(get_col("เลขที่", 8)),
    start_date   = as.character(get_col("เริ่มต้น", 9)),
    end_date     = as.character(get_col("สิ้นสุด", 10)),
    contract_amt = suppressWarnings(as.numeric(get_col("วงเงิน", 11))),
    budget_amt   = suppressWarnings(as.numeric(get_col("วงเงินกัน", 12))),
    contractor   = as.character(get_col("ผู้ดำเนินการ", 13)),
    progress     = suppressWarnings(as.numeric(get_col("ผลงาน(%)", 14))),
    paid_amt     = suppressWarnings(as.numeric(get_col("เบิกจ่ายเงินกัน", 18))),
    status_raw   = trimws(as.character(get_col("สถานะ", 21)))
  ) %>%
    mutate(
      status_raw     = ifelse(is.na(status_raw) | status_raw == "", NA_character_, status_raw),
      status_group   = ifelse(!is.na(status_raw) & status_raw == "แล้วเสร็จ", "แล้วเสร็จ", "งานคงเหลือ"),
      contract_amt   = ifelse(is.na(contract_amt), 0, contract_amt),
      budget_amt     = ifelse(is.na(budget_amt), 0, budget_amt),
      paid_amt       = ifelse(is.na(paid_amt), 0, paid_amt),
      progress       = ifelse(is.na(progress), 0, progress),
      is_done        = ifelse(status_group == "แล้วเสร็จ", 1L, 0L),
      is_rem         = ifelse(is_done == 0L, 1L, 0L),
      diff_amt       = budget_amt - paid_amt,
      done_diff_amt  = ifelse(is_done == 1L, diff_amt, 0),
      rem_active_amt = ifelse(is_done == 0L, diff_amt, 0)
    )
}

init_data <- tryCatch(load_data("Book3.xlsx"), error = function(e) NULL)
init_units <- if (!is.null(init_data)) sort(unique(na.omit(init_data$unit))) else character(0)
init_statuses <- if (!is.null(init_data)) {
  extra <- setdiff(sort(unique(na.omit(init_data$status_raw))), "แล้วเสร็จ")
  c("แล้วเสร็จ", "งานคงเหลือ", extra)
} else {
  c("แล้วเสร็จ", "งานคงเหลือ")
}

# ฟังก์ชันช่วยสร้างตารางรายละเอียดโครงการแบบ gt (จัดกึ่งกลางทั้งหมด + กัน error ตอน 0 แถว)
build_contract_gt <- function(df) {
  if (nrow(df) == 0) {
    return(
      tibble("ข้อความ" = "ไม่มีข้อมูลโครงการตามตัวกรองที่เลือก") %>%
        gt() %>%
        cols_align(align = "center", columns = everything())
    )
  }
  
  df_prep <- df %>%
    mutate(
      seq_no       = as.integer(row_number()),
      unit         = as.character(unit),
      job_code     = as.character(job_code),
      job_type     = as.character(job_type),
      hwy_disp     = ifelse(is.na(hwy_no) | hwy_no == "", "", sub("\\.0$", "", as.character(hwy_no))),
      project      = as.character(project),
      km_start_d   = ifelse(is.na(km_start), "", as.character(km_start)),
      km_end_d     = ifelse(is.na(km_end), "", as.character(km_end)),
      contract_amt = as.numeric(contract_amt),
      contract_no  = as.character(contract_no),
      start_d      = ifelse(is.na(start_date), "", as.character(start_date)),
      end_d        = ifelse(is.na(end_date), "", as.character(end_date)),
      contractor   = as.character(contractor),
      budget_amt   = as.numeric(budget_amt),
      paid_amt     = as.numeric(paid_amt)
    )
  
  total_row <- tibble(
    seq_no       = NA_integer_,
    unit         = "",
    job_code     = "",
    job_type     = "",
    hwy_disp     = "",
    project      = "",
    km_start_d   = "",
    km_end_d     = "",
    contract_amt = sum(df_prep$contract_amt, na.rm = TRUE),
    contract_no  = "",
    start_d      = "",
    end_d        = "",
    contractor   = "",
    budget_amt   = sum(df_prep$budget_amt, na.rm = TRUE),
    paid_amt     = sum(df_prep$paid_amt, na.rm = TRUE)
  )
  
  tbl <- bind_rows(
    df_prep %>% select(
      seq_no, unit, job_code, job_type, hwy_disp, project,
      km_start_d, km_end_d, contract_amt, contract_no,
      start_d, end_d, contractor, budget_amt, paid_amt
    ),
    total_row
  )
  
  last_row <- nrow(tbl)
  body_rows <- if (last_row > 1) seq_len(last_row - 1) else integer(0)
  
  g <- tbl %>%
    gt() %>%
    tab_spanner(label = "กม.ดำเนินการ", columns = c(km_start_d, km_end_d)) %>%
    tab_spanner(label = "สัญญา", columns = c(contract_amt, contract_no)) %>%
    tab_spanner(label = "สัญญา ", columns = c(start_d, end_d)) %>%
    tab_spanner(label = "เงินกัน", columns = c(budget_amt)) %>%
    tab_spanner(label = "เบิกจ่ายสะสม", columns = c(paid_amt)) %>%
    cols_label(
      seq_no       = "ที่",
      unit         = "ขท.",
      job_code     = "รหัสงาน",
      job_type     = "ลักษณะงาน",
      hwy_disp     = "ทล.",
      project      = "ชื่อตอน/โครงการ",
      km_start_d   = "เริ่มต้น",
      km_end_d     = "สิ้นสุด",
      contract_amt = "ค่างานตามสัญญา",
      contract_no  = "เลขที่",
      start_d      = "เริ่มต้น",
      end_d        = "สิ้นสุด",
      contractor   = "ผู้ดำเนินการ",
      budget_amt   = "ณ ปี 69",
      paid_amt     = "ณ วันที่ 22 ธ.ค.69"
    ) %>%
    fmt_number(columns = c(contract_amt, budget_amt, paid_amt), decimals = 2) %>%
    sub_missing(columns = everything(), missing_text = "") %>%
    cols_align(align = "center", columns = everything()) %>%
    tab_style(
      style = list(
        cell_fill(color = "#e6e0ce"),
        cell_text(weight = "bold", color = "#0f172a", align = "center"),
        cell_borders(sides = c("top", "bottom", "left", "right"), color = "#94a3b8", weight = px(1))
      ),
      locations = list(
        cells_column_labels(columns = c(seq_no, unit, job_code, job_type, hwy_disp, project, km_start_d, km_end_d, contract_amt, contract_no, start_d, end_d, contractor)),
        cells_column_spanners(spanners = c("กม.ดำเนินการ", "สัญญา", "สัญญา "))
      )
    ) %>%
    tab_style(
      style = list(
        cell_fill(color = "#7ce8ff"),
        cell_text(weight = "bold", color = "#0f172a", align = "center"),
        cell_borders(sides = c("top", "bottom", "left", "right"), color = "#0284c7", weight = px(1))
      ),
      locations = list(cells_column_labels(columns = budget_amt), cells_column_spanners(spanners = "เงินกัน"))
    ) %>%
    tab_style(
      style = list(
        cell_fill(color = "#fbd793"),
        cell_text(weight = "bold", color = "#0f172a", align = "center"),
        cell_borders(sides = c("top", "bottom", "left", "right"), color = "#d97706", weight = px(1))
      ),
      locations = list(cells_column_labels(columns = paid_amt), cells_column_spanners(spanners = "เบิกจ่ายสะสม"))
    )
  
  if (length(body_rows) > 0) {
    g <- g %>%
      tab_style(style = cell_text(color = "#1d4ed8", weight = "600", align = "center"), locations = cells_body(columns = c(contract_amt, contract_no), rows = body_rows)) %>%
      tab_style(style = cell_fill(color = "#f0fdff"), locations = cells_body(columns = budget_amt, rows = body_rows)) %>%
      tab_style(style = cell_fill(color = "#fffbeb"), locations = cells_body(columns = paid_amt, rows = body_rows))
  }
  
  g %>%
    tab_style(
      style = list(
        cell_fill(color = "#f3d5ff"),
        cell_text(weight = "bold", color = "#5b0080", align = "center"),
        cell_borders(sides = "top", color = "#475569", weight = px(2))
      ),
      locations = cells_body(columns = contract_amt, rows = last_row)
    ) %>%
    tab_style(
      style = list(
        cell_fill(color = "#7ce8ff"),
        cell_text(weight = "bold", color = "#0f172a", align = "center"),
        cell_borders(sides = "top", color = "#475569", weight = px(2))
      ),
      locations = cells_body(columns = budget_amt, rows = last_row)
    ) %>%
    tab_style(
      style = list(
        cell_fill(color = "#fbd793"),
        cell_text(weight = "bold", color = "#0f172a", align = "center"),
        cell_borders(sides = "top", color = "#475569", weight = px(2))
      ),
      locations = cells_body(columns = paid_amt, rows = last_row)
    ) %>%
    tab_style(
      style = cell_borders(sides = "top", color = "#475569", weight = px(2)),
      locations = cells_body(columns = -c(contract_amt, budget_amt, paid_amt), rows = last_row)
    ) %>%
    tab_options(
      table.border.top.color = "#475569",
      table.border.top.width = px(1.5),
      table.border.bottom.color = "#475569",
      table.border.bottom.width = px(1.5),
      table_body.hlines.color = "#cbd5e1",
      table_body.hlines.width = px(1),
      table_body.vlines.color = "#cbd5e1",
      table_body.vlines.width = px(1),
      column_labels.border.top.color = "#64748b",
      column_labels.border.bottom.color = "#64748b",
      data_row.padding = px(7)
    )
}

# ==========================================
# 2. UI (Full Width + Centered Tables)
# ==========================================
ui <- fluidPage(
  tags$head(
    tags$link(href = "https://fonts.googleapis.com/css2?family=Sarabun:wght@400;500;600;700&display=swap", rel = "stylesheet"),
    tags$style(HTML("
      :root {
        --bg-canvas: #eef2f7;
        --surface: #ffffff;
        --surface-soft: #f8fafc;
        --navy-dark: #001845;
        --navy-mid: #0b3c91;
        --border-subtle: #cbd5e1;
        --text-main: #0f172a;
        --text-muted: #64748b;
        --accent-red: #dc2626;
      }
      body {
        font-family: 'Sarabun', sans-serif;
        background: radial-gradient(circle at top, #f8fafc 0%, var(--bg-canvas) 100%);
        color: var(--text-main);
        margin: 0;
        padding: 0;
      }
      .container-fluid {
        padding-left: 0 !important;
        padding-right: 0 !important;
      }
      .main-container {
        background-color: var(--surface);
        width: 100%;
        max-width: none;
        min-height: 100vh;
        margin: 0;
        box-shadow: none;
        border-radius: 0;
        border: none;
        overflow-x: hidden;
      }
      .header-bar {
        background: linear-gradient(135deg, var(--navy-dark) 0%, var(--navy-mid) 100%);
        color: #ffffff;
        padding: 22px 30px;
        display: flex;
        justify-content: space-between;
        align-items: center;
        gap: 16px;
        flex-wrap: wrap;
        border-bottom: 4px solid #38bdf8;
      }
      .header-sub {
        font-size: 13px;
        letter-spacing: 0.4px;
        color: #bae6fd;
        margin-bottom: 4px;
        font-weight: 600;
      }
      .header-title {
        font-size: 30px;
        font-weight: 700;
        margin: 0;
        line-height: 1.15;
      }
      .header-date {
        background: rgba(255, 255, 255, 0.14);
        backdrop-filter: blur(6px);
        border: 1px solid rgba(255, 255, 255, 0.25);
        padding: 8px 16px;
        border-radius: 999px;
        font-size: 13px;
        font-weight: 500;
        color: #f8fafc;
        white-space: nowrap;
      }
      .kpi-wrapper {
        display: flex;
        align-items: stretch;
        justify-content: center;
        padding: 24px 28px 12px 28px;
        gap: 14px;
        flex-wrap: nowrap;
      }
      .kpi-step {
        flex: 1 1 0;
        min-width: 240px;
        filter: drop-shadow(0 8px 14px rgba(15, 23, 42, 0.12));
        transition: transform 0.18s ease, filter 0.18s ease;
      }
      .kpi-step:hover {
        transform: translateY(-3px);
        filter: drop-shadow(0 14px 20px rgba(15, 23, 42, 0.18));
      }
      .chevron-box {
        width: 100%;
        height: 100%;
        min-height: 112px;
        padding: 16px 24px;
        text-align: center;
        display: flex;
        flex-direction: column;
        justify-content: center;
        position: relative;
        box-sizing: border-box;
      }
      .box-blue {
        background: linear-gradient(135deg, #e0f2fe 0%, #7dd3fc 100%);
        border-top: 4px solid #0284c7;
        clip-path: polygon(0% 0%, 88% 0%, 100% 50%, 88% 100%, 0% 100%);
        padding-right: 44px;
      }
      .box-green {
        background: linear-gradient(135deg, #f0fdf4 0%, #86efac 100%);
        border-top: 4px solid #16a34a;
        clip-path: polygon(0% 0%, 88% 0%, 100% 50%, 88% 100%, 0% 100%);
        padding-right: 44px;
      }
      .box-pink {
        background: linear-gradient(135deg, #fae8ff 0%, #f0abfc 100%);
        border: 1.5px solid #d946ef;
        border-top: 4px solid #a21caf;
        border-radius: 14px;
      }
      .kpi-line1 {
        font-size: 18px;
        font-weight: 700;
        color: #0f172a;
        margin-bottom: 4px;
        font-variant-numeric: tabular-nums;
      }
      .kpi-line2 {
        font-size: 15.5px;
        color: #1e293b;
        font-weight: 500;
        font-variant-numeric: tabular-nums;
      }
      .num-red {
        color: var(--accent-red);
        font-weight: 700;
        font-size: 21px;
        font-variant-numeric: tabular-nums;
      }
      .arrow-icon {
        background: transparent !important;
        border: none !important;
        border-radius: 0 !important;
        color: #ea580c;
        font-size: 44px;
        font-weight: 700;
        line-height: 1;
        display: flex;
        align-items: center;
        justify-content: center;
        flex-shrink: 0;
        align-self: center;
        padding: 0 4px;
      }
      .content-area {
        padding: 12px 26px 24px 26px;
      }
      .filter-bar {
        display: flex;
        justify-content: space-between;
        align-items: center;
        margin-bottom: 18px;
        padding: 12px 16px;
        background-color: var(--surface-soft);
        border: 1px solid var(--border-subtle);
        border-radius: 12px;
        gap: 12px;
        flex-wrap: wrap;
      }
      .filter-controls {
        display: flex;
        align-items: center;
        gap: 10px;
        flex-wrap: wrap;
      }
      .filter-label {
        margin: 0;
        font-weight: 600;
        color: #334155;
        font-size: 14px;
      }
      .filter-bar .form-group {
        margin-bottom: 0 !important;
      }
      .filter-bar .selectize-input,
      .filter-bar .form-control {
        border-radius: 8px !important;
        border-color: #cbd5e1 !important;
        box-shadow: none !important;
        font-size: 14px !important;
      }
      .btn-modern {
        border-radius: 8px !important;
        font-weight: 600 !important;
        padding: 6px 14px !important;
        border: 1px solid #cbd5e1 !important;
        background-color: #ffffff !important;
        color: #0f172a !important;
        transition: all 0.15s ease;
      }
      .btn-modern:hover {
        background-color: #0b3c91 !important;
        color: #ffffff !important;
        border-color: #0b3c91 !important;
      }
      .nav-tabs {
        border-bottom: 2px solid var(--border-subtle);
        margin-bottom: 14px;
      }
      .nav-tabs > li > a {
        border: none !important;
        border-radius: 10px 10px 0 0 !important;
        color: var(--text-muted) !important;
        font-weight: 700 !important;
        padding: 10px 18px !important;
      }
      .nav-tabs > li.active > a,
      .nav-tabs > li.active > a:focus,
      .nav-tabs > li.active > a:hover {
        color: var(--navy-mid) !important;
        background-color: #eff6ff !important;
        border-bottom: 3px solid var(--navy-mid) !important;
      }
      .section-card {
        background-color: #ffffff;
        border: 1px solid var(--border-subtle);
        border-radius: 12px;
        padding: 16px 18px;
        margin-bottom: 18px;
        box-shadow: 0 4px 12px -8px rgba(15, 23, 42, 0.12);
      }
      .unit-section-title {
        font-size: 19px;
        font-weight: 700;
        color: var(--navy-dark);
        margin: 0 0 12px 0;
        display: flex;
        align-items: center;
        gap: 8px;
      }
      .unit-section-title::before {
        content: '';
        width: 5px;
        height: 22px;
        border-radius: 999px;
        background-color: var(--navy-mid);
        display: inline-block;
      }
      .table-scroll {
        overflow-x: auto;
        border-radius: 10px;
        border: 1px solid #94a3b8;
      }
      .table-scroll .gt_table_wrap {
        border: none !important;
        border-radius: 0 !important;
      }
      .gt_table th,
      .gt_table td {
        text-align: center !important;
        vertical-align: middle !important;
      }
      .empty-state-box {
        padding: 20px;
        text-align: center;
        color: #64748b;
        background: #f8fafc;
        border-radius: 8px;
        border: 1px dashed #cbd5e1;
        font-weight: 600;
      }
      .note-box {
        margin-top: 8px;
        font-size: 13.5px;
        color: #475569;
        padding: 12px 16px;
        background-color: #fffbeb;
        border: 1px solid #fde68a;
        border-left: 4px solid var(--accent-red);
        border-radius: 8px;
      }
      .footer-bar {
        display: flex;
        justify-content: space-between;
        align-items: center;
        padding: 14px 28px;
        border-top: 1px solid var(--border-subtle);
        background-color: var(--surface-soft);
        font-size: 13.5px;
        font-weight: 600;
        color: #475569;
      }
      .gt_table {
        width: 100% !important;
        font-family: 'Sarabun', sans-serif !important;
        font-size: 13px !important;
        font-variant-numeric: tabular-nums;
      }
      @media (max-width: 1024px) {
        .kpi-wrapper { flex-wrap: wrap; }
        .kpi-step { flex: 1 1 100%; min-width: 0; }
        .arrow-icon { transform: rotate(90deg); }
        .box-blue, .box-green { clip-path: none; border-radius: 14px; padding-right: 24px; }
        .header-title { font-size: 24px; }
      }
    "))
  ),
  
  div(class = "main-container",
      div(class = "header-bar",
          div(
            div(class = "header-sub", "กรมทางหลวง · สำนักงานทางหลวงที่ 17"),
            h1(class = "header-title", "เบิกจ่ายเงินกัน ปี 2569")
          ),
          div(class = "header-date", {
            now_th <- as.POSIXct(Sys.time(), tz = "Asia/Bangkok")
            year_be <- as.numeric(format(now_th, "%Y")) + 543
            paste0("ข้อมูล ณ วันที่ ", format(now_th, "%d/%m/"), year_be, " เวลา ", format(now_th, "%H.%M น."))
          })
      ),
      
      uiOutput("kpi_cards"),
      
      div(class = "content-area",
          div(class = "filter-bar",
              div(style = "font-size: 13.5px; color: #475569; font-weight: 600;",
                  textOutput("filter_summary_badge", inline = TRUE)),
              div(class = "filter-controls",
                  tags$label("เลือกแขวงทางหลวง (ขท.):", class = "filter-label"),
                  selectInput("filter_unit", label = NULL,
                              choices = c("ทั้งหมด", init_units),
                              selected = "ทั้งหมด", width = "170px"),
                  tags$label("สถานะงาน:", class = "filter-label"),
                  selectInput("filter_status", label = NULL,
                              choices = c("ทั้งหมด", init_statuses),
                              selected = "ทั้งหมด", width = "155px"),
                  actionButton("reset_btn", "ล้างตัวกรอง", class = "btn-modern"),
                  actionButton("reload_btn", "รีโหลด Excel", class = "btn-modern")
              )
          ),
          
          tabsetPanel(
            type = "tabs",
            tabPanel("สรุปภาพรวม (ตารางหลัก)",
                     div(class = "section-card",
                         div(class = "unit-section-title", textOutput("summary_title", inline = TRUE)),
                         uiOutput("summary_table_panel")
                     ),
                     uiOutput("unit_detail_panel"),
                     uiOutput("footnote_text")
            )
          )
      ),
      
      div(class = "footer-bar",
          div("กรมทางหลวง"),
          div("1"),
          div("สำนักงานทางหลวงที่ 17")
      )
  )
)

# ==========================================
# 3. Server
# ==========================================
server <- function(input, output, session) {
  
  reload_trigger <- reactiveVal(0L)
  observeEvent(input$reload_btn, {
    reload_trigger(reload_trigger() + 1L)
  })
  
  observeEvent(input$reset_btn, {
    updateSelectInput(session, "filter_unit", selected = "ทั้งหมด")
    updateSelectInput(session, "filter_status", selected = "ทั้งหมด")
  })
  
  raw_data <- reactive({
    reload_trigger()
    path <- find_excel_path("Book3.xlsx")
    info <- file.info(path)
    if (!is.na(info$mtime)) {
      attr(path, "mtime") <- info$mtime
    }
    tryCatch(
      load_data(path),
      error = function(e) {
        showNotification(paste("โหลดไฟล์ Excel ไม่สำเร็จ:", e$message), type = "error", duration = 8)
        tibble()
      }
    )
  })
  
  observe({
    df <- raw_data()
    req(nrow(df) > 0)
    unit_choices <- c("ทั้งหมด", sort(unique(na.omit(df$unit))))
    cur_unit <- if (!is.null(input$filter_unit) && input$filter_unit %in% unit_choices) input$filter_unit else "ทั้งหมด"
    updateSelectInput(session, "filter_unit", choices = unit_choices, selected = cur_unit)
    
    extra_status <- setdiff(sort(unique(na.omit(df$status_raw))), "แล้วเสร็จ")
    status_choices <- c("ทั้งหมด", "แล้วเสร็จ", "งานคงเหลือ", extra_status)
    cur_status <- if (!is.null(input$filter_status) && input$filter_status %in% status_choices) input$filter_status else "ทั้งหมด"
    updateSelectInput(session, "filter_status", choices = status_choices, selected = cur_status)
  })
  
  filtered_data <- reactive({
    df <- raw_data()
    req(nrow(df) > 0)
    if (!is.null(input$filter_unit) && input$filter_unit != "ทั้งหมด") {
      df <- dplyr::filter(df, unit == input$filter_unit)
    }
    if (!is.null(input$filter_status) && input$filter_status != "ทั้งหมด") {
      df <- dplyr::filter(df, status_group == input$filter_status | (!is.na(status_raw) & status_raw == input$filter_status))
    }
    df
  })
  
  status_suffix <- reactive({
    if (is.null(input$filter_status) || input$filter_status == "ทั้งหมด") ""
    else paste0(" (สถานะ: ", input$filter_status, ")")
  })
  
  output$filter_summary_badge <- renderText({
    u <- if (is.null(input$filter_unit) || input$filter_unit == "ทั้งหมด") "ทุกแขวง" else paste0("ขท.", input$filter_unit)
    s <- if (is.null(input$filter_status) || input$filter_status == "ทั้งหมด") "ทุกสถานะ" else input$filter_status
    n_rows <- tryCatch(nrow(filtered_data()), error = function(e) 0L)
    paste0("กำลังแสดง: ", u, " · ", s, " (", n_rows, " รายการ)")
  })
  
  output$summary_title <- renderText({
    base_title <- if (is.null(input$filter_unit) || input$filter_unit == "ทั้งหมด") {
      "ตารางภาพรวมทุกแขวง"
    } else {
      paste0("ตารางภาพรวม ขท.", input$filter_unit)
    }
    paste0(base_title, status_suffix())
  })
  
  output$kpi_cards <- renderUI({
    df <- tryCatch(filtered_data(), error = function(e) tibble())
    total_jobs <- nrow(df)
    total_amt  <- if (total_jobs > 0) sum(df$budget_amt, na.rm = TRUE) / 1e6 else 0
    done_jobs  <- if (total_jobs > 0) sum(df$is_done, na.rm = TRUE) else 0
    paid_amt   <- if (total_jobs > 0) sum(df$paid_amt, na.rm = TRUE) / 1e6 else 0
    rem_jobs   <- if (total_jobs > 0) sum(df$is_rem, na.rm = TRUE) else 0
    rem_amt    <- if (total_jobs > 0) sum(df$rem_active_amt, na.rm = TRUE) / 1e6 else 0
    
    div(class = "kpi-wrapper",
        div(class = "kpi-step",
            div(class = "chevron-box box-blue",
                div(class = "kpi-line1", "จำนวนทั้งสิ้น ", span(class = "num-red", total_jobs), " งาน"),
                div(class = "kpi-line2", "เป็นเงิน ", span(class = "num-red", sprintf("%.2f", total_amt)), " ล้านบาท")
            )
        ),
        div(class = "arrow-icon", HTML("&#10145;")),
        div(class = "kpi-step",
            div(class = "chevron-box box-green",
                div(class = "kpi-line1", "เบิกจ่ายแล้วเสร็จ ", span(class = "num-red", done_jobs), " งาน"),
                div(class = "kpi-line2", "เบิกจ่ายสะสม ", span(class = "num-red", sprintf("%.2f", paid_amt)), " ล้านบาท")
            )
        ),
        div(class = "arrow-icon", HTML("&#10145;")),
        div(class = "kpi-step",
            div(class = "chevron-box box-pink",
                div(class = "kpi-line1", "คงเหลือ ", span(class = "num-red", rem_jobs), " งาน"),
                div(class = "kpi-line2", "เป็นเงิน ", span(class = "num-red", sprintf("%.2f", rem_amt)), " ล้านบาท")
            )
        )
    )
  })
  
  output$summary_table_panel <- renderUI({
    df_sub <- tryCatch(filtered_data(), error = function(e) tibble())
    if (nrow(df_sub) == 0) {
      div(class = "empty-state-box", "ไม่มีข้อมูลสรุปตามตัวกรองที่เลือก")
    } else {
      div(class = "table-scroll", gt_output("summary_table"))
    }
  })
  
  output$summary_table <- render_gt({
    df_sub <- filtered_data()
    req(nrow(df_sub) > 0)
    
    df_sum <- df_sub %>%
      group_by(unit) %>%
      summarise(
        job_count  = n(),
        budget_mb  = sum(budget_amt, na.rm = TRUE) / 1e6,
        done_count = sum(is_done, na.rm = TRUE),
        rem_count  = sum(is_rem, na.rm = TRUE),
        paid_mb    = sum(paid_amt, na.rm = TRUE) / 1e6,
        rem_mb     = sum(rem_active_amt, na.rm = TRUE) / 1e6,
        .groups = "drop"
      ) %>%
      mutate(
        pct_paid = ifelse(budget_mb > 0, (paid_mb / budget_mb) * 100, 0),
        pct_rem  = ifelse(budget_mb > 0, (rem_mb / budget_mb) * 100, 0),
        remark   = ""
      ) %>%
      select(unit, job_count, budget_mb, done_count, rem_count, paid_mb, pct_paid, rem_mb, pct_rem, remark)
    
    total_budget <- sum(df_sum$budget_mb, na.rm = TRUE)
    total_paid   <- sum(df_sum$paid_mb, na.rm = TRUE)
    total_rem    <- sum(df_sum$rem_mb, na.rm = TRUE)
    
    total_row <- tibble(
      unit       = "รวม",
      job_count  = sum(df_sum$job_count, na.rm = TRUE),
      budget_mb  = total_budget,
      done_count = sum(df_sum$done_count, na.rm = TRUE),
      rem_count  = sum(df_sum$rem_count, na.rm = TRUE),
      paid_mb    = total_paid,
      pct_paid   = ifelse(total_budget > 0, (total_paid / total_budget) * 100, 0),
      rem_mb     = total_rem,
      pct_rem    = ifelse(total_budget > 0, (total_rem / total_budget) * 100, 0),
      remark     = ""
    )
    
    bind_rows(df_sum, total_row) %>%
      gt() %>%
      tab_spanner(label = "เงินกัน ณ 30 ก.ย. 69", columns = c(budget_mb)) %>%
      tab_spanner(label = "เบิกจ่ายสะสม", columns = c(paid_mb, pct_paid)) %>%
      tab_spanner(label = "คงเหลือ (ล้านบาท)", columns = c(rem_mb, pct_rem)) %>%
      cols_label(
        unit = "ขท.", job_count = "จำนวน", budget_mb = "ล้านบาท",
        done_count = "แล้วเสร็จ", rem_count = "งานคงเหลือ",
        paid_mb = "ล้านบาท", pct_paid = "% ของเงินกัน",
        rem_mb = "ล้านบาท", pct_rem = "% ของเงินกัน", remark = "หมายเหตุ"
      ) %>%
      fmt_number(columns = c(budget_mb, paid_mb, rem_mb), decimals = 2) %>%
      fmt_number(columns = c(pct_paid, pct_rem), decimals = 2, pattern = "{x}%") %>%
      fmt_number(columns = c(job_count, done_count, rem_count), decimals = 0) %>%
      cols_align(align = "center", columns = everything()) %>%
      tab_style(
        style = list(
          cell_fill(color = "#89d2ff"),
          cell_text(weight = "bold", color = "#0f172a", align = "center"),
          cell_borders(sides = c("top", "bottom", "left", "right"), color = "#0284c7", weight = px(1))
        ),
        locations = list(
          cells_column_labels(columns = c(unit, job_count, budget_mb, rem_mb, pct_rem, remark)),
          cells_column_spanners(spanners = c("เงินกัน ณ 30 ก.ย. 69", "คงเหลือ (ล้านบาท)"))
        )
      ) %>%
      tab_style(
        style = list(
          cell_fill(color = "#b7e4a8"),
          cell_text(weight = "bold", color = "#0f172a", align = "center"),
          cell_borders(sides = c("top", "bottom", "left", "right"), color = "#16a34a", weight = px(1))
        ),
        locations = cells_column_labels(columns = c(done_count, rem_count))
      ) %>%
      tab_style(
        style = list(
          cell_fill(color = "#f9c6b0"),
          cell_text(weight = "bold", color = "#0f172a", align = "center"),
          cell_borders(sides = c("top", "bottom", "left", "right"), color = "#ea580c", weight = px(1))
        ),
        locations = list(cells_column_labels(columns = c(paid_mb, pct_paid)), cells_column_spanners(spanners = "เบิกจ่ายสะสม"))
      ) %>%
      tab_style(
        style = list(cell_fill(color = "#fff7f3"), cell_text(align = "center")),
        locations = cells_body(columns = c(paid_mb, pct_paid), rows = unit != "รวม")
      ) %>%
      tab_style(
        style = list(
          cell_fill(color = "#89d2ff"),
          cell_text(weight = "bold", align = "center"),
          cell_borders(sides = "top", color = "#475569", weight = px(2))
        ),
        locations = cells_body(columns = c(unit, job_count, budget_mb, rem_mb, pct_rem, remark), rows = unit == "รวม")
      ) %>%
      tab_style(
        style = list(
          cell_fill(color = "#b7e4a8"),
          cell_text(weight = "bold", align = "center"),
          cell_borders(sides = "top", color = "#475569", weight = px(2))
        ),
        locations = cells_body(columns = c(done_count, rem_count), rows = unit == "รวม")
      ) %>%
      tab_style(
        style = list(
          cell_fill(color = "#f9c6b0"),
          cell_text(weight = "bold", align = "center"),
          cell_borders(sides = "top", color = "#475569", weight = px(2))
        ),
        locations = cells_body(columns = c(paid_mb, pct_paid), rows = unit == "รวม")
      ) %>%
      tab_options(
        table.border.top.color = "#475569",
        table.border.top.width = px(1.5),
        table.border.bottom.color = "#475569",
        table.border.bottom.width = px(1.5),
        table_body.hlines.color = "#cbd5e1",
        table_body.hlines.width = px(1),
        table_body.vlines.color = "#cbd5e1",
        table_body.vlines.width = px(1),
        column_labels.border.top.color = "#64748b",
        column_labels.border.bottom.color = "#64748b",
        data_row.padding = px(7)
      )
  })
  
  output$unit_detail_panel <- renderUI({
    req(!is.null(input$filter_unit))
    base_title <- if (input$filter_unit == "ทั้งหมด") {
      "รายละเอียดโครงการทุกแขวง"
    } else {
      paste0("รายละเอียดโครงการ ขท.", input$filter_unit)
    }
    df_sub <- tryCatch(filtered_data(), error = function(e) tibble())
    
    div(class = "section-card",
        div(class = "unit-section-title", paste0(base_title, status_suffix())),
        if (nrow(df_sub) == 0) {
          div(class = "empty-state-box", "ไม่มีข้อมูลโครงการตามตัวกรองที่เลือก")
        } else {
          div(class = "table-scroll", gt_output("unit_contract_table"))
        }
    )
  })
  
  output$unit_contract_table <- render_gt({
    req(!is.null(input$filter_unit))
    build_contract_gt(filtered_data())
  })
  
  output$footnote_text <- renderUI({
    div(class = "note-box",
        tags$span("หมายเหตุ : ", style = "color: #dc2626; font-weight: bold;"),
        "ข้อมูลประมวลผลอัตโนมัติจากไฟล์ Excel (ยอดคงเหลือหักส่วนต่างของงานที่แล้วเสร็จออกแล้ว; กดปุ่ม รีโหลด Excel เมื่อแก้ไขไฟล์)"
    )
  })
}

shinyApp(ui = ui, server = server)