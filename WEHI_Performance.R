library(shiny)
library(bslib)
library(DT)
library(dplyr)
library(tidyr)
library(shinyjs)
library(bsicons)
library(openxlsx)

ui <- function(request) {
  
  custom_theme <- bs_theme(
    version = 5, 
    primary = "#225EA8", 
    secondary = "#41B6C4",
    success = "#41B6C4", 
    warning = "#FFC107", 
    info = "#1D91C0",
    base_font = font_google("Roboto"),
    "navbar-bg" = "#225EA8" 
  )
  
  header_title <- div(
    class = "d-flex justify-content-between align-items-center w-100",
    span("Meetup Tracker System"), 
    div(
      class = "d-flex gap-2",
      tags$span(style = "font-size: 0.8rem; color: white;", "v6.40.0 (Stability Restored)")
    )
  )
  
  page_sidebar(
    title = header_title,
    theme = custom_theme,
    useShinyjs(), 
    
    tags$head(
      tags$style(HTML("
        .dataTable tr.odd { background-color: #f9f9f9; }
        .dataTable tr.even { background-color: #ffffff; }
        .dataTable td { vertical-align: middle !important; text-align: center !important; }
        .dt-center { text-align: center !important; }
        .dataTable thead th { color: #225EA8 !important; font-weight: bold !important; border-bottom: 2px solid #dee2e6 !important; }
        table.dataTable tbody td.selected { background-color: #0d6efd !important; color: white !important; border: 1px solid #0a58ca !important; }
        .unselectable { background-color: #f8f9fa !important; color: #6c757d !important; cursor: not-allowed !important; pointer-events: none !important; }
        .meetup-cell { display: flex; justify-content: space-between; align-items: center; padding: 0 4px; min-width: 50px; height: 100%; }
        .meetup-count { font-weight: bold; font-size: 1.1em; flex-grow: 1; text-align: center; }
        .plus-btn { visibility: hidden; opacity: 0; cursor: pointer; background-color: #e3f2fd; color: #1565c0; border-radius: 4px; padding: 1px 5px; font-size: 0.8rem; font-weight: bold; transition: opacity 0.2s; user-select: none; }
        .plus-btn:hover { background-color: #1565c0; color: white; }
        .meetup-cell:hover .plus-btn { visibility: visible; opacity: 1; }
        .compact-mb { margin-bottom: 8px !important; }
        .batch-bar { background-color: #f8f9fa; border: 1px solid #dee2e6; padding: 0 10px; border-radius: 8px; display: flex; align-items: center; height: 50px; gap: 12px; }
        .batch-bar .shiny-input-container { margin-bottom: 0 !important; padding-top: 0 !important; display: flex; align-items: center; }
        #batch_val_input { height: 34px !important; margin: 0 !important; font-size: 0.875rem; }
        .batch-bar .btn { height: 34px !important; display: flex; align-items: center; justify-content: center; }
        .top-btn { padding: 2px 12px !important; font-size: 0.9rem !important; height: 34px !important; }
        .example-box { background-color: #f1f3f5; border: 1px dashed #adb5bd; border-radius: 6px; padding: 8px; font-family: monospace; font-size: 0.8rem; margin-bottom: 10px; }
        .persist-notice { background-color: #e7f3ff; color: #004085; padding: 10px; border-radius: 6px; font-size: 0.8rem; margin-top: 10px; border-left: 4px solid #007bff; }
      ")),
      tags$script(HTML("
        var scrollPos = 0;
        $(document).on('shiny:inputchanged', function(event) {
          if (event.name === 'inc_click' || event.name === 'performance_table_cell_edit') {
            scrollPos = $('.dataTables_scrollBody').scrollTop();
          }
        });
        $(document).on('shiny:connected', function() {
          $('#performance_table').on('draw.dt', function() {
            $('.dataTables_scrollBody').scrollTop(scrollPos);
          });
        });
      "))
    ),
    
    sidebar = sidebar(
      width = 250, title = "Filters",
      selectInput("filter_project", "Project Filter", choices = "All"),
      selectInput("filter_week", "Week Filter", choices = "All"),
      textInput("search_global", "Search Name", placeholder = "Search..."),
      hr(),
      actionButton("reset_app_btn", "Reset App", icon = icon("rotate"), class = "btn-danger w-100 top-btn"),
      div(class = "persist-notice",
          strong("Auto-Save Active:"), br(),
          "All changes are stored locally. Your progress will be restored automatically upon relaunch.")
    ),
    
    div(class = "d-flex justify-content-between align-items-center compact-mb",
        div(class = "d-flex gap-2",
            actionButton("add_row_btn", "Add Row", icon = icon("plus"), class = "btn-primary top-btn"),
            actionButton("paste_import_btn", "Batch Import", icon = icon("paste"), class = "btn-outline-info top-btn"),
            actionButton("delete_row_btn", "Delete", icon = icon("trash-can"), class = "btn-outline-danger top-btn"),
            actionButton("edit_weeks_btn", "Weeks", icon = icon("calendar-days"), class = "btn-outline-secondary top-btn")
        ),
        downloadButton("download_excel", "Download Excel", class = "btn-warning top-btn") 
    ),
    
    div(class = "batch-bar compact-mb",
        div(class = "d-flex align-items-center gap-2",
            span(icon("layer-group"), style="color: #225EA8; font-size: 1.2rem;"),
            span("Batch Action:", style="font-weight: 600; color: #444;")
        ),
        div(class="btn-group",
            actionButton("batch_dec_btn", "-1", class = "btn-outline-danger btn-sm", style="width: 38px;"),
            actionButton("batch_inc_btn", "+1", class = "btn-outline-success btn-sm", style="width: 38px;")
        ),
        div(style = "width: 1px; height: 24px; background: #ddd; margin: 0 4px;"),
        textInput("batch_val_input", NULL, placeholder = "Set value or text", width = "200px"),
        actionButton("batch_set_btn", "Set Value", class = "btn-info btn-sm", style="color: white;"),
        span(class="text-muted", style="font-size: 0.75rem;", "(Select cells first)")
    ),
    
    card(
      full_screen = TRUE,
      card_header(class = "d-flex justify-content-between align-items-center",
                  span(icon("table"), style="font-weight:bold;", "Weekly Meetup Counter"),
                  span(class="text-muted", style="font-size: 0.8rem;", "Hover cell to (+1). Double-click cell to Edit Directly.")
      ),
      div(class = "p-1", 
          div(class = "legend-area mb-1", span("👍 = Week Best"), span("🏆 = Total Best", style="margin-left:15px;")),
          DTOutput("performance_table"))
    )
  )
}

server <- function(input, output, session) {
  
  data_file <- "meetup_data.rds"
  rv <- reactiveValues(data = NULL, weeks = NULL)
  
  save_state <- function() { saveRDS(list(data = rv$data, weeks = rv$weeks), data_file) }
  
  load_initial_data <- function() {
    if (file.exists(data_file)) {
      saved_state <- readRDS(data_file)
      rv$data <- saved_state$data
      rv$weeks <- saved_state$weeks
    } else {
      rv$weeks <- paste0("W", 1:4)
      roster <- data.frame(Project = c(rep("Project A", 4), rep("Project B", 4)),
                           Name = c(paste0("Member A-", 1:4), paste0("Member B-", 1:4)),
                           stringsAsFactors = FALSE)
      rv$data <- expand.grid(Name = roster$Name, Week = rv$weeks, stringsAsFactors = FALSE) %>%
        left_join(roster, by="Name") %>% mutate(Count = 0)
      save_state()
    }
  }
  
  observe({ if (is.null(rv$data)) load_initial_data() })
  
  observeEvent(input$reset_app_btn, {
    showModal(modalDialog(title = "Confirm Reset", "Wipe all records and revert to default?",
                          footer = tagList(modalButton("Cancel"), actionButton("confirm_reset", "Yes, Reset", class = "btn-danger"))))
  })
  
  observeEvent(input$confirm_reset, {
    if (file.exists(data_file)) file.remove(data_file)
    rv$data <- NULL; rv$weeks <- NULL; load_initial_data(); removeModal()
  })
  
  observeEvent(input$paste_import_btn, {
    showModal(modalDialog(
      title = "Batch Import",
      radioButtons("import_mode", "Mode:", inline = TRUE,
                   choices = c("Append" = "append", "Replace All" = "replace")),
      div(class = "example-box", 
          span(icon("circle-info"), style="color:#007bff;"), " Copy from Excel with headers:",
          tags$pre("Name    Project\nUser1   Alpha\nUser2   Beta")),
      textAreaInput("pasted_data", NULL, placeholder = "Paste Excel rows here...", rows = 10, width = "100%"),
      footer = tagList(modalButton("Cancel"), actionButton("process_paste", "Import & Save", class = "btn-primary")),
      size = "l", easyClose = TRUE
    ))
  })
  
  observeEvent(input$process_paste, {
    req(input$pasted_data)
    new_roster <- tryCatch({ read.table(text = input$pasted_data, header = TRUE, sep = "\t", stringsAsFactors = FALSE, check.names = FALSE) }, error = function(e) return(NULL))
    if (is.null(new_roster) || !all(c("Name", "Project") %in% names(new_roster))) return(showNotification("Header Error: Use 'Name' and 'Project'", type = "error"))
    new_roster <- new_roster[, c("Name", "Project")] %>% distinct()
    expanded_new <- expand.grid(Name = new_roster$Name, Week = rv$weeks, stringsAsFactors = FALSE) %>% left_join(new_roster, by = "Name") %>% mutate(Count = 0)
    if (input$import_mode == "replace") rv$data <- expanded_new else rv$data <- bind_rows(rv$data, expanded_new) %>% distinct(Name, Project, Week, .keep_all = TRUE)
    save_state(); removeModal(); showNotification("Successfully Imported!")
  })
  
  observe({
    req(rv$data)
    updateSelectInput(session, "filter_project", choices = c("All", unique(rv$data$Project)), selected = input$filter_project)
    updateSelectInput(session, "filter_week", choices = c("All", rv$weeks), selected = input$filter_week)
  })
  
  display_data_raw <- reactive({
    req(rv$data)
    df <- rv$data
    if (input$filter_project != "All") df <- df[df$Project == input$filter_project, ]
    if (input$search_global != "") df <- df[grepl(input$search_global, df$Name, ignore.case = TRUE), ]
    res <- df %>% pivot_wider(names_from=Week, values_from=Count)
    if (input$filter_week != "All") res <- res %>% select(Name, Project, all_of(input$filter_week))
    return(as.data.frame(res))
  })
  
  display_data_html <- reactive({
    df_raw <- display_data_raw()
    week_cols <- names(df_raw)[names(df_raw) %in% rv$weeks]
    
    safe_df <- df_raw
    for(w in week_cols) {
      safe_df[[w]] <- suppressWarnings(as.numeric(as.character(safe_df[[w]])))
    }
    
    p_totals <- safe_df %>% 
      rowwise() %>% 
      mutate(TotalNum = sum(c_across(any_of(week_cols)), na.rm = TRUE)) %>% 
      ungroup()
    
    g_max <- if(nrow(p_totals) > 0) max(p_totals$TotalNum, na.rm = TRUE) else 0
    
    df_html <- df_raw
    for(w in week_cols) {
      vals_numeric <- safe_df[[w]]
      m_val <- if(length(na.omit(vals_numeric)) > 0) max(vals_numeric, na.rm = TRUE) else 0
      
      df_html[[w]] <- mapply(function(cnt, cnt_num, name, proj) {
        is_max <- !is.na(cnt_num) && (cnt_num == m_val) && (cnt_num > 0)
        sprintf('<div class="meetup-cell"><span class="meetup-count">%s%s</span><span class="plus-btn" onclick="Shiny.setInputValue(\'inc_click\', {name: \'%s\', proj: \'%s\', week: \'%s\', rand: Math.random()}, {priority: \'event\'})">+1</span></div>',
                ifelse(is_max, "👍 ", ""), cnt, name, proj, w)
      }, df_raw[[w]], safe_df[[w]], df_raw$Name, df_raw$Project)
    }
    
    df_html$Total_Count <- p_totals %>% 
      mutate(Disp = ifelse(TotalNum == g_max & TotalNum > 0, paste0('🏆 ', TotalNum), as.character(TotalNum))) %>% 
      pull(Disp)
    
    total_row <- data.frame(Name = "TOTAL (All)", Project = "", stringsAsFactors = FALSE)
    for(w in week_cols) {
      total_row[[w]] <- sprintf('<div class="meetup-cell" style="justify-content:center;"><span class="meetup-count">%d</span></div>', sum(safe_df[[w]], na.rm=TRUE))
    }
    total_row$Total_Count <- sprintf('<div class="meetup-cell" style="justify-content:center;"><span class="meetup-count">%d</span></div>', sum(p_totals$TotalNum))
    
    return(bind_rows(df_html, total_row))
  })
  
  output$performance_table <- renderDT({
    df <- display_data_html()
    total_col_idx <- ncol(df) - 1
    
    datatable(df, selection = list(target = 'cell'), escape = FALSE, rownames = FALSE,
              editable = list(target = 'cell', disable = list(columns = c(total_col_idx))), 
              options = list(dom = 't', paging = FALSE, scrollY = "50vh", scrollCollapse = TRUE, scrollX = TRUE,
                             columnDefs = list(
                               list(className = 'dt-center', targets = "_all"),
                               list(className = 'unselectable', targets = total_col_idx)
                             ),
                             rowCallback = JS(sprintf("function(row, data, index) { 
                                if (index === %d) { $(row).addClass('unselectable'); }
                             }", nrow(df)-1)),
                             initComplete = JS("function(settings, json) {
                                var table = this.api();
                                table.on('click', 'tbody td', function() {
                                  var colIndex = table.cell(this).index().column;
                                  if (colIndex === 0) {
                                    table.cells('.selected').deselect();
                                    table.cell(this).select();
                                  }
                                });
                             }"))) %>% 
      formatStyle("Total_Count", fontWeight="bold", backgroundColor="#f8f9fa") %>%
      formatStyle(1, target="row", backgroundColor = styleEqual("TOTAL (All)", "#e9ecef"), fontWeight = styleEqual("TOTAL (All)", "bold"))
  }, server = FALSE)
  
  observeEvent(input$inc_click, {
    p <- input$inc_click; idx <- which(rv$data$Name == p$name & rv$data$Project == p$proj & rv$data$Week == p$week)
    if (length(idx) > 0) { rv$data$Count[idx] <- suppressWarnings(as.numeric(as.character(rv$data$Count[idx]))) + 1; save_state() }
  })
  
  observeEvent(input$performance_table_cell_edit, {
    info <- input$performance_table_cell_edit; df_raw <- display_data_raw()
    if (info$row > nrow(df_raw)) return()
    old_n <- df_raw$Name[info$row]; old_p <- df_raw$Project[info$row]; new_v <- trimws(info$value)
    if (info$col == 0) rv$data$Name[rv$data$Name == old_n & rv$data$Project == old_p] <- new_v
    else if (info$col == 1) rv$data$Project[rv$data$Name == old_n & rv$data$Project == old_p] <- new_v
    else {
      idx <- which(rv$data$Name == old_n & rv$data$Project == old_p & rv$data$Week == names(df_raw)[info$col + 1])
      rv$data$Count[idx] <- if(!is.na(suppressWarnings(as.numeric(gsub("<.*?>|👍|🏆", "", new_v))))) as.numeric(gsub("<.*?>|👍|🏆", "", new_v)) else new_v
    }
    save_state()
  })
  
  observeEvent(input$add_row_btn, {
    rv$data <- rbind(rv$data, data.frame(Name = paste0("New_User_", sample(100:999, 1)), Project = "New Project", Week = rv$weeks, Count = 0, stringsAsFactors = FALSE)); save_state()
  })
  
  observeEvent(input$delete_row_btn, {
    req(input$performance_table_cells_selected); df_raw <- display_data_raw(); sel <- input$performance_table_cells_selected
    sel <- sel[sel[,1] <= nrow(df_raw), , drop=FALSE]; targets <- paste(df_raw$Name[unique(sel[, 1])], df_raw$Project[unique(sel[, 1])])
    rv$data <- rv$data[!paste(rv$data$Name, rv$data$Project) %in% targets, ]; save_state()
  })
  
  observeEvent(input$batch_inc_btn, {
    sel <- input$performance_table_cells_selected; df_raw <- display_data_raw()
    for(i in 1:nrow(sel)) { col <- names(df_raw)[sel[i, 2]+1]
    if(col %in% rv$weeks) { idx <- which(rv$data$Name == df_raw$Name[sel[i, 1]] & rv$data$Project == df_raw$Project[sel[i, 1]] & rv$data$Week == col)
    rv$data$Count[idx] <- max(0, as.numeric(rv$data$Count[idx]) + 1) } }
    save_state()
  })
  
  observeEvent(input$batch_dec_btn, {
    sel <- input$performance_table_cells_selected; df_raw <- display_data_raw()
    for(i in 1:nrow(sel)) { col <- names(df_raw)[sel[i, 2]+1]
    if(col %in% rv$weeks) { idx <- which(rv$data$Name == df_raw$Name[sel[i, 1]] & rv$data$Project == df_raw$Project[sel[i, 1]] & rv$data$Week == col)
    rv$data$Count[idx] <- max(0, as.numeric(rv$data$Count[idx]) - 1) } }
    save_state()
  })
  
  observeEvent(input$batch_set_btn, {
    req(input$batch_val_input); v <- trimws(input$batch_val_input); sel <- input$performance_table_cells_selected; df_raw <- display_data_raw()
    if("Name" %in% names(df_raw)[unique(sel[, 2]) + 1] && length(unique(sel[, 1])) > 1) return(showNotification("Cannot batch edit Names.", type = "warning"))
    val_to_set <- if(!is.na(suppressWarnings(as.numeric(v)))) max(0, as.numeric(v)) else v
    for(i in 1:nrow(sel)) { r <- sel[i, 1]; c <- sel[i, 2]; col <- names(df_raw)[c+1]
    if(col == "Name") rv$data$Name[rv$data$Name == df_raw$Name[r]] <- as.character(val_to_set)
    else if(col == "Project") rv$data$Project[rv$data$Name == df_raw$Name[r]] <- as.character(val_to_set)
    else if(col %in% rv$weeks) rv$data$Count[rv$data$Name == df_raw$Name[r] & rv$data$Project == df_raw$Project[r] & rv$data$Week == col] <- val_to_set }
    save_state(); updateTextInput(session, "batch_val_input", value = "")
  })
  
  observeEvent(input$edit_weeks_btn, {
    showModal(modalDialog(title = "Manage Weeks", numericInput("num_weeks", "Total Weeks:", value = length(rv$weeks), min = 1),
                          footer = tagList(modalButton("Cancel"), actionButton("save_weeks", "Update", class = "btn-primary"))))
  })
  
  observeEvent(input$save_weeks, {
    old_data <- rv$data; rv$weeks <- paste0("W", 1:input$num_weeks); roster <- unique(old_data[, c("Name", "Project")])
    rv$data <- expand.grid(Name = roster$Name, Week = rv$weeks, stringsAsFactors = FALSE) %>%
      left_join(roster, by="Name") %>% left_join(old_data[, c("Name", "Week", "Count")], by=c("Name", "Week")) %>%
      mutate(Count = replace_na(Count, 0))
    save_state(); removeModal()
  })
  
  output$download_excel <- downloadHandler(
    filename = function() { paste0("Meetups_", Sys.Date(), ".xlsx") },
    content = function(file) {
      req(rv$data)
      wide <- rv$data %>% pivot_wider(names_from=Week, values_from=Count)
      for(w in rv$weeks) { wide[[w]] <- suppressWarnings(as.numeric(as.character(wide[[w]]))) }
      wide$Total <- rowSums(wide[, rv$weeks], na.rm = TRUE)
      total_row <- data.frame(Name = "TOTAL (All)", Project = "", stringsAsFactors = FALSE)
      for(w in rv$weeks) { total_row[[w]] <- sum(wide[[w]], na.rm = TRUE) }
      total_row$Total <- sum(wide$Total, na.rm = TRUE)
      final <- bind_rows(wide, total_row)
      
      wb <- createWorkbook()
      addWorksheet(wb, "Meetups")
      writeData(wb, "Meetups", final)
      
      s_header <- createStyle(fontColour="#225EA8", textDecoration="bold", border="Bottom") 
      s_week_best <- createStyle(fgFill="#FFF2CC", textDecoration="bold") 
      s_total_best <- createStyle(fgFill="#FFD966", textDecoration="bold") 
      s_total_row <- createStyle(fgFill="#E9ECEF", textDecoration="bold") 
      
      addStyle(wb, "Meetups", s_header, rows = 1, cols = 1:ncol(final), gridExpand = TRUE)
      addStyle(wb, "Meetups", s_total_row, rows = nrow(final) + 1, cols = 1:ncol(final), gridExpand = TRUE)
      
      if(nrow(wide) > 0) {
        col_idx <- 3
        for(w in rv$weeks) {
          vals <- suppressWarnings(as.numeric(as.character(wide[[w]])))
          if (any(!is.na(vals) & vals > 0)) {
            match_rows <- which(vals == max(vals, na.rm=T)) + 1
            addStyle(wb, "Meetups", s_week_best, rows = match_rows, cols = col_idx)
          }
          col_idx <- col_idx + 1
        }
        max_tot <- max(wide$Total, na.rm=T)
        if (max_tot > 0) addStyle(wb, "Meetups", s_total_best, rows = which(wide$Total == max_tot) + 1, cols = col_idx)
      }
      saveWorkbook(wb, file, overwrite=TRUE)
    }
  )
}

shinyApp(ui, server)