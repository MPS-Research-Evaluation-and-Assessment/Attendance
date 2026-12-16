###########################
# 1. LOAD PACKAGES
###########################
library(tidyverse)
library(janitor)
library(openxlsx)
library(DBI)
library(odbc)
library(glue)

###########################
# 2. REPORT PARAMETERS
###########################
params <- list(
  term_label  = "Q1",
  school_year = 2027,
  start_date  = "2026-09-08",
  end_date    = "2026-11-12",
  rdata_path  = "R:/Campus/CampusKids SY2027/CampusKids 2026-11-13.Rdata",
  output_dir  = "C:/Users/miher005/Desktop",
  min_n       = 1,    # Increase to 10 or 20 if external small-N suppression is needed
  min_days    = 1     # Minimum enrolled days required to be included in summary
)

subgroups <- c(
  "Grade"                  = "grade",
  "State Race/Ethnicity"   = "ethnic_state",
  "Special Ed Status"      = "special_ed_status",
  "EL Status"              = "el_status",
  "FRL Status"             = "frl_status",
  "HHM Status"             = "hhm_status"
)

output_path <- file.path(
  params$output_dir,
  glue("{params$term_label}_Attendance_Summary_{Sys.Date()}.xlsx")
)

###########################
# 3. LOAD & PREP ENROLLMENT SNAPSHOT
###########################
load(params$rdata_path) # Loads campus.current

campus_slim <- campus.current %>%
  clean_names() %>%
  select(
    student_id,
    person_id,
    marss,
    first_name,
    last_name,
    birth_date,
    school            = schna,
    schco,
    schno,
    grade,
    homeroom,
    enrollment_status = active,
    ethnic_federal    = federal_ethnic_label,
    ethnic_state      = state_ethnic_label,
    gender,
    el_status         = ell_stat_label,
    frl_status        = frl_label,
    special_ed_status = spec_ed_stat_label,
    advanced_learner  = advancedlearner_flag,
    hhm_status        = hhm_label,
    home_language     = home_lang_cat_label,
    soc               = soc_label
  ) %>%
  mutate(
    person_id = as.integer(person_id),
    grade     = str_trim(as.character(grade))
  ) %>%
  filter(!grade %in% c("30", "44")) %>%
  mutate(
    grade = case_match(
      grade,
      "55" ~ "High Five",
      "0"  ~ "Kindergarten",
      "00" ~ "Kindergarten",
      .default = paste("Grade", grade)
    )
  )

# Guardrail: Warn if active enrollment file contains duplicate person_ids
dup_count <- campus_slim %>%
  filter(enrollment_status == "E") %>%
  count(person_id) %>%
  filter(n > 1) %>%
  nrow()

if (dup_count > 0) {
  warning(glue("{dup_count} duplicate active person_ids found in campus_slim. Check primary vs. secondary enrollments."))
}

###########################
# 4. PULL INFINITE CAMPUS ATTENDANCE
###########################
con <- dbConnect(
  odbc::odbc(),
  dsn = "campus",
  uid = Sys.getenv("ic_username"),
  pwd = Sys.getenv("ic_password")
)

att_raw <- dbGetQuery(con, glue_sql("
  SELECT 
    s.personID                               AS person_id,
    s.calendarID                             AS calendar_id,
    SUM(CAST(x.presentDay AS FLOAT))         AS present_days,
    SUM(CAST(x.absentDay AS FLOAT))          AS absent_days,
    SUM(CAST(x.unexcusedAbsentDay AS FLOAT)) AS unexcused_absent_days
  FROM student s
  INNER JOIN v_AttDayDetail_Federal x
    ON x.personID   = s.personID 
    AND x.calendarID = s.calendarID
  WHERE s.endYear = {params$school_year}
    AND x.date BETWEEN {params$start_date} AND {params$end_date}
  GROUP BY s.personID, s.calendarID
  ORDER BY s.personID
", .con = con))

dbDisconnect(con)

###########################
# 5. CALCULATE STUDENT-LEVEL ADA & TIERS
###########################
student_ada <- att_raw %>%
  mutate(
    person_id           = as.integer(person_id),
    enrolled_days       = present_days + absent_days,
    excused_absent_days = absent_days - unexcused_absent_days
  ) %>%
  group_by(person_id) %>%
  summarise(
    enrolled_days         = sum(enrolled_days, na.rm = TRUE),
    total_days_present    = sum(present_days, na.rm = TRUE),
    total_absent_days     = sum(absent_days, na.rm = TRUE),
    unexcused_absent_days = sum(unexcused_absent_days, na.rm = TRUE),
    excused_absent_days   = sum(excused_absent_days, na.rm = TRUE),
    .groups               = "drop"
  ) %>%
  mutate(
    attd_rate = round(total_days_present / enrolled_days, 3),
    attd_tier = case_when(
      attd_rate >= 0.950 ~ "A - 95.0% to 100%",
      attd_rate >= 0.905 ~ "B - 90.5% to 94.9%",
      attd_rate >= 0.850 ~ "C - 85.0% to 90.4%",
      TRUE               ~ "D - Below 85.0%"
    ),
    attend_95_plus  = as.integer(attd_rate >= 0.950),
    consistent_attd = as.integer(attd_rate >= 0.905), # MDE >90% threshold
    chronic_abs     = as.integer(attd_rate <  0.905)
  )

###########################
# 6. MERGE ENROLLMENT & ATTENDANCE
###########################
attendance_merged <- campus_slim %>%
  left_join(student_ada, by = "person_id")

###########################
# 7. UNIFIED SUMMARY FUNCTION
###########################
summarize_attendance <- function(data, group_vars = NULL, subgroup_col = NULL, subgroup_label = NULL) {
  df <- data %>%
    filter(
      enrollment_status == "E",
      !is.na(attd_rate),
      enrolled_days >= params$min_days
    )
  
  if ("school" %in% group_vars) {
    df <- df %>% filter(!is.na(school), school != "")
  }
  
  if (!is.null(subgroup_col)) {
    sub_sym <- sym(subgroup_col)
    label   <- coalesce(subgroup_label, str_to_title(str_replace_all(subgroup_col, "_", " ")))
    
    df <- df %>%
      filter(!is.na(!!sub_sym), !!sub_sym != "") %>%
      mutate(
        subgroup_category = label,
        student_group     = str_to_title(as.character(!!sub_sym))
      )
  } else {
    df <- df %>%
      mutate(
        subgroup_category = "Overall",
        student_group     = "Overall"
      )
  }
  
  df %>%
    group_by(across(all_of(c(group_vars, "subgroup_category", "student_group")))) %>%
    summarise(
      student_count       = n(),
      overall_attd_rate   = sum(total_days_present) / sum(enrolled_days),
      pct_chronic_abs     = mean(chronic_abs),
      pct_consistent_attd = mean(consistent_attd),
      .groups             = "drop"
    ) %>%
    filter(student_count >= params$min_n)
}

###########################
# 8. GENERATE & SORT DISTRICT & SCHOOL TABLES
###########################
category_order <- c("Overall", names(subgroups))

grade_order <- c(
  "High Five",
  "Kindergarten",
  paste("Grade", 1:12)
)

sort_summary_table <- function(df, group_cols = NULL) {
  df %>%
    mutate(
      cat_rank   = coalesce(match(subgroup_category, category_order), 999L),
      grade_rank = if_else(
        subgroup_category == "Grade",
        coalesce(match(student_group, grade_order), 999L),
        999L
      )
    ) %>%
    arrange(
      across(all_of(group_cols)),
      cat_rank,
      subgroup_category,
      grade_rank,
      student_group
    ) %>%
    select(-cat_rank, -grade_rank)
}

# District Summary
district_final <- bind_rows(
  summarize_attendance(attendance_merged),
  imap_dfr(subgroups, ~summarize_attendance(attendance_merged, subgroup_col = .x, subgroup_label = .y))
) %>%
  mutate(district = "All MPS") %>%
  relocate(district) %>%
  sort_summary_table()

# School Summary
school_final <- bind_rows(
  summarize_attendance(attendance_merged, group_vars = c("schno", "school")),
  imap_dfr(subgroups, ~summarize_attendance(attendance_merged, group_vars = c("schno", "school"), subgroup_col = .x, subgroup_label = .y))
) %>%
  sort_summary_table(group_cols = c("schno", "school"))

###########################
# 9. EXPORT TO FORMATTED EXCEL WORKBOOK
###########################
wb <- createWorkbook()

header_style  <- createStyle(fontName = "Calibri", fontSize = 11, fontColour = "#FFFFFF", fgFill = "#1F4E78", textDecoration = "bold", border = "Bottom", borderColour = "#D9D9D9")
overall_style <- createStyle(fgFill = "#EDF2F8", textDecoration = "bold")
int_style     <- createStyle(numFmt = "#,##0")
pct_style     <- createStyle(numFmt = "0.0%")

add_formatted_sheet <- function(wb, sheet_name, df) {
  addWorksheet(wb, sheetName = sheet_name, gridLines = TRUE)
  writeData(wb, sheet = sheet_name, x = df)
  
  n_rows <- nrow(df) + 1
  n_cols <- ncol(df)
  
  addStyle(wb, sheet_name, header_style, rows = 1, cols = 1:n_cols, gridExpand = TRUE)
  setRowHeights(wb, sheet_name, rows = 1, heights = 24)
  freezePane(wb, sheet_name, firstRow = TRUE)
  addFilter(wb, sheet_name, rows = 1, cols = 1:n_cols)
  
  count_col <- which(names(df) == "student_count")
  pct_cols  <- grep("^pct_|_rate$", names(df))
  
  if (length(count_col) > 0) addStyle(wb, sheet_name, int_style, rows = 2:n_rows, cols = count_col, gridExpand = TRUE)
  if (length(pct_cols) > 0)  addStyle(wb, sheet_name, pct_style, rows = 2:n_rows, cols = pct_cols, gridExpand = TRUE)
  
  overall_rows <- which(df$subgroup_category == "Overall") + 1
  if (length(overall_rows) > 0) {
    addStyle(wb, sheet_name, overall_style, rows = overall_rows, cols = 1:n_cols, gridExpand = TRUE, stack = TRUE)
  }
  
  setColWidths(wb, sheet_name, cols = 1:n_cols, widths = "auto")
}

add_formatted_sheet(wb, "District Summary", district_final)
add_formatted_sheet(wb, "School Summary",   school_final)

saveWorkbook(wb, file = output_path, overwrite = TRUE)
message(glue("Saved summary workbook to: {output_path}"))
