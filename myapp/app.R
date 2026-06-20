# ============================================================
# STATCAL ONLINE - Questionnaire Data Descriptive Statistics,
# Visualization, Correlation, Boxplot, and Scatterplot Analyzer
# R Shiny Version
# ============================================================
# Required packages:
# install.packages(c(
#   "shiny", "shinydashboard", "DT", "readxl", "dplyr", "ggplot2",
#   "shinycssloaders", "scales", "openxlsx", "tidyr"
# ))

required_packages <- c(
  "shiny", "shinydashboard", "DT", "readxl", "dplyr", "ggplot2",
  "shinycssloaders", "scales", "openxlsx", "tidyr"
)

missing_packages <- required_packages[!vapply(required_packages, requireNamespace, logical(1), quietly = TRUE)]
if (length(missing_packages) > 0) {
  stop(
    "Please install the following R packages first: ",
    paste(missing_packages, collapse = ", "),
    call. = FALSE
  )
}

library(shiny)
library(shinydashboard)
library(DT)
library(readxl)
library(dplyr)
library(ggplot2)
library(shinycssloaders)
library(scales)
library(openxlsx)
library(tidyr)

# ============================================================
# CONSTANTS
# ============================================================

APP_NAME <- "STATCAL ONLINE"
APP_TITLE <- "Questionnaire Data Descriptive Statistics and Visualization Analyzer"
APP_FULL_TITLE <- "STATCAL ONLINE for Questionnaire Data Descriptive Statistics and Visualization Analyzer"
APP_UPDATED <- "Last updated on June 20, 2026"
WEBSITE_URL <- "https://statcal.com/"
STATCAL_ONLINE_URL <- "https://statcal.com/statcal%20online.html"
TRAINING_DATA_URL <- "https://drive.google.com/drive/folders/1J3opP1kt4I2RscjG6pprshg8SELyvMQB?usp=sharing"
SAMPLE_DATA_PATH <- "data kuesioner.xlsx"
LOGO_PATH <- "logo_statcal.png"
ID_COLUMNS <- c("Responden")

THEMES <- list(
  "White Publication" = list(
    figure_facecolor = "white", axes_facecolor = "white", text_color = "#111111",
    grid_color = "#D9D9D9", spine_color = "#222222", point_color = "#1F4E79"
  ),
  "Light Gray Editorial" = list(
    figure_facecolor = "#F7F7F7", axes_facecolor = "#FFFFFF", text_color = "#111111",
    grid_color = "#D0D0D0", spine_color = "#333333", point_color = "#1F4E79"
  ),
  "Warm Ivory Journal" = list(
    figure_facecolor = "#FBF7EF", axes_facecolor = "#FFFDF8", text_color = "#1F1F1F",
    grid_color = "#DDD4C4", spine_color = "#3A3A3A", point_color = "#8B4513"
  ),
  "Cool Blue Scientific" = list(
    figure_facecolor = "#F3F7FB", axes_facecolor = "#FFFFFF", text_color = "#0B1F33",
    grid_color = "#C8D6E5", spine_color = "#1F4E79", point_color = "#1F4E79"
  ),
  "Dark Navy Presentation" = list(
    figure_facecolor = "#0B1320", axes_facecolor = "#111C2E", text_color = "#FFFFFF",
    grid_color = "#3B4A5F", spine_color = "#B8C7D9", point_color = "#BBE1FA"
  )
)

CORR_PALETTES <- list(
  "Blue-White-Red Classic" = c("#2166AC", "#F7F7F7", "#B2182B"),
  "Navy-White-Orange" = c("#053061", "#F7F7F7", "#B35806"),
  "Teal-White-Purple" = c("#018571", "#F7F7F7", "#762A83"),
  "Green-White-Brown" = c("#1B7837", "#F7F7F7", "#8C510A"),
  "Scientific Blue-Yellow-Red" = c("#313695", "#74ADD1", "#FFFFBF", "#F46D43", "#A50026"),
  "High-Contrast Journal" = c("#081D58", "#2B8CBE", "#F7F7F7", "#F03B20", "#67000D"),
  "Soft Publication Pastel" = c("#92C5DE", "#F7F7F7", "#F4A582")
)

legend_choices <- c("Right", "Left", "Top", "Bottom", "None / Hide legend")


DEFAULT_MANUAL_COLORS <- c(
  "#1F77B4", "#FF7F0E", "#2CA02C", "#D62728", "#9467BD",
  "#8C564B", "#E377C2", "#7F7F7F", "#BCBD22", "#17BECF",
  "#1B9E77", "#D95F02", "#7570B3", "#E7298A", "#66A61E"
)

parse_manual_colors <- function(color_text) {
  if (is.null(color_text) || length(color_text) == 0 || all(is.na(color_text))) return(character(0))
  raw <- unlist(strsplit(as.character(color_text), "[\\r\\n,;]+"))
  raw <- trimws(raw)
  raw <- raw[nchar(raw) > 0]
  raw <- ifelse(grepl("^#[0-9A-Fa-f]{6}$", raw), raw,
                ifelse(grepl("^[0-9A-Fa-f]{6}$", raw), paste0("#", raw), NA_character_))
  raw <- raw[!is.na(raw)]
  unique(toupper(raw))
}

get_group_levels <- function(groups) {
  if (is.factor(groups)) {
    out <- levels(droplevels(groups))
  } else {
    out <- unique(as.character(groups))
  }
  out <- out[!is.na(out) & nchar(out) > 0]
  out
}

make_manual_palette <- function(groups, color_text) {
  group_levels <- get_group_levels(groups)
  if (length(group_levels) == 0) return(character(0))
  user_colors <- parse_manual_colors(color_text)
  fallback_colors <- DEFAULT_MANUAL_COLORS[!DEFAULT_MANUAL_COLORS %in% user_colors]
  if (length(fallback_colors) == 0) fallback_colors <- DEFAULT_MANUAL_COLORS
  colors <- c(user_colors, rep_len(fallback_colors, length(group_levels)))
  colors <- colors[seq_along(group_levels)]
  names(colors) <- group_levels
  colors
}

# ============================================================
# HELPER FUNCTIONS
# ============================================================

clean_dataframe <- function(df) {
  df <- as.data.frame(df)
  names(df) <- trimws(gsub("\\s+", " ", as.character(names(df))))
  names(df) <- make.unique(names(df), sep = "_")
  if (nrow(df) > 0 && ncol(df) > 0) {
    df <- df[rowSums(is.na(df)) < ncol(df), , drop = FALSE]
  }
  rownames(df) <- NULL
  df
}

make_display_safe <- function(df) {
  df <- as.data.frame(df)
  for (nm in names(df)) {
    if (is.factor(df[[nm]])) df[[nm]] <- as.character(df[[nm]])
  }
  df
}

to_numeric_vector <- function(x) {
  if (is.numeric(x)) return(as.numeric(x))
  txt <- as.character(x)
  txt <- gsub(",", "", txt, fixed = TRUE)
  txt <- gsub("−", "-", txt, fixed = TRUE)
  txt <- gsub("—", "", txt, fixed = TRUE)
  txt <- trimws(txt)
  txt[txt %in% c("", "nan", "NaN", "None", "NaT", "-", "N/A", "NA", "n/a", "na")] <- NA
  suppressWarnings(as.numeric(txt))
}

detect_numeric_columns <- function(df, min_valid_ratio = 0.60, exclude_ids = TRUE) {
  numeric_cols <- character(0)
  for (nm in names(df)) {
    if (exclude_ids && nm %in% ID_COLUMNS) next
    non_null <- sum(!is.na(df[[nm]]))
    if (non_null == 0) next
    numeric_v <- to_numeric_vector(df[[nm]])
    valid_ratio <- sum(!is.na(numeric_v)) / max(non_null, 1)
    if (valid_ratio >= min_valid_ratio) numeric_cols <- c(numeric_cols, nm)
  }
  numeric_cols
}

detect_category_columns <- function(df) {
  numeric_cols_all <- detect_numeric_columns(df, min_valid_ratio = 0.60, exclude_ids = FALSE)
  setdiff(names(df), numeric_cols_all)
}

sorted_unique_values <- function(x) {
  vals <- unique(as.character(x[!is.na(x)]))
  vals[order(vals)]
}

parse_manual_order <- function(order_text, available_values) {
  available_values <- as.character(available_values)
  if (is.null(order_text) || is.na(order_text) || trimws(order_text) == "") {
    return(available_values)
  }
  raw <- unlist(strsplit(as.character(order_text), "[\\r\\n,;]+"))
  raw <- trimws(raw)
  raw <- raw[nchar(raw) > 0]
  ordered <- raw[raw %in% available_values]
  missing <- available_values[!available_values %in% ordered]
  c(ordered, missing)
}

filter_and_order_category <- function(df, category_col, selected_levels = NULL, order_text = NULL) {
  validate(need(category_col %in% names(df), "Selected category variable is not available."))
  vals <- sorted_unique_values(df[[category_col]])
  if (!is.null(selected_levels) && length(selected_levels) > 0) {
    vals <- vals[vals %in% as.character(selected_levels)]
    df <- df[as.character(df[[category_col]]) %in% vals, , drop = FALSE]
  }
  vals <- parse_manual_order(order_text, vals)
  df[[category_col]] <- factor(as.character(df[[category_col]]), levels = vals)
  df <- df[!is.na(df[[category_col]]), , drop = FALSE]
  list(data = df, levels = vals)
}

safe_min <- function(x) if (all(is.na(x))) NA_real_ else min(x, na.rm = TRUE)
safe_max <- function(x) if (all(is.na(x))) NA_real_ else max(x, na.rm = TRUE)
safe_mean <- function(x) if (all(is.na(x))) NA_real_ else mean(x, na.rm = TRUE)
safe_sd <- function(x) if (sum(!is.na(x)) > 1) sd(x, na.rm = TRUE) else NA_real_

round_numeric_df <- function(df, digits) {
  df <- as.data.frame(df)
  numeric_cols <- vapply(df, is.numeric, logical(1))
  df[numeric_cols] <- lapply(df[numeric_cols], round, digits = digits)
  df
}

compact_number <- function(x, digits = 2) {
  out <- ifelse(is.na(x), NA_character_, as.character(round(x, digits)))
  absx <- abs(x)
  out <- ifelse(!is.na(x) & absx >= 1e12, paste0(round(x / 1e12, digits), "T"), out)
  out <- ifelse(!is.na(x) & absx >= 1e9 & absx < 1e12, paste0(round(x / 1e9, digits), "B"), out)
  out <- ifelse(!is.na(x) & absx >= 1e6 & absx < 1e9, paste0(round(x / 1e6, digits), "M"), out)
  out <- ifelse(!is.na(x) & absx >= 1e3 & absx < 1e6, paste0(round(x / 1e3, digits), "K"), out)
  out
}

get_theme <- function(theme_name) {
  if (is.null(theme_name) || !(theme_name %in% names(THEMES))) return(THEMES[["White Publication"]])
  THEMES[[theme_name]]
}

legend_position_value <- function(position_label) {
  if (is.null(position_label) || position_label == "None / Hide legend") return("none")
  tolower(position_label)
}

statcal_theme_gg <- function(theme_name,
                             title_size = 16,
                             subtitle_size = 11,
                             axis_title_size = 11,
                             axis_text_size = 9,
                             panel_title_size = 11,
                             legend_title_size = 10,
                             legend_text_size = 9,
                             legend_position = "Right",
                             x_text_angle = 45) {
  th <- get_theme(theme_name)
  theme_minimal(base_size = axis_text_size) +
    theme(
      plot.background = element_rect(fill = th$figure_facecolor, color = NA),
      panel.background = element_rect(fill = th$axes_facecolor, color = NA),
      panel.grid.major = element_line(color = th$grid_color, linewidth = 0.35),
      panel.grid.minor = element_line(color = th$grid_color, linewidth = 0.15),
      axis.text = element_text(color = th$text_color, size = axis_text_size),
      axis.text.x = element_text(angle = x_text_angle, hjust = ifelse(x_text_angle == 0, 0.5, 1), color = th$text_color, size = axis_text_size),
      axis.title = element_text(color = th$text_color, face = "bold", size = axis_title_size),
      plot.title = element_text(color = th$text_color, face = "bold", size = title_size),
      plot.subtitle = element_text(color = th$text_color, size = subtitle_size),
      strip.text = element_text(color = th$text_color, face = "bold", size = panel_title_size),
      legend.text = element_text(color = th$text_color, size = legend_text_size),
      legend.title = element_text(color = th$text_color, face = "bold", size = legend_title_size),
      legend.background = element_rect(fill = th$figure_facecolor, color = NA),
      legend.position = legend_position_value(legend_position)
    )
}

write_table_sheet <- function(wb, sheet_name, df) {
  sheet_name <- as.character(sheet_name)
  invalid_chars <- c("\\", "/", "?", "*", "[", "]", ":")
  for (ch in invalid_chars) {
    sheet_name <- gsub(ch, "_", sheet_name, fixed = TRUE)
  }
  sheet_name <- trimws(substr(sheet_name, 1, 31))
  if (nchar(sheet_name) == 0) sheet_name <- "Sheet"
  openxlsx::addWorksheet(wb, sheet_name)
  df <- make_display_safe(as.data.frame(df))
  openxlsx::writeData(wb, sheet_name, df)
  if (ncol(df) > 0) {
    header_style <- openxlsx::createStyle(textDecoration = "bold", fgFill = "#D9EAF7", border = "Bottom")
    openxlsx::addStyle(wb, sheet_name, header_style, rows = 1, cols = 1:ncol(df), gridExpand = TRUE)
    openxlsx::setColWidths(wb, sheet_name, cols = 1:ncol(df), widths = "auto")
    openxlsx::freezePane(wb, sheet_name, firstRow = TRUE)
  }
}

excel_download <- function(file, tables) {
  wb <- openxlsx::createWorkbook()
  for (nm in names(tables)) {
    write_table_sheet(wb, nm, tables[[nm]])
  }
  openxlsx::saveWorkbook(wb, file, overwrite = TRUE)
}

save_plot_png <- function(file, plot_object, width, height, dpi, bg) {
  ggplot2::ggsave(
    filename = file,
    plot = plot_object,
    width = width,
    height = height,
    dpi = dpi,
    units = "in",
    bg = bg,
    limitsize = FALSE
  )
}


# ============================================================
# STATIC PNG EXPORT HELPERS - BROWSER SAFE VERSION
# ============================================================
# This export method writes PNG files into:
#   www/statcal_exports/
# Shiny serves files inside www as normal static files. This approach is
# more reliable in Chrome, Edge, Opera, and deployed Shiny servers than
# relying only on temporary downloadHandler files.

safe_export_number <- function(x, default_value, min_value = NULL, max_value = NULL) {
  out <- suppressWarnings(as.numeric(x))
  if (length(out) == 0 || is.na(out) || !is.finite(out)) out <- default_value
  if (!is.null(min_value)) out <- max(out, min_value)
  if (!is.null(max_value)) out <- min(out, max_value)
  out
}

make_static_export_dir <- function() {
  export_dir <- file.path(getwd(), "www", "statcal_exports")
  if (!dir.exists(export_dir)) {
    dir.create(export_dir, recursive = TRUE, showWarnings = FALSE)
  }
  export_dir
}

make_static_export_dir()

make_export_filename <- function(prefix, dpi) {
  dpi <- safe_export_number(dpi, 1200, 72, 1500)
  stamp <- format(Sys.time(), "%Y%m%d_%H%M%S")
  paste0(prefix, "_", dpi, "dpi_", stamp, ".png")
}

make_static_href <- function(filename) {
  paste0("statcal_exports/", utils::URLencode(filename, reserved = TRUE))
}

safe_png_type <- function() {
  if (.Platform$OS.type == "windows") return("windows")
  if (isTRUE(capabilities("cairo"))) return("cairo")
  "Xlib"
}

write_error_png <- function(file, message, width = 8, height = 5, dpi = 300, bg = "white") {
  width <- safe_export_number(width, 8, 3, 20)
  height <- safe_export_number(height, 5, 3, 20)
  dpi <- safe_export_number(dpi, 300, 72, 600)
  bg <- ifelse(is.null(bg) || length(bg) == 0 || is.na(bg), "white", bg)
  grDevices::png(filename = file, width = width, height = height, units = "in", res = dpi, bg = bg, type = safe_png_type())
  on.exit(grDevices::dev.off(), add = TRUE)
  graphics::par(bg = bg, mar = c(1, 1, 1, 1))
  graphics::plot.new()
  graphics::text(0.5, 0.62, "STATCAL ONLINE", cex = 1.6, font = 2)
  graphics::text(0.5, 0.50, "PNG export could not be generated.", cex = 1.1)
  graphics::text(0.5, 0.40, paste("Reason:", message), cex = 0.8)
}

export_ggplot_static_png <- function(plot_function, prefix, width, height, dpi, bg = "white") {
  export_dir <- make_static_export_dir()
  width <- safe_export_number(width, 8, 3, 30)
  height <- safe_export_number(height, 6, 3, 30)
  dpi <- safe_export_number(dpi, 1200, 72, 1500)
  bg <- ifelse(is.null(bg) || length(bg) == 0 || is.na(bg), "white", bg)
  filename <- make_export_filename(prefix, dpi)
  out_file <- file.path(export_dir, filename)
  
  result <- tryCatch({
    plot_object <- plot_function()
    if (!inherits(plot_object, "ggplot")) {
      stop("The selected output is not a ggplot object. Please check the selected variables and chart settings.")
    }
    
    grDevices::png(
      filename = out_file,
      width = width,
      height = height,
      units = "in",
      res = dpi,
      bg = bg,
      type = safe_png_type()
    )
    print(plot_object)
    grDevices::dev.off()
    
    if (!file.exists(out_file) || file.info(out_file)$size <= 0) {
      stop("The PNG file was not created.")
    }
    
    list(
      ok = TRUE,
      message = "PNG file has been generated successfully.",
      file = normalizePath(out_file, winslash = "/", mustWork = FALSE),
      href = make_static_href(filename),
      filename = filename
    )
  }, error = function(e) {
    while (grDevices::dev.cur() > 1) {
      try(grDevices::dev.off(), silent = TRUE)
    }
    error_file <- file.path(export_dir, filename)
    write_error_png(error_file, conditionMessage(e), width = width, height = height, dpi = min(dpi, 600), bg = bg)
    list(
      ok = FALSE,
      message = paste("PNG export failed, but an error PNG was generated:", conditionMessage(e)),
      file = normalizePath(error_file, winslash = "/", mustWork = FALSE),
      href = make_static_href(filename),
      filename = filename
    )
  })
  
  result
}

static_export_link_ui <- function(result, button_label = "Download generated PNG") {
  if (is.null(result)) {
    return(tags$p(class = "small-note", "Click Generate PNG first, then the download link will appear here."))
  }
  tagList(
    tags$p(if (isTRUE(result$ok)) result$message else result$message),
    tags$a(
      href = result$href,
      download = result$filename,
      target = "_blank",
      class = "btn btn-success",
      icon("download"),
      button_label
    ),
    tags$span(" "),
    tags$a(
      href = result$href,
      target = "_blank",
      class = "btn btn-info",
      icon("external-link-alt"),
      "Open PNG in new tab"
    ),
    tags$p(style = "font-size: 12px; margin-top: 8px; color: #555;", paste("Generated file:", result$filename)),
    tags$p(style = "font-size: 11px; color: #777; word-break: break-all;", paste("Local file path:", result$file)),
    tags$img(src = result$href, style = "max-width: 100%; margin-top: 8px; border: 1px solid #ddd;")
  )
}

make_long_numeric_data <- function(df, numeric_cols) {
  rows <- lapply(numeric_cols, function(nm) {
    data.frame(
      Variable = nm,
      Value = to_numeric_vector(df[[nm]]),
      stringsAsFactors = FALSE
    )
  })
  bind_rows(rows)
}

# ============================================================
# COMPUTATION FUNCTIONS
# ============================================================

compute_numeric_descriptive <- function(df, numeric_cols, digits, split_col = "None", selected_levels = NULL, order_text = NULL) {
  validate(need(length(numeric_cols) > 0, "Please select at least one numeric variable."))
  if (!is.null(split_col) && split_col != "None") {
    filtered <- filter_and_order_category(df, split_col, selected_levels, order_text)
    df <- filtered$data
    rows <- lapply(numeric_cols, function(nm) {
      tmp <- data.frame(
        Group = df[[split_col]],
        Value = to_numeric_vector(df[[nm]]),
        stringsAsFactors = FALSE
      )
      tmp %>%
        group_by(Group) %>%
        summarise(
          Variable = nm,
          N = sum(!is.na(Value)),
          Minimum = safe_min(Value),
          Maximum = safe_max(Value),
          Mean = safe_mean(Value),
          `Standard Deviation` = safe_sd(Value),
          .groups = "drop"
        )
    })
    out <- bind_rows(rows)
    names(out)[names(out) == "Group"] <- split_col
    out <- out[, c(split_col, "Variable", "N", "Minimum", "Maximum", "Mean", "Standard Deviation"), drop = FALSE]
    return(round_numeric_df(out, digits))
  }
  
  rows <- lapply(numeric_cols, function(nm) {
    x <- to_numeric_vector(df[[nm]])
    data.frame(
      Variable = nm,
      N = sum(!is.na(x)),
      Minimum = safe_min(x),
      Maximum = safe_max(x),
      Mean = safe_mean(x),
      `Standard Deviation` = safe_sd(x),
      check.names = FALSE
    )
  })
  round_numeric_df(bind_rows(rows), digits)
}

compute_categorical_descriptive <- function(df, category_col, selected_levels = NULL, order_text = NULL, digits = 2) {
  validate(need(category_col %in% names(df), "Please select a valid categorical variable."))
  filtered <- filter_and_order_category(df, category_col, selected_levels, order_text)
  vals <- filtered$levels
  x <- factor(as.character(filtered$data[[category_col]]), levels = vals)
  freq <- as.integer(table(x, useNA = "no"))
  percent <- if (sum(freq) > 0) freq / sum(freq) * 100 else rep(0, length(freq))
  out <- data.frame(
    Variable = category_col,
    Category = vals,
    Frequency = freq,
    Percentage = round(percent, digits),
    stringsAsFactors = FALSE
  )
  total <- data.frame(
    Variable = category_col,
    Category = "Total",
    Frequency = sum(freq),
    Percentage = round(sum(percent), digits),
    stringsAsFactors = FALSE
  )
  bind_rows(out, total)
}

build_mean_data <- function(df, category_col, numeric_cols, selected_levels = NULL, order_text = NULL, digits = 3) {
  validate(need(category_col %in% names(df), "Please select a valid category variable."))
  validate(need(length(numeric_cols) > 0, "Please select at least one numeric variable."))
  filtered <- filter_and_order_category(df, category_col, selected_levels, order_text)
  df <- filtered$data
  rows <- lapply(numeric_cols, function(nm) {
    data.frame(
      Category = df[[category_col]],
      Variable = nm,
      Value = to_numeric_vector(df[[nm]]),
      stringsAsFactors = FALSE
    )
  })
  out <- bind_rows(rows) %>%
    group_by(Category, Variable) %>%
    summarise(
      N = sum(!is.na(Value)),
      Mean = safe_mean(Value),
      `Standard Deviation` = safe_sd(Value),
      `Standard Error` = ifelse(N > 1 & !is.na(`Standard Deviation`), `Standard Deviation` / sqrt(N), NA_real_),
      `CI95 Margin of Error` = ifelse(N > 1 & !is.na(`Standard Error`), qt(0.975, df = N - 1) * `Standard Error`, NA_real_),
      .groups = "drop"
    )
  out$Category <- factor(as.character(out$Category), levels = filtered$levels)
  out$Variable <- factor(as.character(out$Variable), levels = numeric_cols)
  out <- out[order(out$Variable, out$Category), , drop = FALSE]
  round_numeric_df(out, digits)
}

compute_correlation_results <- function(df, numeric_cols, method = "pearson", digits = 3) {
  validate(need(length(numeric_cols) >= 2, "Please select at least two numeric variables."))
  num_df <- as.data.frame(lapply(numeric_cols, function(nm) to_numeric_vector(df[[nm]])))
  names(num_df) <- numeric_cols
  corr <- suppressWarnings(cor(num_df, use = "pairwise.complete.obs", method = method))
  pvals <- matrix(NA_real_, nrow = length(numeric_cols), ncol = length(numeric_cols), dimnames = list(numeric_cols, numeric_cols))
  nobs <- matrix(NA_integer_, nrow = length(numeric_cols), ncol = length(numeric_cols), dimnames = list(numeric_cols, numeric_cols))
  for (i in seq_along(numeric_cols)) {
    for (j in seq_along(numeric_cols)) {
      pair <- num_df[, c(i, j), drop = FALSE]
      pair <- pair[complete.cases(pair), , drop = FALSE]
      nobs[i, j] <- nrow(pair)
      if (nrow(pair) >= 3) {
        test <- tryCatch(cor.test(pair[[1]], pair[[2]], method = method), error = function(e) NULL)
        if (!is.null(test)) pvals[i, j] <- test$p.value
      }
    }
  }
  list(
    corr = round(corr, digits),
    pvals = round(pvals, digits),
    nobs = nobs,
    corr_table = cbind(Variable = rownames(corr), as.data.frame(round(corr, digits), check.names = FALSE)),
    pval_table = cbind(Variable = rownames(pvals), as.data.frame(round(pvals, digits), check.names = FALSE)),
    nobs_table = cbind(Variable = rownames(nobs), as.data.frame(nobs, check.names = FALSE))
  )
}

build_box_data <- function(df, category_col, numeric_cols, selected_levels = NULL, order_text = NULL) {
  validate(need(length(numeric_cols) > 0, "Please select at least one numeric variable."))
  if (!is.null(category_col) && category_col != "None") {
    filtered <- filter_and_order_category(df, category_col, selected_levels, order_text)
    df <- filtered$data
    category_values <- df[[category_col]]
    category_levels <- filtered$levels
  } else {
    category_values <- factor(rep("All Respondents", nrow(df)), levels = "All Respondents")
    category_levels <- "All Respondents"
  }
  respondent <- if ("Responden" %in% names(df)) as.character(df[["Responden"]]) else as.character(seq_len(nrow(df)))
  rows <- lapply(numeric_cols, function(nm) {
    data.frame(
      Respondent = respondent,
      Category = category_values,
      Variable = nm,
      Value = to_numeric_vector(df[[nm]]),
      stringsAsFactors = FALSE
    )
  })
  out <- bind_rows(rows)
  out$Category <- factor(as.character(out$Category), levels = category_levels)
  out <- out[is.finite(out$Value), , drop = FALSE]
  out
}

compute_box_outliers <- function(box_df, digits = 3) {
  validate(need(nrow(box_df) > 0, "Boxplot data is empty."))
  limits <- box_df %>%
    group_by(Category, Variable) %>%
    summarise(
      Q1 = quantile(Value, 0.25, na.rm = TRUE),
      Q3 = quantile(Value, 0.75, na.rm = TRUE),
      IQR_Value = IQR(Value, na.rm = TRUE),
      Lower_Bound = Q1 - 1.5 * IQR_Value,
      Upper_Bound = Q3 + 1.5 * IQR_Value,
      .groups = "drop"
    )
  out <- box_df %>%
    left_join(limits, by = c("Category", "Variable")) %>%
    mutate(Outlier_Type = ifelse(Value < Lower_Bound, "Lower outlier", ifelse(Value > Upper_Bound, "Upper outlier", "Normal"))) %>%
    filter(Outlier_Type != "Normal") %>%
    select(Respondent, Category, Variable, Value, Outlier_Type, Lower_Bound, Upper_Bound)
  round_numeric_df(out, digits)
}

build_scatter_data <- function(df, dependent_col, independent_cols, color_col = "None", label_col = "None") {
  validate(need(dependent_col %in% names(df), "Please select a valid dependent variable."))
  validate(need(length(independent_cols) > 0, "Please select at least one independent variable."))
  rows <- lapply(independent_cols, function(xcol) {
    out <- data.frame(
      Independent = xcol,
      X = to_numeric_vector(df[[xcol]]),
      Y = to_numeric_vector(df[[dependent_col]]),
      stringsAsFactors = FALSE
    )
    if (!is.null(color_col) && color_col != "None" && color_col %in% names(df)) {
      out$Group <- as.character(df[[color_col]])
    } else {
      out$Group <- "All"
    }
    if (!is.null(label_col) && label_col != "None" && label_col %in% names(df)) {
      out$Label <- as.character(df[[label_col]])
    } else if ("Responden" %in% names(df)) {
      out$Label <- as.character(df[["Responden"]])
    } else {
      out$Label <- ""
    }
    out <- out[is.finite(out$X) & is.finite(out$Y), , drop = FALSE]
    out
  })
  bind_rows(rows)
}

# ============================================================
# PLOT FUNCTIONS
# ============================================================

create_line_plot <- function(mean_df, title, subtitle, y_label, theme_name,
                             line_width, point_size, show_points, show_values,
                             value_digits, value_size, panel_by_variable, panel_cols,
                             share_y, legend_position, title_size, subtitle_size,
                             axis_title_size, axis_text_size, panel_title_size,
                             legend_title_size, legend_text_size, x_text_angle,
                             manual_color_text = NULL,
                             value_label_nudge_x = 0,
                             value_label_nudge_y_percent = 5) {
  validate(need(nrow(mean_df) > 0, "Line chart data is empty."))
  if (is.null(value_label_nudge_x) || !is.finite(as.numeric(value_label_nudge_x))) value_label_nudge_x <- 0
  if (is.null(value_label_nudge_y_percent) || !is.finite(as.numeric(value_label_nudge_y_percent))) value_label_nudge_y_percent <- 5
  value_label_nudge_x <- as.numeric(value_label_nudge_x)
  value_label_nudge_y_percent <- as.numeric(value_label_nudge_y_percent)
  
  manual_palette <- make_manual_palette(mean_df$Variable, manual_color_text)
  p <- ggplot(mean_df, aes(x = Category, y = Mean, group = Variable, color = Variable)) +
    geom_line(linewidth = line_width, alpha = 0.95)
  if (length(manual_palette) > 0) {
    p <- p + scale_color_manual(values = manual_palette, drop = FALSE)
  }
  if (show_points) p <- p + geom_point(size = point_size, alpha = 0.95)
  if (show_values) {
    label_df <- mean_df
    label_df$.Label_Y <- label_df$Mean
    for (var_name in unique(as.character(label_df$Variable))) {
      idx <- as.character(label_df$Variable) == var_name
      vals <- label_df$Mean[idx]
      y_range <- suppressWarnings(diff(range(vals, na.rm = TRUE)))
      if (!is.finite(y_range) || y_range <= 0) {
        y_range <- suppressWarnings(max(abs(vals), na.rm = TRUE))
      }
      if (!is.finite(y_range) || y_range <= 0) y_range <- 1
      label_df$.Label_Y[idx] <- label_df$Mean[idx] + (y_range * value_label_nudge_y_percent / 100)
    }
    p <- p + geom_text(
      data = label_df,
      aes(y = .Label_Y, label = round(Mean, value_digits)),
      position = position_nudge(x = value_label_nudge_x),
      size = value_size,
      show.legend = FALSE
    )
  }
  if (isTRUE(panel_by_variable)) {
    p <- p + facet_wrap(~ Variable, ncol = panel_cols, scales = ifelse(share_y, "fixed", "free_y"))
  }
  p +
    labs(title = title, subtitle = subtitle, x = "Category", y = y_label, color = "Numeric variable") +
    statcal_theme_gg(theme_name, title_size, subtitle_size, axis_title_size, axis_text_size,
                     panel_title_size, legend_title_size, legend_text_size, legend_position, x_text_angle)
}

create_bar_plot <- function(mean_df, title, subtitle, y_label, theme_name,
                            bar_width, show_values, value_digits, value_size,
                            panel_by_variable, panel_cols, horizontal,
                            legend_position, title_size, subtitle_size,
                            axis_title_size, axis_text_size, panel_title_size,
                            legend_title_size, legend_text_size, x_text_angle,
                            manual_color_text = NULL,
                            value_label_hjust = 0.5,
                            value_label_vjust = -0.35,
                            show_error_bar = FALSE,
                            error_bar_type = "Standard Deviation",
                            error_bar_width = 0.20,
                            error_bar_linewidth = 0.60,
                            error_bar_color = "#111111") {
  validate(need(nrow(mean_df) > 0, "Bar chart data is empty."))
  if (is.null(value_label_hjust) || !is.finite(as.numeric(value_label_hjust))) value_label_hjust <- 0.5
  if (is.null(value_label_vjust) || !is.finite(as.numeric(value_label_vjust))) value_label_vjust <- -0.35
  if (is.null(error_bar_width) || !is.finite(as.numeric(error_bar_width))) error_bar_width <- 0.20
  if (is.null(error_bar_linewidth) || !is.finite(as.numeric(error_bar_linewidth))) error_bar_linewidth <- 0.60
  value_label_hjust <- as.numeric(value_label_hjust)
  value_label_vjust <- as.numeric(value_label_vjust)
  error_bar_width <- as.numeric(error_bar_width)
  error_bar_linewidth <- as.numeric(error_bar_linewidth)
  
  manual_palette <- make_manual_palette(mean_df$Variable, manual_color_text)
  dodge_width <- 0.85
  
  bar_df <- mean_df
  if (!"Standard Error" %in% names(bar_df)) {
    bar_df$`Standard Error` <- ifelse(bar_df$N > 1 & !is.na(bar_df$`Standard Deviation`), bar_df$`Standard Deviation` / sqrt(bar_df$N), NA_real_)
  }
  if (!"CI95 Margin of Error" %in% names(bar_df)) {
    bar_df$`CI95 Margin of Error` <- ifelse(bar_df$N > 1 & !is.na(bar_df$`Standard Error`), qt(0.975, df = bar_df$N - 1) * bar_df$`Standard Error`, NA_real_)
  }
  
  selected_error <- switch(
    as.character(error_bar_type),
    "Standard Deviation" = bar_df$`Standard Deviation`,
    "Standard Error" = bar_df$`Standard Error`,
    "95% Confidence Interval" = bar_df$`CI95 Margin of Error`,
    bar_df$`Standard Deviation`
  )
  bar_df$.Error_Amount <- selected_error
  bar_df$.Error_Amount[!is.finite(bar_df$.Error_Amount)] <- NA_real_
  bar_df$.Ymin <- bar_df$Mean - bar_df$.Error_Amount
  bar_df$.Ymax <- bar_df$Mean + bar_df$.Error_Amount
  
  err_col <- parse_manual_colors(error_bar_color)
  if (length(err_col) == 0) err_col <- "#111111"
  err_col <- err_col[1]
  
  p <- ggplot(bar_df, aes(x = Category, y = Mean, fill = Variable)) +
    geom_col(width = bar_width, position = position_dodge(width = dodge_width), alpha = 0.95)
  if (length(manual_palette) > 0) {
    p <- p + scale_fill_manual(values = manual_palette, drop = FALSE)
  }
  if (isTRUE(show_error_bar)) {
    p <- p + geom_errorbar(
      aes(ymin = .Ymin, ymax = .Ymax),
      width = error_bar_width,
      linewidth = error_bar_linewidth,
      color = err_col,
      position = position_dodge(width = dodge_width),
      na.rm = TRUE,
      show.legend = FALSE
    )
  }
  if (show_values) {
    p <- p + geom_text(
      aes(label = round(Mean, value_digits)),
      position = position_dodge(width = dodge_width),
      vjust = value_label_vjust,
      hjust = value_label_hjust,
      size = value_size,
      show.legend = FALSE
    )
  }
  if (isTRUE(panel_by_variable)) {
    p <- p + facet_wrap(~ Variable, ncol = panel_cols, scales = "free_y")
  }
  if (isTRUE(horizontal)) p <- p + coord_flip()
  p +
    labs(title = title, subtitle = subtitle, x = "Category", y = y_label, fill = "Numeric variable") +
    statcal_theme_gg(theme_name, title_size, subtitle_size, axis_title_size, axis_text_size,
                     panel_title_size, legend_title_size, legend_text_size, legend_position, x_text_angle)
}

create_corr_heatmap <- function(corr_matrix, title, theme_name, palette_name,
                                display_mode, show_values, value_digits, value_size,
                                legend_position, title_size, axis_text_size,
                                legend_title_size, legend_text_size, x_text_angle) {
  validate(need(!is.null(corr_matrix), "Correlation matrix is not available."))
  corr_df <- as.data.frame(as.table(corr_matrix), stringsAsFactors = FALSE)
  names(corr_df) <- c("Var1", "Var2", "Correlation")
  corr_df$row <- match(corr_df$Var1, rownames(corr_matrix))
  corr_df$col <- match(corr_df$Var2, colnames(corr_matrix))
  if (display_mode == "Lower Triangle") corr_df <- corr_df[corr_df$row >= corr_df$col, , drop = FALSE]
  if (display_mode == "Upper Triangle") corr_df <- corr_df[corr_df$row <= corr_df$col, , drop = FALSE]
  colors <- CORR_PALETTES[[palette_name]]
  if (is.null(colors)) colors <- CORR_PALETTES[["Blue-White-Red Classic"]]
  th <- get_theme(theme_name)
  p <- ggplot(corr_df, aes(x = Var2, y = Var1, fill = Correlation)) +
    geom_tile(color = "white", linewidth = 0.4) +
    scale_fill_gradientn(colors = colors, limits = c(-1, 1), na.value = "grey90", name = "Correlation") +
    coord_fixed() +
    labs(title = title, x = NULL, y = NULL) +
    statcal_theme_gg(theme_name, title_size = title_size, subtitle_size = 10,
                     axis_title_size = 10, axis_text_size = axis_text_size,
                     panel_title_size = 10, legend_title_size = legend_title_size,
                     legend_text_size = legend_text_size, legend_position = legend_position,
                     x_text_angle = x_text_angle) +
    theme(panel.grid = element_blank())
  if (show_values) {
    p <- p + geom_text(
      aes(label = ifelse(is.na(Correlation), "", sprintf(paste0("%.", value_digits, "f"), Correlation))),
      size = value_size,
      color = th$text_color
    )
  }
  p
}

create_box_plot <- function(box_df, title, subtitle, theme_name,
                            box_width, show_outliers, add_jitter, jitter_size, jitter_alpha,
                            panel_cols, horizontal, legend_position, title_size, subtitle_size,
                            axis_title_size, axis_text_size, panel_title_size,
                            legend_title_size, legend_text_size, x_text_angle,
                            manual_color_text = NULL) {
  validate(need(nrow(box_df) > 0, "Boxplot data is empty."))
  manual_palette <- make_manual_palette(box_df$Category, manual_color_text)
  p <- ggplot(box_df, aes(x = Category, y = Value, fill = Category)) +
    geom_boxplot(width = box_width, outlier.shape = ifelse(show_outliers, 19, NA), alpha = 0.80)
  if (length(manual_palette) > 0) {
    p <- p + scale_fill_manual(values = manual_palette, drop = FALSE)
  }
  if (add_jitter) {
    p <- p + geom_jitter(aes(color = Category), width = 0.12, size = jitter_size, alpha = jitter_alpha, show.legend = FALSE)
    if (length(manual_palette) > 0) {
      p <- p + scale_color_manual(values = manual_palette, drop = FALSE, guide = "none")
    }
  }
  p <- p + facet_wrap(~ Variable, ncol = panel_cols, scales = "free_y")
  if (horizontal) p <- p + coord_flip()
  p +
    labs(title = title, subtitle = subtitle, x = "Category", y = "Value", fill = "Category") +
    statcal_theme_gg(theme_name, title_size, subtitle_size, axis_title_size, axis_text_size,
                     panel_title_size, legend_title_size, legend_text_size, legend_position, x_text_angle)
}

create_scatter_plot <- function(scatter_df, dependent_col, title, subtitle, theme_name,
                                point_size, point_alpha, add_reg_line, show_labels, label_size,
                                panel_cols, legend_position, title_size, subtitle_size,
                                axis_title_size, axis_text_size, panel_title_size,
                                legend_title_size, legend_text_size) {
  validate(need(nrow(scatter_df) > 0, "Scatterplot data is empty."))
  p <- ggplot(scatter_df, aes(x = X, y = Y, color = Group)) +
    geom_point(size = point_size, alpha = point_alpha)
  if (add_reg_line) {
    p <- p + geom_smooth(aes(group = 1), method = "lm", se = FALSE, linewidth = 0.8, linetype = "dashed", color = "black")
  }
  if (show_labels) {
    p <- p + geom_text(aes(label = Label), hjust = -0.05, vjust = -0.35, size = label_size, check_overlap = TRUE, show.legend = FALSE)
  }
  p +
    facet_wrap(~ Independent, scales = "free_x", ncol = panel_cols) +
    labs(title = title, subtitle = subtitle, x = "Independent variable", y = dependent_col, color = "Group") +
    statcal_theme_gg(theme_name, title_size, subtitle_size, axis_title_size, axis_text_size,
                     panel_title_size, legend_title_size, legend_text_size, legend_position, x_text_angle = 0)
}

# ============================================================
# UI
# ============================================================

ui <- dashboardPage(
  dashboardHeader(title = APP_NAME, titleWidth = "100%"),
  dashboardSidebar(disable = TRUE),
  dashboardBody(
    tags$head(
      tags$style(HTML("
        .content-wrapper, .right-side { background-color: #f7f9fb; }
        .box { border-radius: 10px; }
        .statcal-title { font-size: 24px; font-weight: 700; color: #1F4E79; }
        .statcal-subtitle { font-size: 18px; font-weight: 600; color: #333333; }
        .statcal-note { line-height: 1.6; text-align: justify; }
        .small-note { font-size: 12px; color: #666666; line-height: 1.5; }
      "))
    ),
    
    fluidRow(
      box(
        width = 12, status = "primary", solidHeader = TRUE,
        title = APP_FULL_TITLE,
        fluidRow(
          column(
            width = 2,
            if (file.exists(file.path("www", LOGO_PATH))) tags$img(src = LOGO_PATH, width = "130px") else tags$div()
          ),
          column(
            width = 10,
            div(class = "statcal-title", APP_TITLE),
            div(class = "statcal-subtitle", APP_UPDATED),
            tags$p(class = "statcal-note",
                   "This R Shiny application is designed for questionnaire data analysis. It supports respondent selection, numerical descriptive statistics, categorical descriptive statistics, publication-style mean line charts, mean bar charts, correlation matrices, boxplots, scatterplot panels, PNG export, and Excel table export. STATCAL ONLINE is designed using R Shiny for interactive statistical analysis and scientific reporting."
            ),
            tags$p(
              tags$b("Website: "), tags$a(href = WEBSITE_URL, target = "_blank", WEBSITE_URL), tags$br(),
              tags$b("STATCAL ONLINE Page: "), tags$a(href = STATCAL_ONLINE_URL, target = "_blank", STATCAL_ONLINE_URL), tags$br(),
              tags$b("Training Data: "), tags$a(href = TRAINING_DATA_URL, target = "_blank", "Open Google Drive Folder")
            )
          )
        )
      )
    ),
    
    tabsetPanel(
      id = "main_tabs",
      
      tabPanel(
        "1. Data & Respondent Selection",
        br(),
        fluidRow(
          box(
            width = 4, title = "Data Input", status = "primary", solidHeader = TRUE,
            fileInput("uploaded_file", "Upload Excel file", accept = c(".xlsx", ".xls")),
            uiOutput("sheet_ui"),
            tags$p(class = "small-note", "If no file is uploaded, the app will use data kuesioner.xlsx when it is placed in the same folder as app.R.")
          ),
          box(
            width = 8, title = "Respondent Selection", status = "primary", solidHeader = TRUE,
            uiOutput("respondent_filter_ui")
          )
        ),
        fluidRow(
          valueBoxOutput("metric_original_rows", width = 3),
          valueBoxOutput("metric_filtered_rows", width = 3),
          valueBoxOutput("metric_numeric", width = 3),
          valueBoxOutput("metric_category", width = 3)
        ),
        fluidRow(
          box(width = 12, title = "Filtered Dataset Preview", status = "warning", solidHeader = TRUE,
              shinycssloaders::withSpinner(DTOutput("data_preview")))
        ),
        fluidRow(
          box(width = 6, title = "Detected Numeric Variables", status = "info", solidHeader = TRUE,
              verbatimTextOutput("numeric_variables_text")),
          box(width = 6, title = "Detected Category Variables", status = "info", solidHeader = TRUE,
              verbatimTextOutput("category_variables_text"))
        )
      ),
      
      tabPanel(
        "2. Numeric Descriptive Statistics",
        br(),
        fluidRow(
          box(width = 4, title = "Numeric Variables", status = "primary", solidHeader = TRUE,
              uiOutput("desc_numeric_ui")),
          box(width = 4, title = "Optional Category Split", status = "primary", solidHeader = TRUE,
              uiOutput("desc_split_ui"),
              uiOutput("desc_split_levels_ui")),
          box(width = 4, title = "Settings and Export", status = "primary", solidHeader = TRUE,
              sliderInput("desc_digits", "Decimal digits", min = 0, max = 8, value = 3, step = 1),
              downloadButton("download_desc_excel", "Download descriptive table to Excel"))
        ),
        fluidRow(
          box(width = 12, title = "Descriptive Statistics Table", status = "warning", solidHeader = TRUE,
              shinycssloaders::withSpinner(DTOutput("desc_table")))
        )
      ),
      
      tabPanel(
        "3. Categorical Descriptive Statistics",
        br(),
        fluidRow(
          box(width = 4, title = "Category Variable", status = "primary", solidHeader = TRUE,
              uiOutput("cat_desc_var_ui")),
          box(width = 5, title = "Category Labels and Manual Order", status = "primary", solidHeader = TRUE,
              uiOutput("cat_desc_levels_ui")),
          box(width = 3, title = "Settings and Export", status = "primary", solidHeader = TRUE,
              sliderInput("cat_desc_digits", "Percentage decimal digits", min = 0, max = 6, value = 2, step = 1),
              downloadButton("download_cat_desc_excel", "Download categorical table to Excel"))
        ),
        fluidRow(
          box(width = 12, title = "Frequency and Percentage Table", status = "warning", solidHeader = TRUE,
              shinycssloaders::withSpinner(DTOutput("cat_desc_table")))
        )
      ),
      
      tabPanel(
        "4. Mean Line Chart",
        br(),
        fluidRow(
          box(width = 3, title = "Variables", status = "primary", solidHeader = TRUE,
              uiOutput("line_category_ui"),
              uiOutput("line_numeric_ui")),
          box(width = 3, title = "Category Labels", status = "primary", solidHeader = TRUE,
              uiOutput("line_levels_ui")),
          box(width = 3, title = "Line and Panel Settings", status = "primary", solidHeader = TRUE,
              selectInput("line_theme", "Chart theme", choices = names(THEMES), selected = "White Publication"),
              checkboxInput("line_points", "Show points", value = TRUE),
              sliderInput("line_width", "Line width", min = 0.3, max = 5, value = 1.2, step = 0.1),
              sliderInput("line_point_size", "Point size", min = 1, max = 10, value = 2.5, step = 0.2),
              checkboxInput("line_panel", "Create panel by numeric variable", value = TRUE),
              sliderInput("line_panel_cols", "Panel columns", min = 1, max = 4, value = 2, step = 1),
              checkboxInput("line_share_y", "Share Y-axis across panels", value = FALSE),
              selectInput("line_legend_position", "Legend position", choices = legend_choices, selected = "Right"),
              uiOutput("line_color_ui")),
          box(width = 3, title = "Titles, Labels, and Export", status = "primary", solidHeader = TRUE,
              textInput("line_title", "Title", value = "Mean Line Chart of Questionnaire Variables"),
              textInput("line_subtitle", "Subtitle", value = "Mean values by selected category"),
              textInput("line_y_label", "Y-axis label", value = "Mean"),
              checkboxInput("line_show_values", "Show mean value labels", value = FALSE),
              sliderInput("line_value_digits", "Value label digits", 0, 5, 2, 1),
              sliderInput("line_value_size", "Value label size", 2, 8, 3, 0.2),
              sliderInput("line_label_nudge_x", "Label left/right", min = -0.50, max = 0.50, value = 0, step = 0.05),
              sliderInput("line_label_nudge_y_percent", "Label down/up (%)", min = -30, max = 30, value = 5, step = 1))
        ),
        fluidRow(
          box(width = 12, title = "Text Size and PNG Export Settings", status = "info", solidHeader = TRUE, collapsible = TRUE, collapsed = TRUE,
              fluidRow(
                column(2, sliderInput("line_title_size", "Title", 8, 34, 16, 1)),
                column(2, sliderInput("line_subtitle_size", "Subtitle", 6, 26, 11, 1)),
                column(2, sliderInput("line_axis_title_size", "Axis title", 6, 24, 11, 1)),
                column(2, sliderInput("line_axis_text_size", "Axis text", 5, 22, 9, 1)),
                column(2, sliderInput("line_panel_title_size", "Panel title", 6, 26, 11, 1)),
                column(2, sliderInput("line_x_angle", "X text angle", 0, 90, 45, 5))
              ),
              fluidRow(
                column(2, sliderInput("line_legend_title_size", "Legend title", 5, 24, 10, 1)),
                column(2, sliderInput("line_legend_text_size", "Legend text", 5, 22, 9, 1)),
                column(2, numericInput("line_png_width", "PNG width", value = 9, min = 3, max = 30, step = 0.5)),
                column(2, numericInput("line_png_height", "PNG height", value = 6, min = 3, max = 30, step = 0.5)),
                column(2, selectInput("line_png_dpi", "PNG DPI", choices = c(300, 600, 900, 1200, 1500), selected = 1200)),
                column(2, actionButton("generate_line_png", "Generate PNG", icon = icon("image"), class = "btn-success"))
              ),
              uiOutput("line_png_link"),
              downloadButton("download_line_excel", "Download line chart data to Excel"))
        ),
        fluidRow(
          box(width = 12, title = "Mean Line Chart", status = "warning", solidHeader = TRUE,
              shinycssloaders::withSpinner(plotOutput("line_plot", height = "650px")))
        ),
        fluidRow(
          box(width = 12, title = "Line Chart Data", status = "info", solidHeader = TRUE, collapsible = TRUE, collapsed = TRUE,
              shinycssloaders::withSpinner(DTOutput("line_data_table")))
        )
      ),
      
      tabPanel(
        "5. Mean Bar Chart",
        br(),
        fluidRow(
          box(width = 3, title = "Variables", status = "primary", solidHeader = TRUE,
              uiOutput("bar_category_ui"),
              uiOutput("bar_numeric_ui")),
          box(width = 3, title = "Category Labels", status = "primary", solidHeader = TRUE,
              uiOutput("bar_levels_ui")),
          box(width = 3, title = "Bar and Panel Settings", status = "primary", solidHeader = TRUE,
              selectInput("bar_theme", "Chart theme", choices = names(THEMES), selected = "White Publication"),
              sliderInput("bar_width", "Bar width", min = 0.2, max = 1.0, value = 0.75, step = 0.05),
              checkboxInput("bar_horizontal", "Horizontal bar chart", value = FALSE),
              checkboxInput("bar_panel", "Create panel by numeric variable", value = TRUE),
              sliderInput("bar_panel_cols", "Panel columns", min = 1, max = 4, value = 2, step = 1),
              selectInput("bar_legend_position", "Legend position", choices = legend_choices, selected = "Right"),
              checkboxInput("bar_show_errorbar", "Show error bar", value = FALSE),
              selectInput("bar_errorbar_type", "Error bar type", choices = c("Standard Deviation", "Standard Error", "95% Confidence Interval"), selected = "Standard Deviation"),
              sliderInput("bar_errorbar_width", "Error bar cap width", min = 0.05, max = 0.60, value = 0.20, step = 0.05),
              sliderInput("bar_errorbar_linewidth", "Error bar line width", min = 0.2, max = 2.5, value = 0.60, step = 0.10),
              textInput("bar_errorbar_color", "Error bar color", value = "#111111"),
              uiOutput("bar_color_ui")),
          box(width = 3, title = "Titles, Labels, and Export", status = "primary", solidHeader = TRUE,
              textInput("bar_title", "Title", value = "Mean Bar Chart of Questionnaire Variables"),
              textInput("bar_subtitle", "Subtitle", value = "Mean values by selected category"),
              textInput("bar_y_label", "Y-axis label", value = "Mean"),
              checkboxInput("bar_show_values", "Show mean value labels", value = TRUE),
              sliderInput("bar_value_digits", "Value label digits", 0, 5, 2, 1),
              sliderInput("bar_value_size", "Value label size", 2, 8, 3, 0.2),
              sliderInput("bar_label_hjust", "Label left/right", min = -1.0, max = 2.0, value = 0.5, step = 0.1),
              sliderInput("bar_label_vjust", "Label down/up", min = -2.0, max = 2.0, value = -0.35, step = 0.05))
        ),
        fluidRow(
          box(width = 12, title = "Text Size and PNG Export Settings", status = "info", solidHeader = TRUE, collapsible = TRUE, collapsed = TRUE,
              fluidRow(
                column(2, sliderInput("bar_title_size", "Title", 8, 34, 16, 1)),
                column(2, sliderInput("bar_subtitle_size", "Subtitle", 6, 26, 11, 1)),
                column(2, sliderInput("bar_axis_title_size", "Axis title", 6, 24, 11, 1)),
                column(2, sliderInput("bar_axis_text_size", "Axis text", 5, 22, 9, 1)),
                column(2, sliderInput("bar_panel_title_size", "Panel title", 6, 26, 11, 1)),
                column(2, sliderInput("bar_x_angle", "X text angle", 0, 90, 45, 5))
              ),
              fluidRow(
                column(2, sliderInput("bar_legend_title_size", "Legend title", 5, 24, 10, 1)),
                column(2, sliderInput("bar_legend_text_size", "Legend text", 5, 22, 9, 1)),
                column(2, numericInput("bar_png_width", "PNG width", value = 9, min = 3, max = 30, step = 0.5)),
                column(2, numericInput("bar_png_height", "PNG height", value = 6, min = 3, max = 30, step = 0.5)),
                column(2, selectInput("bar_png_dpi", "PNG DPI", choices = c(300, 600, 900, 1200, 1500), selected = 1200)),
                column(2, actionButton("generate_bar_png", "Generate PNG", icon = icon("image"), class = "btn-success"))
              ),
              uiOutput("bar_png_link"),
              downloadButton("download_bar_excel", "Download bar chart data to Excel"))
        ),
        fluidRow(
          box(width = 12, title = "Mean Bar Chart", status = "warning", solidHeader = TRUE,
              shinycssloaders::withSpinner(plotOutput("bar_plot", height = "650px")))
        ),
        fluidRow(
          box(width = 12, title = "Bar Chart Data", status = "info", solidHeader = TRUE, collapsible = TRUE, collapsed = TRUE,
              shinycssloaders::withSpinner(DTOutput("bar_data_table")))
        )
      ),
      
      tabPanel(
        "6. Correlation Matrix",
        br(),
        fluidRow(
          box(width = 4, title = "Variables", status = "primary", solidHeader = TRUE,
              uiOutput("corr_numeric_ui")),
          box(width = 4, title = "Correlation Settings", status = "primary", solidHeader = TRUE,
              selectInput("corr_method", "Correlation method", choices = c("Pearson" = "pearson", "Spearman" = "spearman"), selected = "pearson"),
              sliderInput("corr_digits", "Decimal digits", min = 0, max = 8, value = 3, step = 1),
              selectInput("corr_display_mode", "Heatmap display", choices = c("Full Matrix", "Lower Triangle", "Upper Triangle"), selected = "Full Matrix"),
              downloadButton("download_corr_excel", "Download correlation tables to Excel")),
          box(width = 4, title = "Heatmap Settings", status = "primary", solidHeader = TRUE,
              selectInput("corr_theme", "Heatmap theme", choices = names(THEMES), selected = "White Publication"),
              selectInput("corr_palette", "Correlation color palette", choices = names(CORR_PALETTES), selected = "Blue-White-Red Classic"),
              textInput("corr_title", "Title", value = "Correlation Heatmap of Questionnaire Variables"),
              checkboxInput("corr_show_values", "Show correlation values", value = TRUE),
              sliderInput("corr_value_digits", "Value digits in heatmap", 0, 5, 2, 1),
              sliderInput("corr_value_size", "Value label size", 2, 8, 3, 0.2),
              selectInput("corr_legend_position", "Legend position", choices = legend_choices, selected = "Right"))
        ),
        fluidRow(
          box(width = 12, title = "Text Size and PNG Export Settings", status = "info", solidHeader = TRUE, collapsible = TRUE, collapsed = TRUE,
              fluidRow(
                column(2, sliderInput("corr_title_size", "Title", 8, 34, 16, 1)),
                column(2, sliderInput("corr_axis_text_size", "Axis text", 5, 22, 9, 1)),
                column(2, sliderInput("corr_legend_title_size", "Legend title", 5, 24, 10, 1)),
                column(2, sliderInput("corr_legend_text_size", "Legend text", 5, 22, 9, 1)),
                column(2, sliderInput("corr_x_angle", "X text angle", 0, 90, 45, 5)),
                column(2, selectInput("corr_png_dpi", "PNG DPI", choices = c(300, 600, 900, 1200, 1500), selected = 1200))
              ),
              fluidRow(
                column(2, numericInput("corr_png_width", "PNG width", value = 8, min = 3, max = 30, step = 0.5)),
                column(2, numericInput("corr_png_height", "PNG height", value = 7, min = 3, max = 30, step = 0.5)),
                column(2, actionButton("generate_corr_png", "Generate PNG", icon = icon("image"), class = "btn-success"))
              ),
              uiOutput("corr_png_link"))
        ),
        fluidRow(
          box(width = 12, title = "Correlation Heatmap", status = "warning", solidHeader = TRUE,
              shinycssloaders::withSpinner(plotOutput("corr_heatmap", height = "650px")))
        ),
        fluidRow(
          box(width = 6, title = "Correlation Matrix", status = "info", solidHeader = TRUE,
              shinycssloaders::withSpinner(DTOutput("corr_table"))),
          box(width = 6, title = "P-value Matrix", status = "info", solidHeader = TRUE,
              shinycssloaders::withSpinner(DTOutput("corr_pvalue_table")))
        )
      ),
      
      tabPanel(
        "7. Boxplot",
        br(),
        fluidRow(
          box(width = 3, title = "Variables", status = "primary", solidHeader = TRUE,
              uiOutput("box_category_ui"),
              uiOutput("box_numeric_ui")),
          box(width = 3, title = "Category Labels", status = "primary", solidHeader = TRUE,
              uiOutput("box_levels_ui")),
          box(width = 3, title = "Boxplot Settings", status = "primary", solidHeader = TRUE,
              selectInput("box_theme", "Chart theme", choices = names(THEMES), selected = "White Publication"),
              sliderInput("box_width", "Box width", min = 0.2, max = 1.0, value = 0.65, step = 0.05),
              checkboxInput("box_show_outliers", "Show outlier points", value = TRUE),
              checkboxInput("box_add_jitter", "Add jittered points", value = FALSE),
              sliderInput("box_jitter_size", "Jitter point size", 0.5, 6, 1.8, 0.1),
              sliderInput("box_jitter_alpha", "Jitter transparency", 0.1, 1.0, 0.45, 0.05),
              checkboxInput("box_horizontal", "Horizontal boxplot", value = FALSE),
              sliderInput("box_panel_cols", "Panel columns", min = 1, max = 4, value = 2, step = 1),
              selectInput("box_legend_position", "Legend position", choices = legend_choices, selected = "None / Hide legend"),
              uiOutput("box_color_ui")),
          box(width = 3, title = "Titles and Export", status = "primary", solidHeader = TRUE,
              textInput("box_title", "Title", value = "Boxplot of Questionnaire Variables"),
              textInput("box_subtitle", "Subtitle", value = "Distribution by selected category"),
              downloadButton("download_box_excel", "Download boxplot data and outliers to Excel"))
        ),
        fluidRow(
          box(width = 12, title = "Text Size and PNG Export Settings", status = "info", solidHeader = TRUE, collapsible = TRUE, collapsed = TRUE,
              fluidRow(
                column(2, sliderInput("box_title_size", "Title", 8, 34, 16, 1)),
                column(2, sliderInput("box_subtitle_size", "Subtitle", 6, 26, 11, 1)),
                column(2, sliderInput("box_axis_title_size", "Axis title", 6, 24, 11, 1)),
                column(2, sliderInput("box_axis_text_size", "Axis text", 5, 22, 9, 1)),
                column(2, sliderInput("box_panel_title_size", "Panel title", 6, 26, 11, 1)),
                column(2, sliderInput("box_x_angle", "X text angle", 0, 90, 45, 5))
              ),
              fluidRow(
                column(2, sliderInput("box_legend_title_size", "Legend title", 5, 24, 10, 1)),
                column(2, sliderInput("box_legend_text_size", "Legend text", 5, 22, 9, 1)),
                column(2, numericInput("box_png_width", "PNG width", value = 9, min = 3, max = 30, step = 0.5)),
                column(2, numericInput("box_png_height", "PNG height", value = 6, min = 3, max = 30, step = 0.5)),
                column(2, selectInput("box_png_dpi", "PNG DPI", choices = c(300, 600, 900, 1200, 1500), selected = 1200)),
                column(2, actionButton("generate_box_png", "Generate PNG", icon = icon("image"), class = "btn-success"))
              ),
              uiOutput("box_png_link"))
        ),
        fluidRow(
          box(width = 12, title = "Boxplot", status = "warning", solidHeader = TRUE,
              shinycssloaders::withSpinner(plotOutput("box_plot", height = "650px")))
        ),
        fluidRow(
          box(width = 12, title = "Detected Outliers Based on 1.5 × IQR Rule", status = "info", solidHeader = TRUE,
              shinycssloaders::withSpinner(DTOutput("box_outlier_table")))
        )
      ),
      
      tabPanel(
        "8. Scatterplot",
        br(),
        fluidRow(
          box(width = 3, title = "Variables", status = "primary", solidHeader = TRUE,
              uiOutput("scatter_dep_ui"),
              uiOutput("scatter_indep_ui")),
          box(width = 3, title = "Grouping and Labels", status = "primary", solidHeader = TRUE,
              uiOutput("scatter_color_ui"),
              uiOutput("scatter_label_ui")),
          box(width = 3, title = "Scatterplot Settings", status = "primary", solidHeader = TRUE,
              selectInput("scatter_theme", "Chart theme", choices = names(THEMES), selected = "White Publication"),
              sliderInput("scatter_point_size", "Point size", min = 1, max = 10, value = 2.8, step = 0.2),
              sliderInput("scatter_point_alpha", "Point transparency", min = 0.1, max = 1.0, value = 0.85, step = 0.05),
              checkboxInput("scatter_reg_line", "Add linear regression line", value = TRUE),
              checkboxInput("scatter_show_labels", "Show point labels", value = FALSE),
              sliderInput("scatter_label_size", "Label size", min = 2, max = 8, value = 3, step = 0.2),
              sliderInput("scatter_panel_cols", "Panel columns", min = 1, max = 4, value = 2, step = 1),
              selectInput("scatter_legend_position", "Legend position", choices = legend_choices, selected = "Right")),
          box(width = 3, title = "Titles and Export", status = "primary", solidHeader = TRUE,
              textInput("scatter_title", "Title", value = "Scatterplot Panel of Questionnaire Variables"),
              textInput("scatter_subtitle", "Subtitle", value = "Dependent variable against selected independent variables"),
              downloadButton("download_scatter_excel", "Download scatterplot data to Excel"))
        ),
        fluidRow(
          box(width = 12, title = "Text Size and PNG Export Settings", status = "info", solidHeader = TRUE, collapsible = TRUE, collapsed = TRUE,
              fluidRow(
                column(2, sliderInput("scatter_title_size", "Title", 8, 34, 16, 1)),
                column(2, sliderInput("scatter_subtitle_size", "Subtitle", 6, 26, 11, 1)),
                column(2, sliderInput("scatter_axis_title_size", "Axis title", 6, 24, 11, 1)),
                column(2, sliderInput("scatter_axis_text_size", "Axis text", 5, 22, 9, 1)),
                column(2, sliderInput("scatter_panel_title_size", "Panel title", 6, 26, 11, 1)),
                column(2, selectInput("scatter_png_dpi", "PNG DPI", choices = c(300, 600, 900, 1200, 1500), selected = 1200))
              ),
              fluidRow(
                column(2, sliderInput("scatter_legend_title_size", "Legend title", 5, 24, 10, 1)),
                column(2, sliderInput("scatter_legend_text_size", "Legend text", 5, 22, 9, 1)),
                column(2, numericInput("scatter_png_width", "PNG width", value = 9, min = 3, max = 30, step = 0.5)),
                column(2, numericInput("scatter_png_height", "PNG height", value = 6, min = 3, max = 30, step = 0.5)),
                column(2, actionButton("generate_scatter_png", "Generate PNG", icon = icon("image"), class = "btn-success"))
              ),
              uiOutput("scatter_png_link"))
        ),
        fluidRow(
          box(width = 12, title = "Scatterplot Panel", status = "warning", solidHeader = TRUE,
              shinycssloaders::withSpinner(plotOutput("scatter_plot", height = "650px")))
        ),
        fluidRow(
          box(width = 12, title = "Scatterplot Data", status = "info", solidHeader = TRUE, collapsible = TRUE, collapsed = TRUE,
              shinycssloaders::withSpinner(DTOutput("scatter_data_table")))
        )
      )
    )
  )
)

# ============================================================
# SERVER
# ============================================================

server <- function(input, output, session) {
  
  line_png_result <- reactiveVal(NULL)
  bar_png_result <- reactiveVal(NULL)
  corr_png_result <- reactiveVal(NULL)
  box_png_result <- reactiveVal(NULL)
  scatter_png_result <- reactiveVal(NULL)
  
  current_file_path <- reactive({
    if (!is.null(input$uploaded_file)) return(input$uploaded_file$datapath)
    if (file.exists(SAMPLE_DATA_PATH)) return(SAMPLE_DATA_PATH)
    NULL
  })
  
  output$sheet_ui <- renderUI({
    path <- current_file_path()
    if (is.null(path)) {
      return(tags$p(style = "color: #b00020;", "Please upload an Excel file or place data kuesioner.xlsx in the app folder."))
    }
    sheets <- readxl::excel_sheets(path)
    selectInput("sheet_name", "Select sheet", choices = sheets, selected = sheets[1])
  })
  
  raw_data <- reactive({
    path <- current_file_path()
    validate(need(!is.null(path), "Please upload an Excel file or place data kuesioner.xlsx in the app folder."))
    sheets <- readxl::excel_sheets(path)
    sheet <- input$sheet_name
    if (is.null(sheet) || !(sheet %in% sheets)) sheet <- sheets[1]
    clean_dataframe(readxl::read_excel(path, sheet = sheet))
  })
  
  numeric_cols <- reactive({ detect_numeric_columns(raw_data(), exclude_ids = TRUE) })
  category_cols <- reactive({ detect_category_columns(raw_data()) })
  all_cols <- reactive({ names(raw_data()) })
  
  output$respondent_filter_ui <- renderUI({
    df <- raw_data()
    if (!"Responden" %in% names(df)) {
      return(tags$p("Column Responden was not found. All rows will be used."))
    }
    choices <- as.character(df$Responden)
    tagList(
      checkboxInput("use_all_respondents", "Use all respondents", value = TRUE),
      selectizeInput(
        "selected_respondents",
        "Select respondent IDs",
        choices = choices,
        selected = choices,
        multiple = TRUE,
        options = list(plugins = list("remove_button"), placeholder = "Select respondents")
      ),
      tags$p(class = "small-note", "Turn off 'Use all respondents' to analyze only selected respondents.")
    )
  })
  
  filtered_data <- reactive({
    df <- raw_data()
    if ("Responden" %in% names(df) && !isTRUE(input$use_all_respondents)) {
      selected <- input$selected_respondents
      if (is.null(selected) || length(selected) == 0) return(df[0, , drop = FALSE])
      df <- df[as.character(df$Responden) %in% as.character(selected), , drop = FALSE]
    }
    df
  })
  
  # ------------------ Shared UI helpers ------------------
  numeric_select_ui <- function(input_id, label, selected_count = 3) {
    nums <- numeric_cols()
    selected <- nums[seq_len(min(selected_count, length(nums)))]
    selectizeInput(input_id, label, choices = nums, selected = selected, multiple = TRUE,
                   options = list(plugins = list("remove_button")))
  }
  
  category_select_ui <- function(input_id, label, include_none = FALSE) {
    cats <- category_cols()
    choices <- if (include_none) c("None", cats) else cats
    selected <- if (length(choices) > 0) choices[1] else character(0)
    selectInput(input_id, label, choices = choices, selected = selected)
  }
  
  category_level_ui <- function(category_input_id, level_input_id, order_input_id, label_prefix = "Category") {
    df <- filtered_data()
    cat_var <- input[[category_input_id]]
    if (is.null(cat_var) || cat_var == "None" || !(cat_var %in% names(df))) {
      return(tags$p(class = "small-note", "Select a category variable to manage category labels and ordering."))
    }
    vals <- sorted_unique_values(df[[cat_var]])
    tagList(
      selectizeInput(
        level_input_id,
        paste(label_prefix, "labels to include"),
        choices = vals,
        selected = vals,
        multiple = TRUE,
        options = list(plugins = list("remove_button"))
      ),
      textAreaInput(
        order_input_id,
        paste("Manual order for", cat_var, "labels"),
        value = paste(vals, collapse = "\n"),
        rows = max(3, min(8, length(vals)))
      ),
      tags$p(class = "small-note", "Write one label per line. The chart and table will follow this order.")
    )
  }
  
  
  manual_color_ui <- function(input_id, groups, label = "Manual colors") {
    group_levels <- get_group_levels(groups)
    if (length(group_levels) == 0) {
      return(tags$p(class = "small-note", "Select variables or categories first to define manual colors."))
    }
    default_value <- paste(rep_len(DEFAULT_MANUAL_COLORS, length(group_levels)), collapse = "\n")
    current_value <- isolate(input[[input_id]])
    if (is.null(current_value) || length(current_value) == 0 || all(trimws(as.character(current_value)) == "")) {
      current_value <- default_value
    }
    tagList(
      tags$hr(),
      tags$b(label),
      tags$p(class = "small-note", paste("Color order:", paste(group_levels, collapse = " | "))),
      textAreaInput(
        input_id,
        label = NULL,
        value = current_value,
        rows = max(3, min(8, length(group_levels)))
      ),
      tags$p(class = "small-note", "Use one HEX color per line, for example #1F77B4. Colors follow the order above. If fewer colors are provided, default colors will be added automatically.")
    )
  }
  
  # ------------------ Data tab ------------------
  output$metric_original_rows <- renderValueBox({ valueBox(nrow(raw_data()), "Original Rows", icon = icon("database"), color = "blue") })
  output$metric_filtered_rows <- renderValueBox({ valueBox(nrow(filtered_data()), "Selected Rows", icon = icon("filter"), color = "green") })
  output$metric_numeric <- renderValueBox({ valueBox(length(numeric_cols()), "Numeric Variables", icon = icon("calculator"), color = "yellow") })
  output$metric_category <- renderValueBox({ valueBox(length(category_cols()), "Category Variables", icon = icon("tags"), color = "purple") })
  
  output$data_preview <- renderDT({
    DT::datatable(make_display_safe(filtered_data()), options = list(pageLength = 10, scrollX = TRUE), rownames = FALSE)
  })
  output$numeric_variables_text <- renderPrint({ numeric_cols() })
  output$category_variables_text <- renderPrint({ category_cols() })
  
  # ------------------ Numeric descriptive ------------------
  output$desc_numeric_ui <- renderUI({ numeric_select_ui("desc_numeric", "Select numeric variables", 3) })
  output$desc_split_ui <- renderUI({ category_select_ui("desc_split_var", "Split by category variable", include_none = TRUE) })
  output$desc_split_levels_ui <- renderUI({ category_level_ui("desc_split_var", "desc_split_levels", "desc_split_order", "Split category") })
  
  desc_table_reactive <- reactive({
    compute_numeric_descriptive(
      filtered_data(),
      input$desc_numeric,
      input$desc_digits,
      split_col = input$desc_split_var,
      selected_levels = input$desc_split_levels,
      order_text = input$desc_split_order
    )
  })
  
  output$desc_table <- renderDT({
    DT::datatable(desc_table_reactive(), options = list(pageLength = 15, scrollX = TRUE), rownames = FALSE)
  })
  
  output$download_desc_excel <- downloadHandler(
    filename = function() paste0("statcal_questionnaire_numeric_descriptive_", Sys.Date(), ".xlsx"),
    content = function(file) excel_download(file, list("Numeric Descriptive" = desc_table_reactive(), "Filtered Data" = filtered_data()))
  )
  
  # ------------------ Categorical descriptive ------------------
  output$cat_desc_var_ui <- renderUI({ category_select_ui("cat_desc_var", "Select categorical variable", include_none = FALSE) })
  output$cat_desc_levels_ui <- renderUI({ category_level_ui("cat_desc_var", "cat_desc_levels", "cat_desc_order", "Category") })
  
  cat_desc_table_reactive <- reactive({
    compute_categorical_descriptive(
      filtered_data(),
      input$cat_desc_var,
      selected_levels = input$cat_desc_levels,
      order_text = input$cat_desc_order,
      digits = input$cat_desc_digits
    )
  })
  
  output$cat_desc_table <- renderDT({
    DT::datatable(cat_desc_table_reactive(), options = list(pageLength = 15, scrollX = TRUE), rownames = FALSE)
  })
  
  output$download_cat_desc_excel <- downloadHandler(
    filename = function() paste0("statcal_questionnaire_categorical_descriptive_", Sys.Date(), ".xlsx"),
    content = function(file) excel_download(file, list("Categorical Descriptive" = cat_desc_table_reactive(), "Filtered Data" = filtered_data()))
  )
  
  # ------------------ Mean line chart ------------------
  output$line_category_ui <- renderUI({ category_select_ui("line_category", "Category variable", include_none = FALSE) })
  output$line_numeric_ui <- renderUI({ numeric_select_ui("line_numeric", "Numeric variables", 3) })
  output$line_levels_ui <- renderUI({ category_level_ui("line_category", "line_levels", "line_order", "Category") })
  output$line_color_ui <- renderUI({ manual_color_ui("line_manual_colors", input$line_numeric, "Manual line colors by numeric variable") })
  
  line_data_reactive <- reactive({
    build_mean_data(filtered_data(), input$line_category, input$line_numeric, input$line_levels, input$line_order, digits = 5)
  })
  
  line_plot_reactive <- reactive({
    create_line_plot(
      line_data_reactive(), input$line_title, input$line_subtitle, input$line_y_label,
      input$line_theme, input$line_width, input$line_point_size, input$line_points,
      input$line_show_values, input$line_value_digits, input$line_value_size,
      input$line_panel, input$line_panel_cols, input$line_share_y, input$line_legend_position,
      input$line_title_size, input$line_subtitle_size, input$line_axis_title_size,
      input$line_axis_text_size, input$line_panel_title_size, input$line_legend_title_size,
      input$line_legend_text_size, input$line_x_angle, input$line_manual_colors,
      input$line_label_nudge_x, input$line_label_nudge_y_percent
    )
  })
  
  output$line_plot <- renderPlot({ line_plot_reactive() }, res = 120)
  output$line_data_table <- renderDT({ DT::datatable(line_data_reactive(), options = list(pageLength = 15, scrollX = TRUE), rownames = FALSE) })
  
  
  observeEvent(input$generate_line_png, {
    line_png_result(export_ggplot_static_png(
      plot_function = function() line_plot_reactive(),
      prefix = "statcal_questionnaire_mean_line_chart",
      width = input$line_png_width,
      height = input$line_png_height,
      dpi = as.numeric(input$line_png_dpi),
      bg = get_theme(input$line_theme)$figure_facecolor
    ))
  })
  output$line_png_link <- renderUI({ static_export_link_ui(line_png_result(), "Download generated line chart PNG") })
  
  output$download_line_png <- downloadHandler(
    filename = function() paste0("statcal_questionnaire_mean_line_chart_", Sys.Date(), ".png"),
    content = function(file) save_plot_png(file, line_plot_reactive(), input$line_png_width, input$line_png_height, as.numeric(input$line_png_dpi), get_theme(input$line_theme)$figure_facecolor)
  )
  output$download_line_excel <- downloadHandler(
    filename = function() paste0("statcal_questionnaire_mean_line_data_", Sys.Date(), ".xlsx"),
    content = function(file) excel_download(file, list("Mean Line Data" = line_data_reactive(), "Filtered Data" = filtered_data()))
  )
  
  # ------------------ Mean bar chart ------------------
  output$bar_category_ui <- renderUI({ category_select_ui("bar_category", "Category variable", include_none = FALSE) })
  output$bar_numeric_ui <- renderUI({ numeric_select_ui("bar_numeric", "Numeric variables", 3) })
  output$bar_levels_ui <- renderUI({ category_level_ui("bar_category", "bar_levels", "bar_order", "Category") })
  output$bar_color_ui <- renderUI({ manual_color_ui("bar_manual_colors", input$bar_numeric, "Manual bar colors by numeric variable") })
  
  bar_data_reactive <- reactive({
    build_mean_data(filtered_data(), input$bar_category, input$bar_numeric, input$bar_levels, input$bar_order, digits = 5)
  })
  
  bar_plot_reactive <- reactive({
    create_bar_plot(
      bar_data_reactive(), input$bar_title, input$bar_subtitle, input$bar_y_label,
      input$bar_theme, input$bar_width, input$bar_show_values, input$bar_value_digits,
      input$bar_value_size, input$bar_panel, input$bar_panel_cols, input$bar_horizontal,
      input$bar_legend_position, input$bar_title_size, input$bar_subtitle_size,
      input$bar_axis_title_size, input$bar_axis_text_size, input$bar_panel_title_size,
      input$bar_legend_title_size, input$bar_legend_text_size, input$bar_x_angle,
      input$bar_manual_colors,
      input$bar_label_hjust, input$bar_label_vjust,
      input$bar_show_errorbar, input$bar_errorbar_type, input$bar_errorbar_width,
      input$bar_errorbar_linewidth, input$bar_errorbar_color
    )
  })
  
  output$bar_plot <- renderPlot({ bar_plot_reactive() }, res = 120)
  output$bar_data_table <- renderDT({ DT::datatable(bar_data_reactive(), options = list(pageLength = 15, scrollX = TRUE), rownames = FALSE) })
  
  
  observeEvent(input$generate_bar_png, {
    bar_png_result(export_ggplot_static_png(
      plot_function = function() bar_plot_reactive(),
      prefix = "statcal_questionnaire_mean_bar_chart",
      width = input$bar_png_width,
      height = input$bar_png_height,
      dpi = as.numeric(input$bar_png_dpi),
      bg = get_theme(input$bar_theme)$figure_facecolor
    ))
  })
  output$bar_png_link <- renderUI({ static_export_link_ui(bar_png_result(), "Download generated bar chart PNG") })
  
  output$download_bar_png <- downloadHandler(
    filename = function() paste0("statcal_questionnaire_mean_bar_chart_", Sys.Date(), ".png"),
    content = function(file) save_plot_png(file, bar_plot_reactive(), input$bar_png_width, input$bar_png_height, as.numeric(input$bar_png_dpi), get_theme(input$bar_theme)$figure_facecolor)
  )
  output$download_bar_excel <- downloadHandler(
    filename = function() paste0("statcal_questionnaire_mean_bar_data_", Sys.Date(), ".xlsx"),
    content = function(file) excel_download(file, list("Mean Bar Data" = bar_data_reactive(), "Filtered Data" = filtered_data()))
  )
  
  # ------------------ Correlation ------------------
  output$corr_numeric_ui <- renderUI({ numeric_select_ui("corr_numeric", "Select numeric variables", 3) })
  
  corr_results_reactive <- reactive({
    compute_correlation_results(filtered_data(), input$corr_numeric, input$corr_method, input$corr_digits)
  })
  
  corr_heatmap_reactive <- reactive({
    create_corr_heatmap(
      corr_results_reactive()$corr,
      input$corr_title,
      input$corr_theme,
      input$corr_palette,
      input$corr_display_mode,
      input$corr_show_values,
      input$corr_value_digits,
      input$corr_value_size,
      input$corr_legend_position,
      input$corr_title_size,
      input$corr_axis_text_size,
      input$corr_legend_title_size,
      input$corr_legend_text_size,
      input$corr_x_angle
    )
  })
  
  output$corr_heatmap <- renderPlot({ corr_heatmap_reactive() }, res = 120)
  output$corr_table <- renderDT({ DT::datatable(corr_results_reactive()$corr_table, options = list(pageLength = 10, scrollX = TRUE), rownames = FALSE) })
  output$corr_pvalue_table <- renderDT({ DT::datatable(corr_results_reactive()$pval_table, options = list(pageLength = 10, scrollX = TRUE), rownames = FALSE) })
  
  
  observeEvent(input$generate_corr_png, {
    corr_png_result(export_ggplot_static_png(
      plot_function = function() corr_heatmap_reactive(),
      prefix = "statcal_questionnaire_correlation_heatmap",
      width = input$corr_png_width,
      height = input$corr_png_height,
      dpi = as.numeric(input$corr_png_dpi),
      bg = get_theme(input$corr_theme)$figure_facecolor
    ))
  })
  output$corr_png_link <- renderUI({ static_export_link_ui(corr_png_result(), "Download generated correlation heatmap PNG") })
  
  output$download_corr_png <- downloadHandler(
    filename = function() paste0("statcal_questionnaire_correlation_heatmap_", Sys.Date(), ".png"),
    content = function(file) save_plot_png(file, corr_heatmap_reactive(), input$corr_png_width, input$corr_png_height, as.numeric(input$corr_png_dpi), get_theme(input$corr_theme)$figure_facecolor)
  )
  output$download_corr_excel <- downloadHandler(
    filename = function() paste0("statcal_questionnaire_correlation_tables_", Sys.Date(), ".xlsx"),
    content = function(file) excel_download(file, list("Correlation Matrix" = corr_results_reactive()$corr_table, "P Value Matrix" = corr_results_reactive()$pval_table, "N Matrix" = corr_results_reactive()$nobs_table, "Filtered Data" = filtered_data()))
  )
  
  # ------------------ Boxplot ------------------
  output$box_category_ui <- renderUI({ category_select_ui("box_category", "Category variable", include_none = TRUE) })
  output$box_numeric_ui <- renderUI({ numeric_select_ui("box_numeric", "Numeric variables", 3) })
  output$box_levels_ui <- renderUI({ category_level_ui("box_category", "box_levels", "box_order", "Category") })
  output$box_color_ui <- renderUI({
    df <- filtered_data()
    cat_var <- input$box_category
    if (is.null(cat_var) || cat_var == "None" || !(cat_var %in% names(df))) {
      groups <- "All Respondents"
    } else {
      groups <- sorted_unique_values(df[[cat_var]])
      if (!is.null(input$box_levels) && length(input$box_levels) > 0) {
        groups <- groups[groups %in% as.character(input$box_levels)]
      }
      groups <- parse_manual_order(input$box_order, groups)
    }
    manual_color_ui("box_manual_colors", groups, "Manual boxplot colors by category")
  })
  
  box_data_reactive <- reactive({
    build_box_data(filtered_data(), input$box_category, input$box_numeric, input$box_levels, input$box_order)
  })
  box_outliers_reactive <- reactive({ compute_box_outliers(box_data_reactive(), digits = 3) })
  
  box_plot_reactive <- reactive({
    create_box_plot(
      box_data_reactive(), input$box_title, input$box_subtitle, input$box_theme,
      input$box_width, input$box_show_outliers, input$box_add_jitter,
      input$box_jitter_size, input$box_jitter_alpha, input$box_panel_cols,
      input$box_horizontal, input$box_legend_position, input$box_title_size,
      input$box_subtitle_size, input$box_axis_title_size, input$box_axis_text_size,
      input$box_panel_title_size, input$box_legend_title_size, input$box_legend_text_size,
      input$box_x_angle, input$box_manual_colors
    )
  })
  
  output$box_plot <- renderPlot({ box_plot_reactive() }, res = 120)
  output$box_outlier_table <- renderDT({ DT::datatable(box_outliers_reactive(), options = list(pageLength = 15, scrollX = TRUE), rownames = FALSE) })
  
  
  observeEvent(input$generate_box_png, {
    box_png_result(export_ggplot_static_png(
      plot_function = function() box_plot_reactive(),
      prefix = "statcal_questionnaire_boxplot",
      width = input$box_png_width,
      height = input$box_png_height,
      dpi = as.numeric(input$box_png_dpi),
      bg = get_theme(input$box_theme)$figure_facecolor
    ))
  })
  output$box_png_link <- renderUI({ static_export_link_ui(box_png_result(), "Download generated boxplot PNG") })
  
  output$download_box_png <- downloadHandler(
    filename = function() paste0("statcal_questionnaire_boxplot_", Sys.Date(), ".png"),
    content = function(file) save_plot_png(file, box_plot_reactive(), input$box_png_width, input$box_png_height, as.numeric(input$box_png_dpi), get_theme(input$box_theme)$figure_facecolor)
  )
  output$download_box_excel <- downloadHandler(
    filename = function() paste0("statcal_questionnaire_boxplot_data_", Sys.Date(), ".xlsx"),
    content = function(file) excel_download(file, list("Boxplot Data" = box_data_reactive(), "Outliers" = box_outliers_reactive(), "Filtered Data" = filtered_data()))
  )
  
  # ------------------ Scatterplot ------------------
  output$scatter_dep_ui <- renderUI({
    nums <- numeric_cols()
    selectInput("scatter_dep", "Dependent variable", choices = nums, selected = if (length(nums) > 0) tail(nums, 1) else character(0))
  })
  output$scatter_indep_ui <- renderUI({
    nums <- numeric_cols()
    dep <- input$scatter_dep
    choices <- setdiff(nums, dep)
    selected <- choices[seq_len(min(2, length(choices)))]
    selectizeInput("scatter_indep", "Independent variables", choices = choices, selected = selected, multiple = TRUE,
                   options = list(plugins = list("remove_button")))
  })
  output$scatter_color_ui <- renderUI({ category_select_ui("scatter_color", "Color by category", include_none = TRUE) })
  output$scatter_label_ui <- renderUI({
    choices <- c("None", all_cols())
    selected <- if ("Responden" %in% choices) "Responden" else "None"
    selectInput("scatter_label", "Point label variable", choices = choices, selected = selected)
  })
  
  scatter_data_reactive <- reactive({
    build_scatter_data(filtered_data(), input$scatter_dep, input$scatter_indep, input$scatter_color, input$scatter_label)
  })
  
  scatter_plot_reactive <- reactive({
    create_scatter_plot(
      scatter_data_reactive(), input$scatter_dep, input$scatter_title, input$scatter_subtitle,
      input$scatter_theme, input$scatter_point_size, input$scatter_point_alpha,
      input$scatter_reg_line, input$scatter_show_labels, input$scatter_label_size,
      input$scatter_panel_cols, input$scatter_legend_position, input$scatter_title_size,
      input$scatter_subtitle_size, input$scatter_axis_title_size, input$scatter_axis_text_size,
      input$scatter_panel_title_size, input$scatter_legend_title_size, input$scatter_legend_text_size
    )
  })
  
  output$scatter_plot <- renderPlot({ scatter_plot_reactive() }, res = 120)
  output$scatter_data_table <- renderDT({ DT::datatable(scatter_data_reactive(), options = list(pageLength = 15, scrollX = TRUE), rownames = FALSE) })
  
  
  observeEvent(input$generate_scatter_png, {
    scatter_png_result(export_ggplot_static_png(
      plot_function = function() scatter_plot_reactive(),
      prefix = "statcal_questionnaire_scatterplot",
      width = input$scatter_png_width,
      height = input$scatter_png_height,
      dpi = as.numeric(input$scatter_png_dpi),
      bg = get_theme(input$scatter_theme)$figure_facecolor
    ))
  })
  output$scatter_png_link <- renderUI({ static_export_link_ui(scatter_png_result(), "Download generated scatterplot PNG") })
  
  output$download_scatter_png <- downloadHandler(
    filename = function() paste0("statcal_questionnaire_scatterplot_", Sys.Date(), ".png"),
    content = function(file) save_plot_png(file, scatter_plot_reactive(), input$scatter_png_width, input$scatter_png_height, as.numeric(input$scatter_png_dpi), get_theme(input$scatter_theme)$figure_facecolor)
  )
  output$download_scatter_excel <- downloadHandler(
    filename = function() paste0("statcal_questionnaire_scatterplot_data_", Sys.Date(), ".xlsx"),
    content = function(file) excel_download(file, list("Scatterplot Data" = scatter_data_reactive(), "Filtered Data" = filtered_data()))
  )
}

shinyApp(ui = ui, server = server)
