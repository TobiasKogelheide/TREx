# trex_bridge.R
# Local R bridge for the T-REx Excel-DNA add-in.
# Version 19.2: richer Excel callbacks, table callbacks, sheet context, output options and replaceable plots.
#
# Usage in R:
#   source("r\\trex_bridge.R")
#   start_trex_bridge()
#
# The bridge binds to 127.0.0.1 by default and evaluates all code in .GlobalEnv.

install_if_missing <- function(pkgs) {
  missing <- pkgs[!vapply(pkgs, requireNamespace, logical(1), quietly = TRUE)]
  if (length(missing)) {
    install.packages(missing)
  }
}

install_if_missing(c("httpuv", "jsonlite"))

library(httpuv)
library(jsonlite)

# Names that existed before this bridge file was sourced.
# Used after all bridge helpers are defined to hide only T-REx internals
# from the Environment pane while leaving user-created functions visible.
.trex_source_existing_names <- ls(envir = .GlobalEnv, all.names = TRUE)

.trex_state <- new.env(parent = emptyenv())
.trex_state$execution_counter <- 0L
.trex_state$last_r_error <- ""
.trex_state$last_error_type <- ""
.trex_state$calculation_mode <- "automatic"
.trex_state$shutdown_requested <- FALSE
.trex_state$project_dir <- normalizePath(getwd(), winslash = "/", mustWork = FALSE)
.trex_state$startup_script <- "trex_startup.R"
.trex_state$startup_status <- "not_checked"
.trex_state$bridge_version <- "v19.2"
.trex_state$plot_counter <- 0L
.trex_state$last_plot_file <- ""
.trex_state$console_log <- character()
.trex_state$console_log_counter <- 0L
.trex_state$console_log_max_lines <- 5000L
.trex_state$excel_actions <- list()
.trex_state$r_history <- list()
.trex_state$r_history_max <- 1000L
.trex_state$audit_counter <- 0L
.trex_state$execution_log <- list()
.trex_state$execution_log_max <- 1000L
.trex_state$object_dependencies <- new.env(parent = emptyenv())
.trex_state$object_versions <- new.env(parent = emptyenv())
.trex_state$diagnostic_mode <- FALSE

# ---- JSON / HTTP helpers ----------------------------------------------------

json_response <- function(x, status = 200L) {
  list(
    status = status,
    headers = list("Content-Type" = "application/json; charset=utf-8"),
    body = jsonlite::toJSON(
      x,
      auto_unbox = TRUE,
      null = "null",
      na = "null"
    )
  )
}

read_json_body <- function(req) {
  raw <- req$rook.input$read()
  if (length(raw) == 0L) {
    return(list())
  }

  txt <- rawToChar(raw)
  if (!nzchar(txt)) {
    return(list())
  }

  jsonlite::fromJSON(txt, simplifyVector = FALSE)
}

set_last_r_error <- function(message = "", type = "") {
  .trex_state$last_r_error <- if (is.null(message)) "" else as.character(message)
  .trex_state$last_error_type <- if (is.null(type)) "" else as.character(type)
  invisible(NULL)
}

clear_last_r_error <- function() {
  set_last_r_error("", "")
}

error_response <- function(message, type = "runtime", execution_id = NULL) {
  set_last_r_error(message, type)
  out <- list(
    ok = FALSE,
    error = as.character(message),
    error_type = as.character(type)
  )
  if (!is.null(execution_id)) {
    out$execution_id <- execution_id
  }
  json_response(out)
}

strip_console_prompts <- function(code) {
  if (is.null(code)) return(code)
  lines <- strsplit(as.character(code), "\r?\n", perl = TRUE)[[1]]
  # R string literals require regex backslashes to be escaped. These patterns
  # remove prompts accidentally copied from console history before parse().
  lines <- sub("^\\s*>\\s?", "", lines, perl = TRUE)
  lines <- sub("^\\s*\\+\\s+", "", lines, perl = TRUE)
  paste(lines, collapse = "\n")
}

append_console_log <- function(lines) {
  if (is.null(lines) || !length(lines)) return(invisible(NULL))
  lines <- as.character(lines)
  .trex_state$console_log <- c(.trex_state$console_log, lines)
  max_lines <- .trex_state$console_log_max_lines
  if (length(.trex_state$console_log) > max_lines) {
    .trex_state$console_log <- tail(.trex_state$console_log, max_lines)
  }
  .trex_state$console_log_counter <- .trex_state$console_log_counter + 1L
  invisible(NULL)
}

console_event_lines <- function(label, execution_id, code, output = character(), error = NULL) {
  code_lines <- strsplit(as.character(code), "\r?\n", perl = TRUE)[[1]]
  prompt_lines <- paste0("> ", code_lines)
  id_text <- if (length(execution_id) == 1L && !is.na(execution_id)) paste0(" ", execution_id) else ""
  lines <- c(paste0("# ", label, id_text), prompt_lines)
  if (length(output)) lines <- c(lines, as.character(output))
  if (!is.null(error) && nzchar(as.character(error))) lines <- c(lines, paste0("Error: ", error))
  lines
}

append_r_history <- function(source, code) {
  if (is.null(code) || !nzchar(as.character(code))) return(invisible(NULL))
  code <- strip_console_prompts(code)
  entry <- list(
    timestamp = format(Sys.time(), "%Y-%m-%d %H:%M:%S"),
    source = as.character(source),
    code = as.character(code)
  )
  .trex_state$r_history <- c(.trex_state$r_history, list(entry))
  max_entries <- .trex_state$r_history_max
  if (length(.trex_state$r_history) > max_entries) {
    .trex_state$r_history <- tail(.trex_state$r_history, max_entries)
  }
  invisible(NULL)
}

r_history_rows <- function() {
  rows <- list(list("timestamp", "source", "code"))
  if (length(.trex_state$r_history)) {
    for (entry in .trex_state$r_history) {
      rows <- c(rows, list(list(entry$timestamp, entry$source, entry$code)))
    }
  }
  rows
}

clear_r_history <- function() {
  .trex_state$r_history <- list()
  invisible(NULL)
}

normalize_mode <- function(mode) {
  if (is.null(mode) || !nzchar(mode)) return(NA_character_)
  m <- tolower(trimws(as.character(mode)))
  if (m %in% c("automatic", "auto", "a")) return("automatic")
  if (m %in% c("manual", "staged", "stage", "m")) return("manual")
  NA_character_
}

set_calculation_mode <- function(mode) {
  normalized <- normalize_mode(mode)
  if (is.na(normalized)) return(FALSE)
  .trex_state$calculation_mode <- normalized
  TRUE
}

# ---- Project directory helpers ---------------------------------------------

normalize_project_path <- function(path) {
  if (is.null(path) || !nzchar(path)) return(NA_character_)
  normalizePath(path.expand(as.character(path)), winslash = "/", mustWork = FALSE)
}

ensure_project_dirs <- function(project_dir, create = TRUE) {
  p <- normalize_project_path(project_dir)
  if (is.na(p)) stop("Project directory is empty")

  if (!dir.exists(p)) {
    if (isTRUE(create)) {
      dir.create(p, recursive = TRUE, showWarnings = FALSE)
    } else {
      stop("Project directory does not exist: ", p)
    }
  }

  subdirs <- c("data", "output", "plots", "scripts", "cache")
  for (d in subdirs) {
    dir.create(file.path(p, d), recursive = TRUE, showWarnings = FALSE)
  }

  normalizePath(p, winslash = "/", mustWork = TRUE)
}

source_project_startup <- function(project_dir, source_startup = TRUE) {
  startup <- file.path(project_dir, .trex_state$startup_script)

  if (!file.exists(startup)) {
    .trex_state$startup_status <- "missing"
    return("missing")
  }

  if (!isTRUE(source_startup)) {
    .trex_state$startup_status <- "exists_not_sourced"
    return("exists_not_sourced")
  }

  tryCatch(
    {
      source(startup, local = .GlobalEnv, echo = TRUE)
      .trex_state$startup_status <- "sourced"
      "sourced"
    },
    error = function(e) {
      .trex_state$startup_status <- paste0("error: ", conditionMessage(e))
      stop(conditionMessage(e))
    }
  )
}

set_project_dir <- function(project_dir, create = TRUE, source_startup = TRUE) {
  p <- ensure_project_dirs(project_dir, create = create)
  oldwd <- getwd()
  setwd(p)
  .trex_state$project_dir <- p

  startup_status <- tryCatch(
    source_project_startup(p, source_startup = source_startup),
    error = function(e) {
      setwd(oldwd)
      .trex_state$project_dir <- normalizePath(oldwd, winslash = "/", mustWork = TRUE)
      stop(e)
    }
  )

  list(project_dir = p, startup_status = startup_status)
}

project_status <- function() {
  project_dir <- normalize_project_path(.trex_state$project_dir)
  startup <- file.path(project_dir, .trex_state$startup_script)
  renv_dir <- file.path(project_dir, "renv")

  list(
    project_dir = project_dir,
    working_directory = normalizePath(getwd(), winslash = "/", mustWork = TRUE),
    startup_script = startup,
    startup_script_exists = file.exists(startup),
    startup_status = .trex_state$startup_status,
    renv_exists = dir.exists(renv_dir)
  )
}



# ---- Plot and object-browser helpers ----------------------------------------

plots_dir <- function() {
  p <- file.path(.trex_state$project_dir, "plots")
  dir.create(p, recursive = TRUE, showWarnings = FALSE)
  normalizePath(p, winslash = "/", mustWork = TRUE)
}

opt_num <- function(options, name, default) {
  if (is.null(options) || is.null(options[[name]])) return(default)
  x <- suppressWarnings(as.numeric(options[[name]]))
  if (length(x) != 1L || is.na(x) || x <= 0) return(default)
  x
}

plot_status <- function() {
  last <- .trex_state$last_plot_file
  list(
    plots_dir = plots_dir(),
    last_plot_file = last,
    last_plot_exists = nzchar(last) && file.exists(last),
    plot_counter = .trex_state$plot_counter
  )
}

plot_gallery_rows <- function() {
  dir <- plots_dir()
  files <- list.files(dir, pattern = "\\.png$", full.names = TRUE)
  if (length(files)) {
    info <- file.info(files)
    ord <- order(info$mtime, decreasing = FALSE)
    files <- normalizePath(files[ord], winslash = "/", mustWork = FALSE)
    info <- info[ord, , drop = FALSE]
  }

  rows <- list(list("index", "file", "path", "modified", "size"))
  if (length(files)) {
    for (i in seq_along(files)) {
      rows <- c(rows, list(list(
        as.character(i),
        basename(files[[i]]),
        files[[i]],
        format(info$mtime[[i]], "%Y-%m-%d %H:%M:%S"),
        format(info$size[[i]], big.mark = ",", scientific = FALSE)
      )))
    }
  }
  rows
}

make_plot_file <- function(format = "png") {
  fmt <- tolower(as.character(format))
  if (!fmt %in% c("png")) fmt <- "png"
  .trex_state$plot_counter <- .trex_state$plot_counter + 1L
  file.path(
    plots_dir(),
    sprintf(
      "plot_%s_%04d.%s",
      format(Sys.time(), "%Y%m%d_%H%M%S"),
      .trex_state$plot_counter,
      fmt
    )
  )
}

save_plot_expr <- function(expr, options = list()) {
  if (is.null(expr) || !nzchar(expr)) {
    return(structure(list(ok = FALSE, error = "Empty plot expression", error_type = "empty_expr"), class = "trex_plot_error"))
  }

  parsed <- parse_code(expr)
  if (!parsed$ok) {
    structure(list(ok = FALSE, error = parsed$error, error_type = "parse"), class = "trex_plot_error")
  } else {
    width <- as.integer(opt_num(options, "width", 1200))
    height <- as.integer(opt_num(options, "height", 800))
    res <- as.integer(opt_num(options, "res", 150))
    format <- if (is.null(options$format)) "png" else as.character(options$format)
    file <- make_plot_file(format)

    dev_opened <- FALSE
    result <- tryCatch(
      {
        grDevices::png(filename = file, width = width, height = height, res = res)
        dev_opened <- TRUE
        for (e in parsed$exprs) {
          eval(e, envir = .GlobalEnv)
        }
        grDevices::dev.off()
        dev_opened <- FALSE
        .trex_state$last_plot_file <- normalizePath(file, winslash = "/", mustWork = TRUE)
        list(ok = TRUE, file = .trex_state$last_plot_file, width = width, height = height, res = res, format = "png")
      },
      error = function(e) {
        if (isTRUE(dev_opened)) {
          try(grDevices::dev.off(), silent = TRUE)
        }
        structure(list(ok = FALSE, error = conditionMessage(e), error_type = "runtime"), class = "trex_plot_error")
      }
    )

    result
  }
}

is_trex_internal_name <- function(nm) {
  if (identical(nm, ".trex_state")) return(TRUE)
  if (startsWith(nm, ".trex_")) return(TRUE)
  if (startsWith(nm, "trex_")) return(TRUE)

  registered <- tryCatch(
    {
      if (exists("internal_object_names", envir = .trex_state, inherits = FALSE)) {
        get("internal_object_names", envir = .trex_state, inherits = FALSE)
      } else {
        character()
      }
    },
    error = function(e) character()
  )

  if (nm %in% registered) return(TRUE)

  nm %in% c(
    "install_if_missing", "start_trex_bridge",
    "EXCEL_GET", "EXCEL_PUT", "EXCEL_PLOT",
    "EXCEL_TABLE_GET", "EXCEL_TABLE_PUT"
  )
}

is_trex_internal_object <- function(nm, obj = NULL) {
  if (is_trex_internal_name(nm)) return(TRUE)
  FALSE
}

object_browser_rows <- function(include_functions = TRUE, include_internal = FALSE) {
  nms <- sort(ls(envir = .GlobalEnv, all.names = FALSE))
  rows <- list(list("name", "class", "typeof", "dim", "length"))

  for (nm in nms) {
    if (!isTRUE(include_internal) && is_trex_internal_name(nm)) {
      next
    }

    obj <- get(nm, envir = .GlobalEnv)

    if (!isTRUE(include_internal) && is_trex_internal_object(nm, obj)) {
      next
    }

    if (!isTRUE(include_functions) && is.function(obj)) {
      next
    }

    dim_txt <- if (is.null(dim(obj))) "" else paste(dim(obj), collapse = " x ")
    class_txt <- paste(class(obj), collapse = " / ")
    type_txt <- typeof(obj)
    len_txt <- as.character(length(obj))
    rows <- c(rows, list(list(nm, class_txt, type_txt, dim_txt, len_txt)))
  }

  rows
}

object_preview_text <- function(name, action = "head") {
  nm <- as.character(name)
  action <- tolower(trimws(as.character(action)))
  if (!nzchar(nm)) return(list(ok = FALSE, error = "Empty object name", error_type = "empty_expr"))
  if (!exists(nm, envir = .GlobalEnv, inherits = FALSE)) {
    return(list(ok = TRUE, name = nm, action = action, text = paste0("Object not found: ", nm)))
  }

  obj <- get(nm, envir = .GlobalEnv)
  title <- paste0("# ", nm, "  [", paste(class(obj), collapse = " / "), "]")
  txt <- tryCatch({
    if (action %in% c("summary", "summ")) {
      capture.output(summary(obj))
    } else if (action %in% c("structure", "str")) {
      capture.output(str(obj))
    } else if (action %in% c("tail")) {
      capture.output(utils::tail(obj, 20L))
    } else if (action %in% c("full", "view", "print")) {
      capture.output(print(obj, max = 1000L))
    } else {
      # default: compact preview similar to RStudio's data/object glance
      if (is.data.frame(obj) || is.matrix(obj)) {
        capture.output(utils::head(obj, 20L))
      } else {
        capture.output(print(utils::head(obj, 20L)))
      }
    }
  }, error = function(e) paste("Error previewing object:", conditionMessage(e)))

  list(ok = TRUE, name = nm, action = action, text = paste(c(title, txt), collapse = "\n"))
}

reset_user_workspace <- function() {
  nms <- ls(envir = .GlobalEnv, all.names = FALSE)
  to_remove <- character()
  for (nm in nms) {
    obj <- get(nm, envir = .GlobalEnv)
    if (!is_trex_internal_object(nm, obj)) to_remove <- c(to_remove, nm)
  }
  if (length(to_remove)) rm(list = to_remove, envir = .GlobalEnv)
  clear_dependency_history()
  clear_r_history()
  .trex_state$last_plot_file <- ""
  list(ok = TRUE, removed = paste(to_remove, collapse = ", "), removed_count = length(to_remove))
}


clean_help_text <- function(text) {
  if (is.null(text)) return("")
  text <- as.character(text)
  # Rd2txt uses terminal overstrike sequences for bold/underline, such as
  # _<backspace>F or F<backspace>F. Plain WinForms text boxes display
  # those control characters literally, so strip them before returning help.
  bs <- "\b"
  text <- gsub(paste0("_", bs), "", text, fixed = TRUE)
  text <- gsub(paste0("(.)", bs, "\\1"), "\\1", text, perl = TRUE)
  text <- gsub(bs, "", text, fixed = TRUE)
  text
}

help_topic_text <- function(topic) {
  if (is.null(topic)) topic <- ""
  topic <- trimws(as.character(topic))
  if (!nzchar(topic)) {
    return(list(ok = FALSE, error = "Empty help topic", error_type = "empty_expr"))
  }

  topic <- sub("^\\?+", "", topic)
  topic <- sub("\\?+$", "", topic)
  topic <- gsub("^[\"']|[\"']$", "", topic)
  topic <- trimws(topic)

  out <- tryCatch(
    {
      help_obj <- utils::help(topic)
      if (length(help_obj) == 0L) {
        return(list(ok = TRUE, topic = topic, text = paste0("No R help page found for: ", topic)))
      }

      rd <- utils:::.getHelpFile(help_obj)
      text <- paste(capture.output(tools::Rd2txt(rd)), collapse = "\n")
      text <- clean_help_text(text)
      list(ok = TRUE, topic = topic, text = text)
    },
    error = function(e) {
      list(ok = FALSE, error = conditionMessage(e), error_type = "runtime")
    }
  )

  out
}

# ---- Dependency / audit helpers --------------------------------------------

diagnostic_mode_enabled <- function() {
  isTRUE(.trex_state$diagnostic_mode)
}

set_diagnostic_mode <- function(value) {
  if (is.logical(value)) {
    .trex_state$diagnostic_mode <- isTRUE(value)
  } else if (is.numeric(value)) {
    .trex_state$diagnostic_mode <- !identical(as.numeric(value), 0)
  } else if (is.character(value)) {
    .trex_state$diagnostic_mode <- tolower(trimws(value[[1]])) %in% c("true", "t", "yes", "y", "1", "on", "diagnostic")
  } else {
    .trex_state$diagnostic_mode <- FALSE
  }
  invisible(.trex_state$diagnostic_mode)
}

user_object_names <- function(include_functions = TRUE) {
  nms <- sort(ls(envir = .GlobalEnv, all.names = FALSE))
  keep <- vapply(nms, function(nm) {
    if (is_trex_internal_name(nm)) return(FALSE)
    obj <- get(nm, envir = .GlobalEnv)
    if (!isTRUE(include_functions) && is.function(obj)) return(FALSE)
    !is_trex_internal_object(nm, obj)
  }, logical(1))
  nms[keep]
}

object_meta <- function(nm, include_size = diagnostic_mode_enabled()) {
  if (!exists(nm, envir = .GlobalEnv, inherits = FALSE)) {
    return(list(name = nm, exists = FALSE))
  }

  obj <- get(nm, envir = .GlobalEnv)
  dim_txt <- if (is.null(dim(obj))) "" else paste(dim(obj), collapse = " x ")
  size_txt <- ""
  size_num <- ""

  if (isTRUE(include_size)) {
    size_obj <- utils::object.size(obj)
    size_txt <- format(size_obj, units = "auto")
    size_num <- as.character(as.numeric(size_obj))
  }

  list(
    name = nm,
    exists = TRUE,
    class = paste(class(obj), collapse = " / "),
    typeof = typeof(obj),
    dim = dim_txt,
    length = as.character(length(obj)),
    size = size_txt,
    signature = paste(paste(class(obj), collapse = "/"), typeof(obj), dim_txt, length(obj), size_num, sep = "|")
  )
}

snapshot_objects <- function(include_size = diagnostic_mode_enabled()) {
  nms <- user_object_names()
  stats <- lapply(nms, object_meta, include_size = include_size)
  names(stats) <- nms
  stats
}

snapshot_named_objects <- function(nms, include_size = FALSE) {
  nms <- unique(as.character(nms))
  nms <- nms[nzchar(nms)]
  stats <- lapply(nms, object_meta, include_size = include_size)
  names(stats) <- nms
  stats
}

execution_before_snapshot <- function() {
  if (diagnostic_mode_enabled()) snapshot_objects(include_size = TRUE) else list()
}

execution_after_snapshot <- function() {
  if (diagnostic_mode_enabled()) snapshot_objects(include_size = TRUE) else NULL
}

assignment_root <- function(expr) {
  if (is.symbol(expr)) return(as.character(expr))
  if (is.call(expr)) {
    op <- as.character(expr[[1]])
    if (op %in% c("$", "[", "[[", "@")) return(assignment_root(expr[[2]]))
  }
  character()
}

detect_assigned_objects <- function(code) {
  exprs <- tryCatch(parse(text = code), error = function(e) NULL)
  if (is.null(exprs)) return(character())
  out <- character()

  walk <- function(expr) {
    if (is.call(expr)) {
      op <- as.character(expr[[1]])
      if (op %in% c("<-", "<<-")) {
        out <<- c(out, assignment_root(expr[[2]]))
      } else if (identical(op, "assign") && length(expr) >= 2L) {
        nm <- tryCatch(eval(expr[[2]], envir = .GlobalEnv), error = function(e) NA_character_)
        if (is.character(nm) && length(nm) >= 1L && nzchar(nm[[1]])) out <<- c(out, nm[[1]])
      }
      for (i in seq_along(expr)[-1]) walk(expr[[i]])
    }
  }

  for (expr in exprs) walk(expr)
  unique(out[nzchar(out)])
}

detect_literal_object_reads <- function(expr) {
  out <- character()
  walk <- function(x) {
    if (is.call(x)) {
      op <- as.character(x[[1]])
      if (op %in% c("get", "exists") && length(x) >= 2L && is.character(x[[2]])) {
        nm <- as.character(x[[2]])[[1]]
        if (nzchar(nm)) out <<- c(out, nm)
      }
      for (i in seq_along(x)[-1]) walk(x[[i]])
    }
  }
  walk(expr)
  unique(out[nzchar(out)])
}

detect_read_objects <- function(code, assigned = character()) {
  exprs <- tryCatch(parse(text = code), error = function(e) NULL)
  if (is.null(exprs)) return(character())
  symbols <- unique(all.names(exprs, functions = FALSE, unique = TRUE))
  literal_reads <- unique(unlist(lapply(as.list(exprs), detect_literal_object_reads), use.names = FALSE))
  nms <- user_object_names()
  setdiff(unique(c(intersect(symbols, nms), intersect(literal_reads, nms))), assigned)
}

join_names <- function(x) {
  x <- unique(as.character(x))
  x <- x[nzchar(x)]
  if (!length(x)) "" else paste(x, collapse = ", ")
}

compare_snapshots <- function(before, after, assigned = character()) {
  before_names <- names(before)
  after_names <- names(after)
  created <- setdiff(after_names, before_names)
  removed <- setdiff(before_names, after_names)
  common <- intersect(before_names, after_names)
  modified <- common[vapply(common, function(nm) {
    !identical(before[[nm]]$signature, after[[nm]]$signature)
  }, logical(1))]
  assigned_existing <- intersect(assigned, after_names)
  changed <- unique(c(created, modified, assigned_existing))
  list(created = created, modified = unique(c(modified, setdiff(assigned_existing, created))), removed = removed, changed = changed)
}

short_code <- function(code, max_chars = 250L) {
  x <- gsub("\\s+", " ", as.character(code), perl = TRUE)
  x <- trimws(x)
  if (nchar(x) > max_chars) paste0(substr(x, 1L, max_chars - 3L), "...") else x
}

object_version <- function(nm) {
  key <- as.character(nm)
  if (exists(key, envir = .trex_state$object_versions, inherits = FALSE)) {
    as.integer(get(key, envir = .trex_state$object_versions))
  } else {
    0L
  }
}

increment_object_version <- function(nm) {
  key <- as.character(nm)
  v <- object_version(key) + 1L
  assign(key, v, envir = .trex_state$object_versions)
  v
}

named_object_versions <- function(nms) {
  nms <- unique(as.character(nms))
  nms <- nms[nzchar(nms)]
  out <- as.list(vapply(nms, object_version, integer(1)))
  names(out) <- nms
  out
}

update_object_dependency <- function(nm, meta, audit_id, event, relation) {
  key <- nm
  old <- if (exists(key, envir = .trex_state$object_dependencies, inherits = FALSE)) {
    get(key, envir = .trex_state$object_dependencies)
  } else {
    list(name = nm, version = "0", class = "", typeof = "", dim = "", length = "", size = "", last_read = "", last_changed = "", last_source = "", last_status = "", last_code = "")
  }

  if (!is.null(meta) && isTRUE(meta$exists)) {
    old$class <- meta$class
    old$typeof <- meta$typeof
    old$dim <- meta$dim
    old$length <- meta$length
    old$size <- meta$size
  }

  if (identical(relation, "read")) old$last_read <- as.character(audit_id)
  if (identical(relation, "changed")) {
    old$last_changed <- as.character(audit_id)
    old$version <- as.character(object_version(nm))
  }
  old$last_source <- event$source
  old$last_status <- event$status
  old$last_code <- event$code
  assign(key, old, envir = .trex_state$object_dependencies)
}

record_dependency_event <- function(source, code, status, before = NULL, after = NULL, assigned = character(), read_objects = NULL, error = "", execution_id = NA_integer_, elapsed_ms = NA_real_) {
  if (is.null(read_objects)) read_objects <- detect_read_objects(code, assigned = assigned)

  diagnostic <- diagnostic_mode_enabled()
  assigned <- unique(as.character(assigned))
  assigned <- assigned[nzchar(assigned)]
  read_objects <- unique(as.character(read_objects))
  read_objects <- read_objects[nzchar(read_objects)]

  if (diagnostic) {
    if (is.null(before)) before <- list()
    if (is.null(after)) after <- snapshot_objects(include_size = TRUE)
    diff <- compare_snapshots(before, after, assigned = assigned)
  } else {
    tracked_names <- unique(c(assigned, read_objects))
    after <- snapshot_named_objects(tracked_names, include_size = FALSE)
    after_existing <- names(after)[vapply(after, function(x) isTRUE(x$exists), logical(1))]
    assigned_existing <- intersect(assigned, after_existing)
    assigned_removed <- setdiff(assigned, after_existing)
    created <- assigned_existing[!vapply(assigned_existing, function(nm) exists(nm, envir = .trex_state$object_dependencies, inherits = FALSE), logical(1))]
    diff <- list(
      created = created,
      modified = setdiff(assigned_existing, created),
      removed = assigned_removed,
      changed = assigned_existing
    )
  }

  .trex_state$audit_counter <- .trex_state$audit_counter + 1L
  audit_id <- .trex_state$audit_counter

  changed_objects <- unique(c(diff$changed, diff$removed))
  for (nm in changed_objects) increment_object_version(nm)

  event <- list(
    audit_id = audit_id,
    timestamp = format(Sys.time(), "%Y-%m-%d %H:%M:%S"),
    execution_id = if (length(execution_id) == 1L && !is.na(execution_id)) as.character(execution_id) else "",
    source = source,
    status = status,
    tracking = if (diagnostic) "diagnostic" else "standard",
    reads = join_names(read_objects),
    assigned = join_names(assigned),
    created = join_names(diff$created),
    modified = join_names(diff$modified),
    removed = join_names(diff$removed),
    changed_objects = changed_objects,
    read_objects = unique(as.character(read_objects)),
    object_versions = named_object_versions(unique(c(read_objects, changed_objects))),
    elapsed_ms = if (is.na(elapsed_ms)) "" else sprintf("%.0f", elapsed_ms),
    error = if (is.null(error)) "" else as.character(error),
    code = short_code(code)
  )

  .trex_state$execution_log <- c(.trex_state$execution_log, list(event))
  if (length(.trex_state$execution_log) > .trex_state$execution_log_max) {
    .trex_state$execution_log <- tail(.trex_state$execution_log, .trex_state$execution_log_max)
  }

  for (nm in read_objects) update_object_dependency(nm, after[[nm]], audit_id, event, "read")
  for (nm in changed_objects) update_object_dependency(nm, after[[nm]], audit_id, event, "changed")

  event
}

execution_log_rows <- function(max_rows = 200L) {
  rows <- list(list("audit_id", "timestamp", "execution_id", "source", "status", "tracking", "reads", "assigned", "created", "modified", "removed", "elapsed_ms", "error", "code"))
  events <- .trex_state$execution_log
  if (!length(events)) return(rows)
  events <- tail(events, max_rows)
  for (ev in rev(events)) {
    rows <- c(rows, list(list(ev$audit_id, ev$timestamp, ev$execution_id, ev$source, ev$status, if (is.null(ev$tracking)) "" else ev$tracking, ev$reads, ev$assigned, ev$created, ev$modified, ev$removed, ev$elapsed_ms, ev$error, ev$code)))
  }
  rows
}

dependency_rows <- function() {
  rows <- list(list("name", "version", "class", "typeof", "dim", "length", "size", "last_read", "last_changed", "last_source", "last_status", "last_code"))
  nms <- sort(ls(envir = .trex_state$object_dependencies, all.names = FALSE))
  live <- user_object_names()
  for (nm in nms) {
    rec <- get(nm, envir = .trex_state$object_dependencies)
    if (!(nm %in% live) && !nzchar(rec$last_changed)) next
    rows <- c(rows, list(list(nm, if (is.null(rec$version)) as.character(object_version(nm)) else rec$version, rec$class, rec$typeof, rec$dim, rec$length, rec$size, rec$last_read, rec$last_changed, rec$last_source, rec$last_status, rec$last_code)))
  }
  rows
}

object_info_rows <- function(name) {
  nm <- as.character(name)
  meta <- object_meta(nm, include_size = TRUE)
  dep <- if (exists(nm, envir = .trex_state$object_dependencies, inherits = FALSE)) get(nm, envir = .trex_state$object_dependencies) else list()
  rows <- list(list("property", "value"))
  add <- function(k, v) rows <<- c(rows, list(list(k, if (is.null(v)) "" else as.character(v))))
  add("name", nm)
  add("exists", meta$exists)
  add("version", object_version(nm))
  if (isTRUE(meta$exists)) {
    add("class", meta$class)
    add("typeof", meta$typeof)
    add("dim", meta$dim)
    add("length", meta$length)
    add("size", meta$size)
  }
  add("last_read", dep$last_read)
  add("last_changed", dep$last_changed)
  add("last_source", dep$last_source)
  add("last_status", dep$last_status)
  add("last_code", dep$last_code)
  rows
}

clear_dependency_history <- function() {
  .trex_state$audit_counter <- 0L
  .trex_state$execution_log <- list()
  rm(list = ls(envir = .trex_state$object_dependencies, all.names = TRUE), envir = .trex_state$object_dependencies)
  rm(list = ls(envir = .trex_state$object_versions, all.names = TRUE), envir = .trex_state$object_versions)
  invisible(TRUE)
}

# ---- Option helpers ---------------------------------------------------------

opt_bool <- function(options, name, default = TRUE) {
  if (is.null(options) || is.null(options[[name]])) return(default)
  x <- options[[name]]
  if (is.logical(x)) return(isTRUE(x))
  if (is.numeric(x)) return(!identical(as.numeric(x), 0))
  if (is.character(x)) return(tolower(x) %in% c("true", "t", "yes", "y", "1"))
  default
}

opt_int <- function(options, name, default = NULL) {
  if (is.null(options) || is.null(options[[name]])) return(default)
  x <- suppressWarnings(as.integer(options[[name]]))
  if (length(x) != 1L || is.na(x) || x < 0L) return(default)
  x
}

# ---- Excel <-> R type conversion -------------------------------------------

is_rectangular_nested_list <- function(x) {
  if (!is.list(x) || !length(x)) return(FALSE)
  if (!all(vapply(x, is.list, logical(1)))) return(FALSE)

  lens <- vapply(x, length, integer(1))
  all(lens == lens[1])
}

json_scalar <- function(x) {
  if (is.null(x)) return(NA)
  if (is.list(x)) return(jsonlite::toJSON(x, auto_unbox = TRUE, null = "null"))
  x
}

normalize_json_range_rows <- function(x) {
  if (is.null(x)) return(list(list(NULL)))

  # A scalar is a 1x1 range.
  if (!is.list(x)) return(list(list(x)))

  if (!length(x)) return(list())

  # A simple one-dimensional JSON array is treated as a single Excel row.
  if (!any(vapply(x, is.list, logical(1)))) {
    return(list(as.list(x)))
  }

  lapply(x, function(row) {
    if (is.null(row)) return(list(NULL))
    if (is.list(row)) {
      # Defensive handling for JSON shapes like list(c(1, 2, 3)).
      if (length(row) == 1L && !is.null(row[[1]]) && !is.list(row[[1]]) && length(row[[1]]) > 1L) {
        return(as.list(row[[1]]))
      }
      return(row)
    }
    if (length(row) > 1L) return(as.list(row))
    list(row)
  })
}

is_rectangular_rows <- function(rows) {
  if (!is.list(rows) || !length(rows)) return(FALSE)
  lens <- vapply(rows, length, integer(1))
  all(lens == lens[1])
}

json_range_to_data_frame <- function(x) {
  # Convert a JSON nested array coming from an Excel range into a data.frame.
  # Convention: if the first row contains unique, non-empty character values,
  # use it as headers. Otherwise use V1, V2, ...
  rows <- normalize_json_range_rows(x)
  if (!is_rectangular_rows(rows)) return(x)

  n_rows <- length(rows)
  n_cols <- length(rows[[1]])

  if (n_rows == 0L || n_cols == 0L) {
    return(data.frame())
  }

  first_row <- vapply(rows[[1]], function(z) {
    if (is.null(z)) "" else paste(as.character(z), collapse = " ")
  }, character(1))

  first_row_is_header <-
    all(nzchar(first_row)) &&
    length(unique(first_row)) == length(first_row)

  if (first_row_is_header && n_rows >= 2L) {
    data_rows <- rows[-1]
    col_names <- make.names(first_row, unique = TRUE)
  } else {
    data_rows <- rows
    col_names <- paste0("V", seq_len(n_cols))
  }

  cols <- vector("list", n_cols)

  for (j in seq_len(n_cols)) {
    cols[[j]] <- lapply(data_rows, function(row) json_scalar(row[[j]]))

    # Simplify homogeneous scalar columns where possible.
    if (all(vapply(cols[[j]], function(v) length(v) == 1L && !is.list(v), logical(1)))) {
      cols[[j]] <- unlist(cols[[j]], recursive = FALSE, use.names = FALSE)
    }
  }

  names(cols) <- col_names
  as.data.frame(cols, stringsAsFactors = FALSE, check.names = FALSE)
}

json_excel_range_to_r <- function(values) {
  rows <- normalize_json_range_rows(values)
  if (!is_rectangular_rows(rows)) return(json_range_to_data_frame(values))

  n_rows <- length(rows)
  if (n_rows == 0L) return(data.frame())
  n_cols <- length(rows[[1]])
  if (n_cols == 0L) return(data.frame())

  if (n_rows == 1L && n_cols == 1L) {
    return(json_scalar(rows[[1]][[1]]))
  }

  if (n_rows == 1L) {
    vals <- lapply(rows[[1]], json_scalar)
    return(unlist(vals, recursive = FALSE, use.names = FALSE))
  }

  if (n_cols == 1L) {
    vals <- lapply(rows, function(row) json_scalar(row[[1]]))
    return(unlist(vals, recursive = FALSE, use.names = FALSE))
  }

  json_range_to_data_frame(rows)
}

json_excel_table_to_data_frame <- function(x) {
  cols <- x[["columns"]]
  rows <- x[["rows"]]
  if (is.null(cols)) cols <- character()
  cols <- vapply(cols, function(z) {
    if (is.null(z)) "" else paste(as.character(json_scalar(z)), collapse = " ")
  }, character(1))
  if (!length(cols)) cols <- character()
  cols <- make.names(cols, unique = TRUE)

  rows <- normalize_json_range_rows(rows)
  if (!length(rows)) {
    out <- as.data.frame(setNames(replicate(length(cols), logical(0), simplify = FALSE), cols), stringsAsFactors = FALSE, check.names = FALSE)
    return(out)
  }
  if (!is_rectangular_rows(rows)) return(json_range_to_data_frame(rows))

  n_cols <- length(rows[[1]])
  if (!length(cols) || length(cols) != n_cols) cols <- paste0("V", seq_len(n_cols))
  out <- vector("list", n_cols)
  for (j in seq_len(n_cols)) {
    out[[j]] <- lapply(rows, function(row) json_scalar(row[[j]]))
    if (all(vapply(out[[j]], function(v) length(v) == 1L && !is.list(v), logical(1)))) {
      out[[j]] <- unlist(out[[j]], recursive = FALSE, use.names = FALSE)
    }
  }
  names(out) <- cols
  as.data.frame(out, stringsAsFactors = FALSE, check.names = FALSE)
}

json_values_to_matrix <- function(values) {
  rows <- normalize_json_range_rows(values)
  if (!is_rectangular_rows(rows)) {
    return(as.matrix(json_scalar(values)))
  }

  n_rows <- length(rows)
  n_cols <- length(rows[[1]])

  flat <- unlist(lapply(rows, function(row) lapply(row, json_scalar)), recursive = FALSE, use.names = FALSE)
  matrix(unlist(flat, recursive = FALSE, use.names = FALSE), nrow = n_rows, ncol = n_cols, byrow = TRUE)
}

json_values_to_vector <- function(values) {
  rows <- normalize_json_range_rows(values)
  if (is_rectangular_rows(rows)) {
    vals <- unlist(lapply(rows, function(row) lapply(row, json_scalar)), recursive = FALSE, use.names = FALSE)
    return(unlist(vals, recursive = FALSE, use.names = FALSE))
  }

  if (is.list(values)) {
    vals <- lapply(values, json_scalar)
    return(unlist(vals, recursive = FALSE, use.names = FALSE))
  }

  json_scalar(values)
}

json_marker_to_r <- function(x) {
  type <- x[["__trex_type"]]
  if (is.null(type) || length(type) < 1L) return(x)
  type <- as.character(type)[[1L]]
  values <- x[["values"]]

  if (identical(type, "data.frame")) {
    return(json_range_to_data_frame(values))
  }

  if (identical(type, "matrix")) {
    return(json_values_to_matrix(values))
  }

  if (identical(type, "vector")) {
    return(json_values_to_vector(values))
  }

  if (type %in% c("excel_range", "excel.range", "excel-range")) {
    return(json_excel_range_to_r(values))
  }

  if (type %in% c("excel_table", "excel.table", "excel-table")) {
    return(json_excel_table_to_data_frame(x))
  }

  x
}


json_value_to_r <- function(x) {
  # v2 convention:
  # - ordinary rectangular JSON arrays become data.frames by default;
  # - explicit R_DF/R_MATRIX/R_VECTOR markers override the default;
  # - scalars remain scalars;
  # - null becomes NA.
  if (is.null(x)) return(NA)

  if (is.list(x) && !is.null(x[["__trex_type"]])) {
    return(json_marker_to_r(x))
  }

  if (is_rectangular_nested_list(x)) return(json_range_to_data_frame(x))
  if (is.list(x)) return(lapply(x, json_value_to_r))
  x
}

assign_inputs <- function(inputs) {
  if (is.null(inputs) || !length(inputs)) {
    return(invisible(NULL))
  }

  for (nm in names(inputs)) {
    value <- json_value_to_r(inputs[[nm]])
    assign(nm, value, envir = .GlobalEnv)
  }

  invisible(NULL)
}

cell_to_excel <- function(col, i = NULL) {
  # Convert one R cell-like value into a JSON-serializable Excel cell value.
  # Special rules requested:
  #   factors -> labels
  #   Date/POSIXt -> ISO strings
  #   logical -> TRUE/FALSE
  #   NA/NaN -> empty
  #   Inf/-Inf -> "Inf"/"-Inf"
  #   list-column cells -> compact JSON strings

  if (!is.null(i)) {
    if (is.factor(col)) {
      return(as.character(col[i]))
    }

    if (inherits(col, "Date")) {
      return(format(col[i], "%Y-%m-%d"))
    }

    if (inherits(col, "POSIXt")) {
      return(format(col[i], "%Y-%m-%dT%H:%M:%S%z"))
    }

    if (is.list(col) && !inherits(col, "POSIXlt")) {
      return(jsonlite::toJSON(col[[i]], auto_unbox = TRUE, null = "null"))
    }

    x <- col[i]
  } else {
    x <- col
  }

  if (length(x) == 0L) return("")

  if (length(x) > 1L) {
    return(jsonlite::toJSON(x, auto_unbox = TRUE, null = "null"))
  }

  if (is.null(x)) return("")

  if (inherits(x, "Date")) {
    return(format(x, "%Y-%m-%d"))
  }

  if (inherits(x, "POSIXt")) {
    return(format(x, "%Y-%m-%dT%H:%M:%S%z"))
  }

  if (is.factor(x)) {
    return(as.character(x))
  }

  if (is.numeric(x) && is.nan(x)) return("")
  if (length(x) == 1L && is.na(x)) return("")

  if (is.numeric(x) && is.infinite(x)) {
    return(if (x > 0) "Inf" else "-Inf")
  }

  if (is.logical(x)) {
    return(as.logical(x))
  }

  if (is.numeric(x)) {
    return(as.numeric(x))
  }

  if (is.list(x)) {
    return(jsonlite::toJSON(x, auto_unbox = TRUE, null = "null"))
  }

  as.character(x)
}

data_frame_to_rows <- function(df, include_rownames = TRUE, include_colnames = TRUE, max_rows = NULL) {
  df <- as.data.frame(df, stringsAsFactors = FALSE, optional = TRUE)

  if (!is.null(max_rows) && nrow(df) > max_rows) {
    df <- df[seq_len(max_rows), , drop = FALSE]
  }

  rows <- list()

  if (include_colnames) {
    header <- names(df)
    if (include_rownames) {
      header <- c("row.names", header)
    }
    rows <- c(rows, list(as.list(header)))
  }

  if (nrow(df) == 0L) {
    if (length(rows) == 0L) return(list(list("")))
    return(rows)
  }

  for (i in seq_len(nrow(df))) {
    row <- list()

    if (include_rownames) {
      row <- c(row, list(row.names(df)[i]))
    }

    for (j in seq_along(df)) {
      row <- c(row, list(cell_to_excel(df[[j]], i)))
    }

    rows <- c(rows, list(row))
  }

  rows
}

matrix_to_rows <- function(mat, include_rownames = TRUE, include_colnames = TRUE, max_rows = NULL) {
  if (length(dim(mat)) != 2L) {
    return(atomic_to_rows(as.vector(mat), include_colnames = include_colnames, max_rows = max_rows))
  }

  df <- as.data.frame(mat, stringsAsFactors = FALSE, optional = TRUE)

  if (is.null(colnames(mat))) {
    names(df) <- paste0("V", seq_len(ncol(df)))
  } else {
    names(df) <- colnames(mat)
  }

  if (!is.null(rownames(mat))) {
    row.names(df) <- rownames(mat)
    return(data_frame_to_rows(df, include_rownames = include_rownames, include_colnames = include_colnames, max_rows = max_rows))
  }

  data_frame_to_rows(df, include_rownames = FALSE, include_colnames = include_colnames, max_rows = max_rows)
}

atomic_to_rows <- function(x, include_colnames = TRUE, max_rows = NULL) {
  if (!is.null(max_rows) && length(x) > max_rows) {
    x <- x[seq_len(max_rows)]
  }

  if (length(x) == 1L && is.null(names(x))) {
    return(list(list(cell_to_excel(x))))
  }

  nms <- names(x)

  if (!is.null(nms)) {
    rows <- list()
    if (include_colnames) rows <- list(list("name", "value"))
    for (i in seq_along(x)) {
      rows <- c(rows, list(list(nms[[i]], cell_to_excel(x[i]))))
    }
    return(rows)
  }

  rows <- list()
  for (i in seq_along(x)) {
    rows <- c(rows, list(list(cell_to_excel(x[i]))))
  }
  if (length(rows) == 0L) list(list("")) else rows
}

text_to_rows <- function(lines, max_rows = NULL) {
  if (!is.null(max_rows) && length(lines) > max_rows) {
    lines <- lines[seq_len(max_rows)]
  }

  if (length(lines) == 0L) {
    return(list(list("")))
  }

  lapply(lines, function(line) list(line))
}

# ---- R evaluation -----------------------------------------------------------

parse_code <- function(code) {
  tryCatch(
    list(ok = TRUE, exprs = parse(text = code), error = NULL),
    error = function(e) list(ok = FALSE, exprs = NULL, error = conditionMessage(e))
  )
}

capture_eval <- function(code, print_visible = FALSE) {
  parsed <- parse_code(code)
  if (!parsed$ok) {
    return(list(
      ok = FALSE,
      value = NULL,
      visible = FALSE,
      error = parsed$error,
      error_type = "parse",
      output = character()
    ))
  }

  output <- character()
  warnings <- character()
  messages <- character()

  con <- textConnection("output", "w", local = TRUE)
  sink(con, type = "output")

  close_capture <- function() {
    if (sink.number(type = "output") > 0L) {
      sink(type = "output")
    }
    close(con)
  }

  result <- tryCatch(
    withCallingHandlers(
      {
        last_value <- NULL
        last_visible <- FALSE

        for (expr in parsed$exprs) {
          w <- withVisible(eval(expr, envir = .GlobalEnv))
          last_value <- w$value
          last_visible <- w$visible

          if (print_visible && last_visible) {
            print(last_value)
          }
        }

        list(
          ok = TRUE,
          value = last_value,
          visible = last_visible,
          error = NULL,
          error_type = ""
        )
      },
      warning = function(w) {
        warnings <<- c(warnings, paste0("Warning: ", conditionMessage(w)))
        invokeRestart("muffleWarning")
      },
      message = function(m) {
        messages <<- c(messages, conditionMessage(m))
        invokeRestart("muffleMessage")
      }
    ),
    error = function(e) {
      list(
        ok = FALSE,
        value = NULL,
        visible = FALSE,
        error = conditionMessage(e),
        error_type = "runtime"
      )
    }
  )

  close_capture()

  result$output <- c(output, messages, warnings)
  result
}

capture_call <- function(fun_name, call_args) {
  output <- character()
  warnings <- character()
  messages <- character()

  con <- textConnection("output", "w", local = TRUE)
  sink(con, type = "output")

  close_capture <- function() {
    if (sink.number(type = "output") > 0L) {
      sink(type = "output")
    }
    close(con)
  }

  result <- tryCatch(
    withCallingHandlers(
      {
        fun <- if (grepl("::", fun_name, fixed = TRUE)) {
          eval(parse(text = fun_name), envir = .GlobalEnv)
        } else {
          match.fun(fun_name)
        }

        value <- do.call(fun, call_args, envir = .GlobalEnv)

        list(
          ok = TRUE,
          value = value,
          visible = TRUE,
          error = NULL,
          error_type = ""
        )
      },
      warning = function(w) {
        warnings <<- c(warnings, paste0("Warning: ", conditionMessage(w)))
        invokeRestart("muffleWarning")
      },
      message = function(m) {
        messages <<- c(messages, conditionMessage(m))
        invokeRestart("muffleMessage")
      }
    ),
    error = function(e) {
      list(
        ok = FALSE,
        value = NULL,
        visible = FALSE,
        error = conditionMessage(e),
        error_type = "runtime"
      )
    }
  )

  close_capture()

  result$output <- c(output, messages, warnings)
  result
}

value_to_rows <- function(value, captured_output = character(), options = list()) {
  include_rownames <- opt_bool(options, "rownames", TRUE)
  include_colnames <- opt_bool(options, "colnames", TRUE)
  max_rows <- opt_int(options, "max_rows", NULL)

  if (is.data.frame(value)) {
    return(data_frame_to_rows(value, include_rownames = include_rownames, include_colnames = include_colnames, max_rows = max_rows))
  }

  if (is.matrix(value)) {
    return(matrix_to_rows(value, include_rownames = include_rownames, include_colnames = include_colnames, max_rows = max_rows))
  }

  if (is.atomic(value)) {
    return(atomic_to_rows(value, include_colnames = include_colnames, max_rows = max_rows))
  }

  # If evaluation printed something, prefer that.
  if (length(captured_output)) {
    return(text_to_rows(captured_output, max_rows = max_rows))
  }

  # For objects like summary.lm, print method output is what we want.
  printed <- capture.output(print(value))
  text_to_rows(printed, max_rows = max_rows)
}


# ---- Excel callback helpers -------------------------------------------------

.trex_excel_address_key <- function(address, sheet = NULL) {
  address <- trimws(as.character(address))
  if (length(address) < 1L) address <- ""
  address <- address[[1L]]
  if (!is.null(sheet)) {
    sheet <- as.character(sheet)
    if (length(sheet) >= 1L && nzchar(sheet[[1L]])) {
      return(toupper(gsub("$", "", paste0(sheet[[1L]], "!", address), fixed = TRUE)))
    }
  }
  toupper(gsub("$", "", address, fixed = TRUE))
}

.trex_excel_table_key <- function(table_name, sheet = NULL) {
  table_name <- trimws(as.character(table_name))
  if (length(table_name) < 1L) table_name <- ""
  table_name <- table_name[[1L]]
  if (!is.null(sheet)) {
    sheet <- as.character(sheet)
    if (length(sheet) >= 1L && nzchar(sheet[[1L]])) {
      return(toupper(paste0(sheet[[1L]], "!", table_name)))
    }
  }
  toupper(table_name)
}

.trex_excel_queue_action <- function(action) {
  if (is.null(.trex_state$excel_actions)) .trex_state$excel_actions <- list()
  .trex_state$excel_actions[[length(.trex_state$excel_actions) + 1L]] <- action
  invisible(action)
}

.trex_excel_install_callbacks_from_args <- function(args) {
  if (is.null(args)) args <- list()
  if (isTRUE(args$prepare_excel_callbacks) || !is.null(args$excel_inputs) || !is.null(args$excel_table_inputs)) {
    vals <- args$excel_inputs
    if (is.null(vals)) vals <- list()
    table_vals <- args$excel_table_inputs
    if (is.null(table_vals)) table_vals <- list()
    assign(".trex_excel_input_values", vals, envir = .GlobalEnv)
    assign(".trex_excel_table_values", table_vals, envir = .GlobalEnv)
    .trex_excel_prepare_callbacks()
  }
  invisible(TRUE)
}

.trex_excel_prepare_callbacks <- function() {
  if (!exists(".trex_excel_input_values", envir = .GlobalEnv, inherits = FALSE)) {
    assign(".trex_excel_input_values", list(), envir = .GlobalEnv)
  }
  if (!exists(".trex_excel_table_values", envir = .GlobalEnv, inherits = FALSE)) {
    assign(".trex_excel_table_values", list(), envir = .GlobalEnv)
  }
  .trex_state$excel_actions <- list()

  EXCEL_GET <- function(address, sheet = NULL, workbook = NULL, as = "auto") {
    key <- .trex_excel_address_key(address, sheet)
    values <- get(".trex_excel_input_values", envir = .GlobalEnv, inherits = FALSE)
    if (is.null(values)) values <- list()
    nms <- names(values)
    if (is.null(nms)) nms <- character(length(values))
    normalized <- toupper(gsub("$", "", nms, fixed = TRUE))
    idx <- match(key, normalized)
    if (length(idx) != 1L || is.na(idx)) {
      prepared <- paste(names(values), collapse = ", ")
      if (!nzchar(prepared)) prepared <- "<none>"
      sheet_text <- ""
      if (!is.null(sheet)) {
        sh <- as.character(sheet)
        if (length(sh) >= 1L && nzchar(sh[[1L]])) sheet_text <- paste0(" on sheet ", sh[[1L]])
      }
      address_text <- as.character(address)
      if (length(address_text) < 1L) address_text <- ""
      stop("EXCEL_GET could not find a prepared value for address: ", address_text[[1L]],
           sheet_text,
           ". Prepared addresses: ", prepared,
           ". This usually means the command was not run through the current T-REx Excel-callback path or the bridge was not restarted after an update.")
    }
    value <- values[[idx]]
    if (is.character(value) && length(value) == 1L && startsWith(value, "#EXCEL_GET_ERROR:")) {
      stop(value, call. = FALSE)
    }
    if (is.list(value) && !is.data.frame(value)) {
      if (!is.null(value[["__trex_type"]]) || is_rectangular_nested_list(value)) {
        value <- json_value_to_r(value)
      }
    }
    mode <- tolower(as.character(as))
    if (length(mode) < 1L || is.na(mode[[1L]])) mode <- "auto" else mode <- mode[[1L]]
    if (mode %in% c("numeric", "double")) return(as.numeric(value))
    if (mode %in% c("integer", "int")) return(as.integer(value))
    if (mode %in% c("character", "text", "string")) return(as.character(value))
    if (mode %in% c("logical", "boolean", "bool")) return(as.logical(value))
    if (mode %in% c("data.frame", "df")) return(as.data.frame(value, stringsAsFactors = FALSE))
    value
  }

  EXCEL_TABLE_GET <- function(table_name, sheet = NULL, workbook = NULL) {
    key <- .trex_excel_table_key(table_name, sheet)
    values <- get(".trex_excel_table_values", envir = .GlobalEnv, inherits = FALSE)
    if (is.null(values)) values <- list()
    nms <- names(values)
    if (is.null(nms)) nms <- character(length(values))
    normalized <- toupper(nms)
    idx <- match(key, normalized)
    if (length(idx) != 1L || is.na(idx)) {
      prepared <- paste(names(values), collapse = ", ")
      if (!nzchar(prepared)) prepared <- "<none>"
      stop("EXCEL_TABLE_GET could not find a prepared table: ", as.character(table_name)[[1L]],
           ". Prepared tables: ", prepared,
           ". This usually means the command was not run through the current T-REx Excel-callback path.")
    }
    value <- values[[idx]]
    if (is.character(value) && length(value) == 1L && startsWith(value, "#EXCEL_TABLE_GET_ERROR:")) {
      stop(value, call. = FALSE)
    }
    json_value_to_r(value)
  }

  EXCEL_PUT <- function(value, address, sheet = NULL, workbook = NULL,
                        rownames = FALSE, colnames = TRUE, max_rows = NULL,
                        clear = TRUE, table = FALSE, table_name = NULL) {
    rows <- value_to_rows(
      value,
      captured_output = character(),
      options = list(rownames = rownames, colnames = colnames, max_rows = max_rows)
    )
    .trex_excel_queue_action(list(
      type = "put",
      address = as.character(address),
      sheet = if (is.null(sheet)) "" else as.character(sheet),
      values = rows,
      clear = isTRUE(clear),
      table = isTRUE(table),
      table_name = if (is.null(table_name)) "" else as.character(table_name)
    ))
    invisible(value)
  }

  EXCEL_TABLE_PUT <- function(value, address, sheet = NULL, workbook = NULL,
                              table_name = NULL, rownames = FALSE, colnames = TRUE,
                              max_rows = NULL, replace = TRUE) {
    if (missing(address) || is.null(address) || !nzchar(as.character(address))) {
      address <- ""
    }
    rows <- value_to_rows(
      value,
      captured_output = character(),
      options = list(rownames = rownames, colnames = colnames, max_rows = max_rows)
    )
    .trex_excel_queue_action(list(
      type = "table_put",
      address = as.character(address),
      sheet = if (is.null(sheet)) "" else as.character(sheet),
      table_name = if (is.null(table_name)) "" else as.character(table_name),
      values = rows,
      replace = isTRUE(replace)
    ))
    invisible(value)
  }

  EXCEL_PLOT <- function(expr, address, sheet = NULL, workbook = NULL,
                         width = 1200, height = 800, res = 150,
                         name = NULL, replace = TRUE) {
    sub <- substitute(expr)
    file <- make_plot_file("png")
    width <- as.integer(width)
    height <- as.integer(height)
    res <- as.integer(res)
    if (is.na(width) || width <= 0L) width <- 1200L
    if (is.na(height) || height <= 0L) height <- 800L
    if (is.na(res) || res <= 0L) res <- 150L

    dev_opened <- FALSE
    tryCatch({
      grDevices::png(filename = file, width = width, height = height, res = res)
      dev_opened <- TRUE
      eval(sub, envir = .GlobalEnv)
      grDevices::dev.off()
      dev_opened <- FALSE
      file <- normalizePath(file, winslash = "/", mustWork = TRUE)
      .trex_state$last_plot_file <- file
      .trex_excel_queue_action(list(
        type = "plot",
        address = as.character(address),
        sheet = if (is.null(sheet)) "" else as.character(sheet),
        file = file,
        width = width,
        height = height,
        res = res,
        name = if (is.null(name)) "" else as.character(name),
        replace = isTRUE(replace)
      ))
      invisible(file)
    }, error = function(e) {
      if (isTRUE(dev_opened)) try(grDevices::dev.off(), silent = TRUE)
      stop(conditionMessage(e), call. = FALSE)
    })
  }

  assign("EXCEL_GET", EXCEL_GET, envir = .GlobalEnv)
  assign("EXCEL_PUT", EXCEL_PUT, envir = .GlobalEnv)
  assign("EXCEL_PLOT", EXCEL_PLOT, envir = .GlobalEnv)
  assign("EXCEL_TABLE_GET", EXCEL_TABLE_GET, envir = .GlobalEnv)
  assign("EXCEL_TABLE_PUT", EXCEL_TABLE_PUT, envir = .GlobalEnv)
  invisible(TRUE)
}

handle_excel_actions <- function(req) {
  args <- read_json_body(req)
  actions <- .trex_state$excel_actions
  if (is.null(actions)) actions <- list()
  if (isTRUE(args$clear)) .trex_state$excel_actions <- list()
  json_response(list(ok = TRUE, actions = actions, count = length(actions)))
}

# ---- Request handlers -------------------------------------------------------

handle_run <- function(req) {
  args <- read_json_body(req)

  code <- args$code
  if (is.null(code) || !nzchar(code)) {
    return(error_response("Empty R code", type = "empty_code"))
  }
  code <- strip_console_prompts(code)
  append_r_history("R_RUN", code)

  if (!is.null(args$mode)) {
    set_calculation_mode(args$mode)
  }

  .trex_state$execution_counter <- .trex_state$execution_counter + 1L
  execution_id <- .trex_state$execution_counter
  audit_start <- proc.time()[["elapsed"]]
  before <- execution_before_snapshot()
  assigned <- unique(c(detect_assigned_objects(code), names(args$inputs)))

  cat("\n# Excel execution ", execution_id, "\n", sep = "")
  for (line in strsplit(code, "\r?\n", perl = TRUE)[[1]]) {
    cat("> ", line, "\n", sep = "")
  }

  input_result <- tryCatch(
    {
      .trex_excel_install_callbacks_from_args(args)
      assign_inputs(args$inputs)
      list(ok = TRUE, error = NULL)
    },
    error = function(e) list(ok = FALSE, error = conditionMessage(e))
  )

  if (!input_result$ok) {
    cat("Error assigning inputs: ", input_result$error, "\n", sep = "")
    append_console_log(console_event_lines("Excel execution", execution_id, code, error = input_result$error))
    event <- record_dependency_event("R_RUN", code, "ERROR", before = before, after = execution_after_snapshot(), assigned = assigned, error = input_result$error, execution_id = execution_id, elapsed_ms = 1000 * (proc.time()[["elapsed"]] - audit_start))
    return(error_response(input_result$error, type = "runtime", execution_id = execution_id))
  }

  res <- capture_eval(code, print_visible = TRUE)

  if (length(res$output)) {
    cat(paste(res$output, collapse = "\n"), "\n", sep = "")
  }

  if (!res$ok) {
    cat("Error: ", res$error, "\n", sep = "")
    append_console_log(console_event_lines("Excel execution", execution_id, code, output = res$output, error = res$error))
    event <- record_dependency_event("R_RUN", code, "ERROR", before = before, after = execution_after_snapshot(), assigned = assigned, error = res$error, execution_id = execution_id, elapsed_ms = 1000 * (proc.time()[["elapsed"]] - audit_start))
    return(error_response(res$error, type = res$error_type, execution_id = execution_id))
  }

  append_console_log(console_event_lines("Excel execution", execution_id, code, output = res$output))
  event <- record_dependency_event("R_RUN", code, "OK", before = before, after = execution_after_snapshot(), assigned = assigned, error = "", execution_id = execution_id, elapsed_ms = 1000 * (proc.time()[["elapsed"]] - audit_start))
  clear_last_r_error()
  json_response(list(
    ok = TRUE,
    status = "OK",
    execution_id = execution_id,
    changed_objects = event$changed_objects,
    object_versions = event$object_versions
  ))
}

handle_get <- function(req) {
  args <- read_json_body(req)

  expr <- args$expr
  if (is.null(expr) || !nzchar(expr)) {
    return(error_response("Empty R expression", type = "empty_expr"))
  }

  options <- args$options
  if (is.null(options)) options <- list()

  audit_start <- proc.time()[["elapsed"]]
  before <- execution_before_snapshot()
  assigned <- detect_assigned_objects(expr)
  read_objects <- detect_read_objects(expr, assigned = assigned)

  res <- capture_eval(expr, print_visible = FALSE)

  if (!res$ok) {
    cat("Error in R_GET(", expr, "): ", res$error, "\n", sep = "")
    record_dependency_event("R_GET", expr, "ERROR", before = before, after = execution_after_snapshot(), assigned = assigned, read_objects = read_objects, error = res$error, elapsed_ms = 1000 * (proc.time()[["elapsed"]] - audit_start))
    return(error_response(res$error, type = res$error_type))
  }

  rows <- tryCatch(
    value_to_rows(res$value, res$output, options = options),
    error = function(e) text_to_rows(c("Error converting R object for Excel:", conditionMessage(e)))
  )

  event <- record_dependency_event("R_GET", expr, "OK", before = before, after = execution_after_snapshot(), assigned = assigned, read_objects = read_objects, error = "", elapsed_ms = 1000 * (proc.time()[["elapsed"]] - audit_start))
  clear_last_r_error()
  json_response(list(
    ok = TRUE,
    values = rows,
    read_objects = event$read_objects,
    object_versions = event$object_versions
  ))
}

handle_call <- function(req) {
  args <- read_json_body(req)

  fun_name <- args$fun
  if (is.null(fun_name) || !nzchar(fun_name)) {
    return(error_response("Empty R function name", type = "empty_expr"))
  }

  raw_args <- args$args
  if (is.null(raw_args)) {
    raw_args <- list()
  }
  append_r_history("R_CALL", paste0(fun_name, "(...)"))

  audit_start <- proc.time()[["elapsed"]]
  before <- execution_before_snapshot()

  call_args <- lapply(raw_args, json_value_to_r)
  res <- capture_call(fun_name, call_args)

  if (!res$ok) {
    cat("Error in R_CALL(", fun_name, "): ", res$error, "\n", sep = "")
    record_dependency_event("R_CALL", fun_name, "ERROR", before = before, after = execution_after_snapshot(), assigned = character(), read_objects = character(), error = res$error, elapsed_ms = 1000 * (proc.time()[["elapsed"]] - audit_start))
    return(error_response(res$error, type = res$error_type))
  }

  rows <- tryCatch(
    value_to_rows(res$value, res$output, options = list()),
    error = function(e) text_to_rows(c("Error converting R object for Excel:", conditionMessage(e)))
  )

  event <- record_dependency_event("R_CALL", fun_name, "OK", before = before, after = execution_after_snapshot(), assigned = character(), read_objects = character(), error = "", elapsed_ms = 1000 * (proc.time()[["elapsed"]] - audit_start))
  clear_last_r_error()
  json_response(list(
    ok = TRUE,
    values = rows,
    changed_objects = event$changed_objects,
    object_versions = event$object_versions
  ))
}


handle_console <- function(req) {
  args <- read_json_body(req)

  code <- args$code
  if (is.null(code) || !nzchar(code)) {
    return(json_response(list(
      ok = FALSE,
      status = "ERROR",
      error = "Empty R code",
      error_type = "empty_code",
      text = "#R_EMPTY_CODE"
    )))
  }
  code <- strip_console_prompts(code)
  append_r_history("CONSOLE", code)

  .trex_state$execution_counter <- .trex_state$execution_counter + 1L
  execution_id <- .trex_state$execution_counter
  audit_start <- proc.time()[["elapsed"]]
  before <- execution_before_snapshot()
  assigned <- unique(c(detect_assigned_objects(code), names(args$inputs)))

  input_result <- tryCatch(
    {
      .trex_excel_install_callbacks_from_args(args)
      assign_inputs(args$inputs)
      list(ok = TRUE, error = NULL)
    },
    error = function(e) list(ok = FALSE, error = conditionMessage(e))
  )

  if (!input_result$ok) {
    text_lines <- c(
      paste0("# T-REx console execution ", execution_id),
      paste0("Error assigning Excel callback inputs: ", input_result$error)
    )
    append_console_log(text_lines)
    record_dependency_event("R_CONSOLE", code, "ERROR", before = before, after = execution_after_snapshot(), assigned = assigned, error = input_result$error, execution_id = execution_id, elapsed_ms = 1000 * (proc.time()[["elapsed"]] - audit_start))
    return(json_response(list(
      ok = TRUE,
      status = "ERROR",
      error = input_result$error,
      error_type = "runtime",
      execution_id = execution_id,
      text = paste(text_lines, collapse = "\n")
    )))
  }

  code_lines <- strsplit(code, "\r?\n", perl = TRUE)[[1]]
  prompt_lines <- paste0("> ", code_lines)

  cat("\n# T-REx console execution ", execution_id, "\n", sep = "")
  for (line in code_lines) {
    cat("> ", line, "\n", sep = "")
  }

  res <- capture_eval(code, print_visible = TRUE)

  text_lines <- c(
    paste0("# T-REx console execution ", execution_id),
    prompt_lines,
    res$output
  )

  if (!res$ok) {
    cat("Error: ", res$error, "\n", sep = "")
    text_lines <- c(text_lines, paste0("Error: ", res$error))
    set_last_r_error(res$error, res$error_type)
    append_console_log(text_lines)
    record_dependency_event("R_CONSOLE", code, "ERROR", before = before, after = execution_after_snapshot(), assigned = assigned, error = res$error, execution_id = execution_id, elapsed_ms = 1000 * (proc.time()[["elapsed"]] - audit_start))

    return(json_response(list(
      ok = TRUE,
      status = "ERROR",
      error = res$error,
      error_type = res$error_type,
      execution_id = execution_id,
      text = paste(text_lines, collapse = "\n")
    )))
  }

  if (length(res$output)) {
    cat(paste(res$output, collapse = "\n"), "\n", sep = "")
  }

  append_console_log(text_lines)
  record_dependency_event("R_CONSOLE", code, "OK", before = before, after = execution_after_snapshot(), assigned = assigned, error = "", execution_id = execution_id, elapsed_ms = 1000 * (proc.time()[["elapsed"]] - audit_start))
  clear_last_r_error()
  json_response(list(
    ok = TRUE,
    status = "OK",
    error = "",
    error_type = "",
    execution_id = execution_id,
    text = paste(text_lines, collapse = "\n")
  ))
}



handle_help <- function(req) {
  args <- read_json_body(req)
  topic <- args$topic
  append_r_history("HELP", paste0("?", topic))
  result <- help_topic_text(topic)
  if (!isTRUE(result$ok)) {
    return(error_response(result$error, type = result$error_type))
  }
  json_response(list(ok = TRUE, topic = result$topic, text = result$text))
}

handle_console_log <- function(req) {
  text <- paste(.trex_state$console_log, collapse = "\n")
  json_response(list(
    ok = TRUE,
    log_id = .trex_state$console_log_counter,
    text = text
  ))
}

handle_history <- function(req) {
  json_response(list(ok = TRUE, values = r_history_rows()))
}

handle_clear_r_history <- function(req) {
  clear_r_history()
  json_response(list(ok = TRUE, status = "CLEARED"))
}
handle_plot <- function(req) {
  args <- read_json_body(req)
  expr <- args$expr
  options <- args$options
  if (is.null(options)) options <- list()
  append_r_history("PLOT", expr)

  audit_start <- proc.time()[["elapsed"]]
  before <- execution_before_snapshot()
  assigned <- detect_assigned_objects(expr)
  read_objects <- detect_read_objects(expr, assigned = assigned)

  cat("\n# Excel plot request\n", sep = "")
  if (!is.null(expr)) {
    for (line in strsplit(expr, "\r?\n", perl = TRUE)[[1]]) {
      cat("> ", line, "\n", sep = "")
    }
  }

  result <- save_plot_expr(expr, options = options)

  if (inherits(result, "trex_plot_error") || !isTRUE(result$ok)) {
    cat("Plot error: ", result$error, "\n", sep = "")
    record_dependency_event("R_PLOT_FILE", expr, "ERROR", before = before, after = execution_after_snapshot(), assigned = assigned, read_objects = read_objects, error = result$error, elapsed_ms = 1000 * (proc.time()[["elapsed"]] - audit_start))
    return(error_response(result$error, type = result$error_type))
  }

  event <- record_dependency_event("R_PLOT_FILE", expr, "OK", before = before, after = execution_after_snapshot(), assigned = assigned, read_objects = read_objects, error = "", elapsed_ms = 1000 * (proc.time()[["elapsed"]] - audit_start))
  clear_last_r_error()
  json_response(c(list(ok = TRUE), result, list(
    read_objects = event$read_objects,
    changed_objects = event$changed_objects,
    object_versions = event$object_versions
  )))
}

handle_plot_status <- function(req) {
  json_response(c(list(ok = TRUE), plot_status()))
}

handle_plot_files <- function(req) {
  rows <- tryCatch(
    plot_gallery_rows(),
    error = function(e) text_to_rows(c("Error listing plot files:", conditionMessage(e)))
  )
  json_response(list(ok = TRUE, values = rows))
}

handle_objects <- function(req) {
  rows <- tryCatch(
    object_browser_rows(),
    error = function(e) text_to_rows(c("Error listing R objects:", conditionMessage(e)))
  )

  json_response(list(ok = TRUE, values = rows))
}


handle_object_preview <- function(req) {
  args <- read_json_body(req)
  name <- args$name
  action <- args$action
  if (is.null(action) || !nzchar(action)) action <- "head"
  result <- object_preview_text(name, action)
  if (!isTRUE(result$ok)) return(error_response(result$error, type = result$error_type))
  json_response(list(ok = TRUE, name = result$name, action = result$action, text = result$text))
}


handle_dependencies <- function(req) {
  rows <- tryCatch(
    dependency_rows(),
    error = function(e) text_to_rows(c("Error listing R dependencies:", conditionMessage(e)))
  )
  json_response(list(ok = TRUE, values = rows))
}

handle_execution_log <- function(req) {
  rows <- tryCatch(
    execution_log_rows(),
    error = function(e) text_to_rows(c("Error listing R execution log:", conditionMessage(e)))
  )
  json_response(list(ok = TRUE, values = rows))
}

handle_object_info <- function(req) {
  args <- read_json_body(req)
  nm <- args$name
  if (is.null(nm) || !nzchar(nm)) {
    return(error_response("Empty R object name", type = "empty_expr"))
  }
  rows <- tryCatch(
    object_info_rows(nm),
    error = function(e) text_to_rows(c("Error reading R object info:", conditionMessage(e)))
  )
  json_response(list(ok = TRUE, values = rows))
}

handle_clear_history <- function(req) {
  clear_dependency_history()
  json_response(list(ok = TRUE, status = "CLEARED"))
}


handle_rebuild_reset <- function(req) {
  result <- reset_user_workspace()
  json_response(result)
}

handle_policy_event <- function(req) {
  args <- read_json_body(req)
  operation <- if (is.null(args$operation) || !nzchar(args$operation)) "POLICY_EVENT" else as.character(args$operation)
  code <- if (is.null(args$code)) "" else as.character(args$code)
  status <- if (is.null(args$status) || !nzchar(args$status)) "POLICY" else as.character(args$status)
  reason <- if (is.null(args$reason)) "" else as.character(args$reason)

  record_dependency_event(
    source = operation,
    code = code,
    status = status,
    before = list(),
    after = execution_after_snapshot(),
    assigned = character(),
    read_objects = character(),
    error = reason,
    execution_id = NA_integer_,
    elapsed_ms = NA_real_
  )

  append_console_log(c(
    "# TREx policy event",
    paste0("operation: ", operation),
    paste0("status: ", status),
    paste0("reason: ", reason)
  ))

  json_response(list(ok = TRUE, status = "RECORDED"))
}

handle_project <- function(req) {
  if (identical(req$REQUEST_METHOD, "POST")) {
    args <- read_json_body(req)
    project_dir <- args$project_dir
    create <- if (is.null(args$create)) TRUE else isTRUE(args$create)
    source_startup <- if (is.null(args$source_startup)) TRUE else isTRUE(args$source_startup)

    result <- tryCatch(
      set_project_dir(project_dir, create = create, source_startup = source_startup),
      error = function(e) {
        set_last_r_error(conditionMessage(e), "project")
        return(structure(list(error = conditionMessage(e)), class = "trex_project_error"))
      }
    )

    if (inherits(result, "trex_project_error")) {
      return(error_response(result$error, type = "project"))
    }

    clear_last_r_error()
    return(json_response(c(list(ok = TRUE), project_status())))
  }

  json_response(c(list(ok = TRUE), project_status()))
}

handle_project_status <- function(req) {
  json_response(c(list(ok = TRUE), project_status()))
}

handle_mode <- function(req) {
  # GET /mode returns the bridge-side mode.
  # POST /mode with JSON {"mode":"automatic"} or {"mode":"manual"} sets it.
  if (identical(req$REQUEST_METHOD, "POST")) {
    args <- read_json_body(req)
    mode <- args$mode
    if (!set_calculation_mode(mode)) {
      return(error_response(paste("Invalid calculation mode:", mode), type = "bad_arguments"))
    }
  }

  json_response(list(
    ok = TRUE,
    calculation_mode = .trex_state$calculation_mode
  ))
}


handle_diagnostic_mode <- function(req) {
  if (identical(req$REQUEST_METHOD, "POST")) {
    args <- read_json_body(req)
    if (isTRUE(args$toggle)) {
      .trex_state$diagnostic_mode <- !diagnostic_mode_enabled()
    } else if (!is.null(args$diagnostic_mode)) {
      set_diagnostic_mode(args$diagnostic_mode)
    } else if (!is.null(args$enabled)) {
      set_diagnostic_mode(args$enabled)
    }
  }

  json_response(list(
    ok = TRUE,
    diagnostic_mode = diagnostic_mode_enabled(),
    tracking = if (diagnostic_mode_enabled()) "diagnostic" else "standard"
  ))
}

handle_shutdown <- function(req) {
  .trex_state$shutdown_requested <- TRUE
  json_response(list(
    ok = TRUE,
    status = "SHUTDOWN_REQUESTED"
  ))
}

handle_status <- function(req) {
  ps <- project_status()
  json_response(list(
    ok = TRUE,
    status = "OK",
    r_version = R.version.string,
    r_home = R.home(),
    process_id = Sys.getpid(),
    bridge_version = .trex_state$bridge_version,
    bridge_host = if (is.null(.trex_state$bridge_host)) "127.0.0.1" else .trex_state$bridge_host,
    bridge_port = if (is.null(.trex_state$bridge_port)) 8765 else .trex_state$bridge_port,
    working_directory = getwd(),
    project_dir = ps$project_dir,
    startup_script_exists = ps$startup_script_exists,
    startup_status = ps$startup_status,
    renv_exists = ps$renv_exists,
    plots_dir = plot_status()$plots_dir,
    last_plot_file = plot_status()$last_plot_file,
    execution_counter = .trex_state$execution_counter,
    audit_counter = .trex_state$audit_counter,
    execution_log_entries = length(.trex_state$execution_log),
    object_versions = length(ls(envir = .trex_state$object_versions, all.names = FALSE)),
    calculation_mode = .trex_state$calculation_mode,
    diagnostic_mode = diagnostic_mode_enabled(),
    last_r_error = .trex_state$last_r_error,
    last_error_type = .trex_state$last_error_type
  ))
}

handle_last_r_error <- function(req) {
  json_response(list(
    ok = TRUE,
    last_r_error = .trex_state$last_r_error,
    last_error_type = .trex_state$last_error_type
  ))
}

start_trex_bridge <- function(host = "127.0.0.1", port = 8765) {
  .trex_state$shutdown_requested <- FALSE
.trex_state$project_dir <- normalizePath(getwd(), winslash = "/", mustWork = FALSE)
.trex_state$startup_script <- "trex_startup.R"
.trex_state$startup_status <- "not_checked"

  app <- list(
    call = function(req) {
      path <- req$PATH_INFO

      tryCatch(
        {
          if (identical(path, "/status")) {
            return(handle_status(req))
          }

          if (identical(path, "/last_r_error")) {
            return(handle_last_r_error(req))
          }

          if (identical(path, "/mode")) {
            return(handle_mode(req))
          }

          if (identical(path, "/diagnostic_mode")) {
            return(handle_diagnostic_mode(req))
          }

          if (identical(path, "/project")) {
            return(handle_project(req))
          }

          if (identical(path, "/project_status")) {
            return(handle_project_status(req))
          }

          if (identical(path, "/shutdown")) {
            return(handle_shutdown(req))
          }

          if (identical(path, "/run")) {
            return(handle_run(req))
          }

          if (identical(path, "/get")) {
            return(handle_get(req))
          }


          if (identical(path, "/console")) {
            return(handle_console(req))
          }

          if (identical(path, "/console_log")) {
            return(handle_console_log(req))
          }

          if (identical(path, "/history")) {
            return(handle_history(req))
          }

          if (identical(path, "/excel_actions")) {
            return(handle_excel_actions(req))
          }

          if (identical(path, "/clear_r_history")) {
            return(handle_clear_r_history(req))
          }


          if (identical(path, "/help")) {
            return(handle_help(req))
          }

          if (identical(path, "/plot")) {
            return(handle_plot(req))
          }

          if (identical(path, "/plot_status")) {
            return(handle_plot_status(req))
          }

          if (identical(path, "/plot_files")) {
            return(handle_plot_files(req))
          }

          if (identical(path, "/objects")) {
            return(handle_objects(req))
          }

          if (identical(path, "/object_preview")) {
            return(handle_object_preview(req))
          }

          if (identical(path, "/dependencies")) {
            return(handle_dependencies(req))
          }

          if (identical(path, "/execution_log")) {
            return(handle_execution_log(req))
          }

          if (identical(path, "/object_info")) {
            return(handle_object_info(req))
          }

          if (identical(path, "/policy_event")) {
            return(handle_policy_event(req))
          }

          if (identical(path, "/clear_history")) {
            return(handle_clear_history(req))
          }

          if (identical(path, "/rebuild_reset")) {
            return(handle_rebuild_reset(req))
          }

          if (identical(path, "/call")) {
            return(handle_call(req))
          }

          json_response(list(ok = FALSE, error = paste("Unknown path:", path), error_type = "bad_path"), status = 404L)
        },
        error = function(e) {
          set_last_r_error(conditionMessage(e), "bridge")
          json_response(list(ok = FALSE, error = conditionMessage(e), error_type = "bridge"), status = 500L)
        }
      )
    }
  )

  .trex_state$bridge_host <- host
  .trex_state$bridge_port <- port
  server <- httpuv::startServer(host, port, app)

  cat("T-REx bridge v19.2 listening on http://", host, ":", port, "\n", sep = "")
  cat("Press Esc / Ctrl+C in R to stop.\n\n")

  on.exit(httpuv::stopServer(server), add = TRUE)

  repeat {
    httpuv::service(100)
    if (isTRUE(.trex_state$shutdown_requested)) {
      cat("T-REx bridge shutdown requested. Returning control to R.\n")
      break
    }
  }
}

# Register all objects created by this bridge script as T-REx internals.
# This keeps helper functions such as json_response(), handle_run(),
# object_meta(), etc. out of the Environment pane without hiding
# user-defined functions created later through startup scripts or R_RUN().
.trex_state$internal_object_names <- unique(c(
  setdiff(ls(envir = .GlobalEnv, all.names = TRUE), .trex_source_existing_names),
  ".trex_state",
  "EXCEL_GET", "EXCEL_PUT", "EXCEL_PLOT",
  "EXCEL_TABLE_GET", "EXCEL_TABLE_PUT",
  ".trex_excel_input_values", ".trex_excel_table_values"
))

rm(list = ".trex_source_existing_names", envir = .GlobalEnv)
