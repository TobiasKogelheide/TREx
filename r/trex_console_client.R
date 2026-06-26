# trex_console_client.R
# A small terminal client for the bridge-owned R session.
# Usage from a second R terminal:
#   source("r\\trex_console_client.R")
#   trex_console_client()
#
# The bridge must already be running, e.g. from Excel's Start Bridge button
# or from source("r\\start_bridge.R").

install_if_missing <- function(pkgs) {
  missing <- pkgs[!vapply(pkgs, requireNamespace, logical(1), quietly = TRUE)]
  if (length(missing)) {
    install.packages(missing)
  }
}

install_if_missing(c("curl", "jsonlite"))

trex_console_post <- function(code, host = "127.0.0.1", port = 8765) {
  url <- sprintf("http://%s:%s/console", host, port)
  body <- jsonlite::toJSON(list(code = code), auto_unbox = TRUE, null = "null")

  h <- curl::new_handle()
  curl::handle_setopt(h, post = TRUE, postfields = body)
  curl::handle_setheaders(h, "Content-Type" = "application/json; charset=utf-8")

  res <- curl::curl_fetch_memory(url, handle = h)
  txt <- rawToChar(res$content)
  jsonlite::fromJSON(txt, simplifyVector = FALSE)
}

trex_console_client <- function(host = "127.0.0.1", port = 8765) {
  cat("T-REx console client connected to http://", host, ":", port, "\n", sep = "")
  cat("Enter R code. Use an empty line after a partial block, or :q to quit.\n\n")

  buffer <- character()

  repeat {
    prompt <- if (length(buffer)) "+ " else "TREx> "
    line <- readline(prompt)

    if (identical(line, ":q") || identical(line, ":quit")) {
      break
    }

    if (!nzchar(line) && !length(buffer)) {
      next
    }

    buffer <- c(buffer, line)
    code <- paste(buffer, collapse = "\n")

    parsed <- try(parse(text = code), silent = TRUE)
    if (inherits(parsed, "try-error")) {
      # Continue reading if the expression looks incomplete; otherwise send it
      # and let the bridge return a parse error.
      msg <- conditionMessage(attr(parsed, "condition"))
      if (grepl("unexpected end of input", msg, ignore.case = TRUE)) {
        next
      }
    }

    result <- tryCatch(
      trex_console_post(code, host = host, port = port),
      error = function(e) list(status = "ERROR", text = paste("#R_NOT_CONNECTED", conditionMessage(e), sep = "\n"))
    )

    cat(result$text, "\n", sep = "")
    buffer <- character()
  }

  invisible(NULL)
}
