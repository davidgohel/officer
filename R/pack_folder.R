# Five bare stop() calls said "I cannot write there" five ways, and none named
# the commonest cause: the document is open in Word or PowerPoint. The reason
# varies, the file and the way out do not.
stop_cannot_write <- function(
  target,
  reason,
  call = parent.frame(),
  envir = parent.frame()
) {
  reason <- cli::format_inline(reason, .envir = envir)
  cli::cli_abort(
    c(
      "Cannot write {.file {target}}",
      "x" = reason,
      "i" = if (file.exists(target)) {
        "A document open in Word or PowerPoint cannot be overwritten; close it first."
      },
      "i" = if (!startsWith(target, "/")) {
        "A relative path is read from {.path {getwd()}}."
      }
    ),
    call = call
  )
}

#' @export
#' @importFrom zip zip
#' @title compress a folder
#' @description compress a folder to a target file. The
#' function returns the complete path to target file.
#' @param folder folder to compress
#' @param target path of the archive to create
#' @keywords internal
pack_folder <- function(folder, target) {
  target <- absolute_path(target)
  dir_fi <- dirname(target)

  if (!file.exists(dir_fi)) {
    stop_cannot_write(target, "Its folder {.path {dir_fi}} does not exist.")
  } else if (file.access(dir_fi, mode = 2) < 0) {
    stop_cannot_write(target, "Its folder {.path {dir_fi}} is not writable.")
  } else if (file.exists(target) && file.access(target, mode = 2) < 0) {
    stop_cannot_write(target, "The file exists and is not writable.")
  } else if (!file.exists(target)) {
    old_warn <- getOption("warn")
    on.exit(options(warn = old_warn), add = TRUE)
    options(warn = -1)
    x <- tryCatch(
      {
        cat("", file = target)
        TRUE
      },
      error = function(e) FALSE,
      finally = unlink(target, force = TRUE)
    )
    if (!x) {
      stop_cannot_write(target, "The file cannot be created.")
    }
  }

  # All files, hidden files at the root of the folder excepted, sorted in an
  # order that does not depend on the locale.
  files <- list.files(path = folder, recursive = TRUE, all.files = TRUE)
  files <- files[!startsWith(sub("/.*$", "", files), ".")]
  files <- sort(files, method = "radix")

  tryCatch(
    zip::zipr(
      zipfile = target,
      files = files,
      recurse = FALSE,
      include_directories = FALSE,
      root = folder,
      mode = "mirror"
    ),
    error = function(e) {
      stop_cannot_write(target, "Compressing it failed: {e$message}")
    }
  )

  target
}

# Write the same date in all entries of a zip file, the one Office writes:
# 1980-01-01 00:00. The date that zip stores is the date of the file converted
# to local time by the C library, which does not follow the time zone of R on
# Windows, so files written at another time or in another time zone differ.
# The date and time fields are rewritten in the central directory and in the
# local header of each entry. Zip64 archives (more than 4 GB or 65535 entries)
# are left as they are.
fix_zip_dates <- function(path) {
  size <- file.size(path)
  bytes <- readBin(path, what = "raw", n = size)

  u16 <- function(i) as.integer(bytes[i]) + 256L * as.integer(bytes[i + 1L])
  u32 <- function(i) sum(as.numeric(bytes[i:(i + 3L)]) * 256^(0:3))
  is_sig <- function(i, sig) identical(bytes[i:(i + 3L)], as.raw(sig))

  # the end of central directory record is in the last 65557 bytes
  eocd <- NA_integer_
  for (i in seq.int(size - 21L, max(1L, size - 65556L))) {
    if (is_sig(i, c(0x50, 0x4b, 0x05, 0x06))) {
      eocd <- i
      break
    }
  }
  if (is.na(eocd)) {
    return(invisible(path))
  }
  n_entries <- u16(eocd + 10L)
  cd_offset <- u32(eocd + 16L)
  if (n_entries == 0xFFFF || cd_offset == 0xFFFFFFFF) {
    return(invisible(path))
  }

  dos_time <- as.raw(c(0x00, 0x00))
  dos_date <- as.raw(c(0x21, 0x00)) # 1980-01-01
  pos <- cd_offset + 1
  for (k in seq_len(n_entries)) {
    if (!is_sig(pos, c(0x50, 0x4b, 0x01, 0x02))) {
      cli::cli_abort(c(
        "Unexpected structure in zip file {.file {path}}.",
        "x" = "Entry {k} of {n_entries} has no central directory header."
      ))
    }
    bytes[pos + 12:13] <- dos_time
    bytes[pos + 14:15] <- dos_date
    local <- u32(pos + 42L) + 1
    if (!is_sig(local, c(0x50, 0x4b, 0x03, 0x04))) {
      cli::cli_abort(c(
        "Unexpected structure in zip file {.file {path}}.",
        "x" = "Entry {k} of {n_entries} points at offset {local}, where there is no local file header."
      ))
    }
    bytes[local + 10:11] <- dos_time
    bytes[local + 12:13] <- dos_date
    pos <- pos + 46 + u16(pos + 28L) + u16(pos + 30L) + u16(pos + 32L)
  }

  writeBin(bytes, path)
  invisible(path)
}

#' @export
#' @importFrom zip unzip
#' @title Extract files from a zip file
#' @description Extract files from a zip file to a folder. The
#' function returns the complete path to destination folder.
#' @param file path of the archive to unzip
#' @param folder folder to create
#' @keywords internal
unpack_folder <- function(file, folder) {
  # Checked before anything is read or written, which is what pack_folder()
  # does and this one did not: the `if` below used to run on a vector of two
  # ("the condition has length > 1") or of none ("argument is of length
  # zero"), and `folder` was left to zip::unzip(), which answers the opaque
  # "is_string(exdir) is not TRUE".
  stop_if_not_scalar_character(file, "file")
  stop_if_not_scalar_character(folder, "folder")

  if (!file.exists(file)) {
    cli::cli_abort("{.file {file}} does not exist.")
  }

  file_type <- gsub("(.*)(\\.[a-zA-Z0-9]+)$", "\\2", file)

  # force deletion if already existing
  unlink(folder, recursive = TRUE, force = TRUE)

  if (l10n_info()$`UTF-8`) {
    zip::unzip(zipfile = file, exdir = folder)
  } else {
    officer_wd_folder <- getOption("officer_wd_folder")
    if (is.null(officer_wd_folder) || !dir.exists(officer_wd_folder)) {
      officer_wd_folder <- tempdir()
    }
    # unable to unzip a file with accent when on windows
    newfile <- tempfile(tmpdir = officer_wd_folder, fileext = file_type)
    file.copy(from = file, to = newfile)
    zip::unzip(zipfile = newfile, exdir = folder)
    unlink(newfile, force = TRUE)
  }

  absolute_path(folder)
}

absolute_path <- function(x, arg = "target", call = parent.frame()) {
  if (!is.character(x) || length(x) != 1L) {
    cli::cli_abort(
      c(
        "Incorrect input for {.arg {arg}}",
        "x" = if (is.character(x)) {
          "{.arg {arg}} holds {length(x)} values, and one is expected."
        } else {
          "Expected a single string but got {.obj_type_friendly {x}}."
        },
        "i" = "One file is written per call."
      ),
      call = call
    )
  }
  epath <- path.expand(x)

  if (file.exists(epath)) {
    epath <- normalizePath(epath, "/", mustWork = TRUE)
  } else {
    if (!dir.exists(dirname(epath))) {
      stop_cannot_write(
        x,
        "Its folder {.path {dirname(epath)}} does not exist.",
        call = call
      )
    }
    # cat() was called unguarded here, so a folder that cannot be written
    # answered "cannot open the connection", naming neither the file nor the
    # folder. Measured 2026-12-16: that is what a read-only folder gave.
    ok <- tryCatch(
      {
        cat("", file = epath)
        TRUE
      },
      error = function(e) FALSE,
      warning = function(w) FALSE
    )
    if (!ok) {
      stop_cannot_write(
        x,
        "Its folder {.path {dirname(epath)}} is not writable.",
        call = call
      )
    }
    epath <- normalizePath(epath, "/", mustWork = TRUE)
    unlink(epath)
  }
  epath
}
