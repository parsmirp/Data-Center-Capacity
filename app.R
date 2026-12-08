# ============================================================
# Data Center Capacity Dashboard
#
# MASTER DATA:   DC_Inventory_Master_COMBINED_THANOS (9).xlsx
#                on SharePoint (DataCenterCapacity > Documents >
#                Glen and Jacob), synced to this Mac by OneDrive
# APP COPY:      DC.xlsx  - a symlink in this folder that points to
#                the synced master file (not a separate copy)
# RUNTIME DATA:  dc_data.sqlite
#
# Workflow:
# 1. Anyone edits the master workbook on SharePoint
# 2. OneDrive syncs it to this Mac automatically (no download/rename)
# 3. Launch the app - it imports DC.xlsx automatically at startup
#    (only if the file changed since the last import)
# 4. (Optional) "Refresh from DC.xlsx" in Version History if the
#    master sheet changes while the app is already running
#    (needs the DC_REFRESH_PASSWORD password - see below)
# 5. Published site: it reads the workbook straight from SharePoint,
#    so republishing is only needed when the CODE changes
#
# Secrets (never written in this file): entra.env holds the Microsoft
# sign-in settings, DC_REFRESH_PASSWORD and (optionally) CARTO_API_KEY.
# See README.md > "Secrets".
#
# If the master file is ever renamed on SharePoint, recreate the link
# in Terminal:
#   rm -f ~/Desktop/shiny/DC.xlsx
#   ln -s "<full path to the new synced file>" ~/Desktop/shiny/DC.xlsx
#
# SQLite is the fast runtime database. Geocoding happens during
# import and reuses cached coordinates.
#
# Maps: every map has a Map / Satellite switch (top-right corner).
# Every map always opens on "Map" (CARTO Positron); Satellite uses
# Esri World Imagery with place-name labels on top.
#
# Data rules worth knowing:
#   * Quarter columns are detected from the sheet headers
#     (any column named like "Q3 2026"), so adding "Q1 2030"
#     just works and quarters always sort by date.
#   * Capacity text is read unit-aware: "1.2 GW" = 1,200 MW,
#     "500 kW" = 0.5 MW, "Phase 1: 18 MW, Phase 2: 24 MW" = 42 MW,
#     "20-40 MW" = 30 MW estimate with a 20-40 MW range.
#   * Anything that cannot be read cleanly is listed under
#     Version History > Data quality check.
#
# Client PDF: the "Report scope" panel, hero subtitle, page footer
# and file name all reflect the Upcoming Capacity filters in use
# (markets / states, delivery window, MW range, keyword).
#
# Internal PDF ("Download PDF (internal)" on the Data Centers and
# Upcoming Capacity tabs) replaces the old CSV downloads. It keeps
# operator names, carries the ByteBridge logo and a confidentiality
# notice, and is drawn in the browser so it works on the published
# site. Notice wording: EMP_PDF_COMPANY / emp_pdf_notice().
#
# Contact DC Operators: "Open in Outlook" opens the draft in Outlook
# on the web by default, which works for everyone with Microsoft 365.
# The Outlook app is not used: on a Mac there is no supported way for a
# web page to open a pre-filled draft in it. mailto: goes to the default
# mail app (Apple Mail unless changed in Mail's own settings), and
# Outlook's ms-outlook://compose link opens the app but shows "Unknown
# host in URL" with no draft (tested Nov 2026).
# ============================================================

# ---------- Packages ----------

library(shiny)
library(bslib)
library(leaflet)
library(DT)
library(plotly)
library(dplyr)
library(stringr)
library(DBI)
library(RSQLite)
library(readxl)
library(tidyr)
library(jsonlite)

# Microsoft (Entra ID) sign-in; settings come from entra.env
source("auth.R")

# ---------- Local testing without Microsoft sign-in ----------
# Microsoft sign-in only works on the published site, so running the app
# in RStudio gets stuck on the sign-in screen. To skip sign-in on THIS Mac,
# run this once in the RStudio console before clicking "Run App":
#
#
#   Sys.setenv(DC_DEV_SKIP_SIGNIN = "1")
#
#
# Two safety locks keep this from ever opening the published site:
#   1. the variable is set only in your own R session (it is not a file,
#      so it is never uploaded when you publish), and
#   2. even if it were set, the skip only happens when the browser is
#      on localhost / 127.0.0.1. Anywhere else, sign-in is required.
# To turn it off again: Sys.unsetenv("DC_DEV_SKIP_SIGNIN") or restart R.
# A third lock: the skip is ignored outright on shinyapps.io, whatever is set.
DEV_SKIP_SIGNIN <- identical(Sys.getenv("DC_DEV_SKIP_SIGNIN"), "1") &&
  !identical(Sys.getenv("R_CONFIG_ACTIVE"), "shinyapps")
if (DEV_SKIP_SIGNIN) cat("DEV MODE: Microsoft sign-in is skipped for localhost only.\n")

# ---------- File locations & settings ----------

DB_PATH <- "dc_data.sqlite"
MASTER_FILE <- "DC.xlsx"

# Optional: link to the master workbook on SharePoint (shown in the header).
# Leave as "" to hide the link.
SHAREPOINT_URL <- ""

# ---------- Live data from SharePoint (published site only) ----------
# On the published site the app downloads the master workbook straight from
# SharePoint, so edits show up for the next visitor without republishing.
# On this Mac nothing changes: the app keeps using DC.xlsx (OneDrive sync).
#
# SP_SITE_URL : the SharePoint site, as it appears in the browser address bar
# SP_FILE_PATH: the workbook's path inside the site's "Documents" library
SP_SITE_URL  <- "https://bytebridgetechnology.sharepoint.com/sites/DataCenterCapacity"
SP_FILE_PATH <- "Glen and Jacob/DC_Inventory_Master_COMBINED_THANOS (9).xlsx"

SP_LOCAL_FILE      <- "DC_sharepoint.xlsx"   # downloaded copy (never the OneDrive file)
SP_CHECK_EVERY_SEC <- 60                     # at most one SharePoint check per minute

# Credentials: the same Entra app registration as the sign-in, read from
# entra.env by auth.R (ENTRA$tenant / client_id / secret). Nothing extra
# to set up, and no secrets in this file.
SP_SYNC <- all(nzchar(c(ENTRA$tenant, ENTRA$client_id, ENTRA$secret))) &&
  (identical(Sys.getenv("R_CONFIG_ACTIVE"), "shinyapps") ||   # set by shinyapps.io
   identical(Sys.getenv("DC_SP_SYNC"), "1"))                  # manual override for testing

# Bump this whenever the import/parsing logic changes. It is part of the
# import signature, so the next launch re-imports DC.xlsx even if the file
# itself has not changed.
# Bumped so the next start re-imports once with the current rules
# ("6": empty sheet rows - no operator, no location - are skipped).
IMPORT_SCHEMA_VERSION <- "6"

# Largest master workbook the app will try to read. The real file is well
# under 1 MB; anything near this size is the wrong file.
MAX_MASTER_MB <- 25

# Automatic imports (app start, SharePoint sync) refuse a workbook that would
# drop more than half of the sites: that is almost always a half-saved or wrong
# file, and importing it would blank the dashboard for everyone. The manual
# "Refresh from DC.xlsx" button (password protected) still imports it.
SHRINK_GUARD_MIN_SITES <- 20     # only guard once there is real data to protect
SHRINK_GUARD_RATIO     <- 0.5

## carto map api key
CARTO_KEY <- Sys.getenv("CARTO_API_KEY")
if (!nzchar(CARTO_KEY) && file.exists("carto_key.txt")) {
  CARTO_KEY <- trimws(readLines("carto_key.txt", n = 1, warn = FALSE))
}
CARTO_POSITRON_URL <- paste0(
  "https://{s}.basemaps.cartocdn.com/dark_all/{z}/{x}/{y}{r}.png",
  if (nzchar(CARTO_KEY)) paste0("?key=", CARTO_KEY) else ""
)
CARTO_ATTRIBUTION <- paste0(
  '&copy; <a href="https://www.openstreetmap.org/copyright">OpenStreetMap</a> ',
  'contributors &copy; <a href="https://carto.com/attributions">CARTO</a>'
)

## Satellite view: place-name labels drawn on top of the imagery.
## Uses the same Carto key as the regular map (carto_key.txt).
CARTO_LABELS_URL <- paste0(
  "https://{s}.basemaps.cartocdn.com/dark_only_labels/{z}/{x}/{y}{r}.png",
  if (nzchar(CARTO_KEY)) paste0("?key=", CARTO_KEY) else ""
)

# ---------- Basemap switch ----------
# The first name is the default every map opens on.
BASEMAP_DEFAULT   <- "Map"
BASEMAP_SATELLITE <- "Satellite"

# Password required for "Refresh from DC.xlsx" and "Restore version".
# SECURITY: there is deliberately NO default password in the code. It comes
# from the DC_REFRESH_PASSWORD environment variable; the easiest place to set
# it is a line in entra.env (auth.R loads that file before this line runs):
#     DC_REFRESH_PASSWORD=choose-something-long
# If it is not set, refresh and restore are switched off ("fail closed")
# instead of falling back to a password anyone could read in the source.
REFRESH_PASSWORD <- Sys.getenv("DC_REFRESH_PASSWORD", unset = "")
REFRESH_ENABLED  <- nzchar(REFRESH_PASSWORD)
if (!REFRESH_ENABLED) {
  cat("NOTE: DC_REFRESH_PASSWORD is not set, so 'Refresh from DC.xlsx' and",
      "'Restore version' are switched off.\n")
}
REFRESH_MAX_TRIES <- 5L   # wrong passwords allowed per browser session

# ---------- Quarter columns ----------
# Any sheet column whose header looks like "Q3 2026" is an upcoming-capacity
# column. There is no fixed list: the sheet decides.

QUARTER_PATTERN <- "^Q[1-4] \\d{4}$"

# ---------- Optional master-file columns ----------

MASTER_OPTIONAL_COLS <- c(
  "Market", "Address", "City", "State/Province", "Region", "Capacity Upload date",
  "Utility Rate ($/kWh)", "Price ($/kW)", "Cooling", "PUE",
  "Tax Incentives", "Deal Reg", "Notes", "Contacts"
)

# ---------- Country centroids (used only when a row has no city) ----------

country_centroids <- tribble(
  ~Country,               ~Latitude, ~Longitude,
  "United States",          39.5,      -98.5,
  "Canada",                 56.1,     -106.3,
  "United Kingdom",         54.0,       -2.0,
  "Ireland",                53.4,       -8.2,
  "Germany",                51.2,       10.4,
  "France",                 46.6,        2.2,
  "Netherlands",            52.1,        5.3,
  "Spain",                  40.0,       -4.0,
  "Italy",                  42.8,       12.6,
  "Sweden",                 62.0,       15.0,
  "Norway",                 60.5,        8.5,
  "Poland",                 52.0,       19.0,
  "Switzerland",            46.8,        8.2,
  "Portugal",               39.6,       -8.0,
  "Belgium",                50.6,        4.7,
  "Denmark",                56.0,       10.0,
  "Finland",                64.0,       26.0,
  "Singapore",               1.35,     103.8,
  "Japan",                  36.2,      138.3,
  "India",                  22.0,       79.0,
  "Australia",             -25.3,      133.8,
  "Brazil",                -14.2,      -51.9,
  "Mexico",                 23.6,     -102.5,
  "United Arab Emirates",   24.0,       54.0,
  "South Korea",            36.5,      127.8,
  "China",                  35.9,      104.2,
  "Hong Kong",              22.3,      114.2,
  "Vietnam",                14.1,      108.3,
  "Indonesia",              -0.8,      113.9,
  "Thailand",               15.9,      101.0,
  "Malaysia",                4.2,      101.9,
  "Saudi Arabia",           24.0,       45.0,
  "South Africa",          -30.6,       22.9,
  "Uruguay",               -32.5,      -55.8,
  "Sweden/Norway",          61.3,       11.8
)

MANUAL_COORDS <- tribble(
  ~key,                           ~Latitude, ~Longitude,
  "Santa Clara|CA|United States",  37.3541,  -121.9552
)

# ============================================================
# SMALL GENERAL HELPERS
# ============================================================

`%||%` <- function(a, b) if (is.null(a)) b else a

esc_html <- function(x) htmltools::htmlEscape(enc2utf8(as.character(x)))

# ============================================================
# QUARTER HELPERS
# ============================================================

# "Q2 2027" -> 2027-04-01
quarter_to_date <- function(q) {
  m <- str_match(q, "^Q([1-4])\\s+(\\d{4})$")
  qn <- as.integer(m[, 2])
  yr <- as.integer(m[, 3])
  month <- (qn - 1L) * 3L + 1L
  
  as.Date(ifelse(
    is.na(qn) | is.na(yr),
    NA_character_,
    sprintf("%04d-%02d-01", yr, month)
  ))
}

# 2027-04-01 -> "Q2 2027"
quarter_label <- function(d) {
  m <- as.integer(format(d, "%m"))
  ifelse(is.na(d), NA_character_, paste0("Q", (m - 1L) %/% 3L + 1L, " ", format(d, "%Y")))
}

# First day of the quarter that contains `d` (today by default)
current_quarter_start <- function(d = Sys.Date()) {
  m <- as.integer(format(d, "%m"))
  y <- as.integer(format(d, "%Y"))
  as.Date(sprintf("%04d-%02d-01", y, (m - 1L) %/% 3L * 3L + 1L))
}

# ============================================================
# MW FORMATTING HELPERS (estimate + min-max range text)
# ============================================================

# Exact number, never rounded for display: 0.471 -> "0.471", 18.25 -> "18.25".
# (round(, 6) only removes floating-point noise such as 0.47100000000000003)
num_exact <- function(x) {
  vapply(x, function(v) {
    if (is.na(v)) return("\u2013")
    format(round(v, 6), big.mark = ",", scientific = FALSE, digits = 15,
           drop0trailing = TRUE, trim = TRUE)
  }, character(1), USE.NAMES = FALSE)
}

fmt_mw <- function(x) num_exact(x)

# Capacity with the natural unit, exact: 0.471 -> "471 kW", 18.25 -> "18.25 MW".
# Used by the client PDF so a 471 kW site never reads as "0.5 MW".
cap_unit <- function(x) ifelse(!is.na(x) & x != 0 & abs(x) < 1, "kW", "MW")
cap_num  <- function(x) num_exact(ifelse(cap_unit(x) == "kW", x * 1000, x))
fmt_cap  <- function(x) paste(cap_num(x), cap_unit(x))

# "20\u201340" when there is a real range, "" when min == max or unknown
mw_span_txt <- function(lo, hi) {
  ifelse(
    is.na(lo) | is.na(hi) | abs(hi - lo) < 0.05,
    "",
    paste0(fmt_mw(lo), "\u2013", fmt_mw(hi))
  )
}

# "30 MW (range 20\u201340 MW)" or "18 MW"
mw_range_txt <- function(est, lo, hi) {
  span <- mw_span_txt(lo, hi)
  as.character(ifelse(
    is.na(est),
    "No data",
    paste0(fmt_mw(est), " MW", ifelse(nzchar(span), paste0(" (range ", span, " MW)"), ""))
  ))
}

# ============================================================
# CAPACITY PARSING
# ============================================================
# Reads free text such as:
#   "20-40 MW"                          -> min 20, max 40, est 30
#   "3 MW + 6 MW"                       -> 9
#   "Phase 1: 18 MW, Phase 2: 24 MW"    -> 42   (phase numbers are not MW)
#   "1.2 GW"                            -> 1,200
#   "500 kW"                            -> 0.5
#   "1,200 MW"                          -> 1,200
#   "20-40"  (no unit)                  -> 30   (the column is "MW")
# Every value is returned as min / max / estimate (midpoint) plus a
# plain-English flag when the text could not be read cleanly.

CAP_UNIT <- "(?:gigawatts?|megawatts?|kilowatts?|mwe|mva|gw|mw|kw)"
CAP_NUM  <- "\\d+(?:\\.\\d+)?"

# number [unit] [ - | to  number [unit] ]
CAP_TOKEN_RE <- regex(
  paste0(
    "(", CAP_NUM, ")\\s*(", CAP_UNIT, "\\b)?",
    "(?:\\s*(?:-|\u2013|\u2014|\\bto\\b)\\s*(", CAP_NUM, ")\\s*(", CAP_UNIT, "\\b)?)?"
  ),
  ignore_case = TRUE
)

# "Phase 2", "Building 3", "Q3" ... labels whose numbers are not capacity
CAP_LABEL_RE <- regex(
  paste0(
    "\\b(?:phase|stage|building|bldg|block|hall|module|tranche|campus|site|unit|pod|suite|floor|level|q)",
    "\\s*#?\\s*\\d+(?:\\s*(?:&|/|and)\\s*\\d+|-\\d+)?"
  ),
  ignore_case = TRUE
)

CAP_NOISE_RE <- regex(
  "\\b(?:approx(?:imately)?|est(?:imated)?|about|circa|around|roughly)\\b\\.?",
  ignore_case = TRUE
)

# Wording that makes the number unreliable on its own
CAP_AMBIG_STRONG_RE <- regex(
  "\\b(?:or|up to|at least|at most|min|max|minimum|maximum)\\b|\\d\\s*[x\u00d7]\\s*\\d",
  ignore_case = TRUE
)
# Wording that may mean numbers overlap (only matters with 2+ numbers)
CAP_AMBIG_MULTI_RE <- regex(
  "\\b(?:incl\\w*|of which|total|subtotal)\\b|\\([^)]*\\d",
  ignore_case = TRUE
)

cap_unit_factor <- function(u) {
  u <- str_to_lower(u)
  case_when(
    is.na(u) ~ 1,
    str_starts(u, "g") ~ 1000,
    str_starts(u, "k") ~ 0.001,
    TRUE ~ 1
  )
}

parse_capacity_one <- function(val) {
  none <- list(min = NA_real_, max = NA_real_, est = NA_real_, flag = NA_character_)
  
  if (length(val) != 1 || is.na(val)) return(none)
  s <- str_squish(as.character(val))
  if (!nzchar(s)) return(none)
  
  # 1,200 -> 1200 (thousands separator only), then drop labels and filler words
  s <- str_replace_all(s, "(?<=\\d),(?=\\d{3}(?!\\d))", "")
  s <- str_replace_all(s, CAP_LABEL_RE, " ")
  s <- str_replace_all(s, CAP_NOISE_RE, " ")
  s <- str_squish(s)
  
  no_number <- function() {
    r <- none
    r$flag <- "No number found"
    r
  }
  
  m <- str_match_all(s, CAP_TOKEN_RE)[[1]]
  if (nrow(m) == 0) return(no_number())
  
  blank_to_na <- function(x) {
    x[!is.na(x) & !nzchar(x)] <- NA_character_
    x
  }
  
  lo_v <- as.numeric(m[, 2])
  hi_v <- suppressWarnings(as.numeric(m[, 4]))
  hi_v <- ifelse(is.na(hi_v), lo_v, hi_v)
  u1 <- blank_to_na(m[, 3])
  u2 <- blank_to_na(m[, 5])
  
  has_unit <- !is.na(u1) | !is.na(u2)
  
  # A bare 4-digit number between 1990 and 2100 is a year, not capacity
  is_year <- !has_unit &
    lo_v == round(lo_v) & hi_v == round(hi_v) &
    lo_v >= 1990 & hi_v <= 2100
  keep <- !is_year
  
  if (!any(keep)) return(no_number())
  
  flags <- character(0)
  
  if (any(keep & has_unit)) {
    # Explicit units win. Stray unit-less numbers (e.g. "18 MW + 6") are
    # ignored rather than guessed, and flagged.
    dropped <- keep & !has_unit
    if (any(dropped)) {
      flags <- c(flags, paste0(
        "Ignored number(s) without a unit: ", paste(lo_v[dropped], collapse = ", ")
      ))
    }
    keep <- keep & has_unit
  } else if (str_detect(s, "[A-Za-z]")) {
    flags <- c(flags, "No unit stated - assumed MW")
  }
  
  lo_mw <- lo_v * cap_unit_factor(coalesce(u1, u2))
  hi_mw <- hi_v * cap_unit_factor(coalesce(u2, u1))
  tok_min <- pmin(lo_mw, hi_mw)[keep]
  tok_max <- pmax(lo_mw, hi_mw)[keep]
  n_tok <- sum(keep)
  
  strong <- str_extract(s, CAP_AMBIG_STRONG_RE)
  if (!is.na(strong)) {
    flags <- c(flags, paste0("Ambiguous wording ('", strong, "') - check the value"))
  } else if (n_tok > 1 && !is.na(str_extract(s, CAP_AMBIG_MULTI_RE))) {
    flags <- c(flags, "Numbers may overlap (total / incl. / bracketed) - check the value")
  }
  
  mn <- sum(tok_min)
  mx <- sum(tok_max)
  
  if (mx >= 5000) flags <- c(flags, "Very large (5,000+ MW) - check the units")
  
  list(
    min = mn,
    max = mx,
    est = (mn + mx) / 2,
    flag = if (length(flags) > 0) paste(flags, collapse = "; ") else NA_character_
  )
}

# Vectorised version: one row per input value
parse_capacity_detail <- function(x) {
  res <- lapply(as.character(x), parse_capacity_one)
  
  tibble(
    MW_min = vapply(res, function(r) r$min, numeric(1)),
    MW_max = vapply(res, function(r) r$max, numeric(1)),
    MW_est = vapply(res, function(r) r$est, numeric(1)),
    Flag   = vapply(res, function(r) r$flag, character(1))
  )
}


# "$150-$180/kW" -> 165 | "$200" -> 200 | blank -> NA
parse_price <- function(x) {
  vapply(as.character(x), function(v) {
    if (is.na(v)) return(NA_real_)
    nums <- str_extract_all(str_replace_all(v, ",", ""), "[0-9]+\\.?[0-9]*")[[1]]
    if (length(nums) == 0) NA_real_ else mean(as.numeric(nums))
  }, numeric(1), USE.NAMES = FALSE)
}

# ============================================================
# SEARCH HELPERS
#   equinix texas     -> every word must match somewhere in the row
#   "digital realty"  -> exact phrase
# ============================================================

parse_search_terms <- function(term) {
  term <- str_to_lower(term)
  
  m <- str_match_all(term, '"([^"]*)"?')[[1]]
  phrases <- if (nrow(m) > 0) trimws(m[, 2]) else character(0)
  phrases <- phrases[nzchar(phrases)]
  
  rest <- trimws(str_replace_all(term, '"[^"]*"?', " "))
  words <- if (nzchar(rest)) str_split(rest, "\\s+")[[1]] else character(0)
  words <- words[nzchar(words)]
  
  c(phrases, words)
}

# Zoom a leaflet map (or proxy) to a set of points.
fit_points <- function(map, lat, lng) {
  ok <- is.finite(lat) & is.finite(lng)
  lat <- lat[ok]
  lng <- lng[ok]
  
  if (length(lat) == 0) return(map)
  
  if (min(lat) == max(lat) && min(lng) == max(lng)) {
    map %>% setView(lng = lng[1], lat = lat[1], zoom = 9)
  } else {
    map %>% fitBounds(min(lng), min(lat), max(lng), max(lat))
  }
}

# ============================================================
# DATABASE HELPERS
# ============================================================

get_con <- function() {
  con <- dbConnect(RSQLite::SQLite(), DB_PATH)
  # If another session is in the middle of an import or a restore, wait up to
  # 5 seconds for it instead of failing at once with "database is locked".
  try(suppressWarnings(dbGetQuery(con, "PRAGMA busy_timeout = 5000")), silent = TRUE)
  con
}

# ---------- Read cache ----------
# Every browser session used to re-read the same tables from SQLite when it
# opened. The tables only change on an import or a restore, so the result of
# each read is kept in memory and reused until the database file changes
# (its size and modified-time are the "has it changed?" check). This also
# makes the once-a-minute "did a colleague update the data?" check free.
.db_cache <- new.env(parent = emptyenv())

db_stamp <- function() {
  fi <- file.info(DB_PATH)
  paste(fi$size, format(as.numeric(fi$mtime), digits = 20))
}

db_cached <- function(name, loader) {
  stamp <- db_stamp()                 # taken BEFORE reading, so a write that
  hit <- .db_cache[[name]]            # lands mid-read is noticed next time
  if (!is.null(hit) && identical(hit$stamp, stamp)) return(hit$value)
  value <- loader()
  assign(name, list(stamp = stamp, value = value), envir = .db_cache)
  value
}

db_cache_clear <- function() rm(list = ls(.db_cache), envir = .db_cache)

# Names of the per-version snapshot tables. Table names cannot be passed to
# SQL as "?" parameters, so instead the version is forced to a plain whole
# number here; nothing else can ever end up inside a table name.
history_table <- function(v, pipeline = FALSE) {
  v <- suppressWarnings(as.integer(v))
  if (length(v) != 1 || is.na(v) || v < 1L) stop("Invalid version number.")
  paste0(if (pipeline) "dc_pipeline_history_v" else "dc_history_v", v)
}

# Checks a workbook before it is read or allowed to replace the last good
# copy: it must exist, have content, be a sensible size and really be an
# .xlsx file (those are zip files, which always start with the bytes "PK").
validate_master_file <- function(path) {
  if (!file.exists(path)) {
    stop("Could not find ", path, ". Make sure it is in the same folder as app.R.",
         call. = FALSE)
  }
  size <- file.info(path)$size
  if (is.na(size) || size == 0) {
    stop(path, " is empty (0 bytes). If it lives in OneDrive, open it once so it ",
         "finishes downloading, then try again.", call. = FALSE)
  }
  if (size > MAX_MASTER_MB * 1024^2) {
    stop(path, " is ", round(size / 1024^2), " MB, larger than the ", MAX_MASTER_MB,
         " MB limit. That does not look like the capacity workbook.", call. = FALSE)
  }
  magic <- readBin(path, "raw", n = 2)
  if (!identical(magic, as.raw(c(0x50, 0x4B)))) {
    stop(path, " is not an .xlsx workbook. It may be an old .xls file, a CSV, ",
         "or an error page saved under the wrong name.", call. = FALSE)
  }
  invisible(TRUE)
}

initialize_database <- function() {
  con <- get_con()
  on.exit(dbDisconnect(con), add = TRUE)
  
  if (!"dc_meta" %in% dbListTables(con)) {
    dbWriteTable(
      con, "dc_meta",
      tibble(
        version = integer(), timestamp = character(), note = character(),
        n_rows = integer(), n_pipeline_rows = integer()
      ),
      overwrite = TRUE
    )
  }
  
  if (!"dc_current" %in% dbListTables(con)) {
    dbWriteTable(
      con, "dc_current",
      tibble(
        Operator = character(), City = character(), State = character(),
        Country = character(), Region = character(), Capacity = character(),
        Capacity_MW_est = double(), Capacity_MW_min = double(),
        Capacity_MW_max = double(), Capacity_Flag = character(),
        Utility_Rate = character(),
        Price_per_kW = character(), Cooling = character(), PUE = double(),
        Tax_Incentives = character(), Deal_Reg = character(),
        Notes = character(), Contacts = character(), is_us = logical(),
        City_clean = character(), Latitude = double(), Longitude = double()
      ),
      overwrite = TRUE
    )
  }
  
  if (!"dc_pipeline_current" %in% dbListTables(con)) {
    dbWriteTable(
      con, "dc_pipeline_current",
      tibble(
        Operator = character(), City_clean = character(), State = character(),
        Country = character(), Region = character(), is_us = logical(),
        Quarter = character(), Quarter_Date = character(),
        MW_available = double(), MW_min = double(), MW_max = double(),
        Latitude = double(), Longitude = double()
      ),
      overwrite = TRUE
    )
  }
  
  if (!"geocode_cache" %in% dbListTables(con)) {
    dbWriteTable(
      con, "geocode_cache",
      tibble(key = character(), Latitude = double(), Longitude = double()),
      overwrite = TRUE
    )
  }
}

initialize_database()

# ============================================================
# MASTER EXCEL CLEANING
# ============================================================

clean_master_df <- function(raw) {
  names(raw) <- str_squish(names(raw))

  # ---- Accept common spellings of the pricing headers ----
  header_alias <- c(
    "Price ($/kWh)" = "Price ($/kW)", "Price per kW" = "Price ($/kW)",
    "Utility Rate" = "Utility Rate ($/kWh)", "Utility Rate ($/kW)" = "Utility Rate ($/kWh)"
  )
  for (a in names(header_alias)) {
    if (a %in% names(raw) && !header_alias[[a]] %in% names(raw)) {
      names(raw)[names(raw) == a] <- header_alias[[a]]
    }
  }

  # ---- Quarter columns come from the sheet itself, sorted by date ----
  q_idx <- str_detect(names(raw), regex(QUARTER_PATTERN, ignore_case = TRUE))
  names(raw)[q_idx] <- str_to_upper(names(raw)[q_idx])
  quarter_cols <- names(raw)[q_idx]
  quarter_cols <- quarter_cols[order(quarter_to_date(quarter_cols))]
  
  required_cols <- c("DC Operator", "Country", "Total Capacity (MW)")
  missing_req <- setdiff(required_cols, names(raw))
  
  if (length(missing_req) > 0) {
    stop(paste(
      "Master file is missing required columns:",
      paste(missing_req, collapse = ", ")
    ))
  }
  
  for (col in MASTER_OPTIONAL_COLS) {
    if (!col %in% names(raw)) raw[[col]] <- NA_character_
  }
  
  raw <- raw %>%
    mutate(across(everything(), ~ na_if(str_trim(as.character(.x)), ""))) %>%
    mutate(row_id = row_number())

  # ---- Skip empty spreadsheet rows ----
  # A row with NO operator and NO location (country, market, city) is not
  # a site - it is an empty row in the sheet. Those are skipped.
  #
  # Every row WITH an operator is kept, even with no city or state: some
  # operators only share a region (e.g. Patmos: "Mid-West") until a client
  # is signed, and those sites must be counted and shown.
  #
  # row_id is set above, so "Excel row" numbers still match the sheet.
  is_empty_row <- is.na(raw$`DC Operator`) & is.na(raw$Country) &
    is.na(raw$Market) & is.na(raw$City)
  other_cols <- setdiff(names(raw), c("DC Operator", "Country", "Market", "City", "row_id"))
  has_other_text <- rowSums(!is.na(as.matrix(raw[other_cols]))) > 0

  # A skipped row that still has something typed in it (e.g. a note that
  # slipped onto its own row) is listed under Data quality check for review.
  flags_skipped <- tibble(
    Excel_Row = raw$row_id[is_empty_row & has_other_text] + 1L,
    Operator = NA_character_,
    Market = NA_character_,
    Field = "Whole row",
    Value_in_sheet = NA_character_,
    Read_as = "Not imported",
    Issue = "Row has text but no operator or location - did it belong to the row above?"
  )

  raw <- raw[!is_empty_row, , drop = FALSE]

  if (nrow(raw) == 0) {
    stop("Master file has no rows with an operator or a location. ",
         "Check that the inventory is the first sheet of the workbook.")
  }

  
  # ---- Current capacity: min / max / estimate + review flag ----
  cap <- parse_capacity_detail(raw$`Total Capacity (MW)`)
  
  # Market = what users see/filter by. City = real city, used only for geocoding.
  current <- raw %>%
    transmute(
      row_id,
      Operator = `DC Operator`,
      Market = Market,
      City = City,
      Geo_City = coalesce(City, Market),
      Address = Address,
      State = `State/Province`,
      Country = Country,
      Region = Region,
      Capacity = `Total Capacity (MW)`,
      Capacity_MW_est = cap$MW_est,
      Capacity_MW_min = cap$MW_min,
      Capacity_MW_max = cap$MW_max,
      Capacity_Flag = cap$Flag,
      Utility_Rate = `Utility Rate ($/kWh)`,
      Price_per_kW = `Price ($/kW)`,
      Cooling = Cooling,
      PUE = suppressWarnings(as.numeric(PUE)),
      Tax_Incentives = `Tax Incentives`,
      Deal_Reg = `Deal Reg`,
      Notes = Notes,
      Contacts = Contacts,
      # FALSE (not NA) when the country is blank, so filters never see NA
      is_us = !is.na(Country) & Country == "United States",
      City_clean = coalesce(Market, City,
                            paste0(coalesce(Country, "Unknown location"), " (no city provided)"))
    )
  
  flags_current <- tibble(
    Excel_Row = raw$row_id + 1L,
    Operator = raw$`DC Operator`,
    Market = coalesce(raw$Market, raw$City, raw$Country),
    Field = "Total Capacity (MW)",
    Value_in_sheet = raw$`Total Capacity (MW)`,
    Read_as = mw_range_txt(cap$MW_est, cap$MW_min, cap$MW_max),
    Issue = cap$Flag
  ) %>%
    filter(!is.na(Issue))
  
  # ---- Upcoming capacity (one row per site x quarter) ----
  empty_pipeline <- tibble(
    row_id = integer(), Operator = character(), City_clean = character(),
    State = character(), Country = character(), Region = character(),
    is_us = logical(), Quarter = character(), Quarter_Date = as.Date(character()),
    MW_available = double(), MW_min = double(), MW_max = double()
  )
  
  pipeline <- empty_pipeline
  flags_pipeline <- tibble(
    Excel_Row = integer(), Operator = character(), Market = character(),
    Field = character(), Value_in_sheet = character(),
    Read_as = character(), Issue = character()
  )
  
  if (length(quarter_cols) > 0) {
    pipeline_meta <- raw %>%
      transmute(
        row_id,
        Operator = `DC Operator`,
        City = City,
        State = `State/Province`,
        Country = Country,
        Region = Region,
        is_us = !is.na(Country) & Country == "United States",
        City_clean = coalesce(Market, City,
                              paste0(coalesce(Country, "Unknown location"), " (no city provided)"))
      )
    
    pipeline_cells <- bind_cols(pipeline_meta, raw %>% select(all_of(quarter_cols))) %>%
      pivot_longer(
        cols = all_of(quarter_cols),
        names_to = "Quarter",
        values_to = "raw_val"
      ) %>%
      filter(!is.na(raw_val))
    
    pq <- parse_capacity_detail(pipeline_cells$raw_val)
    
    pipeline_cells <- pipeline_cells %>%
      mutate(
        MW_available = pq$MW_est,
        MW_min = pq$MW_min,
        MW_max = pq$MW_max,
        Cap_Flag = pq$Flag,
        Quarter_Date = quarter_to_date(Quarter)
      )
    
    flags_pipeline <- pipeline_cells %>%
      filter(!is.na(Cap_Flag)) %>%
      transmute(
        Excel_Row = row_id + 1L,
        Operator,
        Market = City_clean,
        Field = Quarter,
        Value_in_sheet = raw_val,
        Read_as = mw_range_txt(MW_available, MW_min, MW_max),
        Issue = Cap_Flag
      )
    
    pipeline <- pipeline_cells %>%
      filter(!is.na(MW_available)) %>%
      select(
        row_id, Operator, City_clean, State, Country, Region,
        is_us, Quarter, Quarter_Date, MW_available, MW_min, MW_max
      )
  }
  
  flags <- bind_rows(flags_current, flags_pipeline, flags_skipped) %>%
    arrange(Excel_Row)
  
  list(current = current, pipeline = pipeline, flags = flags, quarters = quarter_cols)
}

# ============================================================
# GEOCODING
# ============================================================

load_geocode_cache <- function() {
  con <- get_con()
  on.exit(dbDisconnect(con), add = TRUE)
  
  if (!"geocode_cache" %in% dbListTables(con)) {
    return(tibble(key = character(), Latitude = double(), Longitude = double()))
  }
  
  dbReadTable(con, "geocode_cache") %>% as_tibble()
}

save_geocode_cache <- function(cache_df) {
  con <- get_con()
  on.exit(dbDisconnect(con), add = TRUE)
  dbWriteTable(con, "geocode_cache", cache_df, overwrite = TRUE)
}

# Real city used for geocoding (falls back to Market, then to old City_clean data)
geo_city <- function(df) {
  gc   <- if ("Geo_City" %in% names(df)) df$Geo_City else rep(NA_character_, nrow(df))
  city <- if ("City" %in% names(df)) df$City else rep(NA_character_, nrow(df))
  coalesce(gc, city)
}

# Address rows get their own cache key; all others stay city-level.
geo_key <- function(df) {
  addr <- if ("Address" %in% names(df)) df$Address else rep(NA_character_, nrow(df))
  gc <- geo_city(df)
  ifelse(
    !is.na(addr),
    paste("ADDR", addr, gc, df$State, df$Country, sep = "|"),
    paste(gc, df$State, df$Country, sep = "|")
  )
}

geocode_current <- function(current_df, existing_current = NULL, progress_fn = NULL) {
  if (!"Address" %in% names(current_df)) current_df$Address <- NA_character_
  current_df$Geo_City <- geo_city(current_df)
  cache <- load_geocode_cache()
  
  if (!is.null(existing_current) &&
      all(c("State", "Country", "Latitude", "Longitude") %in% names(existing_current)) &&
      any(c("Geo_City", "City") %in% names(existing_current))) {
    existing_coords <- existing_current %>%
      filter(!is.na(Latitude), !is.na(Longitude)) %>%
      mutate(key = geo_key(.), Latitude = as.numeric(Latitude), Longitude = as.numeric(Longitude)) %>%
      select(key, Latitude, Longitude) %>%
      distinct(key, .keep_all = TRUE)
    cache <- bind_rows(cache, existing_coords) %>% distinct(key, .keep_all = TRUE)
  }
  
  # Hand-verified coordinates always win
  cache <- bind_rows(MANUAL_COORDS, cache) %>% distinct(key, .keep_all = TRUE)
  
  to_geocode <- current_df %>%
    filter(!is.na(Geo_City)) %>%
    mutate(key = geo_key(.)) %>%
    distinct(key, .keep_all = TRUE) %>%
    filter(!key %in% cache$key)
  
  new_rows <- tibble()
  if (nrow(to_geocode) > 0 && requireNamespace("tidygeocoder", quietly = TRUE)) {
    for (i in seq_len(nrow(to_geocode))) {
      r <- to_geocode[i, ]
      addr <- paste(na.omit(c(r$Address, r$Geo_City, r$State, r$Country)), collapse = ", ")
      if (!is.null(progress_fn)) progress_fn(i, nrow(to_geocode), addr)
      
      res <- tryCatch(tidygeocoder::geo(address = addr, method = "osm", quiet = TRUE),
                      error = function(e) NULL)
      if (!is.null(res) && nrow(res) > 0 && !is.na(res$lat[1]) && !is.na(res$long[1])) {
        new_rows <- bind_rows(new_rows, tibble(
          key = r$key, Latitude = as.numeric(res$lat[1]), Longitude = as.numeric(res$long[1])))
        cat(sprintf("  -> %s : %.4f, %.4f\n", addr, res$lat[1], res$long[1]))
      }
      Sys.sleep(1)
    }
  }
  
  if (nrow(new_rows) > 0) {
    cache <- bind_rows(cache, new_rows) %>% distinct(key, .keep_all = TRUE)
    save_geocode_cache(cache)
  }
  
  current_df %>%
    mutate(key = geo_key(.), city_key = paste(Geo_City, State, Country, sep = "|")) %>%
    left_join(cache %>% select(key, Latitude, Longitude), by = "key") %>%
    left_join(cache %>% select(city_key = key, City_Lat = Latitude, City_Lon = Longitude),
              by = "city_key") %>%
    left_join(country_centroids %>% rename(Country_Lat = Latitude, Country_Lon = Longitude),
              by = "Country") %>%
    mutate(
      Latitude = case_when(
        !is.na(Latitude) ~ Latitude,
        !is.na(City_Lat) ~ City_Lat,
        is.na(Geo_City) & !is.na(Country_Lat) ~ Country_Lat,
        TRUE ~ NA_real_),
      Longitude = case_when(
        !is.na(Longitude) ~ Longitude,
        !is.na(City_Lon) ~ City_Lon,
        is.na(Geo_City) & !is.na(Country_Lon) ~ Country_Lon,
        TRUE ~ NA_real_)
    ) %>%
    select(-key, -city_key, -City_Lat, -City_Lon, -Country_Lat, -Country_Lon)
}

# ============================================================
# DATABASE READ FUNCTIONS
# ============================================================

load_current <- function() db_cached("current", function() {
  con <- get_con()
  on.exit(dbDisconnect(con), add = TRUE)

  df <- dbReadTable(con, "dc_current") %>% as_tibble()

  # Always TRUE/FALSE: older data stored NA for rows with a blank country
  df$is_us <- if ("is_us" %in% names(df)) coalesce(as.logical(df$is_us), FALSE) else FALSE
  
  defaults <- list(
    Operator = NA_character_, Market = NA_character_, Address = NA_character_,
    City = NA_character_, Geo_City = NA_character_,
    State = NA_character_, Country = NA_character_, Region = NA_character_,
    Capacity = NA_character_, Capacity_MW_est = NA_real_,
    Capacity_MW_min = NA_real_, Capacity_MW_max = NA_real_,
    Capacity_Flag = NA_character_,
    Utility_Rate = NA_character_, Price_per_kW = NA_character_,
    Cooling = NA_character_, PUE = NA_real_, Tax_Incentives = NA_character_,
    Deal_Reg = NA_character_, Notes = NA_character_, Contacts = NA_character_,
    City_clean = NA_character_, Latitude = NA_real_, Longitude = NA_real_
  )
  
  for (col in names(defaults)) {
    if (!col %in% names(df)) df[[col]] <- defaults[[col]]
  }
  
  # Older snapshots have no min/max: fall back to the single estimate
  df$Capacity_MW_min <- coalesce(df$Capacity_MW_min, df$Capacity_MW_est)
  df$Capacity_MW_max <- coalesce(df$Capacity_MW_max, df$Capacity_MW_est)
  
  df
})

empty_pipeline_tbl <- function() {
  tibble(
    Operator = character(), City_clean = character(), State = character(),
    Country = character(), Region = character(), is_us = logical(),
    Quarter = character(), Quarter_Date = as.Date(character()),
    MW_available = double(), MW_min = double(), MW_max = double(),
    Latitude = double(), Longitude = double()
  )
}

load_current_pipeline <- function() db_cached("pipeline", function() {
  con <- get_con()
  on.exit(dbDisconnect(con), add = TRUE)
  
  if (!"dc_pipeline_current" %in% dbListTables(con)) return(empty_pipeline_tbl())
  
  df <- dbReadTable(con, "dc_pipeline_current") %>% as_tibble()
  
  if (nrow(df) == 0) return(empty_pipeline_tbl())
  
  # SQLite may hand dates back as numbers (days since 1970) or as text
  if ("Quarter_Date" %in% names(df)) {
    qd <- df$Quarter_Date
    df$Quarter_Date <- if (is.numeric(qd)) as.Date(qd, origin = "1970-01-01") else as.Date(qd)
  } else {
    df$Quarter_Date <- quarter_to_date(df$Quarter)
  }
  
  df$is_us <- coalesce(as.logical(df$is_us), FALSE)
  
  if (!"Latitude" %in% names(df)) df$Latitude <- NA_real_
  if (!"Longitude" %in% names(df)) df$Longitude <- NA_real_
  
  # Older snapshots have no min/max: fall back to the single estimate
  if (!"MW_min" %in% names(df)) df$MW_min <- df$MW_available
  if (!"MW_max" %in% names(df)) df$MW_max <- df$MW_available
  df$MW_min <- coalesce(df$MW_min, df$MW_available)
  df$MW_max <- coalesce(df$MW_max, df$MW_available)
  
  df
})

list_versions <- function() db_cached("versions", function() {
  con <- get_con()
  on.exit(dbDisconnect(con), add = TRUE)

  if (!"dc_meta" %in% dbListTables(con)) return(tibble())

  dbReadTable(con, "dc_meta") %>% arrange(desc(version)) %>% as_tibble()
})

# ---------- Site activity: when each site's numbers last changed ----------
# A "site" = Operator + Market + State + Country (rows for the same site,
# e.g. several suites, are added together). Every import compares each
# site's capacity and upcoming quarters with the previous import; when
# they differ, that site's "last changed" date moves to today. Used by
# the Contact DC Operators tab to flag sites worth a check-in.

site_key_of <- function(op, mkt, st, ctry) {
  n <- function(x) str_to_lower(str_squish(coalesce(as.character(x), "")))
  paste(n(op), n(mkt), n(st), n(ctry), sep = "|")
}

site_signatures <- function(cur, pipe) {
  cur <- as_tibble(cur)
  if (!"City_clean" %in% names(cur)) cur$City_clean <- cur$City
  if (!"Capacity" %in% names(cur)) cur$Capacity <- NA_character_
  if (!"Capacity_MW_est" %in% names(cur)) cur$Capacity_MW_est <- NA_real_

  s <- cur %>%
    filter(!is.na(Operator)) %>%
    mutate(key = site_key_of(Operator, City_clean, State, Country),
           est = suppressWarnings(as.numeric(Capacity_MW_est))) %>%
    group_by(key) %>%
    summarise(cap = paste(round(sum(est, na.rm = TRUE), 3), n(),
                          paste(sort(coalesce(as.character(Capacity), "")), collapse = "/")),
              .groups = "drop")

  pipe <- as_tibble(pipe)
  q <- if (nrow(pipe) > 0 && all(c("Operator", "Quarter", "MW_available") %in% names(pipe))) {
    if (!"City_clean" %in% names(pipe)) pipe$City_clean <- NA_character_
    pipe %>%
      filter(!is.na(Operator)) %>%
      mutate(key = site_key_of(Operator, City_clean, State, Country),
             mw = suppressWarnings(as.numeric(MW_available))) %>%
      group_by(key, Quarter) %>%
      summarise(mw = round(sum(mw, na.rm = TRUE), 3), .groups = "drop") %>%
      arrange(key, Quarter) %>%
      group_by(key) %>%
      summarise(q = paste0(Quarter, "=", mw, collapse = ";"), .groups = "drop")
  } else {
    tibble(key = character(), q = character())
  }

  s %>% left_join(q, by = "key") %>% transmute(key, sig = paste(cap, coalesce(q, ""), sep = "#"))
}

# baseline = TRUE: first time we see the data, so we only know sites have been
# unchanged "since at least" this date (exact = FALSE)
update_site_activity <- function(con, cur, pipe, when, baseline = FALSE) {
  ts <- as.character(when)
  now_sig <- site_signatures(cur, pipe)

  old <- if ("site_activity" %in% dbListTables(con)) {
    dbReadTable(con, "site_activity") %>% as_tibble()
  } else {
    tibble(key = character(), sig = character(), first_seen = character(),
           last_changed = character(), exact = logical())
  }
  old$exact <- as.logical(old$exact)

  new <- now_sig %>%
    left_join(old %>% rename(old_sig = sig), by = "key") %>%
    mutate(
      is_new  = is.na(old_sig),
      changed = is_new | old_sig != sig,
      first_seen   = coalesce(first_seen, ts),
      last_changed = if_else(changed, ts, last_changed),
      exact        = if_else(changed, !(is_new & baseline), coalesce(exact, FALSE))
    ) %>%
    select(key, sig, first_seen, last_changed, exact)

  dbWriteTable(con, "site_activity", new, overwrite = TRUE)
}

# First use: rebuild the activity log from the saved version history
backfill_site_activity <- function(con) {
  tbls <- dbListTables(con)
  meta <- if ("dc_meta" %in% tbls) dbReadTable(con, "dc_meta") %>% as_tibble() else tibble()
  meta <- meta %>% filter(paste0("dc_history_v", version) %in% tbls) %>% arrange(version)

  if (nrow(meta) == 0) {
    if (!"dc_current" %in% tbls) return(invisible())
    pipe <- if ("dc_pipeline_current" %in% tbls) dbReadTable(con, "dc_pipeline_current") else tibble()
    update_site_activity(con, dbReadTable(con, "dc_current"), pipe, Sys.time(), baseline = TRUE)
    return(invisible())
  }

  for (i in seq_len(nrow(meta))) {
    v <- meta$version[i]
    pt <- paste0("dc_pipeline_history_v", v)
    pipe <- if (pt %in% tbls) dbReadTable(con, pt) else tibble()
    update_site_activity(con, dbReadTable(con, paste0("dc_history_v", v)), pipe,
                         meta$timestamp[i], baseline = (i == 1))
  }
}

# Called after every saved import (see save_new_version)
record_site_activity <- function(cur, pipe) {
  con <- get_con()
  on.exit(dbDisconnect(con), add = TRUE)
  if (!"site_activity" %in% dbListTables(con)) backfill_site_activity(con)
  else update_site_activity(con, cur, pipe, Sys.time())
}

load_site_activity <- function() {
  con <- get_con()
  on.exit(dbDisconnect(con), add = TRUE)
  if (!"site_activity" %in% dbListTables(con)) backfill_site_activity(con)
  if (!"site_activity" %in% dbListTables(con)) {
    return(tibble(key = character(), sig = character(), first_seen = character(),
                  last_changed = character(), exact = logical()))
  }
  out <- dbReadTable(con, "site_activity") %>% as_tibble()
  out$exact <- as.logical(out$exact)
  out
}

# ---------- Data-quality flags from the last import ----------

empty_flags_tbl <- function() {
  tibble(
    Excel_Row = integer(), Operator = character(), Market = character(),
    Field = character(), Value_in_sheet = character(),
    Read_as = character(), Issue = character()
  )
}

load_import_flags <- function() db_cached("flags", function() {
  con <- get_con()
  on.exit(dbDisconnect(con), add = TRUE)

  if (!"import_flags" %in% dbListTables(con)) return(empty_flags_tbl())

  dbReadTable(con, "import_flags") %>% as_tibble()
})

# ============================================================
# SAVE / RESTORE VERSION
# ============================================================

MAX_VERSIONS <- 15L

# Drops the oldest snapshots beyond `keep`. Runs inside the save transaction.
prune_history <- function(con, meta, keep = MAX_VERSIONS) {
  meta <- meta %>% arrange(desc(version))
  if (nrow(meta) <= keep) return(meta)

  for (v in meta$version[(keep + 1):nrow(meta)]) {
    for (tbl in c(history_table(v), history_table(v, pipeline = TRUE))) {
      if (dbExistsTable(con, tbl)) dbRemoveTable(con, tbl)
    }
  }
  meta[seq_len(keep), ]
}

# Makes new data live and records it in version history.
#
# Everything happens in ONE database transaction: the snapshot of the old
# data, the new live tables, the history entry, and (for an import) the
# data-quality list and the "this file is imported" signature. If anything
# fails part-way - a crash, a full disk, two people importing at once - the
# database rolls back to exactly how it was. Before, a failure in the middle
# could leave live data that did not match the history, or history tables
# with no entry in dc_meta.
#
# flags / signature: only passed by an Excel import (NULL = leave as they are).
save_new_version <- function(new_current, new_pipeline, note = "Manual update",
                             flags = NULL, signature = NULL) {
  con <- get_con()
  on.exit(dbDisconnect(con), add = TRUE)

  dbWithTransaction(con, {
    tbls <- dbListTables(con)

    meta <- if ("dc_meta" %in% tbls) {
      dbReadTable(con, "dc_meta") %>% as_tibble()
    } else {
      tibble(version = integer(), timestamp = character(), note = character(),
             n_rows = integer(), n_pipeline_rows = integer())
    }

    if (!"n_pipeline_rows" %in% names(meta)) meta$n_pipeline_rows <- NA_integer_

    next_v <- if (nrow(meta) == 0) 1L else as.integer(max(meta$version)) + 1L

    # Snapshot whatever is currently live.
    if ("dc_current" %in% tbls) {
      old_current <- dbReadTable(con, "dc_current")

      old_pipeline <- if ("dc_pipeline_current" %in% tbls) {
        dbReadTable(con, "dc_pipeline_current")
      } else {
        empty_pipeline_tbl()
      }

      dbWriteTable(con, history_table(next_v), old_current, overwrite = TRUE)
      dbWriteTable(con, history_table(next_v, pipeline = TRUE), old_pipeline, overwrite = TRUE)

      meta <- bind_rows(
        meta,
        tibble(
          version = next_v,
          timestamp = as.character(Sys.time()),
          note = paste0("Auto-snapshot before: ", note),
          n_rows = nrow(old_current),
          n_pipeline_rows = nrow(old_pipeline)
        )
      )

      next_v <- next_v + 1L
    }

    dbWriteTable(con, "dc_current", new_current, overwrite = TRUE)
    dbWriteTable(con, "dc_pipeline_current", new_pipeline, overwrite = TRUE)

    dbWriteTable(con, history_table(next_v), new_current, overwrite = TRUE)
    dbWriteTable(con, history_table(next_v, pipeline = TRUE), new_pipeline, overwrite = TRUE)

    meta <- bind_rows(
      meta,
      tibble(
        version = next_v,
        timestamp = as.character(Sys.time()),
        note = note,
        n_rows = nrow(new_current),
        n_pipeline_rows = nrow(new_pipeline)
      )
    )

    meta <- prune_history(con, meta)
    dbWriteTable(con, "dc_meta", meta, overwrite = TRUE)

    if (!is.null(flags)) dbWriteTable(con, "import_flags", flags, overwrite = TRUE)

    if (!is.null(signature)) {
      dbWriteTable(
        con, "import_state",
        tibble(signature = signature, imported_at = as.character(Sys.time())),
        overwrite = TRUE
      )
    }
  })

  db_cache_clear()

  # Housekeeping only: reclaims the space of pruned snapshots. It cannot run
  # inside a transaction, and failing (e.g. someone is reading) is harmless.
  try(dbExecute(con, "VACUUM"), silent = TRUE)

  # Remember which sites changed (Contact DC Operators tab)
  tryCatch(record_site_activity(new_current, new_pipeline),
           error = function(e) message("Site activity not updated: ", conditionMessage(e)))

  invisible(TRUE)
}

# Returns TRUE when the version was restored, FALSE when it is no longer in
# the history (only the newest MAX_VERSIONS are kept).
restore_version <- function(v) {
  tbl_name <- history_table(v)
  pipe_tbl <- history_table(v, pipeline = TRUE)

  con <- get_con()
  tbls <- dbListTables(con)

  if (!tbl_name %in% tbls) {
    dbDisconnect(con)
    return(FALSE)
  }

  old_current <- dbReadTable(con, tbl_name)
  old_pipeline <- if (pipe_tbl %in% tbls) dbReadTable(con, pipe_tbl) else empty_pipeline_tbl()

  dbDisconnect(con)

  save_new_version(old_current, old_pipeline, note = paste("Restored from version", as.integer(v)))

  TRUE
}

# ============================================================
# IMPORT CHANGE DETECTION
# ============================================================

# File hash + schema version: changing the parsing logic (bump
# IMPORT_SCHEMA_VERSION) forces one fresh import on the next launch.
file_signature <- function() {
  paste0(unname(tools::md5sum(MASTER_FILE)), "|schema", IMPORT_SCHEMA_VERSION)
}

get_stored_signature <- function() {
  con <- get_con()
  on.exit(dbDisconnect(con), add = TRUE)
  
  if (!"import_state" %in% dbListTables(con)) return(NA_character_)
  
  df <- dbReadTable(con, "import_state")
  if (nrow(df) == 0) NA_character_ else df$signature[1]
}


# ============================================================
# IMPORT DC.XLSX
# ============================================================

# allow_shrink = TRUE only for the manual, password-protected Refresh button
# (see SHRINK_GUARD_RATIO near the top).
import_master_excel <- function(progress_fn = NULL, allow_shrink = FALSE) {
  validate_master_file(MASTER_FILE)

  # Hash before reading so a mid-import edit isn't mistaken for "already imported".
  import_sig <- file_signature()

  raw <- tryCatch(
    readxl::read_excel(MASTER_FILE, col_types = "text"),
    error = function(e) {
      stop("Could not read ", MASTER_FILE, " as an Excel workbook: ",
           conditionMessage(e), call. = FALSE)
    }
  )

  parsed <- clean_master_df(raw)

  existing_current <- tryCatch(load_current(), error = function(e) NULL)

  n_old <- if (is.null(existing_current)) 0L else sum(!is.na(existing_current$Operator))
  n_new <- sum(!is.na(parsed$current$Operator))

  if (!allow_shrink && n_old >= SHRINK_GUARD_MIN_SITES && n_new < SHRINK_GUARD_RATIO * n_old) {
    stop("the workbook lists ", n_new, " sites but the dashboard has ", n_old,
         ". That looks like a half-saved or wrong file, so it was not imported. ",
         "If the drop is real, use Version History > Refresh from DC.xlsx.",
         call. = FALSE)
  }

  parsed$current <- geocode_current(
    parsed$current,
    existing_current = existing_current,
    progress_fn = progress_fn
  )

  # Each upcoming-capacity entry inherits the coordinates of its own sheet row
  parsed$pipeline <- parsed$pipeline %>%
    left_join(parsed$current %>% select(row_id, Latitude, Longitude), by = "row_id") %>%
    select(-row_id)

  parsed$current <- parsed$current %>% select(-row_id)

  # One transaction: data, history, data-quality list and import signature
  save_new_version(parsed$current, parsed$pipeline, note = "Refresh from DC.xlsx",
                   flags = parsed$flags, signature = import_sig)

  list(
    current = parsed$current,
    pipeline = parsed$pipeline,
    flags = parsed$flags,
    quarters = parsed$quarters
  )
}

# ---------- Status of the last automatic import ----------
# Automatic imports (app start, SharePoint sync) run with nobody watching.
# When one fails the app keeps the last good data, but the failure used to be
# visible only in the server log. The message is kept here and shown to each
# person when they open the dashboard, until an import succeeds again.
import_status <- new.env()
import_status$error <- NULL

# Web addresses can carry one-time access tokens (SharePoint download links
# do), so they are removed before a message is logged or shown on screen.
scrub_urls <- function(x) gsub("https?://[^[:space:]\"'<>]+", "<link removed>", x)

# `user_msg`: what colleagues see. The technical reason (HTTP codes, OAuth
# details) goes to the server log only - it means nothing to the sales team.
# Without `user_msg`, the reason itself is shown (used for workbook problems,
# whose messages are already written in plain English).
note_import_error <- function(what, e, user_msg = NULL) {
  msg <- scrub_urls(conditionMessage(e))
  import_status$error <- user_msg %||% paste0(what, " failed: ", msg)
  cat(what, "FAILED (keeping current data):", msg, "\n")
  invisible(FALSE)
}

note_import_ok <- function() {
  import_status$error <- NULL
  invisible(TRUE)
}

# ============================================================
# SHAREPOINT SYNC (published site)
#   Asks Microsoft Graph whether the workbook changed (cheap), downloads
#   it only when it did, then runs the normal import. Any failure is
#   logged and the app carries on with the data it already has.
# ============================================================

sp_state <- new.env()
sp_state$token <- NULL; sp_state$token_exp <- 0
sp_state$site_id <- NULL; sp_state$etag <- NULL; sp_state$last_check <- 0

sp_token <- function() {
  if (!is.null(sp_state$token) && Sys.time() < sp_state$token_exp - 120) return(sp_state$token)
  resp <- httr2::request(paste0("https://login.microsoftonline.com/",
                                ENTRA$tenant, "/oauth2/v2.0/token")) |>
    httr2::req_body_form(
      client_id     = ENTRA$client_id,
      client_secret = ENTRA$secret,
      scope         = "https://graph.microsoft.com/.default",
      grant_type    = "client_credentials"
    ) |>
    httr2::req_timeout(20) |>
    httr2::req_perform() |>
    httr2::resp_body_json()
  sp_state$token <- resp$access_token
  sp_state$token_exp <- Sys.time() + as.numeric(resp$expires_in %||% 3600)
  sp_state$token
}

sp_get <- function(path) {
  httr2::request(paste0("https://graph.microsoft.com/v1.0", path)) |>
    httr2::req_auth_bearer_token(sp_token()) |>
    httr2::req_timeout(20) |>
    httr2::req_perform() |>
    httr2::resp_body_json()
}

sp_enc <- function(p) {
  paste(vapply(strsplit(p, "/", fixed = TRUE)[[1]],
               function(s) utils::URLencode(s, reserved = TRUE), character(1)),
        collapse = "/")
}

# Downloads the workbook when SharePoint has a newer copy (or there is no
# local copy yet) and points MASTER_FILE at it. Errors go to the caller.
sp_fetch <- function() {
  if (is.null(sp_state$site_id)) {
    u <- httr2::url_parse(SP_SITE_URL)
    sp_state$site_id <- sp_get(paste0("/sites/", u$hostname, ":", sub("/$", "", u$path)))$id
  }
  item <- sp_get(paste0("/sites/", sp_state$site_id, "/drive/root:/", sp_enc(SP_FILE_PATH)))

  if (!identical(item$eTag, sp_state$etag) || !file.exists(SP_LOCAL_FILE)) {
    url <- item[["@microsoft.graph.downloadUrl"]]
    if (is.null(url) || !nzchar(url)) {
      stop("SharePoint did not return a download link for the workbook.")
    }

    tmp <- paste0(SP_LOCAL_FILE, ".part")
    httr2::request(url) |>
      httr2::req_timeout(60) |>
      httr2::req_perform(path = tmp)

    # Check the download BEFORE it replaces the last good copy, so a cut-off
    # download or an error page can never become the "master file".
    tryCatch(validate_master_file(tmp), error = function(e) {
      unlink(tmp)
      stop(e)
    })
    if (!file.rename(tmp, SP_LOCAL_FILE)) stop("Could not save the downloaded workbook.")

    sp_state$etag <- item$eTag
    cat("SharePoint: downloaded workbook (modified", item$lastModifiedDateTime, ")\n")
  }

  MASTER_FILE <<- SP_LOCAL_FILE
  invisible(TRUE)
}

# Returns TRUE when new data was imported
sp_sync <- function(force = FALSE) {
  if (!SP_SYNC) return(FALSE)
  if (!force && as.numeric(Sys.time()) - sp_state$last_check < SP_CHECK_EVERY_SEC) return(FALSE)
  sp_state$last_check <- as.numeric(Sys.time())

  tryCatch({
    sp_fetch()

    if (identical(file_signature(), get_stored_signature())) {
      note_import_ok()
      return(FALSE)
    }
    cat("SharePoint: workbook changed, importing...\n")
    import_master_excel()
    note_import_ok()
    TRUE
  }, error = function(e) {
    note_import_error(
      "SharePoint sync", e,
      user_msg = "Couldn't check SharePoint for a newer copy of the master workbook."
    )
    FALSE
  })
}

# ============================================================
# STARTUP IMPORT (only if DC.xlsx changed since the last import)
# ============================================================

if (SP_SYNC) sp_sync(force = TRUE)   # published site: pull the latest workbook first

if (!file.exists(MASTER_FILE)) {
  cat(MASTER_FILE, "not found at startup - using existing SQLite data only.\n")
  
} else if (identical(file_signature(), get_stored_signature())) {
  cat(MASTER_FILE, "unchanged since last import - skipping startup import.\n")
  
} else {
  cat("Importing", MASTER_FILE, "at startup...\n")
  flush.console()
  
  startup_import_result <- tryCatch({
    import_master_excel(
      progress_fn = function(i, n, addr) {
        cat(sprintf(" Geocoding %d/%d: %s\n", i, n, addr))
        flush.console()
      }
    )
  }, error = function(e) {
    note_import_error("Startup import", e)
    cat("App will start with existing SQLite data instead.\n")
    NULL
  })
  
  if (!is.null(startup_import_result)) {
    cat(sprintf(
      "Startup import complete: %d sites, %d upcoming-capacity entries, %d quarter columns.\n",
      nrow(startup_import_result$current),
      nrow(startup_import_result$pipeline),
      length(startup_import_result$quarters)
    ))
    
    fl <- startup_import_result$flags
    if (nrow(fl) > 0) {
      cat(sprintf("%d capacity entries need review (see Version History > Data quality check):\n", nrow(fl)))
      for (i in seq_len(min(nrow(fl), 10))) {
        cat(sprintf("  row %d | %s | %s | '%s' | %s\n",
                    fl$Excel_Row[i], fl$Operator[i], fl$Field[i],
                    fl$Value_in_sheet[i], fl$Issue[i]))
      }
      if (nrow(fl) > 10) cat(sprintf("  ... and %d more\n", nrow(fl) - 10))
    }
  }
}

# ============================================================
# CLIENT PDF (Upcoming Capacity, operator names hidden)
#   Built in the browser by buildClientPdf() (see EMP_PDF_JS), so it
#   needs nothing on the server (see send_client_pdf() below).
#   Logo:  www/logo.png, shown on the dark header and footer so a
#          light/white logo stays visible.
# ============================================================

CLIENT_PDF_EYEBROW  <- "Capacity Brief"
CLIENT_PDF_TITLE    <- "Upcoming Data Center Capacity"
CLIENT_PDF_SUBTITLE <- "Near-term capacity coming available across the ByteBridge partner network"
CLIENT_PDF_CTA_HEAD <- "Interested in a site?"
CLIENT_PDF_CONTACT  <- "sales@bytebt.com"
CLIENT_PDF_DISCLAIMER <- paste(
  "Confidential — for discussion purposes only.",
  "Capacity and delivery dates are indicative, subject to change",
  "and must be confirmed with ByteBridge."
)
CLIENT_PDF_LOGO <- "www/logo.png"

client_pdf_logo <- function() {
  f <- CLIENT_PDF_LOGO
  if (!file.exists(f)) return(NULL)
  mime <- if (grepl("\\.svg$", f, ignore.case = TRUE)) "image/svg+xml"
          else if (grepl("\\.jpe?g$", f, ignore.case = TRUE)) "image/jpeg"
          else "image/png"
  paste0("data:", mime, ";base64,",
         jsonlite::base64_enc(readBin(f, "raw", file.info(f)$size)))
}

# Removes any operator name from a text vector (e.g. a Market called
# "Equinix Dallas" becomes "Dallas")
scrub_operators <- function(x, operators) {
  ops <- unique(operators[!is.na(operators) & nchar(operators) >= 2])
  ops <- ops[order(-nchar(ops))]            # longest names first
  esc <- function(s) gsub("([][{}()+*^$|\\\\?.])", "\\\\\\1", s)
  for (op in ops) {
    x <- gsub(paste0("\\b", esc(op), "\\b"), "", x, ignore.case = TRUE, perl = TRUE)
  }
  x <- str_squish(gsub("^[[:space:][:punct:]]+|[[:space:][:punct:]]+$", "", x))
  ifelse(is.na(x), "", x)
}

# ---------- Report-scope text helpers ----------

# "A" | "A & B" | "A, B & C" | "A, B, C, D + 2 more"
human_list <- function(x, max_n = 4) {
  x <- unique(x[!is.na(x) & nzchar(x)])
  n <- length(x)
  if (n == 0) return("")
  if (n == 1) return(x)
  if (n > max_n) return(paste0(paste(x[1:max_n], collapse = ", "), " + ", n - max_n, " more"))
  paste0(paste(x[-n], collapse = ", "), " & ", x[n])
}

# "the United States", "the Netherlands", but "Japan"
with_the <- function(s) {
  ifelse(grepl("^(United |Netherlands|Philippines|Czech Republic|Dominican)", s),
         paste("the", s), s)
}

# Back-to-back quarters -> "Q1 2027 – Q4 2028"; otherwise a readable list
quarter_span_txt <- function(qs) {
  qs <- unique(qs[!is.na(qs)])
  if (length(qs) == 0) return("")
  d <- quarter_to_date(qs)
  o <- order(d)
  qs <- qs[o]
  d <- d[o]
  if (length(qs) == 1) return(qs)
  expected <- seq(d[1], by = "3 months", length.out = length(d))
  if (identical(as.numeric(d), as.numeric(expected))) {
    paste0(qs[1], " \u2013 ", qs[length(qs)])
  } else {
    human_list(qs, 6)
  }
}

# ---------- Client regions ----------
# USA sites use the Region you set in DC.xlsx ("South West" -> "USA – South West").
# Only if a US row has no Region does the state list below fill it in.
# Everything else rolls up to Canada / Latin America / EMEA / APAC by country.

CLIENT_PDF_US_REGIONS <- list(           # fallback only, for US rows with a blank Region
  "North West" = c("WA", "OR", "ID", "MT", "WY", "AK"),
  "South West" = c("CA", "NV", "AZ", "UT", "CO", "NM", "HI", "TX", "OK"),
  "Midwest"    = c("ND", "SD", "NE", "KS", "MN", "IA", "MO", "WI", "IL", "IN", "MI", "OH"),
  "North East" = c("ME", "NH", "VT", "MA", "RI", "CT", "NY", "NJ", "PA", "DE", "MD", "DC"),
  "South East" = c("VA", "WV", "NC", "SC", "GA", "FL", "AL", "MS", "TN", "KY", "AR", "LA")
)

CLIENT_PDF_WORLD_REGIONS <- list(
  "Canada" = c("Canada"),
  "Latin America" = c("Mexico", "Brazil", "Chile", "Colombia", "Argentina", "Uruguay", "Peru",
               "Panama", "Costa Rica", "Ecuador", "Dominican Republic", "Guatemala"),
  "EMEA"   = c("United Kingdom", "UK", "Ireland", "Germany", "France", "Netherlands", "Spain",
               "Italy", "Sweden", "Norway", "Sweden/Norway", "Poland", "Switzerland", "Portugal",
               "Belgium", "Denmark", "Finland", "Austria", "Czech Republic", "Czechia", "Greece",
               "Iceland", "Luxembourg", "Romania", "Hungary", "Bulgaria", "Croatia", "Serbia",
               "Turkey", "Israel", "United Arab Emirates", "UAE", "Saudi Arabia", "Qatar",
               "Bahrain", "Oman", "Kuwait", "Egypt", "Morocco", "South Africa", "Kenya", "Nigeria"),
  "APAC"   = c("Australia", "New Zealand", "Japan", "South Korea", "Korea", "China", "Hong Kong",
               "Taiwan", "Singapore", "Malaysia", "Indonesia", "Thailand", "Vietnam",
               "Philippines", "India", "Bangladesh", "Sri Lanka", "Pakistan")
)

# Preferred display order. USA regions from the sheet that are not listed
# here still show, alphabetically, after the listed ones.
CLIENT_PDF_REGION_ORDER <- c(
  paste("USA –", c("North West", "South West", "Midwest", "North East", "South East")),
  "USA – Other",
  names(CLIENT_PDF_WORLD_REGIONS), "Other"
)

client_region_order <- function(regions) {
  regions <- unique(regions[!is.na(regions)])
  known <- intersect(CLIENT_PDF_REGION_ORDER, regions)
  extra <- setdiff(regions, known)
  extra_us <- sort(extra[startsWith(extra, "USA")])
  extra_other <- sort(setdiff(extra, extra_us))
  us_known <- known[startsWith(known, "USA")]
  c(setdiff(us_known, "USA – Other"), extra_us, intersect("USA – Other", us_known),
    setdiff(known, us_known), extra_other)
}

us_state_abb <- function(s) {
  s <- str_squish(coalesce(as.character(s), ""))
  up <- toupper(s)
  ab <- ifelse(up %in% c(state.abb, "DC"), up,
               state.abb[match(tolower(s), tolower(state.name))])
  ab[tolower(s) %in% c("district of columbia", "washington dc", "washington, d.c.")] <- "DC"
  ab
}

# "south west", "USA - South West", "US: Southwest" -> "South West"-style label
clean_sheet_region <- function(r) {
  r <- str_squish(coalesce(as.character(r), ""))
  r <- str_replace(r, regex("^(usa|u\\.s\\.a?\\.?|us|united states)\\s*[-–—:|/]?\\s*",
                            ignore_case = TRUE), "")
  r <- str_squish(r)
  ifelse(nzchar(r), str_to_title(r), NA_character_)
}

client_region <- function(state, country, sheet_region = NULL) {
  country <- str_squish(coalesce(as.character(country), ""))
  is_us <- tolower(country) %in% c("united states", "usa", "us", "united states of america")
  if (is.null(sheet_region)) sheet_region <- rep(NA_character_, length(country))

  # USA -> "USA – <Region from the sheet>", state list only as a fallback
  ab <- us_state_abb(state)
  us_lookup <- setNames(rep(names(CLIENT_PDF_US_REGIONS), lengths(CLIENT_PDF_US_REGIONS)),
                        unlist(CLIENT_PDF_US_REGIONS))
  us_sub <- coalesce(clean_sheet_region(sheet_region), unname(us_lookup[ab]), "Other")
  us_lbl <- paste("USA –", us_sub)

  # Rest of world
  world_lookup <- setNames(rep(names(CLIENT_PDF_WORLD_REGIONS), lengths(CLIENT_PDF_WORLD_REGIONS)),
                           tolower(unlist(CLIENT_PDF_WORLD_REGIONS)))
  world_lbl <- unname(world_lookup[tolower(country)])

  ifelse(is_us, us_lbl, coalesce(world_lbl, "Other"))
}

# Colour swatch per region family: c(dot, row tint)
client_region_colors <- function(region) {
  case_when(
    startsWith(region, "USA")  ~ "#2F7CF6|#EEF4FF",
    region == "Canada"         ~ "#7C3AED|#F4F0FE",
    region == "Latin America"  ~ "#F59E0B|#FFF7E8",
    region == "EMEA"           ~ "#10B981|#ECFAF4",
    region == "APAC"           ~ "#E11D48|#FDEEF2",
    TRUE                       ~ "#94A3B8|#F3F6FA"
  )
}

# ============================================================
# INTERNAL (EMPLOYEE) PDF - operator names included
#
# Replaces the old CSV downloads on the Data Centers and Upcoming
# Capacity tabs. The PDF is drawn in the visitor's own browser
# (jsPDF), so the server needs no Chrome, LaTeX or extra packages.
# That is what lets it work on the published site.
#
# The two PDF libraries load from a public CDN (three mirrors are
# tried in turn). Logo: www/logo.png - make sure the www folder is
# included when you publish.
# ============================================================

# Company name used in the legal notice. If legal wants the full
# registered name (e.g. "ByteBridge, Inc."), change it here only.
EMP_PDF_COMPANY <- "ByteBridge"

# Who a mistaken recipient should notify
EMP_PDF_NOTICE_CONTACT <- CLIENT_PDF_CONTACT

EMP_PDF_FOOTER <- paste0(
  "CONFIDENTIAL - Property of ", EMP_PDF_COMPANY, ". Internal use only. ",
  "If received in error, notify ", EMP_PDF_NOTICE_CONTACT, " and delete it."
)

# Confidentiality notice printed on page 1 of every internal PDF
emp_pdf_notice <- function() {
  co <- EMP_PDF_COMPANY
  list(
    list(
      head = "Confidential and proprietary",
      body = paste0(
        "This document and the information in it are the confidential and proprietary property of ",
        co, ". It contains non-public business information, including data center capacity, ",
        "pricing and partner details, that ", co, " keeps confidential and treats as trade secrets. ",
        "It is provided only to ", co, " employees and authorized personnel for internal business use. ",
        "Do not copy, forward, disclose or use it, in whole or in part, outside ", co,
        " or for any other purpose without ", co, "'s prior written permission."
      )
    ),
    list(
      head = "If you are not the intended recipient",
      body = paste0(
        "This document was sent to you in error. Do not read further, copy, use or share it. ",
        "Notify ", EMP_PDF_NOTICE_CONTACT, " immediately and permanently delete all copies, ",
        "including printouts. Receiving this document by mistake gives you no right to use it ",
        "and does not waive ", co, "'s confidentiality or any other rights in it."
      )
    ),
    list(
      head = "Figures are indicative",
      body = paste0(
        "Capacity, delivery dates, pricing and other figures are indicative, may come from third ",
        "parties, can change without notice and are not guaranteed. This document is not an offer, ",
        "commitment or contract by ", co, " or any data center operator."
      )
    ),
    list(
      head = "Copyright",
      body = paste0("© ", format(Sys.Date(), "%Y"), " ", co, ". All rights reserved.")
    )
  )
}

EMP_PDF_JS <- r"---(
(function() {
  // ---------- Load the PDF libraries (tries three mirrors) ----------
  var LIBS = [
    { test: function() { return !!(window.jspdf && window.jspdf.jsPDF); },
      urls: ['https://cdn.jsdelivr.net/npm/jspdf@2.5.1/dist/jspdf.umd.min.js',
             'https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js',
             'https://unpkg.com/jspdf@2.5.1/dist/jspdf.umd.min.js'] },
    { test: function() {
        try { return typeof new window.jspdf.jsPDF().autoTable === 'function'; }
        catch (e) { return false; } },
      urls: ['https://cdn.jsdelivr.net/npm/jspdf-autotable@3.8.2/dist/jspdf.plugin.autotable.min.js',
             'https://cdnjs.cloudflare.com/ajax/libs/jspdf-autotable/3.8.2/jspdf.plugin.autotable.min.js',
             'https://unpkg.com/jspdf-autotable@3.8.2/dist/jspdf.plugin.autotable.min.js'] }
  ];

  function loadScript(url) {
    return new Promise(function(resolve, reject) {
      var s = document.createElement('script');
      s.src = url; s.async = false;
      s.onload = resolve;
      s.onerror = function() { s.remove(); reject(new Error('blocked: ' + url)); };
      document.head.appendChild(s);
    });
  }

  function loadLib(lib) {
    if (lib.test()) return Promise.resolve();
    var i = 0;
    function next() {
      if (i >= lib.urls.length) return Promise.reject(new Error('The PDF library could not be loaded.'));
      return loadScript(lib.urls[i++]).then(function() { if (!lib.test()) return next(); }, next);
    }
    return next();
  }

  var libsReady = null;
  function ensureLibs() {
    if (!libsReady) {
      libsReady = loadLib(LIBS[0]).then(function() { return loadLib(LIBS[1]); });
      libsReady.catch(function() { libsReady = null; });   // allow a retry later
    }
    return libsReady;
  }

  // ---------- Logo: sent by the server, else read from www/logo.png ----------
  var logoCache;
  function getLogo(p) {
    if (p.logo) return Promise.resolve(p.logo);
    if (logoCache !== undefined) return Promise.resolve(logoCache);
    return fetch('logo.png')
      .then(function(r) { if (!r.ok) throw new Error('no logo'); return r.blob(); })
      .then(function(b) {
        return new Promise(function(res) {
          var fr = new FileReader();
          fr.onload = function() { res(fr.result); };
          fr.readAsDataURL(b);
        });
      })
      .catch(function() { return null; })
      .then(function(d) { logoCache = d; return d; });
  }

  // ---------- Colours ----------
  var NAVY = [13, 39, 66], CYAN = [127, 227, 239], BLUE = [47, 124, 246],
      BLUE_D = [29, 78, 216], BLUE_T = [224, 236, 255], BLUE_B = [199, 216, 251],
      INK = [20, 34, 51], MUTED = [100, 116, 139], FAINT = [148, 163, 184],
      LINE = [227, 233, 240], SOFT = [243, 246, 250], PALE = [185, 204, 224],
      AMBER = [245, 158, 11], AMBER_T = [255, 247, 232], AMBER_D = [146, 64, 14],
      WHITE = [255, 255, 255];

  // The built-in PDF fonts only cover Latin-1: swap common symbols, drop the rest
  function clean(s) {
    if (s === null || s === undefined) return '';
    return String(s)
      .replace(/[\u2013\u2014\u2212]/g, '-')
      .replace(/[\u2018\u2019]/g, "'")
      .replace(/[\u201C\u201D]/g, '"')
      .replace(/\u2026/g, '...')
      .replace(/\u2265/g, '>=').replace(/\u2264/g, '<=')
      .replace(/[\u00A0\u202F]/g, ' ')
      .replace(/[^\x00-\xFF]/g, '');
  }

  function rgb(doc, fn, c) { doc[fn](c[0], c[1], c[2]); }
  function font(doc, style, size, color) {
    doc.setFont('helvetica', style); doc.setFontSize(size); if (color) rgb(doc, 'setTextColor', color);
  }
  // Cut text to fit a width, adding "..."
  function fit(doc, t, maxW) {
    if (doc.getTextWidth(t) <= maxW) return t;
    while (t.length > 1 && doc.getTextWidth(t + '...') > maxW) t = t.slice(0, -1);
    return t + '...';
  }
  function pill(doc, x, y, text, fill, color, size, alignRight) {
    font(doc, 'bold', size, color);
    var w = doc.getTextWidth(text) + 14, h = size + 7;
    if (alignRight) x = x - w;
    rgb(doc, 'setFillColor', fill); doc.roundedRect(x, y, w, h, h / 2, h / 2, 'F');
    doc.text(text, x + 7, y + h / 2 + size * 0.35);
    return w;
  }

  // ---------- Confidentiality notice (page 1, 2 x 2 grid) ----------
  function drawNotice(doc, notice, M, CW, y) {
    if (!notice || !notice.length) return y;
    var pad = 14, gap = 18, colW = (CW - 2 * pad - gap) / 2;

    font(doc, 'normal', 7.5);
    var blocks = notice.map(function(n) {
      return { head: clean(n.head).toUpperCase(), lines: doc.splitTextToSize(clean(n.body), colW) };
    });
    var rowH = [];
    for (var r = 0; r < blocks.length; r += 2) {
      var a = blocks[r].lines.length, b = blocks[r + 1] ? blocks[r + 1].lines.length : 0;
      rowH.push(10 + Math.max(a, b) * 9.4 + 8);
    }
    var h = 30 + rowH.reduce(function(s, v) { return s + v; }, 0);

    rgb(doc, 'setFillColor', AMBER_T); rgb(doc, 'setDrawColor', [252, 211, 77]); doc.setLineWidth(0.7);
    doc.roundedRect(M, y, CW, h, 8, 8, 'FD');
    rgb(doc, 'setFillColor', AMBER); doc.rect(M, y + 8, 3, h - 16, 'F');

    // Shield-style mark + title
    rgb(doc, 'setFillColor', AMBER); doc.circle(M + pad + 5, y + 15, 5, 'F');
    font(doc, 'bold', 7, WHITE); doc.text('!', M + pad + 5, y + 17.5, { align: 'center' });
    font(doc, 'bold', 9, AMBER_D);
    doc.text('CONFIDENTIAL  -  PROPERTY OF BYTEBRIDGE', M + pad + 16, y + 18);
    font(doc, 'normal', 7.5, AMBER_D);
    doc.text('Please read before using this document', M + CW - pad, y + 18, { align: 'right' });

    var yy = y + 32;
    for (var i = 0; i < blocks.length; i += 2) {
      [0, 1].forEach(function(c) {
        var b = blocks[i + c]; if (!b) return;
        var x = M + pad + c * (colW + gap);
        font(doc, 'bold', 7, AMBER_D); doc.text(b.head, x, yy + 6);
        font(doc, 'normal', 7.5, INK); doc.text(b.lines, x, yy + 16);
      });
      yy += rowH[i / 2];
    }
    return y + h + 14;
  }

  // ---------- Filter panel ----------
  function layoutChips(doc, vals, maxW) {
    font(doc, 'bold', 7.5);
    var shown = vals.slice(0, 10).map(clean), extra = vals.length - shown.length;
    var items = shown.map(function(t) { return { t: t, more: false }; });
    if (extra > 0) items.push({ t: '+' + extra + ' more', more: true });
    var x = 0, row = 0;
    items.forEach(function(it) {
      it.t = fit(doc, it.t, maxW - 14);
      it.w = doc.getTextWidth(it.t) + 14;
      if (x > 0 && x + it.w > maxW) { x = 0; row++; }
      it.x = x; it.row = row; x += it.w + 4;
    });
    return { items: items, rows: items.length ? row + 1 : 0 };
  }

  // Green check mark in a circle
  function checkBadge(doc, cx, cy, r) {
    doc.setFillColor(16, 185, 129); doc.circle(cx, cy, r, 'F');
    doc.setDrawColor(255, 255, 255); doc.setLineWidth(1.6);
    doc.line(cx - r * 0.45, cy + r * 0.02, cx - r * 0.1, cy + r * 0.38);
    doc.line(cx - r * 0.1, cy + r * 0.38, cx + r * 0.48, cy - r * 0.32);
  }

  function drawChips(doc, lay, x0, y0, style) {
    lay.items.forEach(function(it) {
      var cx = x0 + it.x, cy = y0 + it.row * 18;
      if (style === 'neutral') {
        doc.setFillColor(255, 255, 255); doc.setDrawColor(167, 243, 208); doc.setLineWidth(0.7);
        doc.roundedRect(cx, cy, it.w, 14, 7, 7, 'FD');
        font(doc, 'bold', 7.5, [6, 95, 70]);
      } else {
        rgb(doc, 'setFillColor', it.more ? SOFT : BLUE_T);
        doc.roundedRect(cx, cy, it.w, 14, 7, 7, 'F');
        font(doc, 'bold', 7.5, it.more ? MUTED : BLUE_D);
      }
      doc.text(it.t, cx + 7, cy + 9.8);
    });
  }

  function drawFilters(doc, filters, M, CW, y, opt) {
    filters = filters || [];
    opt = opt || {};
    var active = filters.filter(function(f) { return f.set; });
    var idle = filters.filter(function(f) { return !f.set; });
    var nSet = active.length;

    // Section heading (+ status pill when filtered)
    rgb(doc, 'setFillColor', nSet ? BLUE : [16, 185, 129]); doc.circle(M + 4, y + 6, 3, 'F');
    font(doc, 'bold', 8.5, NAVY); doc.text(clean(opt.heading || 'REPORT FILTERS'), M + 12, y + 9);
    if (nSet) {
      var status = nSet + (nSet === 1 ? ' filter applied' : ' filters applied') + '  -  this is a filtered view';
      pill(doc, M + CW, y, status.toUpperCase(), BLUE_T, BLUE_D, 6.8, true);
    }
    y += 20;

    // ---- No filters: one clear "complete dataset" card ----
    if (!nSet) {
      var pad = 16, textW = 300, chipX = M + pad + 34 + textW + 20, chipW = M + CW - pad - chipX;
      var covers = idle
        .filter(function(f) { return !/^search$/i.test(f.label || ''); })
        .map(function(f) { return String(f.default || 'All'); });
      var lay = layoutChips(doc, covers, chipW);
      var h = Math.max(54, 30 + lay.rows * 18);

      doc.setFillColor(236, 253, 245); doc.setDrawColor(167, 243, 208); doc.setLineWidth(0.8);
      doc.roundedRect(M, y, CW, h, 8, 8, 'FD');
      checkBadge(doc, M + pad + 12, y + h / 2, 12);

      font(doc, 'bold', 11, [6, 78, 59]);
      doc.text(clean(opt.completeTitle || 'Complete dataset'), M + pad + 34, y + h / 2 - 3);
      font(doc, 'normal', 8, [4, 120, 87]);
      doc.text(fit(doc, clean(opt.completeText || 'No filters applied. Everything in the dashboard is included.'), textW), M + pad + 34, y + h / 2 + 10);

      font(doc, 'bold', 6.5, [4, 120, 87]);
      doc.text('COVERS', chipX, y + 13);
      drawChips(doc, lay, chipX, y + 18, 'neutral');
      return y + h + 16;
    }

    // ---- Filtered: one card per ACTIVE filter ----
    var cols = nSet <= 5 ? nSet : (nSet === 6 ? 3 : 4), gap = 8, pad = 10;
    var cw = (CW - gap * (cols - 1)) / cols;

    for (var r = 0; r < active.length; r += cols) {
      var row = active.slice(r, r + cols);
      var lays = row.map(function(f) { return layoutChips(doc, (f.values || []).map(String), cw - 2 * pad); });
      var rh = 0;
      lays.forEach(function(l) { rh = Math.max(rh, 26 + l.rows * 18 + 6); });

      row.forEach(function(f, i) {
        var x = M + i * (cw + gap);
        rgb(doc, 'setFillColor', WHITE); rgb(doc, 'setDrawColor', BLUE_B); doc.setLineWidth(0.9);
        doc.roundedRect(x, y, cw, rh, 6, 6, 'FD');
        rgb(doc, 'setFillColor', BLUE); doc.rect(x, y + 6, 3, rh - 12, 'F');

        font(doc, 'bold', 6.8, NAVY);
        doc.text(fit(doc, clean(f.label).toUpperCase(), cw - 2 * pad - 50), x + pad, y + 14);
        pill(doc, x + cw - pad + 2, y + 6, 'FILTERED', BLUE_T, BLUE_D, 5.6, true);
        drawChips(doc, lays[i], x + pad, y + 22, 'active');
      });
      y += rh + gap;
    }

    // Everything left untouched, in one quiet line
    if (idle.length) {
      var txt = idle.map(function(f) { return clean(f.label) + ': ' + clean(f.default || 'All'); }).join('   |   ');
      font(doc, 'bold', 6.8, MUTED);
      doc.text('NOT FILTERED', M, y + 6);
      var lw = doc.getTextWidth('NOT FILTERED') + 8;
      font(doc, 'normal', 7.5, FAINT);
      var lines = doc.splitTextToSize(txt, CW - lw);
      doc.text(lines, M + lw, y + 6);
      y += lines.length * 10 + 4;
    }
    return y + 10;
  }

  // ---------- The document ----------
  function buildPdf(p) {
    var doc = new window.jspdf.jsPDF({ orientation: 'landscape', unit: 'pt', format: 'letter' });
    var W = doc.internal.pageSize.getWidth(), H = doc.internal.pageSize.getHeight();
    var M = 32, CW = W - 2 * M, y = M;
    var nSet = (p.filters || []).filter(function(f) { return f.set; }).length;

    // ---- Header band with the ByteBridge logo ----
    rgb(doc, 'setFillColor', NAVY); doc.rect(M, y, CW, 92, 'F');
    rgb(doc, 'setFillColor', [25, 181, 201]); doc.rect(M, y + 88, CW, 4, 'F');

    var drewLogo = false;
    if (p.logo) {
      try {
        var ip = doc.getImageProperties(p.logo);
        var lh = 26, lw = lh * ip.width / ip.height;
        if (lw > 190) { lh = lh * 190 / lw; lw = 190; }
        doc.addImage(p.logo, ip.fileType, M + 18, y + 13, lw, lh);
        drewLogo = true;
      } catch (e) { console.warn('Logo could not be drawn', e); }
    }
    if (!drewLogo) { font(doc, 'bold', 15, WHITE); doc.text('ByteBridge', M + 18, y + 32); }

    font(doc, 'bold', 7.5, CYAN);
    doc.text('CONFIDENTIAL  -  INTERNAL USE ONLY', M + CW - 18, y + 24, { align: 'right' });
    font(doc, 'normal', 9, PALE);
    doc.text(clean(p.date), M + CW - 18, y + 38, { align: 'right' });

    // Filtered / complete marker in the header
    if (nSet) pill(doc, M + CW - 18, y + 52, 'FILTERED VIEW', AMBER, [26, 18, 4], 7.5, true);
    else      pill(doc, M + CW - 18, y + 52, 'COMPLETE DATASET', [36, 64, 98], PALE, 7.5, true);

    font(doc, 'bold', 20, WHITE); doc.text(clean(p.title), M + 18, y + 62);
    font(doc, 'normal', 9.5, PALE); doc.text(clean(p.subtitle), M + 18, y + 78);
    y += 92 + 14;

    // ---- Page 1: notice, filters, KPIs ----
    y = drawNotice(doc, p.notice, M, CW, y);
    y = drawFilters(doc, p.filters, M, CW, y);

    var k = p.kpis || [], gap = 10;
    var kw = (CW - gap * Math.max(k.length - 1, 0)) / Math.max(k.length, 1);
    if (y + 46 > H - 60) { doc.addPage(); y = M; }
    k.forEach(function(item, i) {
      var x = M + i * (kw + gap);
      rgb(doc, 'setFillColor', SOFT); rgb(doc, 'setDrawColor', LINE); doc.setLineWidth(0.6);
      doc.roundedRect(x, y, kw, 46, 6, 6, 'FD');
      rgb(doc, 'setFillColor', BLUE); doc.rect(x, y + 7, 3, 32, 'F');
      font(doc, 'bold', 7, MUTED);
      doc.text(clean(item.label).toUpperCase() + (nSet ? '  (FILTERED)' : ''), x + 14, y + 16);
      font(doc, 'bold', 16, NAVY);
      doc.text(clean(item.value), x + 14, y + 37);
    });
    if (k.length) y += 46 + 18;

    // ---- One table per section ----
    var colStyles = (p.colStyles && !Array.isArray(p.colStyles)) ? p.colStyles : {};
    var head = [(p.columns || []).map(clean)];

    (p.sections || []).forEach(function(s) {
      var rows = s.rows || [];
      if (rows.length && !Array.isArray(rows[0])) rows = [rows];

      if (y > H - 120) { doc.addPage(); y = M; }

      rgb(doc, 'setFillColor', NAVY); doc.rect(M, y, CW, 22, 'F');
      font(doc, 'bold', 10.5, WHITE); doc.text(clean(s.title), M + 10, y + 15);
      font(doc, 'normal', 8.5, PALE); doc.text(clean(s.meta), M + CW - 10, y + 15, { align: 'right' });

      doc.autoTable({
        startY: y + 22,
        head: head,
        body: rows.map(function(r) { return r.map(clean); }),
        margin: { left: M, right: M, top: M, bottom: 56 },
        theme: 'grid',
        styles: {
          font: 'helvetica', fontSize: 8, cellPadding: 4, textColor: INK,
          lineColor: LINE, lineWidth: 0.5, overflow: 'linebreak', valign: 'middle'
        },
        headStyles: { fillColor: SOFT, textColor: MUTED, fontStyle: 'bold', fontSize: 7.5 },
        alternateRowStyles: { fillColor: [250, 251, 253] },
        columnStyles: colStyles,
        showHead: 'everyPage',
        rowPageBreak: 'avoid'
      });
      y = doc.lastAutoTable.finalY + 18;
    });

    // ---- Footer on every page: filter status + confidentiality ----
    var n = doc.getNumberOfPages();
    var fl = clean(p.filterLine);
    for (var i = 1; i <= n; i++) {
      doc.setPage(i);
      var fy = H - 42;
      if (nSet) {
        var pw = pill(doc, M, fy - 8, 'FILTERED VIEW', BLUE_T, BLUE_D, 6.2, false);
        font(doc, 'normal', 7.2, BLUE_D);
        doc.text(fit(doc, fl, CW - pw - 8), M + pw + 6, fy);
      } else {
        font(doc, 'normal', 7.2, MUTED);
        doc.text('Complete dataset - no filters applied', M, fy);
      }
      rgb(doc, 'setDrawColor', LINE); doc.setLineWidth(0.6);
      doc.line(M, H - 30, W - M, H - 30);
      font(doc, 'normal', 7.5, MUTED);
      doc.text(fit(doc, clean(p.footer), CW - 70), M, H - 17);
      font(doc, 'bold', 7.5, NAVY);
      doc.text('Page ' + i + ' of ' + n, W - M, H - 17, { align: 'right' });
    }

    doc.save(clean(p.filename) || 'ByteBridge_Internal.pdf');
  }

  // ============================================================
  // CLIENT PDF - operator names are removed on the server before
  // anything reaches this code.
  // ============================================================
  function hex(h) {
    h = String(h || '#94A3B8').replace('#', '');
    return [parseInt(h.substr(0, 2), 16), parseInt(h.substr(2, 2), 16), parseInt(h.substr(4, 2), 16)];
  }

  function drawLogo(doc, logo, x, y, maxH, maxW) {
    if (!logo) return 0;
    try {
      var ip = doc.getImageProperties(logo);
      var h = maxH, w = h * ip.width / ip.height;
      if (w > maxW) { h = h * maxW / w; w = maxW; }
      doc.addImage(logo, ip.fileType, x, y, w, h);
      return w;
    } catch (e) { console.warn('Logo could not be drawn', e); return 0; }
  }

  function buildClientPdf(p) {
    var doc = new window.jspdf.jsPDF({ orientation: 'landscape', unit: 'pt', format: 'letter' });
    var W = doc.internal.pageSize.getWidth(), H = doc.internal.pageSize.getHeight();
    var M = 32, CW = W - 2 * M, y = M;
    var TEAL = [25, 181, 201];

    // ---- Hero ----
    rgb(doc, 'setFillColor', [7, 24, 42]); doc.roundedRect(M, y, CW, 118, 12, 12, 'F');
    rgb(doc, 'setFillColor', [18, 58, 99]); doc.roundedRect(M + CW * 0.55, y, CW * 0.45, 118, 12, 12, 'F');
    rgb(doc, 'setFillColor', [13, 39, 66]); doc.rect(M + CW * 0.55, y, 24, 118, 'F');
    rgb(doc, 'setFillColor', BLUE); doc.rect(M + 6, y + 114, CW / 2 - 6, 4, 'F');
    rgb(doc, 'setFillColor', TEAL); doc.rect(M + CW / 2, y + 114, CW / 2 - 6, 4, 'F');

    if (!drawLogo(doc, p.logo, M + 22, y + 16, 30, 200)) {
      font(doc, 'bold', 16, WHITE); doc.text('ByteBridge', M + 22, y + 36);
    }
    font(doc, 'bold', 6.8, [143, 179, 217]);
    doc.text('REPORT DATE', M + CW - 22, y + 24, { align: 'right' });
    font(doc, 'bold', 11, WHITE);
    doc.text(clean(p.date), M + CW - 22, y + 38, { align: 'right' });

    font(doc, 'bold', 6.8, CYAN);
    var eb = clean(p.eyebrow).toUpperCase(), ebw = doc.getTextWidth(eb) + 16;
    rgb(doc, 'setDrawColor', CYAN); doc.setLineWidth(0.7);
    doc.roundedRect(M + 22, y + 52, ebw, 13, 6.5, 6.5, 'S');
    doc.text(eb, M + 30, y + 61);

    font(doc, 'bold', 24, WHITE); doc.text(clean(p.title), M + 22, y + 90);
    font(doc, 'normal', 10, PALE); doc.text(fit(doc, clean(p.subtitle), CW - 44), M + 22, y + 106);
    y += 118 + 16;

    // ---- Scope + KPIs ----
    y = drawFilters(doc, p.filters, M, CW, y, p.filterOpt);

    var k = p.kpis || [], gap = 12;
    var kw = (CW - gap * Math.max(k.length - 1, 0)) / Math.max(k.length, 1);
    if (y + 52 > H - 60) { doc.addPage(); y = M; }
    k.forEach(function(item, i) {
      var x = M + i * (kw + gap);
      rgb(doc, 'setFillColor', WHITE); rgb(doc, 'setDrawColor', LINE); doc.setLineWidth(0.7);
      doc.roundedRect(x, y, kw, 50, 8, 8, 'FD');
      rgb(doc, 'setFillColor', BLUE); doc.rect(x, y + 8, 3.5, 34, 'F');
      font(doc, 'bold', 6.8, MUTED); doc.text(clean(item.label).toUpperCase(), x + 16, y + 17);
      font(doc, 'bold', 18, NAVY); doc.text(clean(item.value), x + 16, y + 40);
    });
    y += 50 + 22;

    // ---- Pipeline heading ----
    if (y > H - 150) { doc.addPage(); y = M; }
    font(doc, 'bold', 12, NAVY); doc.text('Capacity pipeline', M + 2, y);
    font(doc, 'normal', 7.5, MUTED);
    doc.text('By quarter coming online, then by region  -  exact figures, not rounded (1 MW = 1,000 kW)',
             M + CW - 2, y, { align: 'right' });
    y += 12;

    var mwMax = Math.max(Number(p.mwMax) || 1, 1);

    (p.quarters || []).forEach(function(q) {
      if (y > H - 150) { doc.addPage(); y = M; }

      // Quarter band
      rgb(doc, 'setFillColor', [7, 24, 42]); doc.roundedRect(M, y, CW, 46, 10, 10, 'F');
      rgb(doc, 'setFillColor', [18, 58, 99]); doc.rect(M, y + 20, CW, 26, 'F');
      rgb(doc, 'setFillColor', TEAL); doc.rect(M, y + 43, CW, 3, 'F');
      font(doc, 'bold', 6.5, CYAN); doc.text('COMING ONLINE', M + 18, y + 16);
      font(doc, 'bold', 19, WHITE); doc.text(clean(q.quarter), M + 18, y + 37);

      var stats = [
        [String(q.n), q.n === 1 ? 'OPPORTUNITY' : 'OPPORTUNITIES'],
        [String(q.nRegions), q.nRegions === 1 ? 'REGION' : 'REGIONS'],
        [clean(q.total), 'CAPACITY']
      ];
      var sx = M + CW - 18;
      for (var si = stats.length - 1; si >= 0; si--) {
        font(doc, 'bold', 6, [143, 179, 217]); var lw = doc.getTextWidth(stats[si][1]);
        font(doc, 'bold', 14, WHITE); var vw = doc.getTextWidth(stats[si][0]);
        var cw2 = Math.max(lw, vw);
        doc.text(stats[si][0], sx, y + 25, { align: 'right' });
        font(doc, 'bold', 6, [143, 179, 217]); doc.text(stats[si][1], sx, y + 36, { align: 'right' });
        sx -= cw2 + 26;
      }

      // Rows: region header rows + site rows
      var body = [];
      (q.regions || []).forEach(function(r) {
        var tint = hex(r.tint);
        body.push([
          { content: clean(r.name).toUpperCase(), colSpan: 2, _region: r,
            styles: { fillColor: tint, fontStyle: 'bold', textColor: NAVY, fontSize: 8.5,
                      cellPadding: { top: 7, bottom: 7, left: 30, right: 10 } } },
          { content: clean(r.meta), styles: { fillColor: tint, halign: 'right', fontStyle: 'bold',
                      textColor: [71, 85, 105], fontSize: 7.5 } }
        ]);
        (r.rows || []).forEach(function(s) {
          body.push([
            { content: String(s.n) },
            { content: clean(s.city) + (s.sub ? '\n' + clean(s.sub) : ''), _loc: s },
            { content: '', _cap: s }
          ]);
        });
      });

      doc.autoTable({
        startY: y + 46,
        head: [['#', 'MARKET / LOCATION  -  ' + clean(q.quarter), 'CAPACITY']],
        body: body,
        margin: { left: M, right: M, top: M, bottom: 56 },
        theme: 'plain',
        styles: { font: 'helvetica', fontSize: 8.5, cellPadding: { top: 6, bottom: 6, left: 10, right: 10 },
                  textColor: INK, valign: 'middle', lineColor: [238, 242, 246], lineWidth: { bottom: 0.6 } },
        headStyles: { fillColor: SOFT, textColor: MUTED, fontStyle: 'bold', fontSize: 6.8 },
        columnStyles: {
          0: { cellWidth: 40, halign: 'center', textColor: FAINT, fontStyle: 'bold' },
          1: { cellWidth: CW * 0.5, minCellHeight: 30 }
        },
        showHead: 'everyPage',
        rowPageBreak: 'avoid',
        willDrawCell: function(d) {
          if (d.section === 'body' && d.cell.raw && d.cell.raw._loc) d.cell.text = [];
        },
        didDrawCell: function(d) {
          if (d.section !== 'body' || !d.cell.raw) return;
          var c = d.cell, raw = c.raw;
          if (raw._region) {
            rgb(doc, 'setFillColor', hex(raw._region.dot));
            doc.roundedRect(c.x + 12, c.y + c.height / 2 - 4.5, 9, 9, 2.5, 2.5, 'F');
          } else if (raw._loc) {
            font(doc, 'bold', 9.5, NAVY);
            doc.text(fit(doc, clean(raw._loc.city), c.width - 30), c.x + 22, c.y + c.height / 2 - (raw._loc.sub ? 1.5 : -3));
            if (raw._loc.sub) {
              font(doc, 'normal', 7.5, MUTED);
              doc.text(fit(doc, clean(raw._loc.sub), c.width - 30), c.x + 22, c.y + c.height / 2 + 9);
            }
          } else if (raw._cap) {
            var valTxt = clean(raw._cap.cap);
            font(doc, 'bold', 9.5, NAVY);
            var tw = Math.max(doc.getTextWidth(valTxt), 52);
            var bx = c.x + 12, bw = c.width - 24 - tw - 14, by = c.y + c.height / 2 - 3.5;
            if (bw > 20) {
              rgb(doc, 'setFillColor', [237, 242, 247]); doc.roundedRect(bx, by, bw, 7, 3.5, 3.5, 'F');
              var fw = Math.max(bw * 0.04, bw * Math.min(Number(raw._cap.mw) / mwMax, 1));
              rgb(doc, 'setFillColor', BLUE); doc.roundedRect(bx, by, fw * 0.55, 7, 3.5, 3.5, 'F');
              rgb(doc, 'setFillColor', TEAL); doc.roundedRect(bx + fw * 0.45, by, fw * 0.55, 7, 3.5, 3.5, 'F');
            }
            font(doc, 'bold', 9.5, NAVY);
            doc.text(valTxt, c.x + c.width - 12, c.y + c.height / 2 + 3.3, { align: 'right' });
          }
        }
      });
      y = doc.lastAutoTable.finalY + 22;
    });

    // ---- Call to action ----
    if (y + 64 > H - 52) { doc.addPage(); y = M; }
    rgb(doc, 'setFillColor', [13, 39, 66]); doc.roundedRect(M, y, CW, 62, 12, 12, 'F');
    rgb(doc, 'setFillColor', [18, 58, 99]); doc.roundedRect(M + CW * 0.6, y, CW * 0.4, 62, 12, 12, 'F');
    rgb(doc, 'setFillColor', [13, 39, 66]); doc.rect(M + CW * 0.6, y, 24, 62, 'F');
    font(doc, 'bold', 18, WHITE); doc.text(clean(p.ctaHead), M + 22, y + 37);

    font(doc, 'bold', 13, NAVY);
    var em = clean(p.contact), bw2 = doc.getTextWidth(em) + 44, bx2 = M + CW - 20 - bw2;
    rgb(doc, 'setFillColor', WHITE); doc.roundedRect(bx2, y + 12, bw2, 38, 19, 19, 'F');
    font(doc, 'bold', 6.3, [25, 163, 181]); doc.text('CONTACT US', bx2 + 22, y + 25);
    font(doc, 'bold', 13, NAVY); doc.text(em, bx2 + 22, y + 41);
    doc.link(bx2, y + 12, bw2, 38, { url: 'mailto:' + em });

    // ---- Footer on every page ----
    var n = doc.getNumberOfPages(), fl = clean(p.footerLine), disc = clean(p.disclaimer);
    for (var i = 1; i <= n; i++) {
      doc.setPage(i);
      var fy = H - 34;
      rgb(doc, 'setFillColor', [13, 39, 66]); doc.roundedRect(M, fy, 70, 18, 6, 6, 'F');
      if (!drawLogo(doc, p.logo, M + 8, fy + 4, 10, 54)) {
        font(doc, 'bold', 7.5, WHITE); doc.text('ByteBridge', M + 8, fy + 12);
      }
      var x = M + 80;
      if (fl) {
        font(doc, 'bold', 7, BLUE_D); var flt = fit(doc, fl, 230); doc.text(flt, x, fy + 12);
        x += doc.getTextWidth(flt) + 8;
        font(doc, 'normal', 7, [203, 213, 225]); doc.text('|', x, fy + 12); x += 8;
      }
      font(doc, 'bold', 7.2, NAVY);
      var pg = 'Page ' + i + ' of ' + n, pgw = doc.getTextWidth(pg);
      doc.text(pg, M + CW, fy + 12, { align: 'right' });
      font(doc, 'normal', 6.8, MUTED);
      var dl = doc.splitTextToSize(disc, M + CW - pgw - 14 - x);
      doc.text(dl.slice(0, 2), x, fy + (dl.length > 1 ? 8 : 12));
    }

    doc.save(clean(p.filename) || 'ByteBridge_Upcoming_Capacity.pdf');
  }

  window.bytebridgeBuildPdf = buildPdf;
  window.bytebridgeBuildClientPdf = buildClientPdf;   // handy for testing in the browser console

  $(function() {
    ensureLibs().catch(function() {});   // start loading early, quietly

    Shiny.addCustomMessageHandler('employee_pdf', function(p) {
      Promise.all([ensureLibs(), getLogo(p)])
        .then(function(r) {
          p.logo = r[1];
          if (p.mode === 'client') buildClientPdf(p); else buildPdf(p);
        })
        .catch(function(e) {
          console.error(e);
          alert('Could not build the PDF. Check your internet connection and try again.' +
                (e && e.message ? '\n\n' + e.message : ''));
        });
    });
  });
})();
)---"

# ---------- Small helpers ----------

# One filter card for the PDF. `values` empty = not filtered (shows `default`).
emp_filter <- function(label, values = character(0), default = "All") {
  values <- as.character(values)
  values <- values[!is.na(values) & nzchar(values)]
  list(label = label, values = as.list(values), set = length(values) > 0, default = default)
}

# One-line summary of the active filters (used in the footer of every page)
emp_filter_line <- function(filters) {
  set <- Filter(function(f) isTRUE(f$set), filters)
  if (length(set) == 0) return("")
  paste(vapply(set, function(f) paste0(f$label, ": ", human_list(unlist(f$values), 4)),
               character(1)),
        collapse = "  ·  ")
}

# Data frame -> plain character matrix (one JSON array per row)
emp_rows <- function(df) {
  m <- as.matrix(mutate(df, across(everything(), ~ coalesce(as.character(.x), ""))))
  dimnames(m) <- NULL
  m
}

# "20-40 MW", or "" when there is no real range
emp_range <- function(lo, hi) {
  s <- mw_span_txt(lo, hi)
  ifelse(!is.na(s) & nzchar(s), paste(s, "MW"), "")
}

emp_pdf_send <- function(session, filename, title, subtitle, filters, kpis,
                         columns, sections, col_styles = list()) {
  logo <- client_pdf_logo()                    # www/logo.png as base64
  if (!is.null(logo) && !grepl("^data:image/(png|jpeg)", logo)) logo <- NULL   # jsPDF can't draw SVG

  d <- Sys.Date()

  session$sendCustomMessage("employee_pdf", list(
    filename   = filename,
    title      = title,
    subtitle   = subtitle,
    date       = paste0(format(d, "%B "), as.integer(format(d, "%d")), format(d, ", %Y")),
    logo       = logo,
    footer     = EMP_PDF_FOOTER,
    notice     = emp_pdf_notice(),
    filters    = unname(filters),
    filterLine = emp_filter_line(filters),
    kpis       = unname(lapply(names(kpis), function(k) list(label = k, value = kpis[[k]]))),
    columns    = columns,
    sections   = unname(sections),
    colStyles  = col_styles
  ))
}

# ---------- Data Centers tab: one section per country (US first) ----------

emp_pdf_sites <- function(session, df, filters) {
  df <- df %>%
    mutate(Country = coalesce(Country, "Unknown")) %>%
    arrange(Operator, State, City_clean)

  ctry <- unique(df$Country)
  ctry <- c(intersect("United States", ctry), sort(setdiff(ctry, "United States")))

  sections <- lapply(ctry, function(cn) {
    g <- df[df$Country == cn, ]
    list(
      title = cn,
      meta  = paste0(nrow(g), if (nrow(g) == 1) " site" else " sites", "  ·  ",
                     fmt_cap(sum(g$Capacity_MW_est, na.rm = TRUE)), " est."),
      rows  = emp_rows(g %>% transmute(
        Operator = coalesce(Operator, "Unknown operator"),
        City = City_clean, State, Region,
        Capacity = Capacity,
        Est = ifelse(is.na(Capacity_MW_est), "", fmt_cap(Capacity_MW_est)),
        Range = emp_range(Capacity_MW_min, Capacity_MW_max),
        Notes
      ))
    )
  })

  emp_pdf_send(
    session,
    filename = paste0("ByteBridge_Data_Centers_INTERNAL_", format(Sys.Date(), "%Y%m%d"), ".pdf"),
    title    = "Data Center Capacity",
    subtitle = "Current sites by country, with operator details and notes",
    filters  = filters,
    kpis     = list(
      "Sites"                 = nrow(df),
      "Operators"             = n_distinct(df$Operator),
      "Cities"                = n_distinct(df$City_clean),
      "Total capacity (est.)" = fmt_cap(sum(df$Capacity_MW_est, na.rm = TRUE))
    ),
    columns  = c("Operator", "City / Market", "State", "Region", "Capacity (sheet)",
                 "Est. capacity", "Range", "Notes"),
    sections = sections,
    col_styles = list(
      `0` = list(fontStyle = "bold", cellWidth = 105),
      `5` = list(halign = "right"),
      `6` = list(halign = "right"),
      `7` = list(cellWidth = 210)
    )
  )
}

# ---------- Upcoming Capacity tab: one section per quarter ----------

emp_pdf_pipeline <- function(session, df, filters) {
  df <- df %>% arrange(Quarter_Date, desc(MW_available), Operator)
  qs <- unique(df$Quarter)

  sections <- lapply(qs, function(q) {
    g <- df[df$Quarter == q, ]
    list(
      title = paste("Coming online", q),
      meta  = paste0(nrow(g), if (nrow(g) == 1) " entry" else " entries", "  ·  ",
                     fmt_cap(sum(g$MW_available, na.rm = TRUE))),
      rows  = emp_rows(g %>% transmute(
        Operator = coalesce(Operator, "Unknown operator"),
        Market = City_clean, State, Country, Region,
        MW = fmt_cap(MW_available),
        Range = emp_range(MW_min, MW_max)
      ))
    )
  })

  emp_pdf_send(
    session,
    filename = paste0("ByteBridge_Upcoming_Capacity_INTERNAL_", format(Sys.Date(), "%Y%m%d"), ".pdf"),
    title    = "Upcoming Data Center Capacity",
    subtitle = "Capacity coming available by quarter, with operator names",
    filters  = filters,
    kpis     = list(
      "Entries"           = nrow(df),
      "Sites"             = nrow(distinct(df, Operator, City_clean, State, Country)),
      "Upcoming capacity" = fmt_cap(sum(df$MW_available, na.rm = TRUE)),
      "Earliest quarter"  = qs[1]
    ),
    columns  = c("Operator", "Market", "State", "Country", "Region", "MW available", "Range"),
    sections = sections,
    col_styles = list(
      `0` = list(fontStyle = "bold"),
      `5` = list(halign = "right"),
      `6` = list(halign = "right")
    )
  )
}

# ============================================================
# CLIENT PDF (browser-built) - operator names hidden
#   Same look and grouping as the original Client PDF:
#   quarter -> region -> sites, with capacity bars.
#   `df` must already have the Operator column removed; `operators`
#   is the full list of names scrubbed from every other text field.
# ============================================================

send_client_pdf <- function(session, df, operators, scope) {
  stopifnot(!"Operator" %in% names(df))

  df$Region_Client <- client_region(df$State, df$Country, df$Region)   # before scrubbing
  df$Region_Client <- scrub_operators(df$Region_Client, operators)
  for (col in c("City", "State", "Country", "Quarter")) {
    df[[col]] <- scrub_operators(as.character(df[[col]]), operators)
  }
  df$City <- ifelse(nzchar(df$City), df$City, "Undisclosed")
  df$MW <- coalesce(as.numeric(df$`MW Available`), 0)

  quarters <- unique(df$Quarter)             # already in date order
  plural <- function(n) if (n == 1) " opportunity" else " opportunities"
  counter <- 0L

  quarter_list <- lapply(quarters, function(q) {
    gq <- df[df$Quarter == q, ]
    regs <- client_region_order(gq$Region_Client)

    region_list <- lapply(regs, function(rg) {
      g <- gq[gq$Region_Client == rg, ]
      g <- g[order(-g$MW), ]
      col <- strsplit(client_region_colors(rg), "|", fixed = TRUE)[[1]]

      rows <- lapply(seq_len(nrow(g)), function(i) {
        counter <<- counter + 1L
        sub <- c(g$State[i], g$Country[i])
        sub <- sub[!is.na(sub) & nzchar(sub)]
        list(n = counter, city = g$City[i], sub = paste(sub, collapse = " · "),
             mw = g$MW[i], cap = fmt_cap(g$MW[i]))
      })

      list(name = rg, dot = col[1], tint = col[2],
           meta = paste0(nrow(g), plural(nrow(g)), "  ·  ", fmt_cap(sum(g$MW))),
           rows = rows)
    })

    list(quarter = q, n = nrow(gq), nRegions = length(regs),
         total = fmt_cap(sum(gq$MW)), regions = region_list)
  })

  # ---- Filter cards (client wording, nothing that names an operator) ----
  filters <- list(
    emp_filter(if (length(scope$chips) > 1) "Markets" else "Market",
               if (scope$loc_set) scope$chips else character(0), default = "All markets"),
    emp_filter(if (length(scope$regions) > 1) "Regions" else "Region",
               scope$regions %||% character(0), default = "All regions"),
    emp_filter("Delivery window", if (scope$win_set) scope$win_txt else character(0),
               default = scope$win_txt),
    emp_filter("Capacity per opportunity", if (scope$mw_set) scope$mw_txt else character(0),
               default = "Any size"),
    emp_filter("Keyword", scope$keyword %||% character(0), default = "None")
  )

  subtitle <- if (!is.null(scope$loc_name)) {
    paste0("Near-term capacity coming available in ", scope$loc_name,
           " across the ByteBridge partner network")
  } else {
    CLIENT_PDF_SUBTITLE
  }

  logo <- client_pdf_logo()
  if (!is.null(logo) && !grepl("^data:image/(png|jpeg)", logo)) logo <- NULL

  d <- Sys.Date()

  session$sendCustomMessage("employee_pdf", list(
    mode       = "client",
    filename   = paste0("ByteBridge_Upcoming_Capacity_", scope$file_tag, "_",
                        format(d, "%Y%m%d"), ".pdf"),
    eyebrow    = CLIENT_PDF_EYEBROW,
    title      = CLIENT_PDF_TITLE,
    subtitle   = subtitle,
    date       = paste0(format(d, "%B "), as.integer(format(d, "%d")), format(d, ", %Y")),
    logo       = logo,
    filters    = unname(filters),
    filterOpt  = list(
      heading       = "REPORT SCOPE",
      completeTitle = "Complete pipeline",
      completeText  = "No filters applied. The full partner pipeline is included."
    ),
    kpis       = list(
      list(label = "Opportunities", value = nrow(df)),
      list(label = "Upcoming capacity", value = fmt_cap(sum(df$MW))),
      list(label = "Earliest availability", value = quarters[1]),
      list(label = "Regions", value = length(client_region_order(df$Region_Client)))
    ),
    mwMax      = max(df$MW, 1, na.rm = TRUE),
    quarters   = unname(quarter_list),
    ctaHead    = CLIENT_PDF_CTA_HEAD,
    contact    = CLIENT_PDF_CONTACT,
    disclaimer = CLIENT_PDF_DISCLAIMER,
    footerLine = scope$footer_line %||% ""
  ))
}

# ============================================================
# CONTACT DC OPERATORS - helpers
#   Emails open as drafts in the user's own Outlook (mailto:), so the
#   dashboard never sends anything itself.
# ============================================================

CT_EMAIL_RE <- "[A-Za-z0-9._%+'-]+@[A-Za-z0-9.-]+\\.[A-Za-z]{2,}"

# Words that look like names but aren't (titles, teams, labels)
CT_NOT_NAMES <- c(
  "sales", "team", "contact", "contacts", "director", "manager", "vp", "head", "account",
  "accounts", "colo", "colocation", "capacity", "info", "support", "channel", "business",
  "development", "senior", "regional", "the", "hi", "email", "mr", "mrs", "ms", "dr",
  "phone", "tel", "mobile", "cell", "ceo", "cto", "cfo", "coo", "president", "general",
  "partner", "partners", "partnerships", "operations", "solutions", "enterprise", "global",
  "executive", "lead", "main", "office", "primary", "secondary", "inquiries", "hello"
)

# "Jamie Crawford - jamie@x.com; sales@x.com" ->
#   email              name
#   jamie@x.com        Jamie
#   sales@x.com        NA
contact_people <- function(text) {
  empty <- tibble(email = character(), name = character())
  text <- paste(na.omit(as.character(text)), collapse = "\n")
  if (!nzchar(text)) return(empty)

  caps <- function(s) {
    rest <- str_replace_all(str_remove_all(s, CT_EMAIL_RE), "[^A-Za-z' ]", " ")
    w <- str_extract_all(rest, "\\b[A-Z][a-z']+\\b")[[1]]
    w[!tolower(w) %in% CT_NOT_NAMES]
  }
  # Match a name to the address: jamie@ / jamie.crawford@ -> Jamie;
  # cbern@ (surname) -> the word before Bern; else the first name nearby
  pick <- function(lp, own, prev) {
    l <- gsub("[^a-z]", "", tolower(lp))
    for (w in c(own, prev)) if (nchar(w) >= 2 && startsWith(l, tolower(w))) return(w)
    for (sq in list(own, prev)) {
      for (i in seq_along(sq)) {
        if (i > 1 && nchar(sq[i]) >= 3 && grepl(tolower(sq[i]), l, fixed = TRUE)) return(sq[i - 1])
      }
    }
    if (length(own)) return(own[1])
    m <- str_match(lp, "^([A-Za-z]{2,})[._][A-Za-z]{2,}$")[, 2]
    if (!is.na(m) && !tolower(m) %in% CT_NOT_NAMES) return(str_to_title(m))
    NA_character_
  }

  out <- list(); prev <- character(0)
  for (s in unlist(strsplit(text, "[;\n,|]+"))) {
    em <- str_extract_all(s, CT_EMAIL_RE)[[1]]
    own <- caps(s)
    if (length(em) == 0) { prev <- own; next }
    for (e in em) {
      out[[length(out) + 1]] <- tibble(email = tolower(e),
                                       name = pick(str_extract(e, "^[^@]+"), own, prev))
    }
    prev <- character(0)
  }
  out <- bind_rows(out)
  if (nrow(out) == 0) empty else distinct(out, email, .keep_all = TRUE)
}

ct_where <- function(market, state, country) {
  st <- str_squish(coalesce(as.character(state), ""))
  where <- ifelse(nzchar(st), st, str_squish(coalesce(as.character(country), "")))
  mk <- str_squish(coalesce(as.character(market), ""))
  ifelse(nzchar(where) & nzchar(mk), paste0(mk, ", ", where), ifelse(nzchar(mk), mk, where))
}

ct_word_count <- function(txt) {
  txt <- str_squish(paste(txt, collapse = " "))
  if (!nzchar(txt)) 0L else length(strsplit(txt, " ", fixed = TRUE)[[1]])
}

# ---------- Missing site data (utility rate, price per kW, cooling) ----------
# A site is flagged only when the field is blank for every row of that site.
# Each field has its own switch in the composer, and the email asks for a
# field only at the sites that are missing it.
CT_GAP_FIELDS <- tribble(
  ~id,       ~col,           ~sheet,                 ~label,         ~chip,             ~ask,                   ~icon,
  "utility", "Utility_Rate", "Utility Rate ($/kWh)", "Utility rate", "No utility rate", "utility rate ($/kWh)", "plug",
  "price",   "Price_per_kW", "Price ($/kW)",         "Price per kW", "No price/kW",     "price per kW",         "tag",
  "cooling", "Cooling",      "Cooling",              "Cooling",      "No cooling info", "cooling type",         "snowflake"
)

# Values that mean "we don't actually have it"
CT_BLANK_TOKENS <- c(
  "", "na", "n/a", "n.a.", "nan", "null", "none", "-", "--", "–", "—", "?", "??",
  "tbd", "tbc", "tba", "unknown", "pending", "not available", "not provided", "no data",
  "ask", "ask operator", "0", "$0", "0.00", "$0.00"
)

ct_is_missing <- function(x) {
  v <- str_to_lower(str_squish(coalesce(as.character(x), "")))
  v %in% CT_BLANK_TOKENS
}

# c("a", "b", "c") -> "a, b and c"
ct_join <- function(x) {
  x <- x[!is.na(x) & nzchar(x)]
  if (length(x) <= 1) return(paste(x, collapse = ""))
  paste0(paste(head(x, -1), collapse = ", "), " and ", tail(x, 1))
}

# rows: one row per site (Where, Market, MW, Up_lines, Quarters, Gaps)
# ask:  ids from CT_GAP_FIELDS whose switch is on
# Returns subject, body and the word count excluding the site list.
ct_build_email <- function(operator, rows, to, people, ask = character(0)) {
  ids <- CT_GAP_FIELDS$id
  ask_txt <- function(n) ct_join(CT_GAP_FIELDS$ask[match(n, ids)])

  # What to ask each site for: only switched-on fields that site is missing
  needs <- lapply(seq_len(nrow(rows)), function(i) {
    g <- if ("Gaps" %in% names(rows)) rows$Gaps[[i]] else character(0)
    ids[ids %in% intersect(g, ask)]
  })
  has_need <- lengths(needs) > 0
  any_need <- any(has_need)
  # Everything missing across the chosen sites, asked once in a single line
  asked <- ids[ids %in% unlist(needs)]

  # Site list (not counted toward the word limit)
  site_lines <- vapply(seq_len(nrow(rows)), function(i) {
    r <- rows[i, ]
    detail <- if (!is.na(r$Up_lines) && nzchar(r$Up_lines)) r$Up_lines
              else "any capacity coming available?"
    paste0("- ", r$Where, ": ", detail)
  }, character(1))

  gap_line <- if (any_need) {
    paste0("We're also looking to get info on the ", ask_txt(asked), ".")
  } else NULL

  # Subject: sites with their quarters, kept to a readable length
  parts <- vapply(seq_len(nrow(rows)), function(i) {
    qs <- rows$Quarters[[i]]
    if (length(qs) == 0 || all(is.na(qs))) return(rows$Market[i])
    q_txt <- if (length(qs) > 2) paste0(qs[1], " +", length(qs) - 1) else paste(qs, collapse = ", ")
    paste0(rows$Market[i], " (", q_txt, ")")
  }, character(1))
  subject <- paste0("Capacity check: ", operator, " - ")
  shown <- character(0)
  for (i in seq_along(parts)) {
    trial <- paste(c(shown, parts[i]), collapse = ", ")
    left <- length(parts) - i
    if (length(shown) > 0 && nchar(subject) + nchar(trial) + (if (left) 12 else 0) > 150) break
    shown <- c(shown, parts[i])
  }
  more <- length(parts) - length(shown)
  subject <- paste0(subject, paste(shown, collapse = ", "),
                    if (more > 0) paste0(" +", more, " more") else "")

  # Greeting: the contact's first name when the Contacts column gives one
  names_to <- unique(na.omit(people$name[match(tolower(to), people$email)]))
  greet <- if (length(to) >= 3 || length(names_to) >= 3) "Hi all,"
           else if (length(names_to) == 2) paste0("Hi ", names_to[1], " and ", names_to[2], ",")
           else if (length(names_to) == 1) paste0("Hi ", names_to, ",")
           else "Hi there,"

  intro <- paste0(
    "I'm reaching out from ByteBridge to keep our ", operator, " listings current for clients. ",
    "Could you confirm whether the upcoming capacity below is still available, and share any ",
    "changes to timing or size?"
  )
  ask <- if (any_need) {
    "An updated capacity sheet works too, and we're happy to hop on a call if that's easier."
  } else {
    paste0("If you have an updated capacity sheet, we'd love to see it, ",
           "and we're happy to hop on a call if that's easier.")
  }
  sign <- "Best,"

  body <- paste(c(greet, "", intro, "", site_lines, "",
                  if (any_need) c(gap_line, ""), ask, "", sign), collapse = "\n")
  list(
    subject   = subject,
    body      = body,
    words     = ct_word_count(c(greet, intro, gap_line, ask, sign)),
    highlight = gap_line,
    asked     = asked,
    n_asked   = sum(has_need)
  )
}

# One switch per missing field. It only shows when a selected site is missing that field.
ct_gap_toggle <- function(id, label, ic) {
  conditionalPanel(
    condition = paste0("Number(output.ct_gap_", id, ") > 0"),
    tags$label(
      class = "ct-gap-opt",
      span(class = "ct-gap-ic", icon(ic)),
      span(class = "ct-gap-txt",
           span(class = "ct-gap-name", label, span(class = "ct-gap-tag")),
           span(class = "ct-gap-meta", textOutput(paste0("ct_gap_", id, "_txt"), inline = TRUE))),
      span(class = "ct-switch",
           tags$input(id = paste0("ct_ask_", id), type = "checkbox", checked = NA,
                      `aria-label` = paste("Ask for", label)),
           span(class = "ct-switch-track"))
    )
  )
}

CT_WORD_LIMIT <- 75L

CONTACT_JS <- r"---(
window.dcMail = {
  payload: function() {
    var el = document.getElementById('contact_payload');
    if (!el) return null;
    try { return JSON.parse(el.getAttribute('data-mail')); } catch (e) { return null; }
  },
  to: function() {
    var i = document.getElementById('contact_to');
    return ((i && i.value) || '').split(/[;,\s]+/).filter(function(x) { return x.indexOf('@') > 0; });
  },
  copyText: function(t) {
    function fallback() {
      var ta = document.createElement('textarea');
      ta.value = t; ta.style.position = 'fixed'; ta.style.opacity = '0';
      document.body.appendChild(ta); ta.select();
      try { document.execCommand('copy'); } catch (e) {}
      ta.remove();
    }
    if (navigator.clipboard && window.isSecureContext) {
      return navigator.clipboard.writeText(t).catch(fallback);
    }
    fallback();
    return Promise.resolve();
  },
  // Outlook on the web (Microsoft 365). The /mail/0/ path skips the redirect
  // that used to drop the To, Subject and Body and land on the inbox.
  outlook: function() {
    var p = this.payload(); if (!p) return;
    var url = 'https://outlook.office.com/mail/0/deeplink/compose' +
              '?to=' + encodeURIComponent(this.to().join(';')) +
              '&subject=' + encodeURIComponent(p.subject) +
              '&body=' + encodeURIComponent(p.body);
    // No 'noopener' here: with it, window.open always returns null and
    // every click looked like a blocked pop-up.
    var w = window.open(url, '_blank');
    if (w) { try { w.opener = null; } catch (e) {} }
    Shiny.setInputValue('ct_opened', { n: Date.now(), via: 'outlook', blocked: !w }, { priority: 'event' });
  },
  open: function() { this.outlook(); },
  copy: function() {
    var p = this.payload(); if (!p) return;
    this.copyText('To: ' + this.to().join(', ') + '\nSubject: ' + p.subject + '\n\n' + p.body);
    Shiny.setInputValue('ct_copied', Date.now(), { priority: 'event' });
  },
  draft: function(el) {
    Shiny.setInputValue('ct_draft_op', { op: el.getAttribute('data-op'), n: Date.now() }, { priority: 'event' });
    var c = document.getElementById('ct_composer');
    if (c) setTimeout(function() { c.scrollIntoView({ behavior: 'smooth', block: 'start' }); }, 60);
  },
  // "Draft email" from another tab (tables, map popups, match cards):
  // the server switches to the Contact tab, then we scroll to the composer
  jump: function(el) {
    window.dcMailScroll = true;
    if (window.$ && $.fn) $('.leaflet-popup-close-button').each(function() { this.click(); });
    Shiny.setInputValue('ct_draft_op', { op: el.getAttribute('data-op'), site: el.getAttribute('data-site') || '',
                                         n: Date.now(), jump: true }, { priority: 'event' });
  }
};
$(document).on('shown.bs.tab', function() {
  if (!window.dcMailScroll) return;
  window.dcMailScroll = false;
  var c = document.getElementById('ct_composer');
  if (c) setTimeout(function() { c.scrollIntoView({ behavior: 'smooth', block: 'start' }); }, 250);
});
// The preview is redrawn often; re-apply the saved choice each time
$(document).on('shiny:value', function(e) {
});
)---"

CONTACT_CSS <- r"---(
/* ---------- Hero ---------- */
.ct-hero {
  position: relative; overflow: hidden; border-radius: 18px; padding: 26px 28px;
  margin-bottom: 18px; border: 1px solid var(--line);
  background:
    radial-gradient(600px 220px at 100% 0%, rgba(45,212,191,.16), transparent 60%),
    radial-gradient(700px 260px at 0% 100%, rgba(59,130,246,.18), transparent 60%),
    linear-gradient(135deg, #0E1726 0%, #0B1220 100%);
  display: flex; gap: 24px; align-items: flex-end; justify-content: space-between; flex-wrap: wrap;
}
.ct-eyebrow {
  display: inline-flex; align-items: center; gap: 8px; font-size: 11px; font-weight: 700;
  letter-spacing: .14em; text-transform: uppercase; color: #5EEAD4;
}
.ct-eyebrow .dot { width: 7px; height: 7px; border-radius: 50%; background: #2DD4BF; box-shadow: 0 0 0 4px rgba(45,212,191,.18); }
.ct-hero h2 { margin: 8px 0 6px; font-size: 26px; font-weight: 750; letter-spacing: -.02em; color: #F8FAFC; }
.ct-hero p { margin: 0; max-width: 620px; color: var(--ink-2); font-size: 14px; line-height: 1.55; }
.ct-steps { display: flex; gap: 8px; flex-wrap: wrap; margin-top: 16px; }
.ct-step {
  display: inline-flex; align-items: center; gap: 8px; padding: 6px 12px 6px 6px; border-radius: 999px;
  background: rgba(15,22,32,.7); border: 1px solid var(--line-2); font-size: 12.5px; color: var(--ink-2);
}
.ct-step b {
  width: 22px; height: 22px; border-radius: 50%; display: inline-flex; align-items: center; justify-content: center;
  background: rgba(59,130,246,.2); color: var(--blue-2); font-size: 11.5px;
}
.ct-hero-side { display: flex; flex-direction: column; gap: 8px; align-items: flex-end; }
.ct-hero-side .ct-label { font-size: 11.5px; color: var(--ink-3); text-transform: uppercase; letter-spacing: .08em; font-weight: 600; }

/* Segmented control (radio buttons) */
.ct-seg .shiny-options-group { display: inline-flex; padding: 4px; gap: 2px; border-radius: 12px; background: rgba(8,12,18,.7); border: 1px solid var(--line-2); }
.ct-seg .form-group { margin: 0; }
.ct-seg .radio-inline, .ct-seg .form-check-inline { margin: 0 !important; padding: 0 !important; }
.ct-seg input[type=radio] { position: absolute; opacity: 0; pointer-events: none; }
.ct-seg label span, .ct-seg .form-check-label {
  display: inline-block; padding: 7px 14px; border-radius: 9px; font-size: 13px; font-weight: 600;
  color: var(--ink-3); cursor: pointer; transition: all .15s ease; user-select: none;
}
.ct-seg label:hover span, .ct-seg .form-check-label:hover { color: var(--ink); }
.ct-seg input:checked + span, .ct-seg input:checked + .form-check-label {
  background: var(--blue); color: #fff; box-shadow: 0 6px 16px rgba(59,130,246,.35);
}
.ct-note { font-size: 12px; color: var(--ink-3); text-align: right; max-width: 440px; line-height: 1.45; }
.ct-note b { color: var(--ink-2); font-weight: 600; }

/* ---------- Freshness bar ---------- */
.ct-fresh-bar { display: flex; height: 14px; border-radius: 999px; overflow: hidden; background: var(--line); }
.ct-fresh-bar span { display: block; height: 100%; transition: width .4s ease; }
.ct-fresh-bar span + span { box-shadow: -2px 0 0 var(--panel); }
.ct-legend { display: flex; gap: 22px; flex-wrap: wrap; margin-top: 14px; }
.ct-legend div { display: flex; align-items: center; gap: 9px; font-size: 13px; color: var(--ink-2); }
.ct-legend i { width: 10px; height: 10px; border-radius: 3px; display: inline-block; }
.ct-legend b { color: #F8FAFC; font-variant-numeric: tabular-nums; }
.ct-legend small { color: var(--ink-3); }
.c-fresh { background: #22C55E; } .c-due { background: #F59E0B; } .c-over { background: #EF4444; } .c-unk { background: #475569; }

/* ---------- Check-in queue (operator cards) ---------- */
.ct-queue-tools { display: flex; align-items: center; gap: 12px; margin-bottom: 14px; flex-wrap: wrap; }
.ct-queue-tools .form-group { margin: 0; }
.ct-queue-tools input { min-width: 240px; }
.ct-queue-count { font-size: 12.5px; color: var(--ink-3); margin-left: auto; }
.ct-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(300px, 1fr)); gap: 14px; }
.ct-card {
  position: relative; display: flex; flex-direction: column; gap: 12px;
  padding: 16px 16px 14px; border-radius: 14px; background: var(--panel-2);
  border: 1px solid var(--line); transition: transform .15s ease, border-color .15s ease, box-shadow .15s ease;
}
.ct-card::before { content: ""; position: absolute; left: 0; top: 14px; bottom: 14px; width: 3px; border-radius: 0 3px 3px 0; background: #F59E0B; }
.ct-card.is-over::before { background: #EF4444; }
.ct-card:hover { transform: translateY(-2px); border-color: var(--line-2); box-shadow: 0 14px 30px rgba(0,0,0,.35); }
.ct-card-head { display: flex; align-items: flex-start; justify-content: space-between; gap: 10px; }
.ct-card-op { font-size: 15.5px; font-weight: 700; color: #F8FAFC; line-height: 1.25; }
.ct-card-sub { font-size: 12px; color: var(--ink-3); margin-top: 3px; }
.ct-stats { display: grid; grid-template-columns: repeat(3, 1fr); gap: 8px; }
.ct-stat { background: rgba(8,12,18,.55); border: 1px solid var(--line); border-radius: 10px; padding: 8px 10px; }
.ct-stat span { display: block; font-size: 10.5px; text-transform: uppercase; letter-spacing: .06em; color: var(--ink-3); }
.ct-stat b { font-size: 15px; color: #F1F5F9; font-variant-numeric: tabular-nums; }
.ct-sites { list-style: none; padding: 0; margin: 0; display: flex; flex-direction: column; gap: 6px; }
.ct-sites li { display: flex; align-items: center; justify-content: space-between; gap: 10px; font-size: 13px; color: var(--ink); }
.ct-sites li .nm { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.ct-sites .more { color: var(--ink-3); font-size: 12px; }
.ct-card-foot { display: flex; align-items: center; justify-content: space-between; gap: 10px; padding-top: 10px; border-top: 1px dashed var(--line-2); margin-top: auto; }
.ct-who { font-size: 12px; color: var(--ink-2); overflow: hidden; text-overflow: ellipsis; white-space: nowrap; min-width: 0; }
.ct-who i { color: var(--ink-3); margin-right: 6px; }
.ct-who.none { color: #FCD34D; }
.ct-draft-btn {
  flex: none; display: inline-flex; align-items: center; gap: 7px;
  border: 1px solid rgba(59,130,246,.55); background: rgba(59,130,246,.12); color: #DBEAFE;
  border-radius: 9px; padding: 6px 12px; font-size: 12.5px; font-weight: 650; transition: all .15s ease;
}
.ct-draft-btn:hover { background: var(--blue); border-color: var(--blue); color: #fff; }
.ct-draft-btn.is-active { background: var(--blue); border-color: var(--blue); color: #fff; box-shadow: 0 6px 16px rgba(59,130,246,.4); }
.ct-card.is-active { border-color: var(--blue); box-shadow: 0 0 0 1px rgba(59,130,246,.55), 0 14px 30px rgba(59,130,246,.18); }
.ct-more-wrap { text-align: center; margin-top: 16px; }
.ct-more-wrap a { color: var(--blue-2); font-weight: 600; text-decoration: none; font-size: 13px; }
.ct-all-clear { text-align: center; padding: 34px 16px; }
.ct-all-clear .ic { width: 54px; height: 54px; border-radius: 16px; margin: 0 auto 12px; display: flex; align-items: center; justify-content: center; font-size: 22px; background: rgba(34,197,94,.14); color: #4ADE80; }
.ct-all-clear h5 { color: #F1F5F9; margin: 0 0 4px; font-weight: 700; }
.ct-all-clear p { color: var(--ink-3); margin: 0; font-size: 13px; }

.ct-days {
  display: inline-block; padding: 2px 9px; border-radius: 999px; font-size: 11.5px; font-weight: 700;
  background: rgba(245,158,11,.14); color: #FCD34D; border: 1px solid rgba(245,158,11,.35);
  font-variant-numeric: tabular-nums; white-space: nowrap;
}
.ct-days.ct-old { background: rgba(239,68,68,.14); color: #FCA5A5; border-color: rgba(239,68,68,.4); }

/* ---------- Composer ---------- */
.ct-section-head { display: flex; align-items: baseline; gap: 12px; margin: 26px 0 12px; }
.ct-section-head h3 { margin: 0; font-size: 19px; font-weight: 750; color: #F8FAFC; letter-spacing: -.01em; }
.ct-section-head span { font-size: 13px; color: var(--ink-3); }
.ct-stepnum {
  display: inline-flex; align-items: center; gap: 10px; font-size: 12px; font-weight: 700;
  letter-spacing: .08em; text-transform: uppercase; color: var(--ink-3); margin: 6px 0 8px;
}
.ct-stepnum b { width: 22px; height: 22px; border-radius: 7px; display: inline-flex; align-items: center; justify-content: center; background: rgba(59,130,246,.18); color: var(--blue-2); font-size: 12px; letter-spacing: 0; }
.ct-picker-head { display: flex; align-items: center; gap: 10px; font-size: 12.5px; color: var(--ink-3); margin: 0 0 8px; }
.ct-picker-head a { color: var(--blue-2); text-decoration: none; font-weight: 600; }
.ct-picker-head a:hover { color: #fff; }
.ct-picker-head .sp { margin-left: auto; }
#ct_sites .checkbox, #ct_sites .form-check { margin: 0; padding: 0; }
#ct_sites label {
  display: flex; align-items: flex-start; gap: 10px; width: 100%; box-sizing: border-box;
  padding: 10px 12px; margin: 0 0 6px; border-radius: 11px;
  border: 1px solid var(--line); background: var(--panel-2); cursor: pointer; transition: all .12s ease;
}
#ct_sites label:hover { border-color: var(--line-2); }
#ct_sites input[type=checkbox] { margin-top: 3px; accent-color: #3B82F6; flex: none; }
#ct_sites label:has(input:checked) { border-color: rgba(59,130,246,.65); background: rgba(59,130,246,.09); }
/* Site clicked on the Upcoming Capacity side */
#ct_sites label:has(.ct-site.is-focus) {
  border-color: #3B82F6; background: rgba(59,130,246,.16);
  box-shadow: 0 0 0 1px rgba(59,130,246,.6); animation: ctFocusPulse 1.2s ease-out 2;
}
.ct-focus-tag {
  display: inline-flex; align-items: center; gap: 5px; margin-left: 8px; padding: 0 7px; border-radius: 5px;
  font-size: 10px; font-weight: 700; letter-spacing: .06em; text-transform: uppercase;
  color: #DBEAFE; background: rgba(59,130,246,.3); vertical-align: middle;
}
.ct-focus-tag i, .ct-focus-tag svg { font-size: 9px; }
@keyframes ctFocusPulse {
  0%   { box-shadow: 0 0 0 0 rgba(59,130,246,.65); }
  100% { box-shadow: 0 0 0 12px rgba(59,130,246,0); }
}
.ct-site { display: flex; flex-direction: column; gap: 2px; flex: 1; min-width: 0; }
.ct-site-top { display: flex; align-items: center; gap: 8px; justify-content: space-between; }
.ct-site-name { font-weight: 600; color: #F1F5F9; }
.ct-site-meta { font-size: 12px; color: var(--ink-3); }
.ct-site-picker-wrap { max-height: 380px; overflow-y: auto; padding-right: 4px; margin-bottom: 14px; }
.ct-hint { font-size: 12px; color: var(--ink-3); margin-top: -6px; }
.ct-blank { padding: 18px; border: 1px dashed var(--line-2); border-radius: 12px; color: var(--ink-3); font-size: 13px; text-align: center; margin-bottom: 14px; }

/* Email window */
.ct-window { border-radius: 14px; overflow: hidden; border: 1px solid var(--line-2); background: #0B121C; box-shadow: 0 18px 40px rgba(0,0,0,.4); }
.ct-window-bar { display: flex; align-items: center; gap: 8px; padding: 10px 14px; background: #101A27; border-bottom: 1px solid var(--line); }
.ct-window-bar i.d { width: 11px; height: 11px; border-radius: 50%; display: inline-block; }
.ct-window-bar .t { margin-left: 10px; font-size: 12.5px; color: var(--ink-3); font-weight: 600; }
.ct-row { display: flex; gap: 12px; padding: 11px 18px; border-bottom: 1px solid var(--line); font-size: 13.5px; align-items: baseline; }
.ct-k { width: 62px; flex: none; color: var(--ink-3); font-size: 11.5px; text-transform: uppercase; letter-spacing: .06em; }
.ct-v { color: var(--ink); min-width: 0; overflow-wrap: anywhere; }
.ct-v.ct-subject { font-weight: 650; color: #F8FAFC; }
.ct-chip { display: inline-block; padding: 2px 9px; border-radius: 999px; font-size: 12.5px; background: rgba(59,130,246,.14); color: #BFDBFE; margin: 0 4px 3px 0; }
.ct-none { color: #FCD34D; font-size: 12.5px; }
.ct-body {
  margin: 0; padding: 18px; white-space: pre-wrap; font-family: Inter, system-ui, sans-serif;
  font-size: 14px; line-height: 1.65; color: #E2E8F0; background: transparent; border: 0; min-height: 220px;
}
.ct-foot { display: flex; align-items: center; gap: 10px; flex-wrap: wrap; padding: 14px 18px; border-top: 1px solid var(--line); background: #0E1622; }
.ct-meter { display: flex; align-items: center; gap: 10px; margin-right: auto; font-size: 12px; color: var(--ink-3); }
.ct-meter .bar { width: 110px; height: 6px; border-radius: 999px; background: var(--line); overflow: hidden; }
.ct-meter .bar span { display: block; height: 100%; background: #22C55E; border-radius: 999px; }
.ct-meter.over .bar span { background: #EF4444; }
.ct-meter b { color: #F1F5F9; font-variant-numeric: tabular-nums; }
.ct-btn-outlook { display: inline-flex; align-items: center; gap: 8px; font-weight: 650; padding: 8px 16px; border-radius: 10px; box-shadow: 0 8px 20px rgba(59,130,246,.35); }
.ct-btn-ghost { display: inline-flex; align-items: center; gap: 7px; padding: 8px 13px; border-radius: 10px; border: 1px solid var(--line-2); background: transparent; color: var(--ink); font-weight: 600; font-size: 13px; }
.ct-btn-ghost:hover { border-color: var(--blue); color: #fff; }
.ct-empty { padding: 60px 20px; text-align: center; color: var(--ink-3); font-size: 13.5px; }
.ct-empty .ic { width: 56px; height: 56px; border-radius: 16px; margin: 0 auto 14px; display: flex; align-items: center; justify-content: center; font-size: 22px; background: rgba(59,130,246,.12); color: var(--blue-2); }
.ct-empty h5 { color: #F1F5F9; font-weight: 700; margin: 0 0 4px; font-size: 15px; }

/* ---------- Missing site data ----------
   Missing = "to request", not an error: cool blue/teal accents,
   dashed outlines for empty fields, solid green for on file. */
.ct-gap-chip {
  display: inline-flex; align-items: center; gap: 6px; padding: 2px 9px 2px 7px; border-radius: 7px;
  font-size: 11px; font-weight: 600; line-height: 1.55; white-space: nowrap; letter-spacing: .01em;
  color: var(--ink-2); background: rgba(96,165,250,.06); border: 1px dashed rgba(96,165,250,.42);
}
.ct-gap-chip i { font-size: 10px; color: var(--blue-2); }
.ct-gap-chip b {
  min-width: 17px; height: 17px; padding: 0 5px; border-radius: 5px; display: inline-flex; align-items: center; justify-content: center;
  background: rgba(96,165,250,.18); color: #DBEAFE; font-size: 10.5px; font-variant-numeric: tabular-nums;
}
.ct-gap-chip.ok { color: #A7F3D0; background: rgba(45,212,191,.08); border: 1px solid rgba(45,212,191,.28); }
.ct-gap-chip.ok i { color: #5EEAD4; }
.ct-site-gaps { display: flex; flex-wrap: wrap; gap: 5px; margin-top: 6px; }
.ct-card-gaps { display: flex; align-items: center; flex-wrap: wrap; gap: 6px; }
.ct-card-gaps .lbl {
  display: inline-flex; align-items: center; gap: 6px; margin-right: 2px; color: var(--ink-3);
  font-size: 10.5px; font-weight: 700; text-transform: uppercase; letter-spacing: .08em;
}
.ct-card-gaps .lbl i { color: var(--blue-2); }

/* Overview card */
.ct-gap-top { display: flex; align-items: center; gap: 16px; margin-bottom: 20px; }
.ct-ring {
  --p: 0; width: 64px; height: 64px; border-radius: 50%; flex: none; display: grid; place-items: center;
  background: conic-gradient(from -90deg, #2DD4BF 0, #3B82F6 calc(var(--p) * 1%), var(--line) 0);
  box-shadow: 0 0 0 1px var(--line), 0 10px 24px rgba(45,212,191,.12);
}
.ct-ring span {
  width: 50px; height: 50px; border-radius: 50%; background: var(--panel); display: grid; place-items: center;
  font-size: 13px; font-weight: 750; color: #F8FAFC; font-variant-numeric: tabular-nums; letter-spacing: -.01em;
}
.ct-gap-top-txt b { display: block; font-size: 15.5px; color: #F8FAFC; font-weight: 700; letter-spacing: -.01em; }
.ct-gap-top-txt small { color: var(--ink-3); font-size: 12px; line-height: 1.4; }
.ct-gapbar { margin-bottom: 14px; }
.ct-gapbar-top { display: flex; justify-content: space-between; align-items: baseline; font-size: 13px; color: var(--ink-2); margin-bottom: 7px; }
.ct-gapbar-top i { color: var(--ink-3); margin-right: 8px; width: 14px; text-align: center; }
.ct-gapbar-num { color: var(--ink-3); font-size: 12px; }
.ct-gapbar-num b { color: #F1F5F9; font-size: 13px; font-variant-numeric: tabular-nums; }
.ct-gapbar-num small { color: var(--ink-3); margin-left: 6px; font-variant-numeric: tabular-nums; }
.ct-gapbar-track { height: 6px; border-radius: 999px; background: var(--line); overflow: hidden; }
.ct-gapbar-track span {
  display: block; height: 100%; border-radius: 999px; transition: width .5s cubic-bezier(.2,.8,.2,1);
  background: linear-gradient(90deg, #3B82F6, #60A5FA);
}
.ct-gap-foot { display: flex; gap: 8px; align-items: flex-start; font-size: 12px; color: var(--ink-3); margin-top: 6px; padding-top: 12px; border-top: 1px dashed var(--line-2); line-height: 1.45; }
.ct-gap-foot i { color: #5EEAD4; margin-top: 2px; }

/* Composer: summary + per-field switches */
.ct-gap-flag, .ct-gap-allset {
  position: relative; display: flex; gap: 11px; align-items: flex-start; padding: 11px 13px 11px 15px;
  border-radius: 11px; font-size: 12.5px; line-height: 1.5; margin-bottom: 8px; color: var(--ink-2);
  background: var(--panel-2); border: 1px solid var(--line); overflow: hidden;
}
.ct-gap-flag::before, .ct-gap-allset::before { content: ""; position: absolute; left: 0; top: 0; bottom: 0; width: 3px; }
.ct-gap-flag::before { background: linear-gradient(180deg, #60A5FA, #3B82F6); }
.ct-gap-allset::before { background: linear-gradient(180deg, #5EEAD4, #2DD4BF); }
.ct-gap-flag > i { color: var(--blue-2); margin-top: 3px; }
.ct-gap-allset > i { color: #5EEAD4; margin-top: 3px; }
.ct-gap-flag b, .ct-gap-allset b { color: #F1F5F9; }
.ct-gap-list { margin-bottom: 4px; }
.ct-gap-opt {
  display: flex; align-items: center; gap: 12px; width: 100%; box-sizing: border-box;
  padding: 10px 12px; margin: 0 0 6px; border-radius: 11px; cursor: pointer;
  border: 1px solid rgba(59,130,246,.45); background: rgba(59,130,246,.07);
  transition: border-color .15s ease, background .15s ease;
}
.ct-gap-opt:hover { border-color: rgba(96,165,250,.7); }
.ct-gap-opt:has(input:not(:checked)) { border-color: var(--line); background: var(--panel-2); }
.ct-gap-opt:has(input:not(:checked)) .ct-gap-name { color: var(--ink-2); }
.ct-gap-opt:has(input:not(:checked)) .ct-gap-ic { background: rgba(100,116,139,.14); color: var(--ink-3); border-color: transparent; }
.ct-gap-opt:has(input:not(:checked)) .ct-gap-tag { color: var(--ink-3); border-color: var(--line-2); }
.ct-gap-tag::before { content: "To request"; }
.ct-gap-opt:has(input:not(:checked)) .ct-gap-tag::before { content: "Skipped"; }
.ct-gap-ic {
  width: 32px; height: 32px; border-radius: 9px; flex: none; display: inline-flex; align-items: center; justify-content: center;
  background: rgba(59,130,246,.16); color: #BFDBFE; border: 1px solid rgba(96,165,250,.25); transition: all .15s ease;
}
.ct-gap-txt { display: flex; flex-direction: column; flex: 1; min-width: 0; gap: 1px; }
.ct-gap-name { display: flex; align-items: center; gap: 8px; font-weight: 650; color: #F1F5F9; font-size: 13.5px; }
.ct-gap-tag {
  font-size: 9.5px; font-weight: 700; letter-spacing: .08em; text-transform: uppercase;
  padding: 0 6px; border-radius: 5px; color: #93C5FD; border: 1px dashed rgba(96,165,250,.5);
}
.ct-gap-meta { font-size: 12px; color: var(--ink-3); }
.ct-switch { position: relative; flex: none; width: 40px; height: 22px; }
.ct-switch input { position: absolute; inset: 0; width: 100%; height: 100%; margin: 0; opacity: 0; cursor: pointer; z-index: 1; }
.ct-switch-track { position: absolute; inset: 0; border-radius: 999px; background: var(--line-2); transition: background .18s ease, box-shadow .18s ease; }
.ct-switch-track::after {
  content: ""; position: absolute; top: 3px; left: 3px; width: 16px; height: 16px; border-radius: 50%;
  background: #fff; box-shadow: 0 1px 3px rgba(0,0,0,.4); transition: transform .18s cubic-bezier(.2,.8,.2,1);
}
.ct-switch input:checked + .ct-switch-track { background: var(--blue); box-shadow: 0 4px 12px rgba(59,130,246,.4); }
.ct-switch input:checked + .ct-switch-track::after { transform: translateX(18px); }
.ct-switch input:focus-visible + .ct-switch-track { outline: 2px solid var(--blue-2); outline-offset: 2px; }
.ct-gap-onfile { font-size: 12px; color: var(--ink-3); margin: 2px 0 14px; }
.ct-gap-onfile i { color: #5EEAD4; margin-right: 6px; }

/* Preview: what the email asks for */
.ct-chip.gap { background: transparent; color: #BFDBFE; border: 1px dashed rgba(96,165,250,.5); }
.ct-chip.gap i { margin-right: 5px; font-size: 11px; color: var(--blue-2); }
.ct-asks-note { font-size: 12px; color: var(--ink-3); }
mark.ct-ask-hl {
  background: linear-gradient(transparent 58%, rgba(59,130,246,.28) 58%); color: #E0EAFF;
  padding: 0 1px; border-radius: 2px;
}

@media (max-width: 768px) {
  .ct-hero { padding: 20px; }
  .ct-hero-side { align-items: flex-start; }
  .ct-note { text-align: left; }
  .ct-queue-count { margin-left: 0; }
}
)---"

# Server part of the Contact DC Operators tab (called from main_server)
contact_server <- function(input, output, session, raw_data, raw_pipeline, today_q, refresh_trigger) {

  # One row per site, with upcoming capacity, contacts and last-change date
  ct_sites <- reactive({
    refresh_trigger()
    cur <- raw_data()
    pipe <- raw_pipeline()
    tq <- today_q()
    act <- tryCatch(load_site_activity(), error = function(e) {
      message("Site activity unavailable: ", conditionMessage(e)); NULL })

    sites <- cur %>%
      filter(!is.na(Operator), nzchar(str_squish(Operator))) %>%
      mutate(key = site_key_of(Operator, City_clean, State, Country)) %>%
      group_by(key) %>%
      summarise(
        Operator = first(Operator),
        Market   = first(coalesce(City_clean, City)),
        State    = first(State),
        Country  = first(Country),
        MW       = if (all(is.na(Capacity_MW_est))) NA_real_ else sum(Capacity_MW_est, na.rm = TRUE),
        Contacts = paste(unique(na.omit(Contacts[nzchar(str_squish(coalesce(Contacts, "")))])), collapse = "\n"),
        # Flag a field only when no row of the site has it
        gap_utility = all(ct_is_missing(Utility_Rate)),
        gap_price   = all(ct_is_missing(Price_per_kW)),
        gap_cooling = all(ct_is_missing(Cooling)),
        .groups = "drop"
      )

    up <- pipe %>%
      filter(!is.na(Operator), !is.na(Quarter_Date), Quarter_Date >= tq,
             coalesce(MW_available, 0) > 0) %>%
      mutate(key = site_key_of(Operator, City_clean, State, Country)) %>%
      group_by(key, Quarter, Quarter_Date) %>%
      summarise(MWq = sum(MW_available), .groups = "drop") %>%
      arrange(key, Quarter_Date) %>%
      group_by(key) %>%
      summarise(
        Next_Q   = first(Quarter),
        Up_MW    = sum(MWq),
        Quarters = list(Quarter),
        Up_lines = paste0(fmt_cap(MWq), " in ", Quarter, collapse = "; "),
        .groups  = "drop"
      )

    out <- sites %>%
      left_join(up, by = "key") %>%
      mutate(Where = ct_where(Market, State, Country))
    out$Quarters <- lapply(out$Quarters, function(q) if (is.null(q)) character(0) else q)
    out$Gaps <- lapply(seq_len(nrow(out)), function(i)
      CT_GAP_FIELDS$id[c(out$gap_utility[i], out$gap_price[i], out$gap_cooling[i])])
    out$n_gaps <- lengths(out$Gaps)

    if (!is.null(act) && nrow(act) > 0) {
      out <- out %>%
        left_join(act %>% select(key, last_changed, exact), by = "key") %>%
        mutate(Last = as.Date(substr(last_changed, 1, 10)))
      tracking_start <- suppressWarnings(min(as.Date(substr(act$first_seen, 1, 10)), na.rm = TRUE))
    } else {
      out <- out %>% mutate(Last = as.Date(NA), exact = NA)
      tracking_start <- as.Date(NA)
    }
    out$Days <- as.integer(Sys.Date() - out$Last)
    ppl <- lapply(out$Contacts, contact_people)
    out$n_emails <- vapply(ppl, nrow, integer(1))
    out$first_email <- vapply(ppl, function(p) if (nrow(p)) p$email[1] else NA_character_, character(1))
    attr(out, "tracking_start") <- if (is.finite(tracking_start)) tracking_start else as.Date(NA)
    out
  })

  ct_threshold <- reactive(as.integer(input$ct_days %||% 90))

  ct_stale <- reactive({
    ct_sites() %>% filter(!is.na(Days), Days >= ct_threshold()) %>% arrange(desc(Days), Operator, Where)
  })

  # ---------- KPIs ----------
  output$ct_kpi_sites   <- renderText(format(nrow(ct_stale()), big.mark = ","))
  output$ct_kpi_ops     <- renderText(format(n_distinct(ct_stale()$Operator), big.mark = ","))
  output$ct_kpi_mw      <- renderText({
    mw <- sum(ct_stale()$Up_MW, na.rm = TRUE)
    if (mw > 0) fmt_cap(mw) else "0 MW"
  })
  output$ct_kpi_noemail <- renderText(format(sum(ct_stale()$n_emails == 0), big.mark = ","))

  output$ct_tracking_note <- renderUI({
    start <- attr(ct_sites(), "tracking_start")
    if (is.na(start)) return(div(class = "ct-note", "Change tracking starts with the next import."))
    ready <- start + ct_threshold()
    if (Sys.Date() < ready) {
      div(class = "ct-note", "Tracking changes since ", tags$b(format(start, "%b %d, %Y")),
          ". Unchanged sites start showing here from ", tags$b(format(ready, "%b %d")), ".")
    } else {
      div(class = "ct-note", "Change dates from the import history, tracked since ",
          tags$b(format(start, "%b %d, %Y")), ".")
    }
  })

  # ---------- Freshness across all sites ----------
  output$ct_freshness <- renderUI({
    s <- ct_sites()
    th <- ct_threshold()
    n <- nrow(s)
    if (n == 0) return(div(class = "ct-note", "No sites loaded."))
    k <- c(
      fresh = sum(!is.na(s$Days) & s$Days < th),
      due   = sum(!is.na(s$Days) & s$Days >= th & s$Days < 2 * th),
      over  = sum(!is.na(s$Days) & s$Days >= 2 * th),
      unk   = sum(is.na(s$Days))
    )
    pct <- round(100 * k / n, 1)
    seg <- function(cls, p, lbl) if (p > 0) span(class = cls, style = paste0("width:", p, "%"), title = lbl)
    leg <- function(cls, lbl, v, p) if (v > 0 || cls != "c-unk")
      div(tags$i(class = cls), span(lbl), tags$b(format(v, big.mark = ",")), tags$small(paste0(round(p), "%")))
    tagList(
      div(class = "ct-fresh-bar",
          seg("c-fresh", pct["fresh"], "Recently changed"),
          seg("c-due",   pct["due"],   "Due for a check-in"),
          seg("c-over",  pct["over"],  "Overdue"),
          seg("c-unk",   pct["unk"],   "Not tracked yet")),
      div(class = "ct-legend",
          leg("c-fresh", paste0("Changed in the last ", th, " days"), k["fresh"], pct["fresh"]),
          leg("c-due",   paste0("Due (", th, "+ days)"), k["due"], pct["due"]),
          leg("c-over",  paste0("Overdue (", 2 * th, "+ days)"), k["over"], pct["over"]),
          leg("c-unk",   "Not tracked yet", k["unk"], pct["unk"]))
    )
  })

  # ---------- Missing site data across all sites ----------
  output$ct_gaps_overview <- renderUI({
    s <- ct_sites()
    n <- nrow(s)
    if (n == 0) return(div(class = "ct-note", "No sites loaded."))
    complete <- sum(s$n_gaps == 0)
    p_done <- round(100 * complete / n)
    bars <- lapply(seq_len(nrow(CT_GAP_FIELDS)), function(i) {
      f <- CT_GAP_FIELDS[i, ]
      k <- sum(s[[paste0("gap_", f$id)]], na.rm = TRUE)
      p <- round(100 * k / n)
      div(class = "ct-gapbar",
          div(class = "ct-gapbar-top",
              span(icon(f$icon), f$label),
              span(class = "ct-gapbar-num", tags$b(format(k, big.mark = ",")), " missing",
                   tags$small(paste0(p, "%")))),
          div(class = "ct-gapbar-track", span(style = paste0("width:", p, "%")),
              title = paste0(f$sheet, ": blank for ", k, " of ", n, " sites")))
    })
    tagList(
      div(class = "ct-gap-top",
          div(class = "ct-ring", style = paste0("--p:", p_done), span(paste0(p_done, "%"))),
          div(class = "ct-gap-top-txt",
              tags$b(paste0(format(complete, big.mark = ","), " of ", format(n, big.mark = ","),
                            " sites complete")),
              tags$small("Utility rate, price per kW and cooling all filled in"))),
      bars,
      div(class = "ct-gap-foot", icon("wand-magic-sparkles"), span(
          "Draft an email and the missing fields are asked for in one line."))
    )
  })

  # ---------- Check-in queue: one card per operator ----------
  ct_show_all <- reactiveVal(FALSE)
  observeEvent(input$ct_more, ct_show_all(!ct_show_all()))
  ct_filter <- debounce(reactive(str_squish(input$ct_filter %||% "")), 250)

  ct_queue <- reactive({
    s <- ct_stale()
    all_s <- ct_sites()
    if (nrow(s) == 0) return(NULL)
    totals <- all_s %>% count(Operator, name = "n_total")
    s %>%
      group_by(Operator) %>%
      summarise(
        n_due   = n(),
        oldest  = max(Days),
        up_mw   = sum(Up_MW, na.rm = TRUE),
        email   = first(na.omit(first_email)),
        n_mail  = sum(n_emails),
        sites   = list(tibble(Where = Where, Days = Days)),
        g_utility = sum(gap_utility),
        g_price   = sum(gap_price),
        g_cooling = sum(gap_cooling),
        .groups = "drop"
      ) %>%
      left_join(totals, by = "Operator") %>%
      arrange(desc(oldest), desc(n_due))
  })

  output$ct_queue_count <- renderText({
    q <- ct_queue()
    if (is.null(q)) "" else paste0(nrow(q), if (nrow(q) == 1) " operator" else " operators",
                                   " · ", sum(q$n_due), " sites")
  })

  output$ct_queue <- renderUI({
    q <- ct_queue()
    th <- ct_threshold()
    if (is.null(q)) {
      return(div(class = "ct-all-clear",
                 div(class = "ic", icon("circle-check")),
                 tags$h5("All caught up"),
                 tags$p(paste0("Every site has changed in the last ", th, " days."))))
    }
    f <- ct_filter()
    if (nzchar(f)) q <- q %>% filter(str_detect(str_to_lower(Operator), fixed(str_to_lower(f))))
    if (nrow(q) == 0) return(div(class = "ct-blank", "No operator matches that search."))

    limit <- 9
    shown <- if (ct_show_all() || nrow(q) <= limit) q else head(q, limit)

    cards <- lapply(seq_len(nrow(shown)), function(i) {
      r <- shown[i, ]
      st <- r$sites[[1]] %>% arrange(desc(Days))
      top <- head(st, 3)
      div(
        class = paste("ct-card", if (r$oldest >= 2 * th) "is-over",
                      if (identical(r$Operator, input$ct_operator)) "is-active"),
        div(class = "ct-card-head",
            div(div(class = "ct-card-op", r$Operator),
                div(class = "ct-card-sub", paste0(r$n_due, " of ", r$n_total,
                                                  if (r$n_total == 1) " site" else " sites", " due"))),
            span(class = paste("ct-days", if (r$oldest >= 2 * th) "ct-old"), paste(r$oldest, "days"))),
        div(class = "ct-stats",
            div(class = "ct-stat", span("Sites due"), tags$b(r$n_due)),
            div(class = "ct-stat", span("Oldest"), tags$b(paste0(r$oldest, "d"))),
            div(class = "ct-stat", span("Upcoming"), tags$b(if (r$up_mw > 0) fmt_cap(r$up_mw) else "–"))),
        tags$ul(class = "ct-sites",
                lapply(seq_len(nrow(top)), function(j) {
                  tags$li(span(class = "nm", top$Where[j]),
                          span(class = paste("ct-days", if (top$Days[j] >= 2 * th) "ct-old"),
                               paste0(top$Days[j], "d")))
                }),
                if (nrow(st) > 3) tags$li(span(class = "more", paste0("+", nrow(st) - 3, " more")))),
        {
          gn <- c(utility = r$g_utility, price = r$g_price, cooling = r$g_cooling)
          if (sum(gn) > 0) div(
            class = "ct-card-gaps",
            span(class = "lbl", icon("clipboard-list"), "To request"),
            lapply(names(gn)[gn > 0], function(id) {
              f <- CT_GAP_FIELDS[CT_GAP_FIELDS$id == id, ]
              span(class = "ct-gap-chip", title = paste0(f$sheet, " is blank for ", gn[[id]], " due site(s)"),
                   icon(f$icon), f$label, tags$b(gn[[id]]))
            }))
        },
        div(class = "ct-card-foot",
            if (!is.na(r$email)) div(class = "ct-who", icon("at"), r$email)
            else div(class = "ct-who none", icon("triangle-exclamation"), "No email in the sheet"),
            if (identical(r$Operator, input$ct_operator)) {
              tags$button(type = "button", class = "ct-draft-btn is-active", `data-op` = r$Operator,
                          onclick = "dcMail.draft(this)", icon("pen-to-square"), "Drafting")
            } else {
              tags$button(type = "button", class = "ct-draft-btn", `data-op` = r$Operator,
                          onclick = "dcMail.draft(this)", icon("pen-to-square"), "Draft email")
            })
      )
    })

    tagList(
      div(class = "ct-grid", cards),
      if (nrow(q) > limit) div(class = "ct-more-wrap",
        actionLink("ct_more", if (ct_show_all()) "Show fewer" else paste("Show all", nrow(q), "operators")))
    )
  })

  # ---------- Composer: operator & sites ----------
  observe({
    s <- ct_sites()
    stale_ops <- ct_stale() %>% count(Operator, name = "due")
    ops <- s %>% count(Operator, name = "n") %>% left_join(stale_ops, by = "Operator") %>%
      mutate(due = coalesce(due, 0L)) %>% arrange(desc(due), Operator)
    labels <- paste0(ops$Operator, "  —  ", ops$n, if_else(ops$n == 1, " site", " sites"),
                     if_else(ops$due > 0, paste0(", ", ops$due, " due"), ""))
    sel <- isolate(input$ct_operator)
    updateSelectizeInput(session, "ct_operator", choices = setNames(ops$Operator, labels),
                         selected = if (!is.null(sel) && sel %in% ops$Operator) sel else character(0))
  })

  ct_op_sites <- reactive({
    req(input$ct_operator)
    ct_sites() %>% filter(Operator == input$ct_operator) %>%
      arrange(desc(coalesce(Days, 0L) >= ct_threshold()), is.na(Next_Q), Where)
  })

  ct_default_keys <- function(rows) {
    due <- rows$key[!is.na(rows$Days) & rows$Days >= ct_threshold()]
    if (length(due)) due else if (nrow(rows) <= 6) rows$key else character(0)
  }

  output$ct_site_picker <- renderUI({
    if (!isTruthy(input$ct_operator)) {
      return(div(class = "ct-blank", "Choose an operator above to see its sites."))
    }
    rows <- ct_op_sites()
    th <- ct_threshold()
    foc <- ct_focus_site()
    if (!is.null(foc) && !foc %in% rows$key) foc <- NULL
    labels <- lapply(seq_len(nrow(rows)), function(i) {
      r <- rows[i, ]
      meta <- if (!is.na(r$Up_lines)) r$Up_lines
              else if (!is.na(r$MW)) paste0("No upcoming capacity on file (", fmt_cap(r$MW), " total site size)")
              else "No upcoming capacity on file"
      div(class = paste("ct-site", if (identical(r$key, foc)) "is-focus"),
          div(class = "ct-site-top",
              span(class = "ct-site-name", r$Where,
                   if (identical(r$key, foc)) span(class = "ct-focus-tag", icon("arrow-pointer"), "You clicked")),
              if (!is.na(r$Days) && r$Days >= th)
                span(class = paste("ct-days", if (r$Days >= 2 * th) "ct-old"), paste0(r$Days, "d"))),
          span(class = "ct-site-meta", meta),
          div(class = "ct-site-gaps",
              if (length(r$Gaps[[1]]) == 0) {
                span(class = "ct-gap-chip ok", icon("check"), "Pricing & cooling on file")
              } else {
                lapply(r$Gaps[[1]], function(id) {
                  f <- CT_GAP_FIELDS[CT_GAP_FIELDS$id == id, ]
                  span(class = "ct-gap-chip", title = paste(f$sheet, "is blank in the sheet"),
                       icon(f$icon), f$chip)
                })
              }))
    })
    tagList(
      div(class = "ct-picker-head",
          span(paste0(nrow(rows), if (nrow(rows) == 1) " site" else " sites")),
          span(class = "sp"),
          actionLink("ct_sel_due", "Due"), span("·"),
          actionLink("ct_sel_all", "All"), span("·"),
          actionLink("ct_sel_none", "None")),
      div(class = "ct-site-picker-wrap",
          checkboxGroupInput("ct_sites", NULL, choiceNames = labels, choiceValues = rows$key,
                             selected = if (!is.null(foc)) foc else ct_default_keys(rows), width = "100%"))
    )
  })

  observeEvent(input$ct_sel_due,  updateCheckboxGroupInput(session, "ct_sites", selected = ct_default_keys(ct_op_sites())))
  observeEvent(input$ct_sel_all,  updateCheckboxGroupInput(session, "ct_sites", selected = ct_op_sites()$key))
  observeEvent(input$ct_sel_none, updateCheckboxGroupInput(session, "ct_sites", selected = character(0)))

  # "Draft email" on an operator card: load that operator with its due sites ticked
  # Site clicked on another tab (Upcoming Capacity row, map popup, match card)
  ct_focus_site <- reactiveVal(NULL)

  observeEvent(input$ct_draft_op, {
    op <- input$ct_draft_op$op
    site <- input$ct_draft_op$site
    ct_focus_site(if (!is.null(site) && nzchar(site)) site else NULL)
    if (identical(op, input$ct_operator)) {
      rows <- ct_op_sites()
      foc <- ct_focus_site()
      updateCheckboxGroupInput(session, "ct_sites",
                               selected = if (!is.null(foc) && foc %in% rows$key) foc else ct_default_keys(rows))
    } else {
      updateSelectizeInput(session, "ct_operator", selected = op)
    }
  })

  ct_chosen <- reactive({
    rows <- ct_op_sites()
    rows[rows$key %in% (input$ct_sites %||% character(0)), , drop = FALSE]
  })

  ct_people <- reactive({
    req(input$ct_operator)
    contact_people(ct_op_sites()$Contacts)
  })

  # Fill "Send to" from the chosen sites' contacts (or the operator's, if none)
  observeEvent(list(input$ct_operator, input$ct_sites), ignoreNULL = FALSE, {
    if (!isTruthy(input$ct_operator)) return()
    em <- contact_people(ct_chosen()$Contacts)$email
    if (length(em) == 0) em <- ct_people()$email
    updateTextInput(session, "contact_to", value = paste(em, collapse = ", "))
  })

  ct_to <- debounce(reactive({
    x <- str_split(input$contact_to %||% "", "[;,\\s]+")[[1]]
    x[str_detect(x, "@")]
  }), 400)

  # ---------- Missing data to request ----------
  # How many of the ticked sites are missing each field
  ct_gap_counts <- reactive({
    ids <- CT_GAP_FIELDS$id
    zero <- setNames(integer(length(ids)), ids)
    if (!isTruthy(input$ct_operator)) return(list(n = 0L, cnt = zero, sites = 0L))
    rows <- ct_chosen()
    if (nrow(rows) == 0) return(list(n = 0L, cnt = zero, sites = 0L))
    cnt <- vapply(ids, function(id) sum(vapply(rows$Gaps, function(g) id %in% g, logical(1))), integer(1))
    list(n = nrow(rows), cnt = setNames(cnt, ids), sites = sum(rows$n_gaps > 0))
  })

  for (gid in CT_GAP_FIELDS$id) local({
    id <- gid
    out_n <- paste0("ct_gap_", id)
    output[[out_n]] <- renderText(ct_gap_counts()$cnt[[id]])
    outputOptions(output, out_n, suspendWhenHidden = FALSE)
    output[[paste0(out_n, "_txt")]] <- renderText({
      g <- ct_gap_counts()
      if (g$n == 1) "Blank in the sheet for this site"
      else paste0("Blank for ", g$cnt[[id]], " of ", g$n, " selected sites")
    })
  })

  # Fields whose switch is on
  ct_asked <- reactive({
    ids <- CT_GAP_FIELDS$id
    ids[vapply(ids, function(id) !isFALSE(input[[paste0("ct_ask_", id)]]), logical(1))]
  })

  # A new operator starts with every switch on
  observeEvent(input$ct_operator, {
    for (id in CT_GAP_FIELDS$id) updateCheckboxInput(session, paste0("ct_ask_", id), value = TRUE)
  })

  output$ct_gap_summary <- renderUI({
    if (!isTruthy(input$ct_operator)) {
      return(div(class = "ct-blank", "Missing utility rates, pricing and cooling show up here."))
    }
    g <- ct_gap_counts()
    if (g$n == 0) return(div(class = "ct-blank", "Tick a site to check its data."))
    if (sum(g$cnt) == 0) {
      return(div(class = "ct-gap-allset", icon("circle-check"),
                 div(tags$b("Everything's on file."),
                     " Utility rate, price per kW and cooling are filled in for ",
                     if (g$n == 1) "this site" else "these sites", ", so the email only asks about capacity.")))
    }
    n_missing <- sum(g$cnt > 0)
    verb <- if (g$sites == 1) " is missing " else " are missing "
    div(class = "ct-gap-flag", icon("clipboard-list"),
        div(tags$b(paste0(g$sites, " of ", g$n, if (g$n == 1) " site" else " sites")), verb,
            tags$b(paste0(n_missing, if (n_missing == 1) " field" else " fields")),
            " in the sheet. Switched-on fields are asked for in one short line."))
  })

  output$ct_gap_onfile <- renderUI({
    g <- ct_gap_counts()
    if (g$n == 0 || sum(g$cnt) == 0) return(NULL)
    on_file <- CT_GAP_FIELDS$label[g$cnt == 0]
    if (length(on_file) == 0) return(NULL)
    div(class = "ct-gap-onfile", icon("circle-check"), paste0(ct_join(on_file), " already on file"))
  })

  # ---------- Preview ----------
  output$ct_preview <- renderUI({
    win <- function(...) div(class = "ct-window",
      div(class = "ct-window-bar",
          tags$i(class = "d", style = "background:#EF4444"),
          tags$i(class = "d", style = "background:#F59E0B"),
          tags$i(class = "d", style = "background:#22C55E"),
          span(class = "t", "New message")),
      ...)

    if (!isTruthy(input$ct_operator)) {
      return(win(div(class = "ct-empty", div(class = "ic", icon("envelope-open-text")),
                     tags$h5("Your email builds itself here"),
                     "Pick an operator, or click Draft email on a card above.")))
    }
    rows <- ct_chosen()
    if (nrow(rows) == 0) {
      return(win(div(class = "ct-empty", div(class = "ic", icon("list-check")),
                     tags$h5("No sites selected"),
                     "Tick at least one site to mention in the email.")))
    }
    to <- ct_to()
    mail <- ct_build_email(input$ct_operator, rows, to, ct_people(), ask = ct_asked())
    pct <- min(100, round(100 * mail$words / CT_WORD_LIMIT))

    # Highlight the missing-data questions in the preview
    body_html <- htmltools::htmlEscape(mail$body)
    for (h in mail$highlight) {
      eh <- htmltools::htmlEscape(h)
      body_html <- gsub(eh, paste0("<mark class=\"ct-ask-hl\">", eh, "</mark>"), body_html, fixed = TRUE)
    }

    win(
      div(class = "ct-row", span(class = "ct-k", "To"),
          span(class = "ct-v",
               if (length(to)) lapply(to, function(e) span(class = "ct-chip", e))
               else span(class = "ct-none", icon("triangle-exclamation"),
                         " No email in the sheet. Add one under Send to, or in Outlook."))),
      div(class = "ct-row", span(class = "ct-k", "Subject"), span(class = "ct-v ct-subject", mail$subject)),
      if (length(mail$asked)) div(
        class = "ct-row", span(class = "ct-k", "Asks"),
        span(class = "ct-v",
             lapply(mail$asked, function(id) {
               f <- CT_GAP_FIELDS[CT_GAP_FIELDS$id == id, ]
               span(class = "ct-chip gap", icon(f$icon), f$label)
             }),
             span(class = "ct-asks-note",
                  paste0(" for ", mail$n_asked, if (mail$n_asked == 1) " site" else " sites",
                         " missing it in the sheet")))),
      tags$pre(class = "ct-body", HTML(body_html)),
      div(class = "ct-foot",
          div(class = paste("ct-meter", if (mail$words > CT_WORD_LIMIT) "over"),
              div(class = "bar", span(style = paste0("width:", pct, "%"))),
              span(tags$b(mail$words), paste0(" / ", CT_WORD_LIMIT, " words"),
                   span(style = "opacity:.75", paste0("  +  ", nrow(rows), if (nrow(rows) == 1) " site" else " sites")))),
          tags$button(type = "button", class = "ct-btn-ghost", onclick = "dcMail.copy()",
                      icon("copy"), "Copy"),
          # Main button: always Outlook on the web (see the note at the top
          # of the file for why the Outlook app is not offered)
          tags$button(type = "button", class = "btn btn-primary ct-btn-outlook", onclick = "dcMail.open()",
                      title = "Opens a new draft in Outlook on the web, with everything filled in",
                      icon("envelope-open-text"), "Open in Outlook")),
      div(id = "contact_payload", style = "display:none",
          `data-mail` = as.character(jsonlite::toJSON(
            list(subject = mail$subject, body = mail$body), auto_unbox = TRUE)))
    )
  })

  observeEvent(input$ct_opened, {
    o <- input$ct_opened
    if (identical(o$via, "outlook") && isTRUE(o$blocked)) {
      showNotification("Your browser blocked the new tab. Allow pop-ups for this site and try again.",
                       type = "warning", duration = 8)
    } else {
      showNotification(paste("Draft opened in Outlook on the web. If you only see the inbox,",
                             "sign in there first and click again."), duration = 7)
    }
  })
  observeEvent(input$ct_copied, showNotification("Email copied to the clipboard.", duration = 3))
}

# ============================================================
# UI HELPERS
# ============================================================

# Range slider with two editable number boxes (kept in sync by the server)
range_slider <- function(id, min = 0, max = 100, value = c(0, 100), step = 1) {
  div(
    class = "range-wrap",
    div(
      class = "range-inputs",
      numericInput(paste0(id, "_lo"), NULL, value = value[1], min = min, step = step),
      span(class = "range-dash", "\u2013"),
      numericInput(paste0(id, "_hi"), NULL, value = value[2], min = min, step = step)
    ),
    sliderInput(id, NULL, min = min, max = max, value = value, step = step)
  )
}

# Hover / keyboard-focus tooltip in the dashboard's own style. (A plain
# title="" attribute shows the browser's grey system box, which looks out of
# place on the dark theme and covers the tabs.)
with_tip <- function(tag, text, placement = "bottom") {
  if (is.null(text)) return(tag)
  bslib::tooltip(tag, text, placement = placement)
}

# Headline number tile. `hint` is the tooltip that explains exactly what
# the number counts.
kpi <- function(tone, ic, label, out_id, hint = NULL) {
  with_tip(
    div(
      class = paste("kpi", paste0("kpi-", tone)),
      div(class = "kpi-icon", icon(ic)),
      div(
        class = "kpi-text",
        div(class = "kpi-label", label),
        div(class = "kpi-value", textOutput(out_id, inline = TRUE))
      )
    ),
    hint
  )
}

# Card header with an icon and an optional hint
card_title <- function(ic, title, hint = NULL) {
  card_header(
    class = "dc-card-head",
    span(class = "dc-card-ic", icon(ic)),
    span(class = "dc-card-title", title),
    if (!is.null(hint)) span(class = "dc-card-hint", hint)
  )
}

# Shared look for plotly charts on the dark theme
dark_plot <- function(p, ...) {
  p %>%
    layout(
      paper_bgcolor = "rgba(0,0,0,0)",
      plot_bgcolor = "rgba(0,0,0,0)",
      font = list(color = "#E2E8F0", family = "Inter"),
      hoverlabel = list(bgcolor = "#0B1220", bordercolor = "#334155",
                        font = list(color = "#F1F5F9", family = "Inter")),
      ...
    ) %>%
    config(displayModeBar = FALSE, responsive = TRUE)
}

empty_plot <- function(msg) {
  plot_ly() %>%
    dark_plot(
      xaxis = list(visible = FALSE),
      yaxis = list(visible = FALSE),
      annotations = list(list(
        text = msg, x = 0.5, y = 0.5, xref = "paper", yref = "paper",
        showarrow = FALSE, font = list(size = 14, color = "#94A3B8")
      ))
    )
}


# ---- Globe shared by both tabs: one dot per place, sized and coloured by MW ----
# df needs: Latitude, Longitude, MW, hover
GLOBE_SCALE_CYAN  <- list(c(0, "#1E3A8A"), c(0.5, "#22D3EE"), c(1, "#E0F2FE"))
GLOBE_SCALE_AMBER <- list(c(0, "#B45309"), c(0.5, "#F59E0B"), c(1, "#FEF3C7"))

globe_plot <- function(df, colorscale) {
  mw_max <- max(df$MW, 1)
  df$dot <- 7 + 20 * sqrt(df$MW / mw_max)
  axis_grid <- list(showgrid = TRUE, gridcolor = "rgba(148,163,184,0.10)", gridwidth = 0.5, dtick = 30)
  
  plot_ly(
    df, type = "scattergeo", mode = "markers",
    lat = ~Latitude, lon = ~Longitude, text = ~hover, hoverinfo = "text",
    marker = list(
      size = ~dot, sizemode = "diameter", color = ~MW,
      colorscale = colorscale,
      opacity = 0.92, line = list(color = "rgba(255,255,255,0.75)", width = 1)
    )
  ) %>%
    dark_plot(
      geo = list(
        projection = list(type = "orthographic",
                          rotation = list(lon = df$Longitude[which.max(df$MW)], lat = 22, roll = 0)),
        showland = TRUE, landcolor = "#13202F",
        showocean = TRUE, oceancolor = "#070C14",
        showcountries = TRUE, countrycolor = "rgba(148,163,184,0.28)",
        showcoastlines = TRUE, coastlinecolor = "rgba(125,211,252,0.45)", coastlinewidth = 0.8,
        showlakes = FALSE, showframe = FALSE, bgcolor = "rgba(0,0,0,0)",
        lonaxis = axis_grid, lataxis = axis_grid
      ),
      margin = list(l = 0, r = 0, t = 0, b = 0),
      showlegend = FALSE
    )
}

# ---- Animated 3D charts: drawn in the browser by VIZ3D_JS, fed through custom messages ----
send_bars3d <- function(session, id, labels = character(0), values = numeric(0), vlabels = NULL,
                        tips = character(0), empty = NULL) {
  session$sendCustomMessage("dcBars3d", list(
    id = id, empty = empty,
    labels = as.list(as.character(labels)), values = as.list(as.numeric(values)),
    vlabels = as.list(as.character(if (is.null(vlabels)) values else vlabels)),
    tips = as.list(as.character(tips))
  ))
}

send_donut3d <- function(session, id, labels = character(0), values = numeric(0), tips = character(0),
                         center_value = "", center_label = "", empty = NULL) {
  session$sendCustomMessage("dcDonut3d", list(
    id = id, empty = empty, center_value = center_value, center_label = center_label,
    labels = as.list(as.character(labels)), values = as.list(as.numeric(values)),
    tips = as.list(as.character(tips))
  ))
}

send_runway <- function(session, id, quarters = character(0), rows = character(0), r = integer(0),
                        c = integer(0), mw = numeric(0), tips = character(0), cum = numeric(0),
                        other_row = -1L, empty = NULL) {
  session$sendCustomMessage("dcRunway", list(
    id = id, empty = empty, other_row = other_row,
    quarters = as.list(as.character(quarters)), rows = as.list(as.character(rows)),
    r = as.list(as.integer(r)), c = as.list(as.integer(c)), mw = as.list(as.numeric(mw)),
    tip = as.list(as.character(tips)), cum = as.list(as.numeric(cum))
  ))
}

# "Draft email" button that opens the Contact tab composer for an operator.
# popup = TRUE gives the light style used inside Leaflet popups.
# site = site key (site_key_of()): that site is ticked and highlighted in the composer.
draft_btn_html <- function(operator, popup = FALSE, site = NULL) {
  op <- htmltools::htmlEscape(coalesce(as.character(operator), ""), attribute = TRUE)
  sk <- if (is.null(site)) "" else htmltools::htmlEscape(coalesce(as.character(site), ""), attribute = TRUE)
  ifelse(
    nzchar(op),
    paste0(
      if (popup) "<div class='map-draft-wrap'>" else "",
      "<button type='button' class='", if (popup) "map-draft-btn" else "row-draft-btn",
      "' data-op='", op, "' data-site='", sk,
      "' onclick='dcMail.jump(this)' title='Draft a capacity-check email to ", op, "'>",
      "<i class='fa-solid fa-pen-to-square' aria-hidden='true'></i> Draft email</button>",
      if (popup) "</div>" else ""
    ),
    ""
  )
}

# Adds an in-cell bar to a numeric column (skipped if the column has no data)
add_color_bar <- function(dt, df, col, color = "#2563EB") {
  v <- suppressWarnings(as.numeric(df[[col]]))
  rng <- suppressWarnings(range(v, na.rm = TRUE))
  if (length(v) == 0 || !all(is.finite(rng))) return(dt)
  if (rng[1] == rng[2]) rng[2] <- rng[1] + 1
  
  dt %>% formatStyle(
    col,
    background = styleColorBar(rng, color),
    backgroundSize = "96% 62%",
    backgroundRepeat = "no-repeat",
    backgroundPosition = "center"
  )
}

# ============================================================
# JAVASCRIPT
# ============================================================

APP_JS <- r"---(
$(function() {
  // Sliders created inside hidden panels can render with zero width;
  // refresh them whenever the tab changes.
  $(document).on('shown.bs.tab', function() {
    setTimeout(function() {
      $('input.js-range-slider').each(function() {
        var inst = $(this).data('ionRangeSlider');
        if (inst) inst.update();
      });
      window.dispatchEvent(new Event('resize'));
    }, 200);
  });

    // ---- Highlight window timeline (quarter strip) ----
    var hlOn = false;
    var tlDrag = false;
    function tlBars() { return $('#hl_tl_wrap .tl-col'); }
    function tlSet(idx) {
      var $b = tlBars();
      if (!$b.length) return;
      idx = Math.max(0, Math.min(idx, $b.length - 1));
      var mw = 0;
      $b.each(function(i) {
        var inside = i <= idx;
        $(this).toggleClass('in', inside).toggleClass('edge', i === idx)
               .attr('aria-pressed', i === idx ? 'true' : 'false');
        if (inside) mw += parseFloat($(this).attr('data-mw')) || 0;
      });
      var q = $b.eq(idx).attr('data-q');
      $('#hl_tl_read').html('Through <b>' + q + '</b> &middot; ' +
        Math.round(mw).toLocaleString() + ' MW arriving');
      $('#hl_tl_wrap').attr('data-idx', idx);
      Shiny.setInputValue('hl_through', q);
    }
    function tlInit() {
      var $w = $('#hl_tl_wrap');
      if (!$w.length) return;
      $w.toggleClass('is-on', hlOn);
      tlSet(parseInt($w.attr('data-default'), 10) || 0);
    }
    $(document).on('shiny:value', function(e) {
      if (e.name === 'hl_timeline') setTimeout(tlInit, 60);
    });
    $(document).on('pointerdown', '#hl_tl_wrap .tl-col', function() {
      tlDrag = true;
      tlSet($(this).index());
    });
    $(document).on('pointerenter', '#hl_tl_wrap .tl-col', function() {
      if (tlDrag) tlSet($(this).index());
    });
    $(document).on('pointerup pointercancel', function() { tlDrag = false; });
    $(document).on('click', '#hl_tl_wrap .tl-col', function() {
      tlSet($(this).index());
    });
    $(document).on('keydown', '#hl_tl_wrap .tl-col', function(e) {
      var i = $(this).index();
      if (e.key === 'ArrowRight') { e.preventDefault(); tlSet(i + 1); tlBars().eq(Math.min(i + 1, tlBars().length - 1)).focus(); }
      if (e.key === 'ArrowLeft')  { e.preventDefault(); tlSet(i - 1); tlBars().eq(Math.max(i - 1, 0)).focus(); }
    });
    $(document).on('click', '#hl_tl_wrap .tl-chip', function() {
      var n = parseInt($(this).attr('data-n'), 10);
      tlSet(n >= 99 ? tlBars().length - 1 : n - 1);
    });

    // Highlight button: off <-> on
   Shiny.addCustomMessageHandler('hl_state', function(on) {
    hlOn = on;
    $('#hl_tl_wrap').toggleClass('is-on', on);
    $('#highlight_toggle')
      .toggleClass('is-on', on)
      .attr('aria-pressed', on ? 'true' : 'false')
      .find('.hl-sub')
      .text(on ? 'Showing on map' : 'Click to highlight on map');
  });

  // ==========================================================
  // SEARCH BAR: suggestions, arrow keys, "/" or Ctrl/Cmd+K, clear
  // ==========================================================
  var SUG = [];
  var shown = [];
  var active = -1;

  function $inp() { return $('#global_search'); }
  function $box() { return $('#sb_suggest'); }

  function syncHasText() {
    var v = $inp().val() || '';
    $('.sb-search').toggleClass('has-text', v.length > 0);
  }

  function hideSuggest() {
    $box().removeClass('open').empty();
    $inp().attr('aria-expanded', 'false');
    shown = [];
    active = -1;
  }

  function highlightInto($el, text, q) {
    var i = q ? text.toLowerCase().indexOf(q) : -1;
    if (i < 0) { $el.text(text); return; }
    $el.append(document.createTextNode(text.slice(0, i)));
    $el.append($('<mark>').text(text.slice(i, i + q.length)));
    $el.append(document.createTextNode(text.slice(i + q.length)));
  }

  function renderSuggest() {
    var raw = $inp().val() || '';
    var q = raw.replace(/"/g, '').trim().toLowerCase();
    if (!q || document.activeElement !== $inp()[0]) { hideSuggest(); return; }

    var starts = [], inside = [];
    for (var i = 0; i < SUG.length; i++) {
      var p = SUG[i].t.toLowerCase().indexOf(q);
      if (p === 0) starts.push(SUG[i]);
      else if (p > 0) inside.push(SUG[i]);
      if (starts.length >= 8) break;
    }
    shown = starts.concat(inside).slice(0, 8);

    if (!shown.length) { hideSuggest(); return; }

    var $b = $box().empty();
    shown.forEach(function(s, idx) {
      var $it = $('<div class="sb-sug-item" role="option"></div>').attr('data-i', idx);
      var $t = $('<span class="sb-sug-text"></span>');
      highlightInto($t, s.t, q);
      $it.append($t, $('<span class="sb-sug-type"></span>').text(s.k));
      $b.append($it);
    });
    active = -1;
    $b.addClass('open');
    $inp().attr('aria-expanded', 'true');
  }

  function setActive(n) {
    var $items = $box().children('.sb-sug-item');
    if (!$items.length) return;
    active = (n + $items.length) % $items.length;
    $items.removeClass('active').eq(active).addClass('active');
    var el = $items.eq(active)[0];
    if (el && el.scrollIntoView) el.scrollIntoView({ block: 'nearest' });
  }

  function choose(i) {
  var s = shown[i];
  if (!s) return;

  Shiny.setInputValue('search_selection', {
    value: s.t,
    type: s.k
  }, {priority: 'event'});

  $inp().val(s.t);
  hideSuggest();
  $inp().focus();
}

  Shiny.addCustomMessageHandler('search_suggest', function(m) {
    var l = [].concat(m.labels || []);
    var k = [].concat(m.types || []);
    SUG = l.map(function(x, i) { return { t: String(x), k: k[i] }; });
  });

  $inp().attr({
    autocomplete: 'off',
    spellcheck: 'false',
    role: 'combobox',
    'aria-autocomplete': 'list',
    'aria-controls': 'sb_suggest',
    'aria-expanded': 'false'
  });
  syncHasText();

  $(document).on('input focusin', '#global_search', function() {
    syncHasText();
    renderSuggest();
  });

  $(document).on('focusout', '#global_search', function() {
    setTimeout(hideSuggest, 120);
  });

  $(document).on('shiny:inputchanged', function(e) {
    if (e.name === 'global_search') {
      $('.sb-search').toggleClass('has-text', !!e.value && String(e.value).length > 0);
    }
  });

  $(document).on('keydown', '#global_search', function(e) {
    var open = $box().hasClass('open');
    if (e.key === 'ArrowDown') {
      e.preventDefault();
      if (!open) renderSuggest();
      setActive(active + 1);
    } else if (e.key === 'ArrowUp') {
      if (open) {
        e.preventDefault();
        setActive(active < 0 ? shown.length - 1 : active - 1);
      }
    } else if (e.key === 'Enter') {
      if (open && active >= 0) { e.preventDefault(); choose(active); }
      else hideSuggest();
    } else if (e.key === 'Escape') {
      if (open) hideSuggest();
      else if (this.value) $(this).val('').trigger('input');
      else this.blur();
    }
  });

  $(document).on('mousedown', '.sb-sug-item', function(e) {
    e.preventDefault();
    choose(parseInt($(this).attr('data-i'), 10));
  });

  $(document).on('mousemove', '.sb-sug-item', function() {
    var n = parseInt($(this).attr('data-i'), 10);
    if (n !== active) setActive(n);
  });

  $(document).on('click', '#sb_search_clear', function(e) {
    e.preventDefault();
    $inp().val('').trigger('input');
    hideSuggest();
    $inp().focus();
  });

  $(document).on('keydown', function(e) {
    var t = e.target || {};
    var tag = (t.tagName || '').toLowerCase();
    var typing = tag === 'input' || tag === 'textarea' || tag === 'select' ||
                 t.isContentEditable;
    var isK = (e.ctrlKey || e.metaKey) && String(e.key).toLowerCase() === 'k';
    if ((e.key === '/' && !typing) || isK) {
      if ($inp().is(':visible')) {
        e.preventDefault();
        $inp().focus().select();
      }
    }
  });

  // ==========================================================
  // TABLE NOTES: the (i) button only tells the server which row
  // was clicked. The server answers with a modal, so nothing is
  // shown until the button is pressed.
  // ==========================================================
  $(document).on('click', 'button.note-btn', function(e) {
    e.preventDefault();
    e.stopPropagation();
    var b = this;
    Shiny.setInputValue('note_click', {
      title: b.getAttribute('data-title') || '',
      sub:   b.getAttribute('data-sub') || '',
      note:  b.getAttribute('data-note') || ''
    }, { priority: 'event' });
  });
});
)---"

# Cluster bubble icon for the Data Centers map.
#   orange -> any site inside is highlighted (coming online soon)
#   heat   -> colour of the largest current site inside
#   gray   -> everything inside has no current capacity
CLUSTER_ICON_JS <- r"---(
function(cluster) {
  var kids = cluster.getAllChildMarkers();
  var best = null, anyOrange = false, anyGray = false;
  kids.forEach(function(m) {
    var o = m.options;
    var fc = (o.fillColor || '').toUpperCase();
    if (fc === '#F59E0B') anyOrange = true;
    if (fc === '#9CA3AF') anyGray = true;
    if (fc !== '#9CA3AF' && fc !== '#FFFFFF' &&
        (best === null || o.radius > best.options.radius)) best = m;
  });
  var col = anyOrange ? '#F59E0B'
          : (best ? best.options.fillColor
          : (anyGray ? '#9CA3AF' : '#FFFFFF'));
  var isWhite = (String(col).toUpperCase() === '#FFFFFF');
  var n = cluster.getChildCount();
  return L.divIcon({
    html: '<div style="background:' + col + ';' +
          'color:' + (isWhite ? '#111827' : '#fff') + ';' +
          'text-shadow:' + (isWhite ? 'none' : '0 0 3px #000') + ';' +
          'font-weight:700;width:36px;height:36px;line-height:36px;' +
          'border-radius:50%;text-align:center;' +
          'border:2px solid ' + (isWhite ? '#6B7280' : 'rgba(255,255,255,.6)') + ';' +
          'opacity:.9">' + n + '</div>',
    className: '',
    iconSize: L.point(36, 36)
  });
}
)---"

# ============================================================
# CSS
# Plain CSS in its own <style> tag (not run through Sass), so a
# rule can never be silently dropped by the theme compiler.
# ============================================================

APP_CSS <- r"---(
:root {
  --bg: #080C12;
  --panel: #0F1620;
  --panel-2: #131C28;
  --line: #1E2A3A;
  --line-2: #2A3A50;
  --ink: #E6EDF6;
  --ink-2: #A3B2C6;
  --ink-3: #8394AB;
  --blue: #3B82F6;
  --blue-2: #60A5FA;
  --amber: #F59E0B;
  --green: #22C55E;
}

html, body, .bslib-page-sidebar, .bslib-sidebar-layout,
.bslib-sidebar-layout > .main, .tab-content, .container-fluid {
  background-color: var(--bg) !important;
  color: var(--ink) !important;
}

body {
  background-image:
    radial-gradient(1100px 500px at 85% -10%, rgba(59,130,246,.10), transparent 60%),
    radial-gradient(800px 400px at -10% 110%, rgba(59,130,246,.06), transparent 60%);
  background-attachment: fixed;
}

/* ---------- Header ---------- */
.bslib-page-sidebar > header, .bslib-page-title {
  background: transparent !important;
}
.app-title {
  display: flex; align-items: center; gap: 14px; width: 100%;
}
.app-title img { height: 46px; border-radius: 8px; }
.app-title-text { line-height: 1.15; }
.app-title-name { font-size: 20px; font-weight: 700; letter-spacing: -.01em; color: #F8FAFC; }
.app-title-sub  { font-size: 12.5px; color: var(--ink-3); margin-top: 2px; }
.app-title-right { margin-left: auto; display: flex; align-items: center; gap: 10px; }

.pill {
  display: inline-flex; align-items: center; gap: 8px;
  padding: 5px 12px; border-radius: 999px;
  border: 1px solid var(--line-2); background: rgba(15,22,32,.8);
  font-size: 12px; color: var(--ink-2); text-decoration: none;
}
.pill .live-dot {
  width: 7px; height: 7px; border-radius: 50%; background: var(--green);
  box-shadow: 0 0 0 3px rgba(34,197,94,.18);
}
a.pill:hover { border-color: var(--blue); color: #fff; }
.pill-warn {
  border-color: rgba(245,158,11,.5); color: #FCD34D;
  background: rgba(245,158,11,.10); cursor: pointer;
}
a.pill.pill-warn:hover { border-color: var(--amber); color: #FDE68A; }

/* ---------- Tabs ---------- */
.nav-tabs { border-bottom: 1px solid var(--line) !important; margin-bottom: 18px; gap: 4px; }
.nav-tabs .nav-link {
  color: var(--ink-3) !important; border: 0 !important; background: transparent !important;
  padding: 10px 16px; font-weight: 600; font-size: 14px;
  border-bottom: 2px solid transparent !important;
}
.nav-tabs .nav-link:hover { color: var(--ink) !important; }
.nav-tabs .nav-link.active {
  color: #fff !important; border-bottom-color: var(--blue) !important;
}

/* ---------- Cards ---------- */
.card, .card-body {
  background-color: var(--panel) !important;
  color: var(--ink) !important;
  border-color: var(--line) !important;
}
.card {
  border-radius: 14px !important;
  box-shadow: 0 1px 0 rgba(255,255,255,.03) inset, 0 12px 28px rgba(0,0,0,.28);
  margin-bottom: 16px;
}
.card-header, .card-footer {
  background-color: var(--panel) !important;
  color: var(--ink) !important;
  border-color: var(--line) !important;
}
.dc-card-head { display: flex; align-items: center; gap: 10px; padding: 12px 18px !important; }
.dc-card-ic {
  width: 28px; height: 28px; border-radius: 8px;
  display: inline-flex; align-items: center; justify-content: center;
  background: rgba(59,130,246,.14); color: var(--blue-2); font-size: 13px;
}
.dc-card-title { font-weight: 650; font-size: 14.5px; color: #F1F5F9; }
.dc-card-hint { margin-left: auto; font-size: 12px; color: var(--ink-3); }

/* ---------- KPI tiles ---------- */
.kpi {
  display: flex; align-items: center; gap: 16px;
  padding: 18px 20px; border-radius: 14px;
  background: var(--panel); border: 1px solid var(--line);
  position: relative; overflow: hidden;
}
.kpi::before {
  content: ""; position: absolute; left: 0; top: 0; bottom: 0; width: 3px;
  background: var(--accent, var(--blue));
}
.kpi-icon {
  flex: none; width: 46px; height: 46px; border-radius: 12px;
  display: inline-flex; align-items: center; justify-content: center;
  font-size: 19px; color: var(--accent, var(--blue));
  background: color-mix(in srgb, var(--accent, #3B82F6) 14%, transparent);
}
.kpi-label { font-size: 13px; color: var(--ink-2); }
.kpi-value {
  font-size: 30px; font-weight: 750; letter-spacing: -.02em;
  color: #F8FAFC; line-height: 1.15; font-variant-numeric: tabular-nums;
}
.kpi-yellow { --accent: #FACC15; }
.kpi-blue   { --accent: #3B82F6; }
.kpi-teal   { --accent: #2DD4BF; }
.kpi-violet  { --accent: #A855F7; }

/* ---------- Sidebar ---------- */
.bslib-sidebar-layout > .sidebar {
  background-color: #0B1119 !important;
  color: var(--ink) !important;
  border-right: 1px solid var(--line) !important;
}
.sb-summary {
  background: var(--panel-2); border: 1px solid var(--line);
  border-radius: 12px; padding: 10px 14px; margin-bottom: 12px;
}
.sb-summary-main { font-size: 13px; color: var(--ink-2); }
.sb-summary-main b { font-size: 22px; color: var(--blue-2); }

.form-control, .selectize-input {
  background-color: #080C12 !important; color: var(--ink) !important;
  border-color: var(--line) !important;
}
.selectize-dropdown {
  background-color: var(--panel) !important; color: var(--ink) !important;
  border-color: var(--line) !important;
  z-index: 5000 !important;               /* float above sidebar/accordion */
  box-shadow: 0 12px 32px rgba(0,0,0,.55);
}
.selectize-dropdown .selectize-dropdown-content { max-height: 320px !important; }
.selectize-dropdown .option { padding: 7px 12px; }
.selectize-dropdown .active { background: rgba(59,130,246,.22) !important; color: #fff !important; }
.form-control:focus, .selectize-input.focus {
  box-shadow: 0 0 0 .2rem rgba(59,130,246,.25) !important;
  border-color: var(--blue) !important;
}

/* Search bar */
.sb-search { position: relative; margin-bottom: 12px; }
.sb-search .form-group, .sb-search .shiny-input-container { margin: 0 !important; width: 100% !important; }
.sb-search input#global_search {
  height: 42px; padding: 0 44px 0 40px; border-radius: 999px !important;
  background-color: #080C12 !important; border: 1px solid var(--line-2) !important;
  color: var(--ink) !important; font-size: 13.5px;
  transition: border-color .15s ease, box-shadow .15s ease;
}
.sb-search input#global_search::placeholder { color: var(--ink-3); }
.sb-search input#global_search:focus {
  border-color: var(--blue) !important;
  box-shadow: 0 0 0 .22rem rgba(59,130,246,.22) !important; outline: none;
}
.sb-search-icon {
  position: absolute; left: 15px; top: 50%; transform: translateY(-50%);
  color: var(--ink-3); font-size: 13px; pointer-events: none; z-index: 3;
}
.sb-search:focus-within .sb-search-icon { color: var(--blue-2); }
.sb-search-kbd {
  position: absolute; right: 12px; top: 50%; transform: translateY(-50%);
  min-width: 22px; height: 22px; padding: 0 6px; line-height: 20px; text-align: center;
  border: 1px solid #334155; border-bottom-width: 2px; border-radius: 6px;
  background: var(--panel); color: var(--ink-2);
  font-family: inherit; font-size: 11px; font-weight: 600;
  pointer-events: none; z-index: 3;
}
.sb-search:focus-within .sb-search-kbd, .sb-search.has-text .sb-search-kbd { display: none; }
@media (hover: none) { .sb-search-kbd { display: none; } }
.sb-search-clear {
  position: absolute; right: 10px; top: 50%; transform: translateY(-50%);
  width: 22px; height: 22px; padding: 0; border: 0; line-height: 21px; text-align: center;
  border-radius: 50%; background: #1E293B; color: var(--ink-2);
  font-size: 15px; font-weight: 700; display: none; z-index: 3; cursor: pointer;
}
.sb-search-clear:hover { background: #334155; color: #F87171; }
.sb-search.has-text .sb-search-clear { display: block; }
.sb-suggest {
  display: none; position: absolute; left: 0; right: 0; top: calc(100% + 6px);
  z-index: 1050; max-height: 320px; overflow-y: auto; padding: 5px;
  background: var(--panel); border: 1px solid var(--line-2); border-radius: 12px;
  box-shadow: 0 14px 32px rgba(0,0,0,.55);
}
.sb-suggest.open { display: block; }
.sb-sug-item {
  display: flex; align-items: center; justify-content: space-between;
  gap: 10px; padding: 7px 10px; border-radius: 8px;
  font-size: 13px; color: #CBD5E1; cursor: pointer;
}
.sb-sug-item.active { background: rgba(59,130,246,.18); color: #F1F5F9; }
.sb-sug-text { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.sb-sug-text mark { background: transparent; color: var(--blue-2); font-weight: 700; padding: 0; }
.sb-sug-type {
  flex: none; padding: 1px 8px; font-size: 11px; color: var(--ink-3);
  border: 1px solid var(--line); border-radius: 999px;
}
.sb-sug-item.active .sb-sug-type { border-color: var(--blue); color: #93C5FD; }

.sb-search-status {
  display: flex; align-items: flex-start; gap: 8px; margin: -4px 4px 12px;
  font-size: 12px; line-height: 1.4; color: var(--ink-2);
}
.sb-search-status b { color: var(--ink); font-weight: 600; }
.sb-search-status .sb-dot {
  flex: none; width: 7px; height: 7px; margin-top: 5px; border-radius: 50%;
  background: var(--green); box-shadow: 0 0 6px rgba(34,197,94,.6);
}
.sb-search-status.is-empty { color: #FBBF24; }
.sb-search-status.is-empty b { color: #FDE68A; }

.sb-presets { display: flex; gap: 6px; flex-wrap: wrap; margin-bottom: 12px; }
.sb-presets .btn { flex: 1; }
.sb-presets .btn.is-active {
  background: var(--blue); border-color: var(--blue); color: #fff;
}
.sb-note {
  display: flex; gap: 8px; align-items: flex-start;
  font-size: 12px; line-height: 1.4; color: var(--ink-3); margin: -2px 2px 10px;
}
.sb-chips { margin-bottom: 8px; }
.sb-chip {
  display: inline-flex; align-items: center; gap: 6px;
  background: #1E293B; border: 1px solid #334155; border-radius: 999px;
  padding: 2px 10px; font-size: 12px; margin: 0 6px 6px 0;
}
.sb-chip-x { color: var(--ink-2); text-decoration: none; font-weight: 700; }
.sb-chip-x:hover { color: #F87171; }
.sb-footer { font-size: 11px; color: var(--ink-3); text-align: center; margin-top: 10px; }

.accordion {
  --bs-accordion-bg: transparent;
  --bs-accordion-border-color: var(--line);
  --bs-accordion-btn-color: var(--ink);
  --bs-accordion-btn-bg: var(--panel);
  --bs-accordion-active-bg: #0B1220;
  --bs-accordion-active-color: #93C5FD;
  --bs-accordion-btn-focus-box-shadow: 0 0 0 .2rem rgba(59,130,246,.25);
}
.accordion-button { font-size: 13px; font-weight: 600; }
.accordion-button::after { filter: invert(1); }

.seg-toggle .shiny-options-group {
  display: flex; background: #080C12; border: 1px solid var(--line);
  border-radius: 8px; padding: 3px;
}
.seg-toggle .form-check { flex: 1; margin: 0; padding: 0; }
.seg-toggle .form-check-input { position: absolute; opacity: 0; }
.seg-toggle .form-check-label {
  display: block; text-align: center; padding: 6px 0; border-radius: 6px;
  cursor: pointer; color: var(--ink-2); font-size: 13px; transition: all .15s;
}
.seg-toggle .form-check-input:checked + .form-check-label { background: var(--blue); color: #fff; }

.sb-section-label { font-size: 12px; font-weight: 600; color: var(--ink-2); margin: 14px 0 6px; }
.sb-section-label:first-child { margin-top: 2px; }

.range-wrap .irs-from, .range-wrap .irs-to, .range-wrap .irs-single { display: none !important; }
.range-inputs { display: flex; align-items: center; gap: 8px; margin-bottom: 2px; }
.range-inputs .form-group, .range-inputs .shiny-input-container {
  margin: 0 !important; flex: 1; width: auto !important;
}
.range-inputs input { text-align: center; font-weight: 600; color: var(--blue-2) !important; }
.range-dash { color: var(--ink-3); }

/* ---------- Data tables ---------- */
.dataTables_wrapper { background-color: var(--panel) !important; color: var(--ink) !important; }
table.dataTable, table.dataTable td, table.dataTable th {
  background-color: var(--panel) !important; color: var(--ink) !important;
  border-color: var(--line) !important;
}
table.dataTable thead th {
  color: var(--ink-2) !important; font-weight: 600; font-size: 12.5px;
  border-bottom: 1px solid var(--line-2) !important;
}
table.dataTable { width: 100% !important; }
.dataTables_wrapper { width: 100%; }
table.dataTable tbody td { font-size: 13px; vertical-align: middle; }
table.dataTable tbody tr:hover td { background-color: #17212F !important; }
.dataTables_wrapper .dataTables_length, .dataTables_wrapper .dataTables_filter,
.dataTables_wrapper .dataTables_info, .dataTables_wrapper .dataTables_paginate { color: var(--ink-2) !important; }
.dataTables_wrapper .form-control, .dataTables_wrapper select {
  background-color: #080C12 !important; color: var(--ink) !important; border-color: var(--line) !important;
}
.page-link { background: var(--panel) !important; color: var(--ink-2) !important; border-color: var(--line) !important; }
.page-item.active .page-link { background: var(--blue) !important; color: #fff !important; border-color: var(--blue) !important; }

/* ---------- Notes: table button ---------- */
.note-btn {
  width: 26px; height: 26px; padding: 0; border-radius: 50%;
  border: 1px solid #334155; background: #0B1220; color: #93C5FD;
  font: italic 700 13px/24px Georgia, serif; cursor: pointer;
  transition: background .15s ease, border-color .15s ease, box-shadow .15s ease;
}
.note-btn:hover, .note-btn:focus-visible {
  background: var(--blue); border-color: var(--blue); color: #fff;
  box-shadow: 0 0 0 .22rem rgba(59,130,246,.25); outline: none;
}
.note-none { color: #334155; }

/* ---------- Notes: modal (opened from the table) ---------- */
.modal-content {
  background: var(--panel) !important; color: var(--ink) !important;
  border: 1px solid var(--line-2) !important; border-radius: 16px !important;
  box-shadow: 0 24px 60px rgba(0,0,0,.65);
}
.modal-header, .modal-footer { border-color: var(--line) !important; }
.modal-header { background: linear-gradient(135deg, rgba(59,130,246,.18), rgba(59,130,246,0)); }
.note-modal-op { font-size: 17px; font-weight: 700; color: #F8FAFC; }
.note-modal-sub { font-size: 13px; color: var(--ink-2); margin-top: 2px; }
.note-modal-body { font-size: 14px; line-height: 1.65; color: #D5DEEA; white-space: pre-wrap; max-height: 55vh; overflow-y: auto; }
.modal-backdrop.show { opacity: .65; }

/* ---------- Notes: map popup (native <details>, closed by default) ---------- */
.map-note { margin-top: 8px; }
.map-note > summary {
  list-style: none; cursor: pointer;
  display: inline-flex; align-items: center; gap: 6px;
  padding: 3px 10px 3px 4px; border: 1px solid #BFDBFE; border-radius: 999px;
  background: #EFF6FF; color: #1D4ED8; font-size: 12px; font-weight: 600;
}
.map-note > summary::-webkit-details-marker { display: none; }
.map-note > summary::marker { content: ""; }
.map-note > summary:hover { background: #DBEAFE; }
.map-note-i {
  width: 18px; height: 18px; border-radius: 50%; background: #3B82F6; color: #fff;
  font: italic 700 11px/18px Georgia, serif; text-align: center;
}
.map-note-body {
  margin-top: 8px; padding: 8px 10px; background: #F8FAFC;
  border-left: 3px solid #3B82F6; border-radius: 6px;
  font-size: 12px; line-height: 1.5; color: #374151;
  max-height: 160px; overflow-y: auto; white-space: pre-wrap;
}

/* ---------- Map ---------- */
.leaflet-container { background-color: var(--bg) !important; border-radius: 0 0 14px 14px; }
.dc-legend {
  background: rgba(255,255,255,.95); color: #1F2937; padding: 8px 12px;
  border-radius: 8px; box-shadow: 0 1px 5px rgba(0,0,0,.35);
  font-size: 12px; line-height: 1.3; min-width: 150px;
}
.dc-legend-title { font-weight: 700; margin-bottom: 5px; }
.dc-legend-bar { height: 10px; border-radius: 5px; background: linear-gradient(to right, #DBEAFE, #60A5FA, #1D4ED8, #0A1A4A); }
.dc-legend-scale { display: flex; justify-content: space-between; font-size: 11px; color: #4B5563; margin-top: 2px; }
.dc-legend-row { display: flex; align-items: center; gap: 7px; margin-top: 6px; }
.dc-legend-dot { width: 11px; height: 11px; border-radius: 50%; display: inline-block; flex: none; }

/* ---------- Map / Satellite switch (Leaflet layers control) ----------
   Restyles Leaflet's built-in base-layer radio list as a frosted,
   pill-shaped segmented control that matches the app's dark theme. */
.leaflet-control-layers.leaflet-control {
  background: rgba(8,12,18,.82) !important;
  -webkit-backdrop-filter: blur(10px); backdrop-filter: blur(10px);
  border: 1px solid rgba(148,163,184,.28) !important;
  border-radius: 999px !important;
  box-shadow: 0 8px 22px rgba(0,0,0,.35), 0 1px 0 rgba(255,255,255,.06) inset !important;
  padding: 3px !important;
  color: var(--ink) !important;
  font-family: 'Inter', system-ui, sans-serif;
}
.leaflet-control-layers-expanded { padding: 3px !important; }
.leaflet-control-layers-list { margin: 0 !important; }
.leaflet-control-layers-base { display: flex; gap: 2px; }
.leaflet-control-layers-separator,
.leaflet-control-layers-overlays { display: none !important; }
.leaflet-control-layers-base label {
  position: relative; margin: 0 !important; cursor: pointer;
  border-radius: 999px; padding: 6px 14px;
  font-size: 12px; font-weight: 650; letter-spacing: .01em; line-height: 1.2;
  color: var(--ink-2);
  transition: background .18s ease, color .18s ease, box-shadow .18s ease;
}
.leaflet-control-layers-base label > span,
.leaflet-control-layers-base label > div { display: inline-flex; align-items: center; gap: 6px; white-space: nowrap; }
.leaflet-control-layers-base label:hover { color: #F8FAFC; background: rgba(148,163,184,.14); }
/* hide the native radio but keep it focusable for keyboard users */
.leaflet-control-layers-base input.leaflet-control-layers-selector {
  position: absolute; opacity: 0; width: 1px; height: 1px; margin: 0; pointer-events: none;
}
/* small icon dot before each option */
.leaflet-control-layers-base label > span::before,
.leaflet-control-layers-base label > div::before {
  content: ""; width: 8px; height: 8px; border-radius: 50%;
  background: currentColor; opacity: .55; flex: none;
}
/* selected option */
.leaflet-control-layers-base label:has(input:checked) {
  background: linear-gradient(135deg, #3B82F6, #2563EB);
  color: #fff;
  box-shadow: 0 2px 10px rgba(59,130,246,.45);
}
.leaflet-control-layers-base label:has(input:checked) > span::before,
.leaflet-control-layers-base label:has(input:checked) > div::before {
  opacity: 1; background: #fff; box-shadow: 0 0 0 3px rgba(255,255,255,.25);
}
/* fallback for browsers without :has() */
.leaflet-control-layers-base input:checked + span { color: #fff; font-weight: 750; }
.leaflet-control-layers-base label:has(input:focus-visible) {
  outline: 2px solid var(--blue-2); outline-offset: 1px;
}

/* ---------- Misc ---------- */
.btn-outline-primary { --bs-btn-color: #93C5FD; --bs-btn-border-color: #2B4A7A; --bs-btn-hover-bg: var(--blue); --bs-btn-hover-border-color: var(--blue); }
.version-note { color: var(--ink-2); font-size: 13.5px; max-width: 70ch; }
.dq-ok { color: var(--ink-2); }
.dq-ok svg, .dq-ok .fa { color: var(--green); margin-right: 6px; }
:focus-visible { outline: 2px solid var(--blue-2); outline-offset: 2px; }
@media (max-width: 768px) {
  .app-title-sub { display: none; }
  .kpi-value { font-size: 24px; }
  .leaflet-control-layers-base label { padding: 5px 11px; font-size: 11.5px; }
}
@media (prefers-reduced-motion: reduce) { * { transition: none !important; animation: none !important; } }

/* ---------- Fancy "Coming soon" toggle ---------- */
.btn.hl-btn {
  position: relative; overflow: hidden;
  display: flex; align-items: center; gap: 12px;
  padding: 11px 14px; text-align: left;
  border-radius: 14px; border: 1px solid #3A2F14;
  background: linear-gradient(135deg, #1A1508, #0F1620 70%);
  color: var(--ink);
  transition: transform .15s ease, box-shadow .25s ease, border-color .25s ease, background .25s ease;
}
.btn.hl-btn:hover {
  transform: translateY(-1px); border-color: var(--amber);
  box-shadow: 0 6px 18px rgba(245,158,11,.18);
}
.btn.hl-btn:active { transform: translateY(0) scale(.99); }

.hl-icon {
  flex: none; width: 36px; height: 36px; border-radius: 10px;
  display: inline-flex; align-items: center; justify-content: center;
  color: var(--amber); background: rgba(245,158,11,.14); font-size: 15px;
  transition: all .25s ease;
}
.hl-text { display: flex; flex-direction: column; line-height: 1.2; min-width: 0; }
.hl-title { font-weight: 700; font-size: 13.5px; color: #F8FAFC; }
.hl-sub   { font-size: 11.5px; color: var(--ink-3); transition: color .25s ease; }

.hl-count {
  margin-left: auto; min-width: 26px; padding: 2px 8px; text-align: center;
  border-radius: 999px; font-size: 12px; font-weight: 700;
  color: #FCD34D; background: rgba(245,158,11,.14);
  border: 1px solid rgba(245,158,11,.35); font-variant-numeric: tabular-nums;
}

/* ON state */
.btn.hl-btn.is-on {
  border-color: var(--amber);
  background: linear-gradient(135deg, #3A2606, #1F1608 70%);
  box-shadow: 0 0 0 1px rgba(245,158,11,.5), 0 0 22px rgba(245,158,11,.28);
  animation: hlGlow 2.4s ease-in-out infinite;
}
.btn.hl-btn.is-on::after {          /* light sweep */
  content: ""; position: absolute; top: 0; bottom: 0; left: -60%; width: 40%;
  background: linear-gradient(100deg, transparent, rgba(255,255,255,.14), transparent);
  transform: skewX(-20deg); animation: hlSweep 3s ease-in-out infinite;
  pointer-events: none;
}
.is-on .hl-icon { background: var(--amber); color: #1A1204; animation: hlPulse 1.6s ease-out infinite; }
.is-on .hl-sub  { color: #FCD34D; }

@keyframes hlPulse {
  0%   { box-shadow: 0 0 0 0 rgba(245,158,11,.55); }
  100% { box-shadow: 0 0 0 12px rgba(245,158,11,0); }
}
@keyframes hlGlow {
  0%,100% { box-shadow: 0 0 0 1px rgba(245,158,11,.5), 0 0 16px rgba(245,158,11,.22); }
  50%     { box-shadow: 0 0 0 1px rgba(245,158,11,.7), 0 0 28px rgba(245,158,11,.40); }
}
@keyframes hlSweep {
  0%   { left: -60%; }
  60%,100% { left: 130%; }
}
.hl-count::before { content: ""; }
.is-on .hl-count {
  background: var(--amber); color: #1A1204; border-color: var(--amber);
}
.is-on .hl-title::after {
  content: " \2713"; color: #FCD34D;
}

/* ---------- Donut toggle (Country / City) ---------- */
.seg-mini { margin-left: 12px; width: 150px; flex: none; }
.seg-mini .shiny-input-container, .seg-mini .form-group { margin: 0 !important; width: 100% !important; }
.seg-mini .form-check-label { padding: 4px 0; font-size: 12px; }
)---"

# ---------- Find Capacity tab ----------
FIND_CSS <- r"---(
.fc-grid { display:grid; grid-template-columns:repeat(auto-fit,minmax(260px,1fr)); gap:16px; margin-bottom:16px; }
.fc-card { background:var(--panel); border:1px solid var(--line); border-radius:14px; padding:16px 18px; position:relative; overflow:hidden; }
.fc-card.rank-1 { border-color:var(--blue); box-shadow:0 0 0 1px rgba(59,130,246,.4), 0 12px 28px rgba(0,0,0,.35); }
.fc-rank { font-size:11px; font-weight:700; letter-spacing:.08em; color:var(--blue-2); }
.fc-name { font-size:16px; font-weight:700; color:#F8FAFC; margin-top:2px; }
.fc-sub  { font-size:12.5px; color:var(--ink-3); }
.fc-score { display:flex; align-items:center; gap:10px; margin:12px 0 8px; }
.fc-bar { flex:1; height:8px; border-radius:99px; background:#1E293B; overflow:hidden; }
.fc-bar > span { display:block; height:100%; border-radius:99px; background:linear-gradient(90deg,#60A5FA,#3B82F6); }
.fc-pct { font-weight:750; font-size:20px; color:#F8FAFC; font-variant-numeric:tabular-nums; }
.fc-why { font-size:12.5px; color:var(--ink-2); line-height:1.5; }
.fc-gap { color:#FBBF24; }
.fc-tag { display:inline-block; font-size:11px; padding:1px 8px; border-radius:99px; border:1px solid var(--line-2); color:var(--ink-2); margin-right:6px; margin-bottom:4px; }
.fc-firm { border-color:rgba(34,197,94,.45); color:#86EFAC; }
.fc-summary { padding:14px 18px; border-radius:12px; background:var(--panel-2); border:1px solid var(--line); margin-bottom:16px; font-size:14px; }
.fc-summary b { color:var(--blue-2); }
)---"

# ---------- Highlight window timeline ----------
TIMELINE_CSS <- r"---(
.hl-tl {
  margin-top: 10px; padding: 12px 12px 10px; border-radius: 14px;
  border: 1px solid var(--line); background: var(--panel-2); opacity: .62;
  transition: opacity .25s ease, border-color .25s ease, box-shadow .25s ease;
}
.hl-tl.is-on {
  opacity: 1; border-color: rgba(245,158,11,.45);
  box-shadow: 0 0 0 1px rgba(245,158,11,.18), 0 8px 22px rgba(245,158,11,.10);
}
.tl-head { display: flex; align-items: center; justify-content: space-between; margin-bottom: 8px; }
.tl-title { font-size: 11px; font-weight: 700; letter-spacing: .08em; text-transform: uppercase; color: var(--ink-3); }
.tl-chips { display: flex; gap: 4px; }
.tl-chip {
  border: 1px solid var(--line-2); background: transparent; color: var(--ink-2);
  font-size: 11px; font-weight: 600; padding: 1px 8px; border-radius: 99px; cursor: pointer;
  transition: border-color .15s ease, color .15s ease;
}
.tl-chip:hover { border-color: var(--amber); color: #FCD34D; }
.tl-strip { display: flex; gap: 3px; align-items: stretch; height: 92px; user-select: none; -webkit-user-select: none; }
.tl-col {
  flex: 1 1 0; min-width: 0; padding: 0; border: 0; background: transparent;
  display: flex; flex-direction: column; align-items: stretch; cursor: pointer; color: var(--ink-3);
}
.tl-bar { flex: 1; display: flex; align-items: flex-end; border-radius: 5px; background: rgba(148,163,184,.07); overflow: hidden; }
.tl-fill { width: 100%; border-radius: 4px 4px 0 0; background: #243247; transition: background .2s ease, filter .2s ease; }
.tl-col.in .tl-bar { background: rgba(59,130,246,.10); }
.tl-col.in .tl-fill { background: linear-gradient(180deg, #93C5FD, #3B82F6); }
.hl-tl.is-on .tl-col.in .tl-bar { background: rgba(245,158,11,.12); }
.hl-tl.is-on .tl-col.in .tl-fill { background: linear-gradient(180deg, #FCD34D, #F59E0B); }
.tl-col:hover .tl-fill { filter: brightness(1.2); }
.tl-col.edge .tl-fill { filter: brightness(1.3); }
.tl-col.edge .tl-q { color: #F8FAFC; }
.tl-col:focus-visible { outline: 2px solid var(--blue-2); outline-offset: 1px; border-radius: 5px; }
.tl-q { font-size: 9.5px; font-weight: 700; margin-top: 4px; line-height: 1; text-align: center; }
.tl-y { font-size: 9px; line-height: 1.4; height: 13px; color: var(--ink-3); text-align: center; }
.tl-read { margin-top: 6px; font-size: 12px; color: var(--ink-2); text-align: center; }
.tl-read b { color: #F8FAFC; }
.hl-tl.is-on .tl-read b { color: #FCD34D; }
)---"

# ---------- Visual polish layer ----------
# Loaded last, so it refines the styles above without changing behaviour.
POLISH_CSS <- r"---(
/* ---------- Header ---------- */
.bslib-page-sidebar > header, .bslib-page-title {
  border-bottom: 1px solid var(--line) !important;
  background: linear-gradient(180deg, rgba(15,22,32,.92), rgba(8,12,18,.85)) !important;
  -webkit-backdrop-filter: blur(10px); backdrop-filter: blur(10px);
  padding-top: 10px !important; padding-bottom: 10px !important;
}
/* Wordmark sits straight on the header: no box or ring around it */
.app-title img.app-logo {
  height: 30px; width: auto; border-radius: 0; box-shadow: none;
  padding-right: 18px; margin-right: 2px; border-right: 1px solid var(--line-2);
}
.app-title-name { font-size: 19px; background: linear-gradient(90deg, #F8FAFC, #BFDBFE);
  -webkit-background-clip: text; background-clip: text; -webkit-text-fill-color: transparent; }

/* ---------- Tabs: segmented bar ---------- */
.nav-tabs {
  display: inline-flex !important; flex-wrap: wrap; gap: 4px !important; padding: 5px;
  border: 1px solid var(--line) !important; border-radius: 14px; background: rgba(15,22,32,.75);
  margin-bottom: 20px !important;
}
.nav-tabs .nav-link {
  display: inline-flex; align-items: center; gap: 8px; border-radius: 10px !important;
  border-bottom: 0 !important; padding: 8px 16px !important; font-size: 13.5px !important;
  transition: background .15s ease, color .15s ease, box-shadow .15s ease;
}
.nav-tabs .nav-link .fa, .nav-tabs .nav-link svg { font-size: 12.5px; opacity: .75; }
.nav-tabs .nav-link:hover { background: rgba(148,163,184,.08) !important; }
.nav-tabs .nav-link.active {
  background: linear-gradient(135deg, #3B82F6, #2563EB) !important;
  box-shadow: 0 6px 18px rgba(59,130,246,.35);
}
.nav-tabs .nav-link.active .fa, .nav-tabs .nav-link.active svg { opacity: 1; }

/* ---------- Cards ---------- */
.card { transition: border-color .2s ease, box-shadow .2s ease; }
.card:hover { border-color: var(--line-2) !important; }
.card-header.dc-card-head { border-bottom: 1px solid var(--line) !important;
  background: linear-gradient(180deg, rgba(59,130,246,.05), transparent) !important; }
.card-footer { display: flex; gap: 8px; flex-wrap: wrap; padding: 12px 18px !important; }
.dc-card-ic { box-shadow: inset 0 0 0 1px rgba(96,165,250,.22); }

/* ---------- KPI tiles ---------- */
.kpi {
  background:
    radial-gradient(260px 120px at 100% 0%, color-mix(in srgb, var(--accent, #3B82F6) 12%, transparent), transparent 70%),
    var(--panel);
  transition: transform .18s ease, border-color .18s ease, box-shadow .18s ease;
  margin-bottom: 16px;
}
.kpi:hover { transform: translateY(-2px); border-color: color-mix(in srgb, var(--accent, #3B82F6) 45%, var(--line));
  box-shadow: 0 14px 30px rgba(0,0,0,.35); }
.kpi-icon { box-shadow: inset 0 0 0 1px color-mix(in srgb, var(--accent, #3B82F6) 30%, transparent); }
.kpi-label { font-size: 11.5px; font-weight: 650; text-transform: uppercase; letter-spacing: .07em; color: var(--ink-3); }

/* ---------- Tables ---------- */
table.dataTable thead th {
  text-transform: uppercase; letter-spacing: .06em; font-size: 11px !important;
  background-color: var(--panel-2) !important; color: var(--ink-3) !important;
}
table.dataTable tbody tr:nth-child(even) td { background-color: #111A25 !important; }
table.dataTable tbody tr:hover td { background-color: #182434 !important; }
table.dataTable tbody td { padding-top: 9px !important; padding-bottom: 9px !important; }
table.dataTable td.dt-right, table.dataTable th.dt-right { text-align: right; font-variant-numeric: tabular-nums; }
.dataTables_wrapper .dataTables_filter input { border-radius: 999px !important; padding: 4px 12px; }
.dataTables_wrapper .dataTables_paginate .page-link { border-radius: 8px !important; margin: 0 2px; }

/* ---------- Draft email buttons ---------- */
.row-draft-btn {
  display: inline-flex; align-items: center; gap: 6px; white-space: nowrap;
  padding: 4px 11px; border-radius: 8px; font-size: 12px; font-weight: 650;
  border: 1px solid rgba(59,130,246,.45); background: rgba(59,130,246,.10); color: #BFDBFE;
  cursor: pointer; transition: all .15s ease;
}
.row-draft-btn:hover, .row-draft-btn:focus-visible {
  background: var(--blue); border-color: var(--blue); color: #fff;
  box-shadow: 0 6px 16px rgba(59,130,246,.35); outline: none;
}
.row-draft-btn i { font-size: 11px; }
.map-draft-wrap { margin-top: 10px; padding-top: 10px; border-top: 1px solid #E5E7EB; }
.map-draft-btn {
  display: inline-flex; align-items: center; gap: 6px; width: 100%; justify-content: center;
  padding: 6px 12px; border-radius: 8px; border: 0; cursor: pointer;
  background: linear-gradient(135deg, #3B82F6, #2563EB); color: #fff;
  font: 650 12px/1.2 Inter, system-ui, sans-serif; box-shadow: 0 4px 12px rgba(37,99,235,.3);
}
.map-draft-btn:hover { filter: brightness(1.08); }
.fc-actions { margin-top: 12px; padding-top: 12px; border-top: 1px dashed var(--line-2); }

/* ---------- Map popups & tooltips ---------- */
.leaflet-popup-content-wrapper { border-radius: 12px !important; box-shadow: 0 14px 34px rgba(0,0,0,.35) !important; }
.leaflet-popup-content { margin: 14px 16px !important; font-family: Inter, system-ui, sans-serif; font-size: 12.5px; line-height: 1.5; }
.leaflet-tooltip { border-radius: 8px !important; border: 0 !important; padding: 6px 10px !important;
  font-family: Inter, system-ui, sans-serif; font-size: 12px; box-shadow: 0 6px 18px rgba(0,0,0,.25) !important; }
.leaflet-bar a { background: rgba(15,22,32,.88) !important; color: var(--ink) !important; border-color: var(--line) !important; }
.leaflet-bar a:hover { background: var(--blue) !important; color: #fff !important; }
.leaflet-bar { border: 1px solid var(--line-2) !important; border-radius: 10px !important; overflow: hidden; }

/* ---------- Sidebar ---------- */
.sb-summary { background: linear-gradient(135deg, rgba(59,130,246,.12), var(--panel-2)) !important; }
.accordion-item { border-radius: 10px !important; overflow: hidden; margin-bottom: 6px; border: 1px solid var(--line) !important; }
#reset_filters { border-radius: 10px; border: 1px solid var(--line-2); background: transparent; color: var(--ink-2); }
#reset_filters:hover { border-color: var(--blue); color: #fff; }

/* ---------- Buttons ---------- */
.btn-outline-primary { border-radius: 9px !important; font-weight: 600; }
.btn-primary { border-radius: 10px; font-weight: 650; }

/* ---------- Plotly hover ---------- */
.js-plotly-plot .plotly .hoverlayer .hovertext path { stroke-width: 1px; }

/* ---------- Scrollbars & selection ---------- */
* { scrollbar-width: thin; scrollbar-color: #2A3A50 transparent; }
::-webkit-scrollbar { width: 10px; height: 10px; }
::-webkit-scrollbar-thumb { background: #2A3A50; border-radius: 999px; border: 2px solid var(--bg); }
::-webkit-scrollbar-thumb:hover { background: #3A4D68; }
::selection { background: rgba(59,130,246,.35); color: #fff; }

/* ---------- Gentle entrance for each tab ---------- */
.tab-pane.active { animation: dcFade .28s ease-out; }
@keyframes dcFade { from { opacity: 0; transform: translateY(4px); } to { opacity: 1; transform: none; } }

@media (max-width: 768px) {
  .nav-tabs { display: flex !important; }
  .nav-tabs .nav-link { padding: 7px 11px !important; font-size: 12.5px !important; }
}
)---"

# ---------- UX layer: states, feedback, narrow screens, accessibility ----------
# Loaded after everything else. It only adds to the look above:
# pop-up messages, error and empty states, the "disconnected" screen,
# tables on small screens, and keyboard / screen-reader support.
UX_CSS <- r"---(
/* ---------- Pop-up messages (bottom right) ---------- */
#shiny-notification-panel { width: min(400px, calc(100vw - 24px)); }
.shiny-notification {
  background: var(--panel-2) !important; color: var(--ink) !important;
  border: 1px solid var(--line-2) !important; border-left: 4px solid var(--blue) !important;
  border-radius: 12px !important; box-shadow: 0 14px 34px rgba(0,0,0,.45) !important;
  opacity: 1 !important; font-size: 13.5px; line-height: 1.45; padding: 12px 34px 12px 14px !important;
}
.shiny-notification-message { border-left-color: var(--green) !important; }
.shiny-notification-warning { border-left-color: var(--amber) !important; }
.shiny-notification-error   { border-left-color: #EF4444 !important; }
.shiny-notification-close { color: var(--ink-2) !important; opacity: .9; }
.shiny-notification-close:hover { color: #fff !important; }
.shiny-notification .progress { background: var(--line); height: 6px; border-radius: 999px; }
.shiny-notification .progress-bar { background: var(--blue); }

/* ---------- Error inside a chart, table or panel ---------- */
/* (:not(:empty) leaves outputs that are simply waiting for a choice untouched) */
.shiny-output-error:not(:empty):not(.shiny-output-error-validation) {
  color: #FCA5A5 !important; background: rgba(239,68,68,.08);
  border: 1px solid rgba(239,68,68,.35); border-radius: 10px;
  padding: 10px 14px; font-size: 13px; line-height: 1.45;
}
.shiny-output-error-validation { color: var(--ink-2) !important; font-size: 13px; }

/* ---------- "No results" note on a map ---------- */
.dc-map-empty {
  background: rgba(15,22,32,.94); color: #E6EDF6; border: 1px solid #2A3A50;
  border-radius: 10px; padding: 9px 13px; max-width: 270px;
  font: 600 12.5px/1.45 Inter, system-ui, sans-serif; box-shadow: 0 8px 22px rgba(0,0,0,.35);
}

/* ---------- Inline notices (Version History) ---------- */
.dc-inline-warn {
  display: flex; gap: 10px; align-items: flex-start; max-width: 70ch;
  margin: 0 0 12px; padding: 10px 14px; border-radius: 10px;
  border: 1px solid rgba(245,158,11,.4); background: rgba(245,158,11,.08);
  color: #FCD34D; font-size: 13px; line-height: 1.45;
}
.dc-inline-warn .fa, .dc-inline-warn svg { margin-top: 3px; }
.pw-hint { color: var(--ink-3); font-size: 12.5px; margin: 6px 0 0; }

/* ---------- Data Centers > Location ---------- */
/* The scope switch used to sit flush against the first field label. */
.loc-scope { margin-bottom: 16px; }
.loc-fields .shiny-input-container { margin-bottom: 14px; }
.loc-fields > .shiny-input-container:last-child { margin-bottom: 2px; }
/* Field labels are quieter than the section title above them (they were
   larger than it), matching the labels on the Upcoming Capacity tab. */
.loc-fields .control-label {
  margin: 0 2px 6px; font-size: 11.5px; font-weight: 600; color: var(--ink-3);
}

/* ---------- Tooltips (KPI tiles, PDF buttons) ---------- */
.tooltip {
  --bs-tooltip-bg: #0B1220; --bs-tooltip-color: #E6EDF6; --bs-tooltip-opacity: 1;
  --bs-tooltip-max-width: 300px; --bs-tooltip-padding-x: 12px; --bs-tooltip-padding-y: 9px;
  --bs-tooltip-font-size: 12.5px; --bs-tooltip-border-radius: 10px;
}
.tooltip .tooltip-inner {
  border: 1px solid var(--line-2); box-shadow: 0 12px 28px rgba(0,0,0,.45);
  text-align: left; line-height: 1.45; font-weight: 500;
}

/* ---------- Disconnected (the site goes to sleep when idle) ---------- */
#shiny-disconnected-overlay { background: #080C12 !important; opacity: .8 !important; }
#ss-connect-dialog {
  background: var(--panel-2) !important; color: var(--ink) !important;
  border: 1px solid var(--line-2) !important; border-radius: 12px !important;
  box-shadow: 0 14px 34px rgba(0,0,0,.5) !important; padding: 14px 18px !important;
  font-family: Inter, system-ui, sans-serif !important;
}
#ss-connect-dialog a { color: var(--blue-2) !important; font-weight: 650; }

/* ---------- Tables ---------- */
/* Wide tables scroll sideways inside their card instead of stretching the page */
.dataTables_wrapper { overflow-x: auto; -webkit-overflow-scrolling: touch; }
table.dataTable tbody td { font-variant-numeric: tabular-nums; }
.dataTables_wrapper .dataTables_info { font-size: 12.5px; }
.dataTables_wrapper .dataTables_empty { color: var(--ink-2) !important; padding: 22px 12px !important; }

/* ---------- Narrow screens ---------- */
@media (max-width: 576px) {
  .dataTables_wrapper .dataTables_length, .dataTables_wrapper .dataTables_filter {
    float: none !important; text-align: left !important; margin-bottom: 8px;
  }
  .dataTables_wrapper .dataTables_filter label { display: block; }
  .dataTables_wrapper .dataTables_filter input { width: 100%; margin-left: 0 !important; margin-top: 4px; }
  .dataTables_wrapper .dataTables_paginate { float: none !important; text-align: left !important; margin-top: 8px; }
  .card-footer .btn { flex: 1 1 100%; margin-left: 0 !important; }
  .dc-card-hint { flex-basis: 100%; margin-left: 0 !important; }
  .modal-dialog { margin: 12px; }
}
)---"

# ---------- Elevation layer: depth, glass, glow, hero KPIs (loaded last) ----------
ELEVATE_CSS <- r"---(
/* =====================================================================
   ELEVATION LAYER  (dark, loaded last)
   Same dark identity, with depth: an aurora backdrop, glass panels with
   gradient edges, hero KPIs with count-up numbers, glowing data marks,
   a dark basemap, and a restrained one-time entrance.
   ===================================================================== */
:root {
  --bg: #060A10;
  --panel: #0E151F;
  --panel-2: #121B27;
  --line: rgba(148,163,184,.14);
  --line-2: rgba(148,163,184,.26);
  --cyan: #22D3EE;
  --glow-blue: rgba(59,130,246,.45);
  --glow-cyan: rgba(34,211,238,.40);
  --font-num: 'Sora', 'Inter', system-ui, sans-serif;
  --ease: cubic-bezier(.2,.75,.2,1);
}

/* ---------- Backdrop: aurora + fine dot grid ---------- */
html, body { background-color: var(--bg) !important; }
body {
  background-image:
    radial-gradient(900px 520px at 12% -8%, rgba(34,211,238,.10), transparent 62%),
    radial-gradient(1000px 560px at 92% -12%, rgba(99,102,241,.16), transparent 60%),
    radial-gradient(900px 500px at 50% 118%, rgba(59,130,246,.10), transparent 60%) !important;
  background-attachment: fixed !important;
}
body::before {
  content: ""; position: fixed; inset: 0; z-index: 0; pointer-events: none;
  background-image: radial-gradient(rgba(148,163,184,.16) 1px, transparent 1.2px);
  background-size: 26px 26px;
  -webkit-mask-image: radial-gradient(ellipse 80% 60% at 50% 0%, #000 0%, transparent 78%);
          mask-image: radial-gradient(ellipse 80% 60% at 50% 0%, #000 0%, transparent 78%);
  opacity: .55;
}
.bslib-page-sidebar, .bslib-sidebar-layout { position: relative; z-index: 1; }
.bslib-sidebar-layout > .main { padding: 22px 28px 44px !important; }

/* ---------- Header ---------- */
.bslib-page-sidebar > header, .bslib-page-title {
  background:
    linear-gradient(180deg, rgba(18,27,39,.92), rgba(9,14,21,.88)) !important;
  -webkit-backdrop-filter: blur(16px) saturate(1.3); backdrop-filter: blur(16px) saturate(1.3);
  border-bottom: 0 !important;
  box-shadow: 0 1px 0 rgba(96,165,250,.22), 0 18px 44px -18px rgba(0,0,0,.8);
  position: relative; z-index: 5;
}
.bslib-page-sidebar > header::after, .bslib-page-title::after {
  content: ""; position: absolute; left: 0; right: 0; bottom: -1px; height: 1px; pointer-events: none;
  background: linear-gradient(90deg, transparent, rgba(34,211,238,.9) 18%, rgba(99,102,241,.9) 62%, transparent);
  opacity: .55;
}
.app-title-name {
  font-family: var(--font-num); font-size: 21px !important; font-weight: 600; letter-spacing: -.02em;
  background-image: linear-gradient(90deg, #FFFFFF 10%, #A5D8FF 90%) !important;
  -webkit-background-clip: text !important; background-clip: text !important;
  -webkit-text-fill-color: transparent !important;
}
.app-title-sub { color: #8FA3BB !important; }
.app-title img.app-logo { filter: drop-shadow(0 0 14px rgba(96,165,250,.35)); }
.pill {
  background: rgba(148,163,184,.08) !important; border-color: rgba(148,163,184,.28) !important;
  -webkit-backdrop-filter: blur(6px); backdrop-filter: blur(6px); transition: border-color .2s var(--ease), background .2s var(--ease);
}
a.pill:hover { background: rgba(59,130,246,.18) !important; }
.pill .live-dot { animation: livePulse 2.6s ease-out infinite; }
@keyframes livePulse {
  0% { box-shadow: 0 0 0 0 rgba(34,197,94,.55); }
  70%, 100% { box-shadow: 0 0 0 8px rgba(34,197,94,0); }
}

/* ---------- Tabs ---------- */
.nav-tabs {
  background: linear-gradient(180deg, rgba(20,30,43,.8), rgba(12,19,28,.8)) !important;
  border: 1px solid var(--line-2) !important; border-radius: 14px !important;
  -webkit-backdrop-filter: blur(10px); backdrop-filter: blur(10px);
  box-shadow: inset 0 1px 0 rgba(255,255,255,.05), 0 10px 30px -14px rgba(0,0,0,.7);
}
.nav-tabs .nav-link { position: relative; transition: color .2s var(--ease), background .2s var(--ease), box-shadow .3s var(--ease) !important; }
.nav-tabs .nav-link.active {
  background: linear-gradient(135deg, #3B82F6 0%, #4F6BF0 55%, #6366F1 100%) !important;
  box-shadow: inset 0 1px 0 rgba(255,255,255,.28), 0 8px 24px -4px rgba(79,107,240,.65) !important;
  color: #fff !important;
}

/* ---------- Glass cards with gradient edge ---------- */
.card {
  position: relative; border: 1px solid transparent !important; border-radius: 16px !important;
  background:
    linear-gradient(180deg, rgba(20,30,43,.96), rgba(11,17,26,.96)) padding-box,
    linear-gradient(160deg, rgba(148,163,184,.34), rgba(148,163,184,.08) 38%, rgba(59,130,246,.22)) border-box !important;
  box-shadow: 0 24px 56px -28px rgba(0,0,0,.85), 0 2px 0 rgba(255,255,255,.02) inset !important;
  transition: transform .35s var(--ease), box-shadow .35s var(--ease) !important;
}
.card::before {
  content: ""; position: absolute; left: 14%; right: 14%; top: 0; height: 1px; pointer-events: none; z-index: 2;
  background: linear-gradient(90deg, transparent, rgba(147,197,253,.75), transparent); opacity: .7;
}
.card:hover { box-shadow: 0 28px 60px -26px rgba(0,0,0,.9), 0 0 0 1px rgba(96,165,250,.18), 0 0 40px -14px var(--glow-blue) !important; }
.card-header, .card-header.dc-card-head {
  background: linear-gradient(180deg, rgba(59,130,246,.07), transparent) !important;
  border-bottom: 1px solid var(--line) !important; border-radius: 16px 16px 0 0 !important;
}
.dc-card-ic {
  width: 30px !important; height: 30px !important; border-radius: 9px !important;
  background: linear-gradient(145deg, rgba(59,130,246,.28), rgba(34,211,238,.12)) !important;
  box-shadow: inset 0 0 0 1px rgba(96,165,250,.32), 0 0 18px -4px var(--glow-blue) !important;
  color: #BFE3FF !important;
}
.dc-card-title { font-family: var(--font-num); font-size: 15px !important; letter-spacing: -.01em; }
.card-footer { background: rgba(8,12,18,.35) !important; border-top: 1px solid var(--line) !important; border-radius: 0 0 16px 16px !important; }

/* ---------- Hero KPIs ---------- */
.kpi {
  --accent2: color-mix(in srgb, var(--accent, #3B82F6) 70%, #22D3EE);
  position: relative; padding: 22px 24px !important; border-radius: 18px !important; gap: 18px !important;
  border: 1px solid transparent !important;
  background:
    radial-gradient(320px 160px at 100% 0%, color-mix(in srgb, var(--accent, #3B82F6) 26%, transparent), transparent 70%),
    linear-gradient(180deg, rgba(21,31,45,.97), rgba(10,16,25,.97)) padding-box,
    linear-gradient(150deg, color-mix(in srgb, var(--accent, #3B82F6) 70%, transparent), rgba(148,163,184,.10) 45%, rgba(148,163,184,.06)) border-box !important;
  box-shadow: 0 26px 50px -30px rgba(0,0,0,.9), 0 0 60px -34px var(--accent, #3B82F6) !important;
  animation: kpiRise .8s var(--ease) backwards;
}
.kpi::before { display: none !important; }
.kpi::after {                                     /* quiet baseline that says "live" */
  content: ""; position: absolute; left: 24px; right: 24px; bottom: 0; height: 2px; border-radius: 2px;
  background: linear-gradient(90deg, var(--accent, #3B82F6), transparent 70%); opacity: .8;
}
.col-sm-4:nth-child(2) .kpi, .bslib-grid > *:nth-child(2) .kpi { animation-delay: .08s; }
.bslib-grid > *:nth-child(3) .kpi { animation-delay: .16s; }
@keyframes kpiRise { from { opacity: 0; transform: translateY(14px) scale(.985); } to { opacity: 1; transform: none; } }
.kpi:hover { transform: translateY(-3px) !important; }
.kpi-icon {
  width: 56px !important; height: 56px !important; border-radius: 16px !important; font-size: 21px !important;
  background: linear-gradient(145deg, color-mix(in srgb, var(--accent, #3B82F6) 34%, transparent), color-mix(in srgb, var(--accent, #3B82F6) 8%, transparent)) !important;
  box-shadow: inset 0 0 0 1px color-mix(in srgb, var(--accent, #3B82F6) 50%, transparent), 0 0 28px -6px var(--accent, #3B82F6) !important;
}
.kpi-label { text-transform: none !important; letter-spacing: 0 !important; font-size: 13px !important; font-weight: 550 !important; color: #A9B8CB !important; }
.kpi-value {
  font-family: var(--font-num); font-size: 44px !important; font-weight: 600 !important; line-height: 1.05 !important; letter-spacing: -.035em !important;
  background: linear-gradient(180deg, #FFFFFF 30%, color-mix(in srgb, var(--accent, #3B82F6) 55%, #fff) 130%);
  -webkit-background-clip: text; background-clip: text; -webkit-text-fill-color: transparent;
  font-variant-numeric: tabular-nums;
}
.kpi-yellow { --accent: #FBBF24; }
.kpi-blue   { --accent: #3B82F6; }
.kpi-teal   { --accent: #22D3EE; }
.kpi-violet { --accent: #A78BFA; }

/* ---------- Sidebar ---------- */
.bslib-sidebar-layout > .sidebar {
  background:
    radial-gradient(420px 260px at 0% 0%, rgba(59,130,246,.10), transparent 70%),
    linear-gradient(180deg, #0B121B, #080D14) !important;
  border-right: 1px solid var(--line) !important;
}
.sb-summary {
  border: 1px solid rgba(96,165,250,.28) !important; border-radius: 14px !important;
  background: linear-gradient(145deg, rgba(59,130,246,.18), rgba(18,27,39,.9) 60%) !important;
  box-shadow: 0 0 38px -16px var(--glow-blue), inset 0 1px 0 rgba(255,255,255,.06);
}
.sb-summary-main b { font-family: var(--font-num); font-weight: 600; letter-spacing: -.03em; }
.sb-summary-bar, .rg-bar, .fc-bar { background: rgba(148,163,184,.14) !important; }
.sb-summary-bar span, .rg-bar span, .fc-bar > span {
  background-image: linear-gradient(90deg, rgba(255,255,255,.0), rgba(255,255,255,.28)) !important;
  box-shadow: 0 0 12px -1px currentColor;
}
.fc-bar > span { background-color: #22D3EE !important; color: #22D3EE; background-image: linear-gradient(90deg, #3B82F6, #22D3EE) !important; }
.pf-card, .accordion-item { background: rgba(18,27,39,.7) !important; border-color: var(--line) !important; border-radius: 12px !important; }
.pf-card:focus-within { border-color: rgba(96,165,250,.45) !important; box-shadow: 0 0 0 3px rgba(59,130,246,.12); }
.form-control, .selectize-input {
  background-color: rgba(6,10,16,.85) !important; border: 1px solid var(--line-2) !important; border-radius: 10px !important;
  transition: border-color .2s var(--ease), box-shadow .2s var(--ease);
}
.form-control:focus, .selectize-input.focus { box-shadow: 0 0 0 3px rgba(59,130,246,.28), 0 0 24px -8px var(--glow-blue) !important; }
.selectize-dropdown { border-radius: 12px !important; background: rgba(14,21,31,.98) !important; border: 1px solid var(--line-2) !important; }
.sb-search input#global_search { background-color: rgba(6,10,16,.9) !important; }
.seg-toggle .shiny-options-group { background: rgba(6,10,16,.85) !important; border-radius: 10px !important; }
.seg-toggle .form-check-input:checked + .form-check-label, .seg-toggle input:checked + span {
  background: linear-gradient(135deg, #3B82F6, #5A67F2) !important; box-shadow: 0 6px 16px -4px rgba(79,107,240,.7) !important;
}

/* ---------- Capacity marks glow ---------- */
.tl-fill { box-shadow: 0 0 10px -2px rgba(59,130,246,.0); }
.tl-col.in .tl-fill { background: linear-gradient(180deg, #FDE68A, #F59E0B) !important; box-shadow: 0 0 14px -2px rgba(245,158,11,.7); }
.tl-col:hover .tl-fill { filter: brightness(1.25); }
.hl-btn.is-on { box-shadow: 0 0 0 1px rgba(245,158,11,.55), 0 0 34px -6px rgba(245,158,11,.5) !important; }
.fc-card {
  border-radius: 16px !important; border: 1px solid transparent !important;
  background: linear-gradient(180deg, rgba(20,30,43,.96), rgba(11,17,26,.96)) padding-box,
              linear-gradient(160deg, rgba(148,163,184,.3), rgba(148,163,184,.06)) border-box !important;
  transition: transform .3s var(--ease), box-shadow .3s var(--ease);
}
.fc-card:hover { transform: translateY(-3px); box-shadow: 0 22px 40px -22px rgba(0,0,0,.9), 0 0 40px -16px var(--glow-blue); }
.fc-card.rank-1 {
  background: linear-gradient(180deg, rgba(23,36,58,.97), rgba(11,17,26,.97)) padding-box,
              linear-gradient(150deg, #22D3EE, #3B82F6 45%, #6366F1) border-box !important;
  box-shadow: 0 0 56px -18px var(--glow-cyan), 0 24px 50px -28px rgba(0,0,0,.9) !important;
}
.fc-pct { font-family: var(--font-num); font-weight: 600 !important; letter-spacing: -.03em; }

/* ---------- Tables ---------- */
table.dataTable thead th {
  background: linear-gradient(180deg, rgba(59,130,246,.10), rgba(18,27,39,1)) !important;
  border-bottom: 1px solid rgba(96,165,250,.35) !important;
}
table.dataTable tbody td { border-bottom: 1px solid rgba(148,163,184,.08) !important; transition: background-color .15s var(--ease); }
table.dataTable tbody tr:hover td { background-color: rgba(59,130,246,.10) !important; }
table.dataTable tbody tr:hover td:first-child { box-shadow: inset 3px 0 0 #3B82F6; }
table.dataTable td.dt-right { font-family: var(--font-num); font-weight: 500; letter-spacing: -.01em; }
.row-draft-btn { border-radius: 9px !important; }
.row-draft-btn:hover { box-shadow: 0 8px 20px -6px rgba(59,130,246,.7) !important; }
.note-btn:hover { box-shadow: 0 0 0 4px rgba(59,130,246,.25), 0 0 18px rgba(59,130,246,.5) !important; }

/* ---------- Buttons ---------- */
.btn { transition: transform .15s var(--ease), box-shadow .25s var(--ease), background .2s var(--ease), border-color .2s var(--ease); }
.btn:active { transform: translateY(1px) scale(.985); }
.btn-primary { background: linear-gradient(135deg, #3B82F6, #5A67F2) !important; border: 0 !important; box-shadow: 0 10px 24px -8px rgba(79,107,240,.8); }
.btn-outline-primary:hover { box-shadow: 0 10px 24px -8px rgba(59,130,246,.7); }

/* ---------- Map: dark basemap, glowing marks, glass controls ---------- */
.leaflet-container {
  background: #0A0F16 !important; border-radius: 0 0 16px 16px !important;
  box-shadow: inset 0 0 90px rgba(0,0,0,.55);
}
.leaflet-overlay-pane path.leaflet-interactive {
  filter: drop-shadow(0 0 6px rgba(34,211,238,.55));
  transition: filter .2s var(--ease), stroke-width .2s var(--ease);
}
.leaflet-overlay-pane path.leaflet-interactive:hover { filter: drop-shadow(0 0 12px rgba(255,255,255,.85)); stroke-width: 3px; }
.leaflet-popup-content-wrapper {
  background: rgba(14,21,31,.96) !important; color: #E6EDF6 !important; border: 1px solid var(--line-2);
  border-radius: 14px !important; box-shadow: 0 24px 50px -10px rgba(0,0,0,.8), 0 0 40px -14px var(--glow-blue) !important;
  -webkit-backdrop-filter: blur(10px); backdrop-filter: blur(10px);
}
.leaflet-popup-tip { background: rgba(14,21,31,.96) !important; border: 1px solid var(--line-2); }
.leaflet-popup-content b { color: #fff; }
.leaflet-popup-content a { color: #7DD3FC; }
.leaflet-popup-close-button { color: #8394AB !important; }
.leaflet-popup-content span[style*="B45309"] { color: #FBBF24 !important; }
.map-note > summary { background: rgba(59,130,246,.16) !important; border-color: rgba(96,165,250,.4) !important; color: #BFDBFE !important; }
.map-note-body { background: rgba(255,255,255,.04) !important; color: #CBD5E1 !important; border-left-color: #3B82F6 !important; }
.map-draft-wrap { border-top-color: var(--line-2) !important; }
.leaflet-tooltip {
  background: rgba(10,15,22,.94) !important; color: #E6EDF6 !important; border: 1px solid var(--line-2) !important;
  border-radius: 10px !important; box-shadow: 0 12px 28px rgba(0,0,0,.6) !important;
}
.leaflet-tooltip-top:before { border-top-color: rgba(10,15,22,.94) !important; }
.leaflet-tooltip-bottom:before { border-bottom-color: rgba(10,15,22,.94) !important; }
.leaflet-tooltip-left:before { border-left-color: rgba(10,15,22,.94) !important; }
.leaflet-tooltip-right:before { border-right-color: rgba(10,15,22,.94) !important; }
.dc-legend, .info.legend {
  background: rgba(10,15,22,.86) !important; color: #CBD5E1 !important; border: 1px solid var(--line-2);
  border-radius: 12px !important; box-shadow: 0 14px 34px rgba(0,0,0,.55) !important;
  -webkit-backdrop-filter: blur(10px); backdrop-filter: blur(10px);
}
.dc-legend-title { color: #F1F5F9; }
.dc-legend-bar { background: linear-gradient(to right, #1E3A8A, #3B82F6, #22D3EE, #E0F2FE) !important; box-shadow: 0 0 14px -2px rgba(34,211,238,.5); }
.dc-legend-scale { color: #8FA3BB !important; }
.leaflet-control-attribution { background: rgba(6,10,16,.7) !important; color: #6B7C92 !important; }
.leaflet-control-attribution a { color: #8FA3BB !important; }
.leaflet-bar a { transition: background .2s var(--ease); }
.marker-cluster div, .leaflet-marker-icon div { transition: transform .2s var(--ease); }

/* ---------- Modals, toasts ---------- */
.modal-content {
  background: linear-gradient(180deg, rgba(20,30,43,.98), rgba(11,17,26,.98)) !important;
  -webkit-backdrop-filter: blur(14px); backdrop-filter: blur(14px);
  box-shadow: 0 40px 90px -20px rgba(0,0,0,.9), 0 0 60px -24px var(--glow-blue) !important;
}
.modal.fade .modal-dialog { transition: transform .35s var(--ease), opacity .25s ease; transform: translateY(14px) scale(.98); }
.modal.show .modal-dialog { transform: none; }
.shiny-notification { border-radius: 14px !important; background: rgba(18,27,39,.97) !important; -webkit-backdrop-filter: blur(10px); backdrop-filter: blur(10px); }

/* ---------- Details ---------- */
::selection { background: rgba(34,211,238,.32); color: #fff; }
:focus-visible { outline: 2px solid var(--cyan) !important; outline-offset: 2px; }
.tab-pane.active { animation: dcFade .4s var(--ease); }
@media (prefers-reduced-motion: reduce) {
  .kpi, .tab-pane.active, .pill .live-dot { animation: none !important; }
}

/* ---------- Animated + 3D ---------- */
/* "Arriving soon" markers send out a ring (matched by their amber fill) */
.leaflet-overlay-pane path.leaflet-interactive[fill="#F59E0B"] {
  stroke: #F59E0B; animation: soonRing 2.2s cubic-bezier(.2,.6,.3,1) infinite;
  filter: drop-shadow(0 0 8px rgba(245,158,11,.8));
}
@keyframes soonRing {
  0%   { stroke-width: 1.5px; stroke-opacity: .95; }
  100% { stroke-width: 22px;  stroke-opacity: 0; }
}

/* Globe card */
.globe-card .card-body { padding: 0 !important; position: relative; overflow: hidden;
  background: radial-gradient(circle at 50% 52%, rgba(34,211,238,.10), rgba(59,130,246,.05) 38%, transparent 62%) !important; }
.globe-card .card-body::before {                 /* star field */
  content: ""; position: absolute; inset: 0; pointer-events: none; opacity: .55;
  background-image:
    radial-gradient(1px 1px at 12% 18%, #fff, transparent), radial-gradient(1px 1px at 78% 12%, #cfe8ff, transparent),
    radial-gradient(1.2px 1.2px at 30% 82%, #fff, transparent), radial-gradient(1px 1px at 88% 70%, #cfe8ff, transparent),
    radial-gradient(1px 1px at 55% 8%, #fff, transparent), radial-gradient(1px 1px at 6% 60%, #cfe8ff, transparent),
    radial-gradient(1.2px 1.2px at 66% 90%, #fff, transparent), radial-gradient(1px 1px at 93% 38%, #fff, transparent);
  animation: twinkle 5s ease-in-out infinite alternate;
}
@keyframes twinkle { from { opacity: .25; } to { opacity: .7; } }
.globe-card .plotly { cursor: grab; position: relative; z-index: 1; }
.globe-card .plotly:active { cursor: grabbing; }
.globe-card .geo .bg { fill: transparent !important; }
.globe-card .main-svg { overflow: visible !important; }
.globe-card .globe-hint {
  position: absolute; left: 16px; bottom: 12px; z-index: 2; pointer-events: none;
  font-size: 12px; color: #8FA3BB; display: flex; align-items: center; gap: 8px;
}
.globe-card .globe-hint i { width: 8px; height: 8px; border-radius: 50%; background: #22D3EE; box-shadow: 0 0 10px #22D3EE; animation: livePulse 2.6s ease-out infinite; }

/* 3D tilt + glare on hero KPIs and match cards (driven by the script below) */
.kpi, .fc-card { transform-style: preserve-3d; will-change: transform; transition: transform .18s ease-out, box-shadow .35s var(--ease) !important; }
.kpi::before {
  display: block !important; content: ""; position: absolute; inset: 0; width: auto !important; border-radius: inherit; pointer-events: none;
  background: radial-gradient(260px 200px at var(--gx, 50%) var(--gy, 0%), rgba(255,255,255,.13), transparent 62%);
  opacity: 0; transition: opacity .25s ease;
}
.kpi:hover::before { opacity: 1; }
.kpi .kpi-icon { transform: translateZ(40px); }
.kpi .kpi-value { transform: translateZ(26px); }
.kpi .kpi-label { transform: translateZ(12px); }
@media (prefers-reduced-motion: reduce) {
  .leaflet-overlay-pane path.leaflet-interactive[fill="#F59E0B"], .globe-card .card-body::before { animation: none !important; }
}
@media (max-width: 768px) {
  .kpi-value { font-size: 32px !important; }
  .kpi-icon { width: 46px !important; height: 46px !important; }
  .bslib-sidebar-layout > .main { padding: 14px 12px 30px !important; }
}
)---"

ELEVATE_JS <- r"---(
// KPI numbers count up (or down) to each new value instead of snapping.
// Only touches text that is a plain number; anything else is left as is.
$(function() {
  var reduce = window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  function parse(t) {
    var m = /^\s*(-?[\d,]*\.?\d+)\s*$/.exec(t || '');
    return m ? parseFloat(m[1].replace(/,/g, '')) : null;
  }
  function decimals(t) { var m = /\.(\d+)\s*$/.exec(t); return m ? m[1].length : 0; }
  function ease(x) { return 1 - Math.pow(1 - x, 3); }

  function watch(el) {
    if (el._cu) return;
    var st = el._cu = { cur: parse(el.textContent), last: null, raf: 0 };
    new MutationObserver(function() {
      var txt = el.textContent;
      if (txt === st.last) return;                 // our own animation frame
      var to = parse(txt);
      cancelAnimationFrame(st.raf);
      if (reduce || to === null) { st.cur = to; st.last = null; return; }
      var from = st.cur === null ? 0 : st.cur;
      if (from === to) { st.cur = to; return; }
      var d = decimals(txt), t0 = null, dur = 750;
      (function frame(ts) {
        if (t0 === null) t0 = ts;
        var p = Math.min(1, (ts - t0) / dur);
        st.cur = from + (to - from) * ease(p);
        var out = p < 1
          ? st.cur.toLocaleString('en-US', { minimumFractionDigits: d, maximumFractionDigits: d })
          : txt;
        st.last = out;
        el.textContent = out;
        if (p < 1) { st.raf = requestAnimationFrame(frame); } else { st.cur = to; }
      })(performance.now());
    }).observe(el, { childList: true, characterData: true, subtree: true });
  }
  function scan() { document.querySelectorAll('.kpi-value .shiny-text-output').forEach(watch); }
  scan();
  new MutationObserver(scan).observe(document.body, { childList: true, subtree: true });
});

// Globes: slow auto-rotate; each one pauses while the pointer is over it or dragging.
$(function() {
  var reduce = window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  var IDS = ['globe_chart', 'pipeline_globe'], paused = {}, resumeAt = {}, last = 0;
  IDS.forEach(function(id) {
    var sel = '#' + id;
    $(document)
      .on('mouseenter', sel, function() { paused[id] = true; })
      .on('mouseleave', sel, function() { resumeAt[id] = Date.now() + 1800; paused[id] = false; })
      .on('mousedown touchstart', sel, function() { paused[id] = true; });
  });
  function tick(ts) {
    if (!reduce && !document.hidden && window.Plotly && ts - last > 70) {
      last = ts;
      IDS.forEach(function(id) {
        var el = document.getElementById(id);
        if (!el || paused[id] || Date.now() <= (resumeAt[id] || 0) || el.offsetParent === null) return;
        var gr = el.getBoundingClientRect(); if (gr.bottom < 0 || gr.top > (window.innerHeight || 800)) return;
        if (el.layout && el.layout.geo && el.layout.geo.projection) {
          var rot = el.layout.geo.projection.rotation || {};
          Plotly.relayout(el, { 'geo.projection.rotation.lon': ((rot.lon || 0) + 0.5 + 540) % 360 - 180 });
        }
      });
    }
    requestAnimationFrame(tick);
  }
  requestAnimationFrame(tick);
});

// 3D tilt with a moving highlight on KPI tiles and match cards.
$(function() {
  if (window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches) return;
  if (window.matchMedia && window.matchMedia('(hover: none)').matches) return;
  $(document)
    .on('mousemove', '.kpi, .fc-card', function(e) {
      var r = this.getBoundingClientRect();
      var x = (e.clientX - r.left) / r.width - 0.5, y = (e.clientY - r.top) / r.height - 0.5;
      this.style.transform = 'perspective(900px) rotateY(' + (x * 9) + 'deg) rotateX(' + (-y * 7) + 'deg) translateY(-3px)';
      this.style.setProperty('--gx', ((x + 0.5) * 100) + '%');
      this.style.setProperty('--gy', ((y + 0.5) * 100) + '%');
    })
    .on('mouseleave', '.kpi, .fc-card', function() { this.style.transform = ''; });
});
)---"

VIZ3D_CSS <- r"---(
/* performance: backdrop blur re-composites every frame behind animated content */
.bslib-page-sidebar > header, .bslib-page-title, .pill, .nav-tabs, .leaflet-control-layers, .leaflet-popup-content-wrapper, .dc-legend, .info.legend, .dc3d-tip {
  -webkit-backdrop-filter: none !important; backdrop-filter: none !important;
}
.bslib-page-sidebar > header, .bslib-page-title, .nav-tabs { background-color: rgba(10,16,24,.96) !important; }
/* ---------- 3D charts: host box, tooltip, card framing ---------- */
.dc3d { position: relative; width: 100%; overflow: hidden; }
.dc3d canvas { display: block; touch-action: none; cursor: grab; }
.dc3d-tip {
  position: absolute; z-index: 6; display: none; pointer-events: none; max-width: 290px;
  padding: 9px 12px; border-radius: 11px; font-size: 12.5px; line-height: 1.5; color: #E6EDF6;
  background: rgba(10,15,22,.95); border: 1px solid rgba(148,163,184,.28);
  box-shadow: 0 16px 36px rgba(0,0,0,.6), 0 0 28px -12px rgba(59,130,246,.6);
  -webkit-backdrop-filter: blur(8px); backdrop-filter: blur(8px);
}
.dc3d-tip b { color: #fff; }
.dc3d-empty {
  display: none; position: absolute; left: 50%; top: 50%; transform: translate(-50%, -50%); z-index: 3;
  max-width: 320px; text-align: center; padding: 10px 14px; border-radius: 10px;
  font-size: 13px; color: #A3B2C6; background: rgba(10,15,22,.8); border: 1px solid rgba(148,163,184,.2);
}
.viz-card .card-body {
  padding: 0 !important; position: relative; overflow: hidden;
  background: radial-gradient(ellipse at 50% 58%, rgba(34,211,238,.07), rgba(59,130,246,.03) 42%, transparent 70%) !important;
}
.viz-card .globe-hint {
  position: absolute; left: 16px; bottom: 12px; z-index: 2; pointer-events: none;
  font-size: 12px; color: #8FA3BB; display: flex; align-items: center; gap: 8px;
}
.viz-card .globe-hint i { width: 8px; height: 8px; border-radius: 50%; background: #22D3EE; box-shadow: 0 0 10px #22D3EE; animation: livePulse 2.6s ease-out infinite; }
.globe-card.globe-amber .card-body {
  background: radial-gradient(circle at 50% 52%, rgba(245,158,11,.11), rgba(59,130,246,.04) 40%, transparent 64%) !important;
}
.globe-card.globe-amber .globe-hint i { background: #F59E0B; box-shadow: 0 0 10px #F59E0B; }
@media (prefers-reduced-motion: reduce) { .viz-card .globe-hint i { animation: none !important; } }

/* ---------- Header title: one clean display face, no gradient fill ---------- */
.app-title .app-title-name {
  font-family: 'Sora', var(--font-num), 'Inter', system-ui, sans-serif !important;
  font-size: 18px !important; font-weight: 600 !important; letter-spacing: 0 !important; line-height: 1.2;
  background: none !important; background-image: none !important;
  -webkit-background-clip: border-box !important; background-clip: border-box !important;
  color: #EAF2FF !important; -webkit-text-fill-color: #EAF2FF !important;
  text-shadow: 0 0 26px rgba(34,211,238,.28);
}
.app-title .app-title-sub { font-family: 'Inter', system-ui, sans-serif; letter-spacing: .005em; }

/* ---------- Contact tab bars grow in instead of appearing ---------- */
@keyframes barGrow { from { transform: scaleX(0); } to { transform: scaleX(1); } }
.ct-fresh-bar span, .ct-gapbar-track span { transform-origin: left center; animation: barGrow .9s var(--ease) backwards; }
.ct-fresh-bar span { box-shadow: 0 0 14px -2px currentColor; }
@media (prefers-reduced-motion: reduce) { .ct-fresh-bar span, .ct-gapbar-track span { animation: none !important; } }
)---"

VIZ3D_JS <- r"---(
// 3D charts without external libraries (canvas). Fed from R through Shiny custom messages:
//   dcRunway  - operators x quarters 3D skyline with a cumulative ramp
//   dcBars3d  - horizontal 3D bars (top operators)
//   dcDonut3d - extruded, slowly spinning donut (share of MW)
(function() {
  'use strict';
  var reduce = !!(window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches);
  var DPR = Math.min(window.devicePixelRatio || 1, 1.5);
  var widgets = [], pending = {}, registered = false;

  function arr(v) { return Array.isArray(v) ? v : (v === null || v === undefined ? [] : [v]); }
  function esc(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
  function safeTip(s) { return esc(s).replace(/&lt;(\/?)b&gt;/g, '<$1b>').replace(/&lt;br&gt;/g, '<br>'); }
  function clamp(x, a, b) { return Math.max(a, Math.min(b, x)); }
  function lerp(a, b, t) { return a + (b - a) * t; }
  function easeOut(t) { return 1 - Math.pow(1 - t, 3); }
  function fontFamily() { return getComputedStyle(document.body).fontFamily || 'Inter, system-ui, sans-serif'; }
  function numFont() { return (getComputedStyle(document.documentElement).getPropertyValue('--font-num') || '').trim() || fontFamily(); }
  function hex(h) { h = h.replace('#', ''); return [parseInt(h.substr(0, 2), 16), parseInt(h.substr(2, 2), 16), parseInt(h.substr(4, 2), 16)]; }
  function rgb(c, a) { return 'rgba(' + (c[0] | 0) + ',' + (c[1] | 0) + ',' + (c[2] | 0) + ',' + (a === undefined ? 1 : a) + ')'; }
  function mix(c1, c2, t) { return [lerp(c1[0], c2[0], t), lerp(c1[1], c2[1], t), lerp(c1[2], c2[2], t)]; }
  function shade(c, k) { return k >= 0 ? mix(c, [255, 255, 255], k) : mix(c, [0, 0, 0], -k); }
  function fmtNum(v) {
    if (v >= 100) return Math.round(v).toLocaleString('en-US');
    if (v >= 10) return (Math.round(v * 10) / 10).toLocaleString('en-US');
    return (Math.round(v * 100) / 100).toLocaleString('en-US');
  }
  function niceTicks(max, n) {
    if (!(max > 0)) return [0];
    var raw = max / n, p = Math.pow(10, Math.floor(Math.log10(raw))), f = raw / p;
    var step = (f < 1.5 ? 1 : f < 3.5 ? 2 : f < 7.5 ? 5 : 10) * p, out = [];
    for (var v = 0; v <= max * 1.0001; v += step) out.push(v);
    return out;
  }
  function inPoly(x, y, p) {
    var c = false;
    for (var i = 0, j = p.length - 1; i < p.length; j = i++) {
      if (((p[i][1] > y) !== (p[j][1] > y)) && (x < (p[j][0] - p[i][0]) * (y - p[i][1]) / (p[j][1] - p[i][1]) + p[i][0])) c = !c;
    }
    return c;
  }
  function ellipsize(ctx, s, maxW) {
    if (ctx.measureText(s).width <= maxW) return s;
    while (s.length > 2 && ctx.measureText(s + '…').width > maxW) s = s.slice(0, -1);
    return s + '…';
  }

  var BLUE = [hex('#2563EB'), hex('#22D3EE'), hex('#E0F2FE')];
  function ramp(t) { t = clamp(t, 0, 1); return t < 0.5 ? mix(BLUE[0], BLUE[1], t * 2) : mix(BLUE[1], BLUE[2], (t - 0.5) * 2); }
  var ROW_COLORS = ['#22D3EE', '#3B82F6', '#A78BFA', '#2DD4BF', '#FBBF24', '#F472B6', '#60A5FA'].map(hex);
  var OTHER_COLOR = hex('#7C8CA3');
  var SLICE_COLORS = ['#22D3EE', '#3B82F6', '#6366F1', '#A78BFA', '#2DD4BF', '#F59E0B', '#60A5FA', '#64748B'].map(hex);

  // ---------- camera + polygon renderer shared by all charts ----------
  var LIGHT = (function() { var l = [-0.35, 0.8, -0.5], n = Math.hypot(l[0], l[1], l[2]); return [l[0] / n, l[1] / n, l[2] / n]; })();
  function lightK(n) { return -0.40 + 0.78 * Math.max(0, n[0] * LIGHT[0] + n[1] * LIGHT[1] + n[2] * LIGHT[2]); }
  function camOf(S, yaw, pitch) {
    var cy = Math.cos(yaw), sy = Math.sin(yaw), cp = Math.cos(pitch), sp = Math.sin(pitch);
    return {
      P: function(x, y, z) {
        x -= S.cx; y -= S.cy; z -= S.cz;
        var x1 = cy * x + sy * z, z1 = -sy * x + cy * z, y2 = cp * y + sp * z1, z2 = -sp * y + cp * z1, zc = z2 + S.dist, s = S.f / zc;
        return { x: x1, y: y2, z: zc, sx: x1 * s, sy: -y2 * s };
      },
      N: function(n) {
        var x1 = cy * n[0] + sy * n[2], z1 = -sy * n[0] + cy * n[2];
        return [x1, cp * n[1] + sp * z1, -sp * n[1] + cp * z1];
      }
    };
  }
  // Scale + offset that keep every corner inside `area` for all camera angles the chart can reach
  function fit(S, corners, yaws, pitches, area) {
    var mnx = 1e9, mxx = -1e9, mny = 1e9, mxy = -1e9;
    yaws.forEach(function(yw) { pitches.forEach(function(pt) {
      var cam = camOf(S, yw, pt);
      corners.forEach(function(c) { var p = cam.P(c[0], c[1], c[2]); mnx = Math.min(mnx, p.sx); mxx = Math.max(mxx, p.sx); mny = Math.min(mny, p.sy); mxy = Math.max(mxy, p.sy); });
    }); });
    var k = Math.min(area.w / (mxx - mnx), area.h / (mxy - mny));
    return { k: k, ox: area.x + (area.w - (mxx - mnx) * k) / 2 - mnx * k, oy: area.y + (area.h - (mxy - mny) * k) / 2 - mny * k };
  }
  // polys: { v:[[x,y,z]..], n:[nx,ny,nz], col:[r,g,b], o:ownerId, wall:bool }
  function drawPolys(w, polys, cam, F, hot, dimOthers) {
    var ctx = w.ctx, vis = [], i, j;
    for (i = 0; i < polys.length; i++) {
      var q = polys[i], n = q.v.length, vs = new Array(n), mx = 0, my = 0, mz = 0;
      for (j = 0; j < n; j++) { vs[j] = cam.P(q.v[j][0], q.v[j][1], q.v[j][2]); mx += vs[j].x; my += vs[j].y; mz += vs[j].z; }
      mx /= n; my /= n; mz /= n;
      var nc = cam.N(q.n);
      if (nc[0] * mx + nc[1] * my + nc[2] * mz >= 0) continue;
      vis.push({ q: q, vs: vs, d: mz });
    }
    vis.sort(function(a, b) { return b.d - a.d; });
    w.faces = [];
    for (i = 0; i < vis.length; i++) {
      var f = vis[i], qq = f.q, isHot = hot !== undefined && hot >= 0 && qq.o === hot;
      var col = shade(qq.col, lightK(qq.n));
      if (isHot) col = shade(col, 0.2); else if (dimOthers && hot >= 0) col = mix(col, [8, 12, 18], 0.5);
      var pts = f.vs.map(function(p) { return [F.ox + p.sx * F.k, F.oy + p.sy * F.k]; });
      ctx.beginPath();
      for (j = 0; j < pts.length; j++) j ? ctx.lineTo(pts[j][0], pts[j][1]) : ctx.moveTo(pts[j][0], pts[j][1]);
      ctx.closePath();
      if (qq.vgrad) {
        var yt = 1e9, yb = -1e9; pts.forEach(function(p) { yt = Math.min(yt, p[1]); yb = Math.max(yb, p[1]); });
        var g = ctx.createLinearGradient(0, yt, 0, yb);
        g.addColorStop(0, rgb(shade(col, 0.14))); g.addColorStop(1, rgb(shade(col, -0.38)));
        ctx.fillStyle = g;
      } else ctx.fillStyle = rgb(col);
      ctx.fill();
      if (qq.seam) { ctx.strokeStyle = ctx.fillStyle; ctx.lineWidth = 0.9; } else { ctx.strokeStyle = isHot ? 'rgba(255,255,255,.9)' : (qq.edge || 'rgba(255,255,255,.14)'); ctx.lineWidth = isHot ? 1.4 : 0.7; }
      ctx.stroke();
      if (qq.o !== undefined && qq.o >= 0) w.faces.push({ i: qq.o, pts: pts });
    }
  }

  // ---------- shared widget plumbing ----------
  function mount(el) {
    el.classList.add('dc3d');
    el.innerHTML = '';
    var cv = document.createElement('canvas'), tip = document.createElement('div'), empty = document.createElement('div');
    tip.className = 'dc3d-tip'; empty.className = 'dc3d-empty';
    el.appendChild(cv); el.appendChild(tip); el.appendChild(empty);
    return { cv: cv, tip: tip, empty: empty, ctx: cv.getContext('2d') };
  }
  function base(w, el, kind) {
    var m = mount(el);
    w.el = el; w.cv = m.cv; w.tip = m.tip; w.empty = m.empty; w.ctx = m.ctx; w.kind = kind;
    w.faces = []; w.hover = -1; w.t0 = 0; w.need = true; w.dirtySize = true; w.items = [];
    w.cv.addEventListener('pointerleave', function() { w.hover = -1; hideTip(w); w.need = true; });
  }
  function sizeCanvas(w) {
    var W = w.el.clientWidth, H = w.el.clientHeight;
    if (!W || !H) return false;
    if (w.W !== W || w.H !== H) {
      w.W = W; w.H = H;
      w.cv.width = Math.round(W * DPR); w.cv.height = Math.round(H * DPR);
      w.cv.style.width = W + 'px'; w.cv.style.height = H + 'px';
      w.ctx.setTransform(DPR, 0, 0, DPR, 0, 0);
      w.dirtySize = true;
    }
    return true;
  }
  function showTip(w, html, x, y) {
    w.tip.innerHTML = html; w.tip.style.display = 'block';
    var tw = w.tip.offsetWidth, th = w.tip.offsetHeight, left = x + 16, top = y + 14;
    if (left + tw > w.W - 6) left = x - tw - 16;
    if (top + th > w.H - 6) top = y - th - 14;
    w.tip.style.left = Math.max(6, left) + 'px'; w.tip.style.top = Math.max(6, top) + 'px';
  }
  function hideTip(w) { w.tip.style.display = 'none'; }
  function visible(w) {
    if (w.el.offsetParent === null || document.hidden) return false;
    var r = w.el.getBoundingClientRect();
    return r.bottom > -40 && r.top < (window.innerHeight || 800) + 40;
  }
  function setEmpty(w, n, msg) {
    w.empty.textContent = n ? '' : (msg || 'Nothing to show for the current filters.');
    w.empty.style.display = n ? 'none' : 'block';
    if (!n) { hideTip(w); w.ctx && w.W && w.ctx.clearRect(0, 0, w.W, w.H); }
  }
  function hitFace(w, px, py) {
    for (var i = w.faces.length - 1; i >= 0; i--) if (inPoly(px, py, w.faces[i].pts)) return w.faces[i].i;
    return -1;
  }
  function polyPath(ctx, pts) { ctx.beginPath(); pts.forEach(function(p, j) { j ? ctx.lineTo(p.px, p.py) : ctx.moveTo(p.px, p.py); }); ctx.closePath(); }
  // Drag-to-rotate shared by the runway and the donut
  function dragRig(w, onDrag) {
    var drag = null;
    w.cv.addEventListener('pointerdown', function(e) {
      drag = { x: e.clientX, y: e.clientY }; w.dragging = true; w.cv.setPointerCapture(e.pointerId); hideTip(w); w.idleAt = Date.now(); w.need = true;
    });
    w.cv.addEventListener('pointerup', function() { drag = null; w.dragging = false; w.idleAt = Date.now(); });
    w.cv.addEventListener('pointercancel', function() { drag = null; w.dragging = false; });
    w.cv.addEventListener('pointermove', function(e) {
      if (!drag) return;
      var dx = e.clientX - drag.x, dy = e.clientY - drag.y; drag.x = e.clientX; drag.y = e.clientY;
      onDrag(dx, dy); w.idleAt = Date.now(); w.need = true;
    });
  }

  // ======================================================================
  // RUNWAY: operators (depth) x quarters (width), MW as height
  // ======================================================================
  function Runway(el) {
    base(this, el, 'runway');
    this.rows = []; this.quarters = []; this.cells = []; this.cum = []; this.prev = {};
    this.yaw0 = -0.3; this.pitch0 = 0.5; this.dy = 0; this.dp = 0; this.idleAt = 0; this.mx = 0; this.my = 0;
    var w = this;
    dragRig(this, function(dx, dy) { w.dy = clamp(w.dy + dx * 0.005, -0.45, 0.45); w.dp = clamp(w.dp - dy * 0.004, -0.2, 0.3); });
    this.cv.addEventListener('dblclick', function() { w.dy = 0; w.dp = 0; w.need = true; });
    this.cv.addEventListener('pointermove', function(e) {
      if (w.dragging) return;
      var r = w.cv.getBoundingClientRect(), px = e.clientX - r.left, py = e.clientY - r.top;
      w.hover = hitFace(w, px, py); w.cv.style.cursor = w.hover >= 0 ? 'pointer' : 'grab'; w.idleAt = Date.now(); w.need = true;
      if (w.hover >= 0) showTip(w, safeTip(w.cells[w.hover].tip), px, py); else hideTip(w);
    });
  }
  Runway.prototype.setData = function(m) {
    var self = this, prev = {};
    this.cells.forEach(function(c) { prev[c.key] = c.cur; });
    this.rows = arr(m.rows).map(String); this.quarters = arr(m.quarters).map(String);
    var r = arr(m.r), c = arr(m.c), mw = arr(m.mw), tip = arr(m.tip), cells = [], mx = 0;
    for (var i = 0; i < r.length; i++) {
      var key = this.rows[r[i]] + '|' + this.quarters[c[i]];
      cells.push({ r: +r[i], c: +c[i], v: +mw[i] || 0, tip: tip[i] || '', key: key, from: prev[key] || 0, cur: 0 });
      mx = Math.max(mx, +mw[i] || 0);
    }
    this.cells = cells; this.max = mx || 1; this.cum = arr(m.cum).map(Number); this.cumTips = arr(m.cumtip).map(String);
    this.unit = m.unit || 'MW'; this.otherRow = m.other_row === undefined || m.other_row === null ? -1 : +m.other_row;
    setEmpty(this, cells.length, m.empty);
    this.t0 = performance.now(); this.anim = !reduce; this.need = true; this.dirtySize = true; this.hover = -1; hideTip(this);
    if (reduce) cells.forEach(function(x) { x.cur = x.v; });
  };
  Runway.prototype.restart = function(now) { this.cells.forEach(function(c) { c.from = 0; }); this.t0 = now; this.anim = !reduce; this.need = true; this.dirtySize = true; };
  Runway.prototype.colorOf = function(r) { return r === this.otherRow ? OTHER_COLOR : ROW_COLORS[r % ROW_COLORS.length]; };
  Runway.prototype.layout = function() {
    var nc = Math.max(this.quarters.length, 4), nr = Math.max(this.rows.length, 2), S = {};
    var ctx = this.ctx; ctx.font = '12px ' + fontFamily();
    var lw = 0; this.rows.forEach(function(t) { lw = Math.max(lw, ctx.measureText(t).width); });
    this.padL = Math.min(lw, 150) + 40; this.padR = 46; this.padT = 40; this.padB = 40;
    var area = { x: this.padL, y: this.padT, w: this.W - this.padL - this.padR, h: this.H - this.padT - this.padB };
    S.Z = nr * 1.15; S.Y = clamp(S.Z * 0.42, 2.6, 4.4); S.pad = 0.35;
    var seen = S.Z * Math.sin(this.pitch0) + S.Y * Math.cos(this.pitch0);
    S.X = clamp((area.w / area.h) * 0.9 * seen, nc * 1.0, nc * 3.0); S.qp = S.X / nc;
    S.cx = S.X / 2; S.cy = S.Y * 0.4; S.cz = S.Z / 2; S.dist = Math.max(S.X, S.Y, S.Z) * 2.6; S.f = S.dist;
    this.S = S;
    var p = S.pad, corners = [];
    [-p, S.X + p].forEach(function(x) { [0, S.Y + 0.3].forEach(function(y) { [-p, S.Z + p].forEach(function(z) { corners.push([x, y, z]); }); }); });
    this.corners = corners; this.area = area;
  };
  Runway.prototype.draw = function(now) {
    var ctx = this.ctx, W = this.W, H = this.H, S = this.S, self = this, p = S.pad, i;
    var el = now - this.t0, nCells = this.cells.length, total = 900 + this.quarters.length * 70 + 500;
    var animating = this.anim && el < total + 40;
    this.cells.forEach(function(c) {
      var e = reduce ? 1 : easeOut(clamp((el - c.c * 70 - c.r * 30) / 760, 0, 1));
      c.cur = lerp(c.from, c.v, e);
    });
    if (el >= total) this.anim = false;
    var idle = !reduce && !this.dragging && this.hover < 0 && Date.now() - (this.idleAt || 0) > 2200;
    var yaw = this.yaw0 + this.dy + (idle ? 0.12 * Math.sin(now / 2800) : 0);
    this.yawNow = lerp(this.yawNow === undefined ? yaw : this.yawNow, yaw, 0.16);
    var pitch = this.pitch0 + this.dp; this.pitchNow = lerp(this.pitchNow === undefined ? pitch : this.pitchNow, pitch, 0.16);
    var cam = camOf(S, this.yawNow, this.pitchNow), F = fit(S, this.corners, [this.yawNow], [this.pitchNow], this.area);
    function P(x, y, z) { var q = cam.P(x, y, z); q.px = F.ox + q.sx * F.k; q.py = F.oy + q.sy * F.k; return q; }
    ctx.clearRect(0, 0, W, H);
    var maxV = this.max, ticks = niceTicks(maxV, 4), top = ticks[ticks.length - 1] || maxV;
    // floor
    var f1 = P(-p, 0, -p), f2 = P(S.X + p, 0, -p), f3 = P(S.X + p, 0, S.Z + p), f4 = P(-p, 0, S.Z + p);
    polyPath(ctx, [f1, f2, f3, f4]);
    var fg = ctx.createLinearGradient(0, f4.py, 0, f1.py); fg.addColorStop(0, 'rgba(59,130,246,.05)'); fg.addColorStop(1, 'rgba(34,211,238,.13)');
    ctx.fillStyle = fg; ctx.fill(); ctx.strokeStyle = 'rgba(148,163,184,.30)'; ctx.lineWidth = 1; ctx.stroke();
    // floor grid: one line per quarter, one per operator row
    ctx.strokeStyle = 'rgba(148,163,184,.10)'; ctx.lineWidth = 0.7;
    for (i = 0; i <= this.quarters.length; i++) { var a = P(i * S.qp, 0, -p), b = P(i * S.qp, 0, S.Z + p); ctx.beginPath(); ctx.moveTo(a.px, a.py); ctx.lineTo(b.px, b.py); ctx.stroke(); }
    // back wall + left wall with value grid
    var w1 = P(-p, S.Y, S.Z + p), w2 = P(S.X + p, S.Y, S.Z + p);
    polyPath(ctx, [f4, f3, w2, w1]); ctx.fillStyle = 'rgba(148,163,184,.035)'; ctx.fill();
    // one soft band per operator row, in that operator's colour
    var rp = S.Z / Math.max(this.rows.length, 1);
    this.rows.forEach(function(name, r) {
      var z0 = r * rp + 0.04, z1 = (r + 1) * rp - 0.04, b1 = P(0, 0, z0), b2 = P(S.X, 0, z0), b3 = P(S.X, 0, z1), b4 = P(0, 0, z1);
      polyPath(ctx, [b1, b2, b3, b4]); ctx.fillStyle = rgb(self.colorOf(r), r === (self.hover >= 0 ? self.cells[self.hover].r : -1) ? 0.15 : 0.07); ctx.fill();
    });
    ctx.textAlign = 'left'; ctx.textBaseline = 'middle'; ctx.font = '11px ' + fontFamily();
    ticks.forEach(function(t) {
      var yy = t / top * S.Y, aa = P(-p, yy, S.Z + p), bb = P(S.X + p, yy, S.Z + p), cc = P(-p, yy, -p);
      ctx.strokeStyle = 'rgba(148,163,184,.15)'; ctx.beginPath(); ctx.moveTo(aa.px, aa.py); ctx.lineTo(bb.px, bb.py); ctx.stroke();
      ctx.beginPath(); ctx.moveTo(cc.px, cc.py); ctx.lineTo(aa.px, aa.py); ctx.stroke();
      ctx.fillStyle = '#8FA3BB'; ctx.fillText(fmtNum(t), bb.px + 8, bb.py);
    });
    // cumulative ramp on the back wall
    var nq = this.quarters.length, cumMax = 0; this.cum.forEach(function(v) { cumMax = Math.max(cumMax, v); });
    if (nq && cumMax > 0) {
      var prog = reduce ? 1 : easeOut(clamp((el - 650) / 1000, 0, 1)), pts = [], zc = S.Z + p - 0.02;
      for (i = 0; i < nq; i++) pts.push(P((i + 0.5) * S.qp, (this.cum[i] || 0) / cumMax * S.Y * 0.94, zc));
      var last = (nq - 1) * prog, seg = [], base0 = [];
      for (i = 0; i <= Math.floor(last); i++) seg.push(pts[i]);
      if (last > Math.floor(last) && Math.floor(last) + 1 < nq) { var u = last - Math.floor(last), a0 = pts[Math.floor(last)], a1 = pts[Math.floor(last) + 1]; seg.push({ px: lerp(a0.px, a1.px, u), py: lerp(a0.py, a1.py, u) }); }
      if (seg.length > 1) {
        var fl = seg[seg.length - 1];
        ctx.beginPath(); seg.forEach(function(q, j) { j ? ctx.lineTo(q.px, q.py) : ctx.moveTo(q.px, q.py); });
        var b1 = P(0.5, 0, zc), b2 = P(0.5 + (seg.length - 1), 0, zc);
        ctx.lineTo(fl.px, P(0, 0, zc).py); ctx.lineTo(seg[0].px, P(0, 0, zc).py); ctx.closePath();
        var ag = ctx.createLinearGradient(0, w1.py, 0, f4.py); ag.addColorStop(0, 'rgba(245,158,11,.22)'); ag.addColorStop(1, 'rgba(245,158,11,0)');
        ctx.fillStyle = ag; ctx.fill();
        ctx.save(); ctx.shadowColor = 'rgba(245,158,11,.9)'; ctx.shadowBlur = 12; ctx.strokeStyle = '#FBBF24'; ctx.lineWidth = 2.2; ctx.lineJoin = 'round';
        ctx.beginPath(); seg.forEach(function(q, j) { j ? ctx.lineTo(q.px, q.py) : ctx.moveTo(q.px, q.py); }); ctx.stroke(); ctx.restore();
        for (i = 0; i < seg.length && i < nq; i++) if (seg[i] === pts[i]) { ctx.fillStyle = '#FEF3C7'; ctx.beginPath(); ctx.arc(pts[i].px, pts[i].py, 3, 0, 7); ctx.fill(); }
        ctx.save(); ctx.shadowColor = 'rgba(245,158,11,.9)'; ctx.shadowBlur = 8; ctx.strokeStyle = '#FBBF24'; ctx.lineWidth = 2.2;
        ctx.beginPath(); ctx.moveTo(this.padL, 18); ctx.lineTo(this.padL + 22, 18); ctx.stroke(); ctx.restore();
        ctx.font = '12px ' + fontFamily(); ctx.textAlign = 'left'; ctx.textBaseline = 'middle'; ctx.fillStyle = '#CBD5E1';
        ctx.fillText('Cumulative capacity', this.padL + 30, 18);
        var cw = ctx.measureText('Cumulative capacity').width; ctx.font = '600 12px ' + fontFamily(); ctx.fillStyle = '#FDE68A';
        ctx.fillText(fmtNum(cumMax) + ' ' + this.unit + ' by ' + this.quarters[nq - 1], this.padL + 30 + cw + 10, 18);
      }
    }
    // build boxes
    var bw = Math.min(1.05, S.qp * 0.46), bd = 0.62, polys = [], boxes = [], rowPitch = S.Z / Math.max(this.rows.length, 1);
    this.cells.forEach(function(c, idx) {
      if (c.cur <= self.max * 0.0008) return;
      var x0 = c.c * S.qp + (S.qp - bw) / 2, x1 = x0 + bw, z0 = c.r * rowPitch + (rowPitch - bd) / 2, z1 = z0 + bd, y1 = Math.max(0.001, c.cur / top * S.Y);
      boxes.push({ x0: x0, x1: x1, z0: z0, z1: z1, y1: y1, c: c, idx: idx });
    });
    // soft shadows on the floor
    boxes.forEach(function(b) {
      var s1 = P(b.x0 + 0.08, 0, b.z0 - 0.06), s2 = P(b.x1 + 0.26, 0, b.z0 - 0.06), s3 = P(b.x1 + 0.26, 0, b.z1 + 0.12), s4 = P(b.x0 + 0.08, 0, b.z1 + 0.12);
      polyPath(ctx, [s1, s2, s3, s4]); ctx.fillStyle = 'rgba(0,0,0,.30)'; ctx.fill();
    });
    boxes.forEach(function(b) {
      var col = self.colorOf(b.c.r), o = b.idx;
      var X0 = b.x0, X1 = b.x1, Z0 = b.z0, Z1 = b.z1, Y1 = b.y1;
      polys.push({ v: [[X0, Y1, Z0], [X1, Y1, Z0], [X1, Y1, Z1], [X0, Y1, Z1]], n: [0, 1, 0], col: shade(col, 0.1), o: o });
      polys.push({ v: [[X0, 0, Z0], [X1, 0, Z0], [X1, Y1, Z0], [X0, Y1, Z0]], n: [0, 0, -1], col: col, o: o, vgrad: true });
      polys.push({ v: [[X0, 0, Z1], [X0, 0, Z0], [X0, Y1, Z0], [X0, Y1, Z1]], n: [-1, 0, 0], col: col, o: o, vgrad: true });
      polys.push({ v: [[X1, 0, Z0], [X1, 0, Z1], [X1, Y1, Z1], [X1, Y1, Z0]], n: [1, 0, 0], col: col, o: o, vgrad: true });
      polys.push({ v: [[X1, 0, Z1], [X0, 0, Z1], [X0, Y1, Z1], [X1, Y1, Z1]], n: [0, 0, 1], col: col, o: o, vgrad: true });
    });
    drawPolys(this, polys, cam, F, this.hover, true);
    // value labels: biggest first, skipping any that would land on one already placed
    ctx.font = '600 12px ' + fontFamily(); ctx.textAlign = 'center'; ctx.textBaseline = 'bottom';
    var placed = [], cand = boxes.slice().sort(function(a, b) { return (b.idx === self.hover) - (a.idx === self.hover) || b.c.v - a.c.v; });
    cand.forEach(function(b) {
      var hot = b.idx === self.hover;
      if (!hot && (b.c.v < self.max * 0.22 || placed.length >= 16)) return;
      var q = P((b.x0 + b.x1) / 2, b.y1, (b.z0 + b.z1) / 2), txt = fmtNum(b.c.v), tw = ctx.measureText(txt).width + 6;
      var box = { x: q.px - tw / 2, y: q.py - 22, w: tw, h: 16 };
      if (!hot && placed.some(function(o) { return box.x < o.x + o.w && box.x + box.w > o.x && box.y < o.y + o.h && box.y + box.h > o.y; })) return;
      placed.push(box);
      ctx.globalAlpha = reduce ? 1 : clamp((el - b.c.c * 70 - 500) / 300, 0, 1);
      ctx.fillStyle = hot ? '#FFFFFF' : '#E6EDF6'; ctx.fillText(txt, q.px, q.py - 7); ctx.globalAlpha = 1;
    });
    // operator labels (left) and quarter labels (front edge)
    ctx.font = '12px ' + fontFamily(); ctx.textAlign = 'right'; ctx.textBaseline = 'middle';
    var hotRow = this.hover >= 0 ? this.cells[this.hover].r : -1;
    this.rows.forEach(function(name, r) {
      var q = P(-p - 0.05, 0, r * rowPitch + rowPitch / 2), col = self.colorOf(r), lbl = ellipsize(ctx, name, self.padL - 34);
      ctx.fillStyle = r === hotRow ? '#FFFFFF' : '#CBD5E1'; ctx.fillText(lbl, q.px - 14, q.py);
      ctx.fillStyle = rgb(col); ctx.beginPath(); ctx.arc(q.px - 5, q.py, 3.5, 0, 7); ctx.fill();
    });
    ctx.textAlign = 'center'; ctx.textBaseline = 'top';
    var step = 1, q0 = P(0.5 * S.qp, 0, -p), q1 = P(1.5 * S.qp, 0, -p), gap = Math.abs(q1.px - q0.px), mw = 0;
    this.quarters.forEach(function(t) { mw = Math.max(mw, ctx.measureText(t).width); });
    while (mw + 10 > gap * step) step++;
    var hotQ = this.hover >= 0 ? this.cells[this.hover].c : -1;
    this.quarters.forEach(function(t, c) {
      if (c % step && c !== hotQ) return;
      var q = P((c + 0.5) * S.qp, 0, -p - 0.1); ctx.fillStyle = c === hotQ ? '#FFFFFF' : '#CBD5E1'; ctx.fillText(t, q.px, q.py + 6);
    });
    this.need = animating || this.dragging || idle || Math.abs(yaw - this.yawNow) + Math.abs(pitch - this.pitchNow) > 0.0006;
  };

  // ======================================================================
  // HORIZONTAL 3D BARS (top operators)
  // ======================================================================
  function HBars(el) {
    base(this, el, 'bars');
    this.mx = 0.5; this.my = 0.5; this.yaw = 0; this.pitch = 0; this.prev = {};
    var w = this;
    this.cv.addEventListener('pointermove', function(e) {
      var r = w.cv.getBoundingClientRect(), px = e.clientX - r.left, py = e.clientY - r.top;
      w.mx = px / r.width; w.my = py / r.height; w.need = true;
      w.hover = hitFace(w, px, py); w.cv.style.cursor = w.hover >= 0 ? 'pointer' : 'default';
      if (w.hover >= 0) showTip(w, safeTip(w.items[w.hover].tip), px, py); else hideTip(w);
    });
    this.cv.addEventListener('pointerleave', function() { w.mx = 0.5; w.my = 0.5; });
  }
  HBars.prototype.setData = function(m) {
    var labels = arr(m.labels), values = arr(m.values), tips = arr(m.tips), vl = arr(m.vlabels), items = [], mx = 0, prev = {};
    this.items.forEach(function(it) { prev[it.label] = it.cur; });
    for (var i = 0; i < labels.length; i++) {
      var v = +values[i] || 0; mx = Math.max(mx, v);
      items.push({ label: String(labels[i]), v: v, tip: tips[i] || '', vl: vl[i] !== undefined ? String(vl[i]) : fmtNum(v), from: prev[String(labels[i])] || 0, cur: 0 });
    }
    this.items = items; this.max = mx || 1;
    setEmpty(this, items.length, m.empty);
    this.t0 = performance.now(); this.anim = !reduce; this.need = true; this.dirtySize = true; this.hover = -1; hideTip(this);
    if (reduce) items.forEach(function(it) { it.cur = it.v; });
  };
  HBars.prototype.restart = function(now) { this.items.forEach(function(it) { it.from = 0; }); this.t0 = now; this.anim = !reduce; this.need = true; this.dirtySize = true; };
  HBars.prototype.layout = function() {
    var n = this.items.length, ctx = this.ctx; ctx.font = '12px ' + fontFamily();
    var lw = 0; this.items.forEach(function(it) { lw = Math.max(lw, ctx.measureText(it.label).width); });
    this.padL = Math.min(lw, 170) + 16; this.padR = 62; this.padT = 14; this.padB = 32;
    var area = { x: this.padL, y: this.padT, w: this.W - this.padL - this.padR, h: this.H - this.padT - this.padB };
    var S = { Z: Math.max(n, 4), Y: 0.7, pad: 0.3, bd: 0.66, bh: 0.62 };
    S.X = clamp(S.Z * (area.w / area.h) * 1.15, 9, 30);
    S.cx = S.X / 2; S.cy = 0.4; S.cz = S.Z / 2; S.dist = Math.max(S.X, S.Z) * 3.2; S.f = S.dist; S.yaw0 = -0.14; S.pitch0 = 0.9;
    this.S = S;
    var p = S.pad, corners = [[-p, 0, -p], [S.X + p, 0, -p], [-p, 0, S.Z + p], [S.X + p, 0, S.Z + p], [-p, S.Y, S.Z + p], [S.X + p, S.Y, S.Z + p]];
    this.F = fit(S, corners, [S.yaw0 - 0.18, S.yaw0, S.yaw0 + 0.18], [S.pitch0 - 0.11, S.pitch0, S.pitch0 + 0.11], area);
  };
  HBars.prototype.draw = function(now) {
    var ctx = this.ctx, W = this.W, H = this.H, S = this.S, F = this.F, items = this.items, self = this, p = S.pad;
    var el = now - this.t0, total = 650 + items.length * 55, animating = this.anim && el < total + 40;
    items.forEach(function(it, i) { it.cur = lerp(it.from, it.v, reduce ? 1 : easeOut(clamp((el - i * 55) / 650, 0, 1))); it.p = reduce ? 1 : clamp((el - i * 55) / 650, 0, 1); });
    if (el >= total) this.anim = false;
    var ty = S.yaw0 + (this.mx - 0.5) * (reduce ? 0 : 0.36), tp = S.pitch0 + (this.my - 0.5) * (reduce ? 0 : -0.22);
    this.yaw = lerp(this.yaw || S.yaw0, ty, 0.12); this.pitch = lerp(this.pitch || S.pitch0, tp, 0.12);
    var moving = Math.abs(ty - this.yaw) + Math.abs(tp - this.pitch) > 0.0008, cam = camOf(S, this.yaw, this.pitch);
    function P(x, y, z) { var q = cam.P(x, y, z); q.px = F.ox + q.sx * F.k; q.py = F.oy + q.sy * F.k; return q; }
    ctx.clearRect(0, 0, W, H);
    var ticks = niceTicks(this.max, 4), top = ticks[ticks.length - 1] || this.max;
    var f1 = P(-p, 0, -p), f2 = P(S.X + p, 0, -p), f3 = P(S.X + p, 0, S.Z + p), f4 = P(-p, 0, S.Z + p);
    polyPath(ctx, [f1, f2, f3, f4]);
    var fg = ctx.createLinearGradient(0, f4.py, 0, f1.py); fg.addColorStop(0, 'rgba(59,130,246,.04)'); fg.addColorStop(1, 'rgba(34,211,238,.12)');
    ctx.fillStyle = fg; ctx.fill(); ctx.strokeStyle = 'rgba(148,163,184,.28)'; ctx.lineWidth = 1; ctx.stroke();
    ctx.strokeStyle = 'rgba(148,163,184,.16)'; ctx.textAlign = 'center'; ctx.textBaseline = 'top'; ctx.font = '11px ' + fontFamily();
    ticks.forEach(function(t) {
      var xx = t / top * S.X, a = P(xx, 0, -p), b = P(xx, 0, S.Z + p);
      ctx.beginPath(); ctx.moveTo(a.px, a.py); ctx.lineTo(b.px, b.py); ctx.stroke();
      ctx.fillStyle = '#8FA3BB'; ctx.fillText(fmtNum(t), a.px, a.py + 8);
    });
    var boxes = [], polys = [];
    items.forEach(function(it, i) {
      if (it.cur <= self.max * 0.0008) return;
      var z0 = (items.length - 1 - i) + (1 - S.bd) / 2, x1 = Math.max(0.001, it.cur / top * S.X);
      boxes.push({ i: i, x1: x1, z0: z0, z1: z0 + S.bd, depth: P(x1 / 2, S.bh / 2, z0 + S.bd / 2).z });
    });
    boxes.sort(function(a, b) { return b.depth - a.depth; });
    boxes.forEach(function(b) {
      var s1 = P(0.1, 0, b.z0 - 0.08), s2 = P(b.x1 + 0.22, 0, b.z0 - 0.08), s3 = P(b.x1 + 0.22, 0, b.z1 + 0.1), s4 = P(0.1, 0, b.z1 + 0.1);
      polyPath(ctx, [s1, s2, s3, s4]); ctx.fillStyle = 'rgba(0,0,0,.28)'; ctx.fill();
      var it = items[b.i], col = ramp(0.1 + 0.66 * (it.v / self.max)), X0 = 0, X1 = b.x1, Z0 = b.z0, Z1 = b.z1, Y1 = S.bh;
      polys.push({ v: [[X0, Y1, Z0], [X1, Y1, Z0], [X1, Y1, Z1], [X0, Y1, Z1]], n: [0, 1, 0], col: shade(col, 0.08), o: b.i });
      polys.push({ v: [[X0, 0, Z0], [X1, 0, Z0], [X1, Y1, Z0], [X0, Y1, Z0]], n: [0, 0, -1], col: col, o: b.i, vgrad: true });
      polys.push({ v: [[X0, 0, Z1], [X0, 0, Z0], [X0, Y1, Z0], [X0, Y1, Z1]], n: [-1, 0, 0], col: col, o: b.i, vgrad: true });
      polys.push({ v: [[X1, 0, Z0], [X1, 0, Z1], [X1, Y1, Z1], [X1, Y1, Z0]], n: [1, 0, 0], col: col, o: b.i, vgrad: true });
      polys.push({ v: [[X1, 0, Z1], [X0, 0, Z1], [X0, Y1, Z1], [X1, Y1, Z1]], n: [0, 0, 1], col: col, o: b.i, vgrad: true });
    });
    drawPolys(this, polys, cam, F, this.hover, false);
    ctx.font = '600 12px ' + fontFamily(); ctx.textAlign = 'left'; ctx.textBaseline = 'middle';
    boxes.forEach(function(b) {
      var it = items[b.i], q = P(b.x1, S.bh / 2, (b.z0 + b.z1) / 2);
      ctx.globalAlpha = clamp((it.p - 0.55) / 0.45, 0, 1); ctx.fillStyle = b.i === self.hover ? '#FFFFFF' : '#E6EDF6';
      ctx.fillText(it.vl, q.px + 10, q.py - 1); ctx.globalAlpha = 1;
    });
    ctx.font = '12px ' + fontFamily(); ctx.textAlign = 'right';
    items.forEach(function(it, i) {
      var q = P(-p + 0.05, 0, (items.length - 1 - i) + 0.5);
      ctx.fillStyle = i === self.hover ? '#FFFFFF' : '#CBD5E1'; ctx.fillText(ellipsize(ctx, it.label, self.padL - 22), q.px - 8, q.py - 2);
    });
    this.need = animating || moving;
  };

  // ======================================================================
  // 3D DONUT (share of MW)
  // ======================================================================
  function Donut(el) {
    base(this, el, 'donut');
    this.spin = -0.6; this.pitch = 0.95; this.idleAt = 0; this.pop = []; this.legend = [];
    var w = this;
    dragRig(this, function(dx, dy) { w.spin += dx * 0.01; w.pitch = clamp(w.pitch - dy * 0.005, 0.7, 1.2); });
    this.cv.addEventListener('pointermove', function(e) {
      if (w.dragging) return;
      var r = w.cv.getBoundingClientRect(), px = e.clientX - r.left, py = e.clientY - r.top, hit = -1, i;
      for (i = 0; i < w.legend.length; i++) { var L = w.legend[i]; if (px >= L.x && px <= L.x + L.w && py >= L.y && py <= L.y + L.h) hit = L.i; }
      var fromLegend = hit >= 0; if (hit < 0) hit = hitFace(w, px, py);
      w.hover = hit; w.cv.style.cursor = hit >= 0 ? 'pointer' : 'grab'; w.idleAt = Date.now(); w.need = true;
      if (hit >= 0 && !fromLegend) showTip(w, safeTip(w.items[hit].tip), px, py); else hideTip(w);
    });
  }
  Donut.prototype.setData = function(m) {
    var labels = arr(m.labels), values = arr(m.values), tips = arr(m.tips), items = [], tot = 0, mx = 0, i;
    for (i = 0; i < labels.length; i++) { var v = Math.max(0, +values[i] || 0); tot += v; mx = Math.max(mx, v); }
    for (i = 0; i < labels.length; i++) {
      var vv = Math.max(0, +values[i] || 0);
      items.push({ label: String(labels[i]), v: vv, share: tot ? vv / tot : 0, tip: tips[i] || '', col: SLICE_COLORS[i % SLICE_COLORS.length] });
    }
    this.items = items; this.max = mx || 1; this.total = tot;
    this.cval = m.center_value !== undefined ? String(m.center_value) : fmtNum(tot); this.clab = m.center_label || '';
    while (this.pop.length < items.length) this.pop.push(0);
    setEmpty(this, items.length && tot > 0, m.empty);
    this.t0 = performance.now(); this.anim = !reduce; this.need = true; this.dirtySize = true; this.hover = -1; hideTip(this);
  };
  Donut.prototype.restart = function(now) { this.t0 = now; this.anim = !reduce; this.need = true; };
  Donut.prototype.layout = function() {
    var S = { cx: 0, cy: 0.1, cz: 0, dist: 7, f: 7 };
    this.S = S;
    this.legendW = this.W >= 520 ? Math.min(230, this.W * 0.38) : 0;
    var R = 1.18, corners = [];
    for (var a = 0; a < 6.3; a += 0.5) { corners.push([R * Math.cos(a), 0, R * Math.sin(a)]); corners.push([R * Math.cos(a), 0.7, R * Math.sin(a)]); }
    this.F = fit(S, corners, [0], [0.7, 0.95, 1.2], { x: 6, y: 4, w: this.W - this.legendW - 12, h: this.H - 8 });
  };
  Donut.prototype.draw = function(now) {
    var ctx = this.ctx, W = this.W, H = this.H, S = this.S, F = this.F, items = this.items, self = this, i, j;
    var el = now - this.t0, total = 1300, animating = this.anim && el < total + 40, t = reduce ? 1 : easeOut(clamp(el / 1150, 0, 1));
    if (el >= total) this.anim = false;
    var idle = !reduce && !this.dragging && this.hover < 0 && Date.now() - (this.idleAt || 0) > 1500;
    if (idle) this.spin += 0.0035;
    var cam = camOf(S, 0, this.pitch);
    function P(x, y, z) { var q = cam.P(x, y, z); q.px = F.ox + q.sx * F.k; q.py = F.oy + q.sy * F.k; return q; }
    ctx.clearRect(0, 0, W, H);
    var Ro = 1.0, Ri = 0.6, gap = items.length > 1 ? 0.014 : 0, starts = [], acc = 0;
    items.forEach(function(it) { starts.push(acc); acc += it.share; });
    // floor glow
    var c0 = P(0, 0, 0), c1 = P(Ro * 1.25, 0, 0), rx = Math.abs(c1.px - c0.px), ry = rx * Math.sin(this.pitch);
    var fg = ctx.createRadialGradient(c0.px, c0.py, 0, c0.px, c0.py, rx * 1.1); fg.addColorStop(0, 'rgba(34,211,238,.20)'); fg.addColorStop(1, 'rgba(34,211,238,0)');
    ctx.save(); ctx.translate(0, 0); ctx.fillStyle = fg; ctx.beginPath(); ctx.ellipse(c0.px, c0.py + 6, rx * 1.15, ry * 1.15, 0, 0, 7); ctx.fill(); ctx.restore();
    // geometry
    var polys = [], STEP = 0.1;
    items.forEach(function(it, k) {
      this.pop[k] = lerp(this.pop[k] || 0, this.hover === k ? 1 : 0, 0.18);
      if (Math.abs(this.pop[k] - (this.hover === k ? 1 : 0)) > 0.01) this.need = true;
    }, this);
    items.forEach(function(it, k) {
      var s0 = starts[k] * t, s1 = (starts[k] + it.share) * t;
      var a0 = self.spin + s0 * 6.283185 + gap, a1 = self.spin + s1 * 6.283185 - gap;
      if (a1 - a0 < 0.002) return;
      var pop = self.pop[k] || 0, hgt = (0.2 + 0.26 * Math.sqrt(it.v / self.max)) * (0.35 + 0.65 * t) + pop * 0.07, am = (a0 + a1) / 2;
      var ox = Math.cos(am) * 0.09 * pop, oz = Math.sin(am) * 0.09 * pop;
      var col = it.col, nSeg = Math.max(1, Math.ceil((a1 - a0) / STEP));
      function pt(r, a, y) { return [r * Math.cos(a) + ox, y, r * Math.sin(a) + oz]; }
      for (j = 0; j < nSeg; j++) {
        var b0 = lerp(a0, a1, j / nSeg), b1 = lerp(a0, a1, (j + 1) / nSeg), bm = (b0 + b1) / 2, nx = Math.cos(bm), nz = Math.sin(bm);
        polys.push({ v: [pt(Ri, b0, hgt), pt(Ro, b0, hgt), pt(Ro, b1, hgt), pt(Ri, b1, hgt)], n: [0, 1, 0], col: shade(col, 0.1), o: k, seam: true });
        polys.push({ v: [pt(Ro, b0, 0), pt(Ro, b1, 0), pt(Ro, b1, hgt), pt(Ro, b0, hgt)], n: [nx, 0, nz], col: col, o: k, vgrad: true, seam: true });
        polys.push({ v: [pt(Ri, b1, 0), pt(Ri, b0, 0), pt(Ri, b0, hgt), pt(Ri, b1, hgt)], n: [-nx, 0, -nz], col: col, o: k, vgrad: true, seam: true });
      }
      polys.push({ v: [pt(Ri, a0, 0), pt(Ro, a0, 0), pt(Ro, a0, hgt), pt(Ri, a0, hgt)], n: [Math.sin(a0), 0, -Math.cos(a0)], col: col, o: k, seam: true });
      polys.push({ v: [pt(Ro, a1, 0), pt(Ri, a1, 0), pt(Ri, a1, hgt), pt(Ro, a1, hgt)], n: [-Math.sin(a1), 0, Math.cos(a1)], col: col, o: k, seam: true });
    });
    drawPolys(this, polys, cam, F, this.hover, true);
    // centre read-out
    var cc = P(0, 0.02, 0);
    ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
    ctx.fillStyle = '#F8FAFC'; ctx.font = '600 ' + Math.round(clamp(rx * 0.30, 16, 30)) + 'px ' + numFont();
    ctx.fillText(this.hover >= 0 ? fmtNum(items[this.hover].v) : this.cval, cc.px, cc.py - 5);
    ctx.fillStyle = '#8FA3BB'; ctx.font = '11.5px ' + fontFamily();
    ctx.fillText(this.hover >= 0 ? Math.round(items[this.hover].share * 100) + '% of ' + this.clab.replace(/ in view$/, '') : this.clab, cc.px, cc.py + 16);
    // legend
    this.legend = [];
    if (this.legendW) {
      var lx = W - this.legendW + 6, rowH = 26, ly = Math.max(10, (H - items.length * rowH) / 2);
      ctx.textAlign = 'left'; ctx.textBaseline = 'middle';
      items.forEach(function(it, k) {
        var y = ly + k * rowH, hot = k === self.hover;
        if (hot) { ctx.fillStyle = 'rgba(148,163,184,.12)'; ctx.beginPath(); ctx.roundRect ? ctx.roundRect(lx - 6, y, self.legendW - 6, rowH - 2, 8) : ctx.rect(lx - 6, y, self.legendW - 6, rowH - 2); ctx.fill(); }
        ctx.fillStyle = rgb(it.col); ctx.beginPath(); ctx.arc(lx + 5, y + rowH / 2 - 1, 5, 0, 7); ctx.fill();
        ctx.font = '12.5px ' + fontFamily(); ctx.fillStyle = hot ? '#FFFFFF' : '#CBD5E1';
        ctx.fillText(ellipsize(ctx, it.label, self.legendW - 78), lx + 18, y + rowH / 2 - 1);
        ctx.textAlign = 'right'; ctx.fillStyle = hot ? '#FFFFFF' : '#8FA3BB'; ctx.font = '600 12px ' + fontFamily();
        ctx.fillText((it.share >= 0.1 ? Math.round(it.share * 100) : (Math.round(it.share * 1000) / 10)) + '%', lx + self.legendW - 14, y + rowH / 2 - 1);
        ctx.textAlign = 'left';
        self.legend.push({ i: k, x: lx - 6, y: y, w: self.legendW - 6, h: rowH - 2 });
      });
    }
    this.need = animating || this.dragging || idle || this.hover >= 0 || this.pop.some(function(v, k) { return Math.abs(v - (self.hover === k ? 1 : 0)) > 0.01; });
  };

  // ---------- registry + loop ----------
  var CTORS = { runway: Runway, bars: HBars, donut: Donut };
  function get(id, Ctor) {
    var el = document.getElementById(id); if (!el) return null;
    for (var i = 0; i < widgets.length; i++) if (widgets[i].el === el) return widgets[i];
    var w = new Ctor(el); widgets.push(w); return w;
  }
  function dispatch(kind, msg) {
    var w = get(msg.id, CTORS[kind]);
    if (!w) { pending[msg.id] = { kind: kind, msg: msg }; return; }
    w.setData(msg);
  }
  var lastTick = 0;
  function loop(now) {
    for (var id in pending) { var p = pending[id]; if (document.getElementById(id)) { delete pending[id]; dispatch(p.kind, p.msg); } }
    var gap = widgets.some(function(w) { return w.dragging; }) ? 14 : 30;
    if (now - lastTick > gap) {
      lastTick = now;
      widgets.forEach(function(w) {
        if (!visible(w)) { w.wasVis = false; return; }
        if (!sizeCanvas(w)) return;
        if (!w.wasVis) { w.wasVis = true; if (w.items.length || (w.cells && w.cells.length)) w.restart(now); }
        if (w.need || w.dirtySize) {
          if (w.dirtySize) { w.layout(); w.dirtySize = false; }
          w.draw(now);
        }
      });
    }
    requestAnimationFrame(loop);
  }
  function register() {
    if (registered || !(window.Shiny && Shiny.addCustomMessageHandler)) return;
    registered = true;
    Shiny.addCustomMessageHandler('dcRunway', function(m) { dispatch('runway', m); });
    Shiny.addCustomMessageHandler('dcBars3d', function(m) { dispatch('bars', m); });
    Shiny.addCustomMessageHandler('dcDonut3d', function(m) { dispatch('donut', m); });
  }
  function init() {
    register();
    if (window.jQuery && jQuery.fn && jQuery.fn.on) jQuery(document).on('shiny:connected', register);
    window.addEventListener('resize', function() { widgets.forEach(function(w) { w.dirtySize = true; w.need = true; }); });
    if (window.ResizeObserver) {
      var ro = new ResizeObserver(function(es) { es.forEach(function(e) { widgets.forEach(function(w) { if (w.el === e.target) { w.dirtySize = true; w.need = true; } }); }); });
      setInterval(function() { widgets.forEach(function(w) { if (!w.ro) { w.ro = true; ro.observe(w.el); } }); }, 500);
    }
    requestAnimationFrame(loop);
  }
  window.dc3d = { dispatch: dispatch };
  if (window.jQuery && jQuery.fn && jQuery.fn.jquery) { jQuery(init); } else { document.addEventListener('DOMContentLoaded', init); }
})();

)---"

BBSPLASH_CSS <- r"---(
/* ---------- Launch animation (globe, byte-built logo, fly-in, byte burst) ----------
   Everything here is scoped to #bb-splash, or named bbs-* / bb-*, so it cannot clash with the app's own CSS.
   The splash is a full-screen layer. While it is up, the real page is hidden (visibility only, so
   its layout still exists and the animation can measure where the bytes should land). */
html.bb-splash-on { background: #040914 !important; }
html.bb-splash-on, html.bb-splash-on body { overflow: hidden !important; }
html.bb-splash-on:not(.bb-reveal) body > *:not(#bb-splash):not(#bb-fx) { visibility: hidden !important; }
/* The cards wait (invisible) until the bytes arrive, then rise into place */
html.bb-reveal:not(.bb-rise) :is(.kpi, .card) { opacity: 0 !important; }
html.bb-rise :is(.kpi, .card) { animation: bbsCardIn .85s cubic-bezier(.2,.8,.2,1) backwards; animation-delay: calc(var(--bbs-i, 0) * 70ms); }
@keyframes bbsCardIn { from { opacity: 0; transform: translateY(14px); } to { opacity: 1; transform: none; } }

#bb-splash {
  --ink: #040914; --panel: #0a1534; --line: rgba(143,190,255,.15); --fg: #e8f0ff; --mut: #8da2c8;
  --sky: #8fd3ff; --azure: #3e86ff; --deep: #1a3fa0; --amber: #fdbe02;
  --c-amer: #2878fd; --c-latam: #fd4135; --c-emea: #11ad47; --c-apac: #fdbe02;   /* the logo's four bar colors = the four regions */
  --display: 'Sora', system-ui, -apple-system, 'Segoe UI', sans-serif;
  --body: 'Inter', system-ui, -apple-system, 'Segoe UI', sans-serif;
  --mono: ui-monospace, 'SF Mono', Menlo, Consolas, monospace;
  --k: 1;                                   /* time multiplier for every CSS delay and duration (1 = normal speed) */
  position: fixed; inset: 0; z-index: 2147483000; overflow: hidden; display: flex; visibility: visible;
  color: var(--fg); font: 400 14px/1.5 var(--body); -webkit-font-smoothing: antialiased; text-align: left;
  background: radial-gradient(110% 90% at 70% 50%, #0d2557 0%, #07122c 45%, #030710 100%);
  transition: opacity calc(.55s * var(--k)) ease;
}
#bb-splash, #bb-splash *, #bb-splash *::before, #bb-splash *::after { box-sizing: border-box; }
#bb-splash button { font: inherit; color: inherit; }
#bb-splash :focus-visible { outline: 2px solid var(--sky); outline-offset: 2px; }
#bb-splash::before {
  content: ""; position: absolute; inset: 0; pointer-events: none;
  background-image: linear-gradient(rgba(143,190,255,.06) 1px, transparent 1px), linear-gradient(90deg, rgba(143,190,255,.06) 1px, transparent 1px);
  background-size: 56px 56px; -webkit-mask-image: radial-gradient(70% 70% at 68% 50%, #000, transparent); mask-image: radial-gradient(70% 70% at 68% 50%, #000, transparent);
}
#bb-splash.bbs-exit { pointer-events: none; }
#bb-splash.bbs-fade { opacity: 0; }
#bb-fx { position: fixed; inset: 0; width: 100%; height: 100%; z-index: 2147483001; pointer-events: none; }
#bbs-globe { position: absolute; inset: 0; width: 100%; height: 100%; touch-action: none; cursor: grab; }
#bbs-globe:active { cursor: grabbing; }

@keyframes bbsRise { from { opacity: 0; transform: translateY(14px); } to { opacity: 1; transform: none; } }
@keyframes bbsChIn { from { opacity: 0; transform: translateY(.55em) rotateX(-45deg); filter: blur(8px); } to { opacity: 1; transform: none; filter: blur(0); } }
@keyframes bbsFill { to { transform: scaleX(1); } }
@keyframes bbsGrowY { from { transform: scaleY(0); } to { transform: scaleY(1); } }
@keyframes bbsPing { 0%, 100% { box-shadow: 0 0 0 0 rgba(253,190,2,.55); } 60% { box-shadow: 0 0 0 7px rgba(253,190,2,0); } }
@keyframes bbsSheen { from { background-position: 90% 0; } to { background-position: 10% 0; } }

#bb-splash .bbs-ui {
  position: absolute; inset: 0; display: flex; flex-direction: column; pointer-events: none; user-select: none; -webkit-user-select: none;
  padding-top: env(safe-area-inset-top, 0px); padding-bottom: max(72px, calc(env(safe-area-inset-bottom, 0px) + 64px));
  padding-left: max(clamp(16px, 6vw, 88px), env(safe-area-inset-left, 0px)); padding-right: max(16px, env(safe-area-inset-right, 0px));
  transition: opacity calc(.35s * var(--k)) ease;
}
#bb-splash.bbs-exit .bbs-ui { opacity: 0; }
#bb-splash .bbs-top { display: flex; justify-content: space-between; align-items: center; height: 64px; flex: none; }
#bb-splash .bbs-topr { display: flex; align-items: center; gap: 10px; }

/* Who is signed in: initials avatar + name chip (top right) and the greeting above the headline */
#bb-splash .bbs-av { display: grid; place-items: center; flex: none; width: 24px; height: 24px; border-radius: 50%;
  background: linear-gradient(135deg, var(--sky), var(--azure)); color: #04122c; font: 700 11px var(--display); font-style: normal; }
#bb-splash .bbs-uchip { display: flex; align-items: center; gap: 8px; padding: 4px 12px 4px 4px; border: 1px solid var(--line); border-radius: 999px;
  background: rgba(10,21,52,.55); font: 500 12px var(--body); color: var(--fg); }
#bb-splash .bbs-uchip[hidden], #bb-splash .bbs-greet-name[hidden] { display: none; }
#bb-splash .bbs-greet { margin: 0; font: 500 clamp(15px, 1.4vw, 19px)/1.3 var(--body); color: var(--mut); }
#bb-splash .bbs-greet b { color: var(--fg); font-weight: 600; }

/* The big centered logo (#bbs-hero) is assembled from flying bytes on #bbs-bytes, then it travels to this
   top-left slot. This copy stays hidden until the hero has landed on it. */
#bb-splash .bbs-brand { width: clamp(150px, 15vw, 208px); opacity: 0; }
#bb-splash .bbs-brand img { display: block; width: 100%; height: auto; }
#bb-splash.bbs-landed .bbs-brand { opacity: 1; }
#bbs-bytes { position: absolute; inset: 0; width: 100%; height: 100%; pointer-events: none; }
#bbs-hero { position: absolute; left: 0; top: 0; width: var(--hw, 400px); aspect-ratio: 2104 / 597; opacity: 0; transform-origin: 0 0; pointer-events: none; z-index: 3; will-change: transform; }
#bbs-hero img { display: block; width: 100%; height: 100%; }
#bbs-hero .bbs-sheen { position: absolute; inset: 0; opacity: 0; -webkit-mask-size: 100% 100%; mask-size: 100% 100%; -webkit-mask-repeat: no-repeat; mask-repeat: no-repeat; -webkit-mask-position: center; mask-position: center;
  background: linear-gradient(105deg, transparent 43%, rgba(255,255,255,.9) 50%, transparent 57%) no-repeat; background-size: 300% 100%; background-position: 90% 0; }
#bbs-hero.bbs-shine .bbs-sheen { opacity: 1; animation: bbsSheen calc(1s * var(--k)) ease-in-out both; }

#bb-splash:not(.bbs-started) .bbs-skip { opacity: 0; }
#bb-splash.bbs-started .bbs-skip { animation: bbsRise calc(.6s * var(--k)) ease calc(.6s * var(--k)) both; }
#bb-splash .bbs-skip { pointer-events: auto; background: none; border: 1px solid var(--line); border-radius: 999px; padding: 6px 14px; font: 500 12px var(--mono); color: var(--mut); cursor: pointer; }
#bb-splash .bbs-skip:hover { color: var(--fg); border-color: rgba(143,211,255,.5); }

#bb-splash .bbs-copy { display: flex; flex-direction: column; gap: 14px; max-width: min(480px, 44vw); margin-block: auto; }
#bb-splash .bbs-eyebrow { display: flex; align-items: center; gap: 10px; margin: 0; font: 500 11px var(--mono); letter-spacing: .14em; text-transform: uppercase; color: var(--sky); }
#bb-splash .bbs-eyebrow i { width: 7px; height: 7px; border-radius: 50%; background: var(--amber); animation: bbsPing 2s infinite; }
#bb-splash .bbs-ttl { margin: 0; padding: 0; border: 0; font: 700 clamp(40px, 5.4vw, 76px)/1.02 var(--display); letter-spacing: -.025em; text-wrap: balance; perspective: 600px; color: var(--fg); }
#bb-splash .bbs-ln { display: block; }
#bb-splash .bbs-ch { display: inline-block; transform-origin: 50% 100%; }
#bb-splash .bbs-sp { display: inline-block; width: .27em; }
#bb-splash:not(.bbs-go) .bbs-ttl .bbs-ch { opacity: 0; }
#bb-splash.bbs-go .bbs-ttl .bbs-ch { animation: bbsChIn calc(.75s * var(--k)) cubic-bezier(.2,.8,.2,1) calc((var(--b) + var(--i) * .035) * 1s * var(--k)) both; }
#bb-splash .bbs-l2 .bbs-ch { color: color-mix(in srgb, var(--sky), var(--azure) calc(var(--i) * 12%)); }
#bb-splash .bbs-sub { margin: 0; color: var(--mut); font-size: clamp(14px, 1.25vw, 17px); line-height: 1.55; max-width: 38ch; }
#bb-splash .bbs-legend { display: flex; flex-wrap: wrap; gap: 8px 18px; margin: 0; padding: 0; list-style: none; font: 500 11px var(--mono); letter-spacing: .1em; color: var(--fg); }
#bb-splash .bbs-legend li { display: flex; align-items: center; gap: 7px; margin: 0; padding: 0; }
#bb-splash .bbs-dot { width: 8px; height: 8px; border-radius: 50%; flex: none; }
#bb-splash .bbs-stats { display: grid; grid-template-columns: repeat(4, max-content); gap: clamp(14px, 2.4vw, 34px); margin-top: 4px; }
#bb-splash .bbs-st .bbs-v { display: block; font: 500 clamp(20px, 2.4vw, 32px)/1.1 var(--mono); font-variant-numeric: tabular-nums; color: var(--fg); }
#bb-splash .bbs-st .bbs-l { display: block; margin-top: 4px; font: 500 10px var(--mono); letter-spacing: .1em; text-transform: uppercase; color: var(--mut); }

/* Enter button + loader: a blue wash fills the button while the four logo bars charge up, shortest to tallest.
   When the loader finishes (and the app is ready) the animation continues by itself. */
#bb-splash .bbs-cta { pointer-events: auto; position: relative; overflow: hidden; align-self: flex-start; margin-top: 4px; display: inline-flex; align-items: center; gap: 10px;
  padding: 14px 24px; border-radius: 999px; border: 1px solid rgba(143,211,255,.45); background: rgba(62,134,255,.16); font: 600 14px var(--body); letter-spacing: .01em; cursor: pointer; }
#bb-splash .bbs-cta:hover { background: rgba(62,134,255,.3); }
#bb-splash .bbs-cta .bbs-arr { transition: transform .2s; }
#bb-splash .bbs-cta:hover .bbs-arr { transform: translateX(4px); }
#bb-splash .bbs-prog { position: absolute; inset: 0; z-index: 0; background: linear-gradient(90deg, rgba(26,63,160,0), rgba(62,134,255,.38) 70%, rgba(143,211,255,.5));
  border-right: 2px solid var(--sky); transform-origin: left; transform: scaleX(0); }
#bb-splash .bbs-cta > span { position: relative; z-index: 1; }
#bb-splash .bbs-ldr { display: flex; align-items: flex-end; gap: 3px; height: 22px; }
#bb-splash .bbs-ldr i { position: relative; display: block; width: 5px; border-radius: 2px; background: rgba(143,211,255,.22); overflow: hidden; }
#bb-splash .bbs-ldr i:nth-child(1) { height: 9px; } #bb-splash .bbs-ldr i:nth-child(2) { height: 13px; }
#bb-splash .bbs-ldr i:nth-child(3) { height: 17px; } #bb-splash .bbs-ldr i:nth-child(4) { height: 22px; }
#bb-splash .bbs-ldr i::after { content: ""; position: absolute; inset: 0; border-radius: 2px; background: linear-gradient(0deg, var(--deep), var(--azure) 50%, var(--sky));
  box-shadow: 0 0 8px rgba(62,134,255,.9); transform-origin: bottom; transform: scaleY(0); }
#bb-splash.bbs-go .bbs-prog { animation: bbsFill calc(3.2s * var(--k)) linear calc(3.3s * var(--k)) both; }
#bb-splash.bbs-go .bbs-ldr i::after { animation: bbsGrowY calc(.8s * var(--k)) linear calc((3.3 + var(--i) * .8) * 1s * var(--k)) both; }
#bb-splash .bbs-cta:hover .bbs-prog, #bb-splash .bbs-cta:focus-visible .bbs-prog,
#bb-splash .bbs-cta:hover .bbs-ldr i::after, #bb-splash .bbs-cta:focus-visible .bbs-ldr i::after { animation-play-state: paused; }

#bb-splash:not(.bbs-go) .bbs-rv { opacity: 0; }
#bb-splash.bbs-go .bbs-rv { animation: bbsRise calc(.85s * var(--k)) cubic-bezier(.2,.8,.2,1) calc(var(--d) * 1s * var(--k)) both; }

@media (max-width: 980px) {
  #bb-splash .bbs-copy { max-width: 100%; margin-block: 0; margin-top: auto; gap: 12px; }
  #bb-splash .bbs-ttl { font-size: clamp(34px, 9.5vw, 52px); }
}
@media (max-width: 520px) {
  #bb-splash .bbs-uchip .bbs-un { display: none; }
  #bb-splash .bbs-uchip { padding: 4px; }
}
@media (prefers-reduced-motion: reduce) {
  #bb-splash *, #bb-splash *::before, #bb-splash *::after { animation-duration: .01ms !important; animation-delay: 0s !important; transition-duration: .01ms !important; transition-delay: 0s !important; }
  html.bb-rise :is(.kpi, .card) { animation: none; }
}

/* Signed-in name in the app header (added next to "Master workbook" etc.) */
.pill.bb-user { gap: 8px; cursor: default; }
.pill.bb-user .bb-av { display: inline-grid; place-items: center; width: 20px; height: 20px; border-radius: 50%; background: linear-gradient(135deg, #8fd3ff, #3e86ff); color: #04122c; font: 700 10px/1 'Sora', system-ui, sans-serif; }
@media (max-width: 700px) { .pill.bb-user .bb-un { display: none; } }
)---"

BBSPLASH_JS <- r"---(
// ByteBridge launch animation.
//   1. Scattered bytes fly in and snap together into the real ByteBridge logo, which glides to the corner.
//   2. A dotted globe spins in, 13 hub markets light up in the logo's region colors and link up,
//      the headline numbers (from the real data) count in, and the greeting names the signed-in person.
//   3. The Enter button charges up as four blue logo bars. When it is full and the app is ready, the globe
//      flies to N. Virginia, bursts into bytes, and the bytes build the real dashboard.
// Skip intro (or Esc) jumps straight to the dashboard. The server feeds the name and the numbers through
// the "bbWelcome" and "bbStats" messages (see main_server). Everything is canvas + CSS, no libraries.
(function() {
  'use strict';
  if (window.BB_SKIP) return;
  var root = document.documentElement;
  var RM = !!(window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches);
  var gated = !!window.BB_GATED;
  var speed = 1;                                     // playback speed (1 = normal); every timer below is divided by it

  // ---- what the server tells us ----
  var DATA = { name: '', full: '', gotName: false, stats: null };   // name = first name (greeting), full = display name (initials)
  function fmt(n) { return Number(n).toLocaleString('en-US'); }

  // ---- DOM handles (filled in by build) ----
  var splash, cv, ctx, bcv, bctx, fxc, fxx, hero, brandImg, copy, logoSrc = '';
  var D2R = Math.PI / 180, TAU = Math.PI * 2;
  function clamp(x, a, b) { a = (a === undefined) ? 0 : a; b = (b === undefined) ? 1 : b; return Math.min(b, Math.max(a, x)); }
  function eo(x) { return 1 - Math.pow(1 - clamp(x), 3); }
  function easeIO(x) { return x < .5 ? 4 * x * x * x : 1 - Math.pow(-2 * x + 2, 3) / 2; }
  function qs(s, el) { return (el || document).querySelector(s); }

  // ---- greeting, avatar initials ----
  function applyUser() {
    if (!splash) return;
    var name = (DATA.name || '').trim();
    var h = new Date().getHours(), hello = h < 12 ? 'Good morning' : h < 18 ? 'Good afternoon' : 'Good evening';
    var g = qs('.bbs-greet', splash); g.textContent = hello;
    var chip = qs('.bbs-uchip', splash);
    if (name) {
      var b = document.createElement('b'); b.textContent = name; g.appendChild(document.createTextNode(', ')); g.appendChild(b);
      var ini = (DATA.full || name).split(/\s+/).slice(0, 2).map(function(w) { return w.charAt(0); }).join('').toUpperCase() || '?';
      qs('.bbs-av', splash).textContent = ini; qs('.bbs-un', splash).textContent = name; chip.hidden = false;
    } else chip.hidden = true;
  }

  // ---- stat counters: count to the real number once the server has sent it ----
  var runId = 0, timers = [];
  function later(fn, ms) { timers.push(setTimeout(fn, ms)); }
  function clearTimers() { timers.forEach(clearTimeout); timers = []; }
  function count(el, key, delay, dur) {
    var id = runId; el.textContent = '0';
    later(function() {
      if (id !== runId) return;
      var s = performance.now();
      (function step(n) {
        if (id !== runId || !el.isConnected) return;
        if (!DATA.stats) { s = n; requestAnimationFrame(step); return; }   // numbers not here yet: wait, still at 0
        var to = Number(DATA.stats[key]) || 0, p = RM || dur <= 0 ? 1 : clamp((n - s) / dur);
        el.textContent = fmt(Math.round(to * (1 - Math.pow(1 - p, 4))));
        if (p < 1) requestAnimationFrame(step);
      })(s);
    }, delay);
  }

  // ---- is the app behind the splash ready to be shown? ----
  var busy = false;
  function coverGone() { var c = document.getElementById('entra_cover'); return !gated || !c || c.classList.contains('entra-hidden'); }
  function appReady() { return coverGone() && DATA.gotName && !busy; }

  // ---- Shiny hooks (Shiny loads after this script, so wait for it) ----
  (function listen() {
    var n = 0, iv = setInterval(function() {
      if (window.Shiny && Shiny.addCustomMessageHandler && window.jQuery) {
        clearInterval(iv);
        Shiny.addCustomMessageHandler('bbWelcome', function(m) { DATA.name = (m && m.name) ? String(m.name) : ''; DATA.full = (m && m.full) ? String(m.full) : DATA.name; DATA.gotName = true; applyUser(); });
        Shiny.addCustomMessageHandler('bbStats', function(m) { if (m) DATA.stats = m; });
        jQuery(document).on('shiny:busy', function() { busy = true; }).on('shiny:idle', function() { busy = false; });
      } else if (++n > 200) clearInterval(iv);
    }, 50);
  })();

  // ---- the splash markup ----
  var MARKUP =
    '<canvas id="bbs-globe" aria-hidden="true"></canvas>' +
    '<canvas id="bbs-bytes" aria-hidden="true"></canvas>' +
    '<div id="bbs-hero" aria-hidden="true"><img alt=""><span class="bbs-sheen"></span></div>' +
    '<div class="bbs-ui">' +
      '<div class="bbs-top">' +
        '<div class="bbs-brand"><img id="bbs-brandimg" alt="ByteBridge"></div>' +
        '<div class="bbs-topr">' +
          '<span class="bbs-uchip bbs-rv" style="--d:.9" hidden><i class="bbs-av" aria-hidden="true"></i><span class="bbs-un"></span></span>' +
          '<button id="bbs-skip" class="bbs-skip" type="button">Skip intro</button>' +
        '</div>' +
      '</div>' +
      '<div class="bbs-copy" id="bbs-copy">' +
        '<p class="bbs-greet bbs-rv" style="--d:.2"></p>' +
        '<p class="bbs-eyebrow bbs-rv" style="--d:.35"><i></i>Current and upcoming capacity</p>' +
        '<h1 class="bbs-ttl" aria-label="Data Center Capacity">' +
          '<span class="bbs-ln bbs-l1" data-t="Data Center" data-b=".5" aria-hidden="true"></span>' +
          '<span class="bbs-ln bbs-l2" data-t="Capacity" data-b=".85" aria-hidden="true"></span>' +
        '</h1>' +
        '<p class="bbs-sub bbs-rv" style="--d:1.45">Every site, operator and quarter in one place, across four regions.</p>' +
        '<ul class="bbs-legend bbs-rv" style="--d:1.6" aria-label="Regions">' +
          '<li><i class="bbs-dot" style="background:var(--c-amer)"></i>AMER</li>' +
          '<li><i class="bbs-dot" style="background:var(--c-latam)"></i>LATAM</li>' +
          '<li><i class="bbs-dot" style="background:var(--c-emea)"></i>EMEA</li>' +
          '<li><i class="bbs-dot" style="background:var(--c-apac)"></i>APAC</li>' +
        '</ul>' +
        '<div class="bbs-stats">' +
          '<div class="bbs-st bbs-rv" style="--d:1.8"><span class="bbs-v" data-count="sites">0</span><span class="bbs-l">Sites</span></div>' +
          '<div class="bbs-st bbs-rv" style="--d:1.92"><span class="bbs-v" data-count="operators">0</span><span class="bbs-l">Operators</span></div>' +
          '<div class="bbs-st bbs-rv" style="--d:2.04"><span class="bbs-v" data-count="markets">0</span><span class="bbs-l">Markets</span></div>' +
          '<div class="bbs-st bbs-rv" style="--d:2.16"><span class="bbs-v" data-count="mw">0</span><span class="bbs-l">MW upcoming</span></div>' +
        '</div>' +
        '<button id="bbs-enter" class="bbs-cta bbs-rv" style="--d:3" type="button"><i class="bbs-prog"></i>' +
          '<span class="bbs-ldr" aria-hidden="true"><i style="--i:0"></i><i style="--i:1"></i><i style="--i:2"></i><i style="--i:3"></i></span>' +
          '<span>Enter dashboard</span><span class="bbs-arr" aria-hidden="true">&rarr;</span></button>' +
      '</div>' +
    '</div>';

  // ---- rough continent outlines -> dotted land (lon, lat) ----
  var LAND = [
    [[-168,66],[-140,70],[-120,72],[-95,72],[-80,68],[-62,60],[-56,52],[-66,45],[-70,42],[-76,35],[-81,30],[-80,25],[-84,29],[-90,29],[-97,26],[-97,21],[-92,18],[-88,21],[-87,15],[-83,9],[-78,8],[-84,9],[-92,14],[-105,20],[-110,24],[-115,30],[-117,33],[-124,40],[-124,48],[-130,54],[-140,60],[-152,59],[-165,55],[-165,62]],
    [[-55,60],[-45,60],[-20,70],[-20,82],[-60,82],[-72,78],[-55,70]],
    [[-78,8],[-72,12],[-62,10],[-52,5],[-50,0],[-35,-5],[-38,-14],[-41,-22],[-48,-26],[-54,-34],[-58,-39],[-65,-42],[-68,-52],[-72,-54],[-74,-45],[-72,-30],[-71,-18],[-77,-12],[-81,-5],[-80,0],[-77,4]],
    [[-10,36],[-9,43],[-2,44],[-4,48],[2,51],[8,54],[10,58],[5,62],[12,66],[20,70],[30,70],[40,66],[40,56],[38,47],[28,41],[24,38],[20,40],[14,38],[12,44],[8,44],[3,42],[-6,36]],
    [[-5,50],[1,51],[2,53],[-3,58],[-6,57],[-5,54]],
    [[-17,21],[-10,30],[-6,36],[10,37],[20,32],[32,31],[34,28],[43,12],[51,12],[40,-3],[40,-15],[35,-25],[27,-34],[18,-34],[12,-17],[9,-1],[8,4],[-8,4],[-15,11],[-17,15]],
    [[40,66],[60,70],[80,73],[110,77],[140,72],[170,70],[180,65],[160,58],[142,54],[135,43],[130,35],[122,30],[121,24],[110,20],[106,10],[100,13],[103,1],[98,8],[94,17],[88,22],[80,15],[77,8],[72,20],[68,24],[58,25],[56,26],[50,30],[48,29],[52,24],[56,24],[60,22],[52,16],[43,13],[39,22],[35,30],[36,36],[28,41],[40,56]],
    [[130,32],[135,35],[140,41],[142,45],[144,43],[141,36],[135,33]],
    [[114,-22],[122,-18],[130,-12],[137,-12],[142,-11],[146,-19],[153,-26],[150,-37],[141,-38],[135,-34],[124,-34],[115,-34]],
    [[-80,63],[-65,62],[-62,66],[-70,71],[-80,73],[-90,70],[-85,66]],
    [[-85,22],[-80,23],[-74,20],[-78,20]],
    [[-24,65],[-18,66],[-14,65],[-18,63.5],[-22,63.8]],
    [[-10,52],[-6,52],[-6,55],[-9,54.5]],
    [[44,-25],[47,-25],[50,-15],[49,-12],[44,-17]],
    [[95,5],[98,4],[104,-2],[106,-6],[101,-3],[97,1]],
    [[109,2],[112,4],[117,7],[119,5],[117,-1],[116,-4],[111,-3],[109,-1]],
    [[105,-6],[114,-7],[114,-8.5],[106,-7.5]],
    [[120,18],[122,18],[124,12],[126,7],[124,7],[120,14]],
    [[173,-35],[178,-38],[175,-41],[173,-39]],
    [[172,-41],[174,-42],[170,-46],[167,-46],[168,-44]]
  ];
  function inPoly(lon, lat, poly) {
    var c = false;
    for (var i = 0, j = poly.length - 1; i < poly.length; j = i++) {
      var xi = poly[i][0], yi = poly[i][1], xj = poly[j][0], yj = poly[j][1];
      if ((yi > lat) !== (yj > lat) && lon < (xj - xi) * (lat - yi) / (yj - yi) + xi) c = !c;
    }
    return c;
  }
  function ll2v(lat, lon) { var p = lat * D2R, l = lon * D2R; return [Math.cos(p) * Math.sin(l), Math.sin(p), Math.cos(p) * Math.cos(l)]; }

  // Land dots, hubs, arcs: built the first time the splash is built
  var lx = [], ly = [], lz = [], llat = [], lr = [], NL = 0, LUT = [], HUBS = [], ARCS = [], SITES = [];
  var RCOL = { AMER: '#2878fd', LATAM: '#fd4135', EMEA: '#11ad47', APAC: '#fdbe02' };
  var FOCUS = { name: 'N. Virginia', lat: 39.0, lon: -77.5, i: 3 };   // the camera flies here when you press Enter
  function buildWorld() {
    for (var lat = -58; lat <= 80; lat += 2.1) {
      var dl = 2.1 / Math.max(Math.cos(lat * D2R), .25);
      for (var lon = -180; lon < 180; lon += dl) {
        if (LAND.some(function(p) { return inPoly(lon, lat, p); })) {
          var v = ll2v(lat, lon); lx.push(v[0]); ly.push(v[1]); lz.push(v[2]); llat.push(lat); lr.push(Math.random());
        }
      }
    }
    NL = lx.length;
    // brightness ramp: navy at the rim -> pale blue at the centre
    LUT = Array.apply(null, Array(16)).map(function(_, i) {
      var f = i / 15, a = [42, 86, 200], b = [207, 234, 255];
      return 'rgb(' + a.map(function(x, k) { return Math.round(x + (b[k] - x) * f); }).join(',') + ')';
    });
    var REGION = { 'Portland': 'AMER', 'Phoenix': 'AMER', 'Dallas': 'AMER', 'N. Virginia': 'AMER', 'Toronto': 'AMER', 'Quer\u00e9taro': 'LATAM', 'S\u00e3o Paulo': 'LATAM',
      'London': 'EMEA', 'Frankfurt': 'EMEA', 'Mumbai': 'APAC', 'Singapore': 'APAC', 'Tokyo': 'APAC', 'Sydney': 'APAC' };
    // name, lat, lon, label dx, label dy (dx 0 = no label)
    HUBS = [
      ['Portland',45.5,-122.7,-1,-1],['Phoenix',33.4,-112.0,-1,1],['Dallas',32.8,-96.8,1,1],['N. Virginia',39.0,-77.5,1,-1],
      ['Toronto',43.7,-79.4,0,0],['Quer\u00e9taro',20.6,-100.4,-1,1],['S\u00e3o Paulo',-23.5,-46.6,1,1],['London',51.5,-0.1,-1,-1],
      ['Frankfurt',50.1,8.7,1,1],['Mumbai',19.1,72.9,1,1],['Singapore',1.35,103.8,1,1],['Tokyo',35.7,139.7,1,-1],['Sydney',-33.9,151.2,1,1]
    ].map(function(h) { return { name: h[0], v: ll2v(h[1], h[2]), dx: h[3], dy: h[4], r: REGION[h[0]] }; });
    var LINKS = [[1,2],[2,3],[0,1],[3,4],[3,7],[7,8],[8,9],[9,10],[10,11],[11,12],[10,12],[2,5],[5,6],[3,6],[0,11],[4,7]];
    ARCS = LINKS.map(function(l) {
      var A = HUBS[l[0]].v, B = HUBS[l[1]].v, N = 48;
      var om = Math.acos(clamp(A[0] * B[0] + A[1] * B[1] + A[2] * B[2], -1, 1)), so = Math.sin(om), pts = [];
      for (var k = 0; k <= N; k++) {
        var t = k / N, s1 = Math.sin((1 - t) * om) / so, s2 = Math.sin(t * om) / so, r = 1 + (0.04 + 0.28 * om / Math.PI) * Math.sin(Math.PI * t);
        pts.push([(A[0] * s1 + B[0] * s2) * r, (A[1] * s1 + B[1] * s2) * r, (A[2] * s1 + B[2] * s2) * r]);
      }
      pts.col = RCOL[HUBS[l[0]].r];
      return pts;
    });
    // decorative dots around the focus market (not real sites: the globe is an illustration)
    SITES = Array.apply(null, Array(18)).map(function(_, i) {
      var a = Math.sin(i * 91.7) * 1e4, b = Math.sin(i * 47.3 + 5) * 1e4;
      return ll2v(FOCUS.lat + ((a - Math.floor(a)) - .5) * 2.2, FOCUS.lon + ((b - Math.floor(b)) - .5) * 3.2);
    });
  }

  // ---- layout and state ----
  var W = 0, H = 0, dpr = 1, cx = 0, cy = 0, baseR = 200;
  var t0 = 0, raf = 0, exitAt = 0, state = 'idle', tI0 = 0, mainStarted = false, introActive = false;
  var FX = [], fxOn = false, fxStarted = false, camFrom = null, exitQuick = false;
  var TB = 1.1;                                      // seconds after Enter when the globe bursts into bytes
  var dragLon = 0, dragLat = 0, dragging = false, lastX = 0, lastY = 0;
  var finished = false;

  function layout() {
    dpr = Math.min(2, window.devicePixelRatio || 1);
    W = splash.clientWidth; H = splash.clientHeight;
    cv.width = Math.round(W * dpr); cv.height = Math.round(H * dpr);
    bcv.width = cv.width; bcv.height = cv.height; fxc.width = cv.width; fxc.height = cv.height;
    layoutIntro();
    if (W >= 980) { cx = W * .69; cy = H * .52; baseR = Math.min(H * .40, W * .24); }
    else {
      var top = 64, bottom = copy.offsetTop - 6, avail = Math.max(120, bottom - top);
      baseR = Math.min(W * .44, avail / 2 * .98); cx = W / 2; cy = top + avail / 2;
    }
  }

  // ---- globe renderer ----
  function drawGlobe(now) {
    var t = (now - t0) / 1000 * speed;
    var te = state === 'exit' ? (now - exitAt) / 1000 * speed : 0;           // seconds since Enter
    var fly = exitQuick ? 0 : eo(te / 1.1);                                  // 0 -> 1: the camera glides to the focus market
    var burst = !exitQuick && state === 'exit' && te >= TB;                  // the globe turns into bytes
    ctx.setTransform(1, 0, 0, 1, 0, 0); ctx.clearRect(0, 0, cv.width, cv.height);
    var lonA = (RM ? -100 : -150 + 50 * (1 - Math.exp(-t)) + 7 * t) + dragLon, latA = 18 + dragLat;
    if (state === 'exit') {
      if (!camFrom) camFrom = { lon: lonA, lat: latA };
      var lonT = FOCUS.lon + 360 * Math.round((camFrom.lon - FOCUS.lon) / 360);
      lonA = camFrom.lon + (lonT - camFrom.lon) * fly; latA = camFrom.lat + (FOCUS.lat - 3 - camFrom.lat) * fly;
    }
    var th = lonA * D2R, ph = latA * D2R;
    var ct = Math.cos(th), st = Math.sin(th), cp = Math.cos(ph), sp = Math.sin(ph);
    var sc = (0.86 + 0.14 * eo(t / 1.4)) * (1 + 1.6 * fly);
    var R = baseR * sc * dpr, X = (cx + (W / 2 - cx) * fly) * dpr, Y = (cy + (H / 2 - cy) * fly) * dpr;
    var alpha = eo(t / 0.9) * (1 - clamp(exitQuick ? te / .5 : (te - TB) / .3));
    ctx.globalAlpha = alpha;
    if (burst && !fxStarted) startBurst(ct, st, cp, sp, X, Y, R);

    var g = ctx.createRadialGradient(X, Y, R * .9, X, Y, R * 1.75);
    g.addColorStop(0, 'rgba(62,134,255,.30)'); g.addColorStop(1, 'rgba(62,134,255,0)');
    ctx.fillStyle = g; ctx.fillRect(0, 0, cv.width, cv.height);

    var rx = R * 1.38, ry = R * .36, rot = -0.32, ang = (t * 0.55) % TAU;
    var satFront = Math.sin(ang) > 0;
    function sat() {
      var ex = rx * Math.cos(ang), ey = ry * Math.sin(ang);
      ctx.fillStyle = '#cfeaff'; ctx.shadowColor = '#8fd3ff'; ctx.shadowBlur = 10 * dpr;
      ctx.beginPath(); ctx.arc(X + ex * Math.cos(rot) - ey * Math.sin(rot), Y + ex * Math.sin(rot) + ey * Math.cos(rot), 2.4 * dpr, 0, TAU); ctx.fill();
      ctx.shadowBlur = 0;
    }
    ctx.lineWidth = dpr; ctx.strokeStyle = 'rgba(143,211,255,.22)';
    ctx.beginPath(); ctx.ellipse(X, Y, rx, ry, rot, Math.PI, TAU); ctx.stroke();
    if (!satFront) sat();

    ctx.beginPath(); ctx.arc(X, Y, R, 0, TAU);
    g = ctx.createRadialGradient(X - R * .3, Y - R * .35, R * .1, X, Y, R);
    g.addColorStop(0, '#12306b'); g.addColorStop(.7, '#08153a'); g.addColorStop(1, '#040c24');
    ctx.fillStyle = g; ctx.fill();
    ctx.lineWidth = 1.2 * dpr; ctx.strokeStyle = 'rgba(143,211,255,.45)'; ctx.stroke();

    // land dots: random reveal plus a latitude scan line
    var P = eo((t - .3) / 1.6), sweep = 80 - clamp((t - .4) / 1.8) * 150;
    var dotK = Math.max(.7, Math.min(1.4, baseR / 300)) * sc * dpr;
    for (var i = 0; i < NL && !burst; i++) {
      var a0 = (P - lr[i] * .8) * 5; if (a0 <= 0) continue;
      var x1 = lx[i] * ct - lz[i] * st, z1 = lx[i] * st + lz[i] * ct;
      var y2 = ly[i] * cp - z1 * sp, z2 = ly[i] * sp + z1 * cp;
      if (z2 <= .02) continue;
      var d = (llat[i] - sweep) / 7, boost = Math.exp(-d * d);
      var br = Math.min(1, .2 + .8 * Math.pow(z2, .7) + boost * .7);
      ctx.globalAlpha = alpha * Math.min(1, a0) * br;
      ctx.fillStyle = boost > .25 ? '#e6f6ff' : LUT[Math.floor(z2 * 15)];
      ctx.beginPath(); ctx.arc(X + R * x1, Y - R * y2, (.7 + .9 * z2 + boost * .8) * dotK, 0, TAU); ctx.fill();
    }

    // arcs: grow in, then carry packets of light
    ctx.lineCap = 'round'; ctx.lineJoin = 'round';
    ARCS.forEach(function(A, j) {
      var p = clamp((t - 1.0 - j * .11) / 1.1); if (p <= 0) return;
      var N = A.length - 1, upto = Math.floor(p * N);
      function sp2(k) {
        var q = A[k], x1 = q[0] * ct - q[2] * st, z1 = q[0] * st + q[2] * ct, y2 = q[1] * cp - z1 * sp, z2 = q[1] * sp + z1 * cp;
        return [X + R * x1, Y - R * y2, z2 > 0 || x1 * x1 + y2 * y2 > 1];
      }
      [[3.2, .12], [1.1, .6]].forEach(function(s) {
        ctx.beginPath(); var pen = false;
        for (var k = 0; k <= upto; k++) {
          var q = sp2(k);
          if (q[2]) { if (!pen) { ctx.moveTo(q[0], q[1]); pen = true; } else ctx.lineTo(q[0], q[1]); } else pen = false;
        }
        ctx.lineWidth = s[0] * dpr; ctx.globalAlpha = alpha * s[1]; ctx.strokeStyle = 'rgb(143,211,255)'; ctx.stroke();
      });
      function glow(k, r, a) {
        var q = sp2(Math.min(N, Math.max(0, k))); if (!q[2]) return;
        ctx.globalAlpha = alpha * a; ctx.fillStyle = '#fff'; ctx.shadowColor = A.col; ctx.shadowBlur = 14 * dpr;
        ctx.beginPath(); ctx.arc(q[0], q[1], r * dpr, 0, TAU); ctx.fill(); ctx.shadowBlur = 0;
      }
      if (p < 1) glow(upto, 2.4, 1);
      else { var u = ((t * .22 + j * .173) % 1) * N; glow(Math.floor(u), 2.2, 1); glow(Math.floor(u) - 2, 1.5, .5); glow(Math.floor(u) - 4, 1, .25); }
    });

    // hubs
    var labels = [], focusLabel = null;
    HUBS.forEach(function(h, i) {
      var hubA = clamp((t - .9 - i * .08) / .5); if (hubA <= 0) return;
      var vx = h.v[0], vy = h.v[1], vz = h.v[2], x1 = vx * ct - vz * st, z1 = vx * st + vz * ct, y2 = vy * cp - z1 * sp, z2 = vy * sp + z1 * cp;
      if (z2 <= .03) return;
      var sx = X + R * x1, sy = Y - R * y2, base = dotK / dpr;
      for (var m = 0; m < 2; m++) {
        var ph2 = (t * .8 + i * .37 + m * .5) % 1;
        ctx.globalAlpha = alpha * hubA * (1 - ph2) * .7 * z2; ctx.strokeStyle = RCOL[h.r]; ctx.lineWidth = 1.2 * dpr;
        ctx.beginPath(); ctx.arc(sx, sy, (4 + 20 * ph2) * base * dpr, 0, TAU); ctx.stroke();
      }
      ctx.globalAlpha = alpha * hubA; ctx.fillStyle = RCOL[h.r]; ctx.shadowColor = RCOL[h.r]; ctx.shadowBlur = 18 * dpr;
      ctx.beginPath(); ctx.arc(sx, sy, 3.6 * base * dpr, 0, TAU); ctx.fill(); ctx.shadowBlur = 0;
      ctx.fillStyle = '#fff'; ctx.beginPath(); ctx.arc(sx, sy, 1.4 * base * dpr, 0, TAU); ctx.fill();
      if (i === FOCUS.i && fly > .25) {                // flying in: sites light up around the market
        SITES.forEach(function(v, k) {
          var x1s = v[0] * ct - v[2] * st, z1s = v[0] * st + v[2] * ct, y2s = v[1] * cp - z1s * sp, z2s = v[1] * sp + z1s * cp;
          if (z2s <= .03) return;
          ctx.globalAlpha = alpha * clamp((fly - .3 - k * .015) * 4); ctx.fillStyle = '#fff'; ctx.shadowColor = RCOL.AMER; ctx.shadowBlur = 10 * dpr;
          ctx.beginPath(); ctx.arc(X + R * x1s, Y - R * y2s, 1.7 * base * dpr, 0, TAU); ctx.fill(); ctx.shadowBlur = 0;
        });
        var rr = (te * .8) % 1;
        ctx.globalAlpha = alpha * clamp((fly - .3) * 3) * (1 - rr); ctx.strokeStyle = RCOL.AMER; ctx.lineWidth = 1.5 * dpr;
        ctx.beginPath(); ctx.arc(sx, sy, (10 + 70 * rr) * base * dpr, 0, TAU); ctx.stroke();
        focusLabel = [sx, sy, alpha * clamp((fly - .55) * 3)];
      }
      if (h.dx && z2 > .4 && t > 2) labels.push([h, sx, sy, alpha * hubA * clamp((z2 - .4) / .25) * clamp((t - 2) / .6) * (1 - clamp(fly * (i === FOCUS.i ? 5 : 1)))]);
    });
    ctx.font = '500 ' + (11 * dpr) + 'px ui-monospace, "SF Mono", Menlo, monospace'; ctx.textBaseline = 'middle';
    labels.forEach(function(l) {
      var h = l[0], sx = l[1], sy = l[2];
      ctx.globalAlpha = l[3]; ctx.textAlign = h.dx > 0 ? 'left' : 'right';
      var tx = sx + h.dx * 10 * dpr, ty = sy + h.dy * 9 * dpr;
      ctx.fillStyle = 'rgba(4,9,20,.85)'; ctx.fillText(h.name, tx + dpr * .7, ty + dpr * .7);
      ctx.fillStyle = '#e8f0ff'; ctx.fillText(h.name, tx, ty);
    });
    if (focusLabel) {                                  // the market's name, large, on a leader line
      var fx0 = focusLabel[0], fy0 = focusLabel[1];
      ctx.globalAlpha = focusLabel[2]; ctx.strokeStyle = 'rgba(232,240,255,.7)'; ctx.lineWidth = dpr;
      ctx.beginPath(); ctx.moveTo(fx0, fy0 - 10 * dpr); ctx.lineTo(fx0, fy0 - 44 * dpr); ctx.stroke();
      ctx.font = '600 ' + (17 * dpr) + 'px Sora, system-ui, sans-serif'; ctx.textAlign = 'center'; ctx.textBaseline = 'bottom';
      ctx.fillStyle = 'rgba(4,9,20,.85)'; ctx.fillText(FOCUS.name, fx0 + dpr, fy0 - 48 * dpr + dpr);
      ctx.fillStyle = '#e8f0ff'; ctx.fillText(FOCUS.name, fx0, fy0 - 48 * dpr);
      ctx.textBaseline = 'middle';
    }

    ctx.globalAlpha = alpha; ctx.lineWidth = dpr; ctx.strokeStyle = 'rgba(143,211,255,.3)';
    ctx.beginPath(); ctx.ellipse(X, Y, rx, ry, rot, 0, Math.PI); ctx.stroke();
    if (satFront) sat();
    ctx.globalAlpha = 1;
  }

  // ---- byte intro: the logo is sampled into small squares that fly in from across the screen and snap together ----
  var BSTEP = 5;                                     // logo pixels per byte
  var BYTES = [], DECOY = [], logoRect = { x: 0, y: 0, w: 400, h: 113 }, logoReady = false, waiting = null, logoImg = null;
  var BRAND = ['#fd4135', '#fdbe02', '#11ad47', '#2878fd'];

  function buildBytes() {
    var iw = logoImg.naturalWidth, ih = logoImg.naturalHeight;
    var oc = document.createElement('canvas'); oc.width = iw; oc.height = ih;
    var c = oc.getContext('2d', { willReadFrequently: true }); c.drawImage(logoImg, 0, 0);
    var d; try { d = c.getImageData(0, 0, iw, ih).data; } catch (e) { return; }
    BYTES = [];
    for (var y = 0; y + BSTEP <= ih; y += BSTEP) for (var x = 0; x + BSTEP <= iw; x += BSTEP) {
      var r = 0, g = 0, b = 0, a = 0;
      for (var yy = 0; yy < BSTEP; yy++) for (var xx = 0; xx < BSTEP; xx++) {
        var i = ((y + yy) * iw + x + xx) * 4, al = d[i + 3];
        a += al; r += d[i] * al; g += d[i + 1] * al; b += d[i + 2] * al;
      }
      if (a < BSTEP * BSTEP * 255 * .45) continue;
      var nx = (x + BSTEP / 2) / iw;
      BYTES.push({ nx: nx, ny: (y + BSTEP / 2) / ih, col: 'rgb(' + Math.round(r / a) + ',' + Math.round(g / a) + ',' + Math.round(b / a) + ')',
        rx: Math.random(), ry: Math.random(), dl: .25 + nx * .95 + Math.random() * .3, cu: (Math.random() - .5) * 140, sx: 0, sy: 0 });
    }
    DECOY = Array.apply(null, Array(360)).map(function() { return { rx: Math.random(), ry: Math.random(), col: BRAND[(Math.random() * 4) | 0], ph: Math.random() * 6.28 }; });
  }

  function layoutIntro() {
    var ratio = logoImg && logoImg.naturalWidth ? logoImg.naturalHeight / logoImg.naturalWidth : 597 / 2104;
    var wd = W >= 820 ? Math.min(W * .5, 640) : Math.min(W * .74, 520), ht = wd * ratio;
    logoRect = { x: (W - wd) / 2, y: (H - ht) / 2, w: wd, h: ht };
    hero.style.setProperty('--hw', wd + 'px');
    if (!hero.dataset.moved) { hero.style.left = logoRect.x + 'px'; hero.style.top = logoRect.y + 'px'; }
    var cell = Math.max(2, BSTEP * wd / ((logoImg && logoImg.naturalWidth) || 800));
    BYTES.forEach(function(p) { p.sx = Math.floor(p.rx * W / cell) * cell; p.sy = Math.floor(p.ry * H / cell) * cell; });
  }

  function drawBytes(ti) {
    var c = bctx; c.setTransform(dpr, 0, 0, dpr, 0, 0); c.clearRect(0, 0, W, H);
    var cell = Math.max(2, BSTEP * logoRect.w / ((logoImg && logoImg.naturalWidth) || 800));
    var fade = clamp((ti - 2.5) / .5);                 // the bytes hand over to the crisp logo
    var dk = clamp(ti / 2.3), p, i;
    if (dk < 1) for (i = 0; i < DECOY.length; i++) {   // stray bytes drifting toward the centre, then gone
      p = DECOY[i];
      var x = p.rx * W + (W / 2 - p.rx * W) * .7 * dk * dk, y = p.ry * H + (H / 2 - p.ry * H) * .7 * dk * dk;
      c.globalAlpha = (1 - dk) * (.12 + .22 * Math.abs(Math.sin(ti * 3 + p.ph))) * clamp(ti / .4);
      c.fillStyle = p.col; c.fillRect(Math.round(x / cell) * cell, Math.round(y / cell) * cell, cell * .8, cell * .8);
    }
    if (fade >= 1) { c.globalAlpha = 1; return; }
    var sz = cell * .86;
    for (i = 0; i < BYTES.length; i++) {
      p = BYTES[i];
      var q = clamp((ti - p.dl) / 1.15), e = easeIO(q);
      var tx = logoRect.x + p.nx * logoRect.w, ty = logoRect.y + p.ny * logoRect.h;
      var dx = tx - p.sx, dy = ty - p.sy, L = Math.hypot(dx, dy) || 1, sw = Math.sin(Math.PI * e) * p.cu;
      var px = p.sx + dx * e - dy / L * sw, py = p.sy + dy * e + dx / L * sw, s = sz * (1 + .7 * Math.sin(Math.PI * e));
      c.globalAlpha = clamp((ti - .05 - p.rx * .5) / .35) * (1 - fade) * (.55 + .45 * q);
      c.fillStyle = p.col; c.fillRect(px - s / 2, py - s / 2, s, s);
    }
    c.globalAlpha = 1;
  }

  // ---- exit: the globe bursts into bytes that fly into the real dashboard's cards ----
  var SKY = [143, 211, 255], AZ = [62, 134, 255], DEEP = [26, 63, 160];
  function mix(a, b, t) { return 'rgb(' + a.map(function(x, k) { return Math.round(x + (b[k] - x) * t); }).join(',') + ')'; }

  // Where the bytes land: the visible cards of the real page (measured now, so it fits any screen and tab)
  function collectTargets() {
    var T = [], vh = innerHeight, vw = innerWidth;
    document.querySelectorAll('.kpi, .card, .bslib-sidebar-layout > .sidebar').forEach(function(el) {
      var r = el.getBoundingClientRect();
      if (r.width < 40 || r.height < 24 || r.bottom < 0 || r.top > vh || r.right < 0 || r.left > vw) return;
      if (el.closest && el.closest('#bb-splash')) return;
      var x = Math.max(0, r.left), y = Math.max(0, r.top), w = Math.min(vw, r.right) - x, h = Math.min(vh, r.bottom) - y;
      if (w > 2 && h > 2) T.push({ x: x, y: y, w: w, h: h, wt: w * h });
    });
    if (!T.length) T.push({ x: vw * .2, y: vh * .2, w: vw * .6, h: vh * .5, wt: 1 });
    var s = 0; T.forEach(function(t) { s += t.wt; t.cum = s; });
    return T;
  }

  function startBurst(ct, st, cp, sp, X, Y, R) {
    fxStarted = true; fxOn = true; FX = [];
    var T = collectTargets(), tot = T[T.length - 1].cum;
    function mk(sx, sy, c0, a) {
      var r = Math.random() * tot, g = T[0];
      for (var k = 0; k < T.length; k++) { g = T[k]; if (r <= g.cum) break; }
      var tx = g.x + Math.random() * g.w, ty = g.y + Math.random() * g.h, u = Math.random();
      FX.push({ sx: sx, sy: sy, tx: tx, ty: ty, c0: c0, c1: u < .5 ? mix(SKY, AZ, u * 2) : mix(AZ, DEEP, (u - .5) * 2), a: a * .7,
        s: 3 + Math.random() * 2, cu: (Math.random() - .5) * 160, dl: Math.random() * .45 + Math.hypot(tx - sx, ty - sy) * .00035 });
    }
    for (var i = 0; i < NL; i++) {                     // every visible land dot becomes a byte
      var x1 = lx[i] * ct - lz[i] * st, z1 = lx[i] * st + lz[i] * ct, y2 = ly[i] * cp - z1 * sp, z2 = ly[i] * sp + z1 * cp;
      if (z2 <= .05) continue;
      var sx = (X + R * x1) / dpr, sy = (Y - R * y2) / dpr;
      if (sx < -10 || sx > W + 10 || sy < -10 || sy > H + 10) continue;
      mk(sx, sy, LUT[Math.floor(z2 * 15)], 1);
    }
    for (var j = 0; j < 1100; j++) mk(Math.random() * W, Math.random() * H, 'rgb(143,211,255)', .8);   // the rest of the screen dissolves too
  }

  function drawFx(te) {
    var c = fxx; c.setTransform(dpr, 0, 0, dpr, 0, 0); c.clearRect(0, 0, W, H);
    var tf = te - TB, out = clamp((te - 2.65) / .5);
    if (out >= 1) return;
    for (var i = 0; i < FX.length; i++) {
      var p = FX[i], q = clamp((tf - p.dl) / 1.0), e = easeIO(q);
      var dx = p.tx - p.sx, dy = p.ty - p.sy, L = Math.hypot(dx, dy) || 1, sw = Math.sin(Math.PI * e) * p.cu;
      var x = p.sx + dx * e - dy / L * sw, y = p.sy + dy * e + dx / L * sw, s = p.s * (1 + .6 * Math.sin(Math.PI * e));
      c.globalAlpha = (1 - out) * p.a * (q < 1 ? .85 : 1);
      c.fillStyle = q < .6 ? p.c0 : p.c1;              // flying bytes are pale; they take a blue as they land
      c.fillRect(x - s / 2, y - s / 2, s, s);
    }
    c.globalAlpha = 1;
  }

  function frame(now) {
    raf = requestAnimationFrame(frame);
    if (introActive) {
      var ti = (now - tI0) / 1000 * speed;
      drawBytes(ti);
      hero.style.opacity = String(clamp((ti - 2.55) / .45));
    }
    if (mainStarted) drawGlobe(now);
    else { ctx.setTransform(1, 0, 0, 1, 0, 0); ctx.clearRect(0, 0, cv.width, cv.height); }
    if (fxOn) drawFx((now - exitAt) / 1000 * speed);
  }

  // ---- timeline ----
  function startMain() {                               // headline, globe, stats: everything after the logo moment
    splash.classList.add('bbs-go'); t0 = performance.now(); mainStarted = true;
    splash.querySelectorAll('[data-count]').forEach(function(el, i) { count(el, el.getAttribute('data-count'), (1800 + i * 120) / speed, 1500 / speed); });
    if (RM) later(requestEnter, 2200);                 // reduced motion: no loader to wait for, so continue after a moment
  }

  function moveLogo() {                                // the big logo glides into the top-left slot
    var tr = brandImg.getBoundingClientRect(), hr = hero.getBoundingClientRect();
    hero.dataset.moved = '1';
    hero.style.transition = 'transform ' + (.95 / speed) + 's cubic-bezier(.65,0,.25,1)';
    hero.style.transform = 'translate(' + (tr.left - hr.left) + 'px,' + (tr.top - hr.top) + 'px) scale(' + (tr.width / hr.width) + ')';
  }

  function play() {
    runId++; clearTimers(); state = 'intro';
    layout();
    raf = requestAnimationFrame(frame);
    splash.classList.add('bbs-started');
    var id = runId;
    function begin() {
      if (id !== runId) return;
      if (RM || !BYTES.length) { hero.hidden = true; splash.classList.add('bbs-landed'); startMain(); return; }   // no motion, or no pixel access
      layoutIntro(); tI0 = performance.now(); introActive = true;
      later(function() { hero.classList.add('bbs-shine'); }, 2800 / speed);
      later(moveLogo, 3500 / speed);
      later(startMain, 3650 / speed);
      later(function() { hero.hidden = true; splash.classList.add('bbs-landed'); introActive = false; bctx.clearRect(0, 0, W, H); }, 4550 / speed);
    }
    if (logoReady) begin(); else waiting = begin;
  }

  // The dashboard behind the splash: numbered so the cards rise one after another
  function revealApp() {
    var i = 0;
    document.querySelectorAll('.kpi, .card').forEach(function(el) { var r = el.getBoundingClientRect(); if (r.height > 10 && r.top < innerHeight) el.style.setProperty('--bbs-i', i++); });
    root.classList.add('bb-rise');
  }

  function finish() {
    if (finished) return; finished = true; clearTimers(); state = 'done';
    cancelAnimationFrame(raf); fxOn = false;
    root.classList.remove('bb-splash-on', 'bb-reveal', 'bb-rise');
    document.querySelectorAll('.kpi, .card').forEach(function(el) { el.style.removeProperty('--bbs-i'); });
    if (splash && splash.parentNode) splash.parentNode.removeChild(splash);
    if (fxc && fxc.parentNode) fxc.parentNode.removeChild(fxc);
    try { window.dispatchEvent(new Event('resize')); } catch (e) {}   // maps and tables re-measure now that the page is visible again
  }

  // Enter: fly to a market (1.1 s), burst into bytes, bytes build the dashboard (about 3.2 s in all).
  // Pressing it before the globe is up, or with reduced motion, just crossfades.
  function enter(forceQuick) {
    if (state !== 'intro') return;
    var quick = !!forceQuick || RM || !mainStarted || (performance.now() - t0) / 1000 * speed < 2.2;
    exitQuick = quick; state = 'exit'; exitAt = performance.now(); clearTimers();
    fxStarted = false; fxOn = false; camFrom = null; FX = [];
    hero.hidden = true; introActive = false; bctx.clearRect(0, 0, W, H);
    splash.classList.add('bbs-exit');
    if (quick) {
      root.classList.add('bb-reveal'); splash.classList.add('bbs-fade');
      later(revealApp, 150); later(finish, 1000);
      return;
    }
    later(function() { root.classList.add('bb-reveal'); splash.classList.add('bbs-fade'); }, TB * 1000 / speed);
    later(revealApp, 1500 / speed);
    later(finish, 3300 / speed);
  }

  // Esc during the exit: jump straight to the dashboard
  function skipExit() {
    if (state !== 'exit') return;
    clearTimers(); root.classList.add('bb-reveal'); finish();
  }

  // Ask to go in. Waits for the sign-in to finish and the app to be ready; if that never happens
  // (a failed sign-in, say) the splash steps aside so the sign-in message underneath can be read.
  var want = false, wantQuick = false, askedAt = 0;
  function requestEnter(quick) {
    if (state === 'exit' || state === 'done') return;
    if (quick) wantQuick = true;
    if (want) return;
    want = true; askedAt = performance.now();
    (function poll() {
      if (state === 'exit' || state === 'done' || finished) return;
      var waited = performance.now() - askedAt;
      if (appReady() || waited > 6000 && coverGone()) { enter(wantQuick); }
      else if (waited > 9000) { state = 'exit'; exitQuick = true; root.classList.add('bb-reveal'); finish(); }
      else setTimeout(poll, 120);
    })();
  }

  // ---- build ----
  function build() {
    splash = document.createElement('div');
    splash.id = 'bb-splash'; splash.setAttribute('role', 'presentation');
    splash.innerHTML = MARKUP;
    document.body.insertBefore(splash, document.body.firstChild);
    fxc = document.createElement('canvas'); fxc.id = 'bb-fx'; fxc.setAttribute('aria-hidden', 'true'); document.body.appendChild(fxc);
    cv = qs('#bbs-globe', splash); ctx = cv.getContext('2d'); bcv = qs('#bbs-bytes', splash); bctx = bcv.getContext('2d'); fxx = fxc.getContext('2d');
    hero = qs('#bbs-hero', splash); brandImg = qs('#bbs-brandimg', splash); copy = qs('#bbs-copy', splash);
    buildWorld(); applyUser();

    // headline letters
    splash.querySelectorAll('.bbs-ttl .bbs-ln').forEach(function(el) {
      el.style.setProperty('--b', el.getAttribute('data-b'));
      el.getAttribute('data-t').split('').forEach(function(c, i) {
        var s = document.createElement('span');
        if (c === ' ') s.className = 'bbs-sp'; else { s.className = 'bbs-ch'; s.textContent = c; }
        s.style.setProperty('--i', i); el.appendChild(s);
      });
    });

    // controls
    qs('#bbs-skip', splash).addEventListener('click', function() { if (state === 'exit') skipExit(); else requestEnter(true); });
    qs('#bbs-enter', splash).addEventListener('click', function() { requestEnter(false); });
    qs('.bbs-prog', splash).addEventListener('animationend', function() { if (!RM) requestEnter(false); });   // loader full: go in
    document.addEventListener('keydown', function(ev) { if (ev.key === 'Escape') { if (state === 'exit') skipExit(); else requestEnter(true); } });
    cv.addEventListener('pointerdown', function(ev) { if (state !== 'intro' || !mainStarted) return; dragging = true; lastX = ev.clientX; lastY = ev.clientY; try { cv.setPointerCapture(ev.pointerId); } catch (e) {} });
    cv.addEventListener('pointermove', function(ev) {
      if (!dragging) return;
      dragLon -= (ev.clientX - lastX) * .35; dragLat = clamp(dragLat + (ev.clientY - lastY) * .25, -40, 40); lastX = ev.clientX; lastY = ev.clientY;
    });
    ['pointerup', 'pointercancel'].forEach(function(n) { cv.addEventListener(n, function() { dragging = false; }); });
    var rz; window.addEventListener('resize', function() { if (!splash || finished) return; clearTimeout(rz); rz = setTimeout(layout, 120); });

    // the logo: our own trimmed copy first, the header logo as a fallback
    logoImg = new Image();
    var tries = ['bb-intro-logo.png', 'logo-header.png', 'logo.png'], ti = 0;
    function done() { logoReady = true; if (waiting) { var f = waiting; waiting = null; f(); } }
    logoImg.onload = function() {
      logoSrc = logoImg.src;
      qs('img', hero).src = logoSrc; brandImg.src = logoSrc;
      var m = 'url("' + logoSrc + '")';
      var sh = qs('.bbs-sheen', hero); sh.style.webkitMaskImage = m; sh.style.maskImage = m;
      hero.style.aspectRatio = logoImg.naturalWidth + ' / ' + logoImg.naturalHeight;
      try { buildBytes(); } catch (e) { BYTES = []; }
      done();
    };
    logoImg.onerror = function() { ti++; if (ti < tries.length) logoImg.src = tries[ti]; else { BYTES = []; done(); } };
    logoImg.src = tries[0];

    play();
  }

  // Safety net: never leave the page covered if something goes wrong
  setTimeout(function() { if (!finished && splash) { state = 'exit'; root.classList.add('bb-reveal'); finish(); } }, gated ? 60000 : 40000);

  var built = false, mo = null;
  function go() { if (built || !document.body) return; built = true; if (mo) mo.disconnect(); try { build(); } catch (e) { root.classList.remove('bb-splash-on'); if (window.console) console.error('Launch animation failed:', e); } }
  if (document.body) go();
  else {
    if (window.MutationObserver) { mo = new MutationObserver(go); mo.observe(root, { childList: true }); }
    document.addEventListener('DOMContentLoaded', go);
  }
})();
)---"

UX_JS <- r"---(
$(function() {
  // Dropdown lists are attached to the page itself, so the sidebar cannot clip them.
  // Keep an open list glued to its box when the sidebar (or page) scrolls.
  document.addEventListener('scroll', function() {
    document.querySelectorAll('select.selectized').forEach(function(sel) {
      var z = sel.selectize;
      if (z && z.isOpen) z.positionDropdown();
    });
  }, true);

  // Names for screen readers on inputs that have no visible label.
  // (Selectize draws its own text box, called "<id>-selectized".)
  var LABELS = {
    'global_search': 'Search operators, cities, states and countries',
    'ct_filter': 'Search operators in the check-in queue',
    'contact_to': 'Send to: email addresses, separated by commas',
    'capacity_filter_lo': 'Minimum capacity in MW',
    'capacity_filter_hi': 'Maximum capacity in MW',
    'pipeline_mw_filter_lo': 'Minimum MW available',
    'pipeline_mw_filter_hi': 'Maximum MW available',
    'fc_need_lo': 'Minimum MW needed',
    'fc_need_hi': 'Ideal MW needed',
    'operator_filter-selectized': 'Operators',
    'pipeline_state_filter-selectized': 'States',
    'pipeline_country_filter-selectized': 'Countries',
    'ct_operator-selectized': 'Operator to contact'
  };
  function nameInputs() {
    Object.keys(LABELS).forEach(function(id) {
      var el = document.getElementById(id);
      if (el && !el.getAttribute('aria-label')) el.setAttribute('aria-label', LABELS[id]);
    });
  }
  nameInputs();
  $(document).on('shiny:sessioninitialized shiny:connected', function() { setTimeout(nameInputs, 400); });

  // Password dialogs: start with the cursor in the box, and let Enter submit.
  $(document).on('shown.bs.modal', function() {
    $('#refresh_pw, #restore_pw').first().trigger('focus');
  });
  $(document).on('keydown', '#refresh_pw, #restore_pw', function(e) {
    if (e.key !== 'Enter') return;
    e.preventDefault();
    var btn = this.id === 'refresh_pw' ? '#confirm_refresh' : '#confirm_restore';
    $(this).trigger('change');                      // send the typed password first
    setTimeout(function() { $(btn).trigger('click'); }, 60);
  });
});
)---"

# ---------- Upcoming Capacity: region filter tiles ----------
# Regions come from client_region(): US rows use the Region column from
# DC.xlsx ("USA – South West"), everything else rolls up to Canada /
# Latin America / EMEA / APAC. Click a tile to add or remove it;
# Alt/Option-click to show only that region.

REGION_CSS <- r"---(
.rg-head { display: flex; align-items: center; justify-content: space-between; margin: 14px 0 6px; }
.rg-head .sb-section-label { margin: 0; }
.rg-status { font-size: 11.5px; color: var(--ink-3); }
.rg-clear {
  display: inline-flex; align-items: center; gap: 5px; border: 1px solid var(--line-2);
  background: transparent; color: var(--ink-2); font-size: 11.5px; font-weight: 600;
  padding: 2px 9px; border-radius: 999px; cursor: pointer; transition: all .15s ease;
}
.rg-clear:hover { border-color: var(--blue); color: #fff; }
.rg-group {
  display: flex; align-items: center; gap: 7px; margin: 10px 2px 6px;
  font-size: 10.5px; font-weight: 700; letter-spacing: .08em; text-transform: uppercase; color: var(--ink-3);
}
.rg-group::after { content: ""; flex: 1; height: 1px; background: var(--line); }
.rg-group .fa, .rg-group svg { font-size: 10px; opacity: .8; }
.rg-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 6px; }
.rg-tile {
  --rg: #94A3B8;
  position: relative; display: flex; flex-direction: column; gap: 6px; min-width: 0;
  padding: 8px 10px 9px; text-align: left; border-radius: 11px; cursor: pointer;
  border: 1px solid var(--line); background: var(--panel-2); color: var(--ink);
  transition: transform .15s ease, border-color .15s ease, background .15s ease, box-shadow .2s ease, opacity .2s ease;
}
.rg-tile:hover { transform: translateY(-1px); border-color: color-mix(in srgb, var(--rg) 60%, var(--line-2)); }
.rg-tile:active { transform: scale(.98); }
.rg-tile:focus-visible { outline: 2px solid var(--blue-2); outline-offset: 2px; }
.rg-tile.is-on {
  border-color: var(--rg);
  background: color-mix(in srgb, var(--rg) 15%, var(--panel-2));
  box-shadow: 0 0 0 1px color-mix(in srgb, var(--rg) 45%, transparent),
              0 6px 16px color-mix(in srgb, var(--rg) 22%, transparent);
}
.rg-grid.has-sel .rg-tile:not(.is-on) { opacity: .55; }
.rg-grid.has-sel .rg-tile:not(.is-on):hover { opacity: .9; }
.rg-tile.is-empty { opacity: .38 !important; }
.rg-top { display: flex; align-items: center; gap: 7px; min-width: 0; }
.rg-dot { width: 9px; height: 9px; border-radius: 3px; background: var(--rg); flex: none;
  box-shadow: 0 0 0 3px color-mix(in srgb, var(--rg) 20%, transparent); }
.rg-name { flex: 1; min-width: 0; font-size: 12.5px; font-weight: 650; color: #F1F5F9;
  white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.rg-check {
  width: 15px; height: 15px; flex: none; border-radius: 50%; display: inline-flex;
  align-items: center; justify-content: center; font-size: 8px; color: transparent;
  border: 1px solid var(--line-2); transition: all .15s ease;
}
.rg-tile.is-on .rg-check { background: var(--rg); border-color: var(--rg); color: #fff; }
.rg-bar { height: 4px; border-radius: 999px; background: var(--line); overflow: hidden; }
.rg-bar span { display: block; height: 100%; border-radius: 999px; background: var(--rg);
  transition: width .4s cubic-bezier(.2,.8,.2,1); }
.rg-meta { display: flex; justify-content: space-between; gap: 6px; font-size: 11px;
  color: var(--ink-3); font-variant-numeric: tabular-nums; white-space: nowrap; }
.rg-meta b { color: var(--ink-2); font-weight: 650; }
.rg-hint { display: flex; align-items: center; gap: 6px; margin: 8px 2px 0; font-size: 11px; color: var(--ink-3); }
.rg-hint kbd {
  padding: 0 5px; border: 1px solid #334155; border-bottom-width: 2px; border-radius: 4px;
  background: var(--panel); color: var(--ink-2); font: 600 10px/1.5 Inter, system-ui, sans-serif;
}
.rg-hint b { color: var(--ink-2); }

/* ---------- Sidebar: no busy fade or spinner ----------
   Sidebar outputs re-render on every filter change. Shiny's busy
   indicator would fade them and add a spinner (with a min-height),
   which made the sidebar jump when switching US / Global. */
.sidebar .recalculating, .sidebar .recalculating > * {
  opacity: 1 !important; transition: none !important; min-height: 0 !important;
}
.sidebar .recalculating::before, .sidebar .recalculating::after { content: none !important; display: none !important; }

/* ---------- Sidebar rhythm ---------- */
.bslib-sidebar-layout > .sidebar > .sidebar-content { gap: 12px !important; }
.sidebar .sb-section-label {
  font-size: 10.5px; font-weight: 700; letter-spacing: .08em; text-transform: uppercase;
  color: var(--ink-3); margin: 16px 2px 7px;
}

/* ---------- Segmented toggles ----------
   Shiny's inline radios render as label.radio-inline > input + span,
   so style that markup (and the Bootstrap form-check markup, just in case). */
.seg-toggle .form-group, .seg-toggle .shiny-input-container { margin: 0 !important; width: 100% !important; }
.seg-toggle .shiny-options-group {
  display: flex; gap: 2px; padding: 3px; border-radius: 10px;
  background: #080C12; border: 1px solid var(--line-2);
}
.seg-toggle .radio-inline, .seg-toggle .form-check, .seg-toggle .form-check-inline {
  flex: 1; position: relative; margin: 0 !important; padding: 0 !important; min-height: 0;
}
.seg-toggle input[type=radio] {
  position: absolute; opacity: 0; width: 1px; height: 1px; margin: 0; pointer-events: none;
}
.seg-toggle .radio-inline > span, .seg-toggle .form-check-label {
  display: flex; align-items: center; justify-content: center; gap: 7px;
  padding: 7px 6px; border-radius: 7px; cursor: pointer; user-select: none;
  font-size: 13px; font-weight: 600; color: var(--ink-3); white-space: nowrap;
  transition: background .15s ease, color .15s ease, box-shadow .15s ease;
}
.seg-toggle .radio-inline:hover > span { color: var(--ink); background: rgba(148,163,184,.08); }
.seg-toggle input:checked + span, .seg-toggle input:checked + .form-check-label {
  background: linear-gradient(135deg, #3B82F6, #2563EB); color: #fff;
  box-shadow: 0 4px 12px rgba(59,130,246,.35);
}
.seg-toggle input:focus-visible + span { outline: 2px solid var(--blue-2); outline-offset: 1px; }
.seg-toggle .fa, .seg-toggle svg { font-size: 12px; }
.seg-mini .radio-inline > span { padding: 4px 4px; font-size: 12px; }

/* ---------- Summary card ---------- */
.sb-summary { padding: 12px 14px !important; margin-bottom: 0 !important; }
.sb-summary-top { display: flex; align-items: center; justify-content: space-between; gap: 8px; }
.sb-summary-main { font-size: 13px; color: var(--ink-2); }
.sb-summary-main b { font-size: 24px; letter-spacing: -.02em; font-variant-numeric: tabular-nums; }
.sb-summary-tag {
  flex: none; font-size: 10px; font-weight: 700; letter-spacing: .07em; text-transform: uppercase;
  padding: 2px 8px; border-radius: 999px;
  color: #86EFAC; background: rgba(34,197,94,.10); border: 1px solid rgba(34,197,94,.3);
}
.sb-summary-tag.is-filtered { color: #BFDBFE; background: rgba(59,130,246,.14); border-color: rgba(96,165,250,.4); }
.sb-summary-bar { height: 4px; margin-top: 9px; border-radius: 999px; background: var(--line); overflow: hidden; }
.sb-summary-bar span {
  display: block; height: 100%; border-radius: 999px;
  background: linear-gradient(90deg, #60A5FA, #3B82F6); transition: width .4s cubic-bezier(.2,.8,.2,1);
}

/* ---------- Filter card (Upcoming Capacity: Location) ---------- */
.pf-card {
  background: var(--panel-2); border: 1px solid var(--line); border-radius: 14px;
  padding: 12px; transition: border-color .2s ease;
}
.pf-card:focus-within { border-color: var(--line-2); }
.pf-card-head { display: flex; align-items: center; gap: 9px; margin-bottom: 11px; }
.pf-ic {
  width: 26px; height: 26px; flex: none; border-radius: 8px; display: inline-flex;
  align-items: center; justify-content: center; font-size: 12px;
  background: rgba(59,130,246,.14); color: var(--blue-2); box-shadow: inset 0 0 0 1px rgba(96,165,250,.22);
}
.pf-title { font-size: 10.5px; font-weight: 700; letter-spacing: .08em; text-transform: uppercase; color: var(--ink-2); }
.pf-card-head > .shiny-html-output { margin-left: auto; }
.pf-status {
  margin-left: auto; font-size: 11px; font-weight: 600; color: var(--ink-3);
  padding: 1px 8px; border-radius: 999px; border: 1px solid var(--line-2);
}
.pf-status.is-set { color: #BFDBFE; border-color: rgba(96,165,250,.45); background: rgba(59,130,246,.12); }
.pf-field-label { margin: 12px 2px 6px; font-size: 11.5px; font-weight: 600; color: var(--ink-3); }
.pf-card .form-group, .pf-card .shiny-input-container { margin-bottom: 0 !important; width: 100% !important; }
.pf-select { position: relative; }
.pf-select-ic {
  position: absolute; left: 12px; top: 12px; z-index: 3; pointer-events: none;
  font-size: 12px; color: var(--ink-3);
}
.pf-select:focus-within .pf-select-ic { color: var(--blue-2); }
.pf-card .selectize-input {
  min-height: 40px; padding: 8px 10px 5px 34px !important; border-radius: 10px !important;
  font-size: 13px; line-height: 20px;
}
.pf-card .selectize-input > input::placeholder { color: var(--ink-3); }
.pf-card .selectize-input > .item {
  margin: 0 4px 3px 0 !important; padding: 0 2px 0 8px !important; border-radius: 6px !important;
  background: rgba(59,130,246,.16) !important; color: #DBEAFE !important;
  border: 1px solid rgba(96,165,250,.35) !important; font-size: 12px; font-weight: 600;
}
.pf-card .selectize-input > .item .remove {
  border-left: 1px solid rgba(96,165,250,.3) !important; color: #93C5FD !important; margin-left: 6px;
}
.pf-card .selectize-input > .item .remove:hover { background: rgba(239,68,68,.18) !important; color: #FCA5A5 !important; }
.pf-card + .pf-card { margin-top: 4px; }
.pf-clear {
  margin-left: 6px; display: inline-flex; align-items: center; gap: 4px; padding: 1px 8px;
  border-radius: 999px; border: 1px solid var(--line-2); background: transparent;
  color: var(--ink-2); font-size: 11px; font-weight: 600; cursor: pointer;
}
.pf-clear:hover { border-color: var(--blue); color: #fff; }

/* ---------- Quarter grid (Upcoming Capacity: Timing) ---------- */
.qg { display: flex; flex-direction: column; gap: 5px; user-select: none; -webkit-user-select: none; }
.qg-row { display: grid; grid-template-columns: 50px repeat(4, minmax(0, 1fr)); gap: 5px; }
.qg-year {
  display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 1px;
  border-radius: 9px; border: 1px solid var(--line); background: var(--panel);
  color: var(--ink-2); font-size: 12px; font-weight: 750; cursor: pointer; padding: 0;
  font-variant-numeric: tabular-nums; transition: all .15s ease;
}
.qg-year small { font-size: 9px; font-weight: 600; color: var(--ink-3); letter-spacing: .04em; }
.qg-year:hover { border-color: var(--blue); color: #fff; }
.qg-year.is-partial { border-color: rgba(96,165,250,.55); color: #BFDBFE; }
.qg-year.is-on { background: rgba(59,130,246,.18); border-color: var(--blue); color: #fff; }
.qg-year.is-on small, .qg-year.is-partial small { color: #93C5FD; }
.qg-cell {
  --h: 0%;
  position: relative; height: 46px; padding: 0; overflow: hidden; cursor: pointer;
  display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 1px;
  border-radius: 9px; border: 1px solid var(--line); color: var(--ink);
  background: linear-gradient(to top, rgba(59,130,246,.20) var(--h), var(--panel) var(--h));
  transition: transform .12s ease, border-color .15s ease, box-shadow .15s ease, opacity .15s ease;
}
.qg-cell:hover { transform: translateY(-1px); border-color: var(--blue-2); }
.qg-cell:active { transform: scale(.97); }
.qg-cell:focus-visible { outline: 2px solid var(--blue-2); outline-offset: 1px; }
.qg-q { font-size: 11.5px; font-weight: 750; letter-spacing: .02em; }
.qg-mw { font-size: 9.5px; color: var(--ink-3); font-variant-numeric: tabular-nums; white-space: nowrap; }
.qg-cell.is-on {
  border-color: #3B82F6; color: #fff;
  background: linear-gradient(to top, rgba(147,197,253,.30) var(--h), #2563EB var(--h));
  box-shadow: 0 4px 12px rgba(59,130,246,.35);
}
.qg-cell.is-on .qg-mw { color: #DBEAFE; }
.qg.has-sel .qg-cell:not(.is-on):not(.is-none) { opacity: .6; }
.qg.has-sel .qg-cell:not(.is-on):not(.is-none):hover { opacity: 1; }
.qg-cell.is-zero .qg-mw { color: #475569; }
.qg-cell.is-past::after {
  content: ""; position: absolute; top: 5px; right: 5px; width: 5px; height: 5px;
  border-radius: 50%; background: #F59E0B;
}
.qg-cell.is-now { box-shadow: inset 0 0 0 1px rgba(45,212,191,.55); }
.qg-cell.is-none {
  cursor: default; background: transparent; border-style: dashed; color: #334155; opacity: .55;
}
.qg-cell.is-none:hover { transform: none; border-color: var(--line); }
.qg-foot {
  display: flex; align-items: center; justify-content: space-between; gap: 8px;
  margin-top: 10px; padding-top: 10px; border-top: 1px dashed var(--line-2);
}
.qg-legend { display: flex; gap: 10px; font-size: 10.5px; color: var(--ink-3); }
.qg-legend span { display: inline-flex; align-items: center; gap: 5px; }
.qg-legend i { width: 7px; height: 7px; border-radius: 50%; display: inline-block; }
.qg-hint { margin-top: 8px; font-size: 11px; color: var(--ink-3); }
.qg-hint kbd {
  padding: 0 5px; border: 1px solid #334155; border-bottom-width: 2px; border-radius: 4px;
  background: var(--panel); color: var(--ink-2); font: 600 10px/1.5 Inter, system-ui, sans-serif;
}
.qg-hidden { display: none !important; }

/* "Include past quarters" as a small switch */
.pf-switch .form-group, .pf-switch .shiny-input-container { margin: 0 !important; width: auto !important; }
.pf-switch .checkbox, .pf-switch .form-check { margin: 0; padding: 0; min-height: 0; }
.pf-switch label {
  display: inline-flex; align-items: center; gap: 8px; margin: 0; padding: 0; cursor: pointer;
  font-size: 11.5px; font-weight: 600; color: var(--ink-2); white-space: nowrap;
}
.pf-switch input[type=checkbox] {
  -webkit-appearance: none; appearance: none; position: relative; flex: none; margin: 0;
  width: 30px; height: 17px; border-radius: 999px; border: 0; cursor: pointer;
  background: var(--line-2); transition: background .18s ease;
}
.pf-switch input[type=checkbox]::after {
  content: ""; position: absolute; top: 2px; left: 2px; width: 13px; height: 13px; border-radius: 50%;
  background: #fff; box-shadow: 0 1px 3px rgba(0,0,0,.4); transition: transform .18s cubic-bezier(.2,.8,.2,1);
}
.pf-switch input[type=checkbox]:checked { background: #F59E0B; }
.pf-switch input[type=checkbox]:checked::after { transform: translateX(13px); }
.pf-switch input[type=checkbox]:focus-visible { outline: 2px solid var(--blue-2); outline-offset: 2px; }
.pf-card .sb-note { margin: 8px 2px 0; }

/* ---------- Last refresh card (bottom of the sidebar) ---------- */
.fr-card {
  --fr: #22C55E;
  display: flex; align-items: center; gap: 11px; margin-top: 2px; padding: 10px 12px;
  border-radius: 12px; border: 1px solid var(--line); background: var(--panel-2);
  text-decoration: none !important; color: var(--ink); cursor: pointer;
  transition: border-color .15s ease, background .15s ease;
}
.fr-card:hover { border-color: var(--line-2); background: #16202E; }
.fr-card:focus-visible { outline: 2px solid var(--blue-2); outline-offset: 2px; }
.fr-card.is-week { --fr: #F59E0B; }
.fr-card.is-old  { --fr: #64748B; }
.fr-ic {
  width: 30px; height: 30px; flex: none; border-radius: 9px; display: inline-flex;
  align-items: center; justify-content: center; font-size: 12px; color: var(--fr);
  background: color-mix(in srgb, var(--fr) 14%, transparent);
  box-shadow: inset 0 0 0 1px color-mix(in srgb, var(--fr) 28%, transparent);
}
.fr-txt { display: flex; flex-direction: column; min-width: 0; flex: 1; line-height: 1.3; }
.fr-label {
  display: inline-flex; align-items: center; gap: 6px; font-size: 10px; font-weight: 700;
  letter-spacing: .08em; text-transform: uppercase; color: var(--ink-3);
}
.fr-dot { width: 6px; height: 6px; border-radius: 50%; background: var(--fr);
  box-shadow: 0 0 0 3px color-mix(in srgb, var(--fr) 20%, transparent); }
.fr-main { font-size: 13.5px; font-weight: 700; color: #F1F5F9; }
.fr-sub { font-size: 11px; color: var(--ink-3); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.fr-ver {
  flex: none; align-self: flex-start; font-size: 10.5px; font-weight: 700; color: var(--ink-2);
  padding: 1px 7px; border-radius: 999px; border: 1px solid var(--line-2); font-variant-numeric: tabular-nums;
}
)---"

REGION_JS <- r"---(
$(document).on('click', '.rg-tile', function(e) {
  Shiny.setInputValue('pipeline_region_toggle', {
    region: this.getAttribute('data-region'),
    only: !!(e.altKey || e.metaKey),
    n: Date.now()
  }, { priority: 'event' });
});
$(document).on('click', '.qg-cell[data-q]', function(e) {
  Shiny.setInputValue('quarter_toggle', { q: this.getAttribute('data-q'), shift: !!e.shiftKey, n: Date.now() },
                      { priority: 'event' });
});
$(document).on('click', '.qg-year', function() {
  Shiny.setInputValue('year_toggle', { year: this.getAttribute('data-year'), n: Date.now() }, { priority: 'event' });
});
$(document).on('click', '.qg-clear', function() {
  Shiny.setInputValue('quarter_clear', Date.now(), { priority: 'event' });
});
$(document).on('click', '.rg-clear', function() {
  Shiny.setInputValue('pipeline_region_clear', Date.now(), { priority: 'event' });
});
)---"

# Tile colour per region: US sub-regions get distinct blues, the rest
# use the same colours as the client PDF
region_tile_colors <- function(regions) {
  us_pal <- c("#3B82F6", "#38BDF8", "#818CF8", "#60A5FA", "#22D3EE", "#6366F1", "#93C5FD", "#0EA5E9")
  is_us <- startsWith(regions, "USA")
  out <- vapply(strsplit(client_region_colors(regions), "|", fixed = TRUE), `[`, character(1), 1)
  out[is_us] <- us_pal[(seq_len(sum(is_us)) - 1) %% length(us_pal) + 1]
  out[regions == "United States"] <- "#3B82F6"
  out
}

# Global view: the whole US is one region, then the world regions
world_region_order <- function(regions) {
  regions <- unique(regions[!is.na(regions)])
  pref <- c("United States", names(CLIENT_PDF_WORLD_REGIONS), "Other")
  c(intersect(pref, regions), sort(setdiff(regions, pref)))
}

# ============================================================
# UI
# ============================================================

ui <- page_sidebar(
  title = div(
    class = "app-title",
    # logo-header.png is logo.png cropped to the wordmark (the original has
    # wide transparent margins, which made it sit off-centre in the header).
    # The PDFs keep using logo.png.
    tags$img(src = "logo-header.png", alt = "ByteBridge", class = "app-logo",
             onerror = "this.onerror=null; this.src='logo.png'"),
    div(
      class = "app-title-text",
      div(class = "app-title-name", "Data Center Capacity"),
      div(class = "app-title-sub", "Current sites and upcoming capacity across operators")
    ),
    div(
      class = "app-title-right",
      if (nzchar(SHAREPOINT_URL)) {
        tags$a(class = "pill", href = SHAREPOINT_URL, target = "_blank", rel = "noopener",
               icon("file-excel"), "Master workbook")
      },
      uiOutput("hdr_flags", inline = TRUE),
      uiOutput("hdr_user", inline = TRUE)       # who is signed in (blank when testing locally without sign-in)
    )
  ),
  
  theme = bs_theme(
    version = 5,
    bg = "#080C12",
    fg = "#E6EDF6",
    primary = "#3B82F6",
    secondary = "#64748B",
    success = "#22C55E",
    warning = "#F59E0B",
    danger = "#EF4444",
    base_font = font_google("Inter", local = TRUE),
    heading_font = font_google("Sora", wght = "400..700", local = TRUE)
  ),
  
  tags$head(
    # Launch animation: cover the page at once, before anything else paints
    # Play the launch animation on the way back from Microsoft sign-in (the first page load is
    # redirected to Microsoft within a moment, so animating it would only get cut off)
    tags$script(HTML(paste0(
      "window.BB_GATED = ", tolower(as.character(!DEV_SKIP_SIGNIN)), ";",
      "(function(){ var q = location.search || ''; try { q = window.top.location.search || q; } catch (e) {}",
      " if (!window.BB_GATED || /[?&](code|error)=/.test(q)) document.documentElement.classList.add('bb-splash-on');",
      " else window.BB_SKIP = true; })();"))),
    tags$style(HTML(BBSPLASH_CSS)),
    tags$style(HTML(APP_CSS)),
    tags$style(HTML(FIND_CSS)),
    tags$style(HTML(TIMELINE_CSS)),
    tags$script(HTML(APP_JS)),
    tags$script(HTML(EMP_PDF_JS)),
    tags$script(HTML(CONTACT_JS)),
    tags$style(HTML(CONTACT_CSS)),
    tags$style(HTML(REGION_CSS)),
    tags$script(HTML(REGION_JS)),
    tags$style(HTML(POLISH_CSS)),
    tags$style(HTML(UX_CSS)),
    tags$script(HTML(UX_JS)),
    tags$style(HTML(ELEVATE_CSS)),
    tags$script(HTML(ELEVATE_JS)),
    tags$style(HTML(VIZ3D_CSS)),
    tags$script(HTML(VIZ3D_JS)),
    tags$script(HTML(BBSPLASH_JS))
  ),
  
  # Spinners while outputs recalculate (needs bslib 0.7+, skipped otherwise)
  if ("useBusyIndicators" %in% getNamespaceExports("shiny"))
    getExportedValue("shiny", "useBusyIndicators")(spinners = TRUE, pulse = TRUE),

  # Sign-in cover: shown until the user signs in with Microsoft
  if (!DEV_SKIP_SIGNIN) entra_head(),
  if (!DEV_SKIP_SIGNIN) entra_overlay(),
  
  # ==========================================================
  # SIDEBAR
  # ==========================================================
  
  sidebar = sidebar(
    width = 320,
    open = "desktop",
    
    uiOutput("sb_summary"),
    
    # ---------------- Search ----------------
    conditionalPanel(
      condition = "input.main_tabs == 'Data Centers' || input.main_tabs == 'Upcoming Capacity'",
      
      div(
        class = "sb-search",
        tags$span(class = "sb-search-icon", icon("magnifying-glass")),
        textInput(
          "global_search", NULL, width = "100%",
          placeholder = "Search operators, cities..."
        ),
        tags$kbd(class = "sb-search-kbd", "/"),
        tags$button(
          type = "button", id = "sb_search_clear", class = "sb-search-clear",
          `aria-label` = "Clear search", title = "Clear search (Esc)",
          HTML("&times;")
        ),
        div(id = "sb_suggest", class = "sb-suggest", role = "listbox")
      ),
      
      uiOutput("search_status")
    ),
    
    # ---------------- Data Centers filters ----------------
    conditionalPanel(
      condition = "input.main_tabs == 'Data Centers'",
      
      uiOutput("filter_chips"),
      
      accordion(
        id = "sb_acc",
        open = c("loc", "cap"),
        multiple = TRUE,
        
        accordion_panel(
          "Location", value = "loc", icon = icon("location-dot"),
          # Same switch as Upcoming Capacity (icons included), so the two
          # tabs read as one product. "loc-scope" adds the gap underneath.
          div(class = "seg-toggle loc-scope",
              radioButtons("scope", NULL, inline = TRUE, selected = "global",
                           choiceNames = list(tagList(icon("flag-usa"), "US only"),
                                              tagList(icon("earth-americas"), "Global")),
                           choiceValues = c("us", "global"))),
          # One list per scope, never both: states under "US only",
          # countries under "Global" (same pattern as Upcoming Capacity).
          div(
            class = "loc-fields",
            conditionalPanel(
              condition = "input.scope == 'us'",
              selectizeInput("state_filter", "State (US)", choices = NULL, multiple = TRUE,
                             options = list(placeholder = "All states",
                                            dropdownParent = "body",
                                            plugins = list("remove_button")))
            ),
            conditionalPanel(
              condition = "input.scope == 'global'",
              selectizeInput("country_filter", "Country (non-US)", choices = NULL, multiple = TRUE,
                             options = list(placeholder = "All countries",
                                            dropdownParent = "body",
                                            plugins = list("remove_button")))
            ),
            selectizeInput("city_filter", "City", choices = NULL, multiple = TRUE,
                           options = list(placeholder = "All cities",
                                          dropdownParent = "body",
                                          plugins = list("remove_button")))
          )
        ),
        
        accordion_panel(
          "Operator", value = "op", icon = icon("building"),
          selectizeInput("operator_filter", NULL, choices = NULL, multiple = TRUE,
                         options = list(placeholder = "All operators",
                                        dropdownParent = "body",
                                        plugins = list("remove_button")))
        ),
        
        accordion_panel(
          "Capacity (MW)", value = "cap", icon = icon("bolt"),
          range_slider("capacity_filter", 0, 100, c(0, 100), step = 1)
        )
      ),
      
      actionButton(
        "highlight_toggle",
        label = tagList(
          span(class = "hl-icon", icon("bolt")),
          span(class = "hl-text",
               span(class = "hl-title", textOutput("hl_count", inline = TRUE)),
               span(class = "hl-sub", "Click to highlight on map"))
        ),
        class = "hl-btn w-100 mt-3",
        `aria-pressed` = "false",
        title = "Highlight sites with upcoming capacity inside the chosen window"
      ),
      
      uiOutput("hl_timeline")
    ),
    
    # ---------------- Upcoming Capacity filters ----------------
    conditionalPanel(
      condition = "input.main_tabs == 'Upcoming Capacity'",
      
      div(
        class = "pf-card",
        div(class = "pf-card-head",
            span(class = "pf-ic", icon("location-dot")),
            span(class = "pf-title", "Location"),
            uiOutput("pipeline_loc_status", inline = TRUE)),
        div(class = "seg-toggle",
            radioButtons("pipeline_scope", NULL, inline = TRUE, selected = "global",
                         choiceNames = list(tagList(icon("flag-usa"), "US only"),
                                            tagList(icon("earth-americas"), "Global")),
                         choiceValues = c("us", "global"))),
        conditionalPanel(
          condition = "input.pipeline_scope == 'us'",
          div(class = "pf-field-label", "States"),
          div(class = "pf-select",
              span(class = "pf-select-ic", icon("magnifying-glass")),
              selectizeInput("pipeline_state_filter", NULL, choices = NULL, multiple = TRUE,
                             options = list(placeholder = "All states",
                                            dropdownParent = "body",
                                            plugins = list("remove_button"))))
        ),
        conditionalPanel(
          condition = "input.pipeline_scope == 'global'",
          div(class = "pf-field-label", "Countries"),
          div(class = "pf-select",
              span(class = "pf-select-ic", icon("magnifying-glass")),
              selectizeInput("pipeline_country_filter", NULL, choices = NULL, multiple = TRUE,
                             options = list(placeholder = "All countries",
                                            dropdownParent = "body",
                                            plugins = list("remove_button"))))
        )
      ),
      
      uiOutput("pipeline_region_picker"),
      
      div(
        class = "pf-card",
        div(class = "pf-card-head",
            span(class = "pf-ic", icon("calendar-days")),
            span(class = "pf-title", "Timing"),
            uiOutput("quarter_status", inline = TRUE)),
        uiOutput("quarter_grid"),
        # The grid drives this hidden list, which every filter and PDF reads
        div(class = "qg-hidden",
            selectizeInput("quarter_filter", NULL, choices = NULL, multiple = TRUE)),
        div(class = "qg-foot",
            div(class = "pf-switch",
                checkboxInput("pipeline_include_past", "Show past quarters", value = FALSE)),
            div(class = "qg-legend",
                span(tags$i(style = "background:#2DD4BF"), "Now"),
                span(tags$i(style = "background:#F59E0B"), "Past"))),
        uiOutput("past_note")
      ),
      
      div(class = "sb-section-label", "MW available"),
      range_slider("pipeline_mw_filter", 0, 100, c(0, 100), step = 0.1)
    ),
    
    hr(),
    actionButton("reset_filters", "Reset all filters",
                 icon = icon("rotate-left"), class = "w-100"),
    uiOutput("data_freshness")
  ),
  
  # ==========================================================
  # TABS
  # ==========================================================
  
  navset_tab(
    id = "main_tabs",
    
    # --------------------------------------------------------
    # DATA CENTERS
    # --------------------------------------------------------
    nav_panel(
      "Data Centers", icon = icon("server"),
      
      layout_columns(
        col_widths = c(4, 4, 4),
        kpi("yellow", "bolt", "Total capacity (MW est.)", "vb_capacity",
            hint = "Sum of the estimated MW for every site in view. Ranges such as 20-40 MW count as their midpoint."),
        kpi("blue", "building", "Operators in view", "vb_operators",
            hint = "Different operators among the sites that match the search and filters."),
        kpi("teal", "city", "Cities in view", "vb_cities",
            hint = "Different cities / markets among the sites that match the search and filters.")
      ),
      
      layout_columns(
        col_widths = c(5, 7),
        card(
          class = "globe-card",
          full_screen = TRUE,
          card_title("globe", "Global view", "Drag to rotate. Dot size = MW"),
          plotlyOutput("globe_chart", height = "520px"),
          div(class = "globe-hint", tags$i(), "Slowly rotating. Hover to pause.")
        ),
        card(
          full_screen = TRUE,
          card_title("earth-americas", "Map of total capacity",
                     "Bigger, brighter dots = more MW. Hover or click a dot for details."),
          leafletOutput("map", height = 520)
        )
      ),
      
      layout_columns(
        col_widths = c(7, 5),
        card(
          class = "viz-card",
          card_title("ranking-star", "Top operators", "By estimated MW in view. Hover a bar for detail"),
          div(id = "top_ops3d", style = "height:340px")
        ),
        card(
          class = "viz-card",
          card_header(
            class = "dc-card-head",
            span(class = "dc-card-ic", icon("globe")),
            span(class = "dc-card-title", textOutput("donut_title", inline = TRUE)),
            span(class = "dc-card-hint", "Share of MW in view"),
            div(class = "seg-toggle seg-mini",
                radioButtons("donut_by", NULL,
                             choices = c("Country" = "country", "City" = "city"),
                             selected = "country", inline = TRUE))
          ),
          div(id = "share3d", style = "height:340px"),
          div(class = "globe-hint", tags$i(), "Drag to spin. Hover a slice.")
        )
      ),
      
      card(
        card_title("table", "Matching rows", "Click the (i) button on a row to read its notes"),
        DTOutput("table"),
        card_footer(
          with_tip(
            actionButton(
              "pdf_sites",
              "Download PDF (internal)",
              icon = icon("file-pdf"),
              class = "btn-outline-primary btn-sm"
            ),
            "The rows above, with operator names. Internal use only - do not send to clients.", placement = "top"
          )
        )
      )
    ),
    
    # --------------------------------------------------------
    # UPCOMING CAPACITY
    # --------------------------------------------------------
    nav_panel(
      "Upcoming Capacity", icon = icon("calendar-plus"),
      
      layout_columns(
        col_widths = c(4, 4, 4),
        kpi("yellow", "bolt", "Upcoming capacity (MW est.)", "vb_pipeline_mw",
            hint = "Sum of the MW coming available in the quarters and places in view."),
        kpi("violet", "clock", "Upcoming entries in view", "vb_pipeline_entries",
            hint = "One entry = one site in one quarter. A site with capacity in two quarters counts twice."),
        kpi("blue", "building", "Sites in view", "vb_pipeline_sites",
            hint = "Different sites (operator + market) with upcoming capacity in view.")
      ),
      
      layout_columns(
        col_widths = c(5, 7),
        card(
          class = "globe-card globe-amber viz-card",
          full_screen = TRUE,
          card_title("globe", "Where capacity is coming",
                     "Drag to rotate. Dot size = MW arriving"),
          plotlyOutput("pipeline_globe", height = "560px"),
          div(class = "globe-hint", tags$i(), "Slowly rotating. Hover to pause.")
        ),
        card(
          full_screen = TRUE,
          card_title("map-location-dot", "Upcoming capacity map",
                     "Each dot is one site and quarter. Hover for the MW range."),
          leafletOutput("pipeline_map", height = 560)
        )
      ),
      
      card(
        class = "viz-card",
        card_title("chart-column", "Capacity runway",
                   "Operators by quarter, MW as height. The amber line is the running total"),
        div(id = "runway3d", style = "height:500px"),
        div(class = "globe-hint", tags$i(), "Drag to rotate. Double-click to reset.")
      ),
      
      card(
        card_title("calendar-days", "Capacity coming available",
                   "In chronological order. Draft email asks the operator to confirm a row."),
        DTOutput("pipeline_table"),
        card_footer(
          with_tip(
            actionButton(
              "pdf_pipeline",
              "Download PDF (internal)",
              icon = icon("file-pdf"),
              class = "btn-outline-primary btn-sm"
            ),
            "The rows above, with operator names. Internal use only - do not send to clients.", placement = "top"
          ),
          with_tip(
            actionButton(
              "pdf_client",
              "Download Client PDF",
              icon = icon("file-pdf"),
              class = "btn-outline-primary btn-sm ms-2"
            ),
            "Safe to send to clients: operator names are removed and the filters used are printed on it.",
            placement = "top"
          )
        )
      )
    ),
    
    # --------------------------------------------------------
    # FIND CAPACITY
    # --------------------------------------------------------
    nav_panel(
      "Find Capacity", icon = icon("bullseye"),
      
      card(
        card_title("bullseye", "What do you need?",
                   "Only sites with upcoming capacity are shown - the rest are at capacity"),
        layout_columns(
          col_widths = c(4, 2, 2, 4),
          div(
            div(class = "sb-section-label", "MW needed (minimum \u2013 ideal)"),
            range_slider("fc_need", 0, 100, c(10, 50), step = 1)
          ),
          selectInput("fc_when", "Needed by", choices = NULL),
          div(
            div(class = "sb-section-label", "Scope"),
            div(class = "seg-toggle",
                radioButtons("fc_scope", NULL,
                             choices = c("US" = "us", "Global" = "global"),
                             selected = "global", inline = TRUE))
          ),
          div(
            conditionalPanel(
              condition = "input.fc_scope == 'us'",
              selectizeInput("fc_state", "State", choices = NULL, multiple = TRUE,
                             options = list(placeholder = "All states",
                                            dropdownParent = "body",
                                            plugins = list("remove_button")))
            ),
            conditionalPanel(
              condition = "input.fc_scope == 'global'",
              selectizeInput("fc_country", "Country", choices = NULL, multiple = TRUE,
                             options = list(placeholder = "All countries",
                                            dropdownParent = "body",
                                            plugins = list("remove_button")))
            )
          )
        ),
        layout_columns(
          col_widths = c(3, 3, 3, 3),
          numericInput("fc_price", "Max $/kW (optional)", value = NA, min = 0),
          numericInput("fc_pue", "Max PUE (optional)", value = NA, min = 1, step = 0.05),
          selectInput("fc_sort", "Sort by",
                      c("Best match", "Most MW", "Lowest price")),
          div(class = "pt-4",
              checkboxInput("fc_near", "Include near misses", value = TRUE))
        )
      ),
      
      uiOutput("fc_summary"),
      uiOutput("fc_cards"),
      
      layout_columns(
        col_widths = c(7, 5),
        card(
          card_title("list", "All matches",
                     "Capacity arriving by your deadline, per site"),
          DTOutput("fc_table")
        ),
        card(
          full_screen = TRUE,
          card_title("map-location-dot", "Where they are"),
          leafletOutput("fc_map", height = 420)
        )
      )
    ),
    
    # --------------------------------------------------------
    # CONTACT DC OPERATORS
    #   Check-in reminders for sites whose numbers haven't changed,
    #   plus a quick capacity-check email that opens in Outlook.
    # --------------------------------------------------------
    nav_panel(
      "Contact DC Operators", icon = icon("envelope"),
      
      div(
        class = "ct-hero",
        div(
          div(class = "ct-eyebrow", span(class = "dot"), "Operator outreach"),
          tags$h2("Keep capacity data fresh"),
          tags$p("Spot listings that have gone quiet, then ask the operator to confirm in a couple of clicks. ",
                 "Missing utility rates, pricing and cooling are flagged and asked for in the same email. ",
                 "Emails open as drafts in your own Outlook, so nothing is sent from the dashboard."),
          div(class = "ct-steps",
              span(class = "ct-step", tags$b("1"), "Find quiet sites"),
              span(class = "ct-step", tags$b("2"), "Pick what to ask about"),
              span(class = "ct-step", tags$b("3"), "Review and send in Outlook"))
        ),
        div(
          class = "ct-hero-side",
          span(class = "ct-label", "Flag sites unchanged for"),
          div(class = "ct-seg",
              radioButtons("ct_days", NULL, inline = TRUE, selected = 90,
                           choices = c("60 days" = 60, "90 days" = 90, "120 days" = 120, "180 days" = 180))),
          uiOutput("ct_tracking_note")
        )
      ),
      
      layout_columns(
        col_widths = c(3, 3, 3, 3),
        kpi("yellow", "clock-rotate-left", "Sites due for a check-in", "ct_kpi_sites",
            hint = "Sites whose capacity numbers have not changed in the sheet for the chosen number of days."),
        kpi("violet", "building", "Operators to contact", "ct_kpi_ops",
            hint = "Different operators that own at least one site due for a check-in."),
        kpi("blue", "bolt", "Upcoming capacity at those sites", "ct_kpi_mw",
            hint = "Upcoming MW on file at the sites due for a check-in - what is at stake if the data is stale."),
        kpi("teal", "address-book", "Due sites with no email", "ct_kpi_noemail",
            hint = "Sites due for a check-in with no email address in the Contacts column of the sheet.")
      ),
      
      layout_columns(
        col_widths = c(7, 5),
        card(
          card_title("gauge-high", "Data freshness", "Every site, by how recently its numbers changed"),
          uiOutput("ct_freshness")
        ),
        card(
          card_title("clipboard-list", "Missing site data", "Blank in the sheet"),
          uiOutput("ct_gaps_overview")
        )
      ),
      
      card(
        card_title("clock-rotate-left", "Check-in queue", "Operators with quiet sites, most overdue first"),
        div(class = "ct-queue-tools",
            textInput("ct_filter", NULL, placeholder = "Search operators..."),
            span(class = "ct-queue-count", textOutput("ct_queue_count", inline = TRUE))),
        uiOutput("ct_queue")
      ),
      
      div(
        id = "ct_composer",
        div(class = "ct-section-head", tags$h3("Quick capacity check"),
            span("Choose an operator and the sites to mention. The email writes itself.")),
        layout_columns(
          col_widths = c(5, 7),
          card(
            card_title("list-check", "Build the email"),
            div(class = "ct-stepnum", tags$b("1"), "Operator"),
            selectizeInput("ct_operator", NULL, choices = NULL, width = "100%",
                           options = list(placeholder = "Choose an operator...")),
            div(class = "ct-stepnum", tags$b("2"), "Sites to mention"),
            uiOutput("ct_site_picker"),
            div(class = "ct-stepnum", tags$b("3"), "Missing data to request"),
            uiOutput("ct_gap_summary"),
            div(class = "ct-gap-list",
                lapply(seq_len(nrow(CT_GAP_FIELDS)), function(i)
                  ct_gap_toggle(CT_GAP_FIELDS$id[i], CT_GAP_FIELDS$label[i], CT_GAP_FIELDS$icon[i]))),
            uiOutput("ct_gap_onfile"),
            div(class = "ct-stepnum", tags$b("4"), "Send to"),
            textInput("contact_to", NULL, width = "100%", placeholder = "name@operator.com"),
            div(class = "ct-hint", "Filled from the Contacts column. Separate addresses with commas.")
          ),
          div(uiOutput("ct_preview"))
        )
      )
    ),
    
    # --------------------------------------------------------
    # VERSION HISTORY
    # --------------------------------------------------------
    nav_panel(
      "Version History", icon = icon("clock-rotate-left"),
      
      card(
        card_title("rotate", "Refresh from DC.xlsx"),
        p(
          class = "version-note",
          "DC.xlsx is imported automatically every time the app starts. ",
          "Use this button only if you edit DC.xlsx while the app is running. ",
          "The current data is saved to version history first."
        ),
        div(actionButton("refresh_excel", "Refresh from DC.xlsx",
                         icon = icon("rotate"), class = "btn-primary")),
        br(),
        uiOutput("refresh_status")
      ),
      
      card(
        card_title("clipboard-check", "Data quality check",
                   "Capacity values in DC.xlsx that could not be read cleanly"),
        uiOutput("flag_summary"),
        DTOutput("flag_table"),
        card_footer(
          downloadButton(
            "download_flags",
            "Download review list (CSV)",
            class = "btn-outline-primary btn-sm"
          )
        )
      ),
      
      card(
        card_title("clock-rotate-left", "History"),
        p(
          class = "version-note",
          "Select a version to restore it. Restoring saves a new snapshot, ",
          "so you can always undo it."
        ),
        DTOutput("version_table")
      )
    )
  )
)

# ============================================================
# SERVER
# ============================================================

# Small note shown on a map when there is nothing to plot, so an empty map
# reads as "no results" rather than "still loading" or "broken".
map_empty_html <- function(msg) {
  paste0("<div class='dc-map-empty' role='status'>", esc_html(msg), "</div>")
}

reset_view_button <- function(input_id) {
  easyButton(
    icon = "fa-globe",
    title = "Reset view",
    onClick = JS(sprintf(
      "function(btn, map) { Shiny.setInputValue('%s', Math.random(), {priority: 'event'}); }",
      input_id
    ))
  )
}

# Base map shared by all maps (data is added later through leafletProxy).
# Two basemaps with a Map / Satellite switch in the top-right corner:
#   "Map"       - CARTO Dark Matter (the default every map opens on)
#   "Satellite" - Esri World Imagery + light place-name labels on top
# The switch is never touched by the marker/legend proxies, so the user's
# choice stays put while they filter and search.
base_leaflet <- function(...) {
  leaflet(options = leafletOptions(worldCopyJump = FALSE, minZoom = 2, maxZoom = 18, ...)) %>%
    addTiles(
      urlTemplate = CARTO_POSITRON_URL,
      attribution = CARTO_ATTRIBUTION,
      options = tileOptions(noWrap = TRUE),
      group = BASEMAP_DEFAULT
    ) %>%
    addProviderTiles(
      providers$Esri.WorldImagery,
      options = providerTileOptions(noWrap = TRUE, zIndex = 1),
      group = BASEMAP_SATELLITE
    ) %>%
    addTiles(
      urlTemplate = CARTO_LABELS_URL,
      attribution = CARTO_ATTRIBUTION,
      options = tileOptions(noWrap = TRUE, zIndex = 3, subdomains = "abcd"),
      group = BASEMAP_SATELLITE
    ) %>%
    addLayersControl(
      baseGroups = c(BASEMAP_DEFAULT, BASEMAP_SATELLITE),
      position = "topright",
      options = layersControlOptions(collapsed = FALSE)
    ) %>%
    # Guarantee every map opens on the regular map, never on satellite
    hideGroup(BASEMAP_SATELLITE) %>%
    showGroup(BASEMAP_DEFAULT) %>%
    setMaxBounds(lng1 = -180, lat1 = -85, lng2 = 180, lat2 = 85)
}

# First name for the welcome line, from the Microsoft display name ("First Last" or "Last, First")
bb_first_name <- function(claims) {
  nm <- if (is.null(claims)) "" else as.character(claims[["name"]] %||% "")[1]
  nm <- trimws(nm)
  if (is.na(nm) || !nzchar(nm) || grepl("@", nm, fixed = TRUE)) return("")
  if (grepl(",", nm, fixed = TRUE)) nm <- trimws(sub("^[^,]*,", "", nm))
  first <- strsplit(nm, "\\s+")[[1]][1]
  if (is.na(first) || !nzchar(first) || nchar(first) > 24) return("")
  first
}

# Full display name for the header chip and the launch animation's avatar ("First Last"; "Last, First" is flipped)
bb_display_name <- function(claims) {
  nm <- if (is.null(claims)) "" else trimws(as.character(claims[["name"]] %||% "")[1])
  if (is.na(nm) || !nzchar(nm) || grepl("@", nm, fixed = TRUE)) return("")
  if (grepl(",", nm, fixed = TRUE)) nm <- trimws(paste(trimws(sub("^[^,]*,", "", nm)), trimws(sub(",.*$", "", nm))))
  nm
}

main_server <- function(input, output, session) {

  # Greeting on the launch animation (shown only if the animation is still playing)
  session$sendCustomMessage("bbWelcome", list(name = bb_first_name(session$userData$user),
                                              full = bb_display_name(session$userData$user)))

  # Published site: pick up SharePoint edits made since the last visitor
  if (sp_sync()) {
    showNotification("Loaded the latest data from SharePoint.", duration = 4)
  }

  # An automatic import that failed is no longer silent: say so, and say
  # that the numbers on screen are the last good ones.
  if (!is.null(import_status$error)) {
    last <- tryCatch(list_versions()$timestamp[1], error = function(e) NULL)
    last <- if (length(last) == 1 && !is.na(last)) {
      format(as.POSIXct(last), "%b %d, %Y %H:%M")
    }
    showNotification(
      paste0(import_status$error, " Showing the data from the last update",
             if (!is.null(last)) paste0(" (", last, ")"), "."),
      type = "warning", duration = 12
    )
  }

  raw_data <- reactiveVal(load_current())
  raw_pipeline <- reactiveVal(load_current_pipeline())

  cap_slider_max <- reactiveVal(100)
  pipe_slider_max <- reactiveVal(100)
  refresh_trigger <- reactiveVal(0)

  # ----------------------------------------------------------
  # Stay in step with colleagues
  #   Each browser tab keeps its own copy of the data. Before, when
  #   one person refreshed or restored, everyone else kept looking at
  #   the old numbers until they reloaded the page - and could then
  #   restore the wrong version from an out-of-date history table.
  #   Once a minute each tab compares the live version number with
  #   the one it loaded (a cached read, so it costs nothing) and
  #   reloads when they differ.
  # ----------------------------------------------------------

  live_version <- function() {
    v <- tryCatch(list_versions(), error = function(e) NULL)
    if (is.null(v) || nrow(v) == 0) 0L else as.integer(max(v$version))
  }

  seen_version <- reactiveVal(live_version())

  # Single place that swaps in fresh data (refresh, restore, colleague's update)
  reload_data <- function() {
    raw_data(load_current())
    raw_pipeline(load_current_pipeline())
    refresh_trigger(isolate(refresh_trigger()) + 1)
    seen_version(live_version())
  }

  observe({
    invalidateLater(60 * 1000, session)
    v <- live_version()
    if (!identical(v, isolate(seen_version()))) {
      reload_data()
      showNotification(
        "The data was just updated by a colleague. You are now seeing the latest version.",
        duration = 8
      )
    }
  })
  
  fmt <- function(x) format(round(x), big.mark = ",")
  
  # ----------------------------------------------------------
  # Current quarter (refreshed every few hours so a long-running
  # app rolls over on its own; downstream only re-runs on change)
  # ----------------------------------------------------------
  
  today_q <- reactiveVal(current_quarter_start())
  
  observe({
    invalidateLater(6 * 60 * 60 * 1000, session)
    q <- current_quarter_start()
    if (!identical(q, isolate(today_q()))) today_q(q)
  })
  
  # Upcoming capacity that has not slipped into the past
  pipeline_active <- reactive({
    raw_pipeline() %>% filter(!is.na(Quarter_Date), Quarter_Date >= today_q())
  })
  
  # Headline numbers for the launch animation (sent once; it counts up to them). Same meaning as the
  # dashboard: every sheet row is a site, and MW upcoming = quarters that have not slipped into the past.
  # Wrapped so a problem here can never stop the app from starting.
  isolate(tryCatch({
    cur  <- raw_data()
    mkts <- dplyr::coalesce(cur$Market, cur$City_clean)
    session$sendCustomMessage("bbStats", list(
      sites     = nrow(cur),
      operators = dplyr::n_distinct(cur$Operator, na.rm = TRUE),
      markets   = dplyr::n_distinct(mkts, na.rm = TRUE),
      mw        = round(sum(pipeline_active()$MW_available, na.rm = TRUE))
    ))
  }, error = function(e) message("Launch animation numbers unavailable: ", conditionMessage(e))))
  
  # What the Upcoming Capacity tab works from (past quarters are opt-in)
  pipeline_base <- reactive({
    df <- if (isTRUE(input$pipeline_include_past)) raw_pipeline() else pipeline_active()
    df %>% mutate(
      Region_Group = client_region(State, Country, Region),               # "USA – South West", "EMEA"...
      Region_World = if_else(startsWith(Region_Group, "USA"), "United States", Region_Group)
    )
  })
  
  # Quarter labels available in the sheet, in date order
  quarters_of <- function(df) {
    if (nrow(df) == 0) return(character(0))
    df %>%
      filter(!is.na(Quarter_Date)) %>%
      distinct(Quarter, Quarter_Date) %>%
      arrange(Quarter_Date) %>%
      pull(Quarter)
  }
  
  quarter_choices <- reactive(quarters_of(pipeline_base()))
  
  # Contact DC Operators tab
  contact_server(input, output, session, raw_data, raw_pipeline, today_q, refresh_trigger)

  # "Draft email" buttons on the other tabs open the composer for that operator
  observeEvent(input$ct_draft_op, {
    j <- input$ct_draft_op
    req(isTRUE(j$jump), j$op)
    if (!j$op %in% raw_data()$Operator) {
      showNotification(paste0(j$op, " has no current sites in the sheet, so there is nothing to draft yet."),
                       type = "warning", duration = 6)
      return()
    }
    bslib::nav_select("main_tabs", "Contact DC Operators", session = session)
  })
  
  # ----------------------------------------------------------
  # Header: "last updated" pill + data-quality pill
  # ----------------------------------------------------------
  
  last_update <- reactive({
    refresh_trigger()
    v <- list_versions() %>% filter(!grepl("^Auto-snapshot", note))
    if (nrow(v) == 0) NULL else v[1, ]
  })
  
  import_flags <- reactive({
    refresh_trigger()
    load_import_flags()
  })
  
  output$hdr_flags <- renderUI({
    n <- nrow(import_flags())
    if (n == 0) return(NULL)
    
    actionLink(
      "go_quality",
      label = tagList(
        icon("triangle-exclamation"),
        paste0(n, if (n == 1) " entry" else " entries", " to review")
      ),
      class = "pill pill-warn",
      title = "Some capacity values in DC.xlsx could not be read cleanly. Click to review."
    )
  })
  
  # Name of the person signed in (Microsoft account), shown at the right of the header
  output$hdr_user <- renderUI({
    nm <- bb_display_name(session$userData$user)
    if (!nzchar(nm)) return(NULL)
    parts <- strsplit(nm, "\\s+")[[1]]
    ini <- toupper(paste(substr(parts[seq_len(min(2, length(parts)))], 1, 1), collapse = ""))
    div(class = "pill bb-user", title = paste("Signed in as", nm),
        span(class = "bb-av", ini), span(class = "bb-un", nm))
  })
  
  observeEvent(input$go_quality, {
    bslib::nav_select("main_tabs", "Version History", session = session)
  })
  
  # Last refresh card (bottom of the sidebar). "12 min ago" updates every minute.
  output$data_freshness <- renderUI({
    invalidateLater(60 * 1000, session)
    v <- last_update()
    
    if (is.null(v)) {
      return(div(class = "fr-card is-old",
                 span(class = "fr-ic", icon("database")),
                 div(class = "fr-txt",
                     span(class = "fr-label", "Data"),
                     span(class = "fr-main", "No data loaded yet"))))
    }
    
    ts <- suppressWarnings(as.POSIXct(substr(v$timestamp, 1, 19), format = "%Y-%m-%d %H:%M:%S"))
    mins <- if (is.na(ts)) NA_real_ else as.numeric(difftime(Sys.time(), ts, units = "mins"))
    
    # Green: today, amber: this week, gray: older
    tone <- if (is.na(mins) || mins >= 7 * 1440) "is-old" else if (mins >= 1440) "is-week" else "is-fresh"
    
    when <- if (is.na(ts)) "" else paste0(
      format(ts, "%b "), as.integer(format(ts, "%d")), format(ts, ", %Y \u00b7 "),
      sub("^0", "", format(ts, "%I:%M %p"))
    )
    
    tags$a(
      class = paste("fr-card", tone), href = "#", role = "button",
      title = paste0("Last import: ", v$timestamp, " (version ", v$version, "). Click for version history."),
      onclick = "Shiny.setInputValue('go_history', Date.now(), {priority: 'event'}); return false;",
      span(class = "fr-ic", icon("rotate")),
      div(class = "fr-txt",
          span(class = "fr-label", span(class = "fr-dot"), "Data updated"),
          span(class = "fr-main", if (nzchar(when)) when else substr(v$timestamp, 1, 16))),
      span(class = "fr-ver", paste0("v", v$version))
    )
  })
  
  observeEvent(input$go_history, {
    bslib::nav_select("main_tabs", "Version History", session = session)
  })
  
  # ----------------------------------------------------------
  # Search
  # ----------------------------------------------------------
  
  search_raw_d <- debounce(
    reactive({
      s <- input$global_search
      if (is.null(s)) "" else trimws(s)
    }),
    250
  )

  # The MW sliders (and the number boxes next to them) report every step of a
  # drag or every keystroke. Waiting a quarter of a second for the value to
  # settle means maps, charts and tables redraw once, not a dozen times.
  cap_range  <- debounce(reactive(input$capacity_filter), 250)
  pipe_range <- debounce(reactive(input$pipeline_mw_filter), 250)
  fc_range   <- debounce(reactive(input$fc_need), 250)
  
  apply_search <- function(df, cols) {
    term <- search_raw_d()
    
    if (!nzchar(term) || nrow(df) == 0) return(df)
    
    tokens <- parse_search_terms(term)
    if (length(tokens) == 0) return(df)
    
    cols <- intersect(cols, names(df))
    
    hay <- do.call(paste, c(
      lapply(df[cols], function(x) str_to_lower(coalesce(as.character(x), ""))),
      sep = " | "
    ))
    
    keep <- Reduce(`&`, lapply(tokens, function(t) str_detect(hay, fixed(t))))
    
    df[keep, ]
  }
  
  # Autocomplete suggestions
  observeEvent(list(raw_data(), raw_pipeline()), {
    cur_df <- raw_data()
    pl_df <- raw_pipeline()
    
    pick <- function(x, type) {
      x <- unique(as.character(x))
      x <- sort(x[!is.na(x) & nzchar(x)])
      tibble(label = x, type = rep(type, length(x)))
    }
    
    pl_city <- pl_df$City_clean[
      !is.na(pl_df$City_clean) &
        !str_ends(pl_df$City_clean, fixed(" (no city provided)"))
    ]
    
    sug <- bind_rows(
      pick(c(cur_df$Operator, pl_df$Operator), "Operator"),
      pick(c(cur_df$City, pl_city), "City"),
      pick(c(cur_df$State, pl_df$State), "State"),
      pick(c(cur_df$Country, pl_df$Country), "Country")
    )
    
    session$sendCustomMessage(
      "search_suggest",
      list(labels = unname(sug$label), types = unname(sug$type))
    )
  }, ignoreNULL = FALSE)
  
  observeEvent(input$search_selection, {
    s <- input$search_selection
    req(s$value, s$type)
    
    value <- s$value
    type  <- s$type
    
    # ---- Upcoming Capacity tab: use the pipeline's own filters ----
    if (identical(input$main_tabs, "Upcoming Capacity")) {
      pl <- raw_pipeline()
      us_states <- unique(pl$State[pl$is_us & !is.na(pl$State)])
      
      if (identical(type, "State") && value %in% us_states) {
        updateRadioButtons(session, "pipeline_scope", selected = "us")
        updateSelectizeInput(session, "pipeline_state_filter", selected = value)
        updateTextInput(session, "global_search", value = "")
        
      } else if (identical(type, "Country")) {
        updateRadioButtons(session, "pipeline_scope", selected = "global")
        updateSelectizeInput(session, "pipeline_country_filter", selected = value)
        updateTextInput(session, "global_search", value = "")
        
      } else {
        # Operator / City (and non-US states) have no dropdown on this tab,
        # so keep the selection as an exact-phrase text search instead.
        updateTextInput(session, "global_search", value = paste0('"', value, '"'))
      }
      return()
    }
    
    # ---- Data Centers tab ----
    # States live under "US only" and countries under "Global", so picking
    # one from the search box switches to the scope where its list is shown.
    # (A filter set on a hidden list would be invisible to the user.)
    d <- raw_data()
    us_states <- unique(d$State[d$is_us & !is.na(d$State)])

    if (identical(type, "State") && !value %in% us_states) {
      # Province / state outside the US: no dropdown for it, so search the text
      updateTextInput(session, "global_search", value = paste0('"', value, '"'))
      return()
    } else if (identical(type, "State")) {
      pick_location("us", state = value)
    } else if (identical(type, "Country") && identical(value, "United States")) {
      pick_location("us")
    } else if (identical(type, "Country")) {
      pick_location("global", country = value)
    } else if (identical(type, "City")) {
      updateSelectizeInput(session, "city_filter", selected = value)
    } else if (identical(type, "Operator")) {
      updateSelectizeInput(session, "operator_filter", selected = value)
    }
    
    updateTextInput(session, "global_search", value = "")
  })
  
  # ----------------------------------------------------------
  # Location filter
  # ----------------------------------------------------------
  
  apply_location_filter <- function(df) {
    # Only the list that is on screen filters: states under "US only",
    # countries under "Global". A leftover pick on the hidden list never applies.
    if (identical(input$scope, "us")) {
      df <- df %>% filter(is_us)
      
      if (length(input$state_filter) > 0) {
        df <- df %>% filter(State %in% input$state_filter)
      }
      
    } else if (length(input$country_filter) > 0) {
      df <- df %>% filter(Country %in% input$country_filter)
    }
    
    df
  }

  # A state / country chosen from the search box while the other scope is
  # showing. It is parked here, the scope is switched, and the observer below
  # applies it when it rebuilds the lists for the new scope. (Setting the
  # value directly would be wiped by that rebuild.)
  loc_pending <- new.env()
  loc_pending$state <- NULL
  loc_pending$country <- NULL

  pick_location <- function(scope, state = NULL, country = NULL) {
    if (identical(input$scope, scope)) {
      if (!is.null(state))   updateSelectizeInput(session, "state_filter", selected = state)
      if (!is.null(country)) updateSelectizeInput(session, "country_filter", selected = country)
    } else {
      loc_pending$state <- state
      loc_pending$country <- country
      updateRadioButtons(session, "scope", selected = scope)
    }
  }
  
  # ----------------------------------------------------------
  # Filter choices
  # ----------------------------------------------------------
  
  observeEvent(list(raw_data(), input$scope), {
    df <- raw_data()
    us <- identical(input$scope, "us")

    # The list on screen keeps its picks (or takes one parked by the search
    # box); the hidden list is emptied so no invisible filter is left behind.
    state_sel   <- if (us) (loc_pending$state %||% isolate(input$state_filter)) else character(0)
    country_sel <- if (us) character(0) else (loc_pending$country %||% isolate(input$country_filter))
    loc_pending$state <- NULL
    loc_pending$country <- NULL
    
    updateSelectizeInput(
      session, "state_filter",
      choices = sort(unique(df$State[df$is_us & !is.na(df$State)])),
      selected = state_sel %||% character(0),
      server = TRUE
    )
    
    updateSelectizeInput(
      session, "country_filter",
      choices = sort(unique(df$Country[!df$is_us & !is.na(df$Country)])),
      selected = country_sel %||% character(0),
      server = TRUE
    )
    
    df_scoped <- if (input$scope == "us") df %>% filter(is_us) else df
    
    max_cap <- suppressWarnings(max(df_scoped$Capacity_MW_est, na.rm = TRUE))
    if (!is.finite(max_cap)) max_cap <- 100
    
    cap_slider_max(ceiling(max_cap))
    
    updateSliderInput(
      session, "capacity_filter",
      max = ceiling(max_cap),
      value = c(0, ceiling(max_cap))
    )
  }, ignoreNULL = FALSE)
  
  observeEvent(raw_pipeline(), {
    countries <- raw_pipeline() %>%
      filter(!is.na(Country), Country != "") %>%
      distinct(Country) %>%
      arrange(Country) %>%
      pull(Country)
    
    updateSelectizeInput(session, "pipeline_country_filter", choices = countries, server = TRUE)
    
    pl_states <- raw_pipeline() %>%
      filter(is_us, !is.na(State), State != "") %>%
      distinct(State) %>%
      arrange(State) %>%
      pull(State)
    
    updateSelectizeInput(session, "pipeline_state_filter", choices = pl_states, server = TRUE)
  }, ignoreNULL = FALSE)
  
  # Quarter dropdown: built from the sheet, always in date order
  observeEvent(quarter_choices(), {
    qs <- quarter_choices()
    
    updateSelectizeInput(
      session, "quarter_filter",
      choices = qs,
      selected = intersect(input$quarter_filter, qs)
    )
  }, ignoreNULL = FALSE)
  
  # "Needed by" dropdown on Find Capacity (future quarters only).
  # Keeps the current choice if it still exists, otherwise ~1 year out.
  observeEvent(pipeline_active(), {
    qs <- quarters_of(pipeline_active())
    
    if (length(qs) == 0) {
      updateSelectInput(session, "fc_when", choices = character(0))
      return()
    }
    
    sel <- input$fc_when
    if (is.null(sel) || !sel %in% qs) {
      target <- seq(today_q(), by = "3 months", length.out = 5)[5]
      sel <- qs[which.min(abs(as.numeric(quarter_to_date(qs) - target)))]
    }
    
    updateSelectInput(session, "fc_when", choices = qs, selected = sel)
  }, ignoreNULL = FALSE)
  
  observeEvent(
    list(raw_data(), input$scope, input$state_filter, input$country_filter),
    {
      df <- apply_location_filter(raw_data())
      
      freezeReactiveValue(input, "city_filter")
      
      updateSelectizeInput(
        session, "city_filter",
        choices = sort(unique(df$City_clean)),
        server = TRUE
      )
    },
    ignoreNULL = FALSE
  )
  
  observeEvent(
    list(raw_data(), input$scope, input$state_filter,
         input$country_filter, input$city_filter),
    {
      df <- apply_location_filter(raw_data())
      
      if (length(input$city_filter) > 0) {
        df <- df %>% filter(City_clean %in% input$city_filter)
      }
      
      freezeReactiveValue(input, "operator_filter")
      
      updateSelectizeInput(
        session, "operator_filter",
        choices = sort(unique(df$Operator)),
        server = TRUE
      )
    },
    ignoreNULL = FALSE
  )
  
  # ----------------------------------------------------------
  # Sidebar helpers
  # ----------------------------------------------------------
  
  output$sb_summary <- renderUI({
    if (identical(input$main_tabs, "Find Capacity")) return(NULL)
    
    if (identical(input$main_tabs, "Upcoming Capacity")) {
      n <- nrow(filtered_pipeline())
      total <- nrow(pipeline_base())
      label <- "upcoming entries"
    } else {
      n <- nrow(filtered())
      total <- nrow(raw_data())
      label <- "sites"
    }
    
    pct <- if (total > 0) round(100 * n / total) else 0
    is_filtered <- n < total
    
    div(
      class = "sb-summary",
      div(class = "sb-summary-top",
          div(class = "sb-summary-main",
              tags$b(fmt(n)), paste0(" of ", fmt(total), " ", label)),
          span(class = paste("sb-summary-tag", if (is_filtered) "is-filtered"),
               if (is_filtered) paste0(pct, "% shown") else "Showing all")),
      div(class = "sb-summary-bar", span(style = sprintf("width:%d%%", as.integer(pct))))
    )
  })
  
  # Status pill on the Upcoming Capacity "Location" card
  output$pipeline_loc_status <- renderUI({
    us <- identical(input$pipeline_scope, "us")
    picked <- if (us) input$pipeline_state_filter else input$pipeline_country_filter
    n <- length(picked)
    txt <- if (n == 0) {
      if (us) "All states" else "Worldwide"
    } else if (n == 1) {
      picked
    } else {
      paste(n, if (us) "states" else "countries")
    }
    span(class = paste("pf-status", if (n > 0) "is-set"), txt)
  })
  
  output$search_status <- renderUI({
    term <- search_raw_d()
    
    if (!nzchar(term)) return(NULL)
    
    on_pipeline <- identical(input$main_tabs, "Upcoming Capacity")
    
    n <- if (on_pipeline) nrow(filtered_pipeline()) else nrow(filtered())
    
    noun <- if (on_pipeline) c("upcoming entry", "upcoming entries") else c("site", "sites")
    
    shown_term <- gsub('"', "", term, fixed = TRUE)
    
    if (n == 0) {
      div(
        class = "sb-search-status is-empty",
        icon("circle-exclamation"),
        span("No ", noun[2], " match ", tags$b(shown_term),
             ". Try fewer words or reset the other filters.")
      )
    } else {
      div(
        class = "sb-search-status",
        span(class = "sb-dot"),
        span(tags$b(fmt(n)), " ", if (n == 1) noun[1] else noun[2],
             " match ", tags$b(shown_term))
      )
    }
  })
  
  output$filter_chips <- renderUI({
    make <- function(type, vals) {
      lapply(vals, function(v) {
        tags$span(
          class = "sb-chip", v,
          tags$a(
            class = "sb-chip-x", href = "#", HTML("&times;"),
            onclick = sprintf(
              "Shiny.setInputValue('remove_chip', {type:'%s', value:%s}, {priority:'event'}); return false;",
              type, jsonlite::toJSON(v, auto_unbox = TRUE)
            )
          )
        )
      })
    }
    
    chips <- c(
      # only the list that applies in the current scope gets chips
      make("state", if (identical(input$scope, "us")) input$state_filter),
      make("country", if (!identical(input$scope, "us")) input$country_filter),
      make("city", input$city_filter),
      make("operator", input$operator_filter)
    )
    
    if (length(chips) == 0) return(NULL)
    
    div(class = "sb-chips", chips)
  })
  
  observeEvent(input$remove_chip, {
    id <- switch(
      input$remove_chip$type,
      state = "state_filter",
      country = "country_filter",
      city = "city_filter",
      operator = "operator_filter"
    )
    req(id)   # ignore anything that is not one of the four filters

    updateSelectizeInput(
      session, id,
      selected = setdiff(input[[id]], input$remove_chip$value)
    )
  })
  
  # Highlight toggle
  highlight_on <- reactiveVal(FALSE)
  
  observeEvent(input$highlight_toggle, {
    highlight_on(!highlight_on())
  })
  
  observeEvent(highlight_on(), {
    session$sendCustomMessage("hl_state", highlight_on())
  }, ignoreInit = TRUE)
  
  # Slider <-> typed number boxes
  sync_range <- function(id, max_fn) {
    lo_id <- paste0(id, "_lo")
    hi_id <- paste0(id, "_hi")
    
    observeEvent(input[[id]], {
      updateNumericInput(session, lo_id, value = input[[id]][1])
      updateNumericInput(session, hi_id, value = input[[id]][2])
    })
    
    observeEvent(list(input[[lo_id]], input[[hi_id]]), {
      lo <- input[[lo_id]]
      hi <- input[[hi_id]]
      req(is.numeric(lo), is.numeric(hi), is.finite(lo), is.finite(hi))
      
      mx <- max_fn()
      a <- min(max(min(lo, hi), 0), mx)
      b <- min(max(max(lo, hi), 0), mx)
      
      if (a != lo || b != hi) {
        updateNumericInput(session, lo_id, value = a)
        updateNumericInput(session, hi_id, value = b)
      }
      
      cur_val <- input[[id]]
      if (is.null(cur_val) || abs(cur_val[1] - a) > 1e-9 || abs(cur_val[2] - b) > 1e-9) {
        updateSliderInput(session, id, value = c(a, b))
      }
    }, ignoreInit = TRUE)
  }
  
  sync_range("capacity_filter", cap_slider_max)
  sync_range("pipeline_mw_filter", pipe_slider_max)
  
  # ----------------------------------------------------------
  # Reset
  # ----------------------------------------------------------
  
  observeEvent(input$reset_filters, {
    updateRadioButtons(session, "scope", selected = "global")
    updateRadioButtons(session, "pipeline_scope", selected = "global")
    updateRadioButtons(session, "donut_by", selected = "country")
    updateCheckboxInput(session, "pipeline_include_past", value = FALSE)
    
    for (id in c("state_filter", "country_filter", "city_filter",
                 "operator_filter", "pipeline_country_filter",
                 "pipeline_state_filter", "quarter_filter")) {
      updateSelectizeInput(session, id, selected = character(0))
    }
    
    highlight_on(FALSE)
    pipeline_regions(character(0))
    updateTextInput(session, "global_search", value = "")
    
    gmax <- suppressWarnings(max(raw_data()$Capacity_MW_est, na.rm = TRUE))
    if (!is.finite(gmax)) gmax <- 100
    
    updateSliderInput(session, "capacity_filter",
                      max = ceiling(gmax), value = c(0, ceiling(gmax)))
    
    pmax_mw <- suppressWarnings(max(raw_pipeline()$MW_available, na.rm = TRUE))
    if (!is.finite(pmax_mw)) pmax_mw <- 100
    
    updateSliderInput(session, "pipeline_mw_filter",
                      max = ceiling(pmax_mw), value = c(0, ceiling(pmax_mw)))
  })
  
  # ----------------------------------------------------------
  # Current-site filtering
  # ----------------------------------------------------------
  
  filtered <- reactive({
    df <- apply_location_filter(raw_data())
    
    if (length(input$city_filter) > 0) {
      df <- df %>% filter(City_clean %in% input$city_filter)
    }
    
    if (length(input$operator_filter) > 0) {
      df <- df %>% filter(Operator %in% input$operator_filter)
    }
    
    df <- apply_search(df, c("Operator", "City_clean", "State", "Country",
                             "Region", "Cooling", "Notes", "Contacts"))
    
    rng <- cap_range()
    req(length(rng) == 2)

    df %>%
      filter(
        is.na(Capacity_MW_est) |
          (Capacity_MW_est >= rng[1] & Capacity_MW_est <= rng[2])
      )
  })
  
  # ----------------------------------------------------------
  # Pipeline filtering (independent of the Data Centers filters;
  # the search bar applies to both tabs)
  # ----------------------------------------------------------
  
  # Selected regions (empty = all regions)
  pipeline_regions <- reactiveVal(character(0))
  
  # US only -> US sub-regions; Global -> United States + world regions
  region_field <- reactive({
    if (identical(input$pipeline_scope, "us")) "Region_Group" else "Region_World"
  })
  
  # Every Upcoming Capacity filter except Region. The region tiles count
  # from this, so each tile shows what you'd get by turning it on.
  # All Upcoming Capacity filters except Region (and, if asked, except Quarter)
  pipeline_apply_filters <- function(df, use_quarters = TRUE) {
    
    if (identical(input$pipeline_scope, "us")) {
      df <- df %>% filter(is_us)
      
      if (length(input$pipeline_state_filter) > 0) {
        df <- df %>% filter(State %in% input$pipeline_state_filter)
      }
    } else if (length(input$pipeline_country_filter) > 0) {
      df <- df %>% filter(Country %in% input$pipeline_country_filter)
    }
    
    if (use_quarters && length(input$quarter_filter) > 0) {
      df <- df %>% filter(Quarter %in% input$quarter_filter)
    }
    
    rng <- pipe_range()
    if (length(rng) == 2) {
      df <- df %>%
        filter(MW_available >= rng[1] & MW_available <= rng[2])
    }
    
    apply_search(df, c("Operator", "City_clean", "State", "Country",
                       "Region", "Region_Group", "Quarter"))
  }
  
  pipeline_pre_region <- reactive(pipeline_apply_filters(pipeline_base()))
  
  filtered_pipeline <- reactive({
    df <- pipeline_pre_region()
    sel <- pipeline_regions()
    if (length(sel) > 0) df <- df[df[[region_field()]] %in% sel, ]
    df %>% arrange(Quarter_Date, Operator, Country, State, City_clean)
  })
  
  # ---- Region tiles ----
  pipeline_region_stats <- reactive({
    base <- pipeline_base()
    fld <- region_field()
    regs <- if (fld == "Region_Group") {
      client_region_order(base$Region_Group[base$is_us])
    } else {
      world_region_order(base$Region_World)
    }
    if (length(regs) == 0) {
      return(tibble(Region = character(), n = integer(), mw = double()))
    }
    st <- pipeline_pre_region() %>%
      group_by(Region = .data[[fld]]) %>%
      summarise(n = n(), mw = sum(MW_available, na.rm = TRUE), .groups = "drop")
    tibble(Region = regs) %>%
      left_join(st, by = "Region") %>%
      mutate(n = coalesce(n, 0L), mw = coalesce(mw, 0))
  })
  
  output$pipeline_region_picker <- renderUI({
    st <- pipeline_region_stats()
    if (nrow(st) == 0) return(NULL)
    
    sel <- intersect(pipeline_regions(), st$Region)
    cols <- region_tile_colors(st$Region)
    mx <- max(st$mw, 1)
    mw_short <- function(x) if (x > 0 && x < 1) fmt_cap(x) else paste(fmt(x), "MW")
    
    tile <- function(i) {
      r <- st$Region[i]
      on <- r %in% sel
      empty <- st$n[i] == 0 && !on
      nm <- sub("^USA\\s*\u2013\\s*", "", r)
      w <- if (st$mw[i] > 0) max(4L, as.integer(round(100 * st$mw[i] / mx))) else 0L
      tags$button(
        type = "button",
        class = paste("rg-tile", if (on) "is-on", if (empty) "is-empty"),
        style = paste0("--rg:", cols[i]),
        `data-region` = r,
        `aria-pressed` = if (on) "true" else "false",
        title = paste0(r, ": ", st$n[i], if (st$n[i] == 1) " entry, " else " entries, ",
                       mw_short(st$mw[i]), " with the other filters applied"),
        div(class = "rg-top",
            span(class = "rg-dot"),
            span(class = "rg-name", nm),
            span(class = "rg-check", icon("check"))),
        div(class = "rg-bar", span(style = sprintf("width:%d%%", w))),
        div(class = "rg-meta",
            span(tags$b(st$n[i]), if (st$n[i] == 1) " entry" else " entries"),
            span(mw_short(st$mw[i])))
      )
    }
    
    grid_cls <- paste("rg-grid", if (length(sel)) "has-sel")
    
    tagList(
      div(class = "rg-head",
          span(class = "sb-section-label", "Region"),
          if (length(sel)) {
            tags$button(type = "button", class = "rg-clear", icon("xmark"), "Clear")
          } else {
            span(class = "rg-status", "All regions")
          }),
      div(class = grid_cls, lapply(seq_len(nrow(st)), tile)),
      div(class = "rg-hint",
          if (length(sel)) span(tags$b(length(sel)), paste0(" of ", nrow(st), " selected \u00b7 ")),
          span(tags$kbd("Alt"), " + click to show only one"))
    )
  })
  
  observeEvent(input$pipeline_region_toggle, {
    t <- input$pipeline_region_toggle
    r <- t$region
    req(r)
    sel <- pipeline_regions()
    new <- if (isTRUE(t$only)) {
      if (identical(sel, r)) character(0) else r
    } else if (r %in% sel) {
      setdiff(sel, r)
    } else {
      c(sel, r)
    }
    pipeline_regions(if (region_field() == "Region_Group") client_region_order(new)
                     else world_region_order(new))
  })
  
  observeEvent(input$pipeline_region_clear, pipeline_regions(character(0)))
  
  # US only and Global use different region lists, so switching clears the pick
  observeEvent(input$pipeline_scope, pipeline_regions(character(0)), ignoreInit = TRUE)
  
  observeEvent(raw_pipeline(), {
    max_mw <- suppressWarnings(max(raw_pipeline()$MW_available, na.rm = TRUE))
    if (!is.finite(max_mw)) max_mw <- 100
    
    pipe_slider_max(ceiling(max_mw))
    
    updateSliderInput(session, "pipeline_mw_filter",
                      max = ceiling(max_mw), value = c(0, ceiling(max_mw)))
  }, ignoreNULL = FALSE)
  
  # ---- Quarter grid: one row per year, Q1-Q4 cells with MW arriving ----
  
  # MW per quarter with every other filter (incl. Region) applied
  quarter_stats <- reactive({
    df <- pipeline_apply_filters(pipeline_base(), use_quarters = FALSE)
    sel <- pipeline_regions()
    if (length(sel) > 0) df <- df[df[[region_field()]] %in% sel, ]
    df %>%
      group_by(Quarter) %>%
      summarise(n = n(), mw = sum(MW_available, na.rm = TRUE), .groups = "drop")
  })
  
  output$quarter_status <- renderUI({
    sel <- input$quarter_filter %||% character(0)
    if (length(sel) == 0) {
      lbl <- if (isTRUE(input$pipeline_include_past)) "All quarters" else "All upcoming"
      return(span(class = "pf-status", lbl))
    }
    tagList(
      span(class = "pf-status is-set",
           if (length(sel) == 1) sel else paste(length(sel), "quarters")),
      tags$button(type = "button", class = "pf-clear qg-clear",
                  title = "Clear quarters", icon("xmark"))
    )
  })
  
  output$quarter_grid <- renderUI({
    qs <- quarter_choices()
    if (length(qs) == 0) {
      return(div(class = "sb-note", icon("calendar-xmark"), span("No upcoming quarters in the sheet.")))
    }
    
    sel <- input$quarter_filter %||% character(0)
    st <- quarter_stats()
    mx <- max(st$mw, 1)
    now_q <- quarter_label(today_q())
    mw_short <- function(x) if (x <= 0) "–" else if (x < 1) fmt_cap(x) else paste(fmt(x), "MW")
    
    yrs <- unique(format(quarter_to_date(qs), "%Y"))
    
    rows <- lapply(yrs, function(y) {
      year_qs <- qs[startsWith(qs, "Q") & substr(qs, 4, 7) == y]
      n_on <- sum(year_qs %in% sel)
      y_mw <- sum(st$mw[st$Quarter %in% year_qs])
      
      cells <- lapply(1:4, function(k) {
        q <- paste0("Q", k, " ", y)
        if (!q %in% qs) {
          return(div(class = "qg-cell is-none", `aria-hidden` = "true",
                     span(class = "qg-q", paste0("Q", k))))
        }
        i <- match(q, st$Quarter)
        mw <- if (is.na(i)) 0 else st$mw[i]
        n <- if (is.na(i)) 0L else st$n[i]
        on <- q %in% sel
        h <- if (mw > 0) max(8L, as.integer(round(100 * mw / mx))) else 0L
        tags$button(
          type = "button",
          class = paste("qg-cell", if (on) "is-on", if (mw <= 0) "is-zero",
                        if (identical(q, now_q)) "is-now",
                        if (quarter_to_date(q) < today_q()) "is-past"),
          style = sprintf("--h:%d%%", h),
          `data-q` = q,
          `aria-pressed` = if (on) "true" else "false",
          title = paste0(q, ": ", n, if (n == 1) " entry, " else " entries, ", mw_short(mw)),
          span(class = "qg-q", paste0("Q", k)),
          span(class = "qg-mw", mw_short(mw))
        )
      })
      
      div(class = "qg-row",
          tags$button(
            type = "button",
            class = paste("qg-year",
                          if (n_on > 0 && n_on == length(year_qs)) "is-on"
                          else if (n_on > 0) "is-partial"),
            `data-year` = y,
            title = paste0("Select all of ", y, " (", mw_short(y_mw), ")"),
            y, tags$small(mw_short(y_mw))),
          cells)
    })
    
    tagList(
      div(class = paste("qg", if (length(sel)) "has-sel"), rows),
      div(class = "qg-hint", "Click a year for all 4 quarters · ",
          tags$kbd("Shift"), " + click for a range")
    )
  })
  
  quarter_anchor <- reactiveVal(NULL)
  
  observeEvent(input$quarter_toggle, {
    t <- input$quarter_toggle
    q <- t$q
    req(q)
    qs <- quarter_choices()
    sel <- input$quarter_filter %||% character(0)
    anchor <- quarter_anchor()
    
    new_sel <- if (isTRUE(t$shift) && !is.null(anchor) && anchor %in% qs) {
      i <- match(c(anchor, q), qs)
      union(sel, qs[min(i):max(i)])
    } else if (q %in% sel) {
      setdiff(sel, q)
    } else {
      c(sel, q)
    }
    
    quarter_anchor(q)
    updateSelectizeInput(session, "quarter_filter", selected = qs[qs %in% new_sel])
  })
  
  observeEvent(input$quarter_clear, {
    quarter_anchor(NULL)
    updateSelectizeInput(session, "quarter_filter", selected = character(0))
  })
  
  observeEvent(input$year_toggle, {
    y <- input$year_toggle$year
    qs <- quarter_choices()
    year_qs <- qs[format(quarter_to_date(qs), "%Y") == y]
    selected <- input$quarter_filter %||% character(0)
    
    new_sel <- if (all(year_qs %in% selected)) {
      setdiff(selected, year_qs)
    } else {
      union(selected, year_qs)
    }
    
    updateSelectizeInput(session, "quarter_filter", selected = qs[qs %in% new_sel])
  })
  
  output$past_note <- renderUI({
    if (isTRUE(input$pipeline_include_past)) return(NULL)
    
    pl <- raw_pipeline()
    n_past <- sum(!is.na(pl$Quarter_Date) & pl$Quarter_Date < today_q())
    
    if (n_past == 0) return(NULL)
    
    div(
      class = "sb-note",
      icon("clock-rotate-left"),
      span(paste0(
        n_past, if (n_past == 1) " entry dated" else " entries dated",
        " before ", quarter_label(today_q()), " ",
        if (n_past == 1) "is" else "are", " hidden."
      ))
    )
  })
  
  # ----------------------------------------------------------
  # "Coming soon" highlight logic
  # ----------------------------------------------------------
  
  # The highlight window runs from the current quarter through the quarter
  # picked on the timeline strip (input$hl_through, e.g. "Q4 2027").
  hl_end <- reactive({
    q <- input$hl_through
    d <- if (is.null(q)) as.Date(NA) else quarter_to_date(q)
    if (is.na(d)) d <- seq(today_q(), by = "3 months", length.out = 8)[8]
    d
  })
  
  hl_label <- reactive({
    q <- input$hl_through
    if (is.null(q)) "within 8 quarters" else paste("through", q)
  })
  
  upcoming_soon_keys <- reactive({
    pl <- pipeline_active()
    
    if (nrow(pl) == 0) return(character(0))
    
    end_q <- hl_end()
    
    pl %>%
      filter(Quarter_Date <= end_q) %>%
      mutate(key = paste(Operator, City_clean, State, Country, sep = "|")) %>%
      pull(key) %>%
      unique()
  })
  
  # Timeline strip: one bar per quarter from now to the last quarter in the data.
  # Built from the data, so it never needs manual updating. Clicking/dragging is
  # handled in JavaScript (no re-render), which reports the choice as input$hl_through.
  output$hl_timeline <- renderUI({
    pl <- pipeline_active()
    if (nrow(pl) == 0) return(NULL)
    
    last_q <- max(pl$Quarter_Date, na.rm = TRUE)
    qs <- seq(today_q(), last_q, by = "3 months")
    
    q_df <- tibble(Quarter_Date = qs, Quarter = quarter_label(qs)) %>%
      left_join(
        pl %>%
          group_by(Quarter_Date) %>%
          summarise(MW = sum(MW_available, na.rm = TRUE), .groups = "drop"),
        by = "Quarter_Date"
      ) %>%
      mutate(MW = coalesce(MW, 0))
    
    n <- nrow(q_df)
    mx <- max(q_df$MW, 1)
    default_idx <- min(7L, n - 1L)
    
    cols <- lapply(seq_len(n), function(i) {
      r <- q_df[i, ]
      qn <- substr(r$Quarter, 1, 2)
      yr <- substr(r$Quarter, 6, 7)
      show_year <- i == 1 || qn == "Q1"
      
      tags$button(
        type = "button", class = "tl-col",
        `data-q` = r$Quarter, `data-mw` = round(r$MW, 1),
        title = paste0(r$Quarter, " \u00b7 ", fmt(r$MW), " MW arriving"),
        `aria-label` = paste0("Highlight through ", r$Quarter, ", ", fmt(r$MW), " MW arriving"),
        div(class = "tl-bar",
            div(class = "tl-fill",
                style = sprintf("height:%d%%", as.integer(max(6, round(100 * r$MW / mx)))))),
        span(class = "tl-q", qn),
        span(class = "tl-y", if (show_year) paste0("'", yr) else HTML("&nbsp;"))
      )
    })
    
    div(
      id = "hl_tl_wrap", class = "hl-tl", `data-default` = default_idx,
      div(
        class = "tl-head",
        span(class = "tl-title", "Highlight window"),
        div(class = "tl-chips",
            tags$button(type = "button", class = "tl-chip", `data-n` = "4", "4Q"),
            tags$button(type = "button", class = "tl-chip", `data-n` = "8", "8Q"),
            tags$button(type = "button", class = "tl-chip", `data-n` = "99", "All"))
      ),
      div(class = "tl-strip", cols),
      div(id = "hl_tl_read", class = "tl-read", "")
    )
  })
  
  # Count of sites in view with capacity arriving inside the chosen window
  output$hl_count <- renderText({
    keys <- upcoming_soon_keys()
    n <- filtered() %>%
      mutate(key = paste(Operator, City_clean, State, Country, sep = "|")) %>%
      filter(key %in% keys) %>%
      nrow()
    paste0(fmt(n), if (n == 1) " site" else " sites", " coming soon")
  })
  
  # ==========================================================
  # KPI tiles
  # ==========================================================
  
  # na.rm: a row with a blank operator or city is not an extra operator / city
  output$vb_operators <- renderText(n_distinct(filtered()$Operator, na.rm = TRUE))
  output$vb_cities <- renderText(n_distinct(filtered()$City_clean, na.rm = TRUE))
  output$vb_capacity <- renderText(fmt(sum(filtered()$Capacity_MW_est, na.rm = TRUE)))
  
  output$vb_pipeline_entries <- renderText(nrow(filtered_pipeline()))
  output$vb_pipeline_sites <- renderText({
    filtered_pipeline() %>%
      distinct(Operator, City_clean, State, Country) %>%
      nrow()
  })
  output$vb_pipeline_mw <- renderText(fmt(sum(filtered_pipeline()$MW_available, na.rm = TRUE)))
  
  # ==========================================================
  # MAP READINESS
  #   Maps on tabs that have not been opened yet do not exist in the
  #   browser. Leaflet reports its zoom/bounds as soon as a map is
  #   built, so we only start sending proxy updates after that.
  # ==========================================================
  
  pipeline_map_ready <- reactiveVal(FALSE)
  fc_map_ready <- reactiveVal(FALSE)
  
  observe({
    if (!is.null(input$pipeline_map_zoom) || !is.null(input$pipeline_map_bounds)) {
      pipeline_map_ready(TRUE)
    }
  })
  
  observe({
    if (!is.null(input$fc_map_zoom) || !is.null(input$fc_map_bounds)) {
      fc_map_ready(TRUE)
    }
  })
  
  # ==========================================================
  # DATA CENTERS MAP
  # ==========================================================
  
  output$map <- renderLeaflet({
    # Open on the view that matches the Global / US only switch (Global by
    # default = whole world). It used to always open on the USA.
    us <- identical(isolate(input$scope), "us")

    base_leaflet() %>%
      setView(
        lng = if (us) -98.5 else -20,
        lat = if (us) 39.5 else 25,
        zoom = if (us) 4 else 2
      ) %>%
      addEasyButton(reset_view_button("map_reset"))
  })
  
  reset_map_view <- function() {
    proxy <- leafletProxy("map")
    
    if (identical(input$scope, "us")) {
      proxy %>% setView(lng = -98.5, lat = 39.5, zoom = 4)
    } else {
      proxy %>% setView(lng = -20, lat = 25, zoom = 2)
    }
  }
  
  reset_pipeline_view <- function() {
    req(isTRUE(pipeline_map_ready()))
    proxy <- leafletProxy("pipeline_map")
    
    if (identical(input$pipeline_scope, "us")) {
      proxy %>% setView(lng = -98.5, lat = 39.5, zoom = 4)
    } else {
      proxy %>% setView(lng = -20, lat = 25, zoom = 2)
    }
  }
  
  observeEvent(input$pipeline_scope, reset_pipeline_view(), ignoreInit = TRUE)
  observeEvent(input$scope, reset_map_view(), ignoreInit = TRUE)
  observeEvent(input$map_reset, reset_map_view())
  observeEvent(input$pipeline_map_reset, reset_pipeline_view())
  
  # Searching zooms the map to the matching sites; clearing resets the view
  observeEvent(search_raw_d(), {
    req(identical(input$main_tabs, "Data Centers"))
    
    if (!nzchar(search_raw_d())) {
      reset_map_view()
      return()
    }
    
    pts <- filtered() %>% filter(!is.na(Latitude), !is.na(Longitude))
    
    if (nrow(pts) == 0) return()
    
    leafletProxy("map") %>% fit_points(pts$Latitude, pts$Longitude)
  }, ignoreInit = TRUE)
  
  # Markers: heat colour + size by MW, gray = no capacity info,
  # orange = arriving in the highlight window (when highlight is on)
  observe({
    n_in_view <- nrow(filtered())
    df <- filtered() %>% filter(!is.na(Latitude), !is.na(Longitude))
    
    keys <- upcoming_soon_keys()
    
    # Spread rows that share identical coordinates into a small ring (~250 m)
    df <- df %>%
      arrange(Operator, City_clean) %>%
      group_by(Latitude, Longitude) %>%
      mutate(
        point_n = n(),
        point_i = row_number(),
        angle = if_else(point_n > 1, 2 * pi * (point_i - 1) / point_n, 0),
        off_km = if_else(point_n > 1, 0.25, 0),
        map_lat = Latitude + (off_km / 111.32) * sin(angle),
        map_lng = Longitude + (off_km / (111.32 * pmax(cos(Latitude * pi / 180), 0.2))) * cos(angle)
      ) %>%
      ungroup() %>%
      mutate(
        key = paste(Operator, City_clean, State, Country, sep = "|"),
        is_upcoming_soon = if (isTRUE(highlight_on())) key %in% keys else FALSE,
        
        has_capacity = !is.na(Capacity_MW_est) & Capacity_MW_est > 0,
        is_zero      = !is.na(Capacity_MW_est) & Capacity_MW_est == 0,
        no_info      = is.na(Capacity_MW_est),
        
        # Show the MW estimate line when it adds something to the raw text
        has_est = !is.na(Capacity_MW_est),
        show_est = has_est & (
          abs(coalesce(Capacity_MW_max, Capacity_MW_est) -
                coalesce(Capacity_MW_min, Capacity_MW_est)) >= 0.05 |
            !is.na(Capacity_Flag)
        ),
        est_txt = esc_html(mw_range_txt(Capacity_MW_est, Capacity_MW_min, Capacity_MW_max)),
        
        op_txt = esc_html(coalesce(Operator, "Unknown operator")),
        city_txt = esc_html(coalesce(City_clean, "")),
        place_txt = esc_html(
          if_else(is.na(State) | State == "", coalesce(Country, ""), State)
        ),
        cap_txt = esc_html(coalesce(Capacity, "No info")),
        cool_txt = esc_html(coalesce(Cooling, "Unknown")),
        notes_txt = esc_html(coalesce(Notes, "")),
        popup_html = paste0(
          "<div style='min-width:200px; max-width:280px'>",
          "<b>", op_txt, "</b><br>",
          city_txt, ", ", place_txt, "<br>",
          "Capacity: ", cap_txt,
          if_else(show_est, paste0("<br>Estimate: ", est_txt), ""),
          if_else(
            !is.na(Capacity_Flag),
            "<br><span style='color:#B45309'>&#9888; Capacity text needs review</span>",
            ""
          ),
          if_else(is.na(Cooling), "", paste0("<br>Cooling: ", cool_txt)),
          # Native <details>: the browser keeps it closed until it is clicked
          if_else(
            is.na(Notes) | Notes == "", "",
            paste0(
              "<details class='map-note'>",
              "<summary><span class='map-note-i'>i</span>Notes</summary>",
              "<div class='map-note-body'>", notes_txt, "</div>",
              "</details>"
            )
          ),
          if_else(
            is_upcoming_soon,
            "<br><b style='color:#F59E0B'>Capacity coming available soon - see Upcoming Capacity tab</b>",
            ""
          ),
          "</div>"
        ),
        label_txt = paste0(
          op_txt, " \u2014 ", city_txt,
          if_else(has_est, paste0(" \u00b7 ", est_txt), "")
        )
      )
    
    proxy <- leafletProxy("map") %>%
      clearMarkers() %>%
      clearMarkerClusters() %>%
      clearControls()
    
    if (nrow(df) == 0) {
      proxy %>% addControl(
        html = map_empty_html(
          if (n_in_view == 0) "No sites match the current search and filters."
          else "The matching sites have no map location yet."
        ),
        position = "bottomleft", className = ""
      )
      return()
    }
    
    cap_vals <- df$Capacity_MW_est[df$has_capacity]
    min_mw <- suppressWarnings(min(cap_vals, na.rm = TRUE))
    max_mw <- suppressWarnings(max(cap_vals, na.rm = TRUE))
    if (!is.finite(min_mw)) min_mw <- 0
    if (!is.finite(max_mw)) max_mw <- min_mw + 1
    if (min_mw == max_mw) max_mw <- min_mw + 1
    
    pal <- colorNumeric(
      palette = c("#1E3A8A", "#3B82F6", "#22D3EE", "#E0F2FE"),
      domain = c(min_mw, max_mw),
      na.color = "#9CA3AF"
    )
    
    heat_val <- ifelse(df$has_capacity, df$Capacity_MW_est, NA_real_)
    
    df <- df %>%
      mutate(
        radius = if_else(
            has_capacity,
            6 + 12 * sqrt(pmax(0, (coalesce(Capacity_MW_est, min_mw) - min_mw) / (max_mw - min_mw))),
            6
          ),
        fill_col = case_when(
          is_upcoming_soon ~ "#F59E0B",
          has_capacity     ~ pal(heat_val),
          is_zero          ~ "#E5E7EB",
          TRUE             ~ "#9CA3AF"
        ),
        border_col = case_when(
          is_upcoming_soon ~ "#FCD34D",
          has_capacity     ~ "#BFDBFE",
          TRUE             ~ "#D1D5DB"
        )
      ) %>%
      arrange(desc(has_capacity), desc(Capacity_MW_est))
    
    proxy %>%
      addCircleMarkers(
        data = df,
        lng = ~map_lng,
        lat = ~map_lat,
        radius = ~radius,
        stroke = TRUE,
        weight = 1.5,
        color = ~border_col,
        fillColor = ~fill_col,
        fillOpacity = 0.85,
        popup = ~popup_html,
        label = ~lapply(label_txt, htmltools::HTML),
        clusterOptions = markerClusterOptions(
          disableClusteringAtZoom = 14,
          spiderfyOnMaxZoom = FALSE,
          maxClusterRadius = 40,
          iconCreateFunction = JS(CLUSTER_ICON_JS)
        )
      )
    
    any_gray <- any(df$no_info)
    any_orange <- any(df$is_upcoming_soon)
    
    legend_html <- paste0(
      "<div class='dc-legend'>",
      
      if (length(cap_vals) > 0) paste0(
        "<div class='dc-legend-title'>Current capacity</div>",
        "<div class='dc-legend-bar'></div>",
        "<div class='dc-legend-scale'><span>",
        format(round(min_mw), big.mark = ","), " MW</span><span>",
        format(round(max_mw), big.mark = ","), " MW</span></div>"
      ) else "",
      
      if (any_gray) paste0(
        "<div class='dc-legend-row'>",
        "<span class='dc-legend-dot' style='background:#9CA3AF'></span>",
        "No info</div>"
      ) else "",
      
      if (any_orange) paste0(
        "<div class='dc-legend-row'>",
        "<span class='dc-legend-dot' style='background:#F59E0B'></span>",
        "Coming online ", hl_label(), "</div>"
      ) else "",
      
      "</div>"
    )
    
    proxy %>% addControl(html = legend_html, position = "bottomright", className = "")
  })
  
  # ==========================================================
  # DATA CENTERS CHARTS
  # ==========================================================
  
  # ---- 3D globe: one dot per location, sized and coloured by MW ----
  output$globe_chart <- renderPlotly({
    df <- filtered() %>%
      filter(!is.na(Latitude), !is.na(Longitude), !is.na(Capacity_MW_est), Capacity_MW_est > 0) %>%
      group_by(Latitude, Longitude) %>%
      summarise(
        MW = sum(Capacity_MW_est, na.rm = TRUE),
        Sites = n(),
        Operators = n_distinct(Operator, na.rm = TRUE),
        Place = paste(na.omit(unique(c(first(City_clean), first(Country)))), collapse = ", "),
        .groups = "drop"
      )
    
    if (nrow(df) == 0) return(empty_plot("No capacity matches the current search and filters."))
    
    mw_max <- max(df$MW, 1)
    df <- df %>%
      mutate(
        dot = 7 + 20 * sqrt(MW / mw_max),
        hover = paste0(
          "<b>", Place, "</b><br>", fmt(MW), " MW est.<br>",
          Sites, if_else(Sites == 1L, " site", " sites"), " / ",
          Operators, if_else(Operators == 1L, " operator", " operators")
        )
      )
    
    globe_plot(df, GLOBE_SCALE_CYAN)
  })
  
  # ---- Same globe for the Upcoming Capacity tab: MW arriving, amber ----
  output$pipeline_globe <- renderPlotly({
    tryCatch({
    df <- pipeline_map_df()
    if (nrow(df) == 0) return(empty_plot("No upcoming capacity matches the current search and filters."))
    
    df <- df %>%
      filter(!is.na(map_base_lat), !is.na(map_base_lng), !is.na(MW_available), MW_available > 0) %>%
      group_by(Latitude = map_base_lat, Longitude = map_base_lng) %>%
      summarise(
        MW = sum(MW_available, na.rm = TRUE),
        Entries = n(),
        Operators = n_distinct(Operator, na.rm = TRUE),
        First = Quarter[order(Quarter_Date)][1],
        Last = Quarter[order(Quarter_Date, decreasing = TRUE)][1],
        Place = paste(na.omit(unique(c(first(City_clean), first(Country)))), collapse = ", "),
        .groups = "drop"
      )
    
    if (nrow(df) == 0) return(empty_plot("No upcoming capacity matches the current search and filters."))
    
    df$hover <- paste0(
      "<b>", df$Place, "</b><br>", fmt_mw(round(df$MW, 1)), " MW arriving<br>",
      if_else(is.na(df$First), "", if_else(df$First == df$Last, df$First, paste0(df$First, " to ", df$Last))),
      "<br>", df$Entries, if_else(df$Entries == 1L, " entry", " entries"), " / ",
      df$Operators, if_else(df$Operators == 1L, " operator", " operators")
    )
    globe_plot(df, GLOBE_SCALE_AMBER)
    }, error = function(e) empty_plot(paste("Globe could not be drawn:", conditionMessage(e))))
  })
  
  # ---- Top operators: animated 3D bars ----
  observe({
    df <- filtered() %>%
      filter(!is.na(Capacity_MW_est), Capacity_MW_est > 0) %>%
      mutate(
        Operator = coalesce(Operator, "Unknown operator"),
        cap_lo = coalesce(Capacity_MW_min, Capacity_MW_est),
        cap_hi = coalesce(Capacity_MW_max, Capacity_MW_est)
      ) %>%
      group_by(Operator) %>%
      summarise(
        MW = sum(Capacity_MW_est, na.rm = TRUE),
        MW_lo = sum(cap_lo, na.rm = TRUE),
        MW_hi = sum(cap_hi, na.rm = TRUE),
        Sites = n(), .groups = "drop"
      ) %>%
      arrange(desc(MW)) %>%
      slice_head(n = 10)
    
    if (nrow(df) == 0) {
      send_bars3d(session, "top_ops3d", empty = "No capacity matches the current search and filters.")
      return()
    }
    
    span <- mw_span_txt(df$MW_lo, df$MW_hi)
    tips <- paste0(
      "<b>", df$Operator, "</b><br>", fmt(df$MW), " MW est. across ",
      df$Sites, if_else(df$Sites == 1L, " site", " sites"),
      if_else(nzchar(span), paste0("<br>Range: ", span, " MW"), "")
    )
    send_bars3d(session, "top_ops3d", labels = df$Operator, values = df$MW,
                vlabels = fmt(df$MW), tips = tips)
  })
  
  # ---- Capacity share donut: by country OR by city ----
  
  # TRUE when everything in view belongs to a single country
  single_country <- reactive({
    n_distinct(na.omit(filtered()$Country)) == 1
  })
  
  # Auto-flip: one country in view -> city view; otherwise -> country view.
  # Fires only when that state changes, so a manual toggle isn't overridden.
  observeEvent(single_country(), {
    updateRadioButtons(session, "donut_by",
                       selected = if (single_country()) "city" else "country")
  }, ignoreInit = FALSE)
  
  output$donut_title <- renderText({
    if (identical(input$donut_by, "city")) "Capacity by city" else "Capacity by country"
  })
  
  # ---- Capacity share: extruded 3D donut ----
  observe({
    by_city <- identical(input$donut_by, "city")
    
    df <- filtered() %>%
      filter(!is.na(Capacity_MW_est), Capacity_MW_est > 0) %>%
      mutate(
        cap_lo = coalesce(Capacity_MW_min, Capacity_MW_est),
        cap_hi = coalesce(Capacity_MW_max, Capacity_MW_est)
      )
    
    df <- if (by_city) {
      df %>% mutate(Label = case_when(
        is.na(City_clean) ~ "Unknown",
        is_us & !is.na(State) & State != "" ~ paste0(City_clean, ", ", State),
        TRUE ~ City_clean
      ))
    } else {
      df %>% mutate(Label = coalesce(Country, "Unknown"))
    }
    
    df <- df %>%
      group_by(Label) %>%
      summarise(
        MW = sum(Capacity_MW_est, na.rm = TRUE),
        MW_lo = sum(cap_lo, na.rm = TRUE),
        MW_hi = sum(cap_hi, na.rm = TRUE),
        .groups = "drop"
      ) %>%
      arrange(desc(MW))
    
    if (nrow(df) == 0) {
      send_donut3d(session, "share3d", empty = "No capacity matches the current search and filters.")
      return()
    }
    
    if (nrow(df) > 7) {
      tail_rows <- df[8:nrow(df), ]
      df <- bind_rows(
        df %>% slice_head(n = 7),
        tibble(Label = if (by_city) "Other cities" else "Other",
               MW = sum(tail_rows$MW),
               MW_lo = sum(tail_rows$MW_lo),
               MW_hi = sum(tail_rows$MW_hi))
      )
    }
    
    span <- mw_span_txt(df$MW_lo, df$MW_hi)
    df$range_line <- ifelse(nzchar(span), paste0("Range: ", span, " MW"), "")
    
    tips <- paste0(
      "<b>", df$Label, "</b><br>", fmt(df$MW), " MW (", round(100 * df$MW / sum(df$MW)), "%)",
      if_else(nzchar(span), paste0("<br>Range: ", span, " MW"), "")
    )
    send_donut3d(session, "share3d", labels = df$Label, values = df$MW, tips = tips,
                 center_value = fmt(sum(df$MW)), center_label = "MW in view")
  })
  
  # ==========================================================
  # UPCOMING CAPACITY MAP
  #   The base map is drawn once. Filters, search and tab changes
  #   only swap the markers through leafletProxy, so there is no
  #   flicker and the user's zoom/pan is never reset.
  # ==========================================================
  
  output$pipeline_map <- renderLeaflet({
    us <- identical(isolate(input$pipeline_scope), "us")
    
    base_leaflet() %>%
      setView(
        lng = if (us) -98.5 else -20,
        lat = if (us) 39.5 else 25,
        zoom = if (us) 4 else 2
      ) %>%
      addEasyButton(reset_view_button("pipeline_map_reset"))
  })
  
  # Points for the map: country centroid fallback + small ring so stacked
  # rows at the same spot can each be clicked
  pipeline_map_df <- reactive({
    df <- filtered_pipeline()
    
    if (nrow(df) == 0) return(df)
    
    df %>%
      left_join(
        country_centroids %>%
          rename(Country_Latitude = Latitude, Country_Longitude = Longitude),
        by = "Country"
      ) %>%
      mutate(
        map_base_lat = coalesce(Latitude, Country_Latitude),
        map_base_lng = coalesce(Longitude, Country_Longitude)
      ) %>%
      group_by(map_base_lat, map_base_lng) %>%
      mutate(
        point_n = n(),
        point_i = row_number(),
        angle = if_else(point_n > 1, 2 * pi * (point_i - 1) / point_n, 0),
        offset_km = if_else(point_n > 1, 8, 0),
        map_lat = map_base_lat + (offset_km / 111.32) * sin(angle),
        map_lng = map_base_lng +
          (offset_km / (111.32 * pmax(cos(map_base_lat * pi / 180), 0.2))) * cos(angle)
      ) %>%
      ungroup() %>%
      filter(!is.na(map_lat), !is.na(map_lng), !is.na(MW_available), MW_available >= 0)
  })
  
  observe({
    req(isTRUE(pipeline_map_ready()))
    
    map_df <- pipeline_map_df()
    
    proxy <- leafletProxy("pipeline_map") %>%
      clearMarkers() %>%
      clearControls()
    
    if (nrow(map_df) == 0) {
      proxy %>% addControl(
        html = map_empty_html("No upcoming capacity matches the current search and filters."),
        position = "bottomleft", className = ""
      )
      return()
    }
    
    min_mw <- min(map_df$MW_available, na.rm = TRUE)
    max_mw <- max(map_df$MW_available, na.rm = TRUE)
    
    if (!is.finite(min_mw)) min_mw <- 0
    if (!is.finite(max_mw)) max_mw <- 1
    
    pal <- colorNumeric(
      palette = c("#1E3A8A", "#3B82F6", "#22D3EE", "#E0F2FE"),
      domain = if (min_mw == max_mw) c(min_mw, min_mw + 1) else c(min_mw, max_mw),
      na.color = "#64748B"
    )
    
    radius <- if (max_mw == min_mw) {
      rep(9, nrow(map_df))
    } else {
      6 + 12 * sqrt((map_df$MW_available - min_mw) / (max_mw - min_mw))
    }
    
    op_txt <- ifelse(is.na(map_df$Operator), "Unknown operator", esc_html(map_df$Operator))
    place_txt <- ifelse(
      is.na(map_df$City_clean) | map_df$City_clean == "",
      esc_html(map_df$Country),
      esc_html(map_df$City_clean)
    )
    state_txt <- ifelse(
      !is.na(map_df$State) & map_df$State != "",
      paste0(", ", esc_html(map_df$State)),
      ""
    )
    mw_txt <- esc_html(mw_range_txt(map_df$MW_available, map_df$MW_min, map_df$MW_max))
    
    popup_text <- paste0(
      "<div style='min-width:210px'>",
      "<b style='font-size:15px'>", op_txt, "</b><br>",
      place_txt, state_txt,
      "<br><br>",
      "<b>Coming online:</b> ", esc_html(map_df$Quarter), "<br>",
      "<b>MW available:</b> ", mw_txt,
      ifelse(is.na(map_df$Operator), "", draft_btn_html(map_df$Operator, popup = TRUE,
                     site = site_key_of(map_df$Operator, map_df$City_clean, map_df$State, map_df$Country))),
      "</div>"
    )
    
    label_text <- paste0(
      op_txt, " \u2014 ", place_txt, " \u00b7 ", esc_html(map_df$Quarter),
      " \u00b7 ", mw_txt
    )
    
    proxy %>%
      addCircleMarkers(
        lng = map_df$map_lng,
        lat = map_df$map_lat,
        radius = radius,
        stroke = TRUE,
        weight = 1.5,
        color = "#BFDBFE",
        fillColor = pal(map_df$MW_available),
        fillOpacity = 0.85,
        popup = popup_text,
        label = lapply(label_text, htmltools::HTML)
      ) %>%
      addLegend(
        position = "bottomright",
        pal = pal,
        values = map_df$MW_available,
        title = "Upcoming MW (est.)",
        opacity = 0.9,
        labFormat = labelFormat(suffix = " MW")
      )
  })
  
  # Searching zooms to the matching entries; clearing the search resets the view
  observeEvent(search_raw_d(), {
    req(identical(input$main_tabs, "Upcoming Capacity"), isTRUE(pipeline_map_ready()))
    
    if (!nzchar(search_raw_d())) {
      reset_pipeline_view()
      return()
    }
    
    pts <- pipeline_map_df()
    if (nrow(pts) == 0) return()
    
    leafletProxy("pipeline_map") %>% fit_points(pts$map_lat, pts$map_lng)
  }, ignoreInit = TRUE)
  
  # Picking states / countries / regions zooms to them; clearing them resets the view
  observeEvent(
    list(input$pipeline_state_filter, input$pipeline_country_filter, pipeline_regions()),
    {
      req(identical(input$main_tabs, "Upcoming Capacity"), isTRUE(pipeline_map_ready()))
      
      if (length(c(input$pipeline_state_filter, input$pipeline_country_filter,
                   pipeline_regions())) == 0) {
        reset_pipeline_view()
        return()
      }
      
      pts <- pipeline_map_df()
      if (nrow(pts) == 0) return()
      
      leafletProxy("pipeline_map") %>% fit_points(pts$map_lat, pts$map_lng)
    },
    ignoreInit = TRUE, ignoreNULL = FALSE
  )
  
  # ==========================================================
  # CURRENT TABLE (with notes buttons)
  # ==========================================================
  
  table_data <- reactive({
    filtered() %>%
      select(
        Operator,
        City = City_clean,
        State,
        Country,
        Region,
        Capacity,
        `Capacity (MW est.)` = Capacity_MW_est,
        Capacity_MW_min,
        Capacity_MW_max,
        Notes
      ) %>%
      # One readable range ("20–40 MW") instead of separate Min / Max columns;
      # blank when the sheet gives a single figure
      mutate(`Range` = emp_range(Capacity_MW_min, Capacity_MW_max), .after = `Capacity (MW est.)`) %>%
      select(-Capacity_MW_min, -Capacity_MW_max) %>%
      arrange(Operator, Country, State, City)
  })
  
  output$table <- renderDT({
    df <- table_data()
    
    has_note <- !is.na(df$Notes) & nzchar(df$Notes)
    
    # The (i) button carries the note text; the server turns a click into a modal.
    # Sub-title per row: "City, State"
    sub_txt <- mapply(function(ct, st) {
      paste(c(ct, st)[!is.na(c(ct, st)) & nzchar(c(ct, st))], collapse = ", ")
    }, df$City, df$State, USE.NAMES = FALSE)
    
    note_btn <- ifelse(
      has_note,
      sprintf(
        "<button type='button' class='note-btn' aria-label='View notes' title='View notes' data-title='%s' data-sub='%s' data-note='%s'>i</button>",
        htmltools::htmlEscape(coalesce(df$Operator, "Unknown operator"), attribute = TRUE),
        htmltools::htmlEscape(sub_txt, attribute = TRUE),
        htmltools::htmlEscape(coalesce(df$Notes, ""), attribute = TRUE)
      ),
      "<span class='note-none'>&ndash;</span>"
    )
    
    # Escape the text columns since the table renders HTML for the button column
    df <- df %>%
      mutate(across(
        where(is.character),
        ~ ifelse(is.na(.x), "", htmltools::htmlEscape(.x))
      ))
    
    df$Notes <- note_btn
    df$Range <- ifelse(nzchar(df$Range), df$Range, "<span class='note-none'>&ndash;</span>")
    dt <- datatable(
      df,
      rownames = FALSE,
      escape = FALSE,
      class = "compact hover",
      selection = "none",
      options = list(
        pageLength = 15,
        dom = "lfrtip",
        columnDefs = list(
          list(targets = ncol(df) - 1, orderable = FALSE, searchable = FALSE,
               className = "dt-center", width = "60px"),
          list(targets = which(names(df) == "Range") - 1, className = "dt-right")
        ),
        language = list(
          emptyTable = "No sites match the current search and filters.",
          zeroRecords = "No sites match the current search and filters."
        )
      )
    )
    
    add_color_bar(dt, df, "Capacity (MW est.)")
  })
  
  # Notes modal: only opens when an (i) button is clicked
  observeEvent(input$note_click, {
    n <- input$note_click
    req(n$note, nzchar(n$note))
    
    showModal(modalDialog(
      title = div(
        div(class = "note-modal-op", n$title),
        if (nzchar(n$sub)) div(class = "note-modal-sub", n$sub)
      ),
      div(class = "note-modal-body", n$note),
      easyClose = TRUE,
      size = "m",
      footer = modalButton("Close")
    ))
  })
  
  # ----------------------------------------------------------
  # Internal PDF (Data Centers tab). Built in the browser, so it
  # works on the published site with nothing extra on the server.
  # ----------------------------------------------------------

  # Slider range as filter text, or nothing when it covers the full range
  emp_mw_values <- function(rng, mx) {
    if (length(rng) != 2) return(character(0))
    lo_set <- rng[1] > 0
    hi_set <- rng[2] < mx
    if (lo_set && hi_set) paste0(fmt_cap(rng[1]), " – ", fmt_cap(rng[2]))
    else if (lo_set) paste0(fmt_cap(rng[1]), " and above")
    else if (hi_set) paste0("Up to ", fmt_cap(rng[2]))
    else character(0)
  }
  emp_search_values <- function() {
    s <- str_squish(gsub('"', "", search_raw_d(), fixed = TRUE))
    if (nzchar(s)) paste0("“", s, "”") else character(0)
  }

  observeEvent(input$pdf_sites, {
    df <- filtered()
    if (nrow(df) == 0) {
      showNotification("No sites in view, so there is nothing to export.", type = "warning")
      return()
    }

    us <- identical(input$scope, "us")
    filters <- list(
      emp_filter("Scope", if (us) "US only" else character(0), default = "Global"),
      emp_filter("States", if (us) input$state_filter, default = "All states"),
      emp_filter("Countries", if (!us) input$country_filter, default = "All countries"),
      emp_filter("Cities", input$city_filter, default = "All cities"),
      emp_filter("Operators", input$operator_filter, default = "All operators"),
      emp_filter("Capacity (MW)", emp_mw_values(input$capacity_filter, cap_slider_max()),
                 default = "Any size"),
      emp_filter("Search", emp_search_values(), default = "None")
    )

    showNotification("Building PDF...", duration = 3)
    emp_pdf_sites(session, df, filters)
  })
  
  # ==========================================================
  # UPCOMING CAPACITY BY QUARTER
  # ==========================================================
  
  # ---- Capacity runway: operators x quarters, drawn as a 3D skyline ----
  observe({
    df <- filtered_pipeline() %>% filter(!is.na(Quarter_Date), !is.na(MW_available))
    
    if (nrow(df) == 0) {
      send_runway(session, "runway3d", empty = "No upcoming capacity matches the current search and filters.")
      return()
    }
    
    df <- df %>%
      mutate(
        Operator = if_else(is.na(Operator) | Operator == "", "Unknown operator", Operator),
        MW_lo = coalesce(MW_min, MW_available),
        MW_hi = coalesce(MW_max, MW_available),
        QLabel = quarter_label(Quarter_Date)
      )
    
    # Every quarter between the first and last one in view, so gaps show as empty
    all_dates <- seq(min(df$Quarter_Date), max(df$Quarter_Date), by = "3 months")
    q_labels <- quarter_label(all_dates)
    
    # Biggest seven operators get their own row, the rest share one
    ranked <- df %>% group_by(Operator) %>% summarise(MW = sum(MW_available, na.rm = TRUE), .groups = "drop") %>%
      arrange(desc(MW))
    keep <- head(ranked$Operator, 7)
    df <- df %>% mutate(Row = if_else(Operator %in% keep, Operator, "Other operators"))
    
    # Front row = soonest to deliver, so the runway reads front to back
    row_order <- df %>%
      group_by(Row) %>%
      summarise(first = min(Quarter_Date), MW = sum(MW_available, na.rm = TRUE), .groups = "drop") %>%
      mutate(is_other = Row == "Other operators") %>%
      arrange(is_other, first, desc(MW))
    
    cells <- df %>%
      group_by(Row, QLabel) %>%
      summarise(
        MW = sum(MW_available, na.rm = TRUE),
        MW_lo = sum(MW_lo, na.rm = TRUE),
        MW_hi = sum(MW_hi, na.rm = TRUE),
        Entries = n(), .groups = "drop"
      ) %>%
      mutate(r = match(Row, row_order$Row) - 1L, c = match(QLabel, q_labels) - 1L) %>%
      filter(!is.na(c), MW > 0)
    
    q_totals <- vapply(q_labels, function(q) sum(df$MW_available[df$QLabel == q], na.rm = TRUE), numeric(1))
    cum <- cumsum(q_totals)
    
    span <- mw_span_txt(cells$MW_lo, cells$MW_hi)
    tips <- paste0(
      "<b>", cells$Row, "</b><br>", cells$QLabel, "<br>",
      fmt_mw(round(cells$MW, 2)), " MW", if_else(nzchar(span), paste0(" (", span, ")"), ""),
      "<br>", cells$Entries, if_else(cells$Entries == 1L, " entry", " entries"),
      "<br>Running total by ", cells$QLabel, ": ", fmt_mw(round(cum[cells$c + 1L], 1)), " MW"
    )
    
    send_runway(
      session, "runway3d",
      quarters = q_labels, rows = row_order$Row, r = cells$r, c = cells$c, mw = cells$MW,
      tips = tips, cum = cum,
      other_row = if (any(row_order$is_other)) which(row_order$is_other) - 1L else -1L
    )
  })
  
  # ==========================================================
  # UPCOMING CAPACITY TABLE
  # ==========================================================
  
  pipeline_table_data <- reactive({
    filtered_pipeline() %>%
      arrange(Quarter_Date, Operator, Country, State, City_clean) %>%
      transmute(
        Operator,
        City = City_clean,
        State,
        Country,
        Region,
        Quarter,
        `MW Available` = MW_available,
        `MW Min` = MW_min,
        `MW Max` = MW_max,
        Quarter_Order = as.integer(Quarter_Date)
      )
  })
  
  output$pipeline_table <- renderDT({
    df <- pipeline_table_data()
    
    if (nrow(df) == 0) {
      return(datatable(
        tibble(Message = "No upcoming capacity matches the current search and filters."),
        rownames = FALSE,
        options = list(dom = "t")
      ))
    }
    
    # "Draft email": ask the operator to confirm this upcoming capacity
    df$Contact <- draft_btn_html(df$Operator, site = site_key_of(df$Operator, df$City, df$State, df$Country))
    
    order_col <- which(names(df) == "Quarter_Order") - 1L
    quarter_col <- which(names(df) == "Quarter") - 1L
    contact_col <- ncol(df) - 1L
    
    dt <- datatable(
      df,
      rownames = FALSE,
      escape = setdiff(names(df), "Contact"),   # only the button column is HTML
      class = "compact hover",
      width = "100%",
      selection = "none",
      options = list(
        pageLength = 25,
        dom = "lfrtip",
        autoWidth = FALSE,
        order = list(list(order_col, "asc")),
        columnDefs = list(
          list(visible = FALSE, targets = order_col),
          list(orderData = order_col, targets = quarter_col),
          list(targets = contact_col, orderable = FALSE, searchable = FALSE,
               className = "dt-center", width = "110px"))
      )
    )
    
    add_color_bar(dt, df, "MW Available")
  })
  
  # Internal PDF (Upcoming Capacity tab): same rows as the table above
  observeEvent(input$pdf_pipeline, {
    df <- filtered_pipeline()
    if (nrow(df) == 0) {
      showNotification("No upcoming capacity in view, so there is nothing to export.", type = "warning")
      return()
    }

    us <- identical(input$pipeline_scope, "us")

    # Quarters in date order; "Including past quarters" counts as a filter too
    qs <- input$quarter_filter %||% character(0)
    qs <- qs[order(quarter_to_date(qs))]
    if (length(qs) == 0 && isTRUE(input$pipeline_include_past)) qs <- "Including past quarters"

    filters <- list(
      emp_filter("Scope", if (us) "US only" else character(0), default = "Global"),
      if (us) emp_filter("States", input$pipeline_state_filter, default = "All states")
      else    emp_filter("Countries", input$pipeline_country_filter, default = "All countries"),
      emp_filter("Regions", pipeline_regions(), default = "All regions"),
      emp_filter("Delivery quarters", qs,
                 default = paste(quarter_label(today_q()), "onward")),
      emp_filter("MW available", emp_mw_values(input$pipeline_mw_filter, pipe_slider_max()),
                 default = "Any size"),
      emp_filter("Search", emp_search_values(), default = "None")
    )

    showNotification("Building PDF...", duration = 3)
    emp_pdf_pipeline(session, df, filters)
  })
  
  # ----------------------------------------------------------
  # Client PDF report scope: describes the Upcoming Capacity
  # filters so the PDF states exactly what it covers
  # ----------------------------------------------------------
  
  client_pdf_scope <- reactive({
    us        <- identical(input$pipeline_scope, "us")
    states    <- input$pipeline_state_filter %||% character(0)
    countries <- input$pipeline_country_filter %||% character(0)
    
    # ---- Location ----
    if (us && length(states) > 0) {
      chips    <- states
      loc_name <- paste0("the United States (", human_list(states), ")")
      loc_line <- paste("US:", human_list(states, 3))
      file_tag <- paste(c("US", head(states, 3)), collapse = "-")
    } else if (us) {
      chips    <- "United States"
      loc_name <- "the United States"
      loc_line <- "United States"
      file_tag <- "US"
    } else if (length(countries) > 0) {
      chips    <- countries
      loc_name <- with_the(human_list(countries))
      loc_line <- human_list(countries, 3)
      file_tag <- paste(head(countries, 3), collapse = "-")
    } else {
      chips    <- "All markets"
      loc_name <- NULL
      loc_line <- ""
      file_tag <- "Global"
    }
    loc_set <- !is.null(loc_name)
    
    # ---- MW range (compared with the slider's full range) ----
    mw <- input$pipeline_mw_filter
    mx <- pipe_slider_max()
    lo_set <- length(mw) == 2 && mw[1] > 0
    hi_set <- length(mw) == 2 && mw[2] < mx
    mw_txt <- if (lo_set && hi_set) {
      paste0(fmt_cap(mw[1]), " \u2013 ", fmt_cap(mw[2]))
    } else if (lo_set) {
      paste0(fmt_cap(mw[1]), " and above")
    } else if (hi_set) {
      paste0("Up to ", fmt_cap(mw[2]))
    } else {
      "Any size"
    }
    mw_set <- lo_set || hi_set
    
    # ---- Quarters ----
    qs <- input$quarter_filter %||% character(0)
    win_set <- length(qs) > 0
    win_txt <- if (win_set) {
      quarter_span_txt(qs)
    } else if (isTRUE(input$pipeline_include_past)) {
      "All quarters on file"
    } else {
      paste(quarter_label(today_q()), "onward")
    }
    
    # ---- Regions (scrubbed like every other client-facing text) ----
    regions <- pipeline_regions()
    if (length(regions)) {
      regions <- scrub_operators(regions, unique(c(raw_data()$Operator, raw_pipeline()$Operator)))
      regions <- regions[nzchar(regions)]
    }
    reg_set <- length(regions) > 0
    if (reg_set && !loc_set) {
      file_tag <- paste(head(sub("^USA\\s*\u2013\\s*", "US-", regions), 3), collapse = "-")
    }
    
    # ---- Search keyword (operator names never reach the client) ----
    kw <- str_squish(gsub('"', "", search_raw_d(), fixed = TRUE))
    if (nzchar(kw)) {
      kw <- scrub_operators(kw, unique(c(raw_data()$Operator, raw_pipeline()$Operator)))
      if (!nzchar(kw)) kw <- "Curated selection"
    } else {
      kw <- NULL
    }
    
    footer_bits <- c(loc_line,
                     if (reg_set) human_list(regions, 3) else "",
                     if (mw_set) mw_txt else "",
                     if (win_set) win_txt else "")
    
    list(
      chips = chips,
      loc_name = loc_name, loc_set = loc_set,
      mw_txt = mw_txt, mw_set = mw_set,
      win_txt = win_txt, win_set = win_set,
      keyword = kw,
      regions = regions, reg_set = reg_set,
      footer_line = paste(footer_bits[nzchar(footer_bits)], collapse = " \u00b7 "),
      file_tag = gsub("[^A-Za-z0-9]+", "-", file_tag)
    )
  })

  # Client PDF: same filtered rows as the table, operator names left out.
  # Built in the browser (like the internal PDF), so it works on the
  # published site - the old version needed Chrome on the server.
  observeEvent(input$pdf_client, {
    full <- pipeline_table_data()

    if (nrow(full) == 0) {
      showNotification("No upcoming capacity in view, so there is nothing to export.",
                       type = "warning", duration = 8)
      return()
    }

    # Operator names: dropped as a column AND scrubbed from all other text
    operators <- unique(c(raw_data()$Operator, raw_pipeline()$Operator))
    df <- full %>% select(-Operator, -Quarter_Order, -`MW Min`, -`MW Max`)   # Region kept for grouping

    showNotification("Building client PDF...", duration = 3)
    send_client_pdf(session, df, operators, client_pdf_scope())
  })
  
  # ==========================================================
  # FIND CAPACITY
  #   Only sites with upcoming capacity are offered: a site with
  #   nothing in the pipeline is at capacity.
  #   Upcoming MW is summed per site up to the deadline (past
  #   quarters are ignored).
  #   MW range: minimum = must-have, ideal = target.
  #   Each site also carries a low/high estimate so a match can be
  #   labelled "firm" (even the low estimate meets the minimum).
  # ==========================================================
  
  fc_slider_max <- reactiveVal(100)
  sync_range("fc_need", fc_slider_max)
  
  observeEvent(pipeline_active(), {
    pl <- pipeline_active()
    
    updateSelectizeInput(
      session, "fc_state",
      choices = sort(unique(pl$State[pl$is_us & !is.na(pl$State) & nzchar(pl$State)])),
      server = TRUE
    )
    updateSelectizeInput(
      session, "fc_country",
      choices = sort(unique(na.omit(pl$Country))),
      server = TRUE
    )
    
    site_tot <- pl %>%
      group_by(Operator, City_clean, State, Country) %>%
      summarise(MW = sum(MW_available, na.rm = TRUE), .groups = "drop")
    
    mx <- suppressWarnings(max(site_tot$MW, na.rm = TRUE))
    if (!is.finite(mx)) mx <- 100
    mx <- max(ceiling(mx), 1)
    
    fc_slider_max(mx)
    updateSliderInput(session, "fc_need", max = mx,
                      value = c(min(10, mx), min(50, mx)))
  }, ignoreNULL = FALSE)
  
  fc_results <- reactive({
    rng <- fc_range()
    req(length(rng) == 2, all(is.finite(rng)), input$fc_when)
    
    lo <- max(rng[1], 0.1)
    hi <- max(rng[2], lo)
    deadline <- quarter_to_date(input$fc_when)
    
    max_price <- input$fc_price
    max_pue <- input$fc_pue
    if (is.null(max_price) || !is.finite(max_price)) max_price <- NA_real_
    if (is.null(max_pue) || !is.finite(max_pue)) max_pue <- NA_real_
    
    site_key <- function(d) paste(d$Operator, d$City_clean, d$State, d$Country, sep = "|")
    
    # Price / PUE live on the current-site rows
    attrs <- raw_data() %>%
      mutate(key = site_key(.), Price = parse_price(Price_per_kW)) %>%
      group_by(key) %>%
      summarise(
        Price = Price[!is.na(Price)][1],
        PUE = PUE[!is.na(PUE)][1],
        A_Lat = Latitude[!is.na(Latitude)][1],
        A_Lng = Longitude[!is.na(Longitude)][1],
        .groups = "drop"
      )
    
    df <- pipeline_active() %>%
      mutate(key = site_key(.)) %>%
      filter(!is.na(Quarter_Date), Quarter_Date <= deadline, MW_available > 0)
    
    if (nrow(df) == 0) return(tibble())
    
    df <- df %>%
      arrange(key, Quarter_Date) %>%
      group_by(key, Operator, City_clean, State, Country) %>%
      mutate(cum = cumsum(MW_available)) %>%
      summarise(
        MW = sum(MW_available, na.rm = TRUE),
        MW_lo = sum(coalesce(MW_min, MW_available), na.rm = TRUE),
        MW_hi = sum(coalesce(MW_max, MW_available), na.rm = TRUE),
        Meets_in = Quarter[which(cum >= lo)[1]],
        Meets_date = Quarter_Date[which(cum >= lo)[1]],
        Last_Q = dplyr::last(Quarter),
        Last_date = dplyr::last(Quarter_Date),
        Lat = Latitude[!is.na(Latitude)][1],
        Lng = Longitude[!is.na(Longitude)][1],
        .groups = "drop"
      ) %>%
      left_join(attrs, by = "key") %>%
      transmute(
        Operator, Market = City_clean, State, Country, MW, MW_lo, MW_hi,
        Delivers = coalesce(Meets_in, Last_Q),
        Deliver_Date = coalesce(Meets_date, Last_date),
        Price, PUE,
        Latitude = coalesce(Lat, A_Lat), Longitude = coalesce(Lng, A_Lng)
      )
    
    # ---- US / Global scope ----
    if (identical(input$fc_scope, "us")) {
      df <- df %>% filter(Country == "United States")
      if (length(input$fc_state) > 0) df <- df %>% filter(State %in% input$fc_state)
    } else if (length(input$fc_country) > 0) {
      df <- df %>% filter(Country %in% input$fc_country)
    }
    
    if (nrow(df) == 0) return(df)
    
    df <- df %>%
      mutate(
        meets = MW >= lo,
        firm = meets & MW_lo >= lo,
        
        # 55 pts MW fit: 40 for reaching the minimum, up to 55 for reaching the ideal
        s_mw = case_when(
          MW >= hi ~ 55,
          MW >= lo ~ if (hi > lo) 40 + 15 * (MW - lo) / (hi - lo) else 55,
          TRUE ~ 40 * MW / lo
        ),
        # 15 pts timing: earlier than the deadline is better (full marks at 1 year early)
        s_time = if_else(
          meets,
          10 + 5 * pmin(pmax(as.numeric(deadline - Deliver_Date) / 365, 0), 1),
          4
        ),
        # 20 pts price
        s_price = case_when(
          is.na(max_price) ~ 20,
          is.na(Price) ~ 8,
          Price <= max_price ~ 20,
          TRUE ~ pmax(0, 20 * (1 - (Price - max_price) / max_price))
        ),
        # 10 pts PUE
        s_pue = case_when(
          is.na(max_pue) ~ 10,
          is.na(PUE) ~ 4,
          PUE <= max_pue ~ 10,
          TRUE ~ 0
        ),
        Score = round(s_mw + s_time + s_price + s_pue),
        
        span_txt = mw_span_txt(MW_lo, MW_hi),
        rng_txt = if_else(nzchar(span_txt), paste0(" [range ", span_txt, "]"), ""),
        
        mw_txt = case_when(
          MW >= hi ~ paste0("Delivers ", format(round(MW, 1), big.mark = ","),
                            " MW", rng_txt, " by ", Delivers, " (ideal ", hi, " met)"),
          meets ~ paste0("Delivers ", format(round(MW, 1), big.mark = ","),
                         " MW", rng_txt, " by ", Delivers, " (minimum ", lo, " met)"),
          TRUE ~ paste0("<span class='fc-gap'>", format(round(lo - MW, 1)),
                        " MW short of the ", lo, " MW minimum</span>", rng_txt)
        ),
        price_txt = case_when(
          is.na(max_price) ~ NA_character_,
          is.na(Price) ~ "<span class='fc-gap'>no price on file</span>",
          Price <= max_price ~ paste0("$", round(Price), "/kW within budget"),
          TRUE ~ paste0("<span class='fc-gap'>$", round(Price), "/kW over budget</span>")
        ),
        pue_txt = case_when(
          is.na(max_pue) ~ NA_character_,
          is.na(PUE) ~ "<span class='fc-gap'>no PUE on file</span>",
          PUE <= max_pue ~ paste0("PUE ", PUE, " OK"),
          TRUE ~ paste0("<span class='fc-gap'>PUE ", PUE, " too high</span>")
        ),
        Why = paste0(
          mw_txt,
          if_else(is.na(price_txt), "", paste0(" &middot; ", price_txt)),
          if_else(is.na(pue_txt), "", paste0(" &middot; ", pue_txt))
        )
      )
    
    if (!isTRUE(input$fc_near)) df <- df %>% filter(meets)
    
    switch(
      input$fc_sort %||% "Best match",
      "Most MW" = df %>% arrange(desc(MW)),
      "Lowest price" = df %>% arrange(is.na(Price), Price, desc(Score)),
      df %>% arrange(desc(Score), desc(MW))
    )
  })
  
  output$fc_summary <- renderUI({
    df <- fc_results()
    rng <- fc_range()
    
    if (nrow(df) == 0) {
      return(div(
        class = "fc-summary",
        "No sites with upcoming capacity match. Try a later date, a lower minimum, ",
        "a wider location, or turn on near misses."
      ))
    }
    
    full <- sum(df$meets)
    best <- df[1, ]
    
    div(
      class = "fc-summary",
      tags$b(full), paste0(" of ", nrow(df), " sites with upcoming capacity can deliver at least "),
      tags$b(rng[1]), paste0(" MW by ", input$fc_when, ". Top pick: "),
      tags$b(paste0(coalesce(best$Operator, "Unknown operator"), " \u2014 ",
                    coalesce(best$Market, "Unknown market"))),
      paste0(" (", best$Score, "% match).")
    )
  })
  
  output$fc_cards <- renderUI({
    df <- fc_results()
    if (nrow(df) == 0) return(NULL)
    
    top <- head(df, 3)
    esc <- function(x) htmltools::htmlEscape(coalesce(as.character(x), ""))
    
    div(class = "fc-grid", lapply(seq_len(nrow(top)), function(i) {
      r <- top[i, ]
      loc <- c(esc(r$Market), esc(r$State))
      loc <- loc[nzchar(loc)]
      
      div(
        class = paste("fc-card", if (i == 1) "rank-1"),
        div(class = "fc-rank", paste0("#", i, " MATCH")),
        div(class = "fc-name", r$Operator),
        div(class = "fc-sub", paste(loc, collapse = ", ")),
        div(
          class = "fc-score",
          div(class = "fc-bar", span(style = sprintf("width:%d%%", as.integer(r$Score)))),
          span(class = "fc-pct", paste0(r$Score, "%"))
        ),
        div(
          span(class = "fc-tag", paste("Delivers:", r$Delivers)),
          if (isTRUE(r$firm)) {
            span(class = "fc-tag fc-firm", "Firm: low estimate still meets minimum")
          } else if (isTRUE(r$meets)) {
            span(class = "fc-tag", "Depends on where the estimate lands")
          }
        ),
        div(class = "fc-why", style = "margin-top:8px", HTML(r$Why)),
        if (!is.na(r$Operator)) div(class = "fc-actions", HTML(draft_btn_html(r$Operator, site = site_key_of(r$Operator, r$Market, r$State, r$Country))))
      )
    }))
  })
  
  output$fc_table <- renderDT({
    df <- fc_results()
    
    if (nrow(df) == 0) {
      return(datatable(
        tibble(Message = "No sites with upcoming capacity match this requirement."),
        rownames = FALSE, options = list(dom = "t")
      ))
    }
    
    out <- df %>%
      transmute(
        Operator, Market, State, Country,
        `MW by deadline` = round(MW, 1),
        `MW range` = if_else(nzchar(span_txt), span_txt, fmt_mw(MW)),
        Delivers,
        `$/kW` = round(Price), PUE, `Match %` = Score
      )
    
    datatable(
      out, rownames = FALSE, class = "compact hover", selection = "none",
      options = list(pageLength = 10, dom = "lfrtip")
    ) %>%
      add_color_bar(out, "Match %")
  })
  
  # Base map drawn once; results are swapped in through leafletProxy
  output$fc_map <- renderLeaflet({
    base_leaflet() %>%
      setView(lng = -40, lat = 30, zoom = 2)
  })
  
  # Remembers which sites were last shown, so the map only re-fits its
  # view when the set of sites changes (not on every slider nudge)
  fc_map_state <- new.env()
  fc_map_state$keys <- NULL
  
  observe({
    req(isTRUE(fc_map_ready()))
    
    df <- fc_results()
    if (nrow(df) > 0) df <- df %>% filter(!is.na(Latitude), !is.na(Longitude))
    
    proxy <- leafletProxy("fc_map") %>% clearMarkers()
    
    if (nrow(df) == 0) {
      fc_map_state$keys <- character(0)
      return()
    }
    
    pal <- colorNumeric(c("#1E3A8A", "#3B82F6", "#22D3EE", "#E0F2FE"), domain = c(0, 100))
    mw_max <- max(df$MW, 1, na.rm = TRUE)
    
    df <- df %>%
      mutate(
        r_px = 6 + 10 * sqrt(pmin(MW / mw_max, 1)),
        mw_line = esc_html(mw_range_txt(MW, MW_lo, MW_hi)),
        pop = paste0(
          "<b>", esc_html(coalesce(Operator, "Unknown")), "</b><br>",
          esc_html(coalesce(Market, "")), "<br>",
          Score, "% match<br>", Why
        ),
        lab = paste0(
          esc_html(coalesce(Operator, "Unknown")), " \u2014 ",
          esc_html(coalesce(Market, "")), " \u00b7 ", mw_line, " by deadline"
        )
      )
    
    proxy %>%
      addCircleMarkers(
        data = df, lng = ~Longitude, lat = ~Latitude,
        radius = ~r_px, color = "#BFDBFE", weight = 1.5,
        fillColor = ~pal(Score), fillOpacity = 0.85,
        popup = ~pop,
        label = ~lapply(lab, htmltools::HTML)
      )
    
    keys <- sort(paste(df$Operator, df$Market, df$State, df$Country, sep = "|"))
    
    if (!identical(keys, fc_map_state$keys)) {
      proxy %>% fit_points(df$Latitude, df$Longitude)
      fc_map_state$keys <- keys
    }
  })
  
  # ==========================================================
  # REFRESH FROM DC.XLSX
  # ==========================================================
  
  output$refresh_status <- renderUI({
    refresh_trigger()

    versions <- list_versions()

    locked <- if (!REFRESH_ENABLED) {
      div(class = "dc-inline-warn", icon("lock"),
          span("Refresh and restore are switched off on this server because no password ",
               "has been set up yet. Ask the dashboard owner to set DC_REFRESH_PASSWORD."))
    }

    if (nrow(versions) == 0) {
      return(tagList(locked, tags$p("No Excel refresh has been performed yet.")))
    }

    latest <- versions %>% arrange(desc(version)) %>% slice(1)

    tagList(
      locked,
      tags$p(
        class = "version-note",
        strong("Latest database update: "), latest$timestamp,
        tags$br(),
        "Version: ", latest$version,
        tags$br(),
        "Sites: ", latest$n_rows,
        tags$br(),
        "Upcoming entries: ", latest$n_pipeline_rows
      )
    )
  })

  # ----------------------------------------------------------
  # Password gate shared by "Refresh from DC.xlsx" and "Restore version"
  #   - no password set on the server  -> both are switched off
  #   - 5 wrong tries per browser session, then the page must be reloaded
  #   - "armed" flags make a double-click on Refresh / Restore do the
  #     job once, not twice
  # ----------------------------------------------------------

  pw_state <- new.env()
  pw_state$tries <- 0L
  pw_state$refresh_armed <- FALSE
  pw_state$restore_version <- NULL

  password_ok <- function(typed) {
    if (!REFRESH_ENABLED) {
      showNotification(
        paste("Refresh and restore are switched off because no password has been set up",
              "on this server. Ask the dashboard owner to set DC_REFRESH_PASSWORD."),
        type = "error", duration = 10
      )
      return(FALSE)
    }

    if (pw_state$tries >= REFRESH_MAX_TRIES) {
      showNotification("Too many wrong passwords. Reload the page to try again.",
                       type = "error", duration = 8)
      return(FALSE)
    }

    if (!is.character(typed) || length(typed) != 1 || !identical(typed, REFRESH_PASSWORD)) {
      pw_state$tries <- pw_state$tries + 1L
      left <- REFRESH_MAX_TRIES - pw_state$tries
      showNotification(
        paste0("Incorrect password. ",
               if (left > 0) paste0(left, if (left == 1) " try left." else " tries left.")
               else "No tries left - reload the page to try again."),
        type = "error", duration = 5
      )
      return(FALSE)
    }

    pw_state$tries <- 0L
    TRUE
  }

  observeEvent(input$refresh_excel, {
    if (!REFRESH_ENABLED) {
      password_ok(NULL)   # explains why nothing happens
      return()
    }

    pw_state$refresh_armed <- TRUE

    showModal(modalDialog(
      title = "Password required",
      passwordInput("refresh_pw", "Enter password to refresh from DC.xlsx"),
      p(class = "pw-hint", "The current data is saved to version history first, so a refresh can be undone."),
      footer = tagList(
        modalButton("Cancel"),
        actionButton("confirm_refresh", "Refresh", class = "btn-primary")
      ),
      easyClose = TRUE
    ))
  })

  observeEvent(input$confirm_refresh, {
    if (!isTRUE(pw_state$refresh_armed)) return()   # second click of a double-click
    if (!password_ok(input$refresh_pw)) return()

    pw_state$refresh_armed <- FALSE
    removeModal()

    tryCatch({
      withProgress(message = "Refreshing dashboard from DC.xlsx...", value = 0, {
        # Published site: fetch the newest workbook from SharePoint first.
        # Before, this button re-read the copy downloaded earlier, so it could
        # "refresh" to data that was already out of date.
        if (SP_SYNC) {
          incProgress(0.05, detail = "Checking SharePoint for a newer workbook")
          sp_fetch()
        }

        result <- import_master_excel(
          progress_fn = function(i, n, addr) {
            incProgress(0.9 / n, detail = paste("Geocoding:", addr))
          },
          allow_shrink = TRUE   # a person asked for this import, so no size guard
        )
      })

      note_import_ok()
      reload_data()

      showNotification(
        paste0("DC.xlsx imported: ", nrow(result$current), " sites and ",
               nrow(result$pipeline), " upcoming-capacity entries across ",
               length(result$quarters), " quarters."),
        type = "message", duration = 8
      )

      if (nrow(result$flags) > 0) {
        showNotification(
          paste0(nrow(result$flags), " capacity ",
                 if (nrow(result$flags) == 1) "entry needs" else "entries need",
                 " review - see Data quality check in Version History."),
          type = "warning", duration = 12
        )
      }
    }, error = function(e) {
      showNotification(
        paste("Excel refresh failed, nothing was changed:", scrub_urls(conditionMessage(e))),
        type = "error", duration = 15
      )
    })
  })
  
  # ==========================================================
  # DATA QUALITY CHECK
  # ==========================================================
  
  output$flag_summary <- renderUI({
    f <- import_flags()
    
    if (nrow(f) == 0) {
      return(div(
        class = "fc-summary dq-ok",
        icon("circle-check"),
        "Every capacity value in DC.xlsx was read cleanly."
      ))
    }
    
    div(
      class = "fc-summary",
      tags$b(nrow(f)), if (nrow(f) == 1) " entry" else " entries",
      " across ", tags$b(n_distinct(f$Excel_Row)),
      if (n_distinct(f$Excel_Row) == 1) " sheet row" else " sheet rows",
      " could not be read cleanly. The dashboard used the best reading shown below; ",
      "fix the text in DC.xlsx (or confirm it is fine) and refresh."
    )
  })
  
  output$flag_table <- renderDT({
    f <- import_flags()
    
    if (nrow(f) == 0) {
      return(datatable(
        tibble(Message = "Nothing to review."),
        rownames = FALSE, options = list(dom = "t")
      ))
    }
    
    f %>%
      select(
        `Excel row` = Excel_Row, Operator, Market, Field,
        `Value in sheet` = Value_in_sheet, `Read as` = Read_as, Issue
      ) %>%
      datatable(
        rownames = FALSE, class = "compact hover", selection = "none",
        options = list(pageLength = 10, dom = "lfrtip")
      )
  })
  
  output$download_flags <- downloadHandler(
    filename = function() {
      paste0("capacity_review_list_", format(Sys.Date(), "%Y%m%d"), ".csv")
    },
    content = function(file) {
      write.csv(import_flags(), file, row.names = FALSE, na = "")
    }
  )
  
  # ==========================================================
  # VERSION HISTORY
  # ==========================================================
  
  # The versions exactly as the table shows them. The restore dialog looks up
  # the clicked row in this same copy, so the version restored is always the
  # one the person clicked - even if a colleague imported a moment earlier
  # (which moves every row down by two).
  versions_shown <- reactive({
    refresh_trigger()
    list_versions() %>% arrange(desc(version))
  })

  output$version_table <- renderDT({
    versions <- versions_shown()

    if (nrow(versions) == 0) {
      return(datatable(tibble(Message = "No versions yet."), rownames = FALSE,
                       options = list(dom = "t")))
    }

    versions %>%
      select(
        Version = version,
        Timestamp = timestamp,
        Note = note,
        Rows = n_rows,
        `Upcoming rows` = n_pipeline_rows
      ) %>%
      datatable(
        selection = "single",
        rownames = FALSE,
        class = "compact hover",
        options = list(pageLength = 10)
      )
  })

  observeEvent(input$version_table_rows_selected, {
    sel <- input$version_table_rows_selected
    req(sel)

    versions <- versions_shown()
    req(nrow(versions) >= sel)
    v <- versions$version[sel]

    # Clear the highlight straight away, so cancelling the dialog and clicking
    # the same row again works.
    DT::selectRows(DT::dataTableProxy("version_table"), NULL)

    if (!REFRESH_ENABLED) {
      password_ok(NULL)   # explains why nothing happens
      return()
    }

    pw_state$restore_version <- v

    showModal(modalDialog(
      title = paste("Restore version", v, "?"),
      p(paste0(
        "This makes version ", v, " live again. ",
        "The current data is saved first, so you can undo this."
      )),
      passwordInput("restore_pw", "Enter password to restore"),
      footer = tagList(
        modalButton("Cancel"),
        actionButton("confirm_restore", "Restore", class = "btn-danger")
      ),
      easyClose = TRUE
    ))
  })

  observeEvent(input$confirm_restore, {
    v <- pw_state$restore_version
    if (is.null(v)) return()                       # second click of a double-click
    if (!password_ok(input$restore_pw)) return()

    pw_state$restore_version <- NULL
    removeModal()

    # restore_version() is one transaction: it either fully happens or not at all
    ok <- tryCatch(restore_version(v), error = function(e) {
      showNotification(
        paste("Restore failed, nothing was changed:", scrub_urls(conditionMessage(e))),
        type = "error", duration = 15
      )
      NULL
    })
    if (is.null(ok)) return()

    reload_data()

    if (isTRUE(ok)) {
      showNotification(paste("Restored version", v, "and set it live."), type = "message")
    } else {
      showNotification(
        paste0("Version ", v, " is no longer in the history (only the newest ", MAX_VERSIONS,
               " are kept), so nothing was changed."),
        type = "warning", duration = 10
      )
    }
  })
}

# ============================================================
# RUN APP
# ============================================================

# Nothing in main_server (data, maps, tables, downloads) runs until sign-in succeeds
server <- function(input, output, session) {
  host <- isolate(session$clientData$url_hostname) %||% ""
  # The host name above is reported by the browser, so it could be faked.
  # The address the connection really came from is known to the server
  # itself and cannot be: sign-in is skipped only when BOTH say "this Mac".
  addr <- tryCatch(session$request$REMOTE_ADDR, error = function(e) NULL) %||% ""
  is_local <- host %in% c("localhost", "127.0.0.1", "::1", "[::1]") &&
    addr %in% c("127.0.0.1", "::1", "::ffff:127.0.0.1")

  if (DEV_SKIP_SIGNIN && is_local) {
    # Local testing on this Mac only (see DEV_SKIP_SIGNIN near the top)
    main_server(input, output, session)
  } else {
    if (DEV_SKIP_SIGNIN) {
      cat("DEV MODE not applied (host '", host, "', address '", addr,
          "' is not this computer): Microsoft sign-in required.\n", sep = "")
    }
    # Everyone else, including the published site, must sign in.
    # (If the skip variable were ever set on a server, the sign-in screen
    # is hidden but nothing loads: it fails closed, never open.)
    entra_gate(input, output, session, main_server)
  }
}

shinyApp(ui, server)
