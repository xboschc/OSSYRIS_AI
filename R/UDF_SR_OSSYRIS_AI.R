fZotero_pagination <- function(sPath, sZotAPI) { # GET with pagination (100 per page)
  sZotAPI    <- Sys.getenv("ZOTERO_API")
  lOut <- list(); nStart <- 0
  repeat {
    r <- request(paste0("https://api.zotero.org/groups/", sZotID, "/", sPath)) |>
      req_headers(`Zotero-API-Key` = sZotAPI, `Zotero-API-Version` = "3") |>
      req_url_query(format = "json", limit = 100, start = nStart) |>
      req_retry(max_tries = 5) |> req_perform()
    lOut <- c(lOut, resp_body_json(r)); nStart <- nStart + 100
    if (nStart >= as.integer(resp_header(r, "Total-Results"))) break
  }
lOut }

fsub_IDN_AutYea <- function(it) { # One Zotero item: Zotero fields (as text) + values built here
  d <- it$data
  lAut  <- Filter(function(x) x$creatorType == "author", d$creators)
  if (length(lAut) == 0) lAut <- d$creators
  lLast <- vapply(lAut, function(x) fV(c(x$lastName, x$name)), "")
  lFull <- vapply(lAut, function(x) trimws(paste(fV(x$firstName), fV(c(x$lastName, x$name)))), "")
  sIDN  <- sub("(?s).*?IDN:\\s*([0-9]+).*", "\\1", fV(d$extra), perl = TRUE)
  sYear <- substr(fV(it$meta$parsedDate), 1, 4)
  lRow  <- lapply(d, fV)
  lRow$creators <- paste(lFull, collapse = ", ")
  lRow$tags     <- fV(lapply(d$tags, `[[`, "tag"))
  c(lRow, IDN = sIDN, name_IDN = paste0("[", sIDN, "]"), Year = sYear,
    Author_Year = paste(gsub("[ ,]+", "-", lLast[1]), sYear, sep = "_"))
}

fKTB_request <- function(KTB_Asset, Path, Method = "GET", Json = NULL, Multipart = NULL) {
#·# KoboToolbox API v2 request on an asset. GET: returns the response as a list (stops on HTTP error).
#·# DELETE/POST/PATCH: returns the HTTP status. Json / Multipart: body as a named list.
#·# Uses environment variables KTB_SERVER and KTB_TOKEN.
  r <- request(paste0(Sys.getenv("KTB_SERVER"), "/api/v2/assets/", KTB_Asset, Path)) |>
        req_headers(Authorization = paste("Token", Sys.getenv("KTB_TOKEN")), Accept = "application/json") |>
        req_method(Method)

  if (!is.null(Json))         r <- req_body_json(r, Json)
  if (!is.null(Multipart))    r <- req_body_multipart(r, !!!Multipart)
  if (Method == "GET") return(r |> req_perform() |> resp_body_json())
resp_status(r |> req_error(is_error = function(x) FALSE) |> req_perform()) }
#--------------------------------------------------------------------------#

fKTB_Media_upload <- function(Files, Asset) {
#·# Uploads 1 or more files to the Media of a KTB form; a file with the same name is replaced. (Claude 08/12/2026)
#·# Files: path(s) of the file(s). Asset: asset uid of the form (permanent; in the project URL).
#·# bDeploy: redeploys the form, needed for the form to use the new media.
library(httr2)

  stopifnot("File(s) not found" = all(file.exists(Files)),
            "Asset is not a KTB asset uid" = grepl("^a[A-Za-z0-9]{21}$", Asset))
  lOld <- fKTB_request(Asset, "/files/?file_type=form_media&limit=1000")$results
  
  for (sF in Files) {
    for (x in Filter(function(x) identical(x$metadata$filename, basename(sF)), lOld)) # Same name: deleted first
      
      fKTB_request(Asset, paste0("/files/", x$uid, "/"), Method = "DELETE")
      
      nS <- fKTB_request(Asset, "/files/", Method = "POST", Multipart = list(
            file_type = "form_media", description = "default",
            metadata  = as.character(jsonlite::toJSON(list(filename = basename(sF)), auto_unbox = TRUE)),
            content   = curl::form_file(sF)))
    
    message(basename(sF), ": HTTP ", nS) # 201 = uploaded
  }
# fKTB_Deploy(Asset)
invisible(Asset) }
#--------------------------------------------------------------------------------#
fKTB_Deploy <- function(Asset, Method = "PATCH") {
  nS <- fKTB_request(Asset, "/deployment/", Method = Method,
                       Json = list(active = TRUE, version_id = fKTB_request(Asset, "/")$version_id))
    message("Redeploy: HTTP ", nS) # 200 = redeployed
}


#--------------------------------------------------------------------------------#
fGDrive_update <- function(sFile, sID) {
#·# Replaces the content of an existing Google Drive file KEEPING ITS ID, so the Google scripts
#·# (Google Site) see the new data without changing code or redeploying. (Claude 09/12/2026)
#·# sFile: local CSV. sID: ID of the file in Drive (in its URL), e.g. Sys.getenv("GDRIVE_REFS").
#·# - Google Sheet (CSV converted by Drive): its FIRST TAB is replaced by the CSV (columns added
#·#   by hand in that tab are lost).
#·# - Any other file (e.g. CSV): a new version of the same file is uploaded.
#·# First use: a browser window asks to sign in to Google (the token is then cached).
#·# Needs packages googledrive and googlesheets4.
  stopifnot("File not found" = file.exists(sFile), "Empty Drive ID" = nzchar(sID))
  dF <- googledrive::drive_get(googledrive::as_id(sID))
  if (dF$drive_resource[[1]]$mimeType == "application/vnd.google-apps.spreadsheet") {
    googlesheets4::gs4_auth(token = googledrive::drive_token())
    d    <- read.csv(sFile, check.names = FALSE, colClasses = "character", encoding = "UTF-8", na.strings = NULL)
    sTab <- googlesheets4::sheet_names(sID)[1]
    googlesheets4::sheet_write(d, ss = sID, sheet = sTab)
  } else {
    googledrive::drive_update(googledrive::as_id(sID), media = sFile)
  }
  message("Google Drive updated (same ID): '", dF$name, "' <- ", basename(sFile))
invisible(sID) }
#--------------------------------------------------------------------------------#
