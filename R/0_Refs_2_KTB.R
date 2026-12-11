#·# ZOTERO -> CSV -> KOBOTOOLBOX SUBMISSIONS (Claude 08/12/2026)
#·# (1) Downloads the references of Zotero collections (and their sub-collections).
#·# (2) Saves a CSV, that will be uploaded to Media (at the end).
#·# (3) Prepares the records to for submission (record) to the data in the server and deploys.

# MANUAL EDITS #
  sFileXLSForm <- file.path(dirname(dirname(getwd())), "KoboToolbox", "20_OSSYRIS_AI", "OSSYRIS_AI_SR_MASTER_0_References_en_AI_v01.xlsx")
  sFileCSV     <- paste0(lDirsP[["Data"]], "/OS_AI_0b_References.csv")
  sKey         <- "Key"                          # KTB field with the Zotero key: references already sent are skipped
  bUpload      <- TRUE                           # FALSE = dry run: only the CSV and the XML files
  nRows        <- 0                              # Rows to send (0 = all)
  bGDrive      <- FALSE                          # TRUE = also replaces the CSV in Google Drive (same ID; env GDRIVE_REFS)
# END OF MANUAL EDITS #

library(httr2)
library(xml2)
fV <- function(x) paste(unlist(x), collapse = "; ")

  sZotID     <- Sys.getenv("ZOTERO_PROJECT") # Zotero group or user ID
  sZotAPI    <- Sys.getenv("ZOTERO_API")
  sKTB       <- Sys.getenv("KTB_SERVER") # EU: "https://kc.kobotoolbox.org"; https://eu.kobotoolbox.org
  sKTB_user  <- Sys.getenv("KTB_USER")
  sKTB_Token <- Sys.getenv("KTB_TOKEN")
  sKTB_Asset <- Sys.getenv("KTB_FORM_0_REFS") # Asset uid of the deployed form (in the project URL)

# (1) ZOTERO ------------------------------------------------------------------
#·# Output: list of all references.
  dColl <- do.call(rbind, lapply(fZotero_pagination("collections", sZotAPI), function(x)
    data.frame(key = x$data$key, name = x$data$name, parent = fV(x$data$parentCollection))))
  # Status = Zotero collection: XLSForm 'choices', list Status, columns 'name' and 'LABEL_Zotero' (order = priority)
  dCh <- readxl::read_excel(sFileXLSForm, sheet = "choices", col_types = "text")
  lCollections <- setNames(dCh$LABEL_Zotero, dCh$name)[dCh$list_name == "Status" & !is.na(dCh$LABEL_Zotero)]
  lRefs <- list()
  print("--- Long process... ---")
  for (ii in seq_along(lCollections)) {
    lKeys <- dColl$key[trimws(dColl$name) == trimws(lCollections[ii]) | dColl$key == lCollections[ii]]
    if (length(lKeys) == 0) message("NOT FOUND in Zotero: '", lCollections[ii], "'")
    repeat { # Sub-collections, any depth
      lNew <- setdiff(dColl$key[dColl$parent %in% lKeys], lKeys)
      if (length(lNew) == 0) break
      lKeys <- c(lKeys, lNew)
    }
    for (sK in lKeys) for (it in fZotero_pagination(paste0("collections/", sK, "/items/top")))
      if (!(it$data$itemType %in% c("attachment", "note", "annotation")))
        lRefs[[length(lRefs) + 1]] <- c(fsub_IDN_AutYea(it), RefStatus = names(lCollections)[ii],
                                        Collection = dColl$name[dColl$key == sK])
    message(names(lCollections)[ii], " <- '", lCollections[ii], "': ",
            sum(vapply(lRefs, `[[`, "", "RefStatus") == names(lCollections)[ii]), " references")
  }
  lRefs <- lRefs[!duplicated(vapply(lRefs, `[[`, "", "key"))] # First collection wins

# (2) CSV ---------------------------------------------------------------------
#·# Input: list of references from Zotero. 
#·# Output: CSV file.
  dS   <- readxl::read_excel(sFileXLSForm, sheet = "survey", col_types = "text")
  dF   <- dS[!is.na(dS$name) & !grepl("^(begin|end)[ _]", dS$type), ]
  lMap <- setNames(ifelse(is.na(dF$Zotero_fields), dF$name, dF$Zotero_fields), dF$name) # KTB field = Zotero field (or same name)
  lMap <- lMap[lMap %in% unique(unlist(lapply(lRefs, names)))]  # only fields with values (e.g. not Comment)
  dCSV <- as.data.frame(lapply(lMap, function(z) vapply(lRefs, function(r) fV(r[[z]]), "")), check.names = FALSE)

  write.csv(dCSV, sFileCSV, row.names = FALSE, fileEncoding = "UTF-8")
  message("CSV: ", sFileCSV, " (", nrow(dCSV), " references)")
  if (bGDrive) fGDrive_update(sFileCSV, Sys.getenv("GDRIVE_REFS")) # Google Site reads it: no code change/redeploy

# (3) KOBOTOOLBOX -------------------------------------------------------------
  lPath <- c(); lStack <- c() # Field paths (group/field) from the XLSForm
  for (ii in seq_len(nrow(dS))) {
    sType <- dS$type[ii]
    if (grepl("^begin[ _]", sType))    lStack <- c(lStack, dS$name[ii])
    else if (grepl("^end[ _]", sType)) lStack <- head(lStack, -1)
    else if (!is.na(dS$name[ii]))      lPath[dS$name[ii]] <- paste(c(lStack, dS$name[ii]), collapse = "/")
  }

  sVersion <- fKTB_request(sKTB_Asset, "/")$deployed_version_id

  # References already uploaded (server gives max 1000 records per page -> pagination).
    sVer    <- names(lMap)[lMap == "version"]   # KTB field with the Zotero item version (changes when edited/moved)
    sFields <- URLencode(sprintf('["%s","%s","_uuid"]', lPath[[sKey]], lPath[[sVer]]), reserved = TRUE)
    lSrv <- list(); nStart <- 0
    repeat {
      lR <- fKTB_request(sKTB_Asset, paste0("/data/?limit=1000&start=", nStart, "&fields=", sFields))
      lSrv <- c(lSrv, lR$results); nStart <- nStart + 1000
      if (nStart >= lR$count) break
    }
    dSrv <- data.frame(Key     = vapply(lSrv, function(x) fV(x[[lPath[[sKey]]]]), ""),
                       Version = vapply(lSrv, function(x) fV(x[[lPath[[sVer]]]]), ""),
                       ID      = vapply(lSrv, function(x) paste0("uuid:", x[["_uuid"]]), ""))
    dSrv <- dSrv[dSrv$Key != "" & !duplicated(dSrv$Key), ]

  # New references are created; references changed in Zotero replace the existing record; unchanged are skipped.
    iM    <- match(dCSV[[sKey]], dSrv$Key)
    bSend <- is.na(iM) | dCSV[[sVer]] != dSrv$Version[iM]
    lOld  <- dSrv$ID[iM][bSend]                 # NA = new record; otherwise instanceID of the record to replace
    dCSV  <- dCSV[bSend, ]
    if (nRows > 0) { dCSV <- head(dCSV, nRows); lOld <- head(lOld, nRows) }
    message(sum(!is.na(iM)), " already in KoboToolbox; ", sum(is.na(lOld)), " new, ",
            sum(!is.na(lOld)), " to replace (changed in Zotero)")

  # Local folder to keep copies of submissions.
    sDir <- file.path(dirname(sFileCSV), "KTB_submissions", format(Sys.time(), "%Y%m%d_%H%M"))
    dir.create(sDir, recursive = TRUE)
    for (ii in seq_len(nrow(dCSV))) {
      doc  <- xml_new_root(sKTB_Asset, id = sKTB_Asset, version = sVersion)
      lVal <- c(setNames(as.list(dCSV[ii, ]), lPath[names(dCSV)]),
              list(`__version__` = sVersion, `meta/instanceID` = paste0("uuid:", uuid::UUIDgenerate())),
              if (!is.na(lOld[ii])) list(`meta/deprecatedID` = lOld[ii]))   # deprecatedID = replace that record
    for (sP in names(lVal)) { # Creates group/field elements and writes the value
        n <- xml_root(doc)
        for (s in strsplit(sP, "/")[[1]]) {
          m <- xml_find_first(n, paste0("./", s))
          n <- if (inherits(m, "xml_missing")) xml_add_child(n, s) else m
        }
        xml_text(n) <- lVal[[sP]]
      }
      sF <- file.path(sDir, sprintf("row_%04d.xml", ii))
      write_xml(doc, sF)

#------------------------#
  # ACTUAL UPDATES IN KTB
    # (i) Uploads the CSV with references into Media, to be used in select_from_file
      fKTB_Media_upload <- function(Files, Asset) {
    
    # (ii) Populates the data in the References form, which hosts the status and reviewers, as well.
      if (bUpload) {
        r <- request(paste0(sKC, "/", sKTB_user, "/submission")) |>   # OpenRosa endpoint on kc, with KTB username (API v1 removed: 410)
          req_headers(Authorization = paste("Token", sKTB_Token), `X-OpenRosa-Version` = "1.0") |>
          req_body_multipart(xml_submission_file = curl::form_file(sF, type = "text/xml")) |>
          req_error(is_error = function(r) FALSE) |> req_perform()
        message(dCSV[[sKey]][ii], ": HTTP ", resp_status(r)) # 201 = created
        }
      }
      message(nrow(dCSV), " XML files in ", sDir, if (!bUpload) " (dry run: nothing sent)")

    # (iii) DEPLOYS
      fKTB_Deploy(sKTB_Asset, Method = "PATCH") 
#----------------------------------------------#
# END #
