XLSForm_file <- "OSSYRIS_AI_SR_MASTER_2_dataextraction_en_v23"

#--------------------------------#
#fXLSForm_SR_to_AI <- function(XLSForm_file) {
#·# Input: XLSForm in xlsx; Output: data extraction forms for AI in xlsx, to be directly sent to AI.

# MANUAL EDITS #
  sXLSFrom_folder <- "KoboToolbox"
  sXLSForm_project <- "20_OSSYRIS_AI"
  sXLSForm_file <- "OSSYRIS AI dataextraction"
  sXLSForm_AI_file <- sub("_(?=[^_]*$)", "_AI_", XLSForm_file, perl = TRUE)
# END OF MANUAL EDITS #

  # (A) Retrieves master XLSForm survey workbook.
    sXLSForm_path <- paste0(grep(sXLSFrom_folder, list.dirs(dirname(dirname(getwd())), recursive = F), value = T, ignore.case = T), "/", sXLSForm_project)
    wbXLSForm     <- fRetrieveSave(Path = sXLSForm_path, File = XLSForm_file, Ext = "xlsx")
    dSurvey       <- read_xlsx(wbXLSForm,"survey")
    dChoices      <- read_xlsx(wbXLSForm,"choices")
    
    # Subsets cols relevant for AI.
      lColsAI   <- colnames(dSurvey)[grepl("^AI_", colnames(dSurvey))]
      dSurveyAI <- dSurvey[!is.na(dSurvey$AI_LABEL), c("name", lColsAI, "type", "constraint", "COLOUR")]

    # Subsets rows relevant for AI.
      dSurveyAI <- dSurveyAI[!is.na(dSurveyAI$AI_SECTION),]
  
  # (B) Ad hoc arranjements
    # Substitute NA with ""
      dSurveyAI[is.na(dSurveyAI)] <- ""
      dChoices[is.na(dChoices)]   <- ""
      
    # Sorts rows (e.g. to keep order in X_desc, X, X_lbl)
      dSurveyAI <- dSurveyAI[order(dSurveyAI$AI_ii),]
    
    # New items that do not use existing variables (names are created in AI_COMMENTS column)
      dSurveyAI$name[which(dSurveyAI$name == "")] <- 
              str_match(dSurveyAI$AI_COMMENTS[which(dSurveyAI$name == "")],
                "name\\s*=\\s*([^|]+)")[, 2] |> str_trim()

  # (C) Creates the AI workbook with templates.
    wbAItemplate <- wb_workbook()

    for(sSection in c(sort(unique(dSurveyAI$AI_SECTION)), "choices")) {
      if(sSection != "choices") {
             dData_ii <- t(dSurveyAI[dSurveyAI$AI_SECTION == sSection,
                        c("AI_ii", "name", "AI_LABEL", "AI_PROMPT", "AI_SOURCE", "constraint", "COLOUR")]) 
             dData_ii <- cbind(AI_Items = c("Sequence number", "Variable", "Label", "AI prompt", "Source", "Constraint", "Colour"),
                          dData_ii)  }
      else { dData_ii <- dChoices }
      
      wbAItemplate <- wb_add_worksheet(wbAItemplate, sheet = sSection, ) |>
          wb_add_data(x = dData_ii, col_names = F)
    }
    wb_save(wbAItemplate, file = paste0(sXLSForm_path, "/", sXLSForm_AI_file, ".xlsx"), overwrite = T)
    
#return(wbAItemplate) }
#---------------------#