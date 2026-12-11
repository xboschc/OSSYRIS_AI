#---------------------------------#
#fXLSForm_SR_to_AI <- function() {
#·# Input: XLSForm in xlsx; Output: data extraction forms for AI in xlsx.

# MANUAL EDITS #
sXLSFrom_folder <- "KoboToolbox"
  sXLSForm_project <- "20_OSSYRIS_AI"
  sXLSForm_file <- "OSSYRIS AI dataextraction en_v"
# END OF MANUAL EDITS #

  # (A) Retrieves master XLSForm survey workbook.
    sXLSForm_path <- paste0(grep(sXLSFrom_folder, list.dirs(dirname(dirname(getwd())), recursive = F), value = T, ignore.case = T), "/", sXLSForm_project)
    wbXLSForm     <- fRetrieveSave(Path = sXLSForm_path, File = sXLSForm_file, Ext = "xlsx")
    dOssyris      <- read_xlsx(wbXLSForm, "OSSYRIS")
    dSurvey       <- read_xlsx(wbXLSForm, "survey")
    dChoices      <- read_xlsx(wbXLSForm, "choices")
    
  # (B) PREPARATIONS - Identifies form 'section' for human and for AI data extraction. # nolint: line_length_linter.
    mFound1     <- fFind2(dOssyris, "Section")
    mFound2     <- fFind2(dOssyris, "Sections_human")
    mFound3     <- fFind2(dOssyris, "Sections_AI")
    dSections   <- dOssyris[which(dOssyris[,mFound1[1, 2]] == "Section"), c(mFound2[,2], mFound3[,2])]
    colnames(dSections) <- c("Human", "AI")

    # Adds sections to 'human' template to have all items classified.
    dSurvey$Section_Human <- NA
    for(sSection in rev(na.omit(dSections$Human))) {
      nSecStartRow <- which(grepl(paste0("^", sSection), dSurvey$LABEL))
      dSurvey$Section_Human[nSecStartRow : nrow(dSurvey)][is.na(dSurvey$Section_Human[nSecStartRow : nrow(dSurvey)])] <- sSection
      }
  
    # Updates Sections AI
      dSurvey$Section_AI <- unlist(lapply(dSurvey$Section_Human, function(x) dSections$AI[dSections$Human == x][1]))
        
    # Subsets rows relevant for AI
      lColsAI   <- colnames(dSurvey)[grepl("^AI_", colnames(dSurvey))]
      dSurveyAI <- dSurvey[!is.na(dSurvey$AI_LABEL), c("Section_Human", "Section_AI", "name", lColsAI, "type", "constraint", "COLOUR")]

  # (C) Creates the AI workbook with templates.
    wbAItemplate <- wb_workbook()
    
    for(sSection in unique(dSections$AI)) {
      wbAItemplate <- wb_add_worksheet(wbAItemplate, sheet = sSection, ) |>
          wb_add_data(x = dSurveyAI[dSurveyAI$Section_AI == sSection,])
    }
    wb_save(wbAItemplate, "caca.xlsx", overwrite = T)
    
#retrun(NA) }
#----------#