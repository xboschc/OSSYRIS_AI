fPParameters <- function() {
  SwitchImportAll <<- FALSE
  SwitchExportXLS <<- FALSE
  SwitchExportCSV <<- FALSE

  SwitchStatDesc <<- FALSE # Allows the bulk processing of descriptive statistics.
  #SwitchExportToXLS <<- TRUE # Allows export of data outputs into Excel. It takes time!
  
  gvSession <<- "00" # Session - used in fLogs to distinguish Logs.txt

}