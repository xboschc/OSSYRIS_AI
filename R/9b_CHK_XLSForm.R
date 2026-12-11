#library(reticulate)
library(jsonlite)

#system("pip install pandas openpyxl pyxform")
#or
#py_install(packages = c("pandas", "openpyxl", "pyxform"))

#-----------------------------------------------------------------------------------# # nolint: line_length_linter.
check_xlsform_integrity <- function(xlsform_path, script_path = "check_xlsform.py") {
#·# check_xlsform.py, by Jiayu Wang, Swiss TPH. # nolint
#·# Gemini 09/11/2026.
  
  # 1. Ensure the target file exists # nolint: indentation_linter.
  if (!file.exists(xlsform_path)) stop("Target XLSForm file not found.")
  if (!file.exists(script_path)) stop("Swiss TPH validation script 'check_xlsform.py' not found.")
  
  # 2. Call the validation engine using system command routines
  # (Using shQuote ensures paths containing spaces do not break the execution string)
  command <- paste("python", shQuote(script_path), shQuote(xlsform_path))
  output_json <- system(command, intern = T)
  
  # Ad hoc change to avoid subsequent error. In piloting, only removes the first six rows, which seem for internal controlling.
  output_json <- output_json[min(which(grepl("{", output_json, fixed = T))):length(output_json)]

  # 3. Parse JSON string directly into clean R structures
  result <- fromJSON(paste(output_json, collapse = "\n"))
  
  # 4. Generate user-facing print summaries 
  cat("\n=== INTEGRITY SUMMARY ===\n")
  cat("Pyxform Valid Syntax:", result$pyxform$valid, "\n")
  
  # Handle underlying core compiler structural errors
  if (!result$pyxform$valid && length(result$errors_explained) > 0) {
    cat("\n[!] Core Syntax Errors Found:\n")
    print(result$errors_explained[, c("plain_english", "locations")])
  }
  
  # Handle custom logic rules caught by Swiss TPH
  if (length(result$extra_issues) > 0) {
    cat("\n[!] Advanced Logic & Scope Integrity Issues:\n")
    print(result$extra_issues)
  } else if (result$pyxform$valid) {
    cat("\n✅ Form internal integrity perfectly verified!\n")
    if (length(result$polishing) > 0) {
      cat("\n💡 Polishing recommendations:\n")
      print(result$polishing)
    }
  }
  
return(invisible(result)) }
#-------------------------#

# --- Execution ---
# Run the pipeline on your target Excel worksheet
form_report <- check_xlsform_integrity("test.xlsx")
