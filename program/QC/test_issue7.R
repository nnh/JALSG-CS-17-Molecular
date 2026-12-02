# Test for issue #7
# Compare output xlsx before and after the fix cell by cell and print differences to the console
# ------ Remove objects ------
rm(list=ls())
# ------ library ------
library(readxl)
library(here)
old_file <- here("output", "QC", "issue7修正前_CS-17-Molecular定期報告_20261202.xlsx")
new_file <- here("output", "QC", "CS-17-Molecular定期報告_20261202.xlsx")

# Read a sheet as a character matrix starting from cell A1
ReadSheet <- function(file, sheet){
  df <- read_excel(file, sheet=sheet, col_names=F, col_types="text",
                   range=cell_limits(c(1, 1), c(NA, NA)), .name_repair="minimal")
  m <- as.matrix(df)
  m[is.na(m)] <- ""
  return(m)
}

# Convert a column number to a letter (1 -> A, 27 -> AA)
ColLetter <- function(n){
  sapply(n, function(x){
    res <- ""
    while (x > 0){
      res <- paste0(LETTERS[(x - 1) %% 26 + 1], res)
      x <- (x - 1) %/% 26
    }
    return(res)
  })
}

old_sheets <- excel_sheets(old_file)
new_sheets <- excel_sheets(new_file)
cat("Old:", old_file, "\n")
cat("New:", new_file, "\n\n")
if (!identical(old_sheets, new_sheets)){
  cat("Sheet names differ\n  Old:", old_sheets, "\n  New:", new_sheets, "\n\n")
}

total_diff <- 0
for (sheet in intersect(old_sheets, new_sheets)){
  old_m <- ReadSheet(old_file, sheet)
  new_m <- ReadSheet(new_file, sheet)
  # Align both matrices to the same size
  n_row <- max(nrow(old_m), nrow(new_m))
  n_col <- max(ncol(old_m), ncol(new_m))
  Pad <- function(m){
    res <- matrix("", n_row, n_col)
    res[seq_len(nrow(m)), seq_len(ncol(m))] <- m
    return(res)
  }
  old_m <- Pad(old_m)
  new_m <- Pad(new_m)
  idx <- which(old_m != new_m, arr.ind=T)
  idx <- idx[order(idx[, "row"], idx[, "col"]), , drop=F]
  cat("====", sheet, ":", nrow(idx), "cell(s) differ ====\n")
  if (nrow(idx) > 0){
    print(data.frame(cell=paste0(ColLetter(idx[, "col"]), idx[, "row"]),
                     old=old_m[idx], new=new_m[idx]),
          row.names=F, right=F)
  }
  cat("\n")
  total_diff <- total_diff + nrow(idx)
}
cat("Total:", total_diff, "cell(s) differ\n")
