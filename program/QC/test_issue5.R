# Test for issue #5
# ------ Remove objects ------
rm(list=ls())
library(readxl)
library(here)
new_file <- here("output", "QC", "CS-17-Molecular定期報告_20261202.xlsx")

# Table1: header at row 3
table1 <- read_excel(new_file, sheet="Table1", col_types="text",
                     range=cell_limits(c(3, 1), c(NA, NA)))
# Table2: header at row 3, exclude footnote rows ("*1:...", "*2:...")
table2 <- read_excel(new_file, sheet="Table2", col_types="text",
                     range=cell_limits(c(3, 1), c(NA, NA)))
table2 <- table2[is.na(table2[[1]]) | !startsWith(table2[[1]], "*"), ]

csv_table2 <- read.csv("/Users/mariko/Downloads/test_issue5_table2.csv", stringsAsFactors=F, fileEncoding="utf-8")

# Match csv_table2 with table2 by id and 症例番号
library(dplyr)
table2_case <- table2 %>% filter(!is.na(症例番号)) %>% select(症例番号, 医療機関名)
check_table2 <- csv_table2 %>% mutate(id=as.character(id)) %>%
  left_join(table2_case, by=c("id"="症例番号")) %>%
  mutate(match=site == 医療機関名)
if (isTRUE(all(check_table2$match))){
  cat("Table2 OK\n")
} else {
  print(check_table2 %>% filter(!match | is.na(match)))
  stop("医療機関名が一致しない症例があります")
}

# ------ Table1 ------
csv_table1 <- read.csv("/Users/mariko/Downloads/test_issue5_table1.csv", stringsAsFactors=F, fileEncoding="utf-8")
# Match csv_table1 with table1 by site and 医療機関名
check_table1 <- csv_table1 %>% mutate(count=as.character(count)) %>%
  left_join(table1, by=c("site"="医療機関名")) %>%
  mutate(match=count == 症例数)
if (isTRUE(all(check_table1$match))){
  cat("Table1 OK\n")
} else {
  print(check_table1 %>% filter(!match | is.na(match)))
  stop("Table1: 症例数が一致しない医療機関があります")
}
