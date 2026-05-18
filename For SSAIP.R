library(readxl)
library(tidyr)
library(dplyr)
library(tidyverse)
library(openxlsx)
library(stringr)
library(forcats)
Sys.setlocale(category = "LC_ALL", locale = "Chinese (Traditional)_Hong Kong SAR.950")

# For SSAIP ---------------------------------------------------------------

month_folder <- "2026_03"
month_mmm <- "Mar"
date_name <- "202603"

## External.xlsx ----------------------------------------------------------

external_gen <- function(month_folder) {
  
  org_path <- getwd()
  
  setwd(file.path("Z:/Team2/SSAIP", month_folder, "Source"))
  
  # Figures from C&SD CPI
  b106_tb3.1_raw <- read_xlsx(grep("B106.*\\.xlsx$", list.files(), value = TRUE), sheet = "Table 3.1")
  b106_tb3.2_raw <- read_xlsx(grep("B106.*\\.xlsx$", list.files(), value = TRUE), sheet = "Table 3.2")
  
  b106_tb3.1 <- b106_tb3.1_raw %>% 
    slice(-c(1,4)) %>% 
    select(-c(1:2,10:15)) %>% 
    `colnames<-`(c("item","compcpi_index","compcpi_y2y","compcpi_m2m",
                   "cpia_index","cpia_y2y","cpia_m2m")) %>% 
    slice(c(1:3,35,52,71,77,93)) %>% 
    mutate(name_check = c("","","總指數","私人房屋租金","童裝外衣","文具","購買教科書","其他教育費用")) %>%
    select(1,2,4,3,5,7,6,8)
  
  b106_tb3.2 <- b106_tb3.2_raw %>% 
    slice(-c(1,4)) %>% 
    select(c(3,5,6,8)) %>% 
    `colnames<-`(c("compcpi_y2y","compcpi_may2y","cpia_y2y","cpia_may2y"))
  
  ccpi1920 <- b106_tb3.1[3,c(1:4)] %>%
    cbind(b106_tb3.2[3,c(1,2)])
  
  cpia1920 <- b106_tb3.1[3,c(1,5:7)] %>% 
    cbind(b106_tb3.2[3,c(3,4)])
  
  cpia_ph <- b106_tb3.1[4,c(1,5:7)]
  
  srecom <- b106_tb3.1[5:8,c(1,5)] %>% 
    pivot_wider(names_from = item,
                values_from = cpia_index)
  
  
  # Save Result
  setwd("V:/Team 2/Coco/R output for report")  
  
  wb <- createWorkbook()
  addWorksheet(wb, "Table 3.1")
  addWorksheet(wb, "Table 3.2")
  addWorksheet(wb, "CCPI-1920")
  addWorksheet(wb, "CPI(A)-1920")
  addWorksheet(wb, "CPI(A)-1920Private housing")
  addWorksheet(wb, "SRE commodity (1920)")
  writeData(wb, "Table 3.1", b106_tb3.1)
  writeData(wb, "Table 3.2", b106_tb3.2)
  writeData(wb, "CCPI-1920", ccpi1920)
  writeData(wb, "CPI(A)-1920", cpia1920)
  writeData(wb, "CPI(A)-1920Private housing", cpia_ph)
  writeData(wb, "SRE commodity (1920)", srecom)
  product_name <- paste0("External use_",date_name,".xlsx")
  saveWorkbook(wb, product_name, overwrite = TRUE)
  
  setwd(org_path)
  
}

external_gen(month_folder)


## 2019 - 20 based PR_T1_MMMYYYY.xlsx ------------------------------------

###### Download the Annex 1 on C&SD first#####
basedpr <- function(month_folder,month_mmm,date_name) {
  
  org_path <- getwd()
  
  # 12 MA
  setwd(file.path("Z:/Team2/SSAIP", month_folder))
  
  ssaip12ma_food_raw <- read_xls("2019 - 20 based working.xls", sheet = "Food")
  ssaip12ma_ele_raw <- read_xls("2019 - 20 based working.xls", sheet = "Electricity, gas, water")
  ssaip12ma_alc_raw <- read_xls("2019 - 20 based working.xls", sheet = "Alcoholic drinks and tobacco")
  ssaip12ma_cloth_raw <- read_xls("2019 - 20 based working.xls", sheet = "Clothing and footwear")
  ssaip12ma_dur_raw <- read_xls("2019 - 20 based working.xls", sheet = "Durable goods")
  ssaip12ma_miscg_raw <- read_xls("2019 - 20 based working.xls", sheet = "Misc. goods")
  ssaip12ma_tran_raw <- read_xls("2019 - 20 based working.xls", sheet = "Transport")
  ssaip12ma_miscs_raw <- read_xls("2019 - 20 based working.xls", sheet = "Misc. services")
  ssaip12ma_all_raw <- read_xls(paste0("2019 - 20 based SSAIP_",date_name,".xls"))
  
  ssaip12ma_food <- ssaip12ma_food_raw %>% 
    slice(-c(1:3)) %>% 
    filter(!is.na(...22)) %>% 
    filter(...2 == month_mmm) %>% 
    select(c(2,22,46,70)) %>% 
    rename("month" = "...2") %>% 
    pivot_longer(cols = starts_with("..."),
                 names_to = "item",
                 names_prefix = "...",
                 values_to = "12ma",
                 values_drop_na = TRUE) %>% 
    mutate(item = c("food","takeaway","basic food"))
  
  ssaip12ma_ele <- ssaip12ma_ele_raw %>% 
    slice(-c(1:3)) %>% 
    filter(!is.na(...22)) %>% 
    filter(...2 == month_mmm) %>% 
    select(c(2,22)) %>% 
    rename("month" = "...2") %>% 
    pivot_longer(cols = starts_with("..."),
                 names_to = "item",
                 names_prefix = "...",
                 values_to = "12ma",
                 values_drop_na = TRUE) %>% 
    mutate(item = c("electricity"))
  
  ssaip12ma_alc <- ssaip12ma_alc_raw %>% 
    slice(-c(1:3)) %>% 
    filter(!is.na(...22)) %>% 
    filter(...2 == month_mmm) %>% 
    select(c(2,22)) %>% 
    rename("month" = "...2") %>% 
    pivot_longer(cols = starts_with("..."),
                 names_to = "item",
                 names_prefix = "...",
                 values_to = "12ma",
                 values_drop_na = TRUE) %>% 
    mutate(item = c("alcoholic"))
  
  ssaip12ma_cloth <- ssaip12ma_cloth_raw %>% 
    slice(-c(1:3)) %>% 
    filter(!is.na(...22)) %>% 
    filter(...2 == month_mmm) %>% 
    select(c(2,22)) %>% 
    rename("month" = "...2") %>% 
    pivot_longer(cols = starts_with("..."),
                 names_to = "item",
                 names_prefix = "...",
                 values_to = "12ma",
                 values_drop_na = TRUE) %>% 
    mutate(item = c("clothing"))
  
  ssaip12ma_dur <- ssaip12ma_dur_raw %>% 
    slice(-c(1:3)) %>% 
    filter(!is.na(...22)) %>% 
    filter(...2 == month_mmm) %>% 
    select(c(2,22)) %>% 
    rename("month" = "...2") %>% 
    pivot_longer(cols = starts_with("..."),
                 names_to = "item",
                 names_prefix = "...",
                 values_to = "12ma",
                 values_drop_na = TRUE) %>% 
    mutate(item = c("durable"))
  
  ssaip12ma_miscg <- ssaip12ma_miscg_raw %>% 
    slice(-c(1:3)) %>% 
    filter(!is.na(...22)) %>% 
    filter(...2 == month_mmm) %>% 
    select(c(2,22)) %>% 
    rename("month" = "...2") %>% 
    pivot_longer(cols = starts_with("..."),
                 names_to = "item",
                 names_prefix = "...",
                 values_to = "12ma",
                 values_drop_na = TRUE) %>% 
    mutate(item = c("misc goods"))
  
  ssaip12ma_tran <- ssaip12ma_tran_raw %>% 
    slice(-c(1:3)) %>% 
    filter(!is.na(...22)) %>% 
    filter(...2 == month_mmm) %>% 
    select(c(2,22)) %>% 
    rename("month" = "...2") %>% 
    pivot_longer(cols = starts_with("..."),
                 names_to = "item",
                 names_prefix = "...",
                 values_to = "12ma",
                 values_drop_na = TRUE) %>% 
    mutate(item = c("transport"))
  
  ssaip12ma_miscs <- ssaip12ma_miscs_raw %>% 
    slice(-c(1:3)) %>% 
    filter(!is.na(...22)) %>% 
    filter(...2 == month_mmm) %>% 
    select(c(2,22)) %>% 
    rename("month" = "...2") %>% 
    pivot_longer(cols = starts_with("..."),
                 names_to = "item",
                 names_prefix = "...",
                 values_to = "12ma",
                 values_drop_na = TRUE) %>% 
    mutate(item = c("misc services"))
  
  ssaip12ma_all <- ssaip12ma_all_raw %>% 
    slice(-c(1:3)) %>% 
    filter(!is.na(...17)) %>% 
    filter(...2 == month_mmm) %>% 
    select(c(2,17)) %>% 
    rename("month" = "...2") %>% 
    pivot_longer(cols = starts_with("..."),
                 names_to = "item",
                 names_prefix = "...",
                 values_to = "12ma",
                 values_drop_na = TRUE) %>% 
    mutate(item = c("all items"))
  
  # 12 MA - Merge
  ssaip12ma <- ssaip12ma_food %>% 
    rbind(ssaip12ma_ele, ssaip12ma_alc, ssaip12ma_cloth,
          ssaip12ma_dur, ssaip12ma_miscg, ssaip12ma_tran,
          ssaip12ma_miscs, ssaip12ma_all) %>% 
    mutate(name_check = case_when(
      str_detect(item, "takeaway") ~ "外出用膳及外賣",
      str_detect(item, "basic food") ~ "基本食品",
      str_detect(item, "\\bfood\\b") ~ "食品",
      str_detect(item, "electricity") ~ "電力、燃氣及水",
      str_detect(item, "alcoholic") ~ "煙酒",
      str_detect(item, "clothing") ~ "衣履",
      str_detect(item, "durable") ~ "耐用物品",
      str_detect(item, "misc goods") ~ "雜項物品",
      str_detect(item, "transport") ~ "交通",
      str_detect(item, "misc services") ~ "雜項服務",
      str_detect(item, "all items") ~ "總指數",
      TRUE ~ NA_character_
    )) %>% 
    select(-item)
  
  # Weight of SSAIP
  setwd(file.path("Z:/Team2/SSAIP", month_folder, "Source"))
  
  weight_raw <- read_xlsx("SSAIP_SWD.xlsx", sheet = "Change")
  
  ssaip <- weight_raw %>% 
    slice(-c(1:3,15:24)) %>% 
    `colnames<-`(c("item", "ssaip_weight","ssaip_index","ssaip_m2m","ssaip_y2y")) %>% 
    mutate(item_clean = str_to_lower(item),               # make matching case-insensitive
           # replace non-breaking spaces and other Unicode NBSP variants with normal spaces
           item_clean = str_replace_all(item_clean, "\\u00A0", " "),
           item_clean = str_squish(item_clean)) %>%       # trim and collapse repeated spaces
    mutate(name_check = case_when(
      str_detect(item_clean, "meals out and takeaway food") ~ "外出用膳及外賣",
      str_detect(item_clean, "basic food") ~ "基本食品",
      str_detect(item_clean, "\\bfood\\b") ~ "食品",
      str_detect(item_clean, "electricity") ~ "電力、燃氣及水",
      str_detect(item_clean, "alcoholic") ~ "煙酒",
      str_detect(item_clean, "clothing") ~ "衣履",
      str_detect(item_clean, "durable") ~ "耐用物品",
      str_detect(item_clean, "miscellaneous goods") ~ "雜項物品",
      str_detect(item_clean, "transport") ~ "交通",
      str_detect(item_clean, "miscellaneous services") ~ "雜項服務",
      str_detect(item_clean, "all items") ~ "總指數",
      TRUE ~ NA_character_
    )) %>%
    select(-item)
  
  
  # Index and change of Comp CPI, CPIA
  setwd(file.path("Z:/Team2/SSAIP", month_folder, "Source"))
  
  b106_tb3.1_raw <- read_xlsx(grep("B106.*\\.xlsx$", list.files(), value = TRUE), sheet = "Table 3.1")
  
  index_change_cpi <- b106_tb3.1_raw %>% 
    slice(-c(1,2,4)) %>% 
    select(3:5,7:8) %>% 
    `colnames<-`(c("item","compcpi_index","compcpi_y2y",
                   "cpia_index","cpia_y2y")) %>% 
    slice(c(2:5,32,37,42,46,58,67,78,90)) %>% 
    mutate(name_check = case_when(
      str_detect(item, "總") ~ "總指數",
      str_detect(item, "外出") ~ "外出用膳及外賣",
      str_detect(item, "基本食品") ~ "基本食品",
      str_detect(item, "\\b食品\\b") ~ "食品",
      str_detect(item, "住屋") ~ "住屋",
      str_detect(item, "電力") ~ "電力、燃氣及水",
      str_detect(item, "煙酒") ~ "煙酒",
      str_detect(item, "衣履") ~ "衣履",
      str_detect(item, "耐用") ~ "耐用物品",
      str_detect(item, "雜項物品") ~ "雜項物品",
      str_detect(item, "交通") ~ "交通",
      str_detect(item, "雜項服務") ~ "雜項服務",
      TRUE ~ NA_character_
    )) %>% 
    select(-item)
  
  # Weight of Comp CPI, CPIA
  setwd("C:/Users/yucocows/Downloads")
  
  cpi_annex1_raw <- read_xlsx(grep("Annex_1 to CPI Report.*\\.xlsx$", list.files(), value = TRUE))
  
  weight_cpi <- cpi_annex1_raw %>% 
    slice(-c(1:7)) %>% 
    select(2,4,5) %>% 
    `colnames<-`(c("item","compcpi_weight","cpia_weight")) %>% 
    slice(c(1:4,31,36,41,45,57,66,77,89)) %>% 
    mutate(name_check = case_when(
      str_detect(item, "總") ~ "總指數",
      str_detect(item, "外出") ~ "外出用膳及外賣",
      str_detect(item, "基本食品") ~ "基本食品",
      str_detect(item, "\\b食品\\b") ~ "食品",
      str_detect(item, "住屋") ~ "住屋",
      str_detect(item, "電力") ~ "電力、燃氣及水",
      str_detect(item, "煙酒") ~ "煙酒",
      str_detect(item, "衣履") ~ "衣履",
      str_detect(item, "耐用") ~ "耐用物品",
      str_detect(item, "雜項物品") ~ "雜項物品",
      str_detect(item, "交通") ~ "交通",
      str_detect(item, "雜項服務") ~ "雜項服務",
      TRUE ~ NA_character_
    )) %>% 
    select(-item)
  
  
  
  # Summarize
  ssaip_cpi_cmb <- ssaip %>% 
    full_join(ssaip12ma, by = "name_check") %>% 
    full_join(weight_cpi, by = "name_check") %>% 
    full_join(index_change_cpi, by = "name_check") %>% 
    select(7,5,6,1,8,2:4,9,11,12,10,13,14) %>% 
    mutate(name_check = fct_relevel(name_check,
                                    "食品","外出用膳及外賣","基本食品","住屋",
                                    "電力、燃氣及水","煙酒","衣履","耐用物品",
                                    "雜項物品","交通","雜項服務","總指數"),
           across(4:14, ~ as.numeric(.x)),
           `12ma` = `12ma`*100) %>%
    arrange(name_check)
  
  
  # Save Result
  setwd("V:/Team 2/Coco/R output for report")  
  
  wb <- createWorkbook()
  addWorksheet(wb, "ssaip_cpi_cmb")
  writeData(wb, "ssaip_cpi_cmb", ssaip_cpi_cmb)
  product_name <- paste0("2019 - 20 based PR_T1 use_",date_name,".xlsx")
  saveWorkbook(wb, product_name, overwrite = TRUE)
  
  setwd(org_path)
  
}

basedpr(month_folder,month_mmm,date_name)
