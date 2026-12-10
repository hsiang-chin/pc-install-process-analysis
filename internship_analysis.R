# =====================================================================
#  工讀實務實習報告（一）第二章 2.4 節統計分析程式
#  題目：企業電腦系統安裝流程優化（工業工程與管理系 工讀實務實習）
#  說明：本程式已去識別化，不含任何人員姓名、帳號、IP 或原始資料
#
#  用途：讀取原始安裝紀錄，產生報告第二章 2.4 節的所有表格、統計檢定與圖表
#    1. 手動安裝計時紀錄  logs/SOP_Timer_<電腦名稱>_<日期>.csv   （10 月，40 台）
#    2. 腳本安裝日誌      logs/setup_<電腦名稱>_<時間>.log        （10 月底～12 月）
#    3. 交機檢核表        check_records.xlsm（工作表 115-10月、115-11月、115-12月）
#
#  執行方式：在 RStudio 開啟本檔，把 data_dir 改成資料所在資料夾後，按 Source
#            人員姓名與測試機命名規則以環境變數設定（見 README），不寫在程式中
#  需要套件：readxl, dplyr, tidyr, ggplot2, car
#    install.packages(c("readxl", "dplyr", "tidyr", "ggplot2", "car"))
#  輸出：output/ 資料夾（表格 CSV、圖 PNG、results.txt 檢定結果）
# =====================================================================

suppressPackageStartupMessages({
  library(readxl)
  library(dplyr)
  library(tidyr)
  library(ggplot2)
  library(car)      # leveneTest
})

# ---------------------------------------------------------------------
# 0. 參數設定
# ---------------------------------------------------------------------
data_dir   <- "."                                  # 放 logs/ 與 check_records.xlsm 的資料夾
log_dir    <- file.path(data_dir, "logs")
excel_file <- file.path(data_dir, "check_records.xlsm")
out_dir    <- file.path(data_dir, "output")
dir.create(out_dir, showWarnings = FALSE)

alpha        <- 0.05
fix_version  <- "2026.11.27"   # 此版本（含）以後視為「腳本改版後」
my_name      <- Sys.getenv("TECH_A_NAME")   # 檢核表中含此姓名的人員代號為 A，其餘為 B（姓名不寫入程式）
test_pattern <- Sys.getenv("TEST_PC_PATTERN", "^(TEST|DESKTOP-)")  # 測試機電腦名稱的規則（正規表示式）

# 中文字型：Windows 用微軟正黑體，其他系統用文泉驛正黑
cjk_font <- if (.Platform$OS.type == "windows") "Microsoft JhengHei" else "WenQuanYi Zen Hei"
if (.Platform$OS.type == "windows") {
  windowsFonts(`Microsoft JhengHei` = windowsFont("Microsoft JhengHei"))
}
theme_set(theme_bw(base_family = cjk_font, base_size = 11))
col_manual <- "#4C72B0"
col_script <- "#DD8452"

# 把檢定結果同時印在畫面並寫進 results.txt
result_file <- file.path(out_dir, "results.txt")
cat("", file = result_file)
say <- function(...) {
  txt <- paste0(...)
  cat(txt, "\n")
  cat(txt, "\n", file = result_file, append = TRUE)
}
say_obj <- function(obj) {
  txt <- capture.output(print(obj))
  cat(txt, sep = "\n")
  cat(txt, sep = "\n", file = result_file, append = TRUE)
}

# 讀取文字檔：先試 UTF-8，失敗改用 Big5（手動計時表有兩種編碼）
read_text <- function(path) {
  raw <- readBin(path, "raw", file.info(path)$size)
  if (length(raw) >= 3 && all(raw[1:3] == as.raw(c(0xEF, 0xBB, 0xBF)))) raw <- raw[-(1:3)]
  txt <- rawToChar(raw)
  Encoding(txt) <- "UTF-8"
  if (!validUTF8(txt)) txt <- iconv(rawToChar(raw), from = "BIG5", to = "UTF-8", sub = "?")
  strsplit(txt, "\r?\n")[[1]]
}

# ---------------------------------------------------------------------
# 1. 手動安裝：SOP 計時表
# ---------------------------------------------------------------------
manual_files <- list.files(log_dir, pattern = "^SOP_Timer_.*\\.csv$", full.names = TRUE)

manual_steps <- bind_rows(lapply(manual_files, function(f) {
  info <- regmatches(basename(f), regexec("^SOP_Timer_(.+)_(\\d{4}-\\d{2}-\\d{2})\\.csv$", basename(f)))[[1]]
  d <- read.csv(text = read_text(f), stringsAsFactors = FALSE, check.names = FALSE)
  d <- d[!is.na(suppressWarnings(as.numeric(d[["步驟序號"]]))), ]   # 去掉最後一列「匯出時間」
  t0 <- trimws(d[["開始時間"]][1])                         # 例：下午12:18:52
  pm <- startsWith(t0, "下午"); hms <- as.numeric(strsplit(sub("^(上午|下午)", "", t0), ":")[[1]])
  hh <- hms[1] %% 12 + ifelse(pm, 12, 0)
  start <- as.POSIXct(info[3], tz = "UTC") + hh * 3600 + hms[2] * 60 + hms[3]
  data.frame(name     = info[2],
             date     = as.Date(info[3]),
             start    = start,
             category = trimws(d[["分類"]]),
             item     = sub("\\(.*\\)$", "", trimws(d[["項目名稱"]])),
             minutes  = as.numeric(d[["耗時(秒)"]]) / 60,
             stringsAsFactors = FALSE)
}))

manual <- manual_steps %>%
  group_by(name, date, start) %>%
  summarise(total = sum(minutes),
            # 公平比較：不含重新開機等待、不含 Office 修補包（腳本的 Office 更新另外排除）
            core  = sum(minutes[!grepl("重開", item) & !grepl("修補包", item)]),
            wu    = sum(minutes[item == "更新win"]),
            .groups = "drop") %>%
  mutate(method = "手動", ver = "手動")

# ---------------------------------------------------------------------
# 2. 腳本安裝：工具日誌
#    每一步的耗時 = 「step X start」到下一個「step X -> 結果」的時間；
#    跨越重開機（中間出現新的 tool start）或時鐘倒退的區間不計
# ---------------------------------------------------------------------
parse_setup_log <- function(f) {
  lines <- read_text(f)
  m <- regmatches(lines, regexec("^(\\d{4}-\\d\\d-\\d\\d \\d\\d:\\d\\d:\\d\\d) \\[(\\w+)\\] (.*)$", lines))
  m <- m[lengths(m) == 4]
  ts  <- as.POSIXct(sapply(m, `[`, 2), format = "%Y-%m-%d %H:%M:%S", tz = "UTC")
  msg <- sapply(m, `[`, 4)

  name <- NA; ver <- NA; tech <- NA
  open_start <- list(); dur <- list(); status <- list()
  for (i in seq_along(msg)) {
    s <- msg[i]
    if (startsWith(s, "tool start")) {
      open_start <- list()                                   # 重開機：未結束的區間作廢
      if (is.na(ver)) ver <- sub(".*config ([^,]+),.*", "\\1", s)
    }
    if (grepl("inputs:.*name=", s)) {
      name <- trimws(sub(".*name=([^,]+).*", "\\1", s))
      tech <- trimws(sub(".*tech=([^,]+).*", "\\1", s))
    }
    if (grepl("^step \\w+ start", s)) {
      open_start[[sub("^step (\\w+) start.*", "\\1", s)]] <- ts[i]
    } else if (grepl("^step \\w+ -> \\w+", s)) {
      step <- sub("^step (\\w+) -> (\\w+).*", "\\1", s)
      st   <- sub("^step (\\w+) -> (\\w+).*", "\\2", s)
      if (st == "Running") next
      status[[step]] <- st
      if (!is.null(open_start[[step]])) {
        d <- as.numeric(difftime(ts[i], open_start[[step]], units = "mins"))
        if (d >= 0) dur[[step]] <- c(dur[[step]], d)       # 時鐘倒退的區間捨棄
        open_start[[step]] <- NULL
      }
    }
  }
  if (is.na(name)) name <- sub("_(\\d{8}_\\d{4}|progress)\\.log$", "", sub("^setup_", "", basename(f)))
  steps <- sapply(dur, sum)
  list(summary = data.frame(file = basename(f), name = name,
                            date = as.Date(format(min(ts), "%Y-%m-%d")),
                            start = min(ts),
                            ver = ver, tech = tech,
                            total = sum(steps),
                            core  = sum(steps[!names(steps) %in% c("OfficeUpdate", "UploadLog")]),
                            wu    = if ("WindowsUpdate" %in% names(steps)) steps[["WindowsUpdate"]] else 0,
                            complete = identical(status[["Office"]], "Done") &&
                                       identical(status[["WindowsUpdate"]], "Done"),
                            stringsAsFactors = FALSE),
       steps = if (length(steps)) data.frame(file = basename(f), step = names(steps), minutes = unname(steps)) else NULL)
}

script_files <- list.files(log_dir, pattern = "^setup_.*\\.log$", full.names = TRUE)
parsed       <- lapply(script_files, parse_setup_log)
script_all   <- bind_rows(lapply(parsed, `[[`, "summary"))
script_steps <- bind_rows(lapply(parsed, `[[`, "steps"))

is_test <- grepl(test_pattern, script_all$name)
say("腳本日誌共 ", nrow(script_all), " 份；測試機 ", sum(is_test),
    " 份；未完成主要步驟 ", sum(!script_all$complete & !is_test), " 份")

# 手動安裝的人員由交機檢核表對應
read_check_sheet <- function(sheet) {
  d <- read_excel(excel_file, sheet = sheet, col_names = FALSE, .name_repair = "minimal")
  d <- as.data.frame(d[-1, 1:12])
  names(d) <- c("seq", "name", "tech", "time", "硬體與外觀", "系統設定", "作業系統",
                "驅動程式", "網路與安全", "常用軟體", "最終驗收", "note")
  d <- d[!is.na(suppressWarnings(as.numeric(d$seq))) & !is.na(d$name), ]
  d$sheet <- sheet
  d$name  <- trimws(d$name)
  d
}
check <- bind_rows(lapply(c("115-10月", "115-11月", "115-12月"), read_check_sheet))
# 由檢核表建立「人員帳號 → 代號」對照（不在程式中寫死帳號）
tech_code <- check %>% distinct(tech) %>% filter(grepl("/", tech)) %>%
  mutate(id = sub("/.*", "", tech), code = ifelse(nzchar(my_name) & grepl(my_name, tech, fixed = TRUE), "A", "B")) %>%
  distinct(id, .keep_all = TRUE)
tech_code <- setNames(tech_code$code, tech_code$id)

script <- script_all[!is_test & script_all$complete, ] %>%
  arrange(start) %>% group_by(name) %>% slice_tail(n = 1) %>% ungroup() %>%
  mutate(method = "腳本",
         tech   = unname(tech_code[tech]),
         ver    = ifelse(ver >= fix_version, "腳本改版後", "腳本初版"))
say("有效腳本樣本：", nrow(script), " 台")

oct_tech <- check %>% filter(sheet == "115-10月") %>%
  mutate(tech = unname(tech_code[sub("/.*", "", tech)])) %>% select(name, tech)
manual <- manual %>% left_join(oct_tech, by = "name")

an <- bind_rows(manual %>% mutate(group = "手動"),
                script %>% mutate(group = ver)) %>%
  mutate(group = factor(group, levels = c("手動", "腳本初版", "腳本改版後")))
# 輸出前把電腦名稱換成匿名代號（PC001、PC002…），避免檔案含可識別資訊
an$pc_id <- sprintf("PC%03d", as.integer(factor(an$name)))
write.csv(an %>% select(pc_id, date, start, method, group, tech, core, wu, total),
          file.path(out_dir, "analysis_data.csv"), row.names = FALSE, fileEncoding = "UTF-8")

# ---------------------------------------------------------------------
# 3. 資料缺漏檢查：檢核表有紀錄、但沒有日誌的電腦
# ---------------------------------------------------------------------
# 電腦名稱同時取日誌內容的 name= 與檔名，避免改名造成誤判
script_names <- unique(c(script_all$name, sub("_(\\d{8}_\\d{4}|progress)\\.log$", "", sub("^setup_", "", script_all$file))))
missing <- check %>% filter(sheet != "115-10月") %>% distinct(name, .keep_all = TRUE) %>% select(sheet, name) %>%
  filter(!name %in% script_names)
say("\n== 資料缺漏 ==")
say("11～12 月檢核表有紀錄但沒有安裝日誌：", nrow(missing), " 台（不納入時間分析、不以推估值補齊）")
say_obj(table(missing$sheet))
write.csv(missing %>% count(sheet, name = "台數"), file.path(out_dir, "missing_logs.csv"), row.names = FALSE, fileEncoding = "UTF-8")

# ---------------------------------------------------------------------
# 4. 敘述統計（表 2-5）
# ---------------------------------------------------------------------
desc <- an %>% group_by(group) %>%
  summarise(樣本數 = n(), 平均數 = mean(core), 標準差 = sd(core), 中位數 = median(core),
            最小值 = min(core), 最大值 = max(core), .groups = "drop") %>%
  mutate(across(where(is.double), ~ round(.x, 1)))
say("\n== 表 2-5 各組單台作業時間敘述統計（分鐘，不含 Office 更新與重開機等待）==")
say_obj(as.data.frame(desc))
write.csv(desc, file.path(out_dir, "table5_descriptive.csv"), row.names = FALSE, fileEncoding = "UTF-8")

# ---------------------------------------------------------------------
# 5. 單因子變異數分析（表 2-6）與兩兩比較（表 2-7）
# ---------------------------------------------------------------------
fit <- aov(core ~ group, data = an)
say("\n== 表 2-6 單因子變異數分析 ==")
say_obj(summary(fit))
k <- nlevels(an$group); N <- nrow(an)
say("臨界值 F0.05(", k - 1, ",", N - k, ") = ", round(qf(1 - alpha, k - 1, N - k), 2))

say("\n== 變異數同質性：Levene 檢定 ==")
say_obj(leveneTest(core ~ group, data = an))

say("\n== Welch ANOVA（變異數不同質時的穩健檢定）==")
say_obj(oneway.test(core ~ group, data = an, var.equal = FALSE))

say("\n== 表 2-7 兩兩比較：Welch t 檢定（Bonferroni 調整後 α = ", round(alpha / 3, 3), "）==")
pairs <- combn(levels(an$group), 2, simplify = FALSE)
pair_tab <- bind_rows(lapply(pairs, function(p) {
  t <- t.test(an$core[an$group == p[1]], an$core[an$group == p[2]], var.equal = FALSE)
  data.frame(比較 = paste(p, collapse = " vs "),
             平均數差 = round(unname(t$estimate[1] - t$estimate[2]), 1),
             t值 = round(unname(t$statistic), 2), 自由度 = round(unname(t$parameter), 1),
             p值 = signif(t$p.value, 3), 顯著 = t$p.value < alpha / 3)
}))
say_obj(pair_tab)
write.csv(pair_tab, file.path(out_dir, "table7_pairwise.csv"), row.names = FALSE, fileEncoding = "UTF-8")

say("\n== Tukey HSD（參考）==")
say_obj(TukeyHSD(fit))

say("\n== 二因子變異數分析：安裝方式 × 安裝人員 ==")
an2 <- an %>% filter(!is.na(tech)) %>% mutate(method = factor(method), tech = factor(tech))
say_obj(Anova(lm(core ~ method * tech, data = an2), type = 2))

say("\n== 無母數檢定（Kruskal-Wallis，參考）==")
say_obj(kruskal.test(core ~ group, data = an))

# ---------------------------------------------------------------------
# 6. 圖 2-9 盒鬚圖
# ---------------------------------------------------------------------
lab <- an %>% count(method) %>% mutate(label = paste0(method, "安裝 (n=", n, ")"))
p1 <- ggplot(an %>% left_join(lab, by = "method"), aes(label, core, fill = method)) +
  geom_boxplot(width = 0.5, alpha = 0.6, outlier.shape = 1) +
  geom_jitter(width = 0.08, size = 0.9, alpha = 0.4) +
  scale_fill_manual(values = c(手動 = col_manual, 腳本 = col_script), guide = "none") +
  labs(x = NULL, y = "單台作業時間（分鐘）", title = "手動與腳本安裝之作業時間分布（不含 Office 更新）")
ggsave(file.path(out_dir, "fig1_boxplot.png"), p1, width = 7, height = 4.2, dpi = 200)

# ---------------------------------------------------------------------
# 7. 圖 2-10 步驟柏拉圖
# ---------------------------------------------------------------------
zh <- c(OfficeUpdate = "Office更新", WindowsUpdate = "Windows更新", DomainJoin = "加入網域",
        Office = "Office安裝", OemSoftware = "移除原廠軟體", NetworkDrive = "網路磁碟",
        Administrators = "管理員群組", Java = "Java", Notes = "Notes", Antivirus = "防毒")
pareto <- script_steps %>% filter(file %in% script$file, step != "UploadLog") %>%
  group_by(step) %>% summarise(avg = sum(minutes) / nrow(script), .groups = "drop") %>%
  arrange(desc(avg))
pareto <- bind_rows(head(pareto, 9), data.frame(step = "其他", avg = sum(pareto$avg[-(1:9)]))) %>%
  mutate(label = ifelse(step %in% names(zh), zh[step], step),
         label = factor(label, levels = label),
         cum   = cumsum(avg) / sum(avg) * 100)
say("\n== 圖 2-10 腳本各步驟平均耗時（分／台）與累積百分比 ==")
say_obj(as.data.frame(pareto %>% mutate(avg = round(avg, 1), cum = round(cum, 1)) %>% select(label, avg, cum)))
scale_k <- max(pareto$avg) / 100
p2 <- ggplot(pareto, aes(label)) +
  geom_col(aes(y = avg), fill = col_script) +
  geom_text(aes(y = avg, label = sprintf("%.1f", avg)), vjust = -0.4, size = 3, family = cjk_font) +
  geom_line(aes(y = cum * scale_k, group = 1), colour = col_manual) +
  geom_point(aes(y = cum * scale_k), colour = col_manual) +
  scale_y_continuous(name = "平均耗時（分鐘／台）",
                     sec.axis = sec_axis(~ . / scale_k, name = "累積百分比（%）")) +
  labs(x = NULL, title = "腳本安裝各步驟平均耗時柏拉圖") +
  theme(axis.text.x = element_text(angle = 30, hjust = 1))
ggsave(file.path(out_dir, "fig2_pareto.png"), p2, width = 8, height = 4.2, dpi = 200)

# ---------------------------------------------------------------------
# 8. 圖 2-12 I-MR 管制圖（表 2-8）
#    I 圖：X̄ ± 2.66 MR̄；MR 圖：上限 3.267 MR̄
# ---------------------------------------------------------------------
seq_df <- bind_rows(an %>% filter(method == "手動") %>% arrange(start),
                    an %>% filter(method == "腳本") %>% arrange(start)) %>%
  mutate(idx = row_number())
imr <- seq_df %>% group_by(method) %>%
  mutate(mr = abs(core - lag(core)),
         xbar = mean(core), mrbar = mean(mr, na.rm = TRUE),
         ucl = xbar + 2.66 * mrbar, lcl = pmax(0, xbar - 2.66 * mrbar),
         mr_ucl = 3.267 * mrbar, out = core > ucl | core < lcl) %>% ungroup()
limits <- imr %>% group_by(method) %>%
  summarise(中心線 = round(first(xbar), 1), UCL = round(first(ucl), 1), LCL = round(first(lcl), 1),
            MRbar = round(first(mrbar), 1), 超出點數 = sum(out), 樣本數 = n(), .groups = "drop")
say("\n== 表 2-8 管制圖參數 ==")
say_obj(as.data.frame(limits))
say("超出管制界限的電腦：")
say_obj(as.data.frame(imr %>% filter(out) %>% select(name, date, group, core) %>% mutate(core = round(core, 1))))

p3a <- ggplot(imr, aes(idx, core, colour = method)) +
  geom_line() + geom_point(size = 1) +
  geom_step(aes(y = xbar, group = method), colour = "darkgreen") +
  geom_step(aes(y = ucl, group = method), colour = "red", linetype = "dashed") +
  geom_step(aes(y = lcl, group = method), colour = "red", linetype = "dashed") +
  geom_point(data = filter(imr, out), colour = "red", size = 2) +
  scale_colour_manual(values = c(手動 = col_manual, 腳本 = col_script), name = NULL) +
  labs(x = NULL, y = "作業時間（分）", title = "個別值管制圖（I Chart）") +
  theme(legend.position = "top")
p3b <- ggplot(filter(imr, !is.na(mr)), aes(idx, mr, colour = method)) +
  geom_line() + geom_point(size = 1) +
  geom_step(aes(y = mrbar, group = method), colour = "darkgreen") +
  geom_step(aes(y = mr_ucl, group = method), colour = "red", linetype = "dashed") +
  scale_colour_manual(values = c(手動 = col_manual, 腳本 = col_script), guide = "none") +
  labs(x = "安裝順序（依日期）", y = "移動全距（分）", title = "移動全距管制圖（MR Chart）")
png(file.path(out_dir, "fig3_imr.png"), width = 9, height = 5.6, units = "in", res = 200,
    type = if (.Platform$OS.type == "windows") "cairo" else "cairo")
grid::grid.newpage()
grid::pushViewport(grid::viewport(layout = grid::grid.layout(2, 1)))
print(p3a, vp = grid::viewport(layout.pos.row = 1, layout.pos.col = 1))
print(p3b, vp = grid::viewport(layout.pos.row = 2, layout.pos.col = 1))
invisible(dev.off())

# ---------------------------------------------------------------------
# 9. 交機品質：檢核不合格率（圖 2-13、表 2-9）與 Fisher 精確檢定
# ---------------------------------------------------------------------
items <- c("硬體與外觀", "系統設定", "作業系統", "驅動程式", "網路與安全", "常用軟體", "最終驗收")
quality <- check %>% distinct(name, .keep_all = TRUE) %>%
  mutate(fail = apply(across(all_of(items)), 1, function(r) any(trimws(r) == "Fail", na.rm = TRUE)),
         method = ifelse(sheet == "115-10月", "手動", "腳本"))
q_month <- quality %>% group_by(sheet, method) %>%
  summarise(檢核台數 = n(), 不合格台數 = sum(fail), 不合格率 = round(mean(fail) * 100, 1), .groups = "drop")
say("\n== 表 2-9 交機檢核結果 ==")
say_obj(as.data.frame(q_month))
say("各檢核項目 Fail 次數：")
say_obj(as.data.frame(quality %>% group_by(sheet) %>%
  summarise(across(all_of(items), ~ sum(trimws(.x) == "Fail", na.rm = TRUE)))))

tab <- table(quality$method, quality$fail)
say("\n手動 vs 腳本 不合格比例（Fisher 精確檢定）：")
say_obj(tab)
say_obj(fisher.test(tab))

p4 <- ggplot(q_month %>% mutate(x = paste0(sub("115-", "", sheet), "（", method, "）")),
             aes(x, 不合格率, fill = method)) +
  geom_col(width = 0.6) +
  geom_text(aes(label = paste0(不合格台數, "/", 檢核台數, "\n", sprintf("%.1f", 不合格率), "%")),
            vjust = -0.2, size = 3.2, family = cjk_font) +
  scale_fill_manual(values = c(手動 = col_manual, 腳本 = col_script), guide = "none") +
  scale_y_continuous(limits = c(0, 30)) +
  labs(x = NULL, y = "檢核不合格率（%）", title = "各月交機檢核不合格率")
ggsave(file.path(out_dir, "fig4_defect_rate.png"), p4, width = 6, height = 3.6, dpi = 200)

# ---------------------------------------------------------------------
# 10. 改善成效小結（表 2-10）
# ---------------------------------------------------------------------
m_core <- an$core[an$group == "手動"]; f_core <- an$core[an$group == "腳本改版後"]
q_m <- mean(quality$fail[quality$method == "手動"]); q_s <- mean(quality$fail[quality$method == "腳本"])
say("\n== 表 2-10 改善成效 ==")
say("平均作業時間：手動 ", round(mean(m_core), 1), " 分 → 改版後 ", round(mean(f_core), 1),
    " 分（", round((mean(f_core) / mean(m_core) - 1) * 100, 1), "%）")
say("作業時間標準差：手動 ", round(sd(m_core), 1), " 分 → 改版後 ", round(sd(f_core), 1),
    " 分（", round((sd(f_core) / sd(m_core) - 1) * 100, 1), "%）")
say("交機不合格率：手動 ", round(q_m * 100, 1), "% → 腳本 ", round(q_s * 100, 1), "%")

say("\n完成。所有輸出在：", normalizePath(out_dir))
