# ============================================================
# RMTL曲線形状のクラス分類
# flexmix有限混合回帰モデル
# ============================================================

# ------------------------------------------------------------
# 1. パッケージ
# ------------------------------------------------------------

for (pkg in c("flexmix", "readxl", "readr")) {
  if (!requireNamespace(pkg, quietly = TRUE)) {
    install.packages(pkg)
  }
}

library(flexmix)

# ------------------------------------------------------------
# 2. Excelファイルパス
# ------------------------------------------------------------

file_path <- paste0(
  "C:/Users/RMTL.xlsx"
)

output_folder <- dirname(file_path)

if (!file.exists(file_path)) {
  stop("Excelファイルが見つかりません。")
}

# ------------------------------------------------------------
# 3. Excel読み込み
# ------------------------------------------------------------

# RMTLシートの5行目以降を読み込む
# A列：AE名
# B～M列：30～365日のRMTL

dat <- readxl::read_excel(
  path = file_path,
  sheet = "RMTL",
  range = "A5:M821",
  col_names = FALSE
)

dat <- as.data.frame(dat)

# 元のプログラムに合わせて列名を設定
names(dat) <- c(
  "AETERM",
  "30", "60", "90", "120",
  "150", "180", "210", "240",
  "270", "300", "330", "365"
)

cat("読み込みAE数：", nrow(dat), "\n")
cat("列名：", paste(names(dat), collapse = ", "), "\n")

# 読み込み結果を確認
print(head(dat, 5))

# ------------------------------------------------------------
# 4. データチェック
# ------------------------------------------------------------

if (!"AETERM" %in% names(dat)) {
  stop("AETERM列がありません。")
}

time_columns <- setdiff(
  names(dat),
  "AETERM"
)

time_values <- suppressWarnings(
  as.numeric(time_columns)
)

if (any(is.na(time_values))) {
  stop("日数に変換できない列名があります。")
}

# 時点順に並べ替え
column_order <- order(time_values)

time_columns <- time_columns[column_order]
time_values <- time_values[column_order]

# 数値型へ変換
for (v in time_columns) {
  dat[[v]] <- suppressWarnings(
    as.numeric(dat[[v]])
  )
}

dat$AETERM <- trimws(
  as.character(dat$AETERM)
)

# AE名が空欄の行を除外
dat <- dat[
  !is.na(dat$AETERM) &
    dat$AETERM != "",
  ,
  drop = FALSE
]

# AE名の重複確認
if (anyDuplicated(dat$AETERM) > 0) {
  stop(
    paste0(
      "AETERMに重複があります。",
      "重複を確認してから解析してください。"
    )
  )
}

cat("解析前AE数：", nrow(dat), "\n")


# ------------------------------------------------------------
# 5. 365日RMTLで正規化
# ------------------------------------------------------------

if (!"365" %in% names(dat)) {
  stop("365日列がありません。")
}

rmtl_365 <- dat[["365"]]

# 365日RMTLが0より大きいAEのみ対象
include <- (
  !is.na(rmtl_365) &
    is.finite(rmtl_365) &
    rmtl_365 > 0
)

excluded_dat <- data.frame(
  AETERM = dat$AETERM[!include],
  RMTL_365 = rmtl_365[!include],
  reason = "365日RMTLが0または欠測",
  stringsAsFactors = FALSE
)

dat_analysis <- dat[
  include,
  ,
  drop = FALSE
]

rmtl_365_analysis <- dat_analysis[["365"]]

# RMTL行列
rmtl_matrix <- as.matrix(
  dat_analysis[
    ,
    time_columns,
    drop = FALSE
  ]
)

storage.mode(rmtl_matrix) <- "double"

# 各AEについて365日値で割る
shape_matrix <- sweep(
  rmtl_matrix,
  MARGIN = 1,
  STATS = rmtl_365_analysis,
  FUN = "/"
)

# 欠測または無限値があるAEを確認
complete_shape <- apply(
  shape_matrix,
  1,
  function(x) {
    all(
      !is.na(x) &
        is.finite(x)
    )
  }
)

if (any(!complete_shape)) {
  
  additional_excluded <- data.frame(
    AETERM =
      dat_analysis$AETERM[!complete_shape],
    
    RMTL_365 =
      rmtl_365_analysis[!complete_shape],
    
    reason =
      "正規化後に欠測または無限値",
    
    stringsAsFactors = FALSE
  )
  
  excluded_dat <- rbind(
    excluded_dat,
    additional_excluded
  )
  
  dat_analysis <- dat_analysis[
    complete_shape,
    ,
    drop = FALSE
  ]
  
  shape_matrix <- shape_matrix[
    complete_shape,
    ,
    drop = FALSE
  ]
  
  rmtl_365_analysis <-
    rmtl_365_analysis[complete_shape]
}

cat(
  "クラス分類対象AE数：",
  nrow(dat_analysis),
  "\n"
)

cat(
  "除外AE数：",
  nrow(excluded_dat),
  "\n"
)


# ------------------------------------------------------------
# 6. flexmix用の縦持ちデータを作成
# ------------------------------------------------------------

n_ae <- nrow(dat_analysis)
n_time <- length(time_values)

long_dat <- data.frame(
  AE_ID = factor(
    rep(
      seq_len(n_ae),
      each = n_time
    )
  ),
  
  AETERM = rep(
    dat_analysis$AETERM,
    each = n_time
  ),
  
  time = rep(
    time_values,
    times = n_ae
  ),
  
  time_scaled = rep(
    time_values / 365,
    times = n_ae
  ),
  
  RMTL_shape = as.vector(
    t(shape_matrix)
  ),
  
  stringsAsFactors = FALSE
)

cat(
  "縦持ちデータ行数：",
  nrow(long_dat),
  "\n"
)


# ============================================================
# 7. 2～6クラスをまとめて推定
# ============================================================

set.seed(20260830)

all_models <- stepFlexmix(
  RMTL_shape ~
    poly(
      time_scaled,
      degree = 2,
      raw = TRUE
    ) |
    AE_ID,
  
  data = long_dat,
  
  # 2～6クラスを一度に比較
  k = 2:6,
  
  # 各クラス数について異なる初期値から20回推定
  nrep = 20,
  
  model = FLXMRglm(
    family = "gaussian"
  ),
  
  control = list(
    iter.max = 1000,
    minprior = 0.01,
    verbose = 0
  )
)


# ============================================================
# 8. BIC最小モデルを選択
# ============================================================

# stepFlexmixのモデル比較結果を表示
print(all_models)

# BIC最小モデルを取得
best_model <- getModel(
  all_models,
  "BIC"
)

# 選択されたクラス数
best_k <- length(
  prior(best_model)
)

cat("\n")
cat("==============================\n")
cat("BICで選択されたモデル\n")
cat("==============================\n")
cat("選択クラス数：", best_k, "\n")
cat("BIC：", BIC(best_model), "\n")
cat("AIC：", AIC(best_model), "\n")
cat("対数尤度：", as.numeric(logLik(best_model)), "\n")


# ============================================================
# 9. 各クラス数のBICを保存
# ============================================================

# stepFlexmixオブジェクトから各モデルを取り出す
model_result_list <- lapply(
  2:6,
  function(k_now) {
    
    model_k <- tryCatch(
      getModel(
        all_models,
        which = k_now
      ),
      error = function(e) {
        NULL
      }
    )
    
    if (is.null(model_k)) {
      
      return(
        data.frame(
          requested_class = k_now,
          estimated_class = NA_integer_,
          logLik = NA_real_,
          AIC = NA_real_,
          BIC = NA_real_
        )
      )
    }
    
    data.frame(
      requested_class = k_now,
      estimated_class = length(
        prior(model_k)
      ),
      logLik = as.numeric(
        logLik(model_k)
      ),
      AIC = AIC(model_k),
      BIC = BIC(model_k)
    )
  }
)

model_result <- do.call(
  rbind,
  model_result_list
)

print(model_result)


# ============================================================
# 10. AEごとの事後所属確率を取得
# ============================================================

post <- posterior(best_model)

post <- as.data.frame(post)

names(post) <- paste0(
  "Probability_Class_",
  seq_len(ncol(post))
)

cat("\n")
cat("posteriorの行数：", nrow(post), "\n")
cat("AE数：", n_ae, "\n")
cat("縦持ちデータ行数：", nrow(long_dat), "\n")


# AE基本情報
ae_master <- data.frame(
  AE_ID = factor(
    seq_len(n_ae),
    levels = levels(long_dat$AE_ID)
  ),
  AETERM = dat_analysis$AETERM,
  RMTL_365 = rmtl_365_analysis,
  stringsAsFactors = FALSE
)


# ============================================================
# posteriorをAE単位に整理
# このブロック全体を一度に実行してください
# ============================================================

if (nrow(post) == nrow(long_dat)) {
  
  # posteriorが9,324行、つまりAE・時点単位の場合
  post$AE_ID <- long_dat$AE_ID
  
  probability_names <- grep(
    "^Probability_Class_",
    names(post),
    value = TRUE
  )
  
  # 各AEの12時点について所属確率を平均
  post_ae <- aggregate(
    post[
      ,
      probability_names,
      drop = FALSE
    ],
    by = list(
      AE_ID = post$AE_ID
    ),
    FUN = mean
  )
  
  result <- merge(
    ae_master,
    post_ae,
    by = "AE_ID",
    all.x = TRUE,
    sort = FALSE
  )
  
  # 元のAE順へ戻す
  result <- result[
    match(
      ae_master$AE_ID,
      result$AE_ID
    ),
    ,
    drop = FALSE
  ]
  
} else if (nrow(post) == n_ae) {
  
  # posteriorが777行、つまりAE単位の場合
  result <- cbind(
    ae_master,
    post
  )
  
} else {
  
  # どちらでもない場合は停止
  stop(
    paste0(
      "posteriorの行数が想定外です。",
      " posterior行数=",
      nrow(post),
      "、AE数=",
      n_ae,
      "、縦持ち行数=",
      nrow(long_dat)
    )
  )
}

cat("posteriorのAE単位への整理が完了しました。\n")
cat("resultの行数：", nrow(result), "\n")



# ============================================================
# 12. 最終所属クラスを決定
# ============================================================

probability_names <- grep(
  "^Probability_Class_",
  names(result),
  value = TRUE
)

probability_matrix <- as.matrix(
  result[
    ,
    probability_names,
    drop = FALSE
  ]
)

# 所属確率が最大となるクラス
result$Class <- max.col(
  probability_matrix,
  ties.method = "first"
)

# 最大所属確率
result$Maximum_probability <- apply(
  probability_matrix,
  1,
  max,
  na.rm = TRUE
)

# 分類の確実性
result$Classification_status <- ifelse(
  result$Maximum_probability >= 0.80,
  "明確",
  ifelse(
    result$Maximum_probability >= 0.70,
    "概ね明確",
    "不確実"
  )
)

# クラス順、AE名順に並べる
result <- result[
  order(
    result$Class,
    result$AETERM
  ),
  ,
  drop = FALSE
]


# ============================================================
# 13. クラス別AE数
# ============================================================

class_size <- as.data.frame(
  table(result$Class)
)

names(class_size) <- c(
  "Class",
  "Number_of_AE"
)

class_size$Class <- as.integer(
  as.character(class_size$Class)
)

class_size$Percentage <- round(
  100 *
    class_size$Number_of_AE /
    sum(class_size$Number_of_AE),
  digits = 1
)

cat("\n")
cat("==============================\n")
cat("クラス別AE数\n")
cat("==============================\n")

print(class_size)


# ============================================================
# 14. クラス別の実測平均曲線
# ============================================================

class_mean <- matrix(
  NA_real_,
  nrow = best_k,
  ncol = n_time
)

for (k_now in seq_len(best_k)) {
  
  ae_rows <- result$Class == k_now
  
  # resultはAE_ID順から並べ替えられているため、
  # AE名を使って元のshape_matrixの行を特定
  selected_ae <- result$AETERM[
    ae_rows
  ]
  
  original_rows <- match(
    selected_ae,
    dat_analysis$AETERM
  )
  
  class_mean[k_now, ] <- colMeans(
    shape_matrix[
      original_rows,
      ,
      drop = FALSE
    ],
    na.rm = TRUE
  )
}

rownames(class_mean) <- paste0(
  "Class_",
  seq_len(best_k)
)

colnames(class_mean) <- time_columns


# 出力用の縦持ちデータ
class_curve_output <- data.frame(
  Class = rep(
    seq_len(best_k),
    each = n_time
  ),
  
  Time = rep(
    time_values,
    times = best_k
  ),
  
  Mean_normalized_RMTL = as.vector(
    t(class_mean)
  )
)


# ============================================================
# 15. クラス別平均曲線を表示
# ============================================================

class_colors <- rainbow(best_k)

matplot(
  x = time_values,
  y = t(class_mean),
  type = "o",
  lty = 1,
  lwd = 2,
  pch = 16,
  col = class_colors,
  xlab = "投与開始後日数",
  ylab = "正規化RMTL",
  main = "クラス別の平均RMTL形状",
  ylim = c(
    0,
    max(
      1.05,
      class_mean,
      na.rm = TRUE
    )
  )
)

legend(
  "topleft",
  legend = paste0(
    "Class ",
    class_size$Class,
    " (n=",
    class_size$Number_of_AE,
    ")"
  ),
  col = class_colors,
  lty = 1,
  lwd = 2,
  pch = 16,
  bty = "n"
)

abline(
  h = 1,
  lty = 3,
  col = "gray50"
)

# ============================================================
# 16. 結果を保存
# AIC・BICおよびAE分類結果のみ
# ============================================================

# readrが未インストールの場合のみインストール
if (!requireNamespace("readr", quietly = TRUE)) {
  install.packages("readr")
}

output_folder <- dirname(file_path)

# 1. AEごとのクラス分類結果
readr::write_excel_csv(
  result,
  file = file.path(
    output_folder,
    "AE_RMTL_flexmix_class.csv"
  ),
  na = ""
)

# 2. クラス数別のAIC・BIC
readr::write_excel_csv(
  model_result,
  file = file.path(
    output_folder,
    "AE_RMTL_flexmix_BIC.csv"
  ),
  na = ""
)

cat("\n")
cat("解析結果を保存しました。\n")
cat("保存先：", output_folder, "\n")