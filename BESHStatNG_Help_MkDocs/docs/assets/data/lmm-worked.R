# Run with R and the recommended nlme package. Add --tsv to print the treatment worksheet.
levels_treatment <- c("control", "G1_2uM", "G1_10uM", "G2_2uM", "G2_10uM")
rows <- do.call(rbind, lapply(0:29, function(j) {
  count <- if (j == 29) 1L else 2L + j %% 3
  t <- c(0, 1, 3, 4)[seq_len(count)]
  male <- (j %/% 2) %% 2
  hct <- 34 + ((11*j + 7*t) %% 29) / 2
  trt <- j %% length(levels_treatment) + 1
  subject_shift <- ((13*j) %% 17 - 8) * .22
  error <- ((13*j + 11*t + 3*j*t) %% 19 - 9) * .12
  y <- 11 + 1.15*male + .19*hct + c(0, -.38, .68, 1.27, .33)[trt] + subject_shift + error
  data.frame(ID = sprintf("P%02d", j + 1), Visit = t, Response_num = round(y, 10),
             Male_binary = male, Hematocrit_num = hct, Treatment = levels_treatment[trt])
}))
rows[10, "Hematocrit_num"] <- NA_real_
rows[32, "ID"] <- ""
error_row <- data.frame(ID = "P04", Visit = 1, Response_num = NA_real_,
                        Male_binary = 1, Hematocrit_num = 38.5, Treatment = "G2_2uM")
rows <- rbind(rows[1:15, ], error_row, rows[16:nrow(rows), ])
rows <- rows[order(rows$Visit, rows$ID, decreasing = TRUE), ]
if ("--tsv" %in% commandArgs(trailingOnly = TRUE)) {
  shown <- rows
  shown$Response_num <- ifelse(is.na(shown$Response_num), "#N/A", format(shown$Response_num, trim = TRUE))
  write.table(shown, stdout(), sep = "\t", na = "", row.names = FALSE, quote = FALSE)
  quit()
}

hand <- data.frame(Subject = rep(paste0("S", 1:4), each = 2),
                   Visit = rep(c(0, 1), 4), Y = c(1, 2, 2, 5, 4, 5, 5, 8))
usable <- rows[nzchar(rows$ID) & complete.cases(rows), ]
usable$Treatment <- factor(usable$Treatment, levels = levels_treatment)
contrasts(usable$Treatment) <- contr.treatment(levels_treatment)

show_fit <- function(label, fit) {
  # nlme adjusts ML SEs by n/(n-p) by default. vcov returns the ordinary likelihood basis.
  fmt <- function(x) paste(sprintf("%.10g", x), collapse = ",")
  cat(sprintf("%s beta=%s sigma2=%.10g tau2=%.10g loglik=%.10g se=%s\n",
              label, fmt(nlme::fixef(fit)), fit$sigma^2,
              as.numeric(nlme::VarCorr(fit)[1, "Variance"]),
              as.numeric(logLik(fit)), fmt(sqrt(diag(vcov(fit))))))
}

for (method in c("ML", "REML")) {
  h <- nlme::lme(Y ~ Visit, random = ~1 | Subject, data = hand, method = method)
  stopifnot(isTRUE(all.equal(unname(nlme::fixef(h)), c(3, 2), tolerance = 1e-7)))
  if (method == "REML") {
    stopifnot(isTRUE(all.equal(unname(nlme::ranef(h)[, 1]), c(-30,-6,6,30)/13, tolerance = 1e-5)))
  }
  show_fit(paste0("hand-", method), h)
  trt <- nlme::lme(Response_num ~ Male_binary + Hematocrit_num + Treatment,
                   random = ~1 | ID, data = usable, method = method)
  show_fit(paste0("treatment-", method), trt)
}
