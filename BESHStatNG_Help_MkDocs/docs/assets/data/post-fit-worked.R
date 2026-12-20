# Reproduce the Cox, MMRM and LMM Office post-fit worked controls.
emit <- function(label, ...) {
  fields <- list(...)
  values <- function(x) paste(sprintf("%.12g", x), collapse = ",")
  cat(label, paste(paste(names(fields), vapply(fields, values, ""), sep = "="),
                   collapse = " "), "\n")
}

observations <- data.frame(time = 1:6, event = c(1, 0, 1, 0, 1, 0),
                           x = c(1, 0, 1, 0, 0, 1), stratum = rep(LETTERS[1:3], each = 2))
beta <- log(2)
slots <- c(1, 0, 1, 2)
group <- observations[observations$stratum == "A", ]
event_times <- group$time[group$event == 1]
risk <- vapply(event_times, function(event) sum(exp(beta * group$x[group$time >= event])), 0)
for (profile in 0:1) {
  hazard <- exp(beta * profile) * vapply(slots, function(slot) sum(1 / risk[event_times <= slot]), 0)
  emit(paste0("cox_profile_", profile), times = slots, hazard = hazard, survival = exp(-hazard))
}
emit("cox_ties", increments = c(2 / 4, 1 / 4 + 1 / 3, 2 / 4))

y <- cbind(c(1, 2, 4, 5), c(2, 5, 5, 8))
means <- colMeans(y)
changes <- y[, 2] - y[, 1]
change <- mean(changes)
variance <- var(changes) / nrow(y)
df <- length(y) - ncol(y)
se <- sqrt(variance)
margin <- qt(.975, df) * se
for (direction in c(1, -1)) {
  effect <- direction * change
  emit(paste0("mmrm_direction_", direction), means = means, estimate = effect,
       variance = variance, df = df, interval = effect + c(-margin, margin),
       p = 2 * pt(abs(effect) / se, df, lower.tail = FALSE))
}

within <- var(changes) / 2
subject_means <- rowMeans(y)
between <- var(subject_means) - within / 2
blups <- between / (between + within / 2) * (subject_means - mean(subject_means))
emit("lmm_variance", between = between, within = within, blup = blups)
for (subject in seq_len(nrow(y))) {
  conditional <- means + blups[subject]
  emit(paste0("lmm_s", subject), marginal = means, conditional = conditional,
       marginal_residual = y[subject, ] - means, conditional_residual = y[subject, ] - conditional)
}
