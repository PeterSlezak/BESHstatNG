# Independent Kendall tau-b and conditional labelled permutation examples.
permutations <- function(indices) {
  if (length(indices) == 1) return(matrix(indices, nrow = 1))
  do.call(rbind, lapply(seq_along(indices), function(i) {
    cbind(indices[i], permutations(indices[-i]))
  }))
}
evaluate <- function(x, y, expected) {
  pairs <- combn(seq_along(x), 2)
  orders <- function(v) (v[pairs[1, ]] > v[pairs[2, ]]) - (v[pairs[1, ]] < v[pairs[2, ]])
  dx <- orders(x)
  product <- function(v) dx * orders(v)
  score <- sum(product(y))
  distribution <- apply(permutations(seq_along(y)), 1, function(index) sum(product(y[index])))
  counts <- c(score, sum(abs(distribution) >= abs(score)), sum(distribution <= score), sum(distribution >= score))
  stopifnot(all(counts == expected))
  print(c(tau_b = cor(x, y, method = "kendall"), score = counts[1], absolute = counts[2],
          lower = counts[3], upper = counts[4], permutations = length(distribution)))
  normal <- cor.test(x, y, method = "kendall", exact = FALSE, continuity = FALSE)$p.value
  if (anyDuplicated(x) && anyDuplicated(y)) stopifnot(abs(normal - .10675413758032229) < 1e-14)
  print(c(two_sided_normal = normal))
}
evaluate(1:6, c(1, 3, 2, 6, 5, 4), c(7, 196, 671, 98))
evaluate(c(1, 1, 2, 3, 3, 4), c(1, 2, 2, 4, 4, 3), c(8, 84, 688, 48))
