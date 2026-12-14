"""Unit checks for the information-gain estimators against closed-form answers."""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))  # ml/ 目录
import numpy as np

import info_gain as IG

rng = np.random.default_rng(1)
n = 2000

# 1) digamma vs known values: ψ(1) = -γ = -0.577215665, ψ(0.5) = -γ - 2ln2 = -1.963510026, ψ(10) = 2.251752589
got = IG.digamma(np.array([1.0, 0.5, 10.0]))
assert np.allclose(got, [-0.577215665, -1.963510026, 2.251752589], atol=1e-7), got
print("digamma ok:", got.round(9))

# 2) bivariate Gaussian: MI = -0.5 ln(1 - rho^2)
for rho in (0.0, 0.5, 0.8, 0.95):
    z = rng.normal(size=(n, 2))
    x = z[:, 0]
    y = rho * x + np.sqrt(1 - rho ** 2) * z[:, 1]
    truth = -0.5 * np.log(1 - rho ** 2)
    est = IG.mi_knn(x, y, k=5)
    print(f"rho={rho:4.2f}  MI true={truth:.4f}  knn={est:.4f}")
    assert abs(est - truth) < 0.06, (rho, est, truth)

# 3) independent, non-linear transforms keep MI ~ 0; dependent non-linear relation is detected where Pearson fails
x = rng.uniform(-3, 3, n)
y = np.sin(3 * x) + 0.3 * rng.normal(size=n)
print(f"sine relation: pearson={np.corrcoef(x, y)[0, 1]:.3f}  MI={IG.mi_knn(x, y):.4f}  (should be clearly > 0)")
assert IG.mi_knn(x, y) > 0.05
assert abs(IG.mi_knn(x, rng.permutation(x))) < 0.02

# 4) discrete information gain: fair coin vs independent coin -> 0 bits; vs identical copy -> 1 bit
a = rng.integers(0, 2, n)
assert abs(IG.mi_discrete(a, rng.permutation(a))) < 0.02
assert IG.mi_discrete(a, a) > 0.98            # 自身副本 ≈ H(a) ≈ 1 bit（经验熵略小于 1）
assert abs(IG.entropy(np.zeros(n, int))) < 1e-12 and abs(IG.entropy(np.r_[np.zeros(n // 2), np.ones(n // 2)]) - 1.0) < 1e-12
assert abs(IG.entropy(np.r_[np.zeros(n // 2), np.ones(n // 4), np.full(n // 4, 2)]) - 1.5) < 1e-12   # 1/2,1/4,1/4 → 1.5 bits
print("discrete IG ok")
print("ALL OK")
