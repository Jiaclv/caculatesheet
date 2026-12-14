"""Numerical gradient check + sanity fit for the pure-numpy MLP."""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))  # ml/ 目录
import numpy as np

import train_price as T

rng = np.random.default_rng(0)
X = rng.normal(size=(64, 5))
y = rng.normal(size=64)
m = T.NumpyMLP(hidden=(16, 8), l2=1e-3, seed=0)
m.xm, m.xs, m.ym, m.ys = X.mean(0), X.std(0), y.mean(), y.std()
sizes = [5, 16, 8, 1]
m.W = [rng.normal(0, 0.5, (sizes[i], sizes[i + 1])) for i in range(3)]
m.b = [rng.normal(0, 0.1, sizes[i + 1]) for i in range(3)]


def loss(params_flat):
    k = 0
    for arr in m.W + m.b:
        arr[...] = params_flat[k:k + arr.size].reshape(arr.shape)
        k += arr.size
    out = m._forward(X)
    return np.mean((out - y) ** 2) + 0.5 * m.l2 * sum((w ** 2).sum() for w in m.W)   # 反向传播按 (λ/2)‖w‖² 求导


flat = np.concatenate([p.ravel() for p in m.W + m.b])
analytic = np.concatenate([g.ravel() for g in m._grads(X, y)])
num = np.empty_like(flat)
h = 1e-6
for i in range(len(flat)):
    up, dn = flat.copy(), flat.copy()
    up[i] += h
    dn[i] -= h
    num[i] = (loss(up) - loss(dn)) / (2 * h)
rel = np.abs(analytic - num) / (np.abs(num) + 1e-8)
print(f"gradient check: max abs diff {np.abs(analytic - num).max():.2e}, max relative {rel.max():.2e}")
assert np.abs(analytic - num).max() < 1e-6

# fit a non-linear function: NN must beat linear regression on held-out data
Xa = rng.uniform(-2, 2, (1500, 3))
ya = np.sin(2 * Xa[:, 0]) + Xa[:, 1] ** 2 + 0.5 * Xa[:, 0] * Xa[:, 2] + 0.1 * rng.normal(size=1500)
tr, te = slice(0, 1000), slice(1000, 1500)
nn = T.NumpyMLP(hidden=(64, 32), epochs=300, seed=0).fit(Xa[tr], ya[tr])
lin = T.Linear(l2=1e-3).fit(Xa[tr], ya[tr])
print(f"nonlinear target  RMSE  nn={np.sqrt(np.mean((nn.predict(Xa[te]) - ya[te]) ** 2)):.4f}  "
      f"linear={np.sqrt(np.mean((lin.predict(Xa[te]) - ya[te]) ** 2)):.4f}")
assert np.sqrt(np.mean((nn.predict(Xa[te]) - ya[te]) ** 2)) < 0.7 * np.sqrt(np.mean((lin.predict(Xa[te]) - ya[te]) ** 2))
print("MLP OK")
