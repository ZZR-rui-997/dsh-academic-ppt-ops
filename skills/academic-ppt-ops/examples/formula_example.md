# 公式写法示例（F23 L1：受限 LaTeX → Unicode）

outline 里所有文本字段支持行内公式 `$...$`，由 `formulas.translate_inline` 转成 Unicode 文本。
**L1 不渲染堆叠分式/根号上标**——`\frac` 变 `(a)/(b)`，`\sqrt` 变 `√(a)`。需要真正的原生公式（OMML，
双击可编辑）用 L2（`formulas.attach_omml_to_paragraph`）；需要精确排版时用公式框截图（L3）。

## 支持的 LaTeX 子集

| 写法 | 输出 | 示例 |
|---|---|---|
| `_{...}` / `_x` | 下标 Unicode | `$\tau_0$` → τ₀ |
| `^{...}` / `^n` | 上标 Unicode | `$\gamma^{n-1}$` → γⁿ⁻¹ |
| `\frac{a}{b}` | (a)/(b) | `$\frac{4}{3}\pi r^3$` → (4)/(3)πr³ |
| `\sqrt{a}` | √(a) | `$\sqrt{2}k$` → √(2)k |
| `\dot/\ddot/\hat/\tilde/\bar/\vec/\overline{X}` | X（剥音标） | `$\dot{\gamma}$` → γ |
| `\alpha \beta \gamma \tau \mu \lambda \rho ...`（32 项希腊表） | α β γ τ μ λ ρ | `$\alpha_1 \geq \beta$` → α₁ ≥ β |
| `\geq \leq \neq \approx \pm \times \cdot \rightarrow ...`（关系/运算/箭头 ~40 项） | ≥ ≤ ≠ ≈ ± × · → | `$V \propto d^2$` → V ∝ d² |

## 不支持（明确降级/拒绝）

- 堆叠结构（`\binom`、多级 `\frac`）、矩阵/方程组、`\begin{...}` 环境 → 不支持。
- 残留 `^`/`_`（转不出 Unicode 的组合）→ `detect_level` 提示「建议 L2/L3」，可改写成 OMML 或截图。

## method 页用法

```markdown
## method
title: 非牛顿流体的本构关系
points:
  - 本构关系取 H-B 型，屈服应力主导低剪切率段
  - 参数 τ₀、k、n 由实验数据拟合
formula: $\tau = \tau_0 + k \dot{\gamma}^{n}$
formula_note: 幂律本构方程（H-B 流体）
```

渲染结果：公式框（bg_soft 底、20pt primary 居中）「τ = τ₀ + k γⁿ」，下注 12pt 说明。
