---
title: Markdown → Word 转换示例
subtitle: 公式、批注框、表格与代码块
date: 2026-12-19
---

# Markdown → Word 转换示例

本示例用于演示 `md2docx` 的主要转换能力，内容为精简的数学分析片段。

## 目录

## 1. 行内公式与独立公式

行内公式示例：当 $x\to0$ 时，$\sin x\sim x$，且 $\lim\limits_{x\to0}\dfrac{\sin x}{x}=1$。

独立公式示例（Euler 公式）：
$$e^{i\theta}=\cos\theta+i\sin\theta.$$

带积分与求和的公式：
$$\int_0^1 x^n\,dx=\frac{1}{n+1},\qquad \sum_{k=1}^{n}k=\frac{n(n+1)}{2}.$$

## 2. 矩阵、行列式与分段函数

矩阵乘法：
$$\begin{pmatrix}a&b\\c&d\end{pmatrix}\begin{pmatrix}x\\y\end{pmatrix}=\begin{pmatrix}ax+by\\cx+dy\end{pmatrix}.$$

二阶行列式：
$$\begin{vmatrix}a&b\\c&d\end{vmatrix}=ad-bc.$$

分段函数：
$$f(x)=\begin{cases}e^{-1/x^2},&x\neq0,\\0,&x=0.\end{cases}$$

## 3. 可伸缩括号与重音符号

$$\left(\frac{a+b}{2}\right)^2\ge ab,\qquad \left|\int_a^b f(x)\,dx\right|\le\int_a^b|f(x)|\,dx.$$

$$\bar x=\frac1n\sum_{i=1}^{n}x_i,\qquad \vec v=(\cos\alpha,\sin\alpha).$$

## 4. 批注框

> [!important] 重要考点　两个常用极限
> $$\lim_{x\to0}\frac{\sin x}{x}=1,\qquad \lim_{x\to\infty}\left(1+\frac1x\right)^x=e.$$

> [!info] 批注
> 批注框适合放补充说明、思路提示或记忆口诀。
>
> | 等价无穷小 | 结论 |
> | :--- | :--- |
> | $\sin x$ | $\sin x\sim x$ |
> | $1-\cos x$ | $1-\cos x\sim\dfrac{x^2}{2}$ |

> [!warning] 纠错与补充
> 注意：$\dfrac{\partial^2 f}{\partial x\partial y}$ 与 $\dfrac{\partial^2 f}{\partial y\partial x}$ 在偏导连续时相等。

## 5. 表格

| 函数 | 展开式 | 收敛域 |
| :--- | :--- | :--- |
| $e^x$ | $\sum\limits_{n=0}^{\infty}\dfrac{x^n}{n!}$ | $(-\infty,+\infty)$ |
| $\sin x$ | $\sum\limits_{n=0}^{\infty}\dfrac{(-1)^nx^{2n+1}}{(2n+1)!}$ | $(-\infty,+\infty)$ |
| $\ln(1+x)$ | $\sum\limits_{n=1}^{\infty}\dfrac{(-1)^{n-1}x^n}{n}$ | $(-1,1]$ |

## 6. 代码块与转换命令

```bash
python md2docx.py example/example.md -o example/example.docx --no-page-break
```

代码块用于展示等宽字体与浅色背景。
