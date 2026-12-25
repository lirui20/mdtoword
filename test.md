input

1 一元线性回归模型简介

一元线性回归是最简单的回归分析方法，用于描述自变量
xx
与因变量
yy
之间的线性相关关系。

1.1 模型表达式

假设变量满足线性关系：
$$
y_i = \beta_0 + \beta_1 x_i + \varepsilon_i \tag{1}
$$ 
其中： -
yiy_i：第
ii
个样本的因变量观测值 -
xix_i：第
ii
个样本的自变量观测值 -
β0\beta_0：截距项（待估参数）
-
β1\beta_1：斜率（待估参数）
-
εi\varepsilon_i：随机误差项，满足
𝔼(εi)=0\mathbb{E}(\varepsilon_i)=0

1.2 最小二乘估计

最小二乘法的目标是最小化残差平方和
SSESSE：
SSE=∑i=1n(yi−ŷi)2
SSE = \sum_{i=1}^n (y_i - \hat y_i)^2 \tag{2}

ŷi=β̂0+β̂1xi\hat y_i = \hat\beta_0 + \hat\beta_1 x_i
为模型预测值。

斜率参数估计公式：
β̂1=∑i=1n(xi−x‾)(yi−y‾)∑i=1n(xi−x‾)2
\hat\beta_1 = \frac{\displaystyle\sum_{i=1}^n (x_i-\bar x)(y_i-\bar y)}{\displaystyle\sum_{i=1}^n (x_i-\bar x)^2} \tag{3}

截距估计公式： $$
\hat\beta_0 = \bar y - \hat\beta_1 \bar x \tag{4}
$$

样本均值定义： $$
\bar x = \frac{1}{n}\sum_{i=1}^n x_i,\quad \bar y =
\frac{1}{n}\sum_{i=1}^n y_i \tag{5}
$$

1.3 决定系数
R2R^2

决定系数用来衡量模型对数据的拟合程度：
R2=1−∑i=1n(yi−ŷi)2∑i=1n(yi−y‾)2
R^2 = 1 - \frac{\sum_{i=1}^n(y_i-\hat y_i)^2}{\sum_{i=1}^n(y_i-\bar y)^2} \tag{6}

R2R^2
的取值范围为 $\([0,1]\)$，数值越接近
1，代表模型拟合效果越好。

采用学术论文常用的1、1.1、1.2层级编号，标题对齐，公式带\tag{}编号，直接复制到
Typora / Obsidian 即可渲染。

要不要我再增加一小节（1.4 显著性检验）继续保持这个格式？