"""
LaTeX 转 Word 转换器 - 图形界面版本
持续运行，支持多次转换
"""

import tkinter as tk
from tkinter import ttk, scrolledtext, messagebox, filedialog
import subprocess
import os
import re


class LaTeXConverterGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("LaTeX 转 Word 转换器")
        self.root.geometry("900x700")
        self.root.minsize(700, 500)

        # 设置默认输出目录
        self.output_dir = os.path.abspath(".")

        # 检查 Pandoc
        self.has_pandoc, self.pandoc_version = self.check_pandoc()

        # 创建界面
        self.create_widgets()

        # 如果没有 Pandoc，显示警告
        if not self.has_pandoc:
            self.show_pandoc_warning()

    def check_pandoc(self):
        """检查 Pandoc 是否已安装"""
        try:
            result = subprocess.run(['pandoc', '--version'],
                                  capture_output=True, text=True, timeout=5)
            if result.returncode == 0:
                version = result.stdout.split('\n')[0]
                return True, version
        except:
            pass
        return False, None

    def show_pandoc_warning(self):
        """显示 Pandoc 未安装警告"""
        warning_text = """
⚠️ 未检测到 Pandoc！

请先安装 Pandoc：
1. 访问 https://pandoc.org/installing.html
2. 或运行: winget install --id JohnMacFarlane.Pandoc
3. 安装后重启程序

注意：程序仍可运行，但转换功能不可用。
"""
        messagebox.showwarning("Pandoc 未安装", warning_text)

    def create_widgets(self):
        """创建界面组件"""

        # ==================== 顶部状态栏 ====================
        top_frame = ttk.Frame(self.root, padding="10")
        top_frame.pack(fill=tk.X)

        # Pandoc 状态指示
        if self.has_pandoc:
            status_text = f"✓ Pandoc 已安装 ({self.pandoc_version})"
            status_color = "green"
        else:
            status_text = "✗ Pandoc 未安装"
            status_color = "red"

        status_label = ttk.Label(top_frame, text=f"状态: {status_text}",
                                foreground=status_color, font=("Arial", 10))
        status_label.pack(side=tk.LEFT)

        # ==================== 主内容区域 ====================
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        # 左侧：输入区域
        left_frame = ttk.LabelFrame(main_frame, text="输入 (Markdown + LaTeX)", padding="5")
        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 5))

        self.input_text = scrolledtext.ScrolledText(left_frame, wrap=tk.WORD,
                                                    font=("Consolas", 11),
                                                    height=25)
        self.input_text.pack(fill=tk.BOTH, expand=True)

        # 右侧：控制面板
        right_frame = ttk.Frame(main_frame, width=250)
        right_frame.pack(side=tk.RIGHT, fill=tk.Y, padx=(5, 0))
        right_frame.pack_propagate(False)

        # 输出文件名
        ttk.Label(right_frame, text="输出文件名:").pack(anchor=tk.W, pady=(10, 5))

        self.filename_var = tk.StringVar(value="output.docx")
        filename_entry = ttk.Entry(right_frame, textvariable=self.filename_var)
        filename_entry.pack(fill=tk.X, pady=(0, 5))

        # 输出目录
        ttk.Label(right_frame, text="输出目录:").pack(anchor=tk.W, pady=(10, 5))

        dir_frame = ttk.Frame(right_frame)
        dir_frame.pack(fill=tk.X, pady=(0, 5))

        self.dir_label = ttk.Label(dir_frame, text=self.output_dir,
                                  relief=tk.SUNKEN, anchor=tk.W)
        self.dir_label.pack(side=tk.LEFT, fill=tk.X, expand=True)

        ttk.Button(dir_frame, text="浏览...",
                  command=self.browse_directory, width=8).pack(side=tk.RIGHT)

        # ==================== 操作按钮 ====================
        ttk.Separator(right_frame, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=15)

        # 转换按钮
        self.convert_btn = ttk.Button(right_frame, text="🔄 转换为 Word",
                                     command=self.convert_to_word, width=20)
        self.convert_btn.pack(pady=5)

        # 打开文件按钮
        ttk.Button(right_frame, text="📂 打开输出文件夹",
                  command=self.open_output_folder, width=20).pack(pady=5)

        # 清空按钮
        ttk.Button(right_frame, text="🗑️ 清空输入",
                  command=self.clear_input, width=20).pack(pady=5)

        # ==================== 示例按钮 ====================
        ttk.Separator(right_frame, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=15)

        ttk.Label(right_frame, text="快速插入示例:").pack(anchor=tk.W, pady=(5, 5))

        examples = [
            ("线性回归", self.load_linear_regression),
            ("数学公式", self.load_math_examples),
            ("物理公式", self.load_physics_examples),
        ]

        for name, callback in examples:
            ttk.Button(right_frame, text=f"📄 {name}",
                      command=callback, width=20).pack(pady=3)

        # ==================== 帮助说明 ====================
        ttk.Separator(right_frame, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=15)

        help_text = """使用说明:

行内公式: $公式$
独立公式: $$公式$$
标题: # 标题
列表: - 列表项

示例:
勾股定理: $a^2+b^2=c^2$

积分:
$$\\int_0^1 x dx = 0.5$$"""

        help_label = ttk.Label(right_frame, text=help_text,
                              justify=tk.LEFT, font=("Arial", 9))
        help_label.pack(anchor=tk.W, pady=5)

        # ==================== 底部状态栏 ====================
        self.status_bar = ttk.Label(self.root, text="就绪",
                                    relief=tk.SUNKEN, anchor=tk.W)
        self.status_bar.pack(side=tk.BOTTOM, fill=tk.X)

    def browse_directory(self):
        """浏览输出目录"""
        directory = filedialog.askdirectory(initialdir=self.output_dir)
        if directory:
            self.output_dir = directory
            self.dir_label.config(text=self.output_dir)

    def convert_to_word(self):
        """转换为 Word 文档"""
        # 检查 Pandoc
        if not self.has_pandoc:
            messagebox.showerror("错误", "Pandoc 未安装，无法转换！")
            return

        # 获取输入文本
        input_text = self.input_text.get("1.0", tk.END).strip()

        if not input_text:
            messagebox.showwarning("警告", "请输入内容后再转换！")
            return

        # 获取输出文件名
        filename = self.filename_var.get().strip()
        if not filename.endswith('.docx'):
            filename += '.docx'

        output_path = os.path.join(self.output_dir, filename)

        # 更新状态
        self.status_bar.config(text="正在转换...")
        self.root.update()

        # 执行转换
        try:
            if self.convert_with_pandoc(input_text, output_path):
                self.status_bar.config(text=f"✓ 转换成功！已保存到: {output_path}")
                messagebox.showinfo("成功", f"转换成功！\n\n文件已保存到:\n{output_path}")
            else:
                self.status_bar.config(text="✗ 转换失败")
                messagebox.showerror("失败", "转换失败，请检查输入格式")
        except Exception as e:
            self.status_bar.config(text=f"✗ 错误: {str(e)}")
            messagebox.showerror("错误", f"转换时发生错误:\n{str(e)}")

    def convert_with_pandoc(self, input_text, output_file):
        """使用 Pandoc 进行转换"""
        # 创建临时 Markdown 文件
        temp_md = '.temp_input.md'

        # 处理文本：确保正确的 Markdown 格式
        lines = []
        for line in input_text.split('\n'):
            # 处理行内公式
            line = re.sub(r'\$\$([^$]+)\$\$', r'\n\n$$\1$$\n\n', line)
            lines.append(line)

        processed_text = '\n'.join(lines)

        with open(temp_md, 'w', encoding='utf-8') as f:
            f.write(processed_text)

        # 使用 Pandoc 转换
        command = ['pandoc', temp_md, '-o', output_file]

        try:
            result = subprocess.run(command, capture_output=True,
                                  text=True, timeout=30)

            # 删除临时文件
            if os.path.exists(temp_md):
                os.remove(temp_md)

            if result.returncode != 0:
                print(f"Pandoc 错误: {result.stderr}")
                return False

            return True
        except Exception as e:
            if os.path.exists(temp_md):
                os.remove(temp_md)
            print(f"转换错误: {e}")
            return False

    def open_output_folder(self):
        """打开输出文件夹"""
        try:
            if os.name == 'nt':  # Windows
                os.startfile(self.output_dir)
            elif os.name == 'posix':  # macOS/Linux
                subprocess.run(['open' if sys.platform == 'darwin' else 'xdg-open',
                              self.output_dir])
        except Exception as e:
            messagebox.showerror("错误", f"无法打开文件夹:\n{str(e)}")

    def clear_input(self):
        """清空输入"""
        if messagebox.askyesno("确认", "确定要清空输入内容吗？"):
            self.input_text.delete("1.0", tk.END)
            self.status_bar.config(text="已清空输入")

    def load_linear_regression(self):
        """加载线性回归示例"""
        example = r"""# 线性回归

线性回归是一个基础的监督学习算法，用于预测连续值。假设函数表示为 $h_\theta(x)$。

## 代价函数

线性回归的代价函数为：

$$J(\theta) = \frac{1}{2m} \sum_{i=1}^{m} (h_\theta(x^{(i)}) - y^{(i)})^2$$

其中：
- $m$ 是训练样本的数量
- $h_\theta(x) = \theta^T x$ 是假设函数
- $\theta$ 表示模型参数
- $x^{(i)}$ 表示第 $i$ 个训练样本
- $y^{(i)}$ 表示第 $i$ 个样本的实际值

## 梯度下降

梯度下降算法更新参数的规则如下：

$$\theta_j := \theta_j - \alpha \frac{\partial}{\partial \theta_j} J(\theta)$$

其中 $\alpha$ 是学习率。对于线性回归，梯度为：

$$\frac{\partial}{\partial \theta_j} J(\theta) = \frac{1}{m} \sum_{i=1}^{m} (h_\theta(x^{(i)}) - y^{(i)}) x_j^{(i)}$$

这个过程持续进行直到收敛，当代价函数 $J(\theta)$ 达到最小值时停止。
"""
        self.input_text.delete("1.0", tk.END)
        self.input_text.insert("1.0", example)
        self.filename_var.set("线性回归.docx")
        self.status_bar.config(text="已加载线性回归示例")

    def load_math_examples(self):
        """加载数学公式示例"""
        example = r"""# 常用数学公式

## 代数公式

二次公式：$x = \frac{-b \pm \sqrt{b^2 - 4ac}}{2a}$

因式分解：$a^2 - b^2 = (a+b)(a-b)$

## 几何公式

圆的面积：$A = \pi r^2$

球的体积：$V = \frac{4}{3}\pi r^3$

勾股定理：$a^2 + b^2 = c^2$

## 微积分

导数定义：

$$f'(x) = \lim_{h \to 0} \frac{f(x+h) - f(x)}{h}$$

定积分：

$$\int_{a}^{b} f(x) dx = F(b) - F(a)$$

分部积分：

$$\int u dv = uv - \int v du$$

## 级数

等比级数求和：

$$\sum_{n=0}^{\infty} ar^n = \frac{a}{1-r}, \quad |r| < 1$$

泰勒展开：

$$f(x) = \sum_{n=0}^{\infty} \frac{f^{(n)}(a)}{n!} (x-a)^n$$

## 线性代数

矩阵乘法：$(AB)_{ij} = \sum_{k} A_{ik} B_{kj}$

特征值问题：$Av = \lambda v$

行列式（2×2）：$\det(A) = ad - bc$
"""
        self.input_text.delete("1.0", tk.END)
        self.input_text.insert("1.0", example)
        self.filename_var.set("数学公式.docx")
        self.status_bar.config(text="已加载数学公式示例")

    def load_physics_examples(self):
        """加载物理公式示例"""
        example = r"""# 物理公式

## 经典力学

牛顿第二定律：$F = ma$

动能：$E_k = \frac{1}{2}mv^2$

动量：$p = mv$

功：$W = \int F \cdot dr$

## 电磁学

库仑定律：

$$F = k_e \frac{q_1 q_2}{r^2}$$

电场强度：$E = \frac{F}{q}$

高斯定理：

$$\oint_S \mathbf{E} \cdot d\mathbf{A} = \frac{Q}{\varepsilon_0}$$

法拉第电磁感应定律：

$$\mathcal{E} = -\frac{d\Phi_B}{dt}$$

## 热力学

理想气体状态方程：

$$PV = nRT$$

热力学第一定律：

$$\Delta U = Q - W$$

熵变：

$$\Delta S = \int \frac{dQ}{T}$$

## 相对论

质能方程：$E = mc^2$

洛伦兹因子：

$$\gamma = \frac{1}{\sqrt{1 - \frac{v^2}{c^2}}}$$

## 量子力学

薛定谔方程：

$$i\hbar\frac{\partial}{\partial t}\Psi = \hat{H}\Psi$$

海森堡不确定性原理：

$$\Delta x \Delta p \geq \frac{\hbar}{2}$$
"""
        self.input_text.delete("1.0", tk.END)
        self.input_text.insert("1.0", example)
        self.filename_var.set("物理公式.docx")
        self.status_bar.config(text="已加载物理公式示例")


def main():
    """主函数"""
    root = tk.Tk()
    app = LaTeXConverterGUI(root)
    root.mainloop()


if __name__ == '__main__':
    main()
