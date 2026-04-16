# 从痛点出发：我为什么用 PyQt5 写了一个 Markdown 转 Word 小工具

在日常的内容创作和工作中，Markdown 已经成了我的绝对主力语言。无论是写技术博客、整理思路，还是记录会议纪要，它的纯文本属性和简洁的语法让我爱不释手。

然而，现实往往很骨感：很多时候，我需要把这些内容分享给非技术的同事、领导，或者是提交到一些传统的系统中，这就不可避免地需要用到 `.docx`（Word 文档）格式。

于是，我常常会陷入这样一种尴尬的循环：写好 Markdown -> 找一个在线转换工具/打开某个支持导出的笔记软件 -> 上传/粘贴 -> 调整排版 -> 下载 Word。一次两次还能忍，次数多了，或者遇到一堆文件需要批量转换时，这个流程简直是在谋杀我的效率。

因此，我决定自己动手，用 Python 写一个支持**批量拖拽转换**、**界面好看**且**保留排版**的桌面小工具。这篇文章，我想和大家分享一下这个工具的开发思路和技术选型。

---

### 核心引擎的选择：为什么是 Pandoc？

既然要将 Markdown 转换成 Word，首先要解决的就是**转换内核**的问题。

其实 Python 社区有很多解析 Markdown 的库（比如 `markdown`、`mistune`），也有生成 Word 的库（比如 `python-docx`）。一开始我想过，自己解析 Markdown 的 AST（抽象语法树），然后通过 `python-docx` 逐个节点去生成 Word 元素。

但我很快打消了这个念头——因为 Markdown 的语法虽然简单，但各种方言（如表格、代码块、数学公式）解析起来非常繁琐，自己造轮子的成本太高了。

这时候，我把目光投向了文档转换界的“瑞士军刀”：**Pandoc**。

Pandoc 的强大之处在于，它几乎能将任何标记语言互相转换，并且对 Markdown 转 Word 有着原生级别的高质量支持。它不仅能完美保留各级标题、加粗、斜体，甚至连表格和代码块的样式都能妥善处理。

在 Python 中，有一个非常成熟的封装库叫 `pypandoc`，只需要简单的一行代码就能完成转换：

```python
import pypandoc
pypandoc.convert_file('input.md', 'docx', outputfile='output.docx')
```

这正是我想要的！内核选定后，接下来就是做一件漂亮的外衣。

### GUI 框架选型：PyQt5 的现代感改造

作为一个桌面端小工具，界面体验至关重要。我希望它：
1. 支持拖拽添加多个文件。
2. 界面不要像上世纪的 Windows 98 风格，需要有一点现代感。
3. 转换时不能卡住界面，需要有进度条。

经过权衡，我选择了 `PyQt5`。虽然 Tkinter 更轻量，但 PyQt5 的控件更丰富，尤其是它强大的 QSS（Qt Style Sheets，类似 CSS）机制，让界面美化变得非常容易。

#### 1. 突破传统：用 QSS 打造现代 UI

默认的 PyQt5 界面是典型的原生系统风格，为了让它看起来更顺眼，我给主窗口和各个控件注入了一套浅色系的 QSS 样式：

- **背景色**：使用了 `#F8F9FA` 的浅灰色，避免纯白色的刺眼。
- **按钮**：采用了类似扁平化的设计，圆角 `border-radius: 6px`，加上 `#3498DB`（蓝色）和 `#2ECC71`（绿色）的强调色，并添加了悬停变色的交互反馈。
- **拖拽区**：给 `QListWidget` 设置了 `2px dashed #BDC3C7` 的虚线边框，视觉上暗示这里是一个“放置区”。

#### 2. 核心交互：实现拖拽多文件

在 PyQt5 中实现拖拽其实并不复杂。我继承了原生的 `QListWidget`，并重写了 `dragEnterEvent` 和 `dropEvent` 方法。

```python
def dragEnterEvent(self, event):
    if event.mimeData().hasUrls():
        event.accept()
    else:
        event.ignore()

def dropEvent(self, event):
    files = [u.toLocalFile() for u in event.mimeData().urls()]
    for file_path in files:
        if file_path.lower().endswith('.md'):
            # 过滤非 md 文件并避免重复添加
            if file_path not in current_items:
                self.addItem(file_path)
```

这样一来，用户就可以框选一堆 `.md` 文件，直接甩进窗口里，省去了点开文件选择器一层层找文件的麻烦。

#### 3. 后台不卡顿：QThread 多线程与信号

当文件比较多、或者文件体积较大时，Pandoc 的转换过程会消耗几秒甚至十几秒的时间。如果在主线程（UI 线程）里直接跑这个转换循环，整个窗口就会变成“未响应”状态，体验极差。

为了解决这个问题，我引入了 `QThread`，将转换逻辑剥离到了一个独立的 `ConvertThread` 中，并通过 Qt 的信号机制（`pyqtSignal`）与主界面通信：

- 每次转换完一个文件，线程发出一个 `progress` 信号，主界面接收到后更新进度条的百分比。
- 如果发生错误，发出 `error` 信号，主界面弹窗提示具体哪个文件出了问题。
- 全部完成后，发出 `finished` 信号，主界面恢复按钮的可点击状态，并弹窗汇报成功/失败的数量。

### 一些踩坑与细节优化

在开发过程中，我也遇到了一些小细节问题，最终都逐一解决：

1. **Pandoc 依赖缺失**：既然工具是给别人用的，对方电脑上可能没有安装 Pandoc 环境。为此，我在程序启动时加了一步 `check_pandoc()`。如果 `pypandoc.get_pandoc_version()` 抛出异常，说明系统没装，程序会弹窗提示，并调用 `pypandoc.download_pandoc()` 自动在后台下载安装。
2. **输出目录选择**：最开始我只设定了“生成在原文件目录”，后来发现如果要批量发给别人，文件散落在各个文件夹里很难找。于是我补加了一个输出目录选择器，支持将所有转换后的 Word 统一打包到一个指定文件夹。

### 总结

这只是一个几百行代码的小项目，但它确实解决了我工作中的高频痛点。技术选型不一定要追求最复杂、最前沿的，能够精准地把问题切除，并在此基础上打磨好交互细节，往往能带来极大的满足感。

如果你也正受到 Markdown 转 Word 的困扰，不妨把这个小工具 clone 下来试试。开源代码已在我的 GitHub 仓库 [MD_2_Word](https://github.com/yourusername/MD_2_Word) 上发布，欢迎交流！