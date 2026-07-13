# Agent 架构：从洞察到工程化落地 · 对外汇报 PPT

**核心亮点：用确定性流程约束不确定性生成。**

本仓库提供一套**完全可编辑**的对外汇报 PPT，以及其生成脚本。PPT 全部由 PowerPoint
原生形状 / 文本框 / 连接线绘制（无图片贴图），可直接在 PowerPoint / WPS 中修改文字、
配色、图形与连线。

## 交付物

| 文件 | 说明 |
| --- | --- |
| `Agent架构从洞察到工程化落地.pptx` | 主交付物，16:9，共 11 页，**全部原生形状/文本框，可编辑**。 |
| `build_ppt.py` | PPT 生成脚本；修改后重新运行即可再生成 PPTX，便于批量微调。 |

## 幻灯片结构（共 11 页）

1. 封面
2. 目录 · 四幕主线
3. P1 从产业诉求到开发鸿沟
4. P2 根因深挖与破局目标
5. P3 核心方法论与解决方案矩阵
6. P4 深度洞察与架构定义实践
7. P5 GC-SOP 体系全貌与核心创新（上）
8. P6 体系化规则与实战案例（下）
9. P7 产业拓展落地场景（0→1 与存量）
10. P8 范式转移与效能全景展望
11. 封底 · 金句

> 说明：大纲中标注为占位（`___` / `⬜`）的百分比类指标已在 P8 保留占位符，后续补内部实测数据即可，无需重排版面。

## 环境依赖

- Python 3.9+
- [`python-pptx`](https://python-pptx.readthedocs.io/)

```bash
pip install python-pptx
```

## 重新生成

```bash
python3 build_ppt.py
# 输出：Agent架构从洞察到工程化落地.pptx
```

## 预览为图片（可选）

需要将 PPT 导出为图片核对版式时，可用 LibreOffice：

```bash
soffice --headless --convert-to pdf Agent架构从洞察到工程化落地.pptx
pdftoppm -r 120 -png Agent架构从洞察到工程化落地.pdf slide
```
