# WPS PPT Color Auto-Fix & Layout QA Kit (`wps-ppt-color-autofix`)

解决使用 **WPS 演示（`KWPP.Application` COM 接口）** 自动化生成 `.pptx` 时最棘手的两个底层工程坑位：

1. **`srgbClr` 颜色字节序漂移（红蓝通道反转）**：WPS 12.0 在 COM 实时渲染阶段采用 BGR，但存盘写入 OOXML `srgbClr` 时受实例状态影响，会出现原样写入或字节反转两种不稳定结果。
2. **中文字体 `AutoSize` 自动增高引发折行与重叠**：提供基于 `PIL + msyh.ttc` 的宽估思路与纵向安全行距公式（`行数 × 字号 × 1.35 + 12 pt`）。

---

## 效果预览（实测交付样本）

| 深藏青 × 诺奖金主题（修正后 100% 对齐设计 Token） | 暗紫 × 青蓝双栏时间线布局 |
| :---: | :---: |
| ![Demo 1](assets/demo_navy_gold.png) | ![Demo 2](assets/demo_violet_cyan.png) |

---

## 快速使用（零外部依赖，纯 Python 标准库）

```bash
# 1. 自动检测色值方向并就地修正
python wps_srgb_autofix.py presentation.pptx --tokens 0F2544,1E3A5F,3BA7E0,D4AF37

# 2. 输出到新文件（保留原文件）
python wps_srgb_autofix.py input.pptx -o fixed.pptx --tokens 0F2544,3BA7E0,D4AF37

# 3. 强制反转所有 srgbClr 字节序
python wps_srgb_autofix.py input.pptx --force
```

## 工作原理

1. 解压 `.pptx`（标准 ZIP 容器），扫描全部 `ppt/slides/*.xml` 与 `ppt/notesSlides/*.xml` 中的 `srgbClr val="XXXXXX"`。
2. 将扫描到的色值集合与你传入的设计 Token 集合分别做**正向匹配**与**字节反转匹配（`RRGGBB ↔ BBGGRR`）**。
3. 当反转命中数 > 正向命中数时，自动对所有幻灯片与备注 XML 执行确定性字节反转并重新打包。

## 推荐配合的自动化质检闭环

```text
内容结构化 → 素材图表生成 → WPS COM 960×540pt 构建 → wps_srgb_autofix.py 修色 → 导出 PNG 逐页视觉巡检
```

## License

MIT License
