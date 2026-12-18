# 本项目介绍
本项目是一个专用于WO工单 Service Manual数据分类、拆分（将合并为Service Manual的文件拆分成多个文件，每个文件对应一个功能类别）、提取的工具。

## 配置
- 模型连接参数写在项目根目录 `.env`（可参考 `.env.example`）：`LLM_BASE_URL`、`LLM_API_KEY`、`LLM_MODEL`、`LLM_FALLBACK_MODEL`。`.env` 已被 `.gitignore` 忽略，切勿提交密钥。
- `src/config/config.yaml` 只放非敏感参数（如是否启用视觉、超时、路径等）。
- 取值优先级：命令行参数 > 环境变量 / `.env` > `config.yaml` > 内置默认；可用 `ENV_FILE` 指定其他 `.env` 路径。

## 产品规则：
具体产品类别和其功能类别如下：
### TV：
    - 说明书
    - QSG
    - 规格表
    - 六面图
    - 爆炸图
    - 拆机SOP
    - 软体烧录SOP、工厂模式、软体版本读取、NVM烧录SOP
    - PCB线路图
    - Trouble Shooting故障排除
    
### MNT：
    - 说明书
    - 产品宣传单页
    - 六面图
    - 爆炸图
    - 拆机SOP
    - 软体烧录SOP、工厂模式、EDID烧录SOP
    - PCB线路图
    - Trouble Shooting故障排除
    
### PD:
    - 说明书
    - 快速安装指南
    - 六面图
    - 爆炸图
    - 产品安装与使用场景介绍
    - 拆机SOP
    - 烧录SOP
    - 板子点位图、原理图
    - Trouble Shooting故障排除

## Pipeline流程说明：
1. 通过 `src/core/classification/filename_classifier.py` 按命名完成初步分组，确定不了的文件留给后续步骤。实现策略如下：
   - 类别与关键字定义在 `BRANCHES`（TV / PD / MNT），`SKIP_PATTERNS`（如 service manual、维修手册）内的文件不按分支关键字分类。
   - 先按目录名匹配：仅当目录名命中一个类别且该目录下只有该文件时，直接归入该类别；目录名只参与分支类别规则。
   - 再按文件名匹配：只命中一个类别归入该类，同时命中多个类别归入「需拆分」，未命中任何类别归入「未分类」。
   - 最后对「未分类」文件做二次匹配，且只匹配文件名：命中固定过滤列表 `FILTER_KEYWORDS`（当前为 sbom）归入「需过滤」，命中固定拆分列表 `SPLIT_KEYWORDS`（当前为 service manual）归入「需拆分」；两个固定列表都不用目录名匹配，过滤列表优先于拆分列表。两个列表均在本文件中集中维护，新增关键字直接加入元组即可。
2. 通过 `src/core/classification/llm_classify.py` 对未分类文件按内容识别分类（不读取文件名）。实现策略如下：
   - 按格式抽取全文：PDF 读全部页面文本，Word/Excel/PPT 读 XML 或单元格，纯文本直接解码；扫描版 PDF 用 RapidOCR 补文本（无需系统 tesseract）。
   - 先在文档开头（前几页对应文本，`llm.keyword_scan_chars`）匹配 `service manual`，命中即归「需拆分」，不渲染图片、不调用模型；其他格式同样适用。
   - 未命中时才渲染 PDF 页面图片交给多模态模型（`llm.model`）；模型报不支持图片则回退纯文本模型（`llm.fallback_model`），两者都拿不到内容时标记「无法分类」。
   - 模型按产品规则给出分类，并输出文档总结与分组依据；结果写入 `classification_results.xlsx` 与 `llm_report_*.xlsx`，判定缓存到 `llm_decisions.json`（键为 分支:MD5）。
   至此完成初次分类，将所有原单文件分类到各自的类别中，并得到需拆分（如service manual这种合并的文档）和不需要处理的文档（需过滤和最终的未分类）
3. 通过 `src/core/split/split_file.py` 对 service manual 等合并的文档进行拆分，拆分依据是章节。支持 PDF 与 Word 输入，统一输出以章节命名的 PDF
## 分类
本项目能够按产品类别->类别功能进行分类，确保每个文件只被分类一次。相应代码在src/core/classification目录中。


## 拆分
本项目能够自动将合并为Service Manual的文件拆分成多个文件，每个文件对应一个功能类别。相应代码在src/core/split目录中。
处理合并为一份 Service Manual 的 PDF 和 Word（`.docx`/`.docm`/`.doc`；旧版 `.doc` 需 `soffice` 或 macOS `textutil` 转换），拆分结果统一为 PDF，文件名格式为 `序号_章节名.pdf`

## 提取
本项目能够根据文件格式（pdf、word、excel或更多）和功能分类来提取相应的内容，最终转为markdown格式，方便后续dify的QA入库。