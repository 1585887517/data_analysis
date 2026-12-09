# 本项目介绍
本项目是一个专用于WO工单 Service Manual数据分类、拆分（将合并为Service Manual的文件拆分成多个文件，每个文件对应一个功能类别）、提取的工具。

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
2. 通过大模型对未分类的文件内容进行识别分类，主要针对文件内容有如“user manual、Quick start、"等明确命名的文件
2. 通过拆分遍历未分类文件，对可拆分文件先进行拆分（如service manual先拆分为多个文件），然后让本地模型读取文档内容并重新分类。此时除了上述产品规则外，还会筛选出如SBOM等不需要入库的文件，定位“需过滤”分组


## 分类
本项目能够按产品类别->类别功能进行分类，确保每个文件只被分类一次。相应代码在src/core/classification目录中。


## 拆分
本项目能够自动将合并为Service Manual的文件拆分成多个文件，每个文件对应一个功能类别。相应代码在src/core/split目录中。
目前只处理合并为一份Service Manual的pdf

## 提取
本项目能够根据文件格式（pdf、word、excel或更多）和功能分类来提取相应的内容，最终转为markdown格式，方便后续dify的QA入库。