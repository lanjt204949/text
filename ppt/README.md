# AOS 技术报告 PPT 生成说明

## 文件位置
- 生成脚本：`ppt/generate_aos_ppt.py`
- 依赖文件：`ppt/requirements.txt`
- 输出文件：`output/AOS项目——用于PCB铜线高度测量的3D形貌成像方案.pptx`

## 依赖
- Python 3.9+
- `python-pptx==1.0.2`（已在 `ppt/requirements.txt` 固定）

安装命令：
```bash
pip install -r ppt/requirements.txt
```

## 生成方法
在仓库根目录执行：
```bash
python ppt/generate_aos_ppt.py
```

## 重新生成
重复执行上述命令会覆盖并更新 `output` 目录中的 `.pptx` 文件。
