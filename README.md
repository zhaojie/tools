# tools

内部工具集合

## 物流预报拆分工具

按客户单号中的 `box_no + goods_type_name` 将物流预报 Excel 拆分为多个文件。

### 下载 EXE

点击 [Actions](../../actions) → 最新一次构建 → `物流预报拆分工具-windows` → 下载 zip 解压即可。

### 本地运行

```bash
pip install openpyxl
python split_by_goods_gui.py
```
