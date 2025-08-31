# DocMerger

一个基于 **Python 3.8+** 和 **Microsoft Word COM 接口** 的小工具，  
可以将指定文件夹中的多个 `.doc` / `.docx` 文档合并为一个 `merged.docx`。

## ✨ 功能特性
- ✅ 选择任意文件夹（支持 Windows 资源管理器对话框）  
- ✅ 支持可选递归子文件夹  
- ✅ 自动筛选 `.doc` / `.docx`，跳过临时文件和已有 `merged.docx`  
- ✅ 文档顺序稳定（按路径+文件名排序）  
- ✅ 不主动插入分页符，内容直接拼接  
- ✅ 为后续文档插入**连续分节符**，尽量保留原始版式/页眉页脚  
- ✅ 最终生成的 `merged.docx` 保存在选定目录下  

## 📦 环境依赖
- Windows 系统（需安装 Microsoft Word）
- Python 3.8+
- 依赖库：
  ```bash
  pip install pywin32
    ````

## 🚀 使用方法


1. 运行脚本：

   ```bash
   python app.py
   ```
2. 在弹出的窗口中选择目标文件夹，并确认是否递归子目录。
3. 程序会在该目录下生成 `merged.docx`。

## ⚙️ 可选调整

* 如果希望每个源文档 **从新页开始**，可以在 `app.py` 中修改：

  ```python
  _end_range(dest).InsertBreak(WD_SECTION_BREAK_CONT)
  ```

  为：

  ```python
  _end_range(dest).InsertBreak(WD_SECTION_BREAK_NEXT)
  ```

## 📄 许可证

[MIT License](LICENSE)  
---

💡 如果你觉得这个小工具对你有帮助，欢迎点个 ⭐ Star 支持！

```

