# 浏览器运行时依赖

网页从同一站点加载以下固定版本的运行时文件。供核对的 Excel、复核记录和备份停留在浏览器中。

| 依赖 | 版本 | 许可证与源代码 |
| --- | --- | --- |
| Pyodide | 0.28.3 | MPL 2.0。 [对应版本源代码](https://github.com/pyodide/pyodide/tree/0.28.3) · [发布文件](https://cdn.jsdelivr.net/pyodide/v0.28.3/full/) |
| CPython | 3.13.2 | PSF License。 [对应版本源代码](https://github.com/python/cpython/tree/v3.13.2) |
| Emscripten | 4.0.9 | MIT 与 University of Illinois/NCSA。 [对应版本源代码](https://github.com/emscripten-core/emscripten/tree/4.0.9) |
| SQLite | 3.39.0 | Public domain。 [版权与源代码](https://sqlite.org/copyright.html) · [Pyodide 打包配置](https://github.com/pyodide/pyodide/tree/0.28.3/packages/sqlite3) |
| openpyxl | 3.1.5 | MIT。 [原始源码发布包](https://pypi.org/project/openpyxl/3.1.5/#files) |
| et_xmlfile | 2.0.0 | MIT。随包保留 Python 许可和作者名单。 [原始源码发布包](https://pypi.org/project/et-xmlfile/2.0.0/#files) |

完整许可文件和未经修改的分发文件在 `pyodide-0.28.3/`。以下 SHA-256 用于核对当前部署的文件。

```text
24a458425dcb4ea9836eb5ce26701d18cb769374e2b79247602ba605bf093278  pyodide.js
b22e5831eade9ff10e6fe2c811c68688cd91f10154377b4f80debcf5bafa1e56  pyodide.asm.js
5effb6a1a6cc4a1a85bec4622701aa797c031e1de923cbbaf2ad47abdc4ab325  pyodide.asm.wasm
f6e6f42f451f42affbbcddb00e8c9a3278dcbf399f57aab9f3f568839a7ff4a6  pyodide-lock.json
71fee17f88a6260ec8c9c7c063533ee59c021fdc88a1ce76247378d3c4a35f4c  python_stdlib.zip
bc9429a898016f040272b57e44c3beb7cebfa18226cc856d0b4abca88c8ceea7  sqlite3-1.0.0-cp313-cp313-pyodide_2025_0_wasm32.whl
5282c12b107bffeef825f4617dc029afaf41d0ea60823bbb665ef3079dc79de2  openpyxl-3.1.5-py2.py3-none-any.whl
7a91720bc756843502c3b7504c77b8fe44217c85c537d85037f0f536151b2caa  et_xmlfile-2.0.0-py3-none-any.whl
```
