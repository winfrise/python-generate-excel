

```
# 创建虚拟环境

python3 -m venv .venv


# 激活虚拟环境

source .venv/bin/activate

# 安装 openpyxl

pip install openpyxl -i https://pypi.tuna.tsinghua.edu.cn/simple

# 验证安装是否成功

python -c "import openpyxl; print(openpyxl.__version__)"
```