#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
依赖检查脚本
检查并安装必要的Python库，避免重复下载
"""

import subprocess
import sys
import importlib.util

def check_and_install(package_name):
    """检查包是否已安装，未安装则安装"""
    spec = importlib.util.find_spec(package_name)
    if spec is None:
        print(f"正在安装 {package_name}...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", package_name, "--quiet"])
        print(f"{package_name} 安装完成")
    else:
        print(f"{package_name} 已安装")

def main():
    """主函数"""
    print("检查必要的Python库...")
    
    required_packages = ["pandas", "openpyxl"]
    
    for package in required_packages:
        check_and_install(package)
    
    print("所有依赖检查完成")

if __name__ == "__main__":
    main()