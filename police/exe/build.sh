#!/bin/bash

echo "====================================================="
echo "  Starting to build the application..."
echo "  This may take a few minutes."
echo "====================================================="

# 使用 pyinstaller 進行打包
# --windowed: 建立一個沒有終端機視窗的 .app 應用程式
pyinstaller --onefile --windowed --name "詐騙數據分析工具" test.py

echo ""
echo "====================================================="
echo "  Build process finished!"
echo "  You can find your .app file in the 'dist' folder."
echo "====================================================="
