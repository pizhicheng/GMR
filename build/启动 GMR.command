#!/bin/bash
cd "$(dirname "$0")"
[ -d data ] || mkdir -p data
echo "=========================================="
echo "  GMR 供需管理工具"
echo "  数据目录：$(pwd)/data"
echo ""
echo "  请把以下 5 个文件放进 data/ 目录："
echo "    · KingUnion GMR WKxxxx.xlsx      （GMR 表，同时作为导出模板）"
echo "    · WKxxxx FCST KingUnion.xlsm     （客户预测）"
echo "    · 833订单管理表-*.xlsx"
echo "    · 金鼎胜未交货订单-*.xlsx"
echo "    · 每周物料盘算填写-*.xlsx"
echo ""
echo "  浏览器会自动打开；关闭此窗口即退出程序。"
echo "=========================================="
echo ""
./GMR
