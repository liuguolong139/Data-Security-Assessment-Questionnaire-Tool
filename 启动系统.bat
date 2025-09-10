@echo off
chcp 65001
title 数据安全评估问卷调查系统
echo 数据安全评估问卷调查系统
echo ====================================
echo 正在启动程序...
echo.

python simple_questionnaire.py

if errorlevel 1 (
    echo.
    echo 程序运行出错，请确保已安装Python
    echo 如果没有Python，请从 https://python.org 下载安装
    pause
)
