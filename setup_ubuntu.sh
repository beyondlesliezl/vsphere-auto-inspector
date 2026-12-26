#!/usr/bin/env bash
# Ubuntu Linux 一键部署脚本（安装中文字体 + Python 虚拟环境 + 依赖 + Playwright Chromium）
set -euo pipefail

echo "[1/4] 安装系统基础依赖与中文字体（防止 PDF/截图中文乱码）..."
sudo apt-get update
sudo apt-get install -y python3-venv python3-pip fonts-noto-cjk fonts-wqy-microhei

echo "[2/4] 创建并激活 Python 虚拟环境 .venv ..."
python3 -m venv .venv
source .venv/bin/activate

echo "[3/4] 安装 Python 依赖（pyvmomi / playwright / openpyxl / python-docx / Pillow / jinja2）..."
pip install --upgrade pip
pip install -r requirements.txt

echo "[4/4] 安装 Playwright Chromium 及系统共享库..."
playwright install chromium
sudo .venv/bin/playwright install-deps chromium

if [ ! -f .env ]; then
  cp .env.example .env
  echo "已生成 .env 模板，如需启用 AI PDF 报告请编辑填入 LLM_BASE_URL 与 LLM_MODEL。"
fi

echo "提示：如需在 Ubuntu 上直接转换老版二进制 .doc 报告，可额外安装：sudo apt-get install -y libreoffice-writer"
echo "部署完成！运行前请先执行：source .venv/bin/activate"
