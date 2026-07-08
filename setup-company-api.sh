#!/bin/bash

# ===== 一键切换到公司 Claude API =====

echo "=========================================="
echo "  Claude Code 公司 API 配置工具"
echo "=========================================="
echo ""

# 交互式输入 API 密钥
read -sp "请输入公司 Claude API 密钥: " COMPANY_API_KEY
echo ""

# 可选：自定义 API endpoint
read -p "API 服务地址 (默认: https://api.anthropic.com): " COMPANY_API_BASE
COMPANY_API_BASE=${COMPANY_API_BASE:-https://api.anthropic.com}

echo ""
echo "正在配置..."
echo ""

# 1. 设置全局环境变量
echo "✓ 设置环境变量..."
if grep -q "ANTHROPIC_API_KEY" ~/.zshrc 2>/dev/null; then
    sed -i '' '/ANTHROPIC_API_KEY/d' ~/.zshrc
fi
if grep -q "ANTHROPIC_API_BASE" ~/.zshrc 2>/dev/null; then
    sed -i '' '/ANTHROPIC_API_BASE/d' ~/.zshrc
fi

echo "export ANTHROPIC_API_KEY=\"$COMPANY_API_KEY\"" >> ~/.zshrc
echo "export ANTHROPIC_API_BASE=\"$COMPANY_API_BASE\"" >> ~/.zshrc

# 对于 bash
if [ -f ~/.bashrc ]; then
    if grep -q "ANTHROPIC_API_KEY" ~/.bashrc 2>/dev/null; then
        sed -i '' '/ANTHROPIC_API_KEY/d' ~/.bashrc
    fi
    if grep -q "ANTHROPIC_API_BASE" ~/.bashrc 2>/dev/null; then
        sed -i '' '/ANTHROPIC_API_BASE/d' ~/.bashrc
    fi
    echo "export ANTHROPIC_API_KEY=\"$COMPANY_API_KEY\"" >> ~/.bashrc
    echo "export ANTHROPIC_API_BASE=\"$COMPANY_API_BASE\"" >> ~/.bashrc
fi

# 2. 更新项目级 Claude Code 配置
echo "✓ 更新项目配置 (.claude/settings.local.json)..."
mkdir -p /Users/nick/Desktop/背调/.claude
cat > /Users/nick/Desktop/背调/.claude/settings.local.json <<EOF
{
  "env": {
    "ANTHROPIC_API_KEY": "$COMPANY_API_KEY",
    "ANTHROPIC_API_BASE": "$COMPANY_API_BASE"
  }
}
EOF

# 3. 更新用户全局配置
echo "✓ 更新全局配置 (~/.claude/settings.json)..."
mkdir -p ~/.claude

# 检查是否已存在该文件
if [ -f ~/.claude/settings.json ]; then
    # 使用 jq 更新现有配置
    if command -v jq &> /dev/null; then
        jq ".env.ANTHROPIC_API_KEY = \"$COMPANY_API_KEY\" | .env.ANTHROPIC_API_BASE = \"$COMPANY_API_BASE\"" \
            ~/.claude/settings.json > ~/.claude/settings.json.tmp
        mv ~/.claude/settings.json.tmp ~/.claude/settings.json
    else
        # 如果没有 jq，直接创建新文件
        cat > ~/.claude/settings.json <<EOF2
{
  "env": {
    "ANTHROPIC_API_KEY": "$COMPANY_API_KEY",
    "ANTHROPIC_API_BASE": "$COMPANY_API_BASE"
  }
}
EOF2
    fi
else
    cat > ~/.claude/settings.json <<EOF
{
  "env": {
    "ANTHROPIC_API_KEY": "$COMPANY_API_KEY",
    "ANTHROPIC_API_BASE": "$COMPANY_API_BASE"
  }
}
EOF
fi

# 刷新环境变量
source ~/.zshrc 2>/dev/null
source ~/.bashrc 2>/dev/null

echo ""
echo "=========================================="
echo "✅ 配置完成！"
echo "=========================================="
echo ""
echo "API 密钥: ${COMPANY_API_KEY:0:10}...${COMPANY_API_KEY: -4}"
echo "服务地址: $COMPANY_API_BASE"
echo ""
echo "已配置位置:"
echo "  • ~/.zshrc 环境变量"
echo "  • ~/.bashrc 环境变量"
echo "  • ~/.claude/settings.json (全局)"
echo "  • /Users/nick/Desktop/背调/.claude/settings.local.json (项目)"
echo ""
echo "下一步: 重启 Claude Code 或运行 source ~/.zshrc"
echo ""
