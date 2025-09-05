# 🚀 Word修订系统快速部署指南

## 30秒快速开始

### 1. 准备环境
```bash
# 创建虚拟环境
python -m venv word_revision_env
source word_revision_env/bin/activate  # Linux/macOS
# 或
word_revision_env\Scripts\activate     # Windows

# 安装依赖
pip install python-docx lxml
```

### 2. 最简单使用
```python
# simple_demo.py
from src.word_processors.real_word_revisions import RealWordRevisionProcessor

# 示例审核数据
sample_issues = [
    {
        "global_node_index": 1,
        "paragraph_index": 0,
        "original_text": "原始问题文本",
        "suggested_revision": "建议修正后的文本", 
        "description": "发现语法错误",
        "suggestion": "建议修正语法",
        "standards_level": "L3",
        "dimension": "语言质量",
        "severity": "中",
        "confidence": 0.85
    }
]

# 处理文档
with RealWordRevisionProcessor() as processor:
    result = processor.process_document(
        doc_path="test.docx",
        review_issues=sample_issues,
        output_path="test_annotated.docx"
    )
    print(f"✅ 成功应用 {result.applied_changes} 个修订！")
```

### 3. 立即验证
```bash
# 运行演示
python demos/demo_cross_platform_revision.py

# 检查输出文档
# 在Word中打开生成的文档 → 审阅 → 所有标记
```

## 🎯 三种使用方式

### 方式1: 直接调用API
```python
from src.word_processors.real_word_revisions import RealWordRevisionProcessor

processor = RealWordRevisionProcessor(enable_comments=True, enable_revisions=True)
result = processor.process_document(doc_path, review_issues, output_path)
```

### 方式2: 命令行工具
```bash
python tests/quick_annotate.py "document.docx" --annotate
```

### 方式3: 集成到现有系统
```python
# 在你的项目中
import sys
sys.path.append('word_revision_backup/src')

from word_processors.real_word_revisions import RealWordRevisionProcessor
# 后续代码...
```

## 📝 数据格式要求

最小必需字段：
```json
{
    "paragraph_index": 0,           # 段落索引 (必需)
    "original_text": "原文",        # 原始文本 (必需) 
    "suggested_revision": "修改文本", # 建议修订 (可选)
    "description": "问题描述",       # 问题说明 (推荐)
    "suggestion": "修改建议"         # 修改建议 (推荐)
}
```

完整字段：
```json
{
    "global_node_index": 1,         # 全局节点索引
    "paragraph_index": 0,           # 段落索引
    "original_text": "原文",
    "suggested_revision": "修改文本",
    "description": "问题描述", 
    "suggestion": "修改建议",
    "standards_level": "L1-L6",     # 标准层级
    "dimension": "审核维度",         # 政治合规性/内容准确性等
    "severity": "严重程度",          # 高/中/低
    "confidence": 0.95,             # 置信度 0-1
    "position": {                   # 位置信息(可选)
        "page_number": 1,
        "line_number": 5
    }
}
```

## 🔧 常见问题解决

### 问题1: ImportError: No module named 'docx'
```bash
pip install python-docx
```

### 问题2: 生成的Word文档没有修订标记
检查Word设置：审阅 → 修订 → 所有标记

### 问题3: 文本匹配失败
系统支持模糊匹配，会自动处理文本差异

### 问题4: 大文档处理慢
```python
# 分批处理
issues_batches = [issues[i:i+100] for i in range(0, len(issues), 100)]
for batch in issues_batches:
    processor.process_document(doc_path, batch, output_path)
```

## 📊 验证效果

生成的Word文档在Microsoft Word中会显示：
- ✅ **删除线** - 被删除的原始文本
- ✅ **下划线** - 新插入的修订文本  
- ✅ **批注气泡** - 详细的问题说明和建议
- ✅ **修订历史** - 完整的修订追踪记录

## 🎉 部署完成

现在你已经拥有一个完整的企业级Word修订追踪和批注系统！

**支持的功能**:
- 真正的Word修订追踪
- 智能批注优化 (减少44%工作量)
- 跨平台兼容 (Windows/macOS/Linux)
- 批量处理 (1000+修订)
- 精确位置定位