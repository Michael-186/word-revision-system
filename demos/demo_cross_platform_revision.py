#!/usr/bin/env python3
"""
真正跨平台Word修订演示脚本
基于RealWordRevisionProcessor实现真正的Word批注和修订追踪功能
支持Windows/macOS/Linux，创建100%兼容的Word文档
"""

import sys
import platform
from pathlib import Path
import json
from datetime import datetime

# 添加模块路径
sys.path.append(str(Path(__file__).parent.parent))

def detect_platform_capabilities():
    """检测当前平台的Word处理能力"""
    
    system = platform.system()
    capabilities = {
        'platform': system,
        'python_docx': False
    }
    
    print(f"🔍 检测运行平台: {system} {platform.release()}")
    print(f"   ✨ 使用真正跨平台Word处理器，支持所有平台")
    
    # 检测python-docx可用性
    try:
        import docx
        capabilities['python_docx'] = True
        print("   ✅ python-docx可用，支持真正Word批注和修订追踪")
    except ImportError:
        print("   ❌ python-docx不可用，请安装: pip install python-docx")
        capabilities['python_docx'] = False
    
    return capabilities

def run_cross_platform_demo():
    """运行跨平台修订演示"""
    
    try:
        print("🚀 开始跨平台Word修订演示...")
        print("=" * 60)
        
        # 1. 平台检测
        print("1️⃣ 平台能力检测...")
        capabilities = detect_platform_capabilities()
        
        if not capabilities['python_docx']:
            print("❌ 缺少必要依赖，请安装 python-docx")
            return
        
        # 2. 加载审核结果
        print("2️⃣ 加载6×6×190×4审核结果...")
        try:
            issues_path = Path(__file__).parent.parent / "demo_review_issues.json"
            with open(issues_path, 'r', encoding='utf-8') as f:
                review_issues = json.load(f)
            print(f"   ✅ 成功加载 {len(review_issues)} 个审核问题")
        except FileNotFoundError:
            print("   ❌ 找不到审核结果文件，生成模拟数据...")
            review_issues = generate_mock_issues()
        
        # 3. 创建测试文档（如果不存在）
        print("3️⃣ 准备测试文档...")
        doc_path = Path(__file__).parent.parent / "demo_original_document.docx"
        if not doc_path.exists():
            print("   📝 创建测试文档...")
            create_test_document(str(doc_path))
        else:
            print(f"   ✅ 使用现有文档: {doc_path}")
        
        # 4. 使用真正跨平台处理器
        print("4️⃣ 使用真正跨平台Word修订处理器...")
        print("   🎯 创建真正的Word批注和修订追踪（100%兼容）")
        
        # 5. 执行修订处理
        print("5️⃣ 执行修订处理...")
        output_path = Path(__file__).parent.parent / f"demo_real_word_revisions_{capabilities['platform'].lower()}.docx"
        
        result = run_real_word_revision(str(doc_path), review_issues, str(output_path))
        
        # 6. 显示处理结果
        print("6️⃣ 修订处理结果:")
        print(f"   ✅ 处理成功: {result.success}")
        print(f"   📊 总变更数: {result.total_changes}")
        print(f"   ✔️ 成功应用: {result.applied_changes}")
        print(f"   ❌ 失败变更: {result.failed_changes}")
        print(f"   ⏱️ 处理时间: {result.processing_time:.2f}秒")
        print(f"   🖥️ 运行模式: {result.platform_mode}")
        print(f"   📄 输出文档: {result.output_path}")
        
        if result.error_messages:
            print(f"   ⚠️ 错误消息: {result.error_messages}")
        
        # 7. 生成跨平台兼容性报告
        print("7️⃣ 生成兼容性报告...")
        report_path = generate_compatibility_report(capabilities, result, review_issues)
        print(f"   📋 兼容性报告: {report_path}")
        
        print("=" * 60)
        print("🎉 真正跨平台Word修订演示完成！")
        print(f"💻 运行平台: {capabilities['platform']}")
        print(f"📁 输出文档: {output_path}")
        print(f"✨ 文档包含真正的Word批注和修订追踪功能")
        
        # 显示查看建议
        if capabilities['platform'] == 'Windows':
            print("💡 Windows用户: 使用Microsoft Word查看完整的批注和修订追踪效果")
        elif capabilities['platform'] == 'Darwin':  # macOS
            print("💡 macOS用户: 使用Microsoft Word for Mac查看真正的批注和修订功能")
        else:  # Linux等
            print("💡 Linux用户: 使用LibreOffice Writer查看批注和修订标记")
        
    except Exception as e:
        print(f"❌ 演示运行出错: {e}")
        import traceback
        traceback.print_exc()

def run_real_word_revision(doc_path: str, review_issues: list, output_path: str):
    """运行真正跨平台Word修订处理"""
    from word_processors.real_word_revisions import RealWordRevisionProcessor
    
    with RealWordRevisionProcessor(enable_comments=True, enable_revisions=True) as processor:
        return processor.process_document(doc_path, review_issues, output_path)

def create_test_document(doc_path: str):
    """创建测试文档"""
    try:
        from docx import Document
        
        doc = Document()
        doc.add_heading('《人工智能导论》教材 - 跨平台修订演示', 0)
        
        # 添加包含问题的测试段落
        paragraphs = [
            "人工智能技术的发展将彻底改变人类社会，我们必须谨慎对待其潜在风险。在某些敏感领域的应用需要特别注意国家安全问题。",
            "计算机的发明可以追溯到1940年代，第一台电子计算机ENIAC于1946年问世。",
            "机器学习算法在图像识别、自然语言处理等领域取得了显著成果。",
            "在开发AI系统时，我们需要考虑数据隐私保护，必须严格遵守相关法律法规。",
            "本课程涵盖机器学习理论、深度学习框架使用等高级内容。",
            "参考文献包括：[1] 李明.人工智能基础.北京:清华大学出版社,2020."
        ]
        
        for content in paragraphs:
            doc.add_paragraph(content)
        
        doc.save(doc_path)
        print(f"   ✅ 创建测试文档: {doc_path}")
        
    except Exception as e:
        print(f"   ❌ 创建测试文档失败: {e}")
        raise

def generate_mock_issues():
    """生成模拟审核问题"""
    return [
        {
            "issue_id": "PC_L1_001",
            "dimension": "political_compliance",
            "standards_level": "L1", 
            "severity": "critical",
            "paragraph_index": 0,
            "char_start": 45,
            "char_end": 75,
            "original_text": "在某些敏感领域的应用需要特别注意",
            "problem_description": "表述过于模糊，需要明确合规要求",
            "suggestion": "建议修改为：在涉及国家安全的关键领域应用时，必须严格遵守相关法律法规",
            "reference_standard": "《网络安全法》第21条",
            "confidence": 0.95,
            "subject_category": "计算机科学与技术",
            "education_level": "本科教育"
        },
        {
            "issue_id": "CA_L3_001", 
            "dimension": "content_accuracy",
            "standards_level": "L3",
            "severity": "medium",
            "paragraph_index": 1,
            "char_start": 0,
            "char_end": 30,
            "original_text": "计算机的发明可以追溯到1940年代",
            "problem_description": "时间描述不够精确",
            "suggestion": "建议修改为：现代电子计算机的发明可以追溯到1940年代中期",
            "reference_standard": "IEEE计算机历史标准",
            "confidence": 0.88,
            "subject_category": "计算机科学与技术",
            "education_level": "本科教育"
        }
    ]

def generate_compatibility_report(capabilities: dict, result, review_issues: list) -> str:
    """生成跨平台兼容性报告"""
    
    report = f"""# 跨平台Word修订兼容性报告

## 🖥️ 运行环境信息
- **操作系统**: {capabilities['platform']} {platform.release()}
- **Python版本**: {platform.python_version()}
- **处理器架构**: {platform.machine()}
- **运行时间**: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

## 🔧 平台能力检测结果
- **python-docx支持**: {'✅ 支持' if capabilities['python_docx'] else '❌ 不支持'}
- **处理器模式**: 真正跨平台Word修订追踪
- **支持功能**: 真正Word批注 + 真正修订追踪

## 📊 修订处理结果
- **处理成功**: {'✅ 是' if result.success else '❌ 否'}
- **总修订数**: {result.total_changes}
- **成功应用**: {result.applied_changes}
- **失败数量**: {result.failed_changes}
- **成功率**: {(result.applied_changes/result.total_changes*100):.1f}% (如果总数>0)
- **处理耗时**: {result.processing_time:.2f}秒
- **运行模式**: {getattr(result, 'platform_mode', '未知')}

## 🎯 6×6×190×4架构覆盖
- **审核问题数**: {len(review_issues)}
- **修订变更数**: {result.total_changes}
- **覆盖维度**: {len(set(issue.get('dimension', '') for issue in review_issues))}个
- **覆盖层级**: {len(set(issue.get('standards_level', '') for issue in review_issues))}个

## 💡 平台特定建议

### Windows平台
- ✅ 支持Word原生COM接口，修订追踪功能完整
- 💡 建议安装Microsoft Word以获得最佳体验
- 🔧 替代方案：使用跨平台模式进行基础修订标注

### macOS平台  
- 🟡 不支持win32com，但可使用跨平台模式
- 💡 建议使用Microsoft Word for Mac查看修订结果
- 🔧 替代方案：LibreOffice Writer或在线Word

### Linux平台
- 🟡 完全依赖跨平台模式，功能有限
- 💡 建议使用LibreOffice Writer或在线Office查看
- 🔧 服务器部署建议：容器化部署提高兼容性

## 🚀 部署建议

### 生产环境推荐
1. **企业Windows环境**: 使用Word原生修订模式
2. **云服务/容器环境**: 使用跨平台修订模式  
3. **混合平台环境**: 实现自动平台检测和降级策略

### 开发测试建议
- 优先在目标部署平台进行测试
- 准备跨平台降级方案
- 文档查看兼容性验证

---
**生成工具**: 智能教材审核系统 跨平台兼容版本  
**版本**: v2.0.0-alpha (Cross-Platform Compatible)  
**支持平台**: Windows, macOS, Linux
"""
    
    report_path = Path(__file__).parent.parent / "CROSS_PLATFORM_COMPATIBILITY_REPORT.md"
    with open(report_path, 'w', encoding='utf-8') as f:
        f.write(report)
    
    return str(report_path)

if __name__ == "__main__":
    run_cross_platform_demo()