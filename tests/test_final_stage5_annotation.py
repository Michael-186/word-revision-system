#!/usr/bin/env python3
"""
Stage5 标注功能最终集成测试
测试文本和图片问题的完整标注流程
"""
import sys
from pathlib import Path

# 添加src路径
sys.path.insert(0, str(Path(__file__).parent / "src"))

def create_comprehensive_test_document():
    """创建包含文本和图片内容的综合测试文档"""
    from docx import Document
    
    doc = Document()
    doc.add_heading('智能教材审核测试文档', 0)
    
    # 第一部分：算法内容
    doc.add_heading('第一章 算法基础', 1)
    doc.add_paragraph('算法是计算机科学的核心，本章介绍基本的排序和搜索算法。')
    doc.add_paragraph('快速排序的时间复杂度总是O(nlogn)，是最高效的排序算法。')
    doc.add_paragraph('二分搜索需要数组是有序的，时间复杂度为O(logn)。')
    
    # 第二部分：数据结构
    doc.add_heading('第二章 数据结构', 1)
    doc.add_paragraph('堆栈是一种后进先出的数据结构，在函数调用中广泛使用。')
    doc.add_paragraph('队列是先进先出的数据结构，适合任务调度。')
    doc.add_paragraph('算法实现的效率很大程度上取决于数据结构的选择。')
    
    # 第三部分：图表内容
    doc.add_heading('第三章 系统设计', 1)
    doc.add_paragraph('图3-1 系统架构图展示了系统的主要组件及其关系。')
    doc.add_paragraph('如下图所示，数据流从客户端经过网关到达服务器。')
    doc.add_paragraph('Figure 2-3 显示的增长率为15%，这反映了系统性能的提升。')
    
    # 第四部分：多媒体内容
    doc.add_heading('第四章 实验结果', 1)
    doc.add_paragraph('实验结果见图4-1，性能提升明显。')
    doc.add_paragraph('文档中的图片189（已提取: docx_image_189.png）显示了详细数据。')
    doc.add_paragraph('表4-2 汇总了所有实验数据。')
    
    doc_path = Path("comprehensive_test.docx")
    doc.save(doc_path)
    print(f"✅ 创建综合测试文档: {doc_path}")
    return str(doc_path)

def create_comprehensive_issues():
    """创建包含各种类型的审核问题"""
    return [
        # 文本问题
        {
            'dimension': 'content_accuracy',
            'severity': 'high',
            'standards_level': 'L4',
            'problem_description': '算法时间复杂度描述不准确',
            'suggestion': '建议修改为：快速排序的平均时间复杂度是O(nlogn)，最坏情况下是O(n²)',
            'original_text': '快速排序的时间复杂度总是O(nlogn)',
            'confidence': 0.95,
            'paragraph_index': 3,
            'issue_type': 'content_issue'
        },
        {
            'dimension': 'language_quality',
            'severity': 'medium',
            'standards_level': 'L5',
            'problem_description': '专业术语使用不规范',
            'suggestion': '建议使用"栈"而非"堆栈"，"堆"和"栈"是两种不同的数据结构',
            'original_text': '堆栈是一种后进先出的数据结构',
            'confidence': 0.88,
            'paragraph_index': 6,
            'issue_type': 'text_issue'
        },
        {
            'dimension': 'content_accuracy',
            'severity': 'low',
            'standards_level': 'L6',
            'problem_description': '语法错误',
            'suggestion': '建议修改为：算法实现的效率',
            'original_text': '算法实现的效率',
            'confidence': 0.75,
            'paragraph_index': 8,
            'issue_type': 'grammar_issue'
        },
        
        # 图片问题
        {
            'dimension': 'multimodal_consistency',
            'severity': 'critical',
            'standards_level': 'L3',
            'problem_description': '图表编号不一致',
            'suggestion': '统一使用"图3-1"或"Figure 3-1"格式',
            'original_text': '图3-1 系统架构图',
            'confidence': 0.92,
            'paragraph_index': 10,
            'issue_type': 'image_issue',
            'media_file_path': 'extracted_media/image_1.png'
        },
        {
            'dimension': 'multimodal_consistency',
            'severity': 'high',
            'standards_level': 'L4',
            'problem_description': '图表数据与正文描述不一致',
            'suggestion': '请核实并修正增长率数据',
            'original_text': 'Figure 2-3 显示的增长率为15%',
            'confidence': 0.89,
            'paragraph_index': 12,
            'issue_type': 'figure_issue'
        },
        {
            'dimension': 'content_quality',
            'severity': 'medium',
            'standards_level': 'L5',
            'problem_description': '图片引用格式不规范',
            'suggestion': '使用规范的图片引用格式',
            'original_text': '文档中的图片189（已提取: docx_image_189.png）',
            'confidence': 0.85,
            'paragraph_index': 15,
            'issue_type': 'multimodal_issue',
            'media_file_path': 'extracted_media/docx_image_189.png'
        }
    ]

def test_complete_annotation():
    """测试完整的标注流程"""
    print("\n" + "="*70)
    print("Stage5 完整标注功能测试")
    print("="*70)
    
    # 创建测试文档
    doc_path = create_comprehensive_test_document()
    
    # 创建测试问题
    all_issues = create_comprehensive_issues()
    
    # 分析问题分布
    text_issues = []
    image_issues = []
    
    for issue in all_issues:
        issue_type = issue.get('issue_type', '').lower()
        if any(keyword in issue_type for keyword in ['image', 'figure', 'multimodal']):
            image_issues.append(issue)
        else:
            text_issues.append(issue)
    
    print(f"\n📊 问题分布:")
    print(f"  文本问题: {len(text_issues)} 个")
    print(f"  图片问题: {len(image_issues)} 个")
    print(f"  总计: {len(all_issues)} 个")
    
    # 测试不同的标注方式
    print("\n🔧 测试三种标注方式:")
    
    # 1. 使用RealWordRevisionProcessor处理所有问题
    print("\n1️⃣ 使用RealWordRevisionProcessor:")
    from word_processors.real_word_revisions import RealWordRevisionProcessor
    
    processor = RealWordRevisionProcessor(enable_comments=True, enable_revisions=True)
    result1 = processor.process_document(
        doc_path=doc_path,
        review_issues=all_issues,
        output_path="test_real_revision.docx"
    )
    
    if result1.success:
        print(f"  ✅ 成功: {result1.applied_changes} 个修订, {result1.applied_comments} 个批注")
    else:
        print(f"  ❌ 失败: {result1.error_messages}")
    
    # 2. 使用EnhancedWordAnnotator
    print("\n2️⃣ 使用EnhancedWordAnnotator:")
    from word_processors.enhanced_word_annotator import EnhancedWordAnnotator
    
    annotator = EnhancedWordAnnotator()
    result2 = annotator.annotate_document(
        doc_path=doc_path,
        issues=all_issues,
        output_path="test_enhanced_annotation.docx"
    )
    
    if result2['success']:
        print(f"  ✅ 成功: {result2['comments_added']} 个批注, "
              f"{result2['highlights_added']} 个高亮, "
              f"{result2['inline_notes_added']} 个内联标记")
    else:
        print(f"  ❌ 失败: {result2['error']}")
    
    # 3. 使用ImageIssueAnnotator处理图片问题
    print("\n3️⃣ 使用ImageIssueAnnotator (仅图片问题):")
    from stage5_result_output.image_annotator import ImageIssueAnnotator
    
    image_annotator = ImageIssueAnnotator()
    success = image_annotator.annotate_image_issues(
        doc_path=doc_path,
        image_issues=image_issues,
        output_path="test_image_annotation.docx"
    )
    
    if success:
        print(f"  ✅ 成功标注 {len(image_issues)} 个图片问题")
    else:
        print(f"  ❌ 标注失败")
    
    # 生成图片问题报告
    report_success = image_annotator.create_image_annotation_report(
        image_issues=image_issues,
        output_path="test_image_report.docx"
    )
    
    if report_success:
        print(f"  ✅ 图片问题报告生成成功")
    
    # 检查输出文件
    print("\n📁 生成的文件:")
    for file_path in ["test_real_revision.docx", "test_enhanced_annotation.docx", 
                      "test_image_annotation.docx", "test_image_report.txt"]:
        if Path(file_path).exists():
            size = Path(file_path).stat().st_size
            print(f"  - {file_path} ({size:,} 字节)")
    
    print("\n✨ 测试完成！")
    print("\n💡 建议:")
    print("1. 在Microsoft Word中打开文档查看标注效果")
    print("2. 检查批注是否显示在右侧边栏")
    print("3. 验证高亮颜色是否正确")
    print("4. 确认内联标记是否清晰可见")

if __name__ == "__main__":
    test_complete_annotation()