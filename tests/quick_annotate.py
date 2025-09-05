#!/usr/bin/env python3
"""
快速标注脚本 - 直接在Word文档上标注问题
最简单的使用方式
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent / "src"))

def quick_annotate(doc_path: str):
    """
    快速标注Word文档
    
    使用最简单的方式在文档上添加批注和高亮
    """
    from word_processors.real_word_revisions import RealWordRevisionProcessor
    from utils.output_manager import OutputManager
    import json
    
    print(f"\n🔍 快速标注文档: {Path(doc_path).name}")
    print("=" * 60)
    
    # 1. 加载审核结果
    output_manager = OutputManager()
    doc_workspace = output_manager.get_document_output_dir(doc_path)
    
    # 尝试加载Stage3和Stage4的结果
    all_issues = []
    
    # 加载Stage3文本审核结果
    stage3_file = doc_workspace / 'stage3_review' / 'review_result.json'
    if stage3_file.exists():
        with open(stage3_file, 'r', encoding='utf-8') as f:
            stage3_data = json.load(f)
            # 优先使用'issues'字段（新格式），再尝试'detailed_issues'（旧格式）
            issues = stage3_data.get('issues', []) or stage3_data.get('detailed_issues', [])
            if isinstance(issues, list):
                all_issues.extend(issues)
            print(f"✅ 加载Stage3结果: {len(issues)} 个问题")
    else:
        print("⚠️  未找到Stage3审核结果")
    
    # 加载Stage4多模态审核结果
    stage4_file = doc_workspace / 'stage4_multimodal' / 'enhanced_review_result.json'
    if stage4_file.exists():
        with open(stage4_file, 'r', encoding='utf-8') as f:
            stage4_data = json.load(f)
            # 优先使用'issues'字段（新格式），再尝试'detailed_issues'（旧格式）
            issues = stage4_data.get('issues', []) or stage4_data.get('detailed_issues', [])
            if isinstance(issues, list):
                all_issues.extend(issues)
            print(f"✅ 加载Stage4结果: {len(issues)} 个问题")
    else:
        print("⚠️  未找到Stage4审核结果")
    
    if not all_issues:
        print("\n❌ 没有找到审核问题，请先运行审核：")
        print(f"   python run_stage3_only.py \"{doc_path}\"")
        print(f"   python run_stage4_only.py \"{doc_path}\"")
        return None
    
    print(f"\n📊 共找到 {len(all_issues)} 个审核问题")
    
    # 2. 转换问题格式
    formatted_issues = []
    for issue in all_issues:
        # 处理嵌套列表问题
        if isinstance(issue, list):
            for sub_issue in issue:
                if isinstance(sub_issue, dict) and sub_issue:
                    formatted_issues.append(format_issue(sub_issue))
        elif isinstance(issue, dict) and issue:
            formatted_issues.append(format_issue(issue))
    
    print(f"📝 准备标注 {len(formatted_issues)} 个问题")
    
    # 3. 生成输出文件名
    input_path = Path(doc_path)
    output_filename = f"{input_path.stem}_快速标注版.docx"
    output_path = doc_workspace / 'stage5_reports' / output_filename
    output_path.parent.mkdir(parents=True, exist_ok=True)
    
    # 4. 应用标注
    print("\n🖊️ 正在标注文档...")
    processor = RealWordRevisionProcessor(
        enable_comments=True,
        enable_revisions=True
    )
    
    result = processor.process_document(
        doc_path=doc_path,
        review_issues=formatted_issues,
        output_path=str(output_path)
    )
    
    if result.success:
        print(f"\n✅ 标注成功！")
        print(f"📁 输出文件: {output_path}")
        print(f"📊 统计信息:")
        print(f"   - 应用修订: {result.applied_changes} 个")
        print(f"   - 应用批注: {result.applied_comments} 个")
        print(f"   - 处理时间: {result.processing_time:.2f} 秒")
        return str(output_path)
    else:
        print(f"\n❌ 标注失败: {result.error_messages}")
        return None

def format_issue(issue: dict) -> dict:
    """格式化问题为标注器所需格式"""
    return {
        'dimension': issue.get('dimension', '未分类'),
        'severity': issue.get('severity', 'medium'),
        'standards_level': issue.get('standards_level', 'L6'),
        'problem_description': issue.get('description', ''),
        'suggestion': issue.get('suggestion', ''),
        'original_text': issue.get('original_text', '') or issue.get('content_preview', ''),
        'confidence': issue.get('confidence', 0.7),
        'paragraph_index': issue.get('paragraph_index', 0),
        'char_start': issue.get('char_start', 0),
        'char_end': issue.get('char_end', 0),
        'issue_type': issue.get('issue_type', 'content_issue'),
        'media_file_path': issue.get('media_file_path', '')
    }

def main():
    """主函数"""
    import argparse
    
    parser = argparse.ArgumentParser(
        description='快速在Word文档上标注审核问题'
    )
    parser.add_argument('document', help='要标注的Word文档路径')
    
    args = parser.parse_args()
    
    # 检查文档
    if not Path(args.document).exists():
        print(f"❌ 文档不存在: {args.document}")
        return 1
    
    # 执行标注
    result = quick_annotate(args.document)
    
    if result:
        print("\n💡 使用提示：")
        print("1. 在Word中打开文档")
        print("2. 点击「审阅」选项卡")
        print("3. 选择「所有标记」查看批注和修订")
        print("4. 批注显示在右侧边栏")
        print("5. 高亮显示问题严重性")
        return 0
    else:
        return 1

if __name__ == "__main__":
    sys.exit(main())