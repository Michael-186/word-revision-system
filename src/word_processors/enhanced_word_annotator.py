"""
增强的Word文档标注器
结合使用批注（如果可用）和可视化标记
"""
import logging
from typing import List, Dict, Any, Optional
from pathlib import Path
from docx import Document
from docx.shared import RGBColor, Pt
from docx.enum.text import WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

logger = logging.getLogger(__name__)

class EnhancedWordAnnotator:
    """增强的Word文档标注器"""
    
    def __init__(self):
        self.document = None
        self.has_comment_support = False
        self.comments_added = 0
        self.highlights_added = 0
        self.inline_notes_added = 0
        
        # 严重性颜色映射
        self.severity_colors = {
            'critical': WD_COLOR_INDEX.RED,
            'high': WD_COLOR_INDEX.PINK,
            'medium': WD_COLOR_INDEX.YELLOW,
            'low': WD_COLOR_INDEX.GREEN,
            'info': WD_COLOR_INDEX.GRAY_25
        }
        
        self.severity_rgb = {
            'critical': RGBColor(255, 0, 0),
            'high': RGBColor(255, 102, 0),
            'medium': RGBColor(255, 204, 0),
            'low': RGBColor(0, 204, 0),
            'info': RGBColor(128, 128, 128)
        }
    
    def annotate_document(self, doc_path: str, issues: List[Dict[str, Any]], 
                         output_path: str) -> Dict[str, Any]:
        """
        标注文档
        
        使用多种标注方式：
        1. 批注（如果支持）
        2. 高亮
        3. 内联标记
        """
        try:
            # 打开文档
            self.document = Document(doc_path)
            
            # 检查是否支持批注
            self._check_comment_support()
            
            # 按段落索引组织问题
            issues_by_para = self._organize_issues_by_paragraph(issues)
            
            # 标注每个段落
            for para_index, para_issues in issues_by_para.items():
                self._annotate_paragraph(para_index, para_issues)
            
            # 在文档开头添加摘要
            self._add_annotation_summary(issues)
            
            # 保存文档
            self.document.save(output_path)
            
            return {
                'success': True,
                'output_path': output_path,
                'comments_added': self.comments_added,
                'highlights_added': self.highlights_added,
                'inline_notes_added': self.inline_notes_added,
                'total_issues': len(issues)
            }
            
        except Exception as e:
            logger.error(f"文档标注失败: {e}")
            return {
                'success': False,
                'error': str(e)
            }
    
    def _check_comment_support(self):
        """检查是否支持批注功能"""
        self.has_comment_support = hasattr(self.document, 'add_comment')
        if self.has_comment_support:
            logger.info("✅ 文档支持add_comment方法")
        else:
            logger.info("⚠️ 文档不支持add_comment方法，将使用替代方案")
    
    def _organize_issues_by_paragraph(self, issues: List[Dict[str, Any]]) -> Dict[int, List]:
        """按段落索引组织问题"""
        organized = {}
        for issue in issues:
            para_index = issue.get('paragraph_index', 0)
            if para_index not in organized:
                organized[para_index] = []
            organized[para_index].append(issue)
        return organized
    
    def _annotate_paragraph(self, para_index: int, issues: List[Dict[str, Any]]):
        """标注单个段落"""
        if para_index >= len(self.document.paragraphs):
            logger.warning(f"段落索引超出范围: {para_index}")
            return
        
        paragraph = self.document.paragraphs[para_index]
        
        # 1. 尝试添加批注
        if self.has_comment_support:
            for issue in issues:
                if self._add_comment_to_paragraph(paragraph, issue):
                    self.comments_added += 1
        
        # 2. 添加高亮（根据最严重的问题）
        most_severe = self._get_most_severe_issue(issues)
        if self._highlight_paragraph(paragraph, most_severe):
            self.highlights_added += 1
        
        # 3. 添加内联标记（如果没有批注支持或批注失败）
        if not self.has_comment_support or self.comments_added == 0:
            for issue in issues:
                if self._add_inline_note(paragraph, issue):
                    self.inline_notes_added += 1
    
    def _add_comment_to_paragraph(self, paragraph, issue: Dict) -> bool:
        """尝试添加批注"""
        try:
            if not paragraph.runs:
                # 如果段落没有runs，创建一个
                paragraph.add_run(paragraph.text or " ")
            
            comment_text = self._format_comment_text(issue)
            
            # 使用add_comment方法（如果可用）
            comment = self.document.add_comment(
                runs=paragraph.runs,
                text=comment_text,
                author='智能审核系统',
                initials='AI'
            )
            
            logger.debug(f"成功添加批注到段落")
            return True
            
        except Exception as e:
            logger.debug(f"添加批注失败: {e}")
            return False
    
    def _highlight_paragraph(self, paragraph, issue: Dict) -> bool:
        """高亮段落"""
        try:
            severity = issue.get('severity', 'medium')
            color = self.severity_colors.get(severity, WD_COLOR_INDEX.YELLOW)
            
            # 高亮所有runs
            highlighted = False
            for run in paragraph.runs:
                run.font.highlight_color = color
                highlighted = True
            
            # 如果段落没有runs但有文本，创建一个run并高亮
            if not highlighted and paragraph.text:
                new_run = paragraph.add_run(paragraph.text)
                paragraph.text = ""  # 清除原文本
                new_run.font.highlight_color = color
                highlighted = True
            
            return highlighted
            
        except Exception as e:
            logger.debug(f"高亮段落失败: {e}")
            return False
    
    def _add_inline_note(self, paragraph, issue: Dict) -> bool:
        """添加内联标记"""
        try:
            severity = issue.get('severity', 'medium')
            dimension = issue.get('dimension', '未分类')
            description = issue.get('problem_description', issue.get('description', ''))
            
            # 构建内联标记文本
            note_text = f" 【{self._get_severity_chinese(severity)} - {dimension}】{description[:50]}"
            if len(description) > 50:
                note_text += "..."
            
            # 添加带颜色的run
            note_run = paragraph.add_run(note_text)
            note_run.font.color.rgb = self.severity_rgb.get(severity, RGBColor(128, 128, 128))
            note_run.font.size = Pt(9)
            note_run.font.italic = True
            
            # 可选：添加上标效果
            note_run.font.superscript = True
            
            return True
            
        except Exception as e:
            logger.debug(f"添加内联标记失败: {e}")
            return False
    
    def _format_comment_text(self, issue: Dict) -> str:
        """格式化批注文本"""
        severity = self._get_severity_chinese(issue.get('severity', 'medium'))
        dimension = issue.get('dimension', '未分类')
        description = issue.get('problem_description', issue.get('description', ''))
        suggestion = issue.get('suggestion', '')
        confidence = issue.get('confidence', 0)
        
        comment = f"【{severity}】{dimension}\n"
        comment += f"问题：{description}\n"
        if suggestion:
            comment += f"建议：{suggestion}\n"
        comment += f"置信度：{confidence:.1%}"
        
        return comment
    
    def _get_most_severe_issue(self, issues: List[Dict]) -> Dict:
        """获取最严重的问题"""
        severity_order = ['critical', 'high', 'medium', 'low', 'info']
        sorted_issues = sorted(issues, 
                             key=lambda x: severity_order.index(x.get('severity', 'medium')))
        return sorted_issues[0] if sorted_issues else {'severity': 'medium'}
    
    def _get_severity_chinese(self, severity: str) -> str:
        """严重性中文映射"""
        mapping = {
            'critical': '严重',
            'high': '重要',
            'medium': '一般',
            'low': '轻微',
            'info': '提示'
        }
        return mapping.get(severity.lower(), severity)
    
    def _add_annotation_summary(self, issues: List[Dict[str, Any]]):
        """在文档开头添加标注摘要"""
        try:
            # 创建摘要段落
            first_para = self.document.paragraphs[0]
            
            # 插入标题
            title = first_para.insert_paragraph_before("📋 智能审核标注摘要")
            title.style = 'Heading 1'
            
            # 添加统计信息
            summary = first_para.insert_paragraph_before(
                f"共发现 {len(issues)} 个问题"
            )
            
            # 统计严重性分布
            severity_count = {}
            for issue in issues:
                sev = issue.get('severity', 'unknown')
                severity_count[sev] = severity_count.get(sev, 0) + 1
            
            for severity, count in severity_count.items():
                para = first_para.insert_paragraph_before(
                    f"  • {self._get_severity_chinese(severity)}：{count} 个"
                )
                # 设置颜色
                if para.runs:
                    para.runs[0].font.color.rgb = self.severity_rgb.get(
                        severity, RGBColor(0, 0, 0)
                    )
            
            # 添加标注说明
            first_para.insert_paragraph_before("\n标注方式说明：")
            
            if self.has_comment_support:
                first_para.insert_paragraph_before("  ✅ 批注：显示在右侧边栏")
            
            first_para.insert_paragraph_before("  ✅ 高亮：根据问题严重性着色")
            first_para.insert_paragraph_before("  ✅ 内联标记：显示在文本中")
            
            # 添加分隔线
            first_para.insert_paragraph_before("─" * 50)
            
        except Exception as e:
            logger.debug(f"添加摘要失败: {e}")


def test_enhanced_annotator():
    """测试增强标注器"""
    from docx import Document
    
    # 创建测试文档
    doc = Document()
    doc.add_heading('测试文档', 0)
    doc.add_paragraph('这是第一段，有一个错误。')
    doc.add_paragraph('这是第二段，也有问题。')
    doc.add_paragraph('这是第三段，内容正常。')
    doc.save('test_doc.docx')
    
    # 创建测试问题
    issues = [
        {
            'paragraph_index': 1,
            'severity': 'high',
            'dimension': '内容准确性',
            'description': '事实错误',
            'suggestion': '请核实数据',
            'confidence': 0.95
        },
        {
            'paragraph_index': 2,
            'severity': 'medium',
            'dimension': '语言质量',
            'description': '语法错误',
            'suggestion': '修改语法',
            'confidence': 0.85
        }
    ]
    
    # 测试标注
    annotator = EnhancedWordAnnotator()
    result = annotator.annotate_document('test_doc.docx', issues, 'test_annotated.docx')
    
    print(f"标注结果: {result}")


if __name__ == "__main__":
    test_enhanced_annotator()