"""
PowerPoint Generator module for creating presentations from markdown content.

This module provides the PPTGenerator class which handles:
- Template-based slide generation with intelligent layout selection
- Automatic slide type detection (title, toc, section, content, closing)
- Proper font sizing and content formatting
- Table formatting with academic style
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.dml.color import RGBColor
from typing import Dict, List, Tuple, Optional
from lxml import etree
import re
import zipfile
import logging

logger = logging.getLogger(__name__)


class PPTGenerator:
    """Generate PowerPoint presentations from markdown content."""
    
    # Keywords for detecting slide types
    TITLE_KEYWORDS = []  # First slide is always title
    TOC_KEYWORDS = ['contents', 'outline', 'agenda']
    SECTION_KEYWORDS = ['section', 'part']
    CLOSING_KEYWORDS = ['summary', 'thank', 'gracias']
    
    def __init__(self, template_path: str = None):
        self.template_path = template_path or "templates/modern_template.pptx"
        logger.info("Loading template: %s", self.template_path)
        self.prs = Presentation(self.template_path)
        
        # Extract theme from template slides before clearing them
        self.theme = self._extract_theme_from_slides()
        logger.info("Extracted theme: %s", {k: str(v) for k, v in self.theme.items()})
        self.footer_text = self._extract_footer_text()
        logger.info("Footer text: %r", self.footer_text)
        
        # Remove any existing slides from template (keep only layouts)
        self._clear_existing_slides()
        
        self.slide_layouts = self._get_layouts_by_name()
        logger.info("Mapped layouts: %s", [k for k in self.slide_layouts if k in ('title','toc','section','content','closing')])
        self.slide_index = 0  # Track slide position
    
    @staticmethod
    def _safe_rgb(color_obj):
        """Safely extract RGB from a color object, returning None for theme/inherited colors."""
        try:
            return color_obj.rgb
        except Exception:
            return None

    def _extract_theme_from_slides(self) -> Dict:
        """Extract theme colors and font from template slides, falling back to XML theme."""
        theme = {
            'background': None,
            'section_bg': None,
            'primary': None,
            'text': None,
            'accent': None,
            'secondary': None,
            'font': None,
        }
        
        slides = list(self.prs.slides)
        
        # --- Try extracting from slide shapes (works for tool-generated templates) ---
        if slides:
            if len(slides) > 0:
                s = slides[0]
                try:
                    theme['background'] = self._safe_rgb(s.background.fill.fore_color)
                except Exception:
                    pass
                for shape in s.shapes:
                    if shape.has_text_frame:
                        for para in shape.text_frame.paragraphs:
                            for run in para.runs:
                                rgb = self._safe_rgb(run.font.color)
                                if rgb is not None:
                                    if theme['primary'] is None:
                                        theme['primary'] = rgb
                                    elif theme['accent'] is None:
                                        theme['accent'] = rgb
                                if run.font.name and theme['font'] is None:
                                    theme['font'] = run.font.name

            if len(slides) > 1:
                s = slides[1]
                try:
                    theme['section_bg'] = self._safe_rgb(s.background.fill.fore_color)
                except Exception:
                    pass

            if len(slides) > 2:
                s = slides[2]
                for shape in s.shapes:
                    if shape.has_text_frame:
                        for para in shape.text_frame.paragraphs:
                            for run in para.runs:
                                rgb = self._safe_rgb(run.font.color)
                                if rgb is not None and rgb != theme.get('primary'):
                                    theme['text'] = rgb
                                    break
                        if theme['text']:
                            break
                    if not shape.has_text_frame:
                        try:
                            theme['secondary'] = self._safe_rgb(shape.fill.fore_color)
                        except Exception:
                            pass

        # --- Fallback: extract from PPTX theme XML (for corporate templates with inherited colors) ---
        if not theme['primary'] or not theme['font']:
            xml_theme = self._extract_theme_from_xml()
            for key, val in xml_theme.items():
                if theme[key] is None and val is not None:
                    theme[key] = val

        return theme

    def _extract_theme_from_xml(self) -> Dict:
        """Extract theme colors and fonts from the PPTX theme XML."""
        theme = {
            'background': None,
            'section_bg': None,
            'primary': None,
            'text': None,
            'accent': None,
            'secondary': None,
            'font': None,
        }
        ns = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}

        try:
            with zipfile.ZipFile(self.template_path) as z:
                for name in z.namelist():
                    if 'theme' in name.lower() and name.endswith('.xml'):
                        data = z.read(name)
                        root = etree.fromstring(data)

                        # Color scheme
                        cs = root.find('.//a:clrScheme', ns)
                        if cs is not None:
                            color_map = {}
                            for child in cs:
                                tag = child.tag.split('}')[-1]
                                for sub in child:
                                    val = sub.attrib.get('val', sub.attrib.get('lastClr'))
                                    if val and len(val) == 6:
                                        color_map[tag] = RGBColor.from_string(val)
                                        break

                            # Map theme color roles to our theme dict
                            theme['text'] = color_map.get('dk1')
                            theme['background'] = color_map.get('lt1')
                            theme['primary'] = color_map.get('accent1')
                            theme['accent'] = color_map.get('dk2') or color_map.get('lt2')
                            theme['secondary'] = color_map.get('accent2')
                            theme['section_bg'] = color_map.get('accent1')

                        # Font scheme
                        fs = root.find('.//a:fontScheme', ns)
                        if fs is not None:
                            major = fs.find('.//a:majorFont/a:latin', ns)
                            if major is not None:
                                theme['font'] = major.attrib.get('typeface')
                            if not theme['font']:
                                minor = fs.find('.//a:minorFont/a:latin', ns)
                                if minor is not None:
                                    theme['font'] = minor.attrib.get('typeface')

                        break
        except Exception:
            pass

        return theme

    def _extract_footer_text(self) -> str:
        """Extract footer text from existing template slides."""
        for slide in self.prs.slides:
            for shape in slide.shapes:
                try:
                    ph = shape.placeholder_format
                except ValueError:
                    continue
                if ph and ph.type == 15 and shape.has_text_frame:  # FOOTER type
                    text = shape.text_frame.text.strip()
                    if text:
                        return text
        return ""

    def _apply_footer(self, slide):
        """Populate footer and slide number placeholders on a slide."""
        self.slide_index += 1

        # Clone footer/slide-number placeholders from layout if missing on slide
        slide_ph_types = set()
        for shape in slide.placeholders:
            slide_ph_types.add(shape.placeholder_format.type)

        layout = slide.slide_layout
        for layout_shape in layout.placeholders:
            lph_type = layout_shape.placeholder_format.type
            if lph_type in (13, 15) and lph_type not in slide_ph_types:
                # Copy the layout placeholder XML element onto the slide
                import copy
                sp = copy.deepcopy(layout_shape._element)
                slide.shapes._spTree.append(sp)

        # Now populate them
        for shape in slide.placeholders:
            ph_type = shape.placeholder_format.type
            if ph_type == 15 and self.footer_text:  # FOOTER
                tf = shape.text_frame
                tf.clear()
                p = tf.paragraphs[0]
                p.alignment = PP_ALIGN.RIGHT
                run = p.add_run()
                run.text = self.footer_text
                run.font.size = Pt(9)
                if self.theme.get('text'):
                    run.font.color.rgb = self.theme['text']
                if self.theme.get('font'):
                    run.font.name = self.theme['font']
            elif ph_type == 13:  # SLIDE_NUMBER
                tf = shape.text_frame
                tf.clear()
                p = tf.paragraphs[0]
                run = p.add_run()
                run.text = str(self.slide_index)
                run.font.size = Pt(9)
                if self.theme.get('text'):
                    run.font.color.rgb = self.theme['text']
                if self.theme.get('font'):
                    run.font.name = self.theme['font']

    def _clear_existing_slides(self):
        """Remove all existing slides from the presentation, keeping only layouts."""
        # Get list of slide IDs to delete
        slide_ids = [slide.slide_id for slide in self.prs.slides]
        for slide_id in slide_ids:
            # Find the slide by ID and remove it
            rId = self.prs.slides._sldIdLst[0].rId
            self.prs.part.drop_rel(rId)
            del self.prs.slides._sldIdLst[0]
        
        # Font sizes - increased for better readability
        self.font_sizes = {
            'title_main': Pt(44),       # Main title on title page
            'title_subtitle': Pt(28),   # Subtitle on title page
            'section_title': Pt(40),    # Section header title
            'slide_title': Pt(30),      # Regular slide title
            'closing_title': Pt(44),    # Closing/Thank You slide title
            'body': Pt(20),             # Normal body text
            'bullet_l1': Pt(20),        # Level 1 bullets
            'bullet_l2': Pt(20),        # Level 2 bullets  
            'bullet_l3': Pt(20),        # Level 3 bullets
            'toc_item': Pt(26),         # TOC items
            'table_header': Pt(20),     # Table headers
            'table_cell': Pt(18),       # Table cells
        }
        
        # Table styles
        self.table_styles = {
            'academic': {
                'header_bg': RGBColor(69, 69, 69),
                'header_font': RGBColor(255, 255, 255),
                'row_bg_even': RGBColor(242, 242, 242),
                'row_bg_odd': RGBColor(255, 255, 255),
                'cell_font': RGBColor(0, 0, 0),
                'border_color': RGBColor(128, 128, 128),
            }
        }

    def _get_layouts_by_name(self) -> Dict:
        """Get slide layouts by their exact names."""
        layouts = {}
        for layout in self.prs.slide_layouts:
            name = layout.name.lower().strip()
            layouts[name] = layout

            # Map to canonical types — prefer first match, don't overwrite
            if name == 'title slide' or name.startswith('cover'):
                if 'title' not in layouts:
                    layouts['title'] = layout
            elif name == 'agenda' or 'toc' in name or 'table of contents' in name:
                if 'toc' not in layouts:
                    layouts['toc'] = layout
            elif name.startswith('divider') or 'section' in name:
                if 'section' not in layouts:
                    layouts['section'] = layout
            elif name.startswith('thank') or 'closing' in name or 'end' in name:
                if 'closing' not in layouts:
                    layouts['closing'] = layout
            elif name == 'title and content' or 'conclusion' in name:
                layouts['content'] = layout
            elif 'content' in name and 'content' not in layouts and 'caption' not in name and 'picture' not in name:
                layouts['content'] = layout

        return layouts

    def _detect_slide_type(self, title: str, content: str, is_first: bool) -> str:
        """
        Detect the appropriate slide type based on title and content.
        
        Returns: 'title', 'toc', 'section', 'content', or 'closing'
        """
        title_lower = title.lower() if title else ''
        
        # First slide is always title
        if is_first:
            return 'title'
        
        # Check for TOC
        for kw in self.TOC_KEYWORDS:
            if kw in title_lower:
                return 'toc'
        
        # Check for closing/summary
        for kw in self.CLOSING_KEYWORDS:
            if kw in title_lower:
                return 'closing'
        
        # Check for section headers (short title, minimal content)
        content_lines = [l for l in content.split('\n') if l.strip() and not l.startswith('**')]
        if len(content_lines) <= 1 and len(title) < 30:
            # Could be a section header
            for kw in self.SECTION_KEYWORDS:
                if kw in title_lower:
                    return 'section'
        
        # Default to content
        return 'content'

    def _get_layout(self, slide_type: str):
        """Get the appropriate layout for a slide type."""
        # Try exact match first
        if slide_type in self.slide_layouts:
            return self.slide_layouts[slide_type]
        
        # Fallback chain
        fallbacks = {
            'title': ['title', 'content'],
            'toc': ['toc', 'content'],
            'section': ['section', 'title', 'content'],
            'closing': ['closing', 'section', 'content'],
            'content': ['content'],
        }
        
        for fb in fallbacks.get(slide_type, ['content']):
            if fb in self.slide_layouts:
                return self.slide_layouts[fb]
        
        # Last resort: use first layout with content placeholder
        return self.prs.slide_layouts[1]

    def _clean_title(self, raw_title: str) -> str:
        """Clean up title text."""
        # Remove markdown heading markers
        title = raw_title.lstrip('#').strip()
        # Remove leading numbers (e.g., "2. Agenda" -> "Agenda")
        title = re.sub(r'^\d+\.\s*', '', title)
        return title

    def _extract_subtitle(self, lines: List[str], start_idx: int) -> Tuple[str, int]:
        """Extract subtitle, speaker, and date from content lines."""
        subtitle = ""
        self._title_meta = {'speaker': '', 'date': ''}
        new_start = start_idx
        
        for i, line in enumerate(lines[start_idx:], start_idx):
            stripped = line.strip()
            if stripped.startswith('- **Subtitle**'):
                subtitle = stripped.split(':', 1)[-1].strip() if ':' in stripped else ''
                new_start = i + 1
            elif stripped.startswith('- **Date**'):
                self._title_meta['date'] = stripped.split(':', 1)[-1].strip() if ':' in stripped else ''
                new_start = i + 1
            elif stripped.startswith('- **Speaker**'):
                self._title_meta['speaker'] = stripped.split(':', 1)[-1].strip() if ':' in stripped else ''
                new_start = i + 1
            elif stripped and not stripped.startswith('-'):
                break
        
        return subtitle, new_start

    def _format_content_for_type(self, content: str, slide_type: str) -> List[dict]:
        """Format content based on slide type."""
        lines = content.strip().split('\n')
        formatted = []
        
        # Filter out reference sections
        filtered_lines = []
        skip_refs = False
        for line in lines:
            if '**References**' in line or '**Bibliography**' in line:
                skip_refs = True
                continue
            if skip_refs:
                if line.strip() and not line.strip()[0].isdigit():
                    skip_refs = False
                else:
                    continue
            filtered_lines.append(line)
        
        for line in filtered_lines:
            stripped = line.strip()
            if not stripped:
                continue
            
            # Determine item properties
            item = {'text': stripped, 'level': 0, 'is_bullet': False, 'bold': False}
            
            # Handle numbered list (for TOC)
            if slide_type == 'toc' and re.match(r'^\d+\.', stripped):
                item['text'] = stripped
                item['is_bullet'] = False
                item['font_size'] = self.font_sizes['toc_item']
            # Handle bullet points
            elif stripped.startswith('- ') or stripped.startswith('* '):
                indent = len(line) - len(line.lstrip())
                item['text'] = stripped[2:].strip()
                item['level'] = min(indent // 2, 2)
                item['is_bullet'] = True
                item['font_size'] = self.font_sizes[f'bullet_l{item["level"]+1}']
            # Handle bold text markers
            elif stripped.startswith('**') and stripped.endswith('**'):
                item['text'] = stripped.strip('*')
                item['bold'] = True
                item['font_size'] = self.font_sizes['body']
            else:
                item['font_size'] = self.font_sizes['body']
            
            # Clean markdown formatting
            # Keep raw text with ** markers — bold will be handled at render time
            
            if item['text']:
                formatted.append(item)
        
        return formatted

    def _add_formatted_runs(self, paragraph, text: str, font_size, text_color, bold_all: bool = False):
        """Add runs to a paragraph, parsing **bold** markers into bold runs."""
        theme_font = self.theme.get('font')
        
        # Split text by **bold** markers
        parts = re.split(r'(\*\*[^*]+\*\*)', text)
        
        for part in parts:
            if not part:
                continue
            is_bold = part.startswith('**') and part.endswith('**')
            if is_bold:
                part = part[2:-2]  # strip **
            
            run = paragraph.add_run()
            run.text = part
            run.font.size = font_size
            run.font.bold = bold_all or is_bold
            if text_color:
                run.font.color.rgb = text_color
            if theme_font:
                run.font.name = theme_font

    def _apply_content_to_placeholder(self, placeholder, items: List[dict], slide_type: str):
        """Apply formatted content to a placeholder shape."""
        if not placeholder or not items:
            return
        
        tf = placeholder.text_frame
        tf.clear()
        tf.word_wrap = True
        
        text_color = self.theme.get('text') or self.theme.get('primary')
        
        for i, item in enumerate(items):
            if i == 0:
                p = tf.paragraphs[0]
            else:
                p = tf.add_paragraph()
            
            p.level = item.get('level', 0)
                       
            # Set bullet via XML
            if item.get('is_bullet', False):
                pPr = p._p.get_or_add_pPr()
                buNone = pPr.find('{http://schemas.openxmlformats.org/drawingml/2006/main}buNone')
                if buNone is not None:
                    pPr.remove(buNone)
                existing_bu = pPr.find('{http://schemas.openxmlformats.org/drawingml/2006/main}buChar')
                if existing_bu is None:
                    buChar = etree.SubElement(pPr, '{http://schemas.openxmlformats.org/drawingml/2006/main}buChar')
                    buChar.set('char', '\u2022')
                # Set indent/margin per level for proper spacing (EMUs)
                level = item.get('level', 0)
                mar_l = str(457200 + level * 457200)   # 0.5in per level
                indent = str(-228600)                   # 0.25in hanging indent
                pPr.set('marL', mar_l)
                pPr.set('indent', indent)
            
            # Add formatted runs (handles **bold** inline markers)
            self._add_formatted_runs(
                p, item['text'],
                font_size=item.get('font_size', self.font_sizes['body']),
                text_color=text_color,
                bold_all=item.get('bold', False),
            )

    def _apply_theme_to_slide(self, slide, slide_type: str):
        """Apply extracted theme colors to a slide."""
        theme = self.theme
        if not any(theme.values()):
            return
        
        # Set background color
        if slide_type == 'section' and theme.get('section_bg'):
            slide.background.fill.solid()
            slide.background.fill.fore_color.rgb = theme['section_bg']
        elif theme.get('background'):
            slide.background.fill.solid()
            slide.background.fill.fore_color.rgb = theme['background']

    def _remove_unused_placeholders(self, slide, slide_type: str, used_idxs: set = None):
        """Remove extra BODY placeholders that aren't used, to avoid blank text boxes."""
        if used_idxs is None:
            used_idxs = set()
        spTree = slide.shapes._spTree
        to_remove = []
        for shape in slide.placeholders:
            idx = shape.placeholder_format.idx
            ph_type = shape.placeholder_format.type
            # Keep title (idx=0), footer (type 15), slide number (type 13)
            if idx == 0 or ph_type in (15, 13):
                continue
            # Keep placeholders we explicitly used
            if idx in used_idxs:
                continue
            # Remove unused BODY (2) placeholders that appear as blank boxes
            if ph_type == 2 and idx not in used_idxs:
                to_remove.append(shape._element)
        for elem in to_remove:
            spTree.remove(elem)

    def create_slide(self, markdown_content: str, is_first: bool = False):
        """Create a single slide from markdown content."""
        lines = markdown_content.strip().split('\n')
        
        # Find title
        title = None
        content_start = 0
        
        for i, line in enumerate(lines):
            if line.startswith('#'):
                title = self._clean_title(line)
                content_start = i + 1
                break
        
        if not title:
            logger.warning("No title found in slide content, skipping")
            return None
            
        # Get content and detect slide type
        content = '\n'.join(lines[content_start:])
        slide_type = self._detect_slide_type(title, content, is_first)
        
        # Get appropriate layout
        layout = self._get_layout(slide_type)
        logger.info("Slide %d: type=%s layout=%r title=%r", self.slide_index + 1, slide_type, layout.name, title)
        slide = self.prs.slides.add_slide(layout)
        
        # Apply theme background
        self._apply_theme_to_slide(slide, slide_type)
        
        # Track which placeholder indices we use
        used_idxs = set()
        
        # Apply title
        title_color = self.theme.get('primary')
        section_title_color = self.theme.get('background')  # section uses bg color for text
        
        if slide.shapes.title:
            used_idxs.add(slide.shapes.title.placeholder_format.idx)
            slide.shapes.title.text = title
            tf = slide.shapes.title.text_frame
            for para in tf.paragraphs:
                if slide_type == 'title':
                    para.font.size = self.font_sizes['title_main']
                elif slide_type == 'section':
                    para.font.size = self.font_sizes['section_title']
                elif slide_type == 'closing':
                    para.font.size = self.font_sizes['closing_title']
                else:
                    para.font.size = self.font_sizes['slide_title']
                para.font.bold = True
                if slide_type == 'section' and section_title_color:
                    para.font.color.rgb = section_title_color
                elif title_color:
                    para.font.color.rgb = title_color
                if self.theme.get('font'):
                    para.font.name = self.theme['font']
        
        # Handle title slide subtitle
        if slide_type == 'title':
            subtitle, content_start_new = self._extract_subtitle(lines, content_start)
            if subtitle:
                # Find subtitle placeholder (idx=1 for subtitle)
                for shape in slide.placeholders:
                    if shape.placeholder_format.idx == 1:
                        used_idxs.add(1)
                        shape.text = subtitle
                        for para in shape.text_frame.paragraphs:
                            para.font.size = self.font_sizes['title_subtitle']
                            if self.theme.get('accent'):
                                para.font.color.rgb = self.theme['accent']
                            if self.theme.get('font'):
                                para.font.name = self.theme['font']
                        break
            
            # Populate speaker/date into a BODY placeholder (e.g. idx=23 on HPE Cover)
            meta = getattr(self, '_title_meta', {})
            meta_lines = []
            if meta.get('speaker'):
                meta_lines.append(meta['speaker'])
            if meta.get('date'):
                meta_lines.append(meta['date'])
            if meta_lines:
                for shape in slide.placeholders:
                    idx = shape.placeholder_format.idx
                    ph_type = shape.placeholder_format.type
                    if ph_type == 2 and idx not in used_idxs and idx != 0:  # BODY, not already used
                        used_idxs.add(idx)
                        tf = shape.text_frame
                        tf.clear()
                        for j, line in enumerate(meta_lines):
                            p = tf.paragraphs[0] if j == 0 else tf.add_paragraph()
                            p.text = line
                        break

            self._remove_unused_placeholders(slide, slide_type, used_idxs)
            self._apply_footer(slide)
            return slide
        
        # Handle section slide (no body content needed)
        if slide_type == 'section':
            self._remove_unused_placeholders(slide, slide_type, used_idxs)
            self._apply_footer(slide)
            return slide
        
        # Handle closing slide
        if slide_type == 'closing':
            self._remove_unused_placeholders(slide, slide_type, used_idxs)
            self._apply_footer(slide)
            return slide
        
        # Format and apply content for content/toc slides
        formatted_items = self._format_content_for_type(content, slide_type)
        
        # For TOC/Agenda: check if layout has multiple BODY placeholders (e.g. HPE Agenda)
        if slide_type == 'toc':
            body_placeholders = []
            for shape in slide.placeholders:
                idx = shape.placeholder_format.idx
                ph_type = shape.placeholder_format.type
                if idx == 0 or ph_type in (15, 13):  # skip title, footer, slide number
                    continue
                if ph_type == 2:  # BODY type
                    body_placeholders.append((idx, shape))
            
            if len(body_placeholders) > 1 and formatted_items:
                # Distribute items across individual placeholders
                body_placeholders.sort(key=lambda x: x[0])
                for i, (idx, shape) in enumerate(body_placeholders):
                    used_idxs.add(idx)
                    if i < len(formatted_items):
                        shape.text = formatted_items[i]['text']
                    else:
                        shape.text = ""
                self._remove_unused_placeholders(slide, slide_type, used_idxs)
                self._apply_footer(slide)
                return slide
        
        # Find body/content placeholder: prefer OBJECT (type 7), then idx=1
        body_placeholder = None
        for shape in slide.placeholders:
            idx = shape.placeholder_format.idx
            ph_type = shape.placeholder_format.type
            if idx == 0 or ph_type in (15, 13):  # skip title, footer, slide number
                continue
            if ph_type == 7:  # OBJECT — standard content placeholder
                body_placeholder = shape
                used_idxs.add(idx)
                break
        if not body_placeholder:
            for shape in slide.placeholders:
                idx = shape.placeholder_format.idx
                ph_type = shape.placeholder_format.type
                if idx == 1 and ph_type not in (15, 13):
                    body_placeholder = shape
                    used_idxs.add(idx)
                    break
        
        if body_placeholder and formatted_items:
            self._apply_content_to_placeholder(body_placeholder, formatted_items, slide_type)
        
        self._remove_unused_placeholders(slide, slide_type, used_idxs)
        self._apply_footer(slide)
        
        return slide

    def _split_into_slides(self, content: str) -> List[str]:
        """Split markdown content into individual slides."""
        # Try --- separator first
        if '\n---\n' in content or content.startswith('---'):
            slides = content.split('---')
            slides = [s.strip() for s in slides if s.strip()]
            if len(slides) > 1:
                return slides
        
        # Split by heading levels
        slides = []
        current_slide = []
        lines = content.split('\n')
        
        # Detect primary heading level
        h2_count = sum(1 for line in lines if line.startswith('## '))
        h3_count = sum(1 for line in lines if line.startswith('### '))
        section_pattern = '### ' if h3_count > h2_count else '## '
        
        for line in lines:
            # New slide on section heading or main title
            if line.startswith(section_pattern) or (line.startswith('# ') and not line.startswith('## ')):
                if current_slide:
                    slides.append('\n'.join(current_slide))
                current_slide = [line]
            else:
                current_slide.append(line)
        
        if current_slide:
            slides.append('\n'.join(current_slide))
        
        return slides

    def process_markdown_file(self, markdown_path: str, output_path: str):
        """Process a markdown file and generate PowerPoint presentation."""
        logger.info("Processing markdown: %s", markdown_path)
        with open(markdown_path, 'r', encoding='utf-8') as f:
            content = f.read()
        
        slides_content = self._split_into_slides(content)
        logger.info("Split into %d slides", len(slides_content))
        
        for i, slide_content in enumerate(slides_content):
            if slide_content.strip():
                self.create_slide(slide_content.strip(), is_first=(i == 0))
        
        self.prs.save(output_path)
        logger.info("Saved presentation: %s (%d slides)", output_path, len(self.prs.slides))

    def apply_theme(self, theme_name: str):
        """Apply a predefined theme to the presentation."""
        theme_settings = {
            'modern': {
                'background_color': 'FFFFFF',
                'title_font': 'Arial',
                'body_font': 'Arial',
                'accent_color': '4472C4'
            },
            'classic': {
                'background_color': 'F2F2F2',
                'title_font': 'Times New Roman',
                'body_font': 'Calibri',
                'accent_color': '8B0000'
            }
        }
        
        if theme_name in theme_settings:
            theme = theme_settings[theme_name]
            for layout in self.prs.slide_layouts:
                for shape in layout.shapes:
                    if shape.has_text_frame:
                        for para in shape.text_frame.paragraphs:
                            for run in para.runs:
                                if 'title' in layout.name.lower():
                                    run.font.name = theme['title_font']
                                else:
                                    run.font.name = theme['body_font'] 
