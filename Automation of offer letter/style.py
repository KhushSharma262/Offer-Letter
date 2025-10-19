"""
style.py - Design Configuration for Alpha OBS Offer Letters
Centralized styling to manage the look and feel of offer letters
"""

from docx.shared import Pt, Inches, RGBColor

# ==================== COMPANY BRANDING ====================

COMPANY = {
    'name': 'Alpha OBS LLP',
    'gstn': '27ABKFA6790L1ZS',
    'email': 'hr@alphaobs.com',
    'phone': '+91 7972424325',
    'tagline': 'Excellence in Business Solutions'  # Optional
}

# ==================== LOGO SETTINGS ====================

LOGO = {
    'enabled': True,
    'file': 'logo.png',  # Logo file name
    'width': Inches(1.5),  # Logo width in document
    'alignment': 'center',  # 'left', 'center', 'right'
}

# ==================== FONT STYLES ====================

FONTS = {
    'primary': 'Arial',  # Main font family
    'title': {
        'name': 'Arial',
        'size': Pt(14),
        'bold': True,
        'color': RGBColor(0, 0, 0)  # Black
    },
    'body': {
        'name': 'Arial',
        'size': Pt(11),
        'bold': False,
        'color': RGBColor(0, 0, 0)
    },
    'heading': {
        'name': 'Arial',
        'size': Pt(11),
        'bold': True,
        'color': RGBColor(0, 0, 0)
    },
    'footer': {
        'name': 'Arial',
        'size': Pt(9),
        'bold': False,
        'color': RGBColor(0, 0, 0)
    }
}

# ==================== PAGE LAYOUT ====================

PAGE = {
    'margins': {
        'top': Inches(0.6),
        'bottom': Inches(0.6),
        'left': Inches(0.8),
        'right': Inches(0.8)
    },
    'size': 'A4',  # A4 or Letter
}

# ==================== SPACING SETTINGS ====================

SPACING = {
    'after_letterhead': Pt(6),
    'after_title': Pt(6),
    'after_greeting': Pt(4),
    'between_paragraphs': Pt(4),
    'before_signature': Pt(8),
    'after_signature': Pt(12),
    'before_terms': Pt(4),
    'between_terms': Pt(3),
    'before_footer': Pt(6)
}

# ==================== SIGNATURE LAYOUT ====================

SIGNATURE = {
    'layout': 'side_by_side',  # 'side_by_side' or 'stacked'
    'hr_position': 'left',  # Position of HR signature
    'candidate_position': 'right',  # Position of candidate name
    'spacing_between': 140,  # Number of spaces between HR and Candidate (adjust for alignment)
    'include_date': True,
    'include_title': True,  # Show "HR Head" below name
}

# ==================== CONTENT CUSTOMIZATION ====================

CONTENT = {
    'work_model': 'work from home Model',  # 'work from home Model', 'office', 'hybrid'
    'work_hours': {
        'even_weeks': '40 working hours due to Saturdays being off',
        'odd_weeks': '48 working hours due to Saturdays being working'
    },
    'show_timestamp': False,  # Show form submission timestamp
    'confidential_label': 'CONFIDENTIAL 1'
}

# ==================== TERMS AND CONDITIONS ====================

TERMS = {
    'show_candidate_name_before': True,  # Show candidate name before terms
    'terms': [
        'It is to be noted that this is a legal document and your signature confirms your acceptance of the position.',
        'If you decide to decline this offer after accepting, for joining any other company, {company_name} will have the right to exercise legal action against you and/or your employer.',
        'You will also need to provide previous 3-month salary slips and relieving letter at the time of your joining, if applicable.'
    ]
}

# ==================== FOOTER CUSTOMIZATION ====================

FOOTER = {
    'show_line': True,  # Horizontal line above footer
    'show_gstn': True,
    'show_contact': True,
    'show_confidential': True,
    'alignment': 'center'  # 'left', 'center', 'right'
}

# ==================== COLOR SCHEME (Optional) ====================

COLORS = {
    'primary': RGBColor(0, 0, 0),  # Black for main text
    'secondary': RGBColor(64, 64, 64),  # Dark gray
    'accent': RGBColor(0, 112, 192),  # Blue (if needed)
    'border': RGBColor(0, 0, 0)  # Black
}

# ==================== LETTERHEAD STYLES ====================

LETTERHEAD = {
    'style': 'logo',  # 'logo', 'text', 'text_with_line'
    'text_content': {
        'company_name_size': Pt(14),
        'company_name_bold': True,
        'show_tagline': False,
        'tagline_size': Pt(10)
    }
}

# ==================== DATE FORMAT ====================

DATE_FORMAT = {
    'format': 'DD/MM/YYYY',  # 'DD/MM/YYYY', 'MM/DD/YYYY', 'YYYY-MM-DD'
    'show_current_date': True
}

# ==================== CURRENCY FORMAT ====================

CURRENCY = {
    'symbol': '₹',
    'format': 'indian',  # 'indian' (1,23,456) or 'international' (123,456)
    'decimal_places': 0,
    'suffix': '/-'
}

# ==================== VALIDATION ====================

def validate_spacing_value(value):
    """Ensure spacing is between 50-150 spaces"""
    return max(50, min(150, value))

def get_signature_spacing():
    """Get validated signature spacing"""
    return validate_spacing_value(SIGNATURE['spacing_between'])

# ==================== HELPER FUNCTIONS ====================

def apply_font_style(run, style_type='body'):
    """
    Apply font style to a run object
    
    Args:
        run: docx Run object
        style_type: 'title', 'body', 'heading', or 'footer'
    """
    style = FONTS.get(style_type, FONTS['body'])
    run.font.name = style['name']
    run.font.size = style['size']
    run.bold = style['bold']
    run.font.color.rgb = style['color']

def get_margin_settings():
    """Get margin settings as dict"""
    return PAGE['margins']

def get_spacing(key):
    """Get spacing value by key"""
    return SPACING.get(key, Pt(6))

# ==================== ADVANCED CUSTOMIZATION ====================

# If you want to add custom styles, define them here
CUSTOM_STYLES = {
    'enable_custom': False,
    'custom_font': None,
    'custom_colors': None
}

# ==================== EXPORT ALL SETTINGS ====================

__all__ = [
    'COMPANY',
    'LOGO',
    'FONTS',
    'PAGE',
    'SPACING',
    'SIGNATURE',
    'CONTENT',
    'TERMS',
    'FOOTER',
    'COLORS',
    'LETTERHEAD',
    'DATE_FORMAT',
    'CURRENCY',
    'apply_font_style',
    'get_margin_settings',
    'get_spacing',
    'get_signature_spacing'
]