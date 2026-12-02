"""Shared worksheet header style for vehicle configuration workbooks."""
from openpyxl.styles import Alignment, Font, PatternFill


HEADER_FILL = PatternFill('solid', fgColor='FF2859F5')
HEADER_FONT = Font(name='Microsoft YaHei', bold=True, color='FFFFFFFF')
HEADER_ALIGNMENT = Alignment(vertical='center', wrap_text=True)


def style_header(cell):
    cell.fill = HEADER_FILL
    cell.font = HEADER_FONT
    cell.alignment = HEADER_ALIGNMENT
    return cell
