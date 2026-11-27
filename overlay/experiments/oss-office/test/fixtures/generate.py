"""Independent fixtures: Python XlsxWriter 3.2.9 (BSD-2-Clause), not our converter.

Run with /opt/univer-oss-fixtures/bin/python; production has no Python dependency.
"""
import io
import pathlib
import struct
import zlib

import xlsxwriter

ROOT = pathlib.Path(__file__).parent


def png(width, height, rgb):
    def chunk(kind, data):
        return struct.pack('>I', len(data)) + kind + data + struct.pack('>I', zlib.crc32(kind + data))
    return (b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', width, height, 8, 2, 0, 0, 0))
            + chunk(b'IDAT', zlib.compress((b'\0' + bytes(rgb) * width) * height)) + chunk(b'IEND', b''))


red = png(24, 16, (225, 25, 40))
blue = png(16, 24, (25, 75, 220))
(ROOT / 'red.png').write_bytes(red)
(ROOT / 'blue.png').write_bytes(blue)
book = xlsxwriter.Workbook(ROOT / 'xlsxwriter-native-images.xlsx')
sheet = book.add_worksheet('Image Test')
style = book.add_format({'bold': True, 'italic': True, 'font_name': 'Arial', 'font_size': 12,
                        'font_color': '#123456', 'bg_color': '#FFEEDD', 'align': 'center',
                        'valign': 'vcenter', 'text_wrap': True, 'border': 1, 'num_format': '0.00'})
sheet.write('A1', 'Independent writer')
sheet.write_number('A2', 12.5, style)
sheet.write_boolean('A3', True)
sheet.write_formula('A4', '=SUM(A2,2)', None, 14.5)
sheet.merge_range('A6:B6', 'Merged text', style)
sheet.set_column('B:B', 18)
sheet.set_row(1, 36)
sheet.embed_image('B2', 'red.png', {'image_data': io.BytesIO(red), 'description': 'Red & <native> cell'})
sheet.embed_image('D4', 'blue.png', {'image_data': io.BytesIO(blue), 'description': 'Blue native cell'})
sheet.insert_image('F7', 'blue.png', {'image_data': io.BytesIO(blue), 'x_offset': 3, 'y_offset': 5,
                                    'x_scale': 2, 'y_scale': 2, 'description': 'Ordinary floating picture',
                                    'object_position': 2})
book.close()
book = xlsxwriter.Workbook(ROOT / 'unsupported-multiple-sheets.xlsx')
book.add_worksheet('First').write('A1', 'Keep both or reject')
book.add_worksheet('Second').write('A1', 'Must not disappear')
book.close()
print('Independent XlsxWriter', xlsxwriter.__version__, 'fixtures generated')
