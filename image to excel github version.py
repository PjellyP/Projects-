import openpyxl as xl
from PIL import Image
from openpyxl.styles import PatternFill


def by10_iter(by10_width, by10_height):
    for x in range(0, by10_width, 10):
        for y in range(0, by10_height, 10):
            yield x, y


def by1_iter(by1_x, by1_y, by1_width, by1_height):
    for i in range(by1_x, min(by1_x + 10, by1_width)):
        for j in range(by1_y, min(by1_y + 10, by1_height)):
            yield i, j


def average_color(image, end_x, end_y, end_width, end_height):
    sum_r = sum_g = sum_b = count = 0
    for col, row in by1_iter(end_x, end_y, end_width, end_height):
        r, g, b = image.getpixel((col, row))
        sum_r += r
        sum_g += g
        sum_b += b
        count += 1

    return sum_r // count, sum_g // count, sum_b // count


def main():
    wb = xl.Workbook()
    ws = wb.active
    image = Image.open("your image file path here").convert("RGB")

    cols = (image.size[0] + 9) // 10
    rows = (image.size[1] + 9) // 10

    for excel_col in range(1, cols + 1):
        for excel_row in range(1, rows + 1):
            x = (excel_col - 1) * 10
            y = (excel_row - 1) * 10
            r, g, b = average_color(image, x, y, image.size[0], image.size[1])
            color = f"{r // 8 * 8:02x}{g // 8 * 8:02x}{b // 8 * 8:02x}"
            ws.cell(column=excel_col, row=excel_row).fill = PatternFill("solid", fgColor=color)

    wb.save("yourexcelfile.xlsx")


main()