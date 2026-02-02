from PIL import Image
import numpy as np
import time
import subprocess
import os

DEBUG = False

img = Image.open("target.png")
print(f"Image mode: {img.mode}, size: {img.size}, format: {img.format}")

pixels = dict()


for y in range(img.height):
    for x in range(img.width):
        pixels[(x,y)] = img.getpixel((x,y))


if DEBUG: print(pixels)

# region if DEBUG
if DEBUG:
    new = Image.new(img.mode, (img.width, img.height))

    for (x,y), color in pixels.items():
        new.putpixel((x,y), color)

    new.show()
# endregion

filename = f"output.{time.time()}.ps1"
with open(filename, "w") as ps1:
    ps1.write('$bat = "generate_vba.bat"')
    ps1.write('\n')
    ps1.write('Set-Content -Path $bat -Value "@echo off"')
    ps1.write('\n')
    ps1.write('Add-Content -Path $bat -Value \'set \\"VBS=%%temp%%\\\\excel_image.vbs\\"\'')
    ps1.write('\n')
    ps1.write('Add-Content -Path $bat -Value \'echo Set objExcel = CreateObject(\\"Excel.Application\\") > %%VBS%%\'')
    ps1.write('\n')
    ps1.write('Add-Content -Path $bat -Value \'echo objExcel.Visible = True >> %%VBS%%\'')
    ps1.write('\n')
    ps1.write('Add-Content -Path $bat -Value \'echo Set objWorkbook = objExcel.Workbooks.Add() >> %%VBS%%\'')
    ps1.write('\n')

    for (x, y), (r, g, b, a) in pixels.items():
        ps1.write(f'Add-Content -Path $bat -Value \'echo objWorkbook.Sheets(1).Cells({y+1},{x+1}).Value = \"({r},{g},{b},{a})\" >> %%VBS%%\'')
        ps1.write('\n')
    ps1.write('Add-Content -Path $bat -Value \'echo objWorkbook.SaveAs \\"C:\\\\temp\\\\image.xlsx" >> %%VBS%%\'')
    ps1.write('\n')
    ps1.write('Add-Content -Path $bat -Value \'echo objWorkbook.Close False >> %%VBS%%\'')
    ps1.write('\n')
    ps1.write('Add-Content -Path $bat -Value \'echo objExcel.Quit >> %%VBS%%\'')
    ps1.write('\n')

subprocess.call(["powershell", "-ExecutionPolicy", "Bypass", "-File", os.path.abspath(filename)])


