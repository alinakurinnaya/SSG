import win32com.client

cst_app = win32com.client.Dispatch("CSTStudio.Application")
project = cst_app.NewMWS()

# Полный VBA-скрипт с обёрткой Sub Main
vba_script = """
Sub Main
    With Brick
        .Reset
        .Name "Cube"
        .Xrange 0, 10
        .Yrange 0, 10
        .Zrange 0, 10
        .Create
    End With
End Sub
"""

# Сохраняем скрипт во временный файл
with open("temp_macro.bas", "w") as f:
    f.write(vba_script)

# Выполняем файл
project.RunScript("temp_macro.bas")
project.SaveAs("cube.cst")
print("Куб создан через RunScript!")