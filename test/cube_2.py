import win32com.client

cst_app = win32com.client.Dispatch("CSTStudio.Application")
project = cst_app.NewMWS()

vba = """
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

project.ExecuteVBAScript(vba)   # <-- выполняется и записывается в историю
project.SaveAs("cube.cst")
print("Куб создан и запись есть в History List!")