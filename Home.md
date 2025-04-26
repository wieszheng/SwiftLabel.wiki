## btw生命周期
```
' 获取数据源当前数据
Dim currentData
currentData = Format.NamedSubStrings("text").Value

' 创建一个FileSystemObject对象
Dim fso, file, filePath
Set fso = CreateObject("Scripting.FileSystemObject")

' 指定文本文件的路径
filePath = "F:\tfest.txt" '

' 检查文件是否存在
If fso.FileExists(filePath) Then
    ' 打开文件进行读取
    Set file = fso.OpenTextFile(filePath, 1) ' 1 表示以只读模式打开文件
    
    ' 逐行读取文件内容
    Dim line
    Dim isDuplicate
    isDuplicate = False
    Do While Not file.AtEndOfStream
        line = file.ReadLine
        If line = currentData Then
            isDuplicate = True
            Exit Do
        End If
    Loop
    
    ' 关闭文件
    file.Close
    
    ' 如果不重复，将数据追加到文件末尾
    If Not isDuplicate Then
        Set file = fso.OpenTextFile(filePath, 8, True) ' 8 表示追加模式，True 表示如果文件不存在则创建
        file.WriteLine currentData
        file.Close
    Else
        ' 数据重复，拦截打印
        MsgBox "数据重复，拦截打印！"
        Call Format.CancelPrinting()
    End If
Else
    ' 文件不存在，创建新文件并写入数据
    Set file = fso.CreateTextFile(filePath, True)
    file.WriteLine currentData
    file.Close
End If

' 释放对象
Set file = Nothing
Set fso = Nothing

```