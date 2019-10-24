Attribute VB_Name = "SFE220_CSV"
'************************************************************************
'*  モジュール名  : SFE220_CSV
'*  機能概要      : CSV操作関数だけ取り出し
'*  備考          :
'*  更新履歴      : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************

'************************************************************************
'*  関数名    : Function afParseForCsv
'*  機能概要  : カンマ区切り文字列を配列に分割して返却する
'*  引数      : ByVal vStr : カンマ区切り文字列
'*  戻り値    : 分割後の文字列配列
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Public Function afParseForCsv(ByVal vStr As String) As String()
    Dim xResult() As String
    Dim xChar As String
    Dim xBuffer As String
    Dim xCol As Long
    Dim xIdx As Long
    Dim xQuote As Long
    xCol = 0
    xQuote = 0
    xBuffer = ""
    For xIdx = 1 To Len(vStr)
        xChar = Mid(vStr, xIdx, 1)
        Select Case xChar
        Case ","  '区切り or 文字
            If xQuote Mod 2 = 0 Then
                '配列に詰める
                If xBuffer = """""" Then
                    xBuffer = ""
                Else
                    '「""」を「"」で置換
                    xBuffer = Replace(xBuffer, """""", """")
                    '前後の「"」を削除
                    If Left(xBuffer, 1) = """" And Right(xBuffer, 1) = """" Then
                        xBuffer = Mid(xBuffer, 2, Len(xBuffer) - 2)
                    End If
                End If
                ReDim Preserve xResult(xCol)
                xResult(xCol) = xBuffer
                '次項目のための準備
                xCol = xCol + 1
                xQuote = 0
                xBuffer = ""
            Else
                xBuffer = xBuffer & xChar
            End If
        Case """" '囲み or 文字
            xQuote = xQuote + 1
            xBuffer = xBuffer & xChar
        Case Else
            xBuffer = xBuffer & xChar
        End Select
    Next
    '最終項目を配列に詰める
    If xBuffer = """""" Then
        xBuffer = ""
    Else
        '「""」を「"」で置換
        xBuffer = Replace(xBuffer, """""", """")
        '前後の「"」を削除
        If Left(xBuffer, 1) = """" And Right(xBuffer, 1) = """" Then
            xBuffer = Mid(xBuffer, 2, Len(xBuffer) - 2)
        End If
    End If
    ReDim Preserve xResult(xCol)
    xResult(xCol) = xBuffer
    
    afParseForCsv = xResult
End Function

