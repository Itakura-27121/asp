<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case 101
        xMessage = Replace(MSG_INF005, "{0}", "企業")
    Case 102
        xMessage = Replace(MSG_INF005, "{0}", "店舗")
    Case 103
        xMessage = MSG_ERR030
    Case Else
        xMessage = MSG_ERR001
    End Select
    
    afGetMessage = xMessage
    
End Function

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub

Function afConvertCRLFToBR(ByVal vStr)
'************************************************************************
'*  関数名      : Function afConvertCRLFToBR
'*  機能概要    : 改行(<BR>)文字列作成
'*  引数        : ByVal vStr : 変換対象文字列
'*  戻り値      : 変換後改行(<BR>)文字列
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xIdx
    Dim xStr_BR
    Dim xarrStr
    
    '変換コードをvbCrLfに統一
    xStr_BR = afConvertCRLFTovbCrLf(vStr)

    xarrStr = split(xStr_BR,vbCrLf)
    xStr_BR = ""
	For xIdx = 0 To UBound(xarrStr)
	    xStr_BR = xStr_BR & cfHtmlEncode(xarrStr(xIdx))
	    If xIdx < UBound(xarrStr) Then
	       xStr_BR = xStr_BR & "<br>"
	    End If
	Next
    afConvertCRLFToBR = xStr_BR
    
End Function

Function afConvertCRLFTovbCrLf(ByVal vStr)
'************************************************************************
'*  関数名      : Function afConvertCRLFToBR
'*  機能概要    : 改行ｺｰﾄﾞを(vbCrLf)に統一
'*  引数        : ByVal vStr : 文字列
'*  戻り値      : vbCrLfに変換後改行文字列
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xStr_vbCrLf
    
    xStr_vbCrLf = Replace(vStr, vbCrLf, vbLf)
	xStr_vbCrLf = Replace(xStr_vbCrLf, vbCr, vbLf)
	xStr_vbCrLf = Replace(xStr_vbCrLf, vbLf, vbCrLf)
    
    afConvertCRLFTovbCrLf = xStr_vbCrLf
    
End Function
%>
