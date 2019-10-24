<!-- common.asp -->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名: common.asp
'*  機能概要　: 共通処理
'*  備考　　　:
'*  更新履歴　: Rev.12.8.16 新規作成 by 田坂
'************************************************************************
'************************************************************************
'*	関数名	  : afIsHonbu
'*	機能概要  : 本部ログインかどうか判断
'*	引数	  : 無し
'*	戻り値    : True:本部ログイン、False:本部ログイン以外
'*	備考	  :
'*	更新履歴  : Rev.12.8.16 新規作成 by 田坂
'************************************************************************
Function afIsHonbu()

    If CStr(Session("WK_ComType")) = CON_HONBU Then
        afIsHonbu = True
    Else
        afIsHonbu = False
    End If

End Function

'************************************************************************
'*	関数名		: asOutputLogTxt 
'*	機能概要	: エラーログ出力
'*	引数		: vFunctionName	：ファンクション名
'*              : vFileName		：ファイル名
'*              : vSql			：SQL文
'*              : vMessage		：エラー内容
'*	備考		: 
'*	更新履歴	: Rev.12.8.16 新規作成 by 田坂
'************************************************************************
Sub asOutputLogTxt(ByVal vFunctionName,ByVal vFileName,ByVal vSql,ByVal vMessage)
	Dim xMessage

	xMessage = vFunctionName
	xMessage = xMessage & "(" & vFileName & ")"
	If Len(xMessage) Then
		xMessage = xMessage & "：" & vMessage
	End If
	xMessage = xMessage & "【Err.Description】" & Err.Description
	If Len(vSql) Then
		xMessage = xMessage & "【SQL】" & vSql
	End If

	'エラーログ
	Call csOutputLogTxt(Err.Number,xMessage,"Error",SESSION("PROCID"))
End Sub

%>