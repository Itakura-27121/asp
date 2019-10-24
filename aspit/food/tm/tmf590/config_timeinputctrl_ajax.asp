<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="0common_vbscript.asp"-->
<%
Response.Charset = "Shift_JIS"
Response.Clear()


'************************************************************************
'*  ファイル名  : config_timeinputctrl_ajax.asp
'*  機能概要    : SQLデータ取得のajax処理
'*  備考        : 
'*              : 
'*  更新履歴    : Rev 14.10.17 新規作成 by 藤本
'*	　　　　　　: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
	'■変数宣言
	Dim xRequestDataMap
	Dim apstrKigyoCd
	Dim apstrTenpoCd
	Dim apstrLogName
	Dim apblnConst_DebugMode
	Dim apblnSuccessFlg
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfValidateSessionConnection) Then
		Response.End
	End If
	
	'--------------------------------------------------
	'POSTされた値を取得
	'--------------------------------------------------
	Set xRequestDataMap		= New RequestDataMap
	apstrLogName			= xRequestDataMap.GetStr("strLogName")
	apstrKigyoCd			= xRequestDataMap.GetStr("hidKigyoCd")
	apstrTenpoCd			= xRequestDataMap.GetStr("hidTenpoCd")
	apblnConst_DebugMode	= False
	apblnSuccessFlg			= False

	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	Response.Write agstrMessage
	
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.10.17 新規作成 by 藤本
'************************************************************************

	If( Not afDeletePassword())Then
		Exit Sub
	End If
	
	apblnSuccessFlg = True
End Sub


Function afDeletePassword()
'************************************************************************
'*  関数名      : Sub asDeletePassword()
'*  機能概要    : 対象の企業・店舗の静紋ﾊﾟｽﾜｰﾄﾞを削除する（M_静紋ﾊﾟｽﾜｰﾄﾞ）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.10.17 新規作成 by 藤本
'*	　　　　　　: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
	Dim xParameterList
	Dim xSql
	Dim xRcdCount
    Dim xResultCode
	
	afDeletePassword = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [M_静紋ﾊﾟｽﾜｰﾄﾞ] "
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [店舗CD] = ?"
	Call xParameterList.AddNumeric(apstrKigyoCd, 8 , 0)	'企業CD, numeric(8,0)
	Call xParameterList.AddNumeric(apstrTenpoCd, 8 , 0)	'店舗CD, numeric(8,0)
	
	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
		Set xParameterList = Nothing
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select

	afDeletePassword = True

End Function
%>