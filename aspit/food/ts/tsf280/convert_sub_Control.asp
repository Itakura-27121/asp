<%@ Language=VBScript %>
<% Option Explicit %>
<!-- convert_sub_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->
<!--#INCLUDE FILE="../tsf280/default_const.asp"-->
<!--#INCLUDE FILE="../tsf280/default_dim.asp"-->
<!--#INCLUDE FILE="../tsf280/default_vbsfunction.asp"-->
<!--#INCLUDE FILE="../tsf280/kensaku_vbs.asp"-->
<!--#INCLUDE FILE="../tsf280/convert_html.asp"-->
<!--#INCLUDE FILE="../tsf280/convert_vbs.asp"-->
<!--#INCLUDE FILE="../tsf280/convert_sub_View.asp"-->
<%
'************************************************************************
'*	ファイル名		: convert_sub_Control.asp
'*	機能概要		: 仕入データアップロード変換表設定画面のコントロール
'*	備考			: 
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'************************************************************************
Dim apShoriMode					'処理モード
Dim apConvertKbn				'変換区分
Dim apConvertKbnName			'変換区分名
Dim apRowIndex
Dim apAddFlg

    Call csMonitorLog("convert_sub_Control.asp", "convert_sub_Control:START")

	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End
	End If
	
	'メイン処理
	Call asMain

    Call csMonitorLog("convert_sub_Control.asp", "convert_sub_Control:END" & vbCrLf)

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain
'*	機能概要		: メイン処理
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'************************************************************************
Dim objBASP
Dim xTargetCountSub
Dim xAspitCode
Dim xInputCode
Dim xDeleteCheck
Dim xCount
Dim xIdx
	
	Set objBASP = Server.CreateObject("BASP21")
	
	'POSTされた値を取得
	apShoriMode			= Trim(CStr(Request("ShoriMode")))
	apConvertKbn		= objBASP.Base64(Trim(CStr(Request("ConvertKbn"))), 5)
	apConvertKbnName	= objBASP.Base64(Trim(CStr(Request("ConvertKbnName"))), 5)
	apRowIndex			= CLng(Trim(CStr(Request("RowIndex"))))
	apAddFlg			= Trim(CStr(Request("AddFlg")))
	
	Set objBASP = Nothing

	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		Call asMake_MessageHtmlSub(apstrMessage, -1)
		Exit Sub
	End If
	
	If apShoriMode = "1" Then
		'保存処理
		
		Set objBASP = Server.CreateObject("BASP21")
	
        '変換表明細数	
		xTargetCountSub	    = CLng(Trim(CStr(Request("TargetCountSub"))))
        '各明細のASPITコード
		xAspitCode		    = Split(CStr(objBASP.Base64(Trim(CStr(Request("AspitCode"))), 5)), CStr(vbTab))
        '各明細の変換コード
		xInputCode	        = Split(CStr(objBASP.Base64(Trim(CStr(Request("InputCode"))), 5)), CStr(vbTab))
        '各明細の削除ﾌﾗｸﾞ
		xDeleteCheck	    = Split(Trim(CStr(Request("DeleteCheck"))), vbTab)
		
		Set objBASP = Nothing
		
		objConn.BeginTrans
		
		If Not(afDeleteConvertTable()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asMake_MessageHtmlSub(afGetMessage(aplngErrorCode), -1)
			Exit Sub
		End If
		For xIdx = 0 To xTargetCountSub - 1
			If CStr(xInputCode(xIdx)) <> "" And CStr(xDeleteCheck(xIdx)) = "0" Then
				If Not(afInsertConvertTable(xAspitCode(xIdx), xInputCode(xIdx))) Then
					objConn.RollbackTrans
					Call cfCloseDatabase
					Call asMake_MessageHtmlSub(afGetMessage(aplngErrorCode), -1)
					Exit Sub
				End If
			End If
		Next
		If Not(afGetConvertTableCount(xCount)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asMake_MessageHtmlSub(afGetMessage(aplngErrorCode), -1)
			Exit Sub
		End If
		
		objConn.CommitTrans
		
		Call cfCloseDatabase
		
		'保存が終了しました。
		apstrMessage = Replace(MSG_INF018, "{0}", "保存")
		Call asMake_MessageHtmlSub(apstrMessage, xCount)
	Else
			
		If afGetConvertTableData() Then
			Call asCreateConvertSubHtml()
		Else
			Call asMake_MessageHtmlSub(afGetMessage(aplngErrorCode), -1)
		End If
		
		Call cfCloseDatabase
	End If
End Sub

Function afGetConvertTableData()
'************************************************************************
'*	関数名			: Function afGetConvertTableData
'*	機能概要		: 仕入データアップロード変換表データの取得処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'************************************************************************
Dim xSql
Dim xParameterList

	afGetConvertTableData = False
	
	Set xParameterList = New ParameterList
	
    If apConvertKbn = "99999" Then
        xSql = ""
        xSql = xSql & " SELECT"
        xSql = xSql & " [自社管理店舗CD] AS 変換元CD"
	    xSql = xSql & ",MIN([店舗CD]) AS 変換先CD"
	    xSql = xSql & " FROM [M_店舗詳細]"
	    xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
        xSql = xSql & " AND [自社管理店舗CD] <> 0"
        xSql = xSql & " GROUP BY [企業CD],[自社管理店舗CD]"
        xSql = xSql & " ORDER BY [変換元CD]"
    Else

	    'SQL文
	    xSql = ""
        xSql = xSql & " SELECT"
	    xSql = xSql & " [変換元CD]"
	    xSql = xSql & ",[変換先CD]"
	    xSql = xSql & " FROM [M_仕入ﾃﾞｰﾀUL変換表]"
	    xSql = xSql & " WHERE [企業CD] = ?"
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	
	    xSql = xSql & " AND [変換区分] = ?"
	    Call xParameterList.AddVarchar(apConvertKbn, 4)
    End If

    Set apFormatDBResult = cfSelectArrayData(xSql, xParameterList, "afGetConvertData(convert_sub_Control.asp)")
    Select Case apFormatDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        afGetConvertTableData = False
        If apFormatDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
		Set xParameterList = Nothing
		Exit Function        
    End Select

	Set xParameterList = Nothing
	afGetConvertTableData = True
	
End Function

Function afGetConvertTableCount(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetConvertTableCount
'*	機能概要		: 仕入データアップロード変換表データの件数取得処理
'*	引数			: ByRef rValue：件数データ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'************************************************************************
Dim xSql
Dim xDBResult
Dim xParameterList
	
	afGetConvertTableCount = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " COUNT(*)"
	xSql = xSql & " FROM [M_仕入ﾃﾞｰﾀUL変換表]"
	xSql = xSql & " WHERE [企業CD]= ? " '
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	
	xSql = xSql & " AND [変換区分]= ? "
	Call xParameterList.AddVarchar(apConvertKbn, 4)


    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetConvertTableCount(convert_sub_Control.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rValue = CLng(xDBResult.FirstData)
    Case SQL_DATA_NONE
        rValue = 0
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
		Set xParameterList = Nothing
		Exit Function
    End Select

	Set xParameterList = Nothing
	afGetConvertTableCount = True
	
End Function

Function afDeleteConvertTable()
'************************************************************************
'*	関数名			: Function afDeleteConvertTable
'*	機能概要		: 仕入データアップロード変換表データの削除処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'************************************************************************
Dim xSql
Dim xDBResult
Dim xParameterList
	
	afDeleteConvertTable = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = "DELETE FROM [M_仕入ﾃﾞｰﾀUL変換表]"
	xSql = xSql & " WHERE [企業CD]= ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
				
	xSql = xSql & "   AND [変換区分] = ? "
	Call xParameterList.AddVarchar(apConvertKbn, 4)
	
	'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteConvertTable(convert_sub_Control.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
		Set xParameterList = Nothing
		Exit Function
    End Select

	Set xParameterList = Nothing

	afDeleteConvertTable = True
	
End Function

Function afInsertConvertTable(ByVal vAspitCode, ByVal vInputCode)
'************************************************************************
'*	関数名			: Function afInsertConvertTable
'*	機能概要		: 仕入データアップロード変換区分データの追加処理
'*	引数			: ByVal vAspitCode 変換先CD(IN)
'*					: ByVal vInputCode 変換元CD(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'************************************************************************
Dim xParameterList
Dim xSql
Dim xDBResult

	afInsertConvertTable = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = "INSERT INTO [M_仕入ﾃﾞｰﾀUL変換表]"
	xSql = xSql & "([企業CD]"
	xSql = xSql & ",[変換区分]"
	xSql = xSql & ",[変換元CD]"
	xSql = xSql & ",[変換先CD]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付])"
	xSql = xSql & " VALUES "

	xSql = xSql & "( ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
				
	xSql = xSql & ", ? "
	Call xParameterList.AddVarchar(apConvertKbn, 4)

	xSql = xSql & ", ? "
	Call xParameterList.AddVarchar(vInputCode, 30)
				
	xSql = xSql & ", ? "
	Call xParameterList.AddVarchar(vAspitCode, 30)
							
	xSql = xSql & ", ? "
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
				
	xSql = xSql & ", ? ) "
	Call xParameterList.AddVarchar(cfSetDateTime(), 19)	
	
	'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertConvertTable(convert_sub_Control.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
		Set xParameterList = Nothing
		Exit Function
    End Select

    Set xParameterList = Nothing 
	
	afInsertConvertTable = True
	
End Function


Sub asMake_MessageHtml(ByVal vMessage)
'************************************************************************
'*	関数名			: Sub asMake_MessageHtml
'*	機能概要		: メッセージ画面のHTML作成
'*	引数			: ByVal vMessage メッセージ
'*	備考			:
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'************************************************************************

	Call asMake_MessageHtml_Height(vMessage, "10%")
End Sub

Sub asMake_MessageHtml_Height(ByVal vMessage, ByVal vHeight)
'************************************************************************
'*	関数名			: Sub asMake_MessageHtml
'*	機能概要		: メッセージ画面のHTML作成
'*	引数			: ByVal vMessage メッセージ
'*					: ByVal vHeight 高さ
'*	備考			:
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'************************************************************************
%>
<div>
	<table width="90%" height="<% = vHeight %>">
	<tr>
		<td width="90%" height="<% = vHeight %>" align="center" valign="middle">
			<span class="forMessage"><% = vMessage %></span>
		</td>
	</tr>
	</table>

</div>

<%
End Sub
%>
