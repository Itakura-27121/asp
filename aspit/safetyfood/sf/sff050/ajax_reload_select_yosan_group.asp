<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../common/common_vbs_sf.asp"-->
<%
'************************************************************************
'*  ファイル名	: ajax_reload_select_yosan_group.asp
'*  機能概要	: 予算グループセレクト再読込みajax処理
'*  備考		:
'*  更新履歴	: Rev 20.7.31 新規作成 No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xstrKaikeiTanni
	
	On Error Resume Next
	
	'OPTION配列
	' 列0 : value値
	' 列1 : 表示名称
	Dim apOptionTbl()
	Dim apOptionCnt
	
	'POSTされた値を取得
	xstrKaikeiTanni = Trim(CStr(Request("hidKaikeiTanni")))
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_sf) Then
		Response.End
	End If
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabaseSecond = False Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' 予算グループの一覧を取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT UM_K予算グループマスタ.予算グループコード"
	xSql = xSql & "     , UM_K予算グループマスタ.予算グループ名"
	xSql = xSql & "  FROM UM_K会計単位マスタ WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       UM_K予算グループマスタ WITH(NOLOCK)"
	xSql = xSql & "    ON UM_K予算グループマスタ.仕入先CD = UM_K会計単位マスタ.仕入先CD"
	xSql = xSql & "   AND UM_K予算グループマスタ.グループコード = UM_K会計単位マスタ.グループコード"
	xSql = xSql & " WHERE UM_K会計単位マスタ.仕入先CD = " & Session("wk_ComCd")
	xSql = xSql & "   AND UM_K会計単位マスタ.会計単位 = '" & xstrKaikeiTanni & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       UM_K予算グループマスタ.予算グループコード"
	'SQL実行
	Select Case cfMkArraySearchDataSecond(xSql, apOptionCnt, apOptionTbl, False)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Call csOutputLogTxt(err.number, "(ajax_reload_select_yosan_group.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Response.End
	End Select
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	If apOptionCnt > 0 Then
		For xIdx = 0 To UBound(apOptionTbl, 2)
		%>
		<option value="<%= apOptionTbl(0, xIdx)%>"><%= apOptionTbl(1, xIdx)%></option>
		<%
		Next
	End If
%>
