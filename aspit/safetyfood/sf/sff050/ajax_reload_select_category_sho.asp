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
'*  ファイル名	: ajax_reload_select_category_sho.asp
'*  機能概要	: カテゴリ(小)再読込みajax処理
'*  備考		:
'*  更新履歴	: Rev 11.7.24 新規作成 by 鈴木
'*          : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xstrDaiCode
	Dim xstrChuCode
	Dim xstrShoCode
	
	On Error Resume Next
	
	'OPTION配列
	' 列0 : value値
	' 列1 : 表示名称
	Dim apOptionTbl()
	Dim apOptionCnt
	
	'POSTされた値を取得
	xstrDaiCode = Trim(CStr(Request("hidDaiCode")))
	xstrChuCode = Trim(CStr(Request("hidChuCode")))
	xstrShoCode = Trim(CStr(Request("hidShoCode")))
	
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
	' カテゴリ中一覧を取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       カテゴリコード_小"
	xSql = xSql & "     , 分類名称"
	xSql = xSql & "  FROM MNT_DFS商品カテゴリ"
	xSql = xSql & " WHERE カテゴリコード_大 = '" & xstrDaiCode & "'"
	xSql = xSql & "   AND カテゴリコード_中 = '" & xstrChuCode & "'"
	xSql = xSql & "   AND レコード種別 = '3'"
	'SQL実行
	Select Case cfMkArraySearchDataSecond(xSql, apOptionCnt, apOptionTbl, False)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Call csOutputLogTxt(err.number, "(ajax_reload_select_category_sho.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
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
%>
<option value="" <%= cfCompareToSelected(xstrShoCode, "")%>></option>
<%
If apOptionCnt > 0 Then
	For xIdx = 0 To UBound(apOptionTbl, 2)
	%>
	<option value="<%= apOptionTbl(0, xIdx)%>" <%= cfCompareToSelected(xstrShoCode, apOptionTbl(0, xIdx))%>><%= apOptionTbl(0, xIdx)%>:<%= apOptionTbl(1, xIdx)%></option>
	<%
	Next
End If
%>