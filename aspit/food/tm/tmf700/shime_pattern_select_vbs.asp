<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf700/const.asp"-->
<!--#INCLUDE FILE="../tmf700/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf700/shime_pattern.asp"-->
<!--#INCLUDE FILE="../tmf700/shime_pattern_select_html.asp"-->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : shime_pattern_select_vbs.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
	
	apstrLogName                = cfRequestToCStr("strLogName")
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(shime_pattern_vbs.asp):" & err.Description, "Error", apstrLogName)
		Response.Clear()
		Response.write("err")
		Response.End()
	End If
	
	'締設定補助パターンを取得
	if afGetShimeSetteiHojoPattern()=false then
		Call cfCloseDatabase
		Response.Clear()
		Response.write("err")
		Response.End()
	end if
	
	'DB接続解除
	Call cfCloseDatabase
	
	'HTML
	call asCreateHtml_ShimePattern
		
%>