<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<!--#INCLUDE FILE="vbscript.asp"-->
<!--#INCLUDE FILE="defaultConnection.asp"-->
<%
'************************************************************************
'*  ファイル名　  : wkdell.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ワークファイル削除処理
'*  備考　　　　　:
'*  更新履歴	  :Rev 15.2.16 新規作成 by 樋野
'************************************************************************
%>
<%
	'■ 変数宣言
	Dim apstrSysDate	'ワーク操作用作成日時
	Dim apstrtSessionId			'SessionIdを設定
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<META http-equiv="Pragma" content="no-cache"> 
<META http-equiv="Cache-Control" content="no-cache"> 
<META http-equiv="Expires" content="0"> 
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<SCRIPT Language="JavaScript">
<!--
// ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
    history.forward();
-->
</SCRIPT>
</HEAD>
<%

	'メイン処理
	Call asMain()
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴	  :Rev 15.2.16 新規作成 by 樋野
'************************************************************************
	
	'引継ぎ値取得
	apstrSysDate = Request("hidSysDate")
	apstrtSessionId	 = Request("hidSessionID")		'SessionIDを取得

	'DB接続
	If Not cfConnectDatabase Then
		Call asOutputDBConnectErrLogBBS("wkdell.asp", "asMain", apstrtProcid)
		Exit Sub
	End If
	
	'ワークファイル削除処理
	If afDeleteFile() = True Then
		'処理成功
	End If
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub
%>


<%
Function afDeleteFile()
'************************************************************************
'*  関数名　　: afDeleteFile() 
'*  機能概要　: ワークからファイルを削除
'*  引数　　　: なし
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴	  :Rev 15.2.16 新規作成 by 樋野
'************************************************************************
	Dim xSql
	
	afDeleteFile = False
	
	'SQL作成
	xSql = ""
	xSql = xSql & "DELETE"
	xSql = xSql & "  FROM WM_ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ"
	xSql = xSql & " WHERE SESSIONID = '" & apstrtSessionId & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
'	xSql = xSql & "   AND ﾌｧｲﾙ名    = '" & apstrFileNm & "'"
	'SQL実行
	If Not cfExecSql(xSql) Then
		'処理エラー
		Call csOutputLogTxt(Err.number, "afDeleteFile(wkdell.asp):" & Err.Description & "【SQL】" & xSql, "Error", "bbs")
		Exit Function
	End If
    
	'正常終了
	afDeleteFile = True
End Function
%>

