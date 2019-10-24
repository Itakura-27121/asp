<%@ Language=VBScript %>
<% Option Explicit %>
<!-- localCommon.asp -->
<%
Response.ContentType = "text/xml"
Response.Charset= "utf-8"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/localapp/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common/format.asp"-->			<% 'format関数ファイル(スクリプト作成) %>
<%
'************************************************************************
'*  ファイル名　: localCommon.asp
'*  機能概要　　: ローカル(共通)：XML返却用ASP
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.2.28  新規作成 by 神田
'*  　　　　　　: Rev 14.11.25 HTTP500エラー対応(include見直し) by 江崎
'************************************************************************
	
	'メイン処理
	Call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain
'*  機能概要　: メイン処理
'*  引数　　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 12.2.28  新規作成 by 神田
'************************************************************************
'POST情報
Dim xPostRequestXml		'要求Xml

	xPostRequestXml	= Trim(Cstr(Request("RequestXml")))

	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	SESSION("PROCID") = "LocalCommon"

	Select Case xPostRequestXml
		Case "AspitConfig"
			Call cfAspitConfigControl()
		Case "MKigyo"
			Call cfMKigyoControl()
		Case "MTempo"
			Call cfMTempoControl()
		Case "MShain"
			Call cfMShainControl()
		Case "MKintaiKihon"
			Call cfMKintaiKihonControl()
		Case "MTimeRecorder"
			Call cfMTimeRecorderControl()
		Case "MJomon"
			Call cfMJomonControl()
	
		Case "BTimeRecorder"
			'B_ﾀｲﾑﾚｺｰﾀﾞｰF(登録処理)
			Call cfBTimeRecorderControl()
	End Select
	
End Sub
%>
