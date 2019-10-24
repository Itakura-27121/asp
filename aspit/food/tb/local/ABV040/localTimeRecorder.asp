<%@ Language=VBScript %>
<% Option Explicit %>
<!-- localTimeRecorder.asp -->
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
<!--#INCLUDE FILE="SaveMShainPassWordControl.asp"-->
<!--#INCLUDE FILE="SelectShainControl.asp"-->
<!--#INCLUDE FILE="ShiftListControl.asp"-->
<!--#INCLUDE FILE="ShukkinListControl.asp"-->
<%
'************************************************************************
'*  ファイル名　: localTimeRecorder.asp
'*  機能概要　　: ローカルタイムレコーダー：XML返却用ASP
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
	SESSION("PROCID") = "ABV040"

	Select Case xPostRequestXml
		Case "SelectShain"
			'選択社員情報
			Call afSelectShainControl()
			
		Case "ShukkinList"
			'出勤者一覧情報
			Call afShukkinListControl()
		Case "ShiftList"
			'出勤予定者一覧情報
			Call afShiftListControl()

		Case "SaveMShainPassWord"
			'M_社員.パスワード登録
			Call afSaveMShainPassWordControl()
	End Select
	
End Sub
%>
