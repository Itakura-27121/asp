<%@ Language=VBScript %>
<% Option Explicit %>
<!-- localJomonRecord.asp -->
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
<!--#INCLUDE FILE="ChangePassWordControl.asp"-->
<!--#INCLUDE FILE="SelectMShainMJomonControl.asp"-->
<!--#INCLUDE FILE="SelectMShainNameControl.asp"-->
<!--#INCLUDE FILE="SaveMJomonControl.asp"-->
<%
'************************************************************************
'*  ファイル名　: localJomonRecord.asp
'*  機能概要　　: 静紋登録：XML返却用ASP
'*  備考　　　　:
'*  更新履歴　　: Rev 12.3.27 新規作成 by 神田
'*  　　　　　  : Rev 14.11.25 HTTP500エラー対応(include見直し) by 江崎
'************************************************************************
	
	'メイン処理
	Call asMain


Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain()
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.3.27 新規作成 by 神田
'************************************************************************
'POST情報
Dim xPostRequestXml		'要求Xml

	xPostRequestXml	= Trim(Cstr(Request("RequestXml")))

	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	SESSION("PROCID") = "ABV040"

	Select Case xPostRequestXml
		Case "ChangePassWord"
			'パスワード変換処理
			Call afChangePassWordControl()
		Case "SelectMShainMJomon"
			'選択した従業員の社員・静紋情報取得
			Call afSelectMShainMJomonControl()
		Case "SelectMShainName"
			'選択した従業員の氏名取得
			Call afSelectMShainNameControl()
		Case "SaveMJomon"
			'静紋データの登録・削除処理
			Call afSaveMJomonControl()
	End Select
	
End Sub
%>
