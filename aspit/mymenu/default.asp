<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  機能概要　　　: マイメニュー設定
'*  備考　　　　　:
'*  更新履歴　    : 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'*                : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'*                : Rev 23.5.11  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 鈴木
'************************************************************************
%>

<html>
<!--Revision 23.5.11 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<title>マイメニュー設定</title>
</head>

<%
	'PROCID設定
	SESSION("PROCID") = "mymenu"
	

	Dim apHonbuTousei            '1：本部統制機能を使う	
	
	'メイン処理実行
	Call asMain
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
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
	Dim xstrSrc		'検索フレームのSRC指定文字列
	Dim xintHeight	'上部フレームの高さ
	
	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
		
	'ユーザマスタをチェック
	If Not afCheckUserMaster Then
		'処理エラー
		Call asMessageHTML(99)
		Exit Sub
	End If	

	If apHonbuTousei = 1 Then
		xintHeight = 195
	Else
		xintHeight = 165
	End If
	
	'HTML作成	
%>

<frameset rows="<%= xintHeight%>px,*" frameborder="NO" border="0" framespacing="1" cols="*">
	<!--検索部分のファイル指定(上)-->
	<frame name="fraTop" scrolling="no" src="mymenutop.asp?hidHonbuTousei=<%=apHonbuTousei%>&hidWkTime=<%=request("hidWkTime")%>&hidTouseiKbn=<%=request("hidTouseiKbn")%>" marginheight="5px" marginwidth="5px">
	<!--一覧画面部分のファイル指定(下)-->
	<frame name="fraBottom" scrolling="no" src="null.asp" marginheight="5px" marginwidth="5px">
</frameset>

<!--フレームが使用できないブラウザでの処理-->
<noframes>
<body>
<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
</body>
</noframes>
</html>

<%
End Sub
%>
<%
Function afCheckUserMaster
'************************************************************************
'*  関数名　　: Function afCheckUserMaster() 
'*  版数　　　: 001
'*  機能概要　: ユーザマスタをチェック
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
	Dim xSql
	Dim xtemp
	
	afCheckUserMaster = False
	
	apHonbuTousei = 0
	
	if trim(session("ComType")) = CON_HONBU then
	
		xSql = "select ﾏｲﾒﾆｭｰ使用区分 from M_ユーザ "
		xSql = xSql & "where 企業CD=" & SESSION("ComCd")
		xSql = xSql & "  and ﾕｰｻﾞID='" & SESSION("LogonId") & "'"
		xSql = xSql & "  and ﾏｲﾒﾆｭｰ使用区分=2"  '本部統制ﾒﾆｭｰ
		xSql = xSql & "  and 利用者区分=" & CON_HONBU
		
		select case  cfGetSearchData(xSql,xtemp,true)
		case SQL_NG		   
			call csOutputLogTxt(err.number, "afCheckUserMaster(mymenutop.asp):" & err.Description & "【SQL】" & xSql, "Error","MyMenu")
			Call asMessageHTML(99)
			exit function
		case SQL_DATA_NONE 
		case SQL_SUCCESS
			apHonbuTousei = 1
		end select	
		
	end if
	
	afCheckUserMaster = True
	
End Function
%>

<%
Sub asMessageHTML(pResuleCd)
'************************************************************************
'*  関数名　　: Sub asMessageHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
%>
<SCRIPT Language="JavaScript">
<!--
function GotoKekka()
{
	top.location.href = "kekka.asp?resultCd=<% = pResuleCd %>";
}
-->
</SCRIPT>
<BODY OnLoad="GotoKekka();">
</BODY>
</HTML>
<%
End Sub
%>