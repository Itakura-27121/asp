<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2009/11/4 Rev 9.11.4 新規作成  by Seike
'*				  : 2010/07/12 Rev 10.7.12 検索条件の値渡しを追加　by 神田
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<html>
<!-- Revision 9.11.4 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>パターン詳細設定</title>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
	
function afKensaku()
{
	top.window.close();
}
	
-->
</script>
</head>

<%
	'メイン
	call Main

Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	call EDITHTML()

end sub
%>
<%
Sub EDITHTML()
%>	

	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="100px,*">
		<!--タイトル部分のファイル指定(上右)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--明細部分のファイル指定(中)-->
		<frame name="fraMeisai" scrolling="auto" src="patternmeisai.asp?hidPatternID=<%=Request("hidPatternID")%>&hidKensakuJouken=<%=Request("hidKensakuJouken")%>" marginheight="5px" marginwidth="5px">
	</frameset>
	
	<!--フレームが使用できないブラウザでの処理-->
	<noframes>
		<body>
			<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
		</body>
	</noframes>
	</html>
<%
end sub
%>