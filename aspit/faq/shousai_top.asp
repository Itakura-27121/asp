<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名      : default.asp
'*  版数            : 001
'*  機能概要        : FAQ
'*  備考            :
'*  更新履歴        : 2009/09/11 新規作成 by Seike
'*  更新履歴　      : 2011/01/26 Rev 11.1.26 ｾｯｼｮﾝﾁｪｯｸ関数を変更 by 神田
'************************************************************************
%>
<!-- Revision 11.1.26 -->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>FAQ</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
	SESSION("PROCID") = "FAQ"
	'メイン
	Call asMain

    'データベース接続解除
	call cfCloseDatabase

Sub asMain()

	'セッションの値設定
	Call cfSessionSet

	'セッションチェック
''	If Not cfSessionChk Then Exit Sub
	If Not cfPortalSessionChk Then Exit Sub	

	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(Kensaku.asp):データベース接続エラー " &  err.Description, "Error","FAQ")
		call asErrorHTML(99)
		exit sub
	end if

%>
<frameset rows="300px,*" frameborder="0" border="0" framespacing="1"> 
	<frame name="fraIchiran" src="kensaku.asp" scrolling="no">
	<frame name="frashousai" src="null.asp" scrolling="no">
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

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 版数を001とする by Seike
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();">
	</body>
<%
End Sub
%>