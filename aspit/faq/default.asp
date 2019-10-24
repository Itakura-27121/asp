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
'*  機能概要        : FAQ
'*  備考            :
'*  更新履歴        : 2009/09/11 新規作成 by Seike
'*  更新履歴　      : 2011/01/13 Rev 11.1.13 メール送信対応 by M.Iiduka
'*  更新履歴　      : 2011/01/26 Rev 11.1.26 iOS対応 by 神田
'*  更新履歴        : Rev 12.4.20 iOS5で表示されないバグを修正 by 田坂
'*  更新履歴        : Rev 14.10.22 セッションチェックが行われない不具合の対応 by 末永
'************************************************************************
%>

<!-- Revision 14.10.22 -->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>よくある質問</title>
</head>
<script type="text/javascript">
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
	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub
	
	'セッションの値設定
	Call cfSessionSet

	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(default.asp):データベース接続エラー " &  err.Description, "Error","FAQ")
		call asErrorHTML(99)
		exit sub
	end if

	'使用ﾃﾞﾊﾞｲｽ判断 add Rev 11.1.26
	Call csSessionSetLogonDevice()

%>
<frameset rows="200px,*" frameborder="0" border="0" framespacing="1">
	<%'■ヘッダ■%>
	<frame name="fraShokihead" src="Shokihead.asp" scrolling="no">
	<%'■よくある質問表示画面■%>
	<%Select Case Cstr(Trim(Session("LogonDevice")))%>
	<%Case G_CON_IPAD,G_CON_IPHONE	'iPad/iPhoneﾛｸﾞｵﾝ時はｽｸﾛｰﾙ可%>
		<frame name="fraYokuaru" src="Yokuaru.asp" scrolling="auto">
	<%Case Else%>
		<frame name="fraYokuaru" src="Yokuaru.asp" scrolling="no">
	<%End Select%>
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

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 版数を001とする by Seike
'************************************************************************
%>
	<script type="text/javascript">
	<!--
	    function GotoError() {
	        top.location.href = "error.asp?errorCd=<% = apintError %>";
	    }
	-->
	</script>
	<body OnLoad="GotoError();">
	</body>
<%
End Sub
%>