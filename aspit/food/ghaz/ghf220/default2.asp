<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: default2.asp
'*  版数			: 001
'*  機能概要		: フレーム分割
'*  備考			:
'*  更新履歴		: 2005/10/07 Rev 5.10.7 版数を001とする  by toho大森
'*  　　　　　		: Rev 13.2.8 「GHF220」の場合、ﾌｧｲﾙ名"hattyu***.csv"を許可する by 高木
'************************************************************************
%>

<html>
<!-- Revision 13.2.8 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>発注データアップロード</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	%>
		<frameset rows="130px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<frameset cols="*,120px" frameborder="YES" border="1" framespacing="1" cols="*">
				<!--タイトル部分のファイル指定(上左)-->
				<frame name="fraTitle" scrolling="no" src="title2.asp" marginheight="5px" marginwidth="5px">
				<!--コマンド部分のファイル指定(上右)-->
				<frame name="fraCommand" scrolling="no" src="command2.asp" marginheight="5px" marginwidth="5px">
			</frameset>
			<!--明細部分のファイル指定(下)-->
				<frame name="fraMeisai"
				 noresize src="meisai2.asp?hidUser=<%=Request("hidUser")%>&hidSESSIONID=<%=Request("hidSESSIONID")%>&hidFileNM=<%=Request("hidFileNM")%>&hidKensuu=<%=Request("hidKensuu")%>&hidSort=<%=Request("hidSort")%>&hidMeisai=<%=Request("hidMeisai")%>"
				 marginheight="5px" marginwidth="5px">
			</frameset>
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
