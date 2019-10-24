<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : default.asp
'*  版数　　　: 001
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/08/23 Ver 001 版数を001とする  by 東嶋
'*  更新履歴　: 2001/12/17 Ver 002 版数を002とする・一件だけの更新時のエラー修正  by 宮城
'*  更新履歴　: 2001/12/27 Ver 003 版数を003とする・日付のフォーマットエラー修正  by 宮城
'*  更新履歴　: 2002/01/23 Ver 004 版数を004とする・見出し下部の空白除去  by 宮城
'*  更新履歴　: 2007/03/08 Ver 7.3.8 項目「客数」の追加 by 飯塚
'*  更新履歴  : 2009/10/16 Rev 9.10.16 入力制御対応  by Seike
'*            : 2009/10/26 Rev 9.10.26 入力可能時刻による制御を追加 by 鈴木
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!-- Revision 9.10.26 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<script language="JavaScript">
<!--

	//ブラウザの戻るボタンを無効化
	history.forward();
	
-->
</script>
<title>売上客層別入力</title>
</head>

<%
	SESSION("PROCID") = "gaf140"	
	
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	%>
	<frameset rows="130px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="260px,*,130px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<%if Request("hidstart")=0 then%>
			<frame name="fraList" scrolling="no" src="list.asp?hidstr=1&hidstart=0&hidTenpocd=0&hidDate=0" marginheight="5px" marginwidth="5px">
			<%else%>
			<frame name="fraList" scrolling="no" src="list.asp?hidstr=<%=request("hidstr")%>&hidTenpocd=<%=request("hidTenpocd")%>&hidstart=1&hidDate=<%=request("hiddate")%>&nextjyoken=<%=request("nextjyoken")%>" marginheight="5px" marginwidth="5px">
			<%end if%>
			<!--コマンド部分のファイル指定(上右)-->
			<%if Request("hidstart")=0 then%>
			<frame name="fraCommand" scrolling="no" src="command.asp?hidstart=0&hidCommandPhase=0" marginheight="5px" marginwidth="5px">
			<%else%>
			<frame name="fraCommand" scrolling="no" src="command.asp?hidstart=1&hidCommandPhase=0&nextjyoken=<%=request("nextjyoken")%>" marginheight="5px" marginwidth="5px">
			<%end if%>
		</frameset>
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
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
