<%@ Language=VBScript %>
<% Option Explicit %>
<%
'*************************************************************
'  Revision 1.0.0 2001/09/17 by miyagi.
'*************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  版数			: 001
'*  機能概要		: フレーム
'*  備考			:
'*  更新履歴　　	: 2001/09/17 Ver 001 版数を001とする  by 宮城
'*  更新履歴　　	: 2001/12/21 Ver 002 版数を002とする・遷移先から戻り時のエラー修正  by 宮城
'*  更新履歴　　	: 2001/12/26 Ver 003 版数を003とする・日付のフォーマットエラー修正  by 宮城
'*  更新履歴　　	: 2002/04/22 Ver 004 曜日の初期表示・見出しのセルに全角Space  by 宮城
'*  更新履歴　　	: 2006/12/28 Rev 6.12.28 月度、年度判断部バグ修正  by 山村
'*  更新履歴　　	: 2009/10/06 Rev 9.10.06 閉店非表示対応  by 大庭
'************************************************************************
%>

<html>
<!--Revision 9.10.06-->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<title>売上入力</title>
</head>

<%
	Dim aplen
	Dim neTenpo
	
	SESSION("PROCID") = "GAf100"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

	%>
	<frameset rows="130px,1px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,440px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<%if request("hidstr") = 0 then%>
				<!--検索部分のファイル指定(上中)-->
				<frame name="fraKensaku" scrolling="no" src="kensaku.asp?hidstr=0&nextjyoken=0&neTenpo=0" marginheight="5px" marginwidth="5px">
			<%else
					aplen = len(request("nextjyoken")) - 11
					neTenpo = mid(request("nextjyoken"),12,aplen)
				%>	
				<!--検索部分のファイル指定(上中)-->
				<frame name="fraKensaku" scrolling="no" src="kensaku.asp?hidstr=1&nextjyoken=<%=request("nextjyoken")%>&neTenpo=<%=neTenpo%>" marginheight="5px" marginwidth="5px">
			<%end if%>
			<!--コマンド部分のファイル指定(上右)-->
			<!--<%'if request("hidstr") = 0%>-->
				<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
			<!--<%'else%>-->
				<frame name="fraCommand" scrolling="no" src="command.asp?hidDate=<%=request("hidDate")%>" marginheight="5px" marginwidth="5px">
			<!--<%'end if%>-->
		</frameset>
		<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(上中)-->
		<frame name="fraNUll" src="../null.asp"  scrolling="no" marginheight="0px" marginwidth="0px">
		<frameset rows="67px,*" frameborder="no" border="0" framespacing="0" cols="*">
			<frame name="fraMidashi" src="../null.asp"  scrolling="auto" marginwidth="5px" noresize>
			<frame name="fraList" scrolling="auto" src="../null.asp" marginheight="0px" marginwidth="5px">	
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
