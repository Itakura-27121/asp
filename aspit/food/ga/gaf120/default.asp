<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 21.12.10 -->

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : フレーム分割
'*  備考        :
'*  更新履歴    : 2001/09/20 Ver 001 版数を001とする  by 宮城
'*              : 2001/12/26 Ver 002 版数を002とする・日付のフォーマットエラー修正  by 宮城
'*              : 2004/07/29 Rev 4.7.29 業態別売上基本マスタ対応  by 山村
'*              : 2007/02/19 Rev 7.2.19 決算日などの設定による年選択の不具合に対応 by 安倍
'*              : 2007/07/30 Rev 7.7.30 日別時間Fの分の判定を変更 by 安倍
'*              : 2009/10/05 Rev 9.10.5 閉店店舗対応、入力制御処理追加 by 鈴木
'*              : 2009/10/26 Rev 9.10.26 入力可能時刻による制御を追加 by 鈴木
'*              : Rev 15.8.26  内税消費税の減算を削除 by 樋野
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<SCRIPT Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</SCRIPT>
<TITLE>売上時間別入力</TITLE>
</HEAD>

<%
	SESSION("PROCID") = "GAF120"
	
	'メイン
	Call asMain
%>

<%
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	Call csCheckUseFunction("GAF120")
	
	'HTML文作成
%>
<FRAMESET rows="130px,1px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<FRAMESET cols="*,450px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<FRAME name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<%If Request("hidstart")=0 Then%>
		<FRAME name="fraKensaku" scrolling="no" src="kensaku.asp?hidstr=1&hidstart=0&hidTenpocd=0&hidDate=0" marginheight="5px" marginwidth="5px">
		<%Else%>
		<FRAME name="fraKensaku" scrolling="no" src="kensaku.asp?hidstr=<%=request("hidstr")%>&hidTenpocd=<%=request("hidTenpocd")%>&hidstart=1&hidDate=<%=request("hiddate")%>&nextjyoken=<%=request("nextjyoken")%>" marginheight="5px" marginwidth="5px">
		<%End If%>
		<!--コマンド部分のファイル指定(上右)-->
		<%If Request("hidstart")=0 Then%>
		<FRAME name="fraCommand" scrolling="no" src="command.asp?hidstart=0&hidCommandPhase=0" marginheight="5px" marginwidth="5px">
		<%Else%>
		<FRAME name="fraCommand" scrolling="no" src="command.asp?hidstart=1&hidCommandPhase=0&nextjyoken=<%=request("nextjyoken")%>" marginheight="5px" marginwidth="5px">
		<%End If%>
	</FRAMESET>
	<FRAME name="fraNUll" src="../null.asp"  scrolling="no" marginheight="0px" marginwidth="0px">
	<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(上中)-->
	<FRAMESET rows="110px,*" frameborder="no" border="0" framespacing="0" cols="*">
		<FRAME name="fraMidashi" src="../null.asp"  scrolling="auto" marginwidth="5px" marginheight="1px" noresize>
		<FRAME name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="0px" marginwidth="5px">	
	</FRAMESET>	
</FRAMESET>

<!--フレームが使用できないブラウザでの処理-->
<NOFRAMES>
<BODY>
<P>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
</BODY>
</NOFRAMES>
</HTML>
<%
End Sub
%>
