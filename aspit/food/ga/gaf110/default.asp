<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 21.12.10 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : フレーム分割
'*  備考        :
'*  更新履歴    : 2001/09/20 Ver 001 版数を001とする  by 宮城
'*              : 2001/12/26 Ver 002 版数を002とする・日付のフォーマットエラー修正  by 宮城
'*              : 2002/03/14 Ver 003 更新押下時イベントを発生させる  by 宮城
'*              : 2002/04/10 Ver 004 現金金額のチェック修正＆更新押下時イベント修正  by 宮城
'*              : 2002/12/05 Rev 1.0.3   年度,月度,週CD取得部バグ修正  by 山村
'*              : 2003/03/26 Rev 1.1.3   支払内訳欄の「組」表示を「件」へ変更 by toho大森
'*              : 2004/10/04 Rev 4.10.4  チケットマスタが13件以上の場合のバグ修正 by 山村
'*              : 2007/02/19 Rev 7.2.19  決算日などの設定による年選択の不具合に対応 by 安倍
'*              : 2008/10/20 Rev 8.10.20 金種の桁数を3桁から4桁に変更 by 北原
'*              : 2009/10/02 Rev 9.10.2  入力制御対応、閉店店舗非表示対応　by 大庭
'*              : 2009/10/26 Rev 9.10.26 入力可能時刻による制御を追加 by 鈴木
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>売上日報入力</title>
</head>

<%
	SESSION("PROCID") = "GAF110"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	Call csCheckUseFunction(SESSION("PROCID"))	
	%>
	<frameset rows="130px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,450px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<%if Request("hidstart")=0 then%>
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp?hidstr=1&hidstart=0&hidTenpocd=0&hidDate=0" marginheight="5px" marginwidth="5px">
			<%else%>
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp?hidstr=<%=request("hidstr")%>&hidTenpocd=<%=request("hidTenpocd")%>&hidstart=1&hidDate=<%=request("hiddate")%>&nextjyoken=<%=request("nextjyoken")%>" marginheight="5px" marginwidth="5px">
			<%end if%>
			<!--コマンド部分のファイル指定(上右)-->
			<%if Request("hidstart")=0 then%>
			<frame name="fraCommand" scrolling="no" src="command.asp?hidstart=0&hidCommandPhase=0" marginheight="5px" marginwidth="5px">
			<%else%>
			<frame name="fraCommand" scrolling="no" src="command.asp?hidstart=1&hidCommandPhase=0&nextjyoken=<%=request("nextjyoken")%>" marginheight="5px" marginwidth="5px">
			<%end if%>
		</frameset>
		<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(上中)-->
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
