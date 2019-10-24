<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名      : default.asp
'*  機能概要    : フレーム
'*  備考        :
'*  更新履歴    : 2005/03/24 Ver 001 版数を001とする  by 元野
'*              : 2007/04/13 Rev7.4.16 発注締時間表示対応 by 安倍
'*              : 2010/04/01 Rev10.4.1 ＳＶＲ対応、FCｼﾞｰ対応、FCｻﾞｰ対応、閉店対応 by 宮本
'*              : Rev12.4.10 帳票表示速度改善 by 鈴木
'*				: 2012/12/21 Rev 12.12.21 帳票のポップアップ機能追加　by 渡邉
'*          　  : 2014/02/05 Rev 14.2.5 仕入先ログイン時、データ移行済み先を対象外とする by 内田
'************************************************************************
%>

<html>
<!-- Revision 14.2.5 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>

<title>配送確認カレンダ</title>
</head>

<%
	SESSION("PROCID") = "gmrc00"	
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub
	Call csCheckUseFunction("GMRC00")
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="175px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,400px,100px">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp?hidProcID=<%=Request("hidProcID")%>" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定-->
		<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
