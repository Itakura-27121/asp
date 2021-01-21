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
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        : 
'*  更新履歴    : 2002/01/23 Ver 001 版数を001とする  by 高松
'*              : 2002/07/02 Rev 1.0.1 在庫締年月''を考慮  by 中本
'*              : 2005/04/06 Rev 5.4.6 配送センター対応  by toho大森
'*              : 2005/04/17 Rev 5.4.17 科目対応  by toho大森
'*              : 2005/05/19 Rev 5.5.19 未来日付チェック部バグ対応  by 山村
'*              : 2005/06/09 Rev 5.6.9 確定処理(振替数量・金額・単価)バグ対応  by toho大森
'*              : 2005/10/07 Rev 5.10.7 ﾛｸﾞの吐き出し、L_ﾛｸﾞへの登録部削除  by 山村
'*              : 2005/10/25 Rev 5.10.25 伝票発行日付も更新対象に改版  by 山村
'*              : 2005/11/25 Rev 5.11.25 初期表示時のレスポンスアップ by 山村
'*              : 2006/10/25 Rev 6.10.25 ﾋﾟｯｷﾝｸﾞ日対応 by 山村
'*              : Rev 21.1.21  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'************************************************************************
%>

<html>
<!-- Revision 21.1.21 -->
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title>本部振替未確定一覧</title>
</head>

<%
	SESSION("PROCID") = "GGF010"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="125px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	
		<frameset cols="*,120px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="15px" marginwidth="5px">
		</frameset>
		
		<!--明細部分のファイル指定(下)-->
		<frame name="fraMeisai" scrolling="auto" src="meisai.asp" marginheight="5px" marginwidth="5px">
	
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
