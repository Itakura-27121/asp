<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 25.2.14 -->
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
'*  更新履歴    : 2006/01/17 Ver 001 版数を001とする  by toho大森
'*              : 2006/12/06 Ver 002 入金データ取得部修正  by 山村
'*              : 2007/03/16 Ver 7.3.16 アスピット請求対応  by 飯塚
'*              : 2007/06/15 Rev 7.6.15 1ページの最大明細行数の公倍数分行数がある場合に
'*              : 明細行が全て空白のページが出力されてしまう不具合に対応 by 安倍
'*              : 2009/04/24 Rev 9.4.24 アスピット請求改善 by 田中
'*              : 2010/01/07 Rev 10.1.7 前月再計算差額がない明細は出力しないように修正 by 鈴木
'*              : 2010/04/09 Rev 10.4.9 SVF化 by 鈴木
'*              : 2010/08/10 Rev 10.8.10 個別設定の出力を請求書名がある場合上位マスタを参照しないように変更 by 山村
'*              : 2010/10/19 Rev 10.10.19 出力条件・優先順位を検索条件に追加 by 田中
'*              : 2011/02/04 Rev 11.2.4 部署までの登録でも"様"が表示されてしまうバグ修正 by 鈴木
'*              : 2011/03/10 Rev 11.3.10 前月と通過額に差がある場合に請求額に差がなくても表示するように修正 by 鈴木
'*              : 2011/04/04 Rev 11.4.4 「0円のみ」を表示する場合に出ていなかったﾊﾞｸﾞ修正 by 土井
'*              : 2011/05/30 Rev 11.5.30 Web発行ﾁｪｯｸ時に個別設定が加味されていなかったﾊﾞｸﾞ修正 by 土井
'*              : Rev 15.7.22 No.15_024 請求業務改善対応 by 森川
'*              : Rev 15.8.19 No.15_024 請求業務改善(二次) 検索条件追加、請求マスタ履歴保持対応 by 森川
'*              : Rev 19.9.24 No.18_015 軽減税率対応(s-57)  by 吉村
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'*              : Rev 22.6.13  V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153）by 横尾
'*              : Rev 23.7.13  V2A9-467 アスピットからの請求書におけるレイアウト変更（s-1211） 適格請求書対応 by 山下
'*              : Rev 24.2.9  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'*              : Rev 25.2.14  V2A9-983 (食の安心リニューアル関連)ASPITからの請求における利用料計算機能追加 (s-1296) by 伊藤
'************************************************************************
%>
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
<title>請求書発行</title>
</head>
<%
	SESSION("PROCID") = "GDR060"
	
	'メイン
	Call asMain
%>

<%
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	' ユーザ使用制限チェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
%>
<frameset rows="300px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,640px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	<!--明細部分のファイル指定(下)-->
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
End Sub
%>
