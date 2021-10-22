<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.10.22 -->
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
'*  更新履歴    : 2000/12/01 Ver 001 版数を001とする  by ?a?J
'*              : 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by ?N?c
'*              : 2002/04/24 Rev 1.1.0 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*              : 2003/03/19 Ver 003 企業CD8桁修正 by 不老
'*              : 2003/11/10 Rev 3.11.10 再発行時の明細件数を300件以内で制御 by 山村
'*              : 2004/02/13 Ver 4.2.13 操作監視履歴作成処理追加  by toho大森
'*              : 2004/03/10 Ver 4.3.10 操作監視履歴に検索完了時間を更新するように変更  by 山村
'*              : 2004/06/25 Ver 4.6.25 部門名表示対応  by toho大森
'*              : 2004/09/16 Ver 4.9.16 AR実行障害回避・レスポンス改善対応  by toho大森
'*              : 2004/11/29 Ver 4.11.29 ActiveReport2対応  by yamamura
'*              : 2006/05/31 Ver 6.6.12 レイアウト変更対応  by yamamura
'*              : 2007/05/14 Ver 7.5.14 FAX業者は出荷確定済み時も入出荷予定伝票から取得するように変更  by yamamura
'*              : 2009/05/12 Ver 9.5.12 FCオーナー企業名表示対応  by katahira
'*              : 2010/03/20 Ver 10.3.20 SVF化 by M.Iiduka
'*              : 2010/04/23 Ver 10.4.23 型変換エラーバグ対応 by M.Iiduka
'*              : 2010/05/13 Rev 10.5.13 業者情報の出力選択を追加 by 鈴木
'*              : 2011/05/23 Rev 11.5.23 CK在庫対応(企業機能追加) by 神田
'*              : 2011/09/14 Rev 11.9.14 仕入先ログイン時の金額非表示対応 by y.ikematsu
'*              : Rev 13.2.4 納品先情報の追加（広島駅弁対応）、WITH (NOLOCK)追加 by 高木
'*              : Rev 21.6.25 【保守対応】No.257 企業側納品明細書タイムアウト対応(help-6834) by tamura
'*              : Rev 21.10.22 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>納品明細書</title>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<%

	SESSION("PROCID") = "GJR080"

	'メイン
	Call asMain
	
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

%>
<frameset rows="200px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,455px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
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
