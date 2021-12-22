<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 21.12.22 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2000/07/12 Ver 1.0.0 版数を001とする  by 志藤
'*              : 2005/03/16 Ver 5.3.16 項目追加(基本単価,新基本単価,出退勤管理区分,
'*              :                       基本勤務時間0～7) by 後藤
'*              : 2005/04/21 Ver.5.4.21 障害対応(No.19) 0時間を選択できるように修正 by 後藤
'*              :                       障害対応(No.76) 下側のボタンで登録チェックするように修正
'*              : 2005/04/25 Ver 5.4.25 FC対応。
'*              :                       勤怠締チェックにB_勤怠締集計FとB_勤怠締Fの
'*              :                       店舗指定のファイルを使用するように修正
'*              :                                               by 後藤
'*              : 2006/05/18 Ver 6.5.18 管理区分の項目追加
'*              :                       従業員承認機能の実装
'*              :                       画面使用可能判定追加
'*              :                       改造部分のFC対応 by T.Yoshimura
'*              : 2007/01/25 Ver 7.1.25 項目追加(単価UP適用区分,新単価UP適用区分,日給,新日給)
'*              :                                                             by 姫原
'*              : 2007/11/29 Rev 7.11.29 シフトパターンでのシフト時間選択機能追加 by 安倍
'*              : 2009/12/15 Rev 9.12.15 休憩自動打刻対応 by Seike
'*              : 2010/07/22 Rev 10.7.22 選択社員店舗情報取得時バグ修正(新規は処理不要) by M.Iiduka
'*              : Rev 21.12.22 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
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
<title>従業員マスタ</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<%
	SESSION("PROCID") = "GMF610"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
'2006/05/12 Ver 6.5.18 by T.Yoshimura----BEGIN
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
'2006/05/12 Ver 6.5.18 by T.Yoshimura----END
	%>
	<frameset cols="252px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset rows="*,65px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--検索部分のファイル指定(左上)-->
			<frame name="fraList" scrolling="auto" src="../null.asp"  marginheight=5px marginwidth=5px>
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraCommand" scrolling="no" src="../null.asp"  marginheight=5px marginwidth=5px>
		</frameset>
		<frameset rows="80px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(右上)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
			<!--明細部分のファイル指定(右)-->
			<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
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
