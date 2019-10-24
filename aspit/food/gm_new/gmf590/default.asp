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
'*  ファイル名　  : default.asp
'*  版数　　　　　: 1.0.0
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/07/11 Ver 1.0.0 版数を001とする  by 志藤
'*  　　　　　　　: 2000/12/25 Ver 2.0.0 項目追加・削除  by 田代
'*  　　　　　　　: 2002/09/10 Ver 2.1.0 項目追加		   by 宮城
'*  　　　　　　　: 2002/10/15 Ver 2.2.0 項目追加(社員表示区分)		   by 宮城
'*  　　　　　　　: 2004/11/01 Ver 4.11.1 単価時間設定追加 by 元野
'*  　　　　　　　: 2005/02/23 Ver 5.3.29 項目追加・変更 by nishimura
'*  　　　　　　　: ①企業・業態・店舗単位に時間単価を設定。
'*  　　　　　　　: ②時間端数処理の丸め単位を追加。
'*               : 2005/04/11 Rev 5.4.11 削除ボタン追加
'*                                       業態・店舗の基本の単価他１時間帯設定
'*                                       リストからブランクをなくす。
'*                                       人件費まるめ区分～カウント3名称の
'*                                       表示をシフト項目の上に移動 by 後藤
'*				 : 2006/03/16 Ver 6.3.16 締日コンボのリスト項目不具合変更 by toho大森
'*               : 2006/05/11 Ver 6.5.11 従業員承認機能の設定項目追加
'*                                       単価時間設定マスタとの同期
'*                                       画面使用可能判定追加 by T.Yoshimura
'*               : 2006/12/22 Ver 6.12.26 項目『新旧勤怠管理区分』、『特定単価UP区分*』,LOG出力対応 追加　
'*               : 2007/11/29 Rev 7.11.29 必要人数計算区分に「全員配置」を追加 by 安倍
'*               : 2009/01/07 Rev 9.1.7 応援データ対応　ｂｙ東嶋
'*               : 2009/12/14 Rev 9.12.14 休憩自動打刻対応 by Seike
'************************************************************************
%>
<html>
<!--Revision 9.12.14 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>勤怠基本マスタ</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<%
	SESSION("PROCID") = "GMF590"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
'2006/05/10 Ver 6.5.11 by T.Yoshimura----BEGIN
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
'2006/05/10 Ver 6.5.11 by T.Yoshimura----END
	%>
	<frameset rows="84px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,100px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="10px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定-->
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
