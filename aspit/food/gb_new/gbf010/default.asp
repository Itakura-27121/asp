<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.4 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
'************************************************************************
'*  ファイル名	: default.asp
'*  機能概要		: 初期画面を表示
'*  備考			:
'*  更新履歴		: 2001/07/24 Ver 001 版数を001とする  by 田中
'*  更新履歴		: 2002/01/11 Ver 002 応援元・応援先ボタン追加  by 宮城
'*  更新履歴		: 2002/02/04 Ver 002 応援元・応援先ボタンにともなうリクエストエラー修正  by 宮城
'*  更新履歴		: 2002/02/07 Ver 002 応援先検索時の更新異常修正  by 宮城
'*  更新履歴　　　: 2002/02/07 Ver 002 応援先・応援元を同じフォーマットに修正  by 宮城
'*  更新履歴　　　: 2002/02/07 Rev 1.4.3 検索条件追加＆SQL文改造  by 宮城
'*  更新履歴　　　: 2002/02/22 Rev 1.5.4 退職者の表示範囲変更  by 宮城
'*  　　　　		 : 2002/04/26 Rev 1.6.4 年月の初期表示変更  by 中本
'*  　　　　		 : 2002/05/21 Rev 1.6.5 年月の初期表示修正・update.aspの応援元店舗表示修正  by 宮城
'*  　　　　		 : 2003/08/29 Rev 3.8.29 エラー表示時のＳＱＬ修正  by 藤田
'*  　　　　		 : 2003/09/22 Rev 3.9.22 店舗のソート順修正  by 山村
'*  　　　　		 : 2003/10/03 Rev 3.10.3 エラー表示時のSQｌ条件を日付を加味して作成  by 山村
'*                   : 2005/04/08 Rev 5.4.8 FC対応。B_応援Fに項目追加の対応。応援開始、終了時間の選択時間の
'*                                          リストボックスの間隔変更。B_勤怠締Fに店舗CD追加対応。入力時間の時間チェックの不具合に対応。
'*                                          by 後藤
'*                   : 2005/04/25 Ver.5.4.25 基本単価の算出に基本単価UP設定,基本単価UP設定区分を
'*                                           使用するように修正 by 後藤
'*  　　　　		 : 2005/07/08 Rev 5.7.8 旧応援データがエラーデータとなるバグ修正 by 山村
'*                  : 2005/09/10 Rev5.9.10 勤怠締制御機能追加に対応 by 安倍
'*                  : 2006/01/20 Rev 6.1.20 勤怠締制御、締チェック部バグ修正 by 山村
'*                  : 2006/01/25 Rev 7.1.25 時間給個別UP対応 by 香山
'*　　　　　　      : 2011/09/12 Rev 11.9.12 勤怠応援先人件費対応 by 橋本
'*　　　　　　      : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>応援入力</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	SESSION("PROCID") = "GBF010"
		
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
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="175px,*,65px">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,425px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(中)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
		<!--入力部分のファイル指定(下)-->
		<frame name="fraUpdate" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
