<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 24.1.18 -->

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/05/21 Ver 001 版数を001とする  by 山村
'*                : 2002/05/17 Ver 3.0.0 検索条件・集計区分の追加	  by 宮城
'*                : 2002/07/09 Ver 3.1.0 集計条件項目を選択できるように変更  by 宮城
'*                : 2002/11/29 Ver 3.2.0 ﾌｧｲﾙ名称をﾃｰﾌﾞﾙ名以外で設定できるように変更  by 山村
'*                : 2003/01/14 Ver 3.3.0 検索対象期間を過去１年分追加  by 山村
'*                : 2003/07/10 Ver 3.7.10 ソート条件変更  by 山村(最終調整 toho大森)
'*                : 2004/02/03 Ver 4.2.3 自由に設定できるようにdisableを削除  by 山村
'*                : 2004/06/22 Ver 4.6.22 店舗DL対応  by toho大森
'*                : 2004/10/07 Ver 4.10.7 TEMP保存先の変更  by 山村
'*                : 2004/10/08 Ver 4.10.8 FC対応  by 山村
'*                : 2006/02/06 Ver 6.2.6 勤怠集計DL対応  by toho大森
'*                : 2007/08/28 Rev 7.8.28 店舗ログイン時に集計ダウンロード不具合対応 by 安倍
'*                : 2008/01/31 Rev 8.1.31 管理者のみ範囲指定：過去10年できるよう修正 by M.Iiduka
'*                : 2010/05/10 Rev 10.5.10 SVR機能追加 by 田坂
'*                : 2011/03/29 Rev 11.3.29 発注テーブル対応 by 宮本
'*                : 2011/05/11 Rev 11.5.11 配送部門がない場合に発注のDLができないバグ修正 by 山村
'*                : 2011/12/08 Rev 11.12.08 曜日選択対応 by 酒匂
'*                : Rev 12.11.26 ﾊﾞｸﾞ修正（PT T-Point対応） by 高木
'*                : Rev 15.5.27  ｼﾞｰ、SVR機能にて管理対象店舗以外のﾃﾞｰﾀもDLされるバグ対応 by 高木
'*                : Rev 16.2.22  No.15_087 ＣＳＶＤＬのＤＬ項目追加 by 高木
'*                : Rev 16.4.7  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*                : Rev 17.4.6  No.17_017 汎用CSVダウンロードの制御 DL件数チェック追加 by 樋野
'*                : Rev 19.3.7  仕入先ログイン時、 「全選択」「全選択解除」ボタンを表示 by 末永
'*                : Rev 19.8.28 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 鈴木
'*                : Rev 20.1.14  No.34 店舗価格、本部価格の表示の改修（s-1014） by 川村
'*                : Rev 23.06.20 V2A9-488トーホー様買掛システム（1次フェーズ） by 山下
'*                : Rev 24.1.17 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 山下
'*                : Rev 24.3.25 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263）本番リリース後修正 by 山下
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>ダウンロード</title>
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</SCRIPT>
<%
	SESSION("PROCID") = "GMF510"	
	'メイン
	call asMain
	
Sub asMain()
Dim xPhase

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))

	'店舗ユーザはマスタDL不可とする－Ver 4.6.22
	if cint(Session("Wk_ComType"))=cint(CON_TENPO) then 
		xPhase=2
	else
		xPhase=1
	end if
%>
	<frameset  cols="310px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
	<!--検索部分のファイル指定(左上)-->
		<frame name="fraList" scrolling="auto" src="list.asp?hidPhase=<%=xPhase%>" marginheight=5px marginwidth=5px>
			<frameset rows="75px,*" frameborder="YES" border="1" framespacing="1" cols="*">
				<frameset cols="*,110px" frameborder="YES" border="1" framespacing="1" rows="*">
					<!--タイトル部分のファイル指定(右上)-->
					<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
					<!--コマンドボタン部分のファイル指定(左下)-->
					<frame name="fraCommand" scrolling="no" src="command.asp" marginheight=5px marginwidth=5px>
				</frameset>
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
