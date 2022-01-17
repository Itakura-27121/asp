<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.17 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面表示
'*  備考        :
'*  更新履歴    : 2001/08/06 Ver 001 版数を001とする  by 山村
'*              : Rev 1.4.2 年月の初期表示変更  by 中本
'*              : Rev 1.5.2 日付の跨ぎチェック・検索 by 宮城
'*              : Rev 1.6.2 店舗起動時・勤怠修正区分＝１の場合は社員非表示 by 宮城
'*              : Rev 5.3.9 仕様変更 by nishimura
'*              : ①M_単価時間設定により、実働時間を計算する。
'*              : ②時間の丸め単位を追加する。(1,5,6,10分)
'*              : ③更新時に人件費を計算し、B_勤怠ﾌｧｲﾙに更新する。
'*              : ④項目を追加(ｶｳﾝﾄ１～３)。
'*              : ⑤勤怠締め判断を変更(店舗単位に締め処理が可能)
'*              : ⑥検索条件で、店舗未選択時に警告を表示。
'*              : Rev 5.6.27   締チェックバグ修正 by Yamamura
'*              : Rev 6.2.7    単価0の場合、UP計算をしない by toho大森
'*              : Rev 6.3.15   小数時の近似値表示を修正(8.2 → 8.199999等) by 山村
'*              : Rev 7.2.13   日給対応,特定単価(単価1～単価4)UP対応 by 山村
'*              : Rev 8.5.19   店舗subwinの選択が反映されないﾊﾞｸﾞ対応 by 大庭
'*              : Rev 10.9.13  休憩時間重複チェック対応＆単価切捨て対応 by 土井
'*              : Rev 10.10.6  ｴﾗｰ時背景色変更 by 神田
'*              : Rev 10.11.22 B_勤怠修正FへのInsert処理追加 by 土井
'*              : Rev 11.2.9   FCジー機能でエラー表示をした際に検索なしとなる不具合 by M.Iiduka
'*              : Rev 11.2.18  新規レコードの場合、祝祭日情報が取得できていなかったバグ修正 by 土井
'*              : Rev 11.5.17  ﾌﾟﾛｼｰｼﾞｬ[PB_勤怠ｻﾌﾞ更新]の追加 by 神田
'*              : Rev 11.9.5   勤怠応援先人件費対応 by 橋本
'*              : Rev 11.10.20 締制御されているラベル項目に対してシフト反映のバグ修正(社員とPAとで制御が異なる) by M.Iiduka
'*              : Rev 12.01.18 list.aspのｲﾝｸﾙｰﾄﾞﾌｧｲﾙを変更  by 西野
'*              : Rev 12.10.27 時間は小数第3位で四捨五入するように修正 by 神田
'*              : Rev 21.12.14 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'*              : Rev 22.1.17  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<html>

<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>勤怠入力</title>
</head>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>

<%
	SESSION("PROCID") = "GBF050"	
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
	<frameset rows="145px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,495px,105px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--ﾍｯﾀﾞｰ部指定(中)-->
			<frame name="fraSearch" scrolling="no" src="search.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部指定(下)-->
		<frame name="fraList" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
