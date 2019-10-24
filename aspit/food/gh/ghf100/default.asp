<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  機能概要　　　: 画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/13 Ver 001 版数を001とする  by 志藤
'*  更新履歴　　　: 2002/04/08 店舗仕入先マスタの優先順位でソート＆表示件数追加  by 宮城
'*  更新履歴　　　: 2002/05/29 Rev 1.3.3 配送部門時の金額を表示するように  by 宮城
'*  更新履歴　　　: 2002/06/06 Rev 1.4.3 当日納品対応  by 宮城
'*  更新履歴　　　: 2002/06/25 Rev 1.5.3 通常締時間終了後でも次の日の当日納品を可能に  by 宮城
'*  更新履歴　　　: 2002/07/03 Rev 1.6.3 締時間をまたぐ入力チェック  by 宮城
'*  更新履歴　　　: 2002/07/03 Rev 1.6.4 仕入先ｶﾚﾝﾀﾞが設定されている場合のバグ修正  by 山村
'*  更新履歴　　　: 2003/01/31 Rev 1.7.5 仕入先ｶﾚﾝﾀﾞが設定されている場合の設定方法統一  by 山村
'*  更新履歴　　　: 2003/06/24 Rev 3.6.24 ﾒﾆｭｰ表示分のｵﾌﾟｼｮﾝ追加  by 藤田
'*  更新履歴　　　: 2003/09/04 Ver 3.9.4 部門名を表示  by 山村
'*  更新履歴　　　: 2003/12/18 Ver 3.12.18 初期表示の考え方を修正  by 山村
'*  更新履歴　　　: 2004/02/25 Ver 4.2.25 カレンダ設定時のバグ修正  by 山村
'*  更新履歴　　　: 2004/08/26 Ver 4.8.26 監視ログ吐き出し、2重クリック防止追加  by 山村
'*  更新履歴　　　: 2005/02/23 Ver 5.5.18 配送部門,科目指定対応  by 山村
'*  更新履歴　　　: 2005/07/04 Ver 5.7.11 配送パターン対応  by 山村
'*  更新履歴　　　: 2005/10/17 Ver 5.10.17 レスポンス改善(わずかだけど･･)  by 山村
'*  更新履歴　　　: 2008/05/16 Rev 8.5.16 仕入先取引停止日判断追加 by 大庭
'*  更新履歴　　　: 2010/09/01 Rev 10.9.1 ユーザ単位での保存機能対応 by 山村
'*  更新履歴　　　: 2011/03/25 Rev 11.3.25 iPhone/iPad対応 by 神田
'*  更新履歴　　　: 2011/09/20 Rev 11.9.20 全部門登録対応 by y.ikematsu
'*  更新履歴　　　: Rev 11.11.10 ﾏﾙﾁ端末対応 by 神田
'*				  : Rev 12.1.31 未来の発注想定日を指定した際に締済の日が入力できるバグ修正 by 山村
'*  　　　　　　　: Rev 12.6.8 iPadで発注日切替時間以前に表示出来ないバグを修正 by 田坂
'*  　　　　　　　: Rev 12.8.10 発注コメント機能追加対応 by tamura
'*  　　　　　　　: Rev 12.12.18 明細ヘッダ固定化対応・WITH (NOLOCK)追加 by 吉村
'*  　　　　　　　: Rev 13.3.1   初期表示時のJavaScriptエラー対応 by 吉村
'*                : Rev 18.5.16 IISスクリプトタイムアウトエラーのため、SQL改善(help-2574) by 末永
'************************************************************************
Dim apstrTenpoCd
Dim apstrHacchuDay
Dim apstrBumonCd
Dim apstrHBunruiCd
Dim apstrTenpoHonbuFlg
Dim apstrZensyuRiyou
Dim apstrSyokiHyoji
Dim apstrMenuHyoji
Dim agstrWkTime				'ワークファイル登録用作成日時
Dim apstrKamokuCd
Dim apstrBumonInputKbn


	SESSION("PROCID") = "GHF100"	'Insert 2001/03/16(Fri) By Yamaguchi.
	'メイン
	Call asMain

	
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub

	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	if Session("Wk_ComType")="3" then
		Call csCheckUseFunction("GHF010")
	else
		Call csCheckUseFunction(SESSION("PROCID"))
	end if
	
	apstrTenpoCd		= Request("hidTenpoCd")
	apstrHacchuDay		= Request("hidHacchuDay")
	apstrBumonCd		= Request("hidBumonCd")
	apstrHBunruiCd		= Request("hidHBunruiCd")
	apstrTenpoHonbuFlg	= Request("hidTenpoHonbuFlg")
	apstrZensyuRiyou	= Request("hidZensyuRiyou")
	apstrSyokiHyoji     = Request("hidSyokiHyoji")
	apstrMenuHyoji      = Request("hidMenuHyoji")
	agstrWkTime			= Request("hidWkTime")					'ワークファイル登録用作成日時
	apstrKamokuCd       = Request("hidKamoku")
	apstrBumonInputKbn  = Request("hidBumonInputKbn")			'部門別入力区分

	if cstr(agstrWkTime) = "" then
		agstrWkTime = cfSetDatetime 
	end if


	'使用ﾃﾞﾊﾞｲｽﾁｪｯｸ
	If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
		'ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝﾛｸﾞｵﾝ時
		Call asMakeDefault_Tablet()
		Exit Sub
	End If
	'PCﾛｸﾞｵﾝ時
%>

<html>
<!-- Rev 18.5.16 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>発注状況一覧</title>
<SCRIPT Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</SCRIPT>
</head>
	<frameset rows="190px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,315px,100px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" 
				src="kensaku.asp?hidTenpoCd=<%= apstrTenpoCd %>&hidKamoku=<%= apstrKamokuCd %>&hidHacchuDay=<%= apstrHacchuDay %>&hidBumonCd=<%= apstrBumonCd %>&hidHBunruiCd=<%= apstrHBunruiCd %>&hidTenpoHonbuFlg=<%= apstrTenpoHonbuFlg %>&hidPhase=<%= Request("hidPhase")%>&hidWkTime=<%= agstrWkTime %>&hidZensyuRiyou=<%= apstrZensyuRiyou %>&hidSyokiHyoji=<%= apstrSyokiHyoji %>&hidMenuHyoji=<%= apstrMenuHyoji %>&hidBumonInputKbn=<%=apstrBumonInputKbn%>"
				marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="../null.asp" marginheight="15px" marginwidth="5px">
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
end sub
%>

<%
Sub asMakeDefault_Tablet()
'************************************************************************
'*  関数名　　: Sub asMakeDefault_Tablet() 
'*  版数　　　: 001
'*  機能概要　: Tabletﾛｸﾞｵﾝ時の処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Rev 11.3.25 新規作成 by 神田
'************************************************************************
Dim xUrl
Dim xHikisuu
Dim xselKensu

	Call csGetCookie

	'使用ﾃﾞﾊﾞｲｽﾁｪｯｸ
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄﾛｸﾞｵﾝ時
		xUrl = "meisai_ipad.asp"
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝﾛｸﾞｵﾝ時
		xUrl = "meisai_iphone.asp"
	End If

	xHikisuu = ""
	xHikisuu = xHikisuu & "?hidTenpoCd="		& apstrTenpoCd
	xHikisuu = xHikisuu & "&hidKamoku="			& apstrKamokuCd
	xHikisuu = xHikisuu & "&hidHacchuDay="		& apstrHacchuDay
	xHikisuu = xHikisuu & "&hidBaseDay="		& apstrHacchuDay
	If Request.Cookies("DefaultKensu") <> "" Then
		xHikisuu = xHikisuu & "&selKensu="		& Request.Cookies("DefaultKensu")
	Else
		xHikisuu = xHikisuu & "&selKensu=10"
	End If
	xHikisuu = xHikisuu & "&hidBumonCd="		& apstrBumonCd
	xHikisuu = xHikisuu & "&hidHBunruiCd="		& apstrHBunruiCd
	xHikisuu = xHikisuu & "&hidTenpoHonbuFlg="	& apstrTenpoHonbuFlg
	If Request("hidPhase") <> "" Then
		xHikisuu = xHikisuu & "&hidPhase="		& Request("hidPhase")
	End If
	xHikisuu = xHikisuu & "&hidWkTime="			& agstrWkTime
	xHikisuu = xHikisuu & "&hidZensyuRiyou="	& apstrZensyuRiyou
	xHikisuu = xHikisuu & "&hidSyokiHyoji="		& apstrSyokiHyoji
	xHikisuu = xHikisuu & "&hidMenuHyoji="		& apstrMenuHyoji
	
	Response.Redirect(xUrl & xHikisuu)

End Sub
%>
