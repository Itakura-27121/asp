<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
%>
<!-- Revision Rev 12.5.17 -->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/01 Ver 001 版数を001とする  by 志藤
'*  更新履歴　　　: 2003/03/11 Rev 1.0.1 納品日のバグ修正(年が2000～2002固定になっている)  by 山村
'*  更新履歴　　　: 2003/06/25 Rev 3.6.25 納品日取得方法変更  by 山村
'*  更新履歴　　　: 2003/06/25 Rev 3.12.16 発注ﾘｰﾄﾞﾀｲﾑの使用部修正  by 山村
'*  更新履歴　　　: 2003/06/25 Rev 4.9.15 納品日取得部修正  by 山村
'*  更新履歴　　　: 2005/05/18 Rev 5.5.18 部門／科目対応  by toho大森
'*  更新履歴　　　: 2005/05/23 Rev 5.5.23 半製品の数量をデータとして残すように変更  by 山村
'*  更新履歴　　　: 2005/06/08 Rev 5.6.8 計算結果クリア機能追加  by toho大森
'*  更新履歴　　　: 2005/06/21 Rev 5.6.21 計算結果クリア機能バグ修正  by toho大森
'*  更新履歴　　　: 2005/06/22 Rev 5.6.22 計算結果削除機能追加  by toho大森
'*  更新履歴　　　: 2005/06/29 Rev 5.6.29 計算結果クリア機能隠蔽  by toho大森
'*  更新履歴　　　: 2005/07/05 Rev 5.7.5 配送部門対応  by toho大森
'*  更新履歴　　　: 2005/09/22 Rev 5.9.22 終了時の文言修正  by toho大森
'*  更新履歴　　　: 2005/09/22            店舗区分が店以外はメニュー起動させる  by toho大森
'*  　　　　　　　: 2008/11/05 Rev 8.11.5 初期表示時、検索結果(なし)が別ｳｨﾝﾄﾞｳで表示されるバグ対応 by M.Iiduka
'*              　: 2009/04/01 Rev 9.4.1 join条件、ﾒﾆｭｰCD⇒ﾒﾆｭｰCDX by M.Iiduka
'*          　    : 2010/05/25 Rev 10.5.25 当日納品がある場合の不具合対応 by M.Iiduka
'*          　    : 2010/12/21 Rev 10.12.21 ユーザID別初期値対応 by Yamamura
'*				  : 2011/04/22 Ver 11.4.22 検索条件「ﾒﾆｭｰ分類1・2」の追加 by 高木
'*				  : Rev 11.6.30 検索対象の企業食材が半製品の場合にエラーになるバグ修正　by takaki 
'*                : Rev 12.5.17 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
	SESSION("PROCID") = "GHF030"	'Insert 2001/03/16(Fri) By Yamaguchi.
	'メイン
	call asMain
	
Sub asMain()
Dim apstrTenpoCd
Dim apstrHacchuDay
Dim apstrBumonCd

'項目追加：週間発注入力(メニュー計算)用
Dim apstrHacchuKubun
Dim apstrTenpoHonbuFlg
Dim apintChangeYoubi
Dim apintBaseYoubi
Dim apstrSyokiHyoji
Dim apstrKamokuCd		'科目追加

Dim apstrTime
Dim apstrTempTbl()
Dim xTemp

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	If Session("Wk_ComType") = "3" Then
		Call csCheckUseFunction("GHF010")
	Else
		Call csCheckUseFunction(SESSION("PROCID"))
	End If

	if Request("hidTenpoCd") = "" then
		'店舗起動の時のみ直接プログラム起動可能
'		xStr = "SELECT H_発注方法管理F.規定部門CD, H_発注方法管理F.規定発注分類,M_店舗.店舗CD "
'		xStr = xStr & "FROM M_店舗 LEFT JOIN H_発注方法管理F ON (M_店舗.店舗CD = H_発注方法管理F.店舗CD) AND "
'		xStr = xStr & "(M_店舗.企業CD = H_発注方法管理F.企業CD) "
'		xStr = xStr & "WHERE M_店舗.企業CD = " & Session("wk_ComCD") & " "
''		xStr = xStr & "AND M_店舗.店舗CD = " & Session("wk_BrcCD") & " AND M_店舗.店舗区分 = 0"
'		xStr = xStr & "AND M_店舗.店舗CD = " & Session("wk_BrcCD") & " AND M_店舗.店舗区分 <> 1"
		'Rev 10.12.21 yamamura -s
		xStr = "SELECT IsNull(H_発注方法管理F_USER.規定部門CD,H_発注方法管理F.規定部門CD),"
		xStr = xStr & "IsNull(H_発注方法管理F_USER.規定発注分類,H_発注方法管理F.規定発注分類),"
		xStr = xStr & "M_店舗.店舗CD "
		xStr = xStr & "FROM M_店舗 "
		xStr = xStr & "LEFT JOIN H_発注方法管理F" 
		xStr = xStr & "  ON M_店舗.店舗CD = H_発注方法管理F.店舗CD"
		xStr = xStr & " AND M_店舗.企業CD = H_発注方法管理F.企業CD "
		xStr = xStr & " AND H_発注方法管理F.設定ﾕｰｻﾞID = ''"
		xStr = xStr & "LEFT JOIN H_発注方法管理F H_発注方法管理F_USER" 
		xStr = xStr & "  ON M_店舗.店舗CD = H_発注方法管理F_USER.店舗CD"
		xStr = xStr & " AND M_店舗.企業CD = H_発注方法管理F_USER.企業CD "
		xStr = xStr & " AND H_発注方法管理F_USER.設定ﾕｰｻﾞID = '" & Session("LogonID") & "'"
		xStr = xStr & "WHERE M_店舗.企業CD = " & Session("wk_ComCD") & " "
		xStr = xStr & "AND M_店舗.店舗CD = " & Session("wk_BrcCD") & " AND (M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2)"
		'Rev 10.12.21 yamamura -e
		select case cfMkArraySearchData(xStr,xTemp,apstrTempTbl,True)
		case SQL_SUCCESS
			apstrTenpoCd = apstrTempTbl(2,0)
			if isnull(apstrTempTbl(0,0)) = true then
				apstrBumonCd = 0
			else
				apstrBumonCd = apstrTempTbl(0,0)
			end if
			'M_ｺﾝﾄﾛｰﾙからデータ取得
			xStr = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
			select case cfGetSearchData(xStr,xTemp,True)
			case SQL_DATA_NONE,SQL_NG
			'エラー
				%>
				<script Language="JavaScript">
				<!--
				function GotoError()
				{
					top.location.href = "error.asp?errorCd=99";
				}
				-->
				</script><body OnLoad="GotoError();"></body>
				<%
				exit sub
			end select
			'発注日設定
			apstrTime = cfSetDatetime()
			if cstr(xTemp) > cstr(mid(apstrTime,12,5)) then
			'システム日付－1
				apstrHacchuDay = left(dateadd("d",-1,apstrTime),10)
			else
			'システム日付
				apstrHacchuDay = left(apstrTime,10)
			end if
		case SQL_DATA_NONE,SQL_NG
		'本部起動なのでエラー(ありえないけど)
			%>
			<script Language="JavaScript">
			<!--
			function GotoError()
			{
				top.location.href = "error.asp?errorCd=99";
			}
			-->
			</script><body OnLoad="GotoError();"></body>
			<%
			exit sub
		end select
	else
		apstrTenpoCd		= Request("hidTenpoCd")
		apstrHacchuDay		= Request("hidHacchuDay")
		apstrBumonCd		= Request("hidBumonCd")
	end if

	'部門選択チェック
	xStr = ""
	xStr = xStr & "SELECT 部門名称"
	xStr = xStr & "  FROM M_部門"
	xStr = xStr & " WHERE 企業CD = " & Session("wk_ComCD")
	xStr = xStr & "   AND 店舗CD = " & apstrTenpoCd
	xStr = xStr & "   AND IsNull(M_部門.終了日付,'9999/99/99') >='" & format(now,"yyyy/mm/dd") & "'"
	If CInt(apstrBumonCd) = 0 Then
		If cfGetSearchData(xStr, xTemp, True) = SQL_SUCCESS Then
			'部門が存在する場合
			Response.Redirect("../ghf010/default.asp?pPop=1")
		End If
	Else
		xStr = xStr & "   AND 部門CD = " & apstrBumonCd
		If cfGetSearchData(xStr, xTemp, True) <> SQL_SUCCESS Then
			'部門が存在しない場合
			Response.Redirect("../ghf010/default.asp?pPop=1")
		End If
	End If

	'項目追加：週間発注入力(メニュー計算)用
	apstrHacchuKubun		= Request("hidZensyuRiyou")
	apstrTenpoHonbuFlg		= Request("hidTenpoHonbuFlg")
	apintChangeYoubi		= Request("hidChangeYoubi")
	apintBaseYoubi			= Request("hidBaseYoubi")
	apstrSyokiHyoji			= Request("hidSyokiHyoji")

	apstrKamokuCd		= Request("hidKamoku")	'科目追加
	if apstrKamokuCd = "" or isnull(apstrKamokuCd) then apstrKamokuCd = 0
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title>ﾒﾆｭｰ食材計算</title>
	<SCRIPT Language="JavaScript">
	<!--
	history.forward();	//ブラウザの戻るボタンを無効化
	-->
	</SCRIPT>
	</head>
	<frameset rows="210px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,400px,100px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<% '項目追加：週間発注入力(メニュー計算)用 %>
			<frame name="fraKensaku" scrolling="no" 
			src="kensaku.asp?hidTenpoCd=<%= apstrTenpoCd %>&hidHacchuDay=<%= apstrHacchuDay %>
			&hidBumonCd=<%= apstrBumonCd %>&hidKamoku=<%= apstrKamokuCd %>
			&hidHBunruiCd=<%= Request("hidHBunruiCd") %>											<%'--- 発注分類追加%>
			&hidZensyuRiyou=<%= apstrHacchuKubun %>&hidTenpoHonbuFlg=<%= apstrTenpoHonbuFlg %>
			&hidBaseYoubi=<%= apintBaseYoubi %>&hidChangeYoubi=<%= apintChangeYoubi %>
			&hidSyokiHyoji=<%= apstrSyokiHyoji %>"
			marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="15px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(下)-->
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
