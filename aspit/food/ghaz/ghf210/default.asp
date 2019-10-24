<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="UserActionLog.asp"-->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  機能概要	: メイン
'*  備考		:
'*  更新履歴	: 2005/03/20 Ver 001 版数を001とする  by toho大森
'*				: 2005/05/09 Rev 5.5.9 科目・配送部門対応  by toho大森
'*				: 2005/06/13 Rev 5.6.13 基点日設定追加対応(翌日)  by toho大森
'*				: 2005/06/20 Rev 5.6.20 金額計算時に発注入数を加味するように修正  by toho大森
'*				: 2005/06/22 Rev 5.6.22 更新対象ワークを変更  by toho大森
'*				: 2005/06/27 Rev 5.6.27 食材計算分のみを既定に  by toho大森
'*				: 2005/06/28 Rev 5.6.28 金額計算時に発注入数を加味するように修正⇒バグ対応  by toho大森
'*				: 2005/07/08 Rev 5.7.8 新旧配送パターン対応  by toho大森
'*				: 2005/09/22 Rev 5.9.22 メニューからの直接起動エラー対応  by toho大森
'*				: 2006/05/25 Rev 6.5.25 H_発注方法管理Fの基点曜日、切替曜日がNULL登録されている場合にエラーと
'*				:                       なっていた不具合に対応
'*				: 2008/11/05 Rev 8.11.5 配送ｾﾝﾀｰの配送ﾊﾟﾀｰﾝに対して店舗-配送設定がない場合、処理終了するバグ対応 by M.Iiduka
'*				: 2009/10/21 Rev 9.10.21 当日発注の締時間取得ができない場合のバグ修正 by yamamura
'*				: 2011/03/09 Rev 11.3.9 配送部門が存在する場合に発注数が正しく取得できないバグ修正 by 鈴木
'*				: 2011/05/06 Rev 11.5.6	検索部にｶﾚﾝﾀﾞｰを追加、明細部に在庫数を追加表示 by 高木
'*				: Rev 12.6.1 業態発注分類を選択して計算値セットでエラーとなるバグ修正 by 鈴木
'*              : Rev 12.6.26 発注ログ出力 by 鈴木
'*              : Rev 13.2.26 店舗仕入先選択が存在しない店舗の場合、発注入力において配送センター発注も含め検索無しとなるバグ修正
'*              :             配送部門で当日納品設定が存在する場合に発注可能な納品日でも入力できないバグ修正  by 鈴木
'************************************************************************
%>
<html>
<!-- Revision 13.2.26 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>週間発注入力(ﾒﾆｭｰ計算)</title>
</head>

<%
	SESSION("PROCID") = "GHF210"
	
	'ﾒｲﾝ処理
	Call asMain
	
Sub asMain()

	Dim aplngTenpoCd		'店舗CD
	Dim apstrTenpoNm		'店舗名
	Dim apstrBaseDay		'基点日
	Dim apstrHattyuDay		'発注日
	Dim aplngBumonCd		'部門CD

	Dim aplngKamokuCd		'科目CD

	Dim aplngHBunruiCd		'発注分類CD
	Dim apintTenpoKbn		'店舗区分
	Dim apintZensyu			'前週表示区分
	Dim apintBaseYoubi		'基点曜日
	Dim apintChangeYoubi	'切替曜日
	Dim apintDefDisp		'初期表示
	Dim apintDateSpan		'日付間隔(Temp)
	Dim apintDateSpan2		'日付間隔(Temp)
	Dim apstrWkTime			'ﾜｰｸ日付

	Dim apstrTempTbl()		'Temp配列
	Dim xTemp				'Temp変数

	'ｾｯｼｮﾝの値設定
	call cfSessionSet
	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	apstrWkTime = Format(now(),"yyyy/mm/dd") & " " & Format(now(),"hh:nn:ss")
	
'	if Request("hidTenpoCd") = "" then
	if Request("hidChangeYoubi") = "" then	'メニューから起動の場合、週間発注は店舗CDなしだが食材計算ではセットされるので切替曜日で判断
	'ﾒﾆｭｰより直接起動時
		xStr = "SELECT M_店舗.店舗名称,"
		xStr = xStr & "M_店舗.店舗区分,"
		xStr = xStr & "IsNull(H_発注方法管理F_USER.規定部門CD,H_発注方法管理F.規定部門CD),"
		xStr = xStr & "CASE WHEN IsNull(H_発注方法管理F_USER.既定発注分類種別,H_発注方法管理F.既定発注分類種別)=0 THEN CONVERT(VARCHAR,IsNull(H_発注方法管理F_USER.規定発注分類,H_発注方法管理F.規定発注分類)) ELSE '1' + RIGHT('0000' + CONVERT(VARCHAR,IsNull(H_発注方法管理F_USER.規定発注分類,H_発注方法管理F.規定発注分類)),4) END,"
		xStr = xStr & "IsNull(H_発注方法管理F_USER.規定発注区分,H_発注方法管理F.規定発注区分),"
		xStr = xStr & "IsNull(H_発注方法管理F_USER.切替曜日,H_発注方法管理F.切替曜日),"
		xStr = xStr & "IsNull(H_発注方法管理F_USER.基点曜日,H_発注方法管理F.基点曜日),"
		xStr = xStr & "IsNull(H_発注方法管理F_USER.初期表示,H_発注方法管理F.初期表示) "	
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
	
		select case cfMkArraySearchData(xStr,xTemp,apstrTempTbl,True)
		case SQL_SUCCESS
			aplngTenpoCd = Session("wk_BrcCD")
			apstrTenpoNm = apstrTempTbl(0,0)
			apintTenpoKbn = apstrTempTbl(1,0)
			if isNull(apstrTempTbl(2,0)) then
				aplngBumonCd = 0

				aplngHBunruiCd = 0
				apintZensyu = 0
				apintChangeYoubi = 1
				apintBaseYoubi = 2
				apintDefDisp = 1
			else	
				aplngBumonCd = apstrTempTbl(2,0)

				aplngHBunruiCd = apstrTempTbl(3,0)
				apintZensyu = apstrTempTbl(4,0)
				apintChangeYoubi = apstrTempTbl(5,0)
				apintBaseYoubi = apstrTempTbl(6,0)
				if aplngHBunruiCd<>"0" then
					apintDefDisp = apstrTempTbl(7,0)
				else
					apintDefDisp = 1
				end if
			end if
			'M_ｺﾝﾄﾛｰﾙからﾃﾞｰﾀ取得
			xStr = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
			select case cfGetSearchData(xStr,xTemp,True)
			case SQL_DATA_NONE,SQL_NG
			'ｴﾗｰ
				call asErrorHTML
				exit sub
			end select
			'発注日設定
			if cstr(xTemp) > cstr(mid(apstrWkTime,12,5)) then
			'ｼｽﾃﾑ日付－1
				apstrHattyuDay = Format(dateadd("d",-1,apstrWkTime),"yyyy/mm/dd")
			else
			'ｼｽﾃﾑ日付
				apstrHattyuDay = Format(apstrWkTime,"yyyy/mm/dd")
			end if
		case SQL_DATA_NONE,SQL_NG
			call asErrorHTML
			exit sub
		end select

	else
		aplngTenpoCd		= Request("hidTenpoCd")
		apstrTenpoNm		= Request("hidTenpoNm")
		apstrHattyuDay		= Request("hidHacchuDay")
		aplngBumonCd		= Request("hidBumonCd")
		aplngHBunruiCd		= Request("hidHBunruiCd")
		if aplngHBunruiCd = "" then
			aplngHBunruiCd = 0
		end if
'		apintTenpoKbn		= Request("hidTenpoHonbuFlg")

		xStr = "SELECT M_店舗.店舗区分 FROM M_店舗 " & _
			   "WHERE M_店舗.企業CD = " & Session("wk_ComCD") & " " & _
			   " AND M_店舗.店舗CD = " & aplngTenpoCd
		if cfGetSearchData(xStr,apintTenpoKbn,True) <> SQL_SUCCESS then
			call asErrorHTML
			exit sub
		end if

		apintZensyu			= Request("hidZensyuRiyou")
		If Request("hidChangeYoubi") = "" Then
			apintChangeYoubi = 0
		Else
			apintChangeYoubi	= Request("hidChangeYoubi")
		End If
		If Request("hidBaseYoubi") = "" Then
			apintBaseYoubi = 0
		Else
			apintBaseYoubi		= Request("hidBaseYoubi")
		End If
		apintDefDisp		= Request("hidSyokiHyoji")
	end if

	'科目追加
	aplngKamokuCd		= Request("hidKamoku")

	'部門選択チェック
	if cint(aplngBumonCd) = 0 then
		xStr = " SELECT 部門名称 FROM M_部門 " & _
			   " WHERE 企業CD = " & Session("wk_ComCD") & _
			   " AND 店舗CD = " & aplngTenpoCd 
		if cfGetSearchData(xStr,xTemp,True)=SQL_SUCCESS then
		'部門が存在する場合
			Response.Redirect("../ghf010/default.asp?pPop=1")
		end if
	else
		xStr = " SELECT 部門名称 FROM M_部門 " & _
			   " WHERE 企業CD = " & Session("wk_ComCD") & _
			   " AND 店舗CD = " & aplngTenpoCd & _
			   " AND 部門CD = " & aplngBumonCd 
		if cfGetSearchData(xStr,xTemp,True)<>SQL_SUCCESS then
		'部門が存在しない場合
			Response.Redirect("../ghf010/default.asp?pPop=1")
		end if
	end if
	
	'切替日と基点日の差を算出
	apintDateSpan = cint(WeekDay(apstrHattyuDay))-cint(apintChangeYoubi)
	if cint(apintDateSpan) < 0 then
		apintDateSpan = cint(apintDateSpan) + 7 
	end if
	apintDateSpan2 = cint(apintBaseYoubi)-cint(apintChangeYoubi)
	if cint(apintDateSpan2) < 0 then
		apintDateSpan2 = cint(apintDateSpan2) + 7
	end if
	
	'基点日の算出
	apintDateSpan = cint(apintDateSpan2) - cint(apintDateSpan)

	'当日・前日・前々日・翌日 → 追加
	select case cint(apintBaseYoubi)
	case 10
		apstrBaseDay = Format(apstrHattyuDay,"yyyy/mm/dd")
	case 11
		apstrBaseDay = Format(dateadd("d",-1,apstrHattyuDay),"yyyy/mm/dd")
	case 12
		apstrBaseDay = Format(dateadd("d",-2,apstrHattyuDay),"yyyy/mm/dd")
	case 13
		apstrBaseDay = Format(dateadd("d",1,apstrHattyuDay),"yyyy/mm/dd")
	case else
		apstrBaseDay = Format(dateadd("d",cint(apintDateSpan),apstrHattyuDay),"yyyy/mm/dd")
	end select
	
	'操作ログ出力(画面起動)
	Call asPutUserActionLog_Start(aplngBumonCd)
	
	%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>週間発注入力(ﾒﾆｭｰ計算)</title>
</head>
	<frameset rows="210px,65px,*" border="1" framespacing="0" cols="*">
		<frameset cols="*,375px,100px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp?hidHattyuDay=<%= apstrHattyuDay %>" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" marginheight="5px" marginwidth="5px" 
			src="kensaku.asp?hidTenpoCd=<%= aplngTenpoCd %>&amp;hidTenpoNm=<%= apstrTenpoNm %>&amp;hidBaseDay=<%= apstrBaseDay %>
			&amp;hidHattyuDay=<%= apstrHattyuDay %>&amp;hidBumonCd=<%= aplngBumonCd %>&amp;hidHBunruiCd=<%= aplngHBunruiCd %>
			&amp;hidSyokiHyoji=<%= apintDefDisp %>&amp;hidTenpoKbn=<%= apintTenpoKbn %>&amp;hidZensyu=<%= apintZensyu %>
			&amp;hidKamokuCd=<%= aplngKamokuCd %>">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
		</frameset>
			<!--明細部分のファイル指定(上)-->
			<frame name="fraChangePage" scrolling="no" src="../null.asp" marginheight="2px" marginwidth="5px" noresize>
			<!--明細部分のファイル指定(下)-->
			<frame name="fraMeisai" frameborder="no" border="0" scrolling="auto" src="../null.asp" marginwidth="5px">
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
Sub asErrorHTML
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
end Sub
%>
