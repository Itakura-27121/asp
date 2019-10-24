<%@ Language=VBScript %>
<% Option Explicit %>
<%Response.Charset = "Shift_JIS"%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common/cTime.asp"-->
<!--#INCLUDE FILE="common_vbs.asp"-->
<%
'************************************************************************
'*	ファイル名　: tanaoroshibiOldSet.asp
'*  機能概要　　: 棚卸日チェック画面
'*  備考　　　　:
'*  更新履歴  　: Rev 12.10.22  新規作成 by tamura
'*	           	: Rev 14.2.14   棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加 by tamura
'*	            : Rev 14.2.14   棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加(M_棚卸カレンダー加味) by tamura
'*              : Rev 15.1.5    No.14_040 新受発注対応 by 安田
'*	            : Rev 17.1.17   No.16_055 iOS10対応 - 年リストが空白となる不具合修正（取得データがリスト範囲外） by 高木
'************************************************************************
Dim zenTanaoroshibi
Dim zenzenTanaoroshibi

	'--- セッションチェック
	If Not(cfSessionCheck_t) Then
		Response.End()
	End If
	
	'メイン
	Call asMain()
	
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: 棚卸日チェック画面メイン処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴  : Rev 12.10.22  新規作成 by tamura
'*	          : Rev 14.2.14   棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加(M_棚卸カレンダー加味) by tamura
'************************************************************************
Dim xYearFrom
Dim xMonthFrom
Dim xDayFrom
Dim xYearTo
Dim xMonthTo
Dim xDayTo

Dim xFlg

	'Request値を取得
	aplngKigyoCd   = Request("hidKigyo")
	aplngTenpoCd   = Request("selTenpo")
	apintTanaoroshiCalenderKbn = Request("hidTanaoroshiCalenderKbn")
	
	if Request("selBumon") = "" or Request("selBumon") = "NOSELECT" then
		aplngBumonCd   = 0
	else
		aplngBumonCd   = right(Request("selBumon"),4)
	end if
	'明細画面からの戻り時、初期表示のみスルーさせるためのフラグセット
	if request("hidTanaoroshibiSetNG") = "" then
		xFlg = 0
	else
		xFlg = request("hidTanaoroshibiSetNG")
	end if
	'実績参照期間Fromが棚卸実施日であるか
	if xFlg = 0 then
		
		If Not afGetTanaoroshiJissekiNearDate() Then		
			Exit Sub
		end if
	
		xYearFrom = left(zenzenTanaoroshibi,4)
		xMonthFrom = mid(zenzenTanaoroshibi,6,2)
		xDayFrom = right(zenzenTanaoroshibi,2)
		xYearTo = left(zenTanaoroshibi,4)
		xMonthTo = mid(zenTanaoroshibi,6,2)
		xDayTo = right(zenTanaoroshibi,2)
	%>
<script Language="JavaScript">
<!--
		//カレンダーセット処理
		$("#idSelYearReferenceFrom").val('<%=xYearFrom%>');
		$("#idSelMonthReferenceFrom").val('<%=xMonthFrom%>');
		$("#idSelDayReferenceFrom").val('<%=xDayFrom%>');
		$("#idSelYearReferenceTo").val('<%=xYearTo%>');
		$("#idSelMonthReferenceTo").val('<%=xMonthTo%>');
		$("#idSelDayReferenceTo").val('<%=xDayTo%>');
//-->
</script>
<%
	else
		xFlg = 0
	%>
<script Language="JavaScript">
<!--
		if($("#hidTanaoroshibiSetNG")!='undefined'){
			$("#hidTanaoroshibiSetNG").val('<%=xFlg%>');
		}		
//-->
</script>
<%	end if
	
End Sub
%>
<%
Function afGetTanaoroshiJissekiNearDate()
'************************************************************************
'*  関数名　　: Function afGetTanaoroshiJissekiNearDate() 
'*  機能概要　: 棚卸実施システム日付に近い日にちを取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.10.22  新規作成 by tamura
'*	          : Rev 14.2.14   棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加(M_棚卸カレンダー加味) by tamura
'*	          : Rev 17.1.17   No.16_055 iOS10対応 - 年リストが空白となる不具合修正（取得データがリスト範囲外） by 高木
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx
Dim apOverTanaoroshi()

	on error resume next

	afGetTanaoroshiJissekiNearDate = False

	xSql = ""
	xSql = xSql & " SELECT top 2 年月日 "
	xSql = xSql & " FROM ( "
	xSql = xSql & "  SELECT 年月日 "
	xSql = xSql & " FROM G_棚卸F WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN MT_店舗選択表示 WITH(NOLOCK)"
	xSql = xSql & " ON G_棚卸F.企業CD = MT_店舗選択表示.ﾛｸﾞｵﾝ企業CD  "
	xSql = xSql & " AND G_棚卸F.店舗CD = MT_店舗選択表示.表示店舗CD  "
	xSql = xSql & "  WHERE MT_店舗選択表示.ﾛｸﾞｵﾝ企業CD = " & CLng(aplngKigyoCd)
	xSql = xSql & "    AND MT_店舗選択表示.表示順 = " & CLng(aplngTenpoCd)
	xSql = xSql & "    AND 部門CD = " & aplngBumonCd
	xSql = xSql & "    AND 年月日 <= '" & left(cfSetDatetime(),10) & "'"
	xSql = xSql & "    AND 年月日 >= '" & Year(DateAdd("yyyy","-1",cfSetDatetime())) & "/01/01'"
	xSql = xSql & "  GROUP BY 年月日 "
	select case cint(apintTanaoroshiCalenderKbn)
		case 1	'企業設定
			xSql = xSql & " UNION "
			xSql = xSql & " SELECT 棚卸日 AS 年月日 "
			xSql = xSql & " FROM M_棚卸カレンダー WITH(NOLOCK)"
			xSql = xSql & "  WHERE 企業CD = " & CLng(aplngKigyoCd)
			xSql = xSql & "    AND 店舗CD = 0 "
			xSql = xSql & "    AND 棚卸日 <= '" & left(cfSetDatetime(),10) & "'"
		case 2	'店舗設定
			xSql = xSql & " UNION "
			xSql = xSql & " SELECT 棚卸日 AS 年月日 "
			xSql = xSql & " FROM M_棚卸カレンダー WITH(NOLOCK)"
			xSql = xSql & " INNER JOIN MT_店舗選択表示 WITH(NOLOCK)"
			xSql = xSql & " ON M_棚卸カレンダー.企業CD = MT_店舗選択表示.ﾛｸﾞｵﾝ企業CD  "
			xSql = xSql & " AND M_棚卸カレンダー.店舗CD = MT_店舗選択表示.表示店舗CD  "
			xSql = xSql & "  WHERE MT_店舗選択表示.ﾛｸﾞｵﾝ企業CD = " & CLng(aplngKigyoCd)
			xSql = xSql & "    AND MT_店舗選択表示.表示順 = " & CLng(aplngTenpoCd)
			xSql = xSql & "    AND 棚卸日 <= '" & left(cfSetDatetime(),10) & "'"
	end select
	xSql = xSql & "  ) AS TBL棚卸日"
	xSql = xSql & "  ORDER BY 年月日 desc "
	
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,xCnt,apOverTanaoroshi,true)
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afGetTanaoroshiJissekiNearDate(tanaoroshibiOldSet.asp):" & err.Description & "【SQL】" & xSql, "Error",agProcId)
			call asErrorDisp(99)
			Exit Function
	End Select
	
	if xCnt < 2 then
		afGetTanaoroshiJissekiNearDate = false
		exit function
	end if
	
	for xIdx = 0 to xCnt -1 
		if xIdx = 0 then
			zenTanaoroshibi = apOverTanaoroshi(0,xIdx)
		else
			zenzenTanaoroshibi = apOverTanaoroshi(0,xIdx)
		end if
	next

	afGetTanaoroshiJissekiNearDate = True

End Function
%>