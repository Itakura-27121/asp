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
<!--#INCLUDE FILE="calenderSet_js.asp"-->
<!--#INCLUDE FILE="calenderSet_View.asp"-->
<%
'************************************************************************
'*	ファイル名　: calenderSet.asp
'*  機能概要　　: カレンダー設定画面
'*  備考　　　　:
'*  更新履歴　　: Rev 12.10.22  新規作成 by tamura
'*              : Rev 15.1.5    No.14_040 新受発注対応 by 安田
'************************************************************************

Dim apintSelCalender
Dim apintSelFromTo	
Dim apintSelYear	'年
Dim apintSelMonth	'月
Dim apintSelDay		'日

Dim apStrSelDateStartDay	'選択日付初日(DBデータ抽出用)
Dim apStrSelDateEndDay		'選択日付末日(DBデータ抽出用)

'取得データ
Dim aplngTanaoroshiJissekiCnt	'棚卸実施データ件数
Dim apstrTanaoroshiJissekiData()	'棚卸実施データ
Dim aplngUriageJissekiCnt		'売上実績データ件数
Dim apstrUriageJissekiData()		'売上実績データ
Dim aplngUriageYosanCnt			'売上実績データ件数
Dim apstrUriageYosanData()		'売上実績データ
Dim apTenpoCd

	'--- セッションチェック
	If Not(cfSessionCheck_t) Then
		Response.End()
	End If
	
	'DB接続
	If Not(cfConnectDatabase()) Then
		Call asMake_MessageHtml_Height(MSG_ERR001, "250px")
		Response.End()
	End If
	
	'メイン
	Call asMain()
	
	'DB接続解除
	Call cfCloseDatabase()
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: カレンダー設定画面メイン処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　 Rev 12.10.22  新規作成 by tamura
'************************************************************************

	'Request値を取得
	aplngKigyoCd   = Request("hidKigyo")
	aplngTenpoCd   = Request("selTenpo")
	if Request("selBumon") = "" or Request("selBumon") = "NOSELECT" then
		aplngBumonCd   = 0
	else
		aplngBumonCd   = right(Request("selBumon"),4)
	end if
	apintSelCalender = cint(Request("selCalender"))	'実績参照期間 or 予測納品期間
	apintSelFromTo = cint(Request("selFromTo"))		'From or To
	apintSelYear = Request("selYear")
	apintSelMonth = Request("selMonth")
	apintSelDay = Request("selDay")

	
	apStrSelDateStartDay = right("0000" & apintSelYear,4) & "/" & right("00" & apintSelMonth,2) & "/01"
	apStrSelDateEndDay = right("0000" & apintSelYear,4) & "/" & right("00" & apintSelMonth,2) & "/99"
	
	'選択店舗のValue値変換
	if not afGetSelectedTenpoValueFeedBack(aplngTenpoCd,apTenpoCd) then
		'call asKoushinHTML(apintError,"")
		Exit Sub
	end if
	
	'データ取得
	if apintSelCalender = 0 then
	'参照期間カレンダー
		'棚卸実施を取得
		If Not afGetTanaoroshiJisseki() Then Exit Sub
		'売上実績を取得
		If Not afGetUriageJisseki() Then Exit Sub
	else
	'予測期間カレンダー
		'売上予算を取得
		If Not afGetUriageYosan() Then Exit Sub
	end if
	
	call asMakeHtml_CalenderSet
	

End Sub
%>

<%
Function afGetTanaoroshiJisseki()
'************************************************************************
'*  関数名　　: Function afGetTanaoroshiJisseki() 
'*  機能概要　: 棚卸実施を取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.10.22  新規作成 by tamura
'************************************************************************
Dim xSql

	afGetTanaoroshiJisseki = False

	xSql = ""
	xSql = xSql & " SELECT 年月日 "
	xSql = xSql & " FROM G_棚卸F "
	xSql = xSql & "  WHERE 企業CD = " & CLng(aplngKigyoCd)
	xSql = xSql & "    AND 店舗CD = " & CLng(apTenpoCd)
	xSql = xSql & "    AND 部門CD = " & aplngBumonCd
	xSql = xSql & "    AND 年月日 >= '" & apStrSelDateStartDay & "'"
	xSql = xSql & "    AND 年月日 <= '" & apStrSelDateEndDay & "'"
	xSql = xSql & "  GROUP BY 年月日 "
	xSql = xSql & "  ORDER BY 年月日 "
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,aplngTanaoroshiJissekiCnt,apstrTanaoroshiJissekiData,False)
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afGetTanaoroshiJisseki(common.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			'Call asMake_MessageHtml_Height(MSG_ERR001, "250px")
			Exit Function
	End Select

	afGetTanaoroshiJisseki = True

End Function
%>

<%
Function afGetUriageJisseki()
'************************************************************************
'*  関数名　　: Function afGetUriageJisseki() 
'*  機能概要　: 売上実績を取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.10.22  新規作成 by tamura
'************************************************************************
Dim xSql

	afGetUriageJisseki = False

	xSql = ""
	xSql = xSql & " SELECT 売上日 "
	xSql = xSql & " ,CASE M_売上基本.分析金額 "
	xSql = xSql & "  WHEN 0 THEN ROUND((ISNULL(A_日別売上F.総売上,0) + ISNULL(A_日別売上F.消費税,0))/1000,0) "
	xSql = xSql & "  WHEN 1 THEN ROUND(ISNULL(A_日別売上F.総売上,0)/1000,0) "
	xSql = xSql & "  WHEN 2 THEN ROUND((ISNULL(A_日別売上F.純売上,0) + ISNULL(A_日別売上F.消費税,0))/1000,0) "
	xSql = xSql & "  WHEN 3 THEN ROUND(ISNULL(A_日別売上F.純売上,0)/1000,0) "
	xSql = xSql & "  ELSE 0 END AS 金額 "
	xSql = xSql & " FROM A_日別売上F "
	xSql = xSql & " LEFT JOIN M_売上基本 "
	xSql = xSql & " ON A_日別売上F.企業CD = M_売上基本.企業CD "
	xSql = xSql & "  WHERE A_日別売上F.企業CD = " & CLng(aplngKigyoCd)
	xSql = xSql & "    AND A_日別売上F.店舗CD = " & CLng(apTenpoCd)
	xSql = xSql & "    AND 売上日 >= '" & apStrSelDateStartDay & "'"
	xSql = xSql & "    AND 売上日 <= '" & apStrSelDateEndDay & "'"
	xSql = xSql & "  ORDER BY 売上日 "
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,aplngUriageJissekiCnt,apstrUriageJissekiData,False)
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afGetUriageJisseki(common.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			'Call asMake_MessageHtml_Height(MSG_ERR001, "250px")
			Exit Function
	End Select

	afGetUriageJisseki = True

End Function
%>

<%
Function afGetUriageYosan()
'************************************************************************
'*  関数名　　: Function afGetUriageYosan() 
'*  機能概要　: 売上予算を取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.10.22  新規作成 by tamura
'************************************************************************
Dim xSql

	afGetUriageYosan = False

	xSql = ""
	xSql = xSql & " SELECT 売上日,ROUND(金額/1000,0) AS 金額計 "
	xSql = xSql & " FROM A_日別売上予算F "
	xSql = xSql & "  WHERE 企業CD = " & CLng(aplngKigyoCd)
	xSql = xSql & "    AND 店舗CD = " & CLng(apTenpoCd)
	xSql = xSql & "    AND 売上日 >= '" & apStrSelDateStartDay & "'"
	xSql = xSql & "    AND 売上日 <= '" & apStrSelDateEndDay & "'"
	xSql = xSql & "  ORDER BY 売上日 "
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,aplngUriageYosanCnt,apstrUriageYosanData,False)
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afGetUriageYosan(common.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			'Call asMake_MessageHtml_Height(MSG_ERR001, "250px")
			Exit Function
	End Select

	afGetUriageYosan = True

End Function
%>
