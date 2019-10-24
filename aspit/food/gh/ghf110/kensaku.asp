<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/haisocommon2.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/09/19 Ver 001 版数を001とする  by 山村
'*  　　　　　　　: 2005/07/12 Ver 002 科目対応  by toho大森
'*  　　　　　　　: 2005/07/20 Ver 003 発注分類・仕入先の抽出方法変更  by toho大森
'*	　　　　　　　: 2005/09/22 Ver 004 発注分類選択なし制御対応 by toho大森
'*                : 2008/04/25 Rev 8.4.25 [食材名]での絞込機能追加対応　by 大庭 
'*                : 2009/01/18 Rev 9.2.18 イートアンド対応　by M.Iiduka
'*                : Rev 12.2.14 仕入先セレクトボックスのSQL文をhaisocommon2.aspから取得するように変更 by 田坂
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/calender.js"></script>
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
</head>

<%
call csGetCookie
call csSetCookie

'変数宣言
Dim aglngKigyoCd						'所属企業CD
Dim aglngTenpoCd						'店舗CD
Dim aglngBumonCd						'部門CD
Dim agstrTenpoNm						'店舗名称
Dim agstrBumonNm						'部門名称

Dim aglngKamokuCd						'科目CD
Dim agstrKamokuNm						'科目名称

Dim aglngHBunruiCd						'発注分類CD
Dim agintTenpoKbn						'店舗区分
Dim agstrBaseDay						'基点日
Dim agstrHattyuDay						'発注日
Dim agintDefDisp						'初期表示

Dim agstrHBunruiTbl()					'発注分類保存配列
Dim agintHBunruiCnt						'検索結果数
Dim agstrShiireTbl()					'仕入先名保存配列
Dim agintShiireCnt						'検索結果数
Dim agblnShiireResult					'検索結果
Dim agstrDaibunruiTbl()					'大分類名保存配列
Dim agintDaibunruiCnt					'検索結果数

Dim apintHBunruiDispKbn					'発注分類選択無し表示区分
Dim agstrHBunruiTbl_Hyoji()				'発注分類保存配列
Dim agstrShiireDataTbl_Hyoji()			'仕入先名保存配列
Dim agstrHBunruiTbl_Combo()				'発注分類保存配列	
Dim agstrShiireDataTbl_Combo()			'仕入先名保存配列	
Dim agstrComboFlg
Dim agstrComboCnt
Dim agstrSortFlg

Dim apTekiyoDispKbn						'摘要区分使用可否

	if cfConnectDatabase = false then	'DB接続
		call asErrorHTML(99)
	else
		'メイン処理
		call asMain		
		call cfCloseDatabase	'DB接続解除
	end if
	
%>

<%
Sub asMain

	'ｾｯｼｮﾝの値設定
'	call cfSessionSet
	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub

	'値の設定
	aglngKigyoCd		= Session("wk_ComCD")
	aglngTenpoCd		= Request("hidTenpoCd")
	agstrTenpoNm		= Request("hidTenpoNm")
	agintTenpoKbn		= Request("hidTenpoKbn")
	aglngHBunruiCd		= Request("hidHBunruiCd")
	agstrBaseDay		= Request("hidBaseDay")
	aglngBumonCd		= Request("hidBumonCd")
	aglngKamokuCd		= Request("hidKamokuCd")
	if aglngKamokuCd = "" then aglngKamokuCd = 0

	agstrHattyuDay		= Request("hidHattyuDay")
	agintDefDisp		= Request("hidSyokiHyoji")

	'発注分類選択無し表示区分取得
	if afGetHBunruiDispKbn = false then
'		call asErrorHTML(99)
		exit sub
	end if
	
	'検索条件の発注分類を取得
	if afGetHBunrui = false then
'		call asErrorHTML(99)
		exit sub
	end if

	'部門名称取得	
	if afGetBumon = false then
'		call asErrorHTML(99)
		exit sub
	end if

	'科目名称取得	
	if afGetKamoku = false then
'		call asErrorHTML(99)
		exit sub
	end if
	
	'検索条件の仕入先データ取得
	if afGetShiiresaki = false then
'		call asErrorHTML(99)
		exit sub
	end if
	
	'仕入先別発注分類選択用コンボボックスデータ取得
	if afGetComboData = false then
'		call asErrorHTML(99)
		exit sub
	end if
	
	'検索条件の大分類データ取得
	if afGetDaibunrui = false then
'		call asErrorHTML(99)
		exit sub
	end if

	'摘要区分使用可否チェック
	if afTekiyoCheck = false then exit sub

	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
function afGetHBunruiDispKbn()
'************************************************************************
'*  関数名　　: function afGetHBunruiDispKbn() 
'*  版数　　　: 001
'*  機能概要　: 発注分類選択無し表示区分取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/09/22 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim xTemp					'temp変数
Dim xOrder()
Dim xSql

	afGetHBunruiDispKbn = false
	
	xSql = "SELECT OB選択表示区分"
	xSql = xSql & " FROM M_発注入力項目設定"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd

	select case cfMkArraySearchData(xSql,xTemp,xOrder,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetHBunruiDispKbn(kensaku.asp):" & err.Description, "Error", "ghf110")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無しエラー
		apintHBunruiDispKbn=0
	case SQL_SUCCESS
		apintHBunruiDispKbn=xOrder(0,0)
	end select

	afGetHBunruiDispKbn = true
	
End function
%>

<%
function afGetHBunrui()
'************************************************************************
'*  関数名　　: afGetHBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の発注分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2002/09/20 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2003/12/12 Ver 002 部門別発注分類対応  by 山村
'*  　　　　　: 2005/07/20 Ver 003 発注分類・仕入先の抽出方法変更  by toho大森
'*            : 2009/01/18 Rev 9.2.18 イートアンド対応　by M.Iiduka
'************************************************************************
Dim xSql		'SQL
Dim xTemp
Dim xSelFlg
Dim xIdx
Dim xRow

	afGetHBunrui = false
	
	xSql = "SELECT 発注分類CD FROM M_部門発注分類選択 "
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd 
	xSql = xSql & " AND 部門CD = " & aglngBumonCd 
	Select Case cfGetSearchData(xSql,xTemp,false)
	case SQL_SUCCESS
		xSelFlg = true
	case SQL_DATA_NONE
		xSelFlg = false
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetHBunrui(kensaku.asp):" & err.Description, "Error", "ghf110")
		exit function
	end select	
	
	'発注分類表示順の判定情報取得
	xSql = "SELECT 発注分類表示順区分 FROM M_企業修正 "
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	Select Case cfGetSearchData(xSql,xTemp,false)
	case SQL_SUCCESS
		agstrSortFlg = xTemp
	case SQL_DATA_NONE
		agstrSortFlg = 0
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetHBunrui(kensaku.asp):" & err.Description, "Error", "ghf110")
		exit function
	end select

	'◆◆◆ 発注分類情報取得 ◆◆◆◆◆◆◆◆◆◆◆◆
	if CStr(agstrSortFlg) = "1" then
		xSql = "SELECT M_発注分類.発注分類名称,CONVERT(varchar,M_発注分類.発注分類CD),0,RIGHT('000' + CONVERT(VARCHAR,M_発注分類.発注分類CD),4) FROM M_発注分類 "
	else
		xSql = "SELECT M_発注分類.発注分類名称,CONVERT(varchar,M_発注分類.発注分類CD),0,CONVERT(varchar,M_発注分類.発注分類CD) FROM M_発注分類 "
	end if
	if xSelFlg = true then
		xSql = xSql & "INNER JOIN (SELECT * FROM M_部門発注分類選択 "
		xSql = xSql & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & " AND 部門CD = " & aglngBumonCd & " AND 業店判断ﾌﾗｸﾞ=1) AS WK_部門選択 "
		xSql = xSql & "ON M_発注分類.企業CD=WK_部門選択.企業CD "
		xSql = xSql & "AND M_発注分類.店舗CD=WK_部門選択.店舗CD "
		xSql = xSql & "AND M_発注分類.発注分類CD=WK_部門選択.発注分類CD "
	end if
	xSql = xSql & "WHERE M_発注分類.企業CD = " & aglngKigyoCd & " AND M_発注分類.店舗CD = " & aglngTenpoCd & " "
	xSql = xSql & "UNION ALL "
	
	if CStr(agstrSortFlg) = "1" then
		xSql = xSql & "SELECT '(業態)' + M_業態発注分類.発注分類名称,'G' + CONVERT(varchar,M_業態発注分類.発注分類CD),1,'G' + RIGHT('000' + CONVERT(VARCHAR,M_業態発注分類.発注分類CD),4) "
	else
		xSql = xSql & "SELECT '(業態)' + M_業態発注分類.発注分類名称,'G' + CONVERT(varchar,M_業態発注分類.発注分類CD),1,'G' + CONVERT(varchar,M_業態発注分類.発注分類CD) "
	end if
	
	xSql = xSql & "FROM M_業態発注分類 RIGHT JOIN M_店舗 ON M_業態発注分類.企業CD = M_店舗.企業CD "
	xSql = xSql & "AND M_業態発注分類.業態CD = M_店舗.業態CD "
	if xSelFlg = true then
		xSql = xSql & "INNER JOIN (SELECT * FROM M_部門発注分類選択 "
		xSql = xSql & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & " AND 部門CD = " & aglngBumonCd & " AND 業店判断ﾌﾗｸﾞ=0) AS WK_部門選択 "
		xSql = xSql & "ON M_店舗.企業CD=WK_部門選択.企業CD "
		xSql = xSql & "AND M_店舗.店舗CD=WK_部門選択.店舗CD "
		xSql = xSql & "AND M_業態発注分類.発注分類CD=WK_部門選択.発注分類CD "
	end if
	xSql = xSql & "WHERE M_業態発注分類.企業CD = " & aglngKigyoCd & " "
	xSql = xSql & "AND M_店舗.店舗CD = " & aglngTenpoCd & " " 
	xSql = xSql & "ORDER BY 3,4"
	select case cfMkArraySearchData(xSql,xTemp,agstrHBunruiTbl_Hyoji,false)
	case SQL_DATA_NONE
	'検索データ無し
		redim agstrHBunruiTbl_Hyoji(1,0)
		agstrHBunruiTbl_Hyoji(1,0) = "データ無し"
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetHBunrui(kensaku.asp):" & err.Description, "Error", "ghf110")
		call asErrorHTML(99)
		exit function
	end select
'◆ここまで◆
	
	afGetHBunrui = true
	
End function
%>


<%
function afGetBumon()
'************************************************************************
'*  関数名　　: afGetBumon() 
'*  版数　　　: 001
'*  機能概要　: 部門名取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/09/04 Ver 001 版数を001とする  by 山村
'************************************************************************

	afGetBumon = false
	
	xStr = "SELECT 部門名称 FROM M_部門 where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd & " and 部門CD = " & aglngBumonCd
	Select Case cfGetSearchData(xStr,agstrBumonNm,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetBumon(kensaku.asp):" & err.Description, "Error", "ghf110")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agstrBumonNm = "　"
	end select

	afGetBumon = true
	
End function
%>

<%
function afGetKamoku()
'************************************************************************
'*  関数名　　: function afGetKamoku() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の科目データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2005/07/12 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetKamoku = false
	
	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT 科目名称"
	apstrSQL = apstrSQL & " FROM M_科目"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " AND 科目CD = " & aglngKamokuCd
	apstrSQL = apstrSQL & " ORDER BY 科目CD"

	select case cfGetSearchData(apstrSQL,agstrKamokuNm,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetKamoku(kensaku.asp):" & err.Description, "Error", "ghf110")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agstrKamokuNm = "　"
	end select
	
	afGetKamoku = true

End function
%>

<%
function afGetShiiresaki()
'************************************************************************
'*  関数名　　: afGetShiiresaki() 
'*  機能概要　: 検索条件の仕入先データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2002/09/19 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2005/07/20 Ver 002 発注分類・仕入先の抽出方法変更  by toho大森
'*            : 2008/05/22 Rev 8.5.23 仕入先取引終了日の判断追加対応　by 大庭 
'*            : Rev 12.2.14 SQL文をhaisocommon2.aspから取得するように変更 by 田坂
'************************************************************************
    Dim xSql
    Dim xCnt

	afGetShiiresaki = false

    'SQL文生成
    xSql = cfGetSql_ShiiresakiSelectBox_Of_SearchCondition(aglngKigyoCd,aglngTenpoCd,agstrBaseDay,True)

	agblnShiireResult = cfMkArraySearchData(xSql,xCnt,agstrShiireDataTbl_Hyoji,false)
	select case agblnShiireResult
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(1)
		exit function
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetShiiresaki(kensaku.asp):" & err.Description , "Error", "ghf110")
		call asErrorHTML(99)
		exit function
	end select

	afGetShiiresaki = true

End function
%>

<%
function afGetComboData()
'************************************************************************
'*  関数名　　: function afGetComboData() 
'*  版数　　　: 001
'*  機能概要　: 仕入先別発注分類選択用コンボボックスデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/03 Ver 001 版数を001とする  by 志藤
'*	　　　　　: 2005/09/22 Ver 002 発注分類選択なし制御対応 by toho大森
'*	　　　　　: 2006/10/13 Ver 003 発注条件指定で指定した発注分類を引き継いでいないバグ修正 by 山村
'************************************************************************
Dim xTempTbl() 
Dim xTemp
Dim j
Dim k
Dim xCnt
Dim xFlg
Dim xIdx
Dim xSpan
Dim xResult
Dim xTempCd

	afGetComboData = false
		
	'仕入先配列作成
	agstrComboFlg = SQL_SUCCESS
	
	redim agstrShiireDataTbl_Combo(2,ubound(agstrShiireDataTbl_Hyoji,2)+1)
	'選択なしを初めに設定
	agstrShiireDataTbl_Combo(0,0) = 0
	agstrShiireDataTbl_Combo(1,0) = "選択なし"
	'Ver 003 --s
	if cstr(aglngHBunruiCd)=0 then
		agstrShiireDataTbl_Combo(2,0) = "null"
	else
		if len(aglngHBunruiCd)>4 then
			agstrShiireDataTbl_Combo(2,0) = "G" & clng(mid(aglngHBunruiCd,2))
		else
			agstrShiireDataTbl_Combo(2,0) = aglngHBunruiCd
		end if
	end if
	'Ver 003 --e
	xSpan=1

	for xIdx=0 to ubound(agstrShiireDataTbl_Hyoji,2)
		if left(agstrShiireDataTbl_Hyoji(1,xIdx),1) = "h" then
			agstrShiireDataTbl_Combo(0,xIdx+xSpan) = 1000000000000 + ccur(right(agstrShiireDataTbl_Hyoji(1,xIdx),len(agstrShiireDataTbl_Hyoji(1,xIdx))-1))
		else
			agstrShiireDataTbl_Combo(0,xIdx+xSpan) = agstrShiireDataTbl_Hyoji(1,xIdx)
		end if
		agstrShiireDataTbl_Combo(1,xIdx+xSpan) = agstrShiireDataTbl_Hyoji(0,xIdx)
		agstrShiireDataTbl_Combo(2,xIdx+xSpan) = "null"
	next
	agstrComboCnt = ubound(agstrShiireDataTbl_Combo,2) + 1
	
	'発注分類が無い時
	if cstr(agstrHBunruiTbl_Hyoji(1,0)) = "データ無し" then
		if cint(apintHBunruiDispKbn)=1 then
			call asErrorHTML(2)
			exit function
		end if
		redim agstrHBunruiTbl_Combo(3,ubound(agstrShiireDataTbl_Combo,2))
		for xIdx=0 to ubound(agstrShiireDataTbl_Combo,2)
			agstrHBunruiTbl_Combo(0,xIdx) = agstrShiireDataTbl_Combo(0,xIdx)	'仕入先CD
			agstrHBunruiTbl_Combo(1,xIdx) = 0								'発注分類CD
			agstrHBunruiTbl_Combo(2,xIdx) = "選択なし"						'発注分類名
			agstrHBunruiTbl_Combo(3,xIdx) = 0								'規定値フラグ
			agstrShiireDataTbl_Combo(2,xIdx) = 0
		next
		afGetComboData = true
		exit function
	end if
	
	'発注分類配列作成  業店判断ﾌﾗｸﾞ 0:業態 1:店舗
	xStr = "SELECT RIGHT('0000'+CONVERT(VARCHAR,M_店舗仕入先選択.優先順位),4)+RIGHT('00000000'+CONVERT(VARCHAR,分類.仕入先CD),8),"
	xStr = xStr & "分類.発注分類CD, "
	xStr = xStr & "分類.規定値ﾌﾗｸﾞ, "
	xStr = xStr & "'発注分類名' = "
	xStr = xStr & "CASE "
	xStr = xStr & "WHEN 分類.業店判断ﾌﾗｸﾞ = 0 THEN '(業態)' + M_業態発注分類.発注分類名称 "
	xStr = xStr & "WHEN 分類.業店判断ﾌﾗｸﾞ = 1 THEN M_発注分類.発注分類名称 "
	xStr = xStr & "ELSE '' END,分類.業店判断ﾌﾗｸﾞ "
	xStr = xStr & "FROM "
	xStr = xStr & "(SELECT M_発注分類選択.企業CD,M_発注分類選択.店舗CD,M_発注分類選択.仕入先CD,"
	xStr = xStr & "M_発注分類選択.発注分類CD,M_発注分類選択.業店判断ﾌﾗｸﾞ,"
	xStr = xStr & "M_発注分類選択.規定値ﾌﾗｸﾞ,M_店舗.業態CD "
	
	if CStr(agstrSortFlg) = "1" then
		xStr = xStr & ",RIGHT('000' + CONVERT(VARCHAR,M_発注分類選択.発注分類CD),4) 表示順発注分類CD "
	else
		xStr = xStr & ",CONVERT(VARCHAR,M_発注分類選択.発注分類CD) 表示順発注分類CD "
	end if
	
	xStr = xStr & "FROM M_発注分類選択 "
	xStr = xStr & "INNER JOIN M_店舗 "
	xStr = xStr & "ON M_発注分類選択.企業CD = M_店舗.企業CD "
	xStr = xStr & "AND M_発注分類選択.店舗CD = M_店舗.店舗CD) AS 分類 "
	xStr = xStr & "LEFT JOIN M_発注分類 "
	xStr = xStr & "ON 分類.企業CD = M_発注分類.企業CD "
	xStr = xStr & "AND 分類.店舗CD = M_発注分類.店舗CD "
	xStr = xStr & "AND 分類.発注分類CD = M_発注分類.発注分類CD "
	xStr = xStr & "LEFT JOIN M_業態発注分類 "
	xStr = xStr & "ON 分類.企業CD = M_業態発注分類.企業CD "
	xStr = xStr & "AND 分類.業態CD = M_業態発注分類.業態CD "
	xStr = xStr & "AND 分類.発注分類CD = M_業態発注分類.発注分類CD "
	xStr = xStr & "INNER JOIN M_店舗仕入先選択 "
	xStr = xStr & "ON 分類.企業CD = M_店舗仕入先選択.企業CD "
	xStr = xStr & "AND 分類.店舗CD = M_店舗仕入先選択.店舗CD "
	xStr = xStr & "AND 分類.仕入先CD = M_店舗仕入先選択.仕入先CD "
	xStr = xStr & "WHERE 分類.企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "AND 分類.店舗CD = " & aglngTenpoCd & " "
	xStr = xStr & "ORDER BY RIGHT('0000'+CONVERT(VARCHAR,M_店舗仕入先選択.優先順位),4)+RIGHT('00000000'+CONVERT(VARCHAR,分類.仕入先CD),8),分類.業店判断ﾌﾗｸﾞ DESC,分類.表示順発注分類CD"
	xResult = cfMkArraySearchData(xStr,xTemp,xTempTbl,false)
	select case xResult
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetComboData(kensaku.asp):" & err.Description , "Error", "ghf110")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		redim xTempTbl(0,0)
		xTempTbl(0,0) = "データ無し"
	case SQL_SUCCESS
		
	end select
	
	'発注分類配列を設定
	xCnt = -1
	for xIdx=0 to ubound(agstrShiireDataTbl_Combo,2)
		'現仕入先が発注分類指定がないか検索
		xFlg = false
		'選択なしを設定
		if cint(apintHBunruiDispKbn)=0 then
			xCnt = xCnt + 1
			redim preserve agstrHBunruiTbl_Combo(3,xCnt)
			agstrHBunruiTbl_Combo(0,xCnt) = agstrShiireDataTbl_Combo(0,xIdx)	'仕入先CD
			agstrHBunruiTbl_Combo(1,xCnt) = 0									'発注分類CD
			agstrHBunruiTbl_Combo(2,xCnt) = "選択なし"							'発注分類名
			agstrHBunruiTbl_Combo(3,xCnt) = 0									'規定値フラグ
		end if

		if xResult= SQL_SUCCESS	then							
			for j=0 to ubound(xTempTbl,2)
				if cstr(agstrShiireDataTbl_Combo(0,xIdx)) = cstr(xTempTbl(0,j)) then
					for k=0 to ubound(agstrHBunruiTbl_Hyoji,2)
					'指定があるので指定発注分類を登録
						if cstr(xTempTbl(4,j)) = "0" then
							xTempCd = "G" & xTempTbl(1,j)		'発注分類CD
						else
							xTempCd= xTempTbl(1,j)			'発注分類CD
						end if
						if cstr(xTempCd) = cstr(agstrHBunruiTbl_Hyoji(1,k)) then
							xCnt = xCnt + 1
							redim preserve agstrHBunruiTbl_Combo(3,xCnt)
							agstrHBunruiTbl_Combo(0,xCnt) = agstrShiireDataTbl_Combo(0,xIdx)				'仕入先CD
							if cstr(xTempTbl(4,j)) = "0" then
								agstrHBunruiTbl_Combo(1,xCnt) = "G" & xTempTbl(1,j)		'発注分類CD
							else
								agstrHBunruiTbl_Combo(1,xCnt) = xTempTbl(1,j)			'発注分類CD
							end if
							agstrHBunruiTbl_Combo(2,xCnt) = xTempTbl(3,j)				'発注分類名
							agstrHBunruiTbl_Combo(3,xCnt) = xTempTbl(2,j)				'規定値フラグ
							if cstr(agstrHBunruiTbl_Combo(3,xCnt)) = "1" then
							'規定値設定
								agstrShiireDataTbl_Combo(2,xIdx) = agstrHBunruiTbl_Combo(1,xCnt)
							end if
						end if
						xFlg = true
					next
				end if
			next
		end if
		if xFlg = false then
		'指定がないので企業選択の全発注分類を登録
			for k=0 to ubound(agstrHBunruiTbl_Hyoji,2)
				xCnt = xCnt + 1
				redim preserve agstrHBunruiTbl_Combo(3,xCnt)
				agstrHBunruiTbl_Combo(0,xCnt) = agstrShiireDataTbl_Combo(0,xIdx)	'仕入先CD
				agstrHBunruiTbl_Combo(1,xCnt) = agstrHBunruiTbl_Hyoji(1,k)		'発注分類CD
				agstrHBunruiTbl_Combo(2,xCnt) = agstrHBunruiTbl_Hyoji(0,k)		'発注分類名
				if cstr(aglngHBunruiCd) = cstr(agstrHBunruiTbl_Hyoji(1,k)) then
					agstrHBunruiTbl_Combo(3,xCnt) = 1							'規定値フラグ
				else
					agstrHBunruiTbl_Combo(3,xCnt) = 0							'規定値フラグ
				end if
				if cstr(agstrHBunruiTbl_Combo(3,xCnt)) = "1" then
				'規定値設定
					agstrShiireDataTbl_Combo(2,xIdx) = agstrHBunruiTbl_Combo(1,xCnt)
				end if
			next
		end if
	next

	afGetComboData = true
	
End function
%>

<%
function afGetDaibunrui()
'************************************************************************
'*  関数名　　: afGetDaibunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の大分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/09/19 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql		'SQL

	afGetDaibunrui = false
	
	'SQL作成
	xSql = "SELECT 大分類名称,大分類CD FROM M_大分類 " & _
		   "WHERE 企業CD = " & aglngKigyoCd & " ORDER BY 大分類CD"
	select case cfMkArraySearchData(xSql,agintDaibunruiCnt,agstrDaibunruiTbl,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetDaibunrui(kensaku.asp):" & err.Description, "Error", "ghf110")
		call asErrorHTML(99)
		exit function
	end select

	afGetDaibunrui = true
	
End function
%>

<%
Function afTekiyoCheck()
'************************************************************************
'*  関数名　　: afTekiyoCheck() 
'*  版数　　　: 001
'*  機能概要　: 適用可否チェック
'*  引数　　　: 無し
'*  戻り値　　: True or False
'*  備考　　　:
'************************************************************************
Dim xSql
Dim xValue

	afTekiyoCheck = false

	xSql = "SELECT 摘要区分"
	xSql = xSql & " FROM M_摘要管理 "
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql &   " AND 摘要区分>0"
	
	select case cfGetSearchData(xSql,xValue,false)
	case SQL_SUCCESS 
	'データありの場合、摘要表示
		apTekiyoDispKbn=1
	case SQL_NG
		'エラーログ
		call csOutputLogTxt(err.number, "afTekiyoCheck(kensaku.asp):" & err.Description , "Error", "ghf110")
		call asErrorHTML
		exit function
	case else
		apTekiyoDispKbn=0
	end select
	
	afTekiyoCheck = true

end Function

%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/26 Ver 001 版数を001とする  by 志藤
'*  　　　　　: 2005/07/12 Ver 002 科目対応  by toho大森
'*            : 2008/04/25 Rev 8.4.25 [食材名]での絞込機能追加対応　by 大庭 
'************************************************************************
	Dim xIdx
	Dim xYear
	Dim xMonth
	Dim xDay
	
	'年月日ｾｯﾄ
	xYear  = Year(agstrBaseDay)
	xMonth = Month(agstrBaseDay)
    xDay   = Day(agstrBaseDay)
%>
<script Language="JavaScript">
<!--
var xKiteiTbl = new Array;
<%
'仕入先＆発注分類コンボの規定値設定
'	for xIdx=0 to ubound(agstrShiireTbl,2)
'		if isNull(agstrShiireTbl(2,xIdx)) or agstrShiireTbl(2,xIdx)="0" then
'			agstrShiireTbl(2,xIdx)=aglngHBunruiCd
'		end if
	for xIdx=0 to ubound(agstrShiireDataTbl_Combo,2)
%>
//		xKiteiTbl[<%'=xIdx%>] = '<%'=agstrShiireTbl(2,xIdx)%>';
		xKiteiTbl[<%=xIdx%>] = '<%=agstrShiireDataTbl_Combo(2,xIdx)%>';
<%
	next
%>

//表示件数セット
function asSetDispCnt(chkNo)
{
	csSetCookie("DefaultKensu",chkNo);
}
//デフォルト表示順設定
function asSetKensu()
{
	var jchkNo
	jchkNo = csGetCookie("DefaultKensu");
	if (jchkNo==""){jchkNo=10}
	frmKensaku.selKensu.value=jchkNo;	
}
//-->
</script>
<%
	cgstrSecondValueNm	= "valHBunrui"									'発注分類ﾘｽﾄﾎﾞｯｸｽVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtHBunrui"									'発注分類ﾘｽﾄﾎﾞｯｸｽTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntHBunrui"									'発注分類ﾘｽﾄ仕入先毎ｶｳﾝﾄ JAVA格納配列名
'	call csMoveArray(agstrShiireTbl,cgintFirst)							'配列ｾｯﾄ(仕入先)
'	call csMoveArray(agstrHBunruiTbl,cgintSecond)						'配列ｾｯﾄ(発注分類)
'	call csMakeSecondArray(agblnShiireResult,agintShiireCnt,1,2,1,0)	'Java配列ｾｯﾄ
	call csMoveArray(agstrShiireDataTbl_Combo,cgintFirst)		'配列セット(仕入先)
	call csMoveArray(agstrHBunruiTbl_Combo,cgintSecond)			'配列セット(発注分類)
	call csMakeSecondArray(agstrComboFlg,agstrComboCnt,0,0,1,2)	'Java配列セット
	call csChgSecondListValue 
%>

<!--HTML本文開始-->
<body OnLoad="asSetKensu();afInnerHTML(0);afGetYoubi();csChgSecondListValue(frmKensaku.selHBunrui,frmKensaku.selShiiresaki.selectedIndex,xKiteiTbl[frmKensaku.selShiiresaki.selectedIndex],false,false,valHBunrui,txtHBunrui,cntHBunrui);parent.fraCommand.location.href='command.asp?hidSyokiHyoji=<%=agintDefDisp%>';">

<%'カレンダー%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px;left:0px; background-color:white;">
</div>

<form action="meisai.asp" method="POST" name="frmKensaku" target="fraMeisai">
	<table WIDTH="360px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = ORDER_TABLE_TITLE %>" height="15px">
		<td ALIGN="center" width="22%"><font color="white">発注想定日</font></td>
		<td ALIGN="left" width="15%"><font color="white">店舗名</font></td>
		<td ALIGN="left" bgcolor="<% = ORDER_TABLE_FIELD %>"><% = agstrTenpoNm%></td>
	</tr>
	<tr bgcolor="<% = ORDER_TABLE_TITLE %>" height="15px">
		<td ALIGN="center" bgcolor="<% = ORDER_TABLE_FIELD %>" id="idHattyuDay">&nbsp;</td>
		<td ALIGN="left"><font color="white">部門名</font></td>
		<td ALIGN="left" bgcolor="<% = ORDER_TABLE_FIELD %>"><% = agstrBumonNm %></td>
	</tr>
	<tr bgcolor="<% = ORDER_TABLE_TITLE %>" height="15px">
		<td ALIGN="center" width="22%"><font color="white">科目名</font></td>
		<td ALIGN="left" colspan="2" bgcolor="<% = ORDER_TABLE_FIELD %>">
			<font color="red"><b><% = agstrKamokuNm %></b></font></td>
	</tr>
	</table>
	<table WIDTH="360px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px">
		<td width="22%" align="left" bgcolor="<% = ORDER_TABLE_TITLE %>">
			<font color="white">表示条件</font></td>
		<td align="left" bgcolor="<% = ORDER_TABLE_FIELD %>">
			<select size="1" id="selKensu" name="selKensu" style="HEIGHT: 22px; WIDTH: 50px" onchange="asSetDispCnt(this.value)">
				<option value="5">5</option>
				<option value="10" selected>10</option>
				<option value="15">15</option>
				<option value="20">20</option>
				<option value="25">25</option>
				<option value="50">50</option>
				<option value="100">100</option>
			</select><font color="black">件</font>
			<input type="radio" name="rdoInput" onclick="afChgPhase(0);" checked>週間入力
			<input type="radio" name="rdoInput" onclick="afChgPhase(1);">確定入力
		</td>
	</tr>
	<!--発注分類データ-->
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">発注分類</font></td>
		<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" height="10px" nowrap>
			<select name="selHBunrui" style="WIDTH: 100%"></select></td></tr>
	<!--仕入先データ-->
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">仕入先</font></td>
		<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
			<select name="selShiiresaki" style="WIDTH: 100%" onchange="csChgSecondListValue(frmKensaku.selHBunrui,this.selectedIndex,xKiteiTbl[this.selectedIndex],false,false,valHBunrui,txtHBunrui,cntHBunrui);">
				<option selected value="0">選択なし</option>
				<%For xIdx=0 To Ubound(agstrShiireDataTbl_Hyoji,2)%>
				<option value="<% = agstrShiireDataTbl_Hyoji(1,xIdx) %>"><% = agstrShiireDataTbl_Hyoji(0,xIdx) %></option>
				<%Next%>
			</select>
		</td>
	</tr>
	<!--大分類データ-->
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">食材大分類</font></td>
		<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
			<select name="selDaibunrui" style="WIDTH: 100%">
				<%Call csMakeList(agstrDaibunruiTbl,1,0,0,true,agintDaibunruiCnt) %>
			</select>
		</td>
	</tr>
	<!--食材名-->	
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">食材名</font></td>
		<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
			＊<input type="text" name="txtSyokuzai" style="width:90%;" maxlength="50">＊
		</td>
	</tr>		
	<!--基点日-->
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">基点日</font>
		</td>
		<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
			<select size="1" id="Base_Year" name="selBase_Year" style="height:22px; width:55px" onchange="afGetYoubi();">
				<%For xIdx = Year(Now)-1 To Year(Now)+1%>
				<option value="<%=xIdx%>" <%If CInt(xIdx) = CInt(xYear) Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%Next%>
			</select>年
			<select size="1" id="Base_Month" name="selBase_Month" style="height:22px; width:40px" onchange="afGetYoubi();">		
				<%For xIdx = 1 To 12%>
				<option value="<%=cfZeroFmt(xIdx,2)%>" <%If CInt(xIdx) = CInt(xMonth) Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%Next%>
			</select>月		
			<select size="1" id="Base_Day" name="selBase_Day" style="height:22px; width:40px" onchange="afGetYoubi();">
				<%For xIdx = 1 To 31%>
				<option value="<%=cfZeroFmt(xIdx,2)%>" <%If CInt(xIdx) = CInt(xDay) Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%Next%>
			</select>日&nbsp;<font id="idYoubi"></font>&nbsp;
			<img src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('Base_Year','Base_Month','Base_Day','基点日','<%=agstrBaseDay%>',afGetYoubi,'<%= (Year(Now)-1)%>','<%= (Year(Now)+1)%>');" WIDTH="15" HEIGHT="14">
		</td>
	</tr>
	</table>
	<%'hidden項目%>
	<input type="hidden" name="hidWkCreate" value="1">
	<input type="hidden" name="hidPhase" value="0">
	<input type="hidden" name="hidPageHoukou" value="0">
	<input type="hidden" name="hidRecNum" value="0">
	<input type="hidden" name="hidTenpoCd" value="<%= aglngTenpoCd %>">
	<input type="hidden" name="hidBaseDay" value="<%= agstrBaseDay %>">
	<input type="hidden" name="hidHattyuDay" value="<%= agstrHattyuDay %>">
	<input type="hidden" name="hidBumonCd" value="<%= aglngBumonCd %>">
	<input type="hidden" name="hidKamokuCd" value="<%= aglngKamokuCd %>">
	<input type="hidden" name="hidTenpoKbn" value="<%= agintTenpoKbn %>">
	<input type="hidden" name="hidWkTime" value>
	<input type="hidden" name="hidZumi" value="0">
	<input type="hidden" name="hidZensyuRiyou" value="<%= Request("hidZensyuRiyou") %>">
	<input type="hidden" name="hidTekiyoDispKbn" value="<%= apTekiyoDispKbn%>">
</form>
</body>
<%
End Sub
%>


<%
Sub asErrorHTML(pIndex)
'************************************************************************
'*  関数名　　: asErrorHTML
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: pIndex:ｴﾗｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/09/19 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "error.asp?errorCd=<% = pIndex %>";
}
//-->
</script>
<body OnLoad="GotoError();"></body>

<%
End Sub
%>

<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化

//曜日名表示
function afGetYoubi()
{
	frmKensaku.hidBaseDay.value=frmKensaku.selBase_Year.value + '/' + frmKensaku.selBase_Month.value + '/' + frmKensaku.selBase_Day.value
	<% csGetDayname "document.frmKensaku.selBase_Year", _
					"document.frmKensaku.selBase_Month", _
					"document.frmKensaku.selBase_Day","idYoubi" %>
	return true;
}
function afInnerHTML(pPhase)
{
	if (pPhase==0){
//		idHattyuDay.innerText = '　';}
		idHattyuDay.innerText = '<%= right(agstrHattyuDay,5) & "(" & WeekDayName(WeekDay(agstrHattyuDay),true) & ")"%>';}
	else{
		idHattyuDay.innerText = '<%= right(agstrHattyuDay,5) & "(" & WeekDayName(WeekDay(agstrHattyuDay),true) & ")"%>';}
}
function afChgPhase(pPhase)
{
	frmKensaku.hidPhase.value=pPhase;
	afInnerHTML(pPhase);
	if (pPhase==1){
		frmKensaku.selBase_Year.value='<%=left(Format(DateAdd("d",1,agstrHattyuDay),"yyyy/mm/dd"),4)%>'
		frmKensaku.selBase_Month.value='<%=Mid(Format(DateAdd("d",1,agstrHattyuDay),"yyyy/mm/dd"),6,2)%>'
		frmKensaku.selBase_Day.value='<%=right(Format(DateAdd("d",1,agstrHattyuDay),"yyyy/mm/dd"),2)%>'
		afGetYoubi();}
	else{
		frmKensaku.selBase_Year.value='<%=left(agstrBaseDay,4)%>'
		frmKensaku.selBase_Month.value='<%=Mid(agstrBaseDay,6,2)%>'
		frmKensaku.selBase_Day.value='<%=right(agstrBaseDay,2)%>'
		afGetYoubi();}
}
//-->
</script>
</html>
