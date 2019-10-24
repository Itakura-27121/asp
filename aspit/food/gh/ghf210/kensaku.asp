<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/03/21 Ver 001 版数を001とする  by toho大森
'*  　　　　　　　: 2005/05/09 Ver 002 科目対応  by toho大森
'*  　　　　　　　: 2005/06/27 Ver 003 食材計算分のみを既定に  by toho大森
'*  　　　　　　　: 2005/07/15 Ver 004 発注分類・仕入先の抽出方法変更  by toho大森
'*				  : 2011/05/06 Ver 11.5.6 検索部にｶﾚﾝﾀﾞｰ表示の追加 by 高木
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

Dim agstrHBunruiTbl_Hyoji()				'発注分類保存配列
Dim agstrShiireDataTbl_Hyoji()			'仕入先名保存配列
Dim agstrHBunruiTbl_Combo()				'発注分類保存配列	
Dim agstrShiireDataTbl_Combo()			'仕入先名保存配列	
Dim agstrComboFlg
Dim agstrComboCnt

Dim apintHBunruiDispKbn					'発注分類選択無し表示区分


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
	If Not afGetHBunruiDispKbn Then
		Exit sub
	End If

	'検索条件の発注分類を取得
	if afGetHBunrui = false then
		call asErrorHTML(99)
		exit sub
	end if

	'部門名称取得	
	if afGetBumon = false then
		call asErrorHTML(99)
		exit sub
	end if

	'科目名称取得	
	if afGetKamoku = false then
		call asErrorHTML(99)
		exit sub
	end if
	
	'検索条件の仕入先データ取得
	if afGetShiiresaki = false then
		call asErrorHTML(99)
		exit sub
	end if
	
	'仕入先別発注分類選択用コンボボックスデータ取得
	if afGetComboData = false then
		call asErrorHTML(99)
		exit sub
	end if
	
	'検索条件の大分類データ取得
	if afGetDaibunrui = false then
		call asErrorHTML(99)
		exit sub
	end if
	
	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
Function afGetHBunruiDispKbn()
'************************************************************************
'*  関数名　　: function afGetHBunruiDispKbn() 
'*  版数　　　: 001
'*  機能概要　: 発注分類選択無し表示区分取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2011/06/10 Ver 001 版数を001とする  by takaki
'************************************************************************
	Dim xTemp
	Dim xOrder()
	Dim xSql

	afGetHBunruiDispKbn = False
	
	xSql = ""
	xSql = xSql & "SELECT OB選択表示区分"
	xSql = xSql & "  FROM M_発注入力項目設定"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xOrder, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetHBunruiDispKbn(kensaku.asp):" & err.Description, "Error", "ghf210")
			agintError = 99
			Exit Function
		Case SQL_DATA_NONE
			apintHBunruiDispKbn=0
		Case SQL_SUCCESS
			apintHBunruiDispKbn=xOrder(0,0)
	End Select
	
	'正常終了
	afGetHBunruiDispKbn = True
	
End Function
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
'*  更新履歴　: 2005/03/21 Ver 001 版数を001とする  by toho大森
'*  　　　　　: 2005/07/15 Ver 002 発注分類・仕入先の抽出方法変更  by toho大森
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
		exit function
	end select	

'◆配送部門対応としてSQL大幅変更 ⇒ 仕入先発注に沿う◆
'	xSql = "SELECT 発注分類名称,CONVERT(VARCHAR,M_発注分類選択.発注分類CD)," & _
'		   "M_発注分類選択.仕入先CD,M_店舗仕入先選択.優先順位 FROM M_店舗仕入先選択 " & _
'		   "INNER JOIN M_発注分類選択 " & _
'		   " ON  M_発注分類選択.企業CD = M_店舗仕入先選択.企業CD " & _
'		   " AND M_発注分類選択.店舗CD = M_店舗仕入先選択.店舗CD " & _
'		   " AND M_発注分類選択.仕入先CD = M_店舗仕入先選択.仕入先CD " & _
'		   "LEFT JOIN M_発注分類 " & _
'		   " ON  M_発注分類選択.企業CD = M_発注分類.企業CD " & _
'		   " AND M_発注分類選択.店舗CD = M_発注分類.店舗CD " & _
'		   " AND M_発注分類選択.発注分類CD = M_発注分類.発注分類CD " 
'	if xSelFlg = true then
'		xSql = xSql & "INNER JOIN (SELECT * FROM M_部門発注分類選択 "
'		xSql = xSql & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & " AND 部門CD = " & aglngBumonCd & " AND 業店判断ﾌﾗｸﾞ=1) AS WK_部門選択 "
'		xSql = xSql & "ON M_発注分類.企業CD=WK_部門選択.企業CD "
'		xSql = xSql & "AND M_発注分類.店舗CD=WK_部門選択.店舗CD "
'		xSql = xSql & "AND M_発注分類.発注分類CD=WK_部門選択.発注分類CD "
'	end if
'	xSql = xSql & "INNER JOIN M_店舗 " & _
'		   " ON M_発注分類選択.企業CD = M_店舗.企業CD " & _
'		   " AND M_発注分類選択.店舗CD = M_店舗.店舗CD " & _
'		   "WHERE M_発注分類選択.企業CD = " & aglngKigyoCd & _
'		   " AND M_発注分類選択.店舗CD = " & aglngTenpoCd & " " & _
'		   " AND M_発注分類選択.業店判断ﾌﾗｸﾞ = 1 " 
'	xSql = xSql & "UNION " & _
'		   "SELECT '(業態)' + M_業態発注分類.発注分類名称," & _
'		   "'1' + RIGHT('000' + CONVERT(VARCHAR,M_発注分類選択.発注分類CD),4)," & _
'		   "M_店舗仕入先選択.仕入先CD,M_店舗仕入先選択.優先順位  FROM M_店舗仕入先選択 " & _
'		   "INNER JOIN M_店舗 " & _
'		   " ON M_店舗仕入先選択.企業CD = M_店舗.企業CD " & _
'		   " AND M_店舗仕入先選択.店舗CD = M_店舗.店舗CD " & _
'		   "INNER JOIN M_発注分類選択 " & _
'		   " ON  M_発注分類選択.企業CD = M_店舗仕入先選択.企業CD " & _
'		   " AND M_発注分類選択.店舗CD = M_店舗仕入先選択.店舗CD " & _
'		   " AND M_発注分類選択.仕入先CD = M_店舗仕入先選択.仕入先CD " & _
'		   "LEFT JOIN M_業態発注分類 " & _
'		   " ON  M_発注分類選択.企業CD = M_業態発注分類.企業CD " & _
'		   " AND M_発注分類選択.発注分類CD = M_業態発注分類.発注分類CD " & _
'		   " AND M_業態発注分類.業態CD = M_店舗.業態CD " 
'	if xSelFlg = true then
'		xSql = xSql & "INNER JOIN (SELECT * FROM M_部門発注分類選択 "
'		xSql = xSql & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & " AND 部門CD = " & aglngBumonCd & " AND 業店判断ﾌﾗｸﾞ=1) AS WK_部門選択 "
'		xSql = xSql & "ON M_店舗.企業CD=WK_部門選択.企業CD "
'		xSql = xSql & "AND M_店舗.店舗CD=WK_部門選択.店舗CD "
'		xSql = xSql & "AND M_業態発注分類.発注分類CD=WK_部門選択.発注分類CD "
'	end if
'	xSql = xSql & "WHERE M_発注分類選択.企業CD = " & aglngKigyoCd & _
'		   " AND M_発注分類選択.店舗CD = " & aglngTenpoCd & " " & _ 
'		   " AND M_発注分類選択.業店判断ﾌﾗｸﾞ = 0 "
'	xSql = xSql & "UNION " & _
'		   "SELECT 発注分類名称,CONVERT(VARCHAR,M_発注分類.発注分類CD)," & _
'		   "M_店舗仕入先選択.仕入先CD,M_店舗仕入先選択.優先順位  FROM M_店舗仕入先選択 " & _
'		   "INNER JOIN M_店舗 " & _
'		   " ON M_店舗仕入先選択.企業CD = M_店舗.企業CD " & _
'		   " AND M_店舗仕入先選択.店舗CD = M_店舗.店舗CD " & _
'		   "INNER JOIN M_発注分類 " & _
'		   " ON  M_店舗仕入先選択.企業CD = M_発注分類.企業CD " & _
'		   " AND M_店舗仕入先選択.店舗CD = M_発注分類.店舗CD " 
'	if xSelFlg = true then
'		xSql = xSql & "INNER JOIN (SELECT * FROM M_部門発注分類選択 "
'		xSql = xSql & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & " AND 部門CD = " & aglngBumonCd & " AND 業店判断ﾌﾗｸﾞ=1) AS WK_部門選択 "
'		xSql = xSql & "ON M_発注分類.企業CD=WK_部門選択.企業CD "
'		xSql = xSql & "AND M_発注分類.店舗CD=WK_部門選択.店舗CD "
'		xSql = xSql & "AND M_発注分類.発注分類CD=WK_部門選択.発注分類CD "
'	end if
'	xSql = xSql & "LEFT JOIN M_発注分類選択 " & _
'		   " ON  M_発注分類選択.企業CD = M_店舗仕入先選択.企業CD " & _
'		   " AND M_発注分類選択.店舗CD = M_店舗仕入先選択.店舗CD " & _
'		   " AND M_発注分類選択.仕入先CD = M_店舗仕入先選択.仕入先CD " & _
'		   " AND M_発注分類選択.業店判断ﾌﾗｸﾞ = 1 " & _
'		   "LEFT JOIN M_発注分類選択 G_発注分類選択" & _
'		   " ON  G_発注分類選択.企業CD = M_店舗仕入先選択.企業CD " & _
'		   " AND G_発注分類選択.店舗CD = M_店舗仕入先選択.店舗CD " & _
'		   " AND G_発注分類選択.仕入先CD = M_店舗仕入先選択.仕入先CD " & _
'		   " AND G_発注分類選択.業店判断ﾌﾗｸﾞ = 0 " & _ 
'		   "WHERE M_店舗仕入先選択.企業CD = " & aglngKigyoCd & _
'		   " AND M_店舗仕入先選択.店舗CD = " & aglngTenpoCd & " " & _
'		   " AND M_発注分類選択.企業CD IS NULL " & _
'		   " AND G_発注分類選択.企業CD IS NULL " 
'	xSql = xSql & "UNION " & _
'		   "SELECT '(業態)' + M_業態発注分類.発注分類名称," & _
'		   "'1' + RIGHT('000' + CONVERT(VARCHAR,M_業態発注分類.発注分類CD),4)," & _
'		   "M_店舗仕入先選択.仕入先CD,M_店舗仕入先選択.優先順位  FROM M_店舗仕入先選択 " & _
'		   "INNER JOIN M_店舗 " & _
'		   " ON M_店舗仕入先選択.企業CD = M_店舗.企業CD " & _
'		   " AND M_店舗仕入先選択.店舗CD = M_店舗.店舗CD " & _
'		   "INNER JOIN M_業態発注分類 " & _
'		   " ON  M_店舗.企業CD = M_業態発注分類.企業CD " & _
'		   " AND M_店舗.業態CD = M_業態発注分類.業態CD " 
'	if xSelFlg = true then
'		xSql = xSql & "INNER JOIN (SELECT * FROM M_部門発注分類選択 "
'		xSql = xSql & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & " AND 部門CD = " & aglngBumonCd & " AND 業店判断ﾌﾗｸﾞ=1) AS WK_部門選択 "
'		xSql = xSql & "ON M_店舗.企業CD=WK_部門選択.企業CD "
'		xSql = xSql & "AND M_店舗.店舗CD=WK_部門選択.店舗CD "
'		xSql = xSql & "AND M_業態発注分類.発注分類CD=WK_部門選択.発注分類CD "
'	end if
'	xSql = xSql & "LEFT JOIN M_発注分類選択 " & _
'		   " ON  M_発注分類選択.企業CD = M_店舗仕入先選択.企業CD " & _
'		   " AND M_発注分類選択.店舗CD = M_店舗仕入先選択.店舗CD " & _
'		   " AND M_発注分類選択.仕入先CD = M_店舗仕入先選択.仕入先CD " & _
'		   " AND M_発注分類選択.業店判断ﾌﾗｸﾞ = 0 " & _ 
'		   "LEFT JOIN M_発注分類選択 T_発注分類選択" & _
'		   " ON  T_発注分類選択.企業CD = M_店舗仕入先選択.企業CD " & _
'		   " AND T_発注分類選択.店舗CD = M_店舗仕入先選択.店舗CD " & _
'		   " AND T_発注分類選択.仕入先CD = M_店舗仕入先選択.仕入先CD " & _
'		   " AND T_発注分類選択.業店判断ﾌﾗｸﾞ = 1 " & _ 
'		   "WHERE M_店舗仕入先選択.企業CD = " & aglngKigyoCd & _
'		   " AND M_店舗仕入先選択.店舗CD = " & aglngTenpoCd & " " & _ 
'		   " AND M_発注分類選択.企業CD IS NULL " & _
'		   " AND T_発注分類選択.企業CD IS NULL " 
'	xSql = xSql & "UNION " & _
'		   "SELECT 発注分類名称,CONVERT(VARCHAR,M_発注分類.発注分類CD),0,0 " & _
'		   "FROM M_発注分類 " 
'	if xSelFlg = true then
'		xSql = xSql & "INNER JOIN (SELECT * FROM M_部門発注分類選択 "
'		xSql = xSql & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & " AND 部門CD = " & aglngBumonCd & " AND 業店判断ﾌﾗｸﾞ=1) AS WK_部門選択 "
'		xSql = xSql & "ON M_発注分類.企業CD=WK_部門選択.企業CD "
'		xSql = xSql & "AND M_発注分類.店舗CD=WK_部門選択.店舗CD "
'		xSql = xSql & "AND M_発注分類.発注分類CD=WK_部門選択.発注分類CD "
'	end if
'	xSql = xSql & "INNER JOIN M_店舗 " & _
'		   " ON M_発注分類.企業CD = M_店舗.企業CD " & _
'		   " AND M_発注分類.店舗CD = M_店舗.店舗CD " & _
'		   "WHERE M_発注分類.企業CD = " & aglngKigyoCd & " "  & _
'		   "  AND M_発注分類.店舗CD = " & aglngTenpoCd & " " 
'	xSql = xSql & "UNION " & _
'		   "SELECT '(業態)' + 発注分類名称," & _
'		   "'1' + RIGHT('000' + CONVERT(VARCHAR,M_業態発注分類.発注分類CD),4),0,0 " & _
'		   "FROM M_業態発注分類 INNER JOIN M_店舗 " & _
'		   "ON M_業態発注分類.企業CD = M_店舗.企業CD " & _
'		   "AND M_業態発注分類.業態CD = M_店舗.業態CD " 
'	if xSelFlg = true then
'		xSql = xSql & "INNER JOIN (SELECT * FROM M_部門発注分類選択 "
'		xSql = xSql & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & " AND 部門CD = " & aglngBumonCd & " AND 業店判断ﾌﾗｸﾞ=1) AS WK_部門選択 "
'		xSql = xSql & "ON M_店舗.企業CD=WK_部門選択.企業CD "
'		xSql = xSql & "AND M_店舗.店舗CD=WK_部門選択.店舗CD "
'		xSql = xSql & "AND M_業態発注分類.発注分類CD=WK_部門選択.発注分類CD "
'	end if
'	xSql = xSql & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " & _
'		   "  AND M_店舗.店舗CD = " & aglngTenpoCd & " " 
'	xSql = xSql & "UNION " & _
'		   "SELECT '選択なし',0,0,0 " & _
'		   "FROM M_企業 " & _
'		   "WHERE 企業CD = " & aglngKigyoCd & " " 
'	xSql = xSql & "UNION " & _
'		   "SELECT '選択なし',0,M_店舗仕入先選択.仕入先CD,M_店舗仕入先選択.優先順位 " & _
'		   "FROM M_店舗仕入先選択 " & _
'		   "WHERE 企業CD = " & aglngKigyoCd & " " & _ 
'		   " AND M_店舗仕入先選択.店舗CD = " & aglngTenpoCd & " " & _ 
'		   "ORDER BY 4,3,2"
'
'	select case cfMkArraySearchData(xSql,agintHBunruiCnt,agstrHBunruiTbl,false)
'	case SQL_NG
'	'ｴﾗｰ
'		call asErrorHTML(99)
'		exit function
'	case SQL_SUCCESS
'		for xIdx=0 to ubound(agstrShiireTbl,2)
'			for xRow=0 to ubound(agstrHBunruiTbl,2)
'				'配送部門はスルーする
'				if left(agstrShiireTbl(1,xIdx),1) <> "h" then
'					if ccur(agstrHBunruiTbl(2,xRow))=ccur(agstrShiireTbl(1,xIdx)) then
'						agstrHBunruiTbl(2,xRow)= right("00" & cstr(xIdx),2) + right("00000000" & cstr(agstrShiireTbl(1,xIdx)),8)
'					end if
'				end if
'			next
'			agstrShiireTbl(1,xIdx)= right("00" & cstr(xIdx),2) + right("00000000" & cstr(agstrShiireTbl(1,xIdx)),8)
'		next
'	end select

	xSql = "SELECT M_発注分類.発注分類名称,CONVERT(varchar,M_発注分類.発注分類CD),0 FROM M_発注分類 "
	if xSelFlg = true then
		xSql = xSql & "INNER JOIN (SELECT * FROM M_部門発注分類選択 "
		xSql = xSql & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & " AND 部門CD = " & aglngBumonCd & " AND 業店判断ﾌﾗｸﾞ=1) AS WK_部門選択 "
		xSql = xSql & "ON M_発注分類.企業CD=WK_部門選択.企業CD "
		xSql = xSql & "AND M_発注分類.店舗CD=WK_部門選択.店舗CD "
		xSql = xSql & "AND M_発注分類.発注分類CD=WK_部門選択.発注分類CD "
	end if
	xSql = xSql & "WHERE M_発注分類.企業CD = " & aglngKigyoCd & " AND M_発注分類.店舗CD = " & aglngTenpoCd & " "
	xSql = xSql & "UNION ALL "
	xSql = xSql & "SELECT '(業態)' + M_業態発注分類.発注分類名称,'G' + CONVERT(varchar,M_業態発注分類.発注分類CD),1 "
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
	xSql = xSql & "ORDER BY 3,2"
	select case cfMkArraySearchData(xSql,xTemp,agstrHBunruiTbl_Hyoji,false)
	case SQL_DATA_NONE
	'検索データ無し
		redim agstrHBunruiTbl_Hyoji(1,0)
		agstrHBunruiTbl_Hyoji(1,0) = "データ無し"
	case SQL_NG
	'エラー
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
'*  更新履歴　: 2005/03/21 Ver 001 版数を001とする  by toho大森
'************************************************************************

	afGetBumon = false
	
	xStr = "SELECT 部門名称 FROM M_部門 where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd & " and 部門CD = " & aglngBumonCd
	Select Case cfGetSearchData(xStr,agstrBumonNm,false)
	case SQL_NG
	'エラー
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
'*  更新履歴　: 2005/05/09 Ver 001 版数を001とする  by toho大森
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
'*  版数　　　: 001
'*  機能概要　: 検索条件の仕入先データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2005/03/21 Ver 001 版数を001とする  by toho大森
'*  　　　　　: 2005/07/15 Ver 002 発注分類・仕入先の抽出方法変更  by toho大森
'************************************************************************
Dim xSql		'SQL
Dim xCnt					'INDEX

	afGetShiiresaki = false
	
'◆配送部門対応としてSQL大幅変更 ⇒ 仕入先発注に沿う◆
'	'M_企業仕入先から仕入先取得
'	xSql = " SELECT '選択なし','0',0,0 FROM M_企業 WHERE 企業CD = " & aglngKigyoCd
'	xSql = xSql & " UNION "
'	xSql = xSql & " SELECT M_企業仕入先.仕入先略称,convert(varchar,M_店舗仕入先選択.仕入先CD), "
'	xSql = xSql & " CASE WHEN 業店判断ﾌﾗｸﾞ = 1 THEN CONVERT(VARCHAR,発注分類CD) ELSE '1' + RIGHT('000' + CONVERT(VARCHAR,発注分類CD),4) END "
'	xSql = xSql & ",優先順位 "
'	xSql = xSql & " FROM M_店舗仕入先選択 "
'	xSql = xSql & " INNER JOIN M_企業仕入先  " 
'	xSql = xSql & "   ON  M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD "
'	xSql = xSql & "  AND M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD "
'	xSql = xSql & " LEFT JOIN M_発注分類選択 "
'	xSql = xSql & "   ON M_発注分類選択.企業CD = M_店舗仕入先選択.企業CD "
'	xSql = xSql & "  AND M_発注分類選択.店舗CD = M_店舗仕入先選択.店舗CD "
'	xSql = xSql & "  AND M_発注分類選択.仕入先CD = M_店舗仕入先選択.仕入先CD "
'	xSql = xSql & "  AND M_発注分類選択.規定値ﾌﾗｸﾞ = 1 "
'	xSql = xSql & " WHERE M_店舗仕入先選択.企業CD = " & aglngKigyoCd & " "
'	xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = " & aglngTenpoCd & " "
'
'	xSql = xSql & " UNION "
'	xSql = xSql & " SELECT '(配送)'+WK_配送.店舗名称,'h' + convert(varchar,WK_配送.店舗CD),0,0"
'	xSql = xSql & " FROM (SELECT * FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & ") M_店舗"
'	xSql = xSql & " LEFT JOIN (SELECT * FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗区分=2) WK_配送"
'	xSql = xSql & " ON M_店舗.企業CD=WK_配送.企業CD"
'	xSql = xSql & " INNER JOIN M_配送店舗設定"
'	xSql = xSql & " ON M_配送店舗設定.企業CD=WK_配送.企業CD"
'	xSql = xSql & " AND M_配送店舗設定.配送部門CD=WK_配送.店舗CD"
'	xSql = xSql & " AND M_配送店舗設定.店舗CD=M_店舗.店舗CD"
'	xSql = xSql & " WHERE M_店舗.店舗区分<>WK_配送.店舗区分"
'	xSql = xSql & " AND  M_店舗.店舗CD=" & aglngTenpoCd 
'
'	xSql = xSql & " UNION "
'	xSql = xSql & " SELECT '(配送)'+WK_配送.店舗名称,'h' + convert(varchar,VM_店舗.配送部門CD),0,0"
'	xSql = xSql & " FROM (SELECT 企業CD,店舗CD,配送部門CD FROM VM_企業店舗食材 WHERE 企業CD=" & aglngKigyoCd & " AND 配送部門CD<>0"
'	xSql = xSql & " AND 店舗CD=" & aglngTenpoCd 
'	xSql = xSql & "       GROUP BY 企業CD,店舗CD,配送部門CD) VM_店舗"
'	xSql = xSql & " LEFT JOIN (SELECT * FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗区分=2) WK_配送"
'	xSql = xSql & " ON VM_店舗.企業CD=WK_配送.企業CD"
'	xSql = xSql & " AND VM_店舗.配送部門CD=WK_配送.店舗CD"
'	xSql = xSql & " WHERE VM_店舗.配送部門CD<>VM_店舗.店舗CD"
'
'	xSql = xSql & " ORDER BY 4,2"
'
'	agblnShiireResult = cfMkArraySearchData(xSql,agintShiireCnt,agstrShiireTbl,false)
'	select case agblnShiireResult
'	case SQL_DATA_NONE
'	'検索ﾃﾞｰﾀ無し
'		call asErrorHTML(1)
'		exit function
'	case SQL_NG
'	'ｴﾗｰ
'		call asErrorHTML(99)
'		exit function
'	end select

	'M_企業仕入先から仕入先取得
	xStr = "SELECT M_企業仕入先.仕入先略称,(RIGHT('000'+CONVERT(VARCHAR,M_店舗仕入先選択.優先順位),4)+RIGHT('00000000'+CONVERT(VARCHAR,M_店舗仕入先選択.仕入先CD),8)),M_店舗仕入先選択.仕入先CD,M_店舗仕入先選択.優先順位,1 "
	xStr = xStr & "FROM M_店舗仕入先選択 INNER JOIN M_企業仕入先 ON (M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD) "
	xStr = xStr & "AND (M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD) "
	xStr = xStr & " WHERE M_店舗仕入先選択.企業CD = " & aglngKigyoCd & " "
	xStr = xStr & " AND M_店舗仕入先選択.店舗CD = " & aglngTenpoCd & " "
	 
	xStr = xStr & " UNION SELECT '(配送)' + M_店舗.店舗名称,'h' + convert(varchar,M_店舗.店舗CD),M_店舗.店舗CD,0,2 FROM (SELECT * FROM M_店舗 "
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD <> " & aglngTenpoCd & " AND 店舗区分 = 2 "
	xStr = xStr & " ) AS M_店舗 "
	xStr = xStr & " INNER JOIN (SELECT * FROM M_配送店舗設定 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & ") M_配送店舗設定"
	xStr = xStr & " ON M_店舗.企業CD=M_配送店舗設定.企業CD"
	xStr = xStr & " AND M_店舗.店舗CD=M_配送店舗設定.配送部門CD"
	
	xStr = xStr & " UNION SELECT '(配送)'+WK_配送.店舗名称,'h' + convert(varchar,VM_店舗.配送部門CD),VM_店舗.配送部門CD,0,2"
	xStr = xStr & " FROM (SELECT 企業CD,店舗CD,配送部門CD FROM VM_企業店舗食材 WHERE 企業CD=" & aglngKigyoCd & " AND 配送部門CD<>0"
	xStr = xStr & " AND 店舗CD=" & aglngTenpoCd 
	xStr = xStr & "       GROUP BY 企業CD,店舗CD,配送部門CD) VM_店舗"
	xStr = xStr & " LEFT JOIN (SELECT * FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗区分=2) WK_配送"
	xStr = xStr & " ON VM_店舗.企業CD=WK_配送.企業CD"
	xStr = xStr & " AND VM_店舗.配送部門CD=WK_配送.店舗CD"
	xStr = xStr & " WHERE VM_店舗.配送部門CD<>VM_店舗.店舗CD"
	xStr = xStr & "   AND IsNull(WK_配送.企業CD,0)<>0"
	
	xStr = xStr & " ORDER BY 5,4,3"

	agblnShiireResult = cfMkArraySearchData(xStr,xCnt,agstrShiireDataTbl_Hyoji,false)
	select case agblnShiireResult
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(1)
		exit function
	case SQL_NG
	'ｴﾗｰ
		call asErrorHTML(99)
		exit function
	end select

	xCnt = xCnt + 1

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
''	agstrShiireDataTbl_Combo(2,0) = "null"
	If CStr(aglngHBunruiCd) = 0 Then
		agstrShiireDataTbl_Combo(2, 0) = "null"
	Else
		If Len(aglngHBunruiCd) > 4 Then
			agstrShiireDataTbl_Combo(2, 0) = "G" & CLng(Mid(aglngHBunruiCd, 2))
		Else
			agstrShiireDataTbl_Combo(2, 0) = aglngHBunruiCd
		End If
	End If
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
			agintError = 2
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
	xStr = xStr & "ORDER BY RIGHT('0000'+CONVERT(VARCHAR,M_店舗仕入先選択.優先順位),4)+RIGHT('00000000'+CONVERT(VARCHAR,分類.仕入先CD),8),分類.業店判断ﾌﾗｸﾞ DESC,分類.発注分類CD"
	xResult = cfMkArraySearchData(xStr,xTemp,xTempTbl,false)
	select case xResult
	case SQL_NG
	'エラー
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
'*  更新履歴　: 2005/03/21 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim xSql		'SQL

	afGetDaibunrui = false
	
	'SQL作成
	xSql = "SELECT 大分類名称,大分類CD FROM M_大分類 " & _
		   "WHERE 企業CD = " & aglngKigyoCd & " ORDER BY 大分類CD"
	select case cfMkArraySearchData(xSql,agintDaibunruiCnt,agstrDaibunruiTbl,false)
	case SQL_NG
	'ｴﾗｰ
		call asErrorHTML(99)
		exit function
	end select

	afGetDaibunrui = true
	
End function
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
'*  更新履歴　: 2005/03/21 Ver 001 版数を001とする  by toho大森
'*  　　　　　: 2005/05/09 Ver 002 科目対応  by toho大森
'*  　　　　　: 2005/06/27 Ver 003 食材計算分のみを既定に  by toho大森
'*			  : 2011/05/06 Ver 11.5.6 検索部にｶﾚﾝﾀﾞｰ表示の追加 by 高木
'************************************************************************
Dim xIdx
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
		<td ALIGN="center" width="22%"><font color="white">発注日</font></td>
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
		<td ALIGN="left" colspan=2 bgcolor="<% = ORDER_TABLE_FIELD %>">
		<font color="red"><B><% = agstrKamokuNm %></B></font></td>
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
			<input type="hidden" name="rdoInput">
			<input type="hidden" name="hidSearch" value=1>
			<input type="radio" name="rdoSearch" onclick="hidSearch.value=0">すべて
			<input type="radio" name="rdoSearch" onclick="hidSearch.value=1" checked>食材計算分のみ</td></tr>
			</td></tr>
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
<!--
			<select name="selShiiresaki" style="WIDTH: 100%" onchange="csChgSecondListValue(frmKensaku.selHBunrui,frmKensaku.selShiiresaki.selectedIndex,xKiteiTbl[frmKensaku.selShiiresaki.selectedIndex],false,false,valHBunrui,txtHBunrui,cntHBunrui);">
			<% call csMakeList(agstrShiireTbl,1,0,0,false,agintShiireCnt) %>
			</select></td></tr>
-->
			<select name="selShiiresaki" style="WIDTH: 100%" onchange="csChgSecondListValue(frmKensaku.selHBunrui,this.selectedIndex,xKiteiTbl[this.selectedIndex],false,false,valHBunrui,txtHBunrui,cntHBunrui);">
			<option selected value="0">選択なし</option>
<%
			for xIdx=0 to ubound(agstrShiireDataTbl_Hyoji,2)
%>
				<option value="<% = agstrShiireDataTbl_Hyoji(1,xIdx) %>"><% = agstrShiireDataTbl_Hyoji(0,xIdx) %></option>
<%
			next
%>
	<!--大分類データ-->
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">食材大分類</font></td>
		<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
			<select name="selDaibunrui" style="WIDTH: 100%">
			<% call csMakeList(agstrDaibunruiTbl,1,0,0,true,agintDaibunruiCnt) %>
			</select></td></tr>
	<!--基点日-->
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">基点日</font></td>
		<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
			<% call asSetBaseDay %>
	<!--ソート順-->
<!--
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">ソート順</font></td>
		<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
			<input type="radio" name="rdoSort" checked>食材コード
			<input type="radio" name="rdoSort" >食材名称</td></tr>
-->
		<input type="hidden" name="hidWkCreate" value="1">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidPageHoukou" value="0">
		<input type="hidden" name="hidRecNum" value="0">
		<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
		<input type="hidden" name="hidBaseDay" value="<% = agstrBaseDay %>">
		<input type="hidden" name="hidHatthuDay" value="<% = agstrHattyuDay %>">
		<input type="hidden" name="hidBumonCd" value="<% = aglngBumonCd %>">
		<input type="hidden" name="hidKamokuCd" value="<% = aglngKamokuCd %>">

		<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
		<input type="hidden" name="hidWkTime" value>
		<input type="hidden" name="hidZumi" value="0">
		<input type="hidden" name="hidZensyuRiyou" value="<% = Request("hidZensyuRiyou") %>">
		</td></tr>
	</form>
	</table>

</body>
<%
End Sub
%>

<%
Sub asSetBaseDay()
'************************************************************************
'*  関数名　　: asSetBaseDay() 
'*  版数　　　: 001
'*  機能概要　: 基点日のｾｯﾄ
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/21 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim xYear		'年
Dim xMonth		'月
Dim xDay		'日
Dim xIdx		'ｶｳﾝﾀ
	
	'年月日ｾｯﾄ
	xYear = Year(agstrBaseDay)
	xMonth = Month(agstrBaseDay)
    xDay = Day(agstrBaseDay)

%>	
	<!--年セット-->
		<select size="1" id="Base_Year" name="selBase_Year" style="HEIGHT: 22px; WIDTH: 55px" onchange="afGetYoubi();">
	<%	for xIdx = Year(Now)-1 to  Year(Now)+1
			if cint(xIdx) = cint(xYear) then %>
			    <option selected value="<%=xIdx%>"><%=xIdx%></option>
		<%  else %>        
		        <option value="<%=xIdx%>"><%=xIdx%></option>
		<%  end if
		next %>
		</select>年
	<!--月セット-->
		<select size="1" id="Base_Month" name="selBase_Month" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetYoubi();">		
	<%	for xIdx = 1 to  12
			if cint(xIdx) = cint(xMonth) then %>
			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%	else %>        
		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%  end if
		next %>
		</select>月		
	<!--日セット-->
		<select size="1" id="Base_Day" name="selBase_Day" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetYoubi();">
		
	<%	for xIdx = 1 to  31
			if cint(xIdx) = cint(xDay) then %>
			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%  else  %>        
		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%  end if
		next %>
		</select>日&nbsp;<font id="idYoubi"></font>
		<img src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
		 onclick="csSetCalender('Base_Year','Base_Month','Base_Day','基点日','<%=agstrBaseDay%>',afGetYoubi,'<%= (Year(Now)-1)%>','<%= (Year(Now)+1)%>');" WIDTH="15" HEIGHT="14">
<%
end sub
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
'*  更新履歴　: 2005/03/21 Ver 001 版数を001とする  by toho大森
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
