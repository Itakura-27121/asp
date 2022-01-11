<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴　　	: 2002/01/10 Ver 001 版数を001とする  by 高松
'*  　　　　		: 2010/04/26 Rev 10.4.26 ｼﾞｰ、ｻﾞｰ、SVR対応、SVF化対応 by 宮本
'*                  : Rev 16.5.31  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'*                  : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
'変数宣言
Dim aglngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aglngTenpoCd				'店舗ｺｰﾄﾞ

Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ
Dim agstrSysDate				'ｼｽﾃﾑ日付
Dim agstrDateG_F				'対象期間月度FROM
Dim agstrDateG_T				'対象期間月度TO
Dim agintNendoFlg				'年度ﾌﾗｸﾞ
Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
Dim agstrNendo
Dim agstrGetudo
Dim agstrKessanD				'決算日
Dim agstrKessanM				'決算月

Dim agintKBN					'店舗区分
Dim agstrTenpoTbl()				'店舗保存配列
Dim aglngTenpoCnt				'店舗保存件数
Dim agstrTenpoFlg               '戻り値

Dim agstrBumonTbl()				'部門保存配列
Dim aglngBumonCnt				'部門保存件数
Dim agstrBumonFlg               '戻り値

Dim agstrDaiBunruiTbl()			'大分類保存配列
Dim aglngDaiBunruiCnt			'大分類保存件数
Dim agstrDaiBunruiFlg           '戻り値

Dim agstrCyuBunruiTbl()			'中分類保存配列
Dim aglngCyuBunruiCnt			'中分類保存件数
Dim agstrCyuBunruiFlg           '戻り値

Dim agintTankaKbn               '単価計算区分
Dim agstrSimeYM					'締め年月
Dim agstrDate_F					'対象期間FROM
Dim agstrDate_T					'対象期間TO

Dim astrReqSelKigyoTenpoCSV		'企業+店舗CSV(閉店店舗対応)
Dim agstrPrcID					'プログラムID

Dim apstrSanshoDay          '参照日付
Dim apblnSanshoDispFlg      '参照情報表示エリア表示フラグ
'表示最小年
Dim apstrMinFromYear        '日指定時

%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="common_vbscript.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
-->
</script>

</head>

<%

	call asMain()
	
	call csOpenTenpoSubWin()

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/10 Ver 001 版数を001とする  by 高松
'*  　　　　  : 2010/04/26 Rev 10.4.26 ｼﾞｰ、ｻﾞｰ、SVR対応、SVF化対応 by 宮本
'*            : 2016/05/24 Rev 16.5.24   No.16_11 検索条件制御(売上一部機能) 新規作成 by 江崎
'************************************************************************
Dim xResult
	
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	agstrPrcID     = Right(Session("PROCID"),1)

	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call asErrorHTML
		exit sub
	end if

	'店舗区分を取得
	if (afGetTenpoKbn=false) then
		call asErrorHTML
		exit sub
	end if

	'店舗CSVを取得(閉店店舗対応)
	if (afGetTenpoCSV=false) then
		call asErrorHTML
		exit sub
	end if

	'検索条件の店舗ﾃﾞｰﾀ取得
	if (afGetTenpo=false) then
		call asErrorHTML
		exit sub
	end if
	
	'検索条件の部門ﾃﾞｰﾀ取得
	if (afGetBumon=false) then
		call asErrorHTML
		exit sub
	end if
	
	'検索条件の大分類ﾃﾞｰﾀ取得
	if (afGetDaiBunrui=false) then
		call asErrorHTML
		exit sub
	end if
	
	'検索条件の中分類ﾃﾞｰﾀ取得
	if (afGetCyuBunrui=false) then
		call asErrorHTML
		exit sub
	end if
	
	'在庫ｺﾝﾄﾛｰﾙﾃﾞｰﾀ取得
	if (afGetZaikoControl=false) then
		call asErrorHTML
		exit sub
	end if

    '対象参照期間取得(管理者以外)
    If Trim(CStr(Session("ComType"))) <> CON_ASPIT Then
        xResult = afGetSanshoKikan(aglngKigyoCd, Session("PROCID"), True, apstrSanshoDay)
        Select Case xResult
        Case SQL_SUCCESS
            apblnSanshoDispFlg = True
        Case SQL_DATA_NONE
            apblnSanshoDispFlg = False
        Case SQL_NG
		    Call asErrorHTML
		    Exit Sub
        End Select
    End If

    '参照日付を考慮した初期日付を取得する
    Call asGetSanshoYearFrom(agstrDateG_F,apstrSanshoDay, apstrMinFromYear)
	
	call asMakeMonth

	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/10 Ver 001 版数を001とする  by 高松
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    dim i
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","ggr120")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
		
	'決算日を求める
	agstrKessanD = right("00" & apstrData(1,0),2) '決算日
	agstrKessanM = right("00" & apstrData(0,0),2) '決算月
	agintNendoFlg = apstrData(2,0)	'年度ﾌﾗｸﾞ
	agintGetudoFlg = apstrData(3,0)	'月度ﾌﾗｸﾞ
	
	'月度を検索
	call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,agstrGetudo)
	'年度を検索
	agstrNendo= left(agstrGetudo,4)
	
	call csGetGetudoDate(agstrGetudo,right("00" & agstrKessanD,2),agintGetudoFlg,agstrDateG_F,agstrDateG_T)

	afGetHiduke = true

End function
%>

<%
Function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: Function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 店舗区分を取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　:  2010/04/26 Rev 10.4.26 新規作成 by 宮本
'************************************************************************
Dim apstrSql		'SQL文

	afGetTenpoKbn = False

	'店舗ｺｰﾄﾞが本部か店舗か判断	
	apstrSql = "SELECT 店舗区分 FROM M_店舗" & _
			   " WHERE 店舗CD=" & aglngTenpoCd & " and 企業CD = " & aglngKigyoCd 

	Select Case cfGetSearchData(apstrSql,agintKBN,True)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error", "ggr120")
			agintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			agintError = 2
			Exit Function
		Case SQL_SUCCESS
	End Select
		
	afGetTenpoKbn= true
	
End function
%>

<%
function afGetTenpoCSV()
'************************************************************************
'*  関数名　　: function afGetTenpoCSV() 
'*  版数　　　: 001
'*  機能概要　: 店舗CSVを取得(閉店店舗対応)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　:  2010/04/26 Rev 10.4.26 新規作成 by 宮本
'************************************************************************
	Dim xintKBN
	
	afGetTenpoCSV= false
	
	'自店舗の店舗区分が「本部」の場合のみ全店舗表示
	if agintKBN = "1" then
		xintKBN = 99
	else
		xintKBN = agintKBN
	end if

	'閉店店舗を含まない店舗データを取得：本部＋店舗＋配送
	If Not cfGetTenpoCSV(aglngKigyoCd, Session("LogonId"), xintKBN, agstrPrcID, astrReqSelKigyoTenpoCSV, True, false, agstrDateG_F, True) Then
		Call csOutputLogTxt(err.number, "afGetTenpoCSV(kensaku.asp):店舗CSV取得ｴﾗｰ", "Error", "ggr120")
		agintError = SQL_NG
		Exit Function
	End If
		
	afGetTenpoCSV= true
	
End function
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/10 Ver 001 版数を001とする  by 高松
'************************************************************************
Dim apstrSql		'SQL文
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ

	afGetTenpo = false
	

	'店舗ｺｰﾄﾞが本部か店舗か判断	
'	apstrSql = "SELECT 店舗区分 FROM M_店舗" & _
'			   " WHERE 店舗CD=" & aglngTenpoCd & " and 企業CD = " & aglngKigyoCd 
 
'	Select Case cfGetSearchData(apstrSql,agintKBN,true)
'	case SQL_NG
	'ｴﾗｰ
'		agintError = SQL_NG
'		exit function
'	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
'		agintError = 2
'		exit function
'	case SQL_SUCCESS
'	end select
	
	'店舗ﾏｽﾀからﾃﾞｰﾀ取得
	'店舗区分が「店舗」のみ
	apstrSql = " SELECT 店舗CD,店舗名称" & _
			   " FROM M_店舗" & _
			   " WHERE 企業CD=" & aglngKigyoCd 
			   
	'自店舗の店舗区分が「本部」の場合のみ全店舗表示（閉店店舗チェック）
	if agintKBN <> "1" then
		apstrSql = apstrSql & _
				   " AND 店舗CD=" & aglngTenpoCd
	else
		apstrSql = apstrSql & _
				   " AND 店舗CD IN(" & astrReqSelKigyoTenpoCSV & ")"
	end if

	apstrSql = apstrSql & _
		   " ORDER BY 店舗CD" 
	
	agstrTenpoFlg = cfMkArraySearchData(apstrSql,aglngTenpoCnt,agstrTenpoTbl,True)
	
	select case agstrTenpoFlg
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(err.number,"afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error", "ggr120")
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 2
		exit function
	case SQL_SUCCESS
	end select

	afGetTenpo = true

End function
%>

<%
function afGetBumon()
'************************************************************************
'*  関数名　　: function afGetBumon() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部門ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/10 Ver 001 版数を001とする  by 高松
'************************************************************************
Dim apstrSql		'SQL文

	afGetBumon = false
	
	apstrSql = ""
	if agintKBN = "1" then
		apstrSql = apstrSql & " SELECT 店舗CD,部門CD,部門名称" 
		apstrSql = apstrSql & " FROM M_部門" 
		apstrSql = apstrSql & " WHERE 企業CD=" & aglngKigyoCd
		apstrSql = apstrSql & " AND 店舗CD IN(" & astrReqSelKigyoTenpoCSV & ")"
		apstrSql = apstrSql & " UNION SELECT 店舗CD,0 AS 部門CD,'未設定' AS 部門名称" 
		apstrSql = apstrSql & " FROM M_店舗" 
		apstrSql = apstrSql & " WHERE 企業CD=" & aglngKigyoCd 
		apstrSql = apstrSql & " AND 店舗CD IN(" & astrReqSelKigyoTenpoCSV & ")"
		apstrSql = apstrSql & " ORDER BY 店舗CD,部門CD"
	else
		apstrSql = apstrSql & " SELECT 店舗CD,部門CD,部門名称" 
		apstrSql = apstrSql & " FROM M_部門" 
		apstrSql = apstrSql & " WHERE 企業CD=" & aglngKigyoCd & "AND" 
		apstrSql = apstrSql & "       店舗CD=" & aglngTenpoCd 
		apstrSql = apstrSql & " UNION SELECT 店舗CD,0 AS 部門CD,'未設定' AS 部門名称" 
		apstrSql = apstrSql & " FROM M_店舗" 
		apstrSql = apstrSql & " WHERE 企業CD=" & aglngKigyoCd & "AND" 
		apstrSql = apstrSql & "       店舗CD=" & aglngTenpoCd 
		apstrSql = apstrSql & " ORDER BY 店舗CD,部門CD"
	end if
	
	agstrBumonFlg = cfMkArraySearchData(apstrSql,aglngBumonCnt,agstrBumonTbl,True)
	select case agstrBumonFlg
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(err.number,"afGetBumon(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error", "ggr120")
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 3
		exit function
	case SQL_SUCCESS
	end select
	
	afGetBumon = true

End function
%>

<%
function afGetDaiBunrui()
'************************************************************************
'*  関数名　　: function afGetDaiBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の大分類ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/10 Ver 001 版数を001とする  by 高松
'************************************************************************
Dim apstrSql		'SQL文

	afGetDaiBunrui = false
	
	apstrSql = ""
	
	apstrSql = apstrSql & " SELECT 大分類CD,大分類名称" 
	apstrSql = apstrSql & " FROM M_大分類" 
	apstrSql = apstrSql & " WHERE 企業CD=" & aglngKigyoCd
	apstrSql = apstrSql & " ORDER BY 大分類CD"
	
	agstrDaiBunruiFlg = cfMkArraySearchData(apstrSql,aglngDaiBunruiCnt,agstrDaiBunruiTbl,True)
	select case agstrDaiBunruiFlg
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(err.number,"afGetDaiBunrui(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error", "ggr120")
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 5
		exit function
	case SQL_SUCCESS
	end select
	
	afGetDaiBunrui = true

End function
%>

<%
function afGetCyuBunrui()
'************************************************************************
'*  関数名　　: function afGetCyuBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の中分類ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/10 Ver 001 版数を001とする  by 高松
'*  更新履歴　: 2002/04/17 Ver 002 中分類がなくてもOK  by みやぎ
'************************************************************************
Dim apstrSql		'SQL文

	afGetCyuBunrui = false
	
	apstrSql = ""
	
	apstrSql = apstrSql & " SELECT 大分類CD,中分類CD,中分類名称" 
	apstrSql = apstrSql & " FROM M_中分類" 
	apstrSql = apstrSql & " WHERE 企業CD=" & aglngKigyoCd
	apstrSql = apstrSql & " ORDER BY 大分類CD,中分類CD"
	
	agstrCyuBunruiFlg = cfMkArraySearchData(apstrSql,aglngCyuBunruiCnt,agstrCyuBunruiTbl,True)
	select case agstrCyuBunruiFlg
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(err.number,"afGetCyuBunrui(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error", "ggr120")
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		'agintError = 6
		'exit function
	case SQL_SUCCESS
	end select
	
	afGetCyuBunrui = true

End function
%>

<%
function afGetZaikoControl()
'************************************************************************
'*  関数名　　: function afGetZaikoControl() 
'*  版数　　　: 001
'*  機能概要　: 締め年月・単価計算区分取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/10 Ver 001 版数を001とする  by 高松
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apstrY
	Dim apstrM
	
	afGetZaikoControl = false 
	
	apstrSql = " SELECT 締年月,単価計算区分 FROM M_在庫ｺﾝﾄﾛｰﾙ" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(err.number,"afGetZaikoControl(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error", "ggr120")
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 4
		exit function
	case SQL_SUCCESS
	end select
	
	'締め年月
	agstrSimeYM = apstrData(0,0)
	
	'締め年月対象期間From・To
	if isnull(agstrSimeYM) or agstrSimeYM = "" then
		apstrY = Datepart("yyyy",agstrGetudo& "/01")
		apstrM = right("00" & Datepart("m",agstrGetudo& "/01"),2)
	else
		apstrY = Datepart("yyyy",Dateadd("m",2,agstrSimeYM & "/01"))
		apstrM = right("00" & Datepart("m",Dateadd("m",2,agstrSimeYM & "/01")),2)
	end if
	call csGetGetudoDate(apstrY & "/" & apstrM,right("00" & agstrKessanD,2),agintGetudoFlg,agstrDate_F,agstrDate_T)
	
	'単価計算区分
	agintTankaKbn = apstrData(1,0)
	
	afGetZaikoControl = true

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
'*  更新履歴　: 2002/01/10 Ver 001 版数を001とする  by 高松
'************************************************************************
	cgstrSecondValueNm	= "valBumon"									'部門リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtBumon"									'部門リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntBumon"									'部門リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(agstrTenpoTbl,cgintFirst)							'配列セット(店舗)
	call csMoveArray(agstrBumonTbl,cgintSecond)							'配列セット(部門)
	call csMakeSecondArray(agstrBumonFlg,aglngTenpoCnt,0,0,1,2)			'Java配列セット
	call csResetSel
	call csChgSecondListValue()
	
	cgstrSecondValueNm	= "valCyuBunrui"								'中分類リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtCyuBunrui"								'中分類リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntCyuBunrui"								'中分類リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(agstrDaiBunruiTbl,cgintFirst)						'配列セット(大分類)
	call csMoveArray(agstrCyuBunruiTbl,cgintSecond)						'配列セット(中分類)
	call csMakeSecondArray(agstrCyuBunruiFlg,aglngDaiBunruiCnt,0,0,1,2)	'Java配列セット
	call csResetSel
	call csChgSecondListValue()
			
%>
	<!--HTML本文開始-->
	<body onload="afInnerHTML();">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">
	
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="410px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
	<%'検索条件%>	
	<tr>
		<td bgcolor="<% = GG_TABLE_TITLE %>" rowspan="2" nowrap>
			<font color="white">検索条件</font>
		</td>
		<td bgcolor="<% = GG_TABLE_FIELD %>" colspan="2" nowrap>
			<input type="radio" value="1" name="rdoMenuSyoku" onclick="afChangeMenuSyoku(1);"checked>メニュー別
			<input type="radio" value="2" name="rdoMenuSyoku" onclick="afChangeMenuSyoku(2);">食材別
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>">
				<input type="button" value="入力リセット" style="WIDTH: 100px" id="reset1" name="btnReset" 
					onclick="reset();afInnerHTML();">
			</td>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = GG_TABLE_FIELD %>" colspan="3" nowrap>
			<input type="radio" value="1" name="rdoTenpoBumon" onclick="afChangeTenpoBumon(1);" checked>店舗別
			<input type="radio" value="2" name="rdoTenpoBumon" onclick="afChangeTenpoBumon(2);">部門別
		</td>
	</tr>
	<%'出庫区分%>	
	<tr>
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">出庫区分</font>
		</td>
		<td  HEIGHT="26px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="3" nowrap id="idSyukoKbn">
		</td>
	</tr>
	<%'出庫年月日%>
    <tr>
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">出庫年月日</font>
		</td>
		<td nowrap width="260px" HEIGHT="20px" bgcolor="<% = GG_TABLE_FIELD %>" id="idTaisyo" colspan="3">
		</td>
	</tr>

	<tr>
	<%'店舗%>
		<td WIDTH="18%" HEIGHT="26px" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font>
		</td>
	<%if agintKBN = "1" then%>	
		
		<td WIDTH="35%" bgcolor="<% = GG_TABLE_FIELD %>">
			<select name="selTenpo" style="WIDTH: 130px" onchange="afChangeTenpo();">
				<%call csMakeList(agstrTenpoTbl,0,1,null,true,aglngTenpoCnt)%>
			</select>
		</td>
	<%else%>
		<td WIDTH="35%" bgcolor="<% = GG_TABLE_FIELD %>">
		<%=Session("wk_BrcName")%>
		</td>
		<input type="hidden" name="selTenpo" value="<% = aglngTenpoCd %>">
	<%end if%>
	
	<%'部門%>
		<td WIDTH="12%" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">部門名</font>
		</td>
		<td  WIDTH="35%" bgcolor="<% = GG_TABLE_FIELD %>" id="idBumon">
		</td>
	</tr>
	<tr>
	<%'大分類%>	
		<td WIDTH="18%" HEIGHT="26px" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">食材大分類名</font>
		</td>
		<td WIDTH="35%" bgcolor="<% = GG_TABLE_FIELD %>">
			<select name="selDaiBunrui" style="WIDTH: 130px" disabled="false"
					onchange="csChgSecondListValue(frmKensaku.selCyuBunrui,frmKensaku.selDaiBunrui.selectedIndex,null,true,true,valCyuBunrui,txtCyuBunrui,cntCyuBunrui);">
				<%call csMakeList(agstrDaiBunruiTbl,0,1,null,true,aglngDaiBunruiCnt)%>
			</select>
		</td>
	<%'中分類%>
		<td WIDTH="12%" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">食材中分類名</font>
		</td>
		<td  WIDTH="35%" bgcolor="<% = GG_TABLE_FIELD %>" id="idCyuBunrui">
			<select name='selCyuBunrui' style='WIDTH: 130px'  disabled="false">
			</select>
		</td>
	</tr>
	</table>
<%
    If Trim(Session("ComType")) <> CON_ASPIT And apblnSanshoDispFlg Then
%>
    <table border="0">
    <tr>
    <td colspan="4">
    <span id="idSanshoArea">
        <font color="red"><strong><%=apstrSanshoDay %>以降のデータが参照可能です。</strong></font>
    </span>
    </td>
    </tr>
    </table>
<%
    End If    
%>
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidYear" value="<% = DatePart("yyyy",agstrDate_T) %>">
		<input type="hidden" name="hidMonth" value="<% = DatePart("m",agstrDate_T) %>">
		<input type="hidden" name="hidDay" value="<% = DatePart("d",agstrDate_T) %>">
		<input type="hidden" name="hidTankaKbn" value="<% = agintTankaKbn %>">
		<input type="hidden" name="hidSimeYM" value="<% = agstrSimeYM %>">
		<input type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
		<input type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
		<input type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
		<input type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
		<input type="hidden" name="hidJyokenKbn" value="1">
		<input type="hidden" name="hidSanshoDay" value="<% = apstrSanshoDay %>">
		<input type="hidden" name="hidKitenbi" value="<% = agstrDateG_F %>">
	</form>
	</body>

	</html>
<%
End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 林田
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>
<%
Sub asMakeMonth()
'************************************************************************
'*  関数名　　: Sub asMakeMonth() 
'*  機能概要　: 日付HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/10 Ver 001 版数を001とする  by 高松
'*            : 2016/05/24 Rev 16.5.24   No.16_11 検索条件制御(売上一部機能) 新規作成 by 江崎
'*            : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
Dim apintIdx            '添字
dim apIdx               '添字
dim apIdy               '添字
dim apstrData

%>
<script Language="JavaScript">
<!--
var agstrSysDate = "" + <%=left(agstrSysDate,4)%> + <%=mid(agstrSysDate,6,2)%> + <%=right(agstrSysDate,2)%>;
var agstrDateG   = "" + <%=left(agstrDateG_T,4)%> + <%=mid(agstrDateG_T,6,2)%> + <%=right(agstrDateG_T,2)%>;

var xTenpoKbn = <%=agintKBN%>;					//店舗区分
var xKigyoCd									//企業CD

function afInnerHTML()
{
var apstrHTML;
var apOnclick;

	apOnclick="onclick='afGetYoubiFrom();afGetYoubiTo();'";

	//対象日FROM
	apstrHTML = "<select size='1' name='TaisyoFrom_Year' style='HEIGHT: 20px; WIDTH: 55px' " + apOnclick + ">";
	<%	for apintIdx = CLng(apstrMinFromYear) to cint(left(agstrDateG_T,4))
	%>	apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
	<%	next
	%>

	apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
	apstrHTML = apstrHTML + "<select name='TaisyoFrom_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
	<%for apintIdx = 1 to 12%>	
		apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
	<%next%>
	
	apstrHTML = apstrHTML + "</select>&nbsp;月&nbsp;";
		
	apstrHTML = apstrHTML + "<select name='TaisyoFrom_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
	<%for apintIdx = 1 to 31%>	
		apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
	<%next%>
	apstrHTML = apstrHTML + "</select>&nbsp;日&nbsp;<font id='YoubiFrom'></font>";
	
	apstrHTML = apstrHTML + "&nbsp;～　<br>";
	
	//対象日TO
	apstrHTML = apstrHTML + "<select size='1' name='TaisyoTo_Year' style='HEIGHT: 20px; WIDTH: 55px' " + apOnclick + ">";
	<%for apintIdx = CLng(apstrMinFromYear) to cint(left(agstrDateG_T,4))%>	
		apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
	<%next%>

	apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
	apstrHTML = apstrHTML + "<select name='TaisyoTo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
	<%for apintIdx = 1 to 12%>	
		apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
	<%next%>	
	
	apstrHTML = apstrHTML + "</select>&nbsp;月&nbsp;";
	
	apstrHTML = apstrHTML + "<select name='TaisyoTo_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
	<%for apintIdx = 1 to 31%>	
		apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
	<%next%>	
	apstrHTML = apstrHTML + "</select>&nbsp;日&nbsp;<font id='YoubiTo'></font>";

	idTaisyo.innerHTML=apstrHTML;
	
	frmKensaku.TaisyoFrom_Year.value=<% = left(agstrSysDate,4) %>;
	frmKensaku.TaisyoFrom_Month.value="<% = mid(agstrSysDate,6,2) %>";
	frmKensaku.TaisyoFrom_Day.value="<% = right(agstrSysDate,2) %>";
	frmKensaku.TaisyoTo_Year.value=<% = left(agstrSysDate,4) %>;
	frmKensaku.TaisyoTo_Month.value="<% = mid(agstrSysDate,6,2) %>";
	frmKensaku.TaisyoTo_Day.value="<% = right(agstrSysDate,2) %>";
	//曜日FROM・TO
	afGetYoubiFrom();
	afGetYoubiTo();
	//検索条件(メニュー別・食材別)
	afChangeMenuSyoku(1);
	//検索条件(店舗別・部門別)
	afChangeTenpoBumon(1);
	//中分類設定
	csChgSecondListValue(frmKensaku.selCyuBunrui,frmKensaku.selDaiBunrui.selectedIndex,null,true,true,valCyuBunrui,txtCyuBunrui,cntCyuBunrui);
}

//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmKensaku.TaisyoFrom_Year", _
					"document.frmKensaku.TaisyoFrom_Month", _
					"document.frmKensaku.TaisyoFrom_Day","YoubiFrom" %>
	return true;
}

function afGetYoubiTo()
{
	<% csGetDayname "document.frmKensaku.TaisyoTo_Year", _
					"document.frmKensaku.TaisyoTo_Month", _
					"document.frmKensaku.TaisyoTo_Day","YoubiTo" %>
	return true;
}


//対象期間チェック
function afTaisyobiChk()
{
	var apstrChkDate;
	var apstrYF;
	var apstrYT;
	var apstrDay;
	
	//年
	//対象年(From,To)大小比較チェック
	if (frmKensaku.TaisyoFrom_Year.value > frmKensaku.TaisyoTo_Year.value){
		alert("年の範囲指定が誤っています");
		frmKensaku.TaisyoFrom_Year.focus();
		return false;
	}
	
	apstrChkDate = frmKensaku.hidYear.value;
	
	//在庫締日＋２ヶ月度以降はエラー
	if (eval(apstrChkDate) < eval(frmKensaku.TaisyoTo_Year.value)) {
		frmKensaku.TaisyoTo_Year.focus();
		alert("在庫管理日付より未来日付は入力できません");
		return false;
	}

	//月	
	//対象年月	(From,To)大小比較チェック
	if (frmKensaku.TaisyoFrom_Year.value + "/" + frmKensaku.TaisyoFrom_Month.value > frmKensaku.TaisyoTo_Year.value + "/" + frmKensaku.TaisyoTo_Month.value) {
		frmKensaku.TaisyoFrom_Month.focus();
		alert("月の範囲指定が誤っています");
		return false;
	}

	apstrChkDate = frmKensaku.hidYear.value + "/" + frmKensaku.hidMonth.value;
	
	//在庫締日＋２ヶ月度以降はエラー
	if (apstrChkDate < frmKensaku.TaisyoTo_Year.value + "/" + frmKensaku.TaisyoTo_Month.value) {
		frmKensaku.TaisyoTo_Year.focus();
		alert("在庫管理日付より未来日付は入力できません");
		return false;
	}

	//日	
	//対象年月日(From,To)妥当チェック
	<% csChkDate "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day" %>
	<% csChkDate "frmKensaku.TaisyoTo_Year", "frmKensaku.TaisyoTo_Month", "frmKensaku.TaisyoTo_Day" %>

	//対象年月日(From,To)大小比較チェック
	<% csDatecompare "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day", _
					 "frmKensaku.TaisyoTo_Year","frmKensaku.TaisyoTo_Month","frmKensaku.TaisyoTo_Day" %>

	//在庫締日＋２ヶ月度以降はエラー
	if (afSysDateCompare(document.frmKensaku.TaisyoTo_Year,document.frmKensaku.TaisyoTo_Month,document.frmKensaku.TaisyoTo_Day)==false){return false};
		
	//}

	return true;

}

//在庫管理日付大小比較チェック
function afSysDateCompare(xTaisyoYear,xTaisyoMonth,xTaisyoDay)
{
	var xYear = document.frmKensaku.hidYear.value;
	var xMonth = document.frmKensaku.hidMonth.value;
	var xDay = document.frmKensaku.hidDay.value;
	var xDate;
	var xTaisyoTo;
	
	//在庫管理月のフォーマット
	xDate = xYear;
	if (xMonth.length == 1){
		xDate = xDate + "0" + xMonth;
	}else{
		xDate = xDate + xMonth;
	}
	
	//在庫管理日のフォーマット
	if (xDay.length == 1){
		xDate = xDate + "0" + xDay;
	}else{
		xDate = xDate + xDay;
	}
	
	//対象月TOのフォーマット
	xTaisyoTo = xTaisyoYear.value;
	if (xTaisyoMonth.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xTaisyoMonth.value;
	}else{
		xTaisyoTo = xTaisyoTo + xTaisyoMonth.value;
	}
	
	//対象日TOのフォーマット
	if (xTaisyoDay.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xTaisyoDay.value;
	}else{
		xTaisyoTo = xTaisyoTo + xTaisyoDay.value;
	}

	//大小比較
	if (eval(xTaisyoTo) > eval(xDate)){
		alert("在庫管理日付より未来日付は入力できません");
		return false;
	}
	
	//未来日付は指定できない
	xDate = "<%=Format(now,"yyyymmdd")%>"
    if (eval(xTaisyoTo) > eval(xDate)){
        alert("未来日付は指定できません");
        return false;
    }
	return true;
}

//検索条件(メニュー別・食材別)をクリックされた場合
function afChangeMenuSyoku(apintFlg)
{
var apstrHTML;
	switch(Number(apintFlg)){
	//メニュー別
	case 1:
		//検索条件(売上出庫・入力出庫・全て)を選択不可
		apstrHTML = "　";
		idSyukoKbn.innerHTML=apstrHTML;
		//分類選択不可
		frmKensaku.selDaiBunrui.setAttribute("disabled", true);
		frmKensaku.selCyuBunrui.setAttribute("disabled", true);
		break;
	//食材別
	case 2:
		//検索条件(売上出庫・入力出庫・全て)を選択可
		apstrHTML = "";
		apstrHTML = apstrHTML + "<input type='radio' value='0' name='rdoSyukoKbn'>売上出庫";
		apstrHTML = apstrHTML + "<input type='radio' value='1' name='rdoSyukoKbn'>入力出庫";
		apstrHTML = apstrHTML + "<input type='radio' value='2' name='rdoSyukoKbn' checked>全て";
		idSyukoKbn.innerHTML=apstrHTML;
		//分類選択可
		frmKensaku.selDaiBunrui.removeAttribute("disabled");
		frmKensaku.selCyuBunrui.removeAttribute("disabled");
		break;
	}
}

//検索条件(店舗別・部門別)をクリックされた場合
function afChangeTenpoBumon(apintFlg)
{
var apstrHTML;
	switch(Number(apintFlg)){
	//店舗別
	case 1:
		frmKensaku.hidJyokenKbn.value = "1";
		apstrHTML = "<input type='hidden' name='selBumon' value='0'>　";
		idBumon.innerHTML=apstrHTML;
		break;
	//部門別
	case 2:
		frmKensaku.hidJyokenKbn.value = "2";
		if (xTenpoKbn == "1"){
			apstrHTML = "<select name='selBumon' style='WIDTH: 130px'></select>";
			idBumon.innerHTML=apstrHTML;
			csChgSecondListValue(frmKensaku.selBumon,frmKensaku.selTenpo.selectedIndex,null,true,true,valBumon,txtBumon,cntBumon);
		}else{
			apstrHTML = "<select name='selBumon' style='WIDTH: 130px'></select>";
			idBumon.innerHTML=apstrHTML;
			csChgSecondListValue(frmKensaku.selBumon,0,null,false,true,valBumon,txtBumon,cntBumon);
		}
		break;
	}
}

//コンボボックスの店舗が変更された場合
function afChangeTenpo()
{
	if (frmKensaku.hidJyokenKbn.value == "2"){
		csChgSecondListValue(frmKensaku.selBumon,frmKensaku.selTenpo.selectedIndex,null,true,true,valBumon,txtBumon,cntBumon);
	}
}

//-->
</script>
<%
end sub
%>
