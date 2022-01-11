<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  機能概要		: 検索画面を表示
'*  備考	        : FCザー機能
'*  更新履歴　　	: 2010/04/26 Rev 10.4.26 新規作成 by 宮本
'*                  : 2016/05/31 Rev 16.5.31  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'*                  : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
'変数宣言
Dim apFcZerKigyoCd				'FCｻﾞｰ企業CD(ﾛｸﾞｲﾝ企業)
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

Dim agstrKigyoTbl()				'企業保存配列
Dim agintKigyoCnt				'企業保存件数
Dim agstrKigyoFlg               '戻り値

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

'企業選択用データ
Dim apstrKigyoData()	'企業データ配列
Dim aplngKigyoCnt		'企業データ件数
Dim apstrAllKigyoCd		'全抽出企業データ

'店舗選択用データ
Dim apstrAllKigyoTenpoCd'全抽出店舗データ

Dim apstrSanshoDay          '参照日付
Dim apstrMinFromYear        '日指定時
Dim apblnSanshoDispFlg      '参照情報表示エリア表示フラグ

	call csGetCookie
	call csSetCookie

%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../ggr120/common_javascript.asp"-->
<!--#INCLUDE FILE="../ggr120/common_vbscript.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->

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

    '検索部JavaScript読み込み
    Call asKensakuJavaScript()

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
'*  更新履歴　: 2010/04/26 Rev 10.4.26 新規作成 by 宮本
'*            : 2016/05/31 Rev 16.5.31  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'************************************************************************
Dim xResult
	
	apFcZerKigyoCd = Session("wk_ComCD")
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	
	call csChgSecondListValue
	call csChgThirdListValue

	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call asErrorHTML
		exit sub
	end if

	'FC企業ﾏｽﾀの取得
	if not(afGetKigyo()) then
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

    '対象参照期間取得(管理者以外)
    If Trim(Session("ComType")) <> CON_ASPIT Then
        xResult = afGetSanshoKikanByKigyo(0, 0, Request("hidKitenbi"), apstrSanshoDay)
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
'*  更新履歴　: 2010/04/26 Rev 10.4.26 新規作成 by 宮本
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    dim i
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & apFcZerKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","ggr122")
		agintError = SQL_NG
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
Function afGetKigyo()
'************************************************************************
'*  関数名　　: afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　    : FCｻﾞｰ企業を検索
'*  更新履歴　: 2010/04/26 Rev 10.4.26 新規作成 by 宮本
'************************************************************************
	Dim xIdx
	
	afGetKigyo = False
	
	'企業配列取得
	Select Case cfGetKigyoE(apFcZerKigyoCd, agstrDateG_F, "", agintKigyoCnt, agstrKigyoTbl, true)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):企業配列取得エラー(" & err.Description & ")", "Error","ggr122")
			agintError = SQL_NG
			Exit Function
			
		Case SQL_DATA_NONE,SQL_DATA_DEL
			agintError = 7
			Exit Function
			
	End Select
	
	'全取得企業CDのCSVを生成
	apstrAllKigyoCd = ""
	For xIdx = 0 To agintKigyoCnt-1
		If CLng(Trim(CStr(agstrKigyoTbl(0,xIdx)))) > 0 Then
			If apstrAllKigyoCd <> "" Then
				apstrAllKigyoCd = apstrAllKigyoCd & ","
			End If
			apstrAllKigyoCd = apstrAllKigyoCd & CStr(agstrKigyoTbl(0,xIdx))
		End If
	Next
	
	'正常終了
	afGetKigyo = True
End Function
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/26 Rev 10.4.26 新規作成 by 宮本
'************************************************************************
	afGetTenpo= false
	
dim 	xIdx
	Dim xTempCnt
				 
	'店舗配列取得
	agstrTenpoFlg = cfGetTenpoE(apFcZerKigyoCd, agstrDateG_F, "", aglngTenpoCnt, agstrTenpoTbl, true)
	select case agstrTenpoFlg
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):店舗配列取得エラー(" & err.Description & ")", "Error","ggr122")
			agintError = SQL_NG
			Exit Function
			
		Case SQL_DATA_NONE,SQL_DATA_DEL
			agintError = 2
			Exit Function
			
	End Select
	
	'全取得企業CD+店舗CDのCSVを生成
	apstrAllKigyoTenpoCd = ""
	For xIdx = 0 To aglngTenpoCnt-1
		If Trim(CStr(agstrTenpoTbl(0,xIdx))) > 0 Then
			If apstrAllKigyoTenpoCd <> "" Then
				apstrAllKigyoTenpoCd = apstrAllKigyoTenpoCd & ","
			End If
			apstrAllKigyoTenpoCd = apstrAllKigyoTenpoCd & Right("0000000" & CStr(agstrTenpoTbl(0,xIdx)),8) & Right("000" & CStr(agstrTenpoTbl(1,xIdx)),4)
		End If
	Next
	
	'親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'店舗リストカウント JAVA格納配列名
	call csMoveArray(agstrKigyoTbl,cgintFirst)						'配列セット(企業)
	call csMoveArray(agstrTenpoTbl,cgintSecond)						'配列セット(店舗)
	call csMakeSecondArray(0,agintKigyoCnt,2,3,1,2)					'Java配列セット

	'正常終了
	afGetTenpo= true
	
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
'*  更新履歴　: 2010/04/26 Rev 10.4.26 新規作成 by 宮本
'************************************************************************
Dim apstrSql		'SQL文

	afGetBumon = false
	
	apstrSql = ""
	apstrSql = apstrSql & " SELECT CASE WHEN 企業CD = " & apFcZerKigyoCd
	apstrSQL = apstrSQL & "  THEN '00000000' ELSE 企業CD END "
	apstrSql = apstrSql & " ,CASE WHEN 企業CD = " & apFcZerKigyoCd
	apstrSql = apstrSql & "  THEN '00000000' + Right('000' + Convert(Varchar, 店舗CD), 4) "
	apstrSql = apstrSql & "	 ELSE RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)"
	apstrSql = apstrSql & "        + RIGHT('000' + CONVERT(VARCHAR,店舗CD),4) END,部門CD,部門名称 "
	apstrSql = apstrSql & " FROM M_部門" 
	apstrSql = apstrSql & " WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, 企業CD) ,8)"
	apstrSql = apstrSql & "                       + Right('000' + Convert(Varchar, 店舗CD), 4) ) IN (" & apstrAllKigyoTenpoCd & ")"
	apstrSql = apstrSql & " UNION SELECT CASE WHEN 企業CD = " & apFcZerKigyoCd
	apstrSQL = apstrSQL & " THEN '00000000' ELSE 企業CD END "
	apstrSql = apstrSql & " ,CASE WHEN 企業CD = " & apFcZerKigyoCd
	apstrSql = apstrSql & "  THEN '00000000' + Right('000' + Convert(Varchar, 店舗CD), 4) "
	apstrSql = apstrSql & "	 ELSE RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)"
	apstrSql = apstrSql & "        + RIGHT('000' + CONVERT(VARCHAR,店舗CD),4) END,0 AS 部門CD,'未設定' AS 部門名称"
	apstrSql = apstrSql & " FROM M_店舗" 
	apstrSql = apstrSql & " WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, 企業CD) ,8)"
	apstrSql = apstrSql & "                       + Right('000' + Convert(Varchar, 店舗CD), 4) ) IN (" & apstrAllKigyoTenpoCd & ")"
	apstrSql = apstrSql & " ORDER BY 2,3"
	
	agstrBumonFlg = cfMkArraySearchData(apstrSql,aglngBumonCnt,agstrBumonTbl,True)
	select case agstrBumonFlg
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		Call csOutputLogTxt(err.number, "afGetBumon(kensaku.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggr122")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 3
		exit function
	case SQL_SUCCESS
	end select
	
    '親子ドロップダウンリスト用配列作成
	cgstrThirdValueNm = "valBumon"										'部門リストボックスVALUE JAVA格納配列名
	cgstrThirdTextNm = "txtBumon"										'部門リストボックスTEXT JAVA格納配列名
	cgstrThirdCountNm = "cntBumon"										'部門リスト親毎カウント JAVA格納配列名
	call csMoveArray(agstrBumonTbl,cgintThird)					        '配列セット(部門)
	call csMakeThirdArray(agstrBumonFlg,agintKigyoCnt,2,3,5,0,1,2,3)	'Java配列セット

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
'*  更新履歴　: 2010/04/26 Rev 10.4.26 新規作成 by 宮本
'************************************************************************
Dim apstrSql		'SQL文

	afGetDaiBunrui = false
	
	apstrSql = ""
	
	apstrSql = apstrSql & " SELECT DISTINCT M_大分類.企業CD,大分類CD,大分類名称" 
	apstrSql = apstrSql & ",CASE WHEN M_大分類.企業CD=" & apFcZerKigyoCd & " THEN 0 ELSE M_大分類.企業CD END "
	apstrSql = apstrSql & " FROM M_大分類" 
	apstrSql = apstrSql & " INNER JOIN" 
	apstrSql = apstrSql & " M_店舗 " 
	apstrSql = apstrSql & " ON M_大分類.企業CD = M_店舗.企業CD" 
	apstrSql = apstrSql & " WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, M_大分類.企業CD) ,8)"
	apstrSql = apstrSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & apstrAllKigyoTenpoCd & ")"
	apstrSql = apstrSql & "  OR M_大分類.企業CD = " & apFcZerKigyoCd & " "
	apstrSql = apstrSql & " ORDER BY 4,2"
	
	agstrDaiBunruiFlg = cfMkArraySearchData(apstrSql,aglngDaiBunruiCnt,agstrDaiBunruiTbl,True)
	select case agstrDaiBunruiFlg
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(err.number,"afGetDaiBunrui(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error", "ggr122")
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 5
		exit function
	case SQL_SUCCESS
	end select
	
    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valDBunrui"								    '大分類リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtDBunrui"									'大分類リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntDBunrui"								    '大分類リストカウント JAVA格納配列名
	call csMoveArray(agstrDaiBunruiTbl,cgintSecond)						'配列セット(大分類)
	call csMakeSecondArray(agstrDaiBunruiFlg,agintKigyoCnt,2,3,1,2)		'Java配列セット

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
'*  更新履歴　: 2010/04/26 Rev 10.4.26 新規作成 by 宮本
'************************************************************************
Dim apstrSql		'SQL文

	afGetCyuBunrui = false
	
	apstrSql = ""
	
	apstrSql = apstrSql & " SELECT DISTINCT M_中分類.企業CD,大分類CD,中分類CD,中分類名称" 
	apstrSql = apstrSql & ",CASE WHEN M_中分類.企業CD=" & apFcZerKigyoCd & " THEN 0 ELSE M_中分類.企業CD END "
	apstrSql = apstrSql & " FROM M_中分類" 
	apstrSql = apstrSql & " INNER JOIN" 
	apstrSql = apstrSql & " M_店舗 " 
	apstrSql = apstrSql & " ON M_中分類.企業CD = M_店舗.企業CD" 
	apstrSql = apstrSql & " WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, M_中分類.企業CD) ,8)"
	apstrSql = apstrSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & apstrAllKigyoTenpoCd & ")"
	apstrSql = apstrSql & "  OR M_中分類.企業CD = " & apFcZerKigyoCd & " "
	apstrSql = apstrSql & " ORDER BY 5,2,3"
	
	agstrCyuBunruiFlg = cfMkArraySearchData(apstrSql,aglngCyuBunruiCnt,agstrCyuBunruiTbl,True)
	select case agstrCyuBunruiFlg
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(err.number,"afGetCyuBunrui(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error", "ggr122")
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		'agintError = 6
		'exit function
	case SQL_SUCCESS
	end select
	
	'親子ドロップダウンリスト用配列作成
	cgstrThirdValueNm	= "valCyuBunrui"								        '中分類リストボックスVALUE JAVA格納配列名
	cgstrThirdTextNm = "txtCyuBunrui"									        '中分類リストボックスTEXT JAVA格納配列名
	cgstrThirdCountNm	= "cntCyuBunrui"								        '中分類リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrCyuBunruiTbl,cgintThird)								'配列セット(中分類)
	call csMakeThirdArray(agstrCyuBunruiFlg,agintKigyoCnt,2,3,1,4,1,2,3)		'Java配列セット

	afGetCyuBunrui = true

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
'*  更新履歴　: 2010/04/26 Rev 10.4.26 新規作成 by 宮本
'*            : Rev 16.5.31  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'************************************************************************

Call csIncludeCommonJavascriptHtmlHeader()
			
%>
	<!--HTML本文開始-->
	<body onload="afInnerHTML();csChgSecondListValue(frmKensaku.selTenpo,frmKensaku.selKigyoList.selectedIndex,null
		,false,true,valTenpo,txtTenpo,cntTenpo);">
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
					onclick="reset();afInnerHTML();asSanshoGet('0','0');">
			</td>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = GG_TABLE_FIELD %>" colspan="3" nowrap>
			<input type="radio" value="1" name="rdoTenpoBumon" onclick="afChangeTenpoBumon(1);frmKensaku.hidTenpoBumon.value = 1;" checked>店舗別
			<input type="radio" value="2" name="rdoTenpoBumon" onclick="afChangeTenpoBumon(2);frmKensaku.hidTenpoBumon.value = 2;">部門別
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

	<%'企業%>
	<tr height="23px">
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">企業名(E)</font></td>
		<td NOWRAP bgcolor="<% = GG_TABLE_FIELD %>" nowrap colspan="3">
			<select name="selKigyoList" id="idKigyoSelector"  style="WIDTH:100%" onchange="afChgKigyo();">
					<%
					call csMakeList(agstrKigyoTbl,0,1,null,false,agintKigyoCnt)
					%>	
			</select></td></tr>
	<tr>

	<%'店舗%>
		<td WIDTH="18%" HEIGHT="26px" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font>
		</td>
		
		<td WIDTH="35%" bgcolor="<% = GG_TABLE_FIELD %>">
			<select name="selTenpo" id="idTenpoSelector" style="WIDTH: 130px" onchange="afChangeTenpo();">
				<option value="NOSELECT" selected>選択なし</option>
			</select>
		</td>
	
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
					onchange='csChgThirdListValue(frmKensaku.selCyuBunrui,frmKensaku.selKigyoList.selectedIndex,frmKensaku.selDaiBunrui.selectedIndex,null,false,true,true,valCyuBunrui,txtCyuBunrui,cntCyuBunrui,1);'>
                   <option value="NOSELECT">選択なし</option>
			</select>
		</td>
	<%'中分類%>
		<td WIDTH="12%" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">食材中分類名</font>
		</td>
		<td  WIDTH="35%" bgcolor="<% = GG_TABLE_FIELD %>" id="idCyuBunrui">
			<select name='selCyuBunrui' style='WIDTH: 130px'  disabled="false">
                <option value="NOSELECT">選択なし</option>
			</select>
		</td>
	</tr>
	</table>

<%
    If Trim(Session("ComType")) <> CON_ASPIT And apblnSanshoDispFlg Then
%>
	    <table ALIGN="center" WIDTH="450px" BORDER="0">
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
		<input type="hidden" name="hidKigyoCd" value="<% = apFcZerKigyoCd %>">
		<input type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
		<input type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
		<input type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
		<input type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
		<input type="hidden" name="hidGetudo" value="<% = agstrGetudo %>">
		<input type="hidden" name="hidJyokenKbn" value="1">
		<input type="hidden" name="hidTenpoBumon" value="1">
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
'*  更新履歴　: 2010/04/26 Rev 10.4.26 新規作成 by 宮本
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../ggr120/error.asp?errorCd=<% = agintError %>";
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
'*  更新履歴　: 2010/04/26 Rev 10.4.26 新規作成 by 宮本
'*            : Rev 16.5.31  [No.16_011] 検索条件制御(売上一部機能) by 江崎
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

var xKigyoCd									//企業CD

function afInnerHTML()
{
var apstrHTML;
var apOnclick;

	apOnclick="onclick='afGetYoubiFrom();afGetYoubiTo();'";

	//対象日FROM
	apstrHTML = "<select size='1' name='TaisyoFrom_Year' id='idTaisyoFrom_Year' style='HEIGHT: 20px; WIDTH: 55px' " + apOnclick + ">";
	<%	for apintIdx = CLng(apstrMinFromYear) to CLng(left(agstrDateG_T,4))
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
	apstrHTML = apstrHTML + "<select size='1' name='TaisyoTo_Year' id='idTaisyoTo_Year' style='HEIGHT: 20px; WIDTH: 55px' " + apOnclick + ">";
	<%for apintIdx = CLng(apstrMinFromYear) to CLng(left(agstrDateG_T,4))%>	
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
	//csChgSecondListValue(frmKensaku.selCyuBunrui,frmKensaku.selDaiBunrui.selectedIndex,null,true,true,valCyuBunrui,txtCyuBunrui,cntCyuBunrui);
	csChgThirdListValue(frmKensaku.selCyuBunrui,frmKensaku.selKigyoList.selectedIndex
		,frmKensaku.selDaiBunrui.selectedIndex,null,false,true,true,valCyuBunrui,txtCyuBunrui,cntCyuBunrui,1);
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
	
	//月	
	//対象年月	(From,To)大小比較チェック
	if (frmKensaku.TaisyoFrom_Year.value + "/" + frmKensaku.TaisyoFrom_Month.value > frmKensaku.TaisyoTo_Year.value + "/" + frmKensaku.TaisyoTo_Month.value) {
		frmKensaku.TaisyoFrom_Month.focus();
		alert("月の範囲指定が誤っています");
		return false;
	}

	//日	
	//対象年月日(From,To)妥当チェック
	<% csChkDate "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day" %>
	<% csChkDate "frmKensaku.TaisyoTo_Year", "frmKensaku.TaisyoTo_Month", "frmKensaku.TaisyoTo_Day" %>

	//対象年月日(From,To)大小比較チェック
	<% csDatecompare "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day", _
					 "frmKensaku.TaisyoTo_Year","frmKensaku.TaisyoTo_Month","frmKensaku.TaisyoTo_Day" %>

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
		apstrHTML = "<select name='selBumon' style='WIDTH: 130px'></select>";
		idBumon.innerHTML=apstrHTML;
		csChgThirdListValue(frmKensaku.selBumon,frmKensaku.selKigyoList.selectedIndex
			,frmKensaku.selTenpo.selectedIndex,null,false,true,true,valBumon,txtBumon,cntBumon,1);
		break;
	}
}

//企業変更時
function afChgKigyo()
{
	var apintFlg = document.frmKensaku.hidTenpoBumon.value;
    //親子コンボ
	csChgSecondListValue(frmKensaku.selTenpo,frmKensaku.selKigyoList.selectedIndex,null
		,false,true,valTenpo,txtTenpo,cntTenpo);
	if (apintFlg == 2){
		csChgThirdListValue(frmKensaku.selBumon,frmKensaku.selKigyoList.selectedIndex
			,frmKensaku.selTenpo.selectedIndex,null,false,true,true,valBumon,txtBumon,cntBumon,1);
	}
	csChgSecondListValue(frmKensaku.selDaiBunrui,frmKensaku.selKigyoList.selectedIndex,null
		,false,true,valDBunrui,txtDBunrui,cntDBunrui);
	csChgThirdListValue(frmKensaku.selCyuBunrui,frmKensaku.selKigyoList.selectedIndex
		,frmKensaku.selDaiBunrui.selectedIndex,null,false,true,true,valCyuBunrui,txtCyuBunrui,cntCyuBunrui,1);
}

//コンボボックスの店舗が変更された場合
function afChangeTenpo()
{
    //親子コンボ
	if (frmKensaku.hidJyokenKbn.value == "2"){
		csChgThirdListValue(frmKensaku.selBumon,frmKensaku.selKigyoList.selectedIndex
			,frmKensaku.selTenpo.selectedIndex,null,false,true,true,valBumon,txtBumon,cntBumon,1);
	}
}

//-->
</script>
<%
end sub
%>
