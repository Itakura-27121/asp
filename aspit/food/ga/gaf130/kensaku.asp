<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴　　	: 2001/09/20 Ver 001 版数を001とする  by 宮城
'*  更新履歴　　	: 2001/12/20 Ver 002 検索条件の変更  by 宮城
'*                  : 2007/02/19 Rev 7.2.19 決算日などの設定による年選択の不具合に対応 by 安倍
'*                  : 2009/10/05 Rev 9.10.5 閉店店舗対応、検索ウィンドウ追加 by 鈴木
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
'変数宣言
Dim aglngKigyoCd				'所属企業ｺｰﾄﾞ
Dim Kbn
Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ
Dim agstrSysDate				'ｼｽﾃﾑ日付
Dim agstrDateN_F				'対象期間FROM
Dim agstrDateN_T				'対象期間TO
Dim agstrDateG_F				'対象期間月度FROM
Dim agstrDateG_T				'対象期間月度TO
Dim agstrDateP_F				'対象期間先月度FROM
Dim agstrDateP_T				'対象期間先月度TO
Dim agstrKessanD				'決算日
Dim agstrKessanM				'決算月
Dim agintIndex					'ｶｳﾝﾀ
DIm agintNendoFlg				'年度フラグ
Dim agintGetudoFlg				'月度フラグ
Dim agstrNendo					'年度
Dim agstrGetudo					'月度
Dim agintKBN					'店舗区分
Dim agstrTenpoDataTbl()			'店舗保存配列
Dim agstrTenpoDataCnt			'店舗保存配列・件数
Dim agstrTenpoData				'全店舗ｺｰﾄﾞ格納文字列
Dim agstrMenuCnt				'ﾒﾆｭｰ部門カウント
Dim agstrMenuTbl()				'ﾒﾆｭｰ部門保存配列
DIm strFlg
Dim agblnResultFlg
Dim agstrSessionID

Call csChgSecondListValue
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--

//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
history.forward();

var subWin;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

//クッキー保存
function asjSetCookie(){
	//表示件数
	csSetCookie('gar130_Kensu',frmKensaku.selKensu.selectedIndex);
}

//クッキー保存値取得
function asjGetCookie(){
	var xKensu = "";
	xKensu = csGetCookie("gar130_Kensu");
	if (xKensu == "") {
		xKensu = 1;
	}
	frmKensaku.selKensu.selectedIndex = xKensu;
}

-->
</script>

</head>

<%

	Call csSetCookie
	Call csGetCookie	
	Call csOpenTenpoSubWin()
	
	Call asMain()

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
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 林田
'************************************************************************
	
	aglngKigyoCd   = Session("wk_ComCD")
	
	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call asErrorHTML
		exit sub
	end if

	'検索条件の店舗ﾃﾞｰﾀ取得
	if (afGetTenpo=false) then
		call asErrorHTML
		exit sub
	end if
	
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
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apstrNendo	
	Dim apstrbefore
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	'先月
	apstrbefore = dateadd("m",-1,agstrSysDate)
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
		'ｴﾗｰ
		Call csOutputLogTxt(Err.number, "afGetHiduke(kensaku.asp):" & Err.Description & "【SQL】" & apstrSql, "Error",Session("PROCID"))
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select

	'年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ
	agintNendoFlg = apstrData(2,0)
	agintGetudoFlg = apstrData(3,0)
	
	'月・日の累計期間を算出するときに比較する
	agstrKessanM = right("00" & clng(apstrData(0,0)),2)
	agstrKessanD = right("00" & clng(apstrData(1,0)),2)
	
	'月度を検索
''	agstrGetudo=cfChangeNengetudo(format(agstrSysDate,"yyyy/mm/dd"),agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	call csGetGetudo(format(agstrSysDate,"yyyy/mm/dd"),agstrKessanD,agintGetudoFlg,agstrGetudo)
	'先月度
''	apstrbefore=cfChangeNengetudo(format(apstrbefore,"yyyy/mm/dd"),agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	call csGetGetudo(format(apstrbefore,"yyyy/mm/dd"),agstrKessanD,agintGetudoFlg,apstrbefore)
	'年度を検索
''	agstrNendo= left(agstrGetudo,4)
	agstrNendo= cfGetNendo(agstrGetudo,agstrKessanM,agintNendoFlg)

''	call csChangeNendo(left(agstrGetudo,4),right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateN_F,agstrDateN_T)
	call csChangeNendo(agstrNendo,right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateN_F,agstrDateN_T)
''	call csChangeGetudo(agstrGetudo,right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateG_F,agstrDateG_T)
	call csGetGetudoDate(agstrGetudo,agstrKessanD,agintGetudoFlg,agstrDateG_F,agstrDateG_T)
	'先月度の開始日付
''	call csChangeGetudo(apstrbefore,right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateP_F,agstrDateP_T)
	call csGetGetudoDate(apstrbefore,agstrKessanD,agintGetudoFlg,agstrDateP_F,agstrDateP_T)

	afGetHiduke = true

End function

function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ・店舗メニューデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/20 Ver 001 版数を001とする  by みやぎ
'*          　: 2001/12/20 Ver 002 メニュー部門をM_店舗ﾒﾆｭｰ部門から取得  by みやぎ
'*          　: 2009/10/05 Ver 003 閉店店舗対応、ﾒﾆｭｰ部門表示修正 by 鈴木
'************************************************************************
Dim apstrSql		'SQL文
Dim aplngTenpoCd	'店舗ｺｰﾄﾞ
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ
Dim apTempTbl()
Dim apTemp

	afGetTenpo = false
	aplngTenpoCd = Session("wk_BrcCD")
	
	
	'★★★★★★★★★★★★★★★★★★★★★店舗ｺｰﾄﾞが本部か店舗か判断	
	apstrSql = "SELECT 店舗区分 FROM M_店舗" & _
			   " WHERE 店舗CD=" & aplngTenpoCd & " and 企業CD = " & aglngKigyoCd 
 
	Select Case cfGetSearchData(apstrSql,agintKBN,true)
	case SQL_NG
		'ｴﾗｰ
		Call csOutputLogTxt(Err.number, "afGetTenpo(kensaku.asp):" & Err.Description & "【SQL】" & apstrSql, "Error",Session("PROCID"))
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
		agintError = 2
		exit function
	case SQL_SUCCESS
	end select
	
	'★★★★★★★★★★★★★★★★★★★★★★★★店舗メニューマスタチェック
'*********************************** upd-start Ver002 By 鈴木 ﾒﾆｭｰ部門表示修正
	apstrSql = ""
	apstrSql = apstrSql & "SELECT ﾒﾆｭｰCD"
	apstrSql = apstrSql & "  FROM M_店舗ﾒﾆｭｰ"
	apstrSql = apstrSql & " WHERE 企業CD = " & aglngKigyocd
	If agintKBN = "0" Then
		apstrSql = apstrSql & "   AND 店舗CD = " & aplngTenpoCd
	End If
	apstrSql = apstrSql & " UNION "
	apstrSql = apstrSql & "SELECT ﾒﾆｭｰCD"
	apstrSql = apstrSql & "  FROM M_ﾒﾆｭｰ"
	apstrSql = apstrSql & " WHERE 企業CD = " & aglngKigyocd	
'	apstrSql = "select * from M_店舗ﾒﾆｭｰ " _
'			 & "where 企業CD = " & aglngKigyocd
'	'自店舗の店舗区分が「本部」の場合のみ全店舗表示
'	if agintKBN = "0" then
'		apstrSql = apstrSql & _
'				   " AND 店舗CD=" & aplngTenpoCd
'	end if
'*********************************** upd-end   Ver002 By 鈴木 ﾒﾆｭｰ部門表示修正
	select case cfMkArraySearchData(apstrSql,apTemp,apTempTbl,True)	'検索データの取得
	case SQL_NG
		'ｴﾗｰ
		Call csOutputLogTxt(Err.number, "afGetTenpo(kensaku.asp):" & Err.Description & "【SQL】" & apstrSql, "Error",Session("PROCID"))
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
		agintError = 4
		exit function
	end select
	
	
	'★★★★★★★★★★★★★★★★★★★★★★店舗ﾏｽﾀからﾃﾞｰﾀ取得(第一コンボボックス用配列)
	'店舗区分が「店舗」のみ
'*********************************** upd-start Ver002 By 鈴木 閉店店舗対応
	apstrSql = ""
	apstrSql = apstrSql & "SELECT M_店舗.店舗CD"
	apstrSql = apstrSql & "     , M_店舗.店舗名称"
	apstrSql = apstrSql & "     , M_店舗.業態CD"
	apstrSql = apstrSql & "  FROM M_店舗"
	apstrSql = apstrSql & "  LEFT JOIN"
	apstrSql = apstrSql & "       M_店舗詳細"
	apstrSql = apstrSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	apstrSql = apstrSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSql = apstrSql & "  LEFT JOIN"
	apstrSql = apstrSql & "       M_企業修正"
	apstrSql = apstrSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	apstrSql = apstrSql & " WHERE M_店舗.企業CD = " & aglngKigyoCd
	apstrSql = apstrSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99'"
	apstrSql = apstrSql & "             THEN Convert(Varchar, DateAdd(Month, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付), 111)"
	apstrSql = apstrSql & "             ELSE '9999/99/99' END) >= '" & agstrDateG_F & "'"
	apstrSql = apstrSql & "   AND 店舗区分 = 0"
'	apstrSql = " SELECT 店舗CD,店舗名称,業態CD" & _
'			   " FROM M_店舗" & _
'			   " WHERE 企業CD=" & aglngKigyoCd & _
'			   " AND 店舗区分=0"
'*********************************** upd-end   Ver002 By 鈴木
	'自店舗の店舗区分が「本部」の場合のみ全店舗表示
	If agintKBN = "0" Then
		apstrSql = apstrSql & " AND M_店舗.店舗CD=" & aplngTenpoCd
	End If
	apstrSql = apstrSql & " ORDER BY M_店舗.店舗CD" 
	
	select case cfMkArraySearchData(apstrSql,agstrTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_NG
		'ｴﾗｰ
		Call csOutputLogTxt(Err.number, "afGetTenpo(kensaku.asp):" & Err.Description & "【SQL】" & apstrSql, "Error",Session("PROCID"))
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
		agintError = 2
		exit function
	case SQL_SUCCESS
	end select
		
	'★★★★★★★★★★★★★★★★★★★★★★★★第二コンボボックスの値を配列に格納
	
'*********************************** upd-start Ver002 By 鈴木 ﾒﾆｭｰ部門表示修正
	Dim xTable
	xTable = ""
	xTable = xTable & "(SELECT M_店舗.企業CD"
	xTable = xTable & "      , M_店舗.店舗CD"
	xTable = xTable & "      , M_店舗.業態CD"
	xTable = xTable & "   FROM M_店舗"
	xTable = xTable & "   LEFT JOIN"
	xTable = xTable & "        M_店舗詳細"
	xTable = xTable & "     ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xTable = xTable & "    AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xTable = xTable & "   LEFT JOIN"
	xTable = xTable & "        M_企業修正"
	xTable = xTable & "     ON M_店舗.企業CD   = M_企業修正.企業CD"
	xTable = xTable & "  WHERE M_店舗.企業CD   = " & aglngKigyoCd
	If agintKBN = "0" Then
		xTable = xTable & "   AND M_店舗.店舗CD = " & aplngTenpoCd
	End If
	xTable = xTable & "    AND M_店舗.店舗区分 = 0"
	xTable = xTable & "    AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99'"
	xTable = xTable & "              THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111)"
	xTable = xTable & "              ELSE '9999/99/99' END) >= '" & agstrDateG_F & "'"
	xTable = xTable & "  GROUP BY"
	xTable = xTable & "        M_店舗.企業CD"
	xTable = xTable & "      , M_店舗.店舗CD"
	xTable = xTable & "      , M_店舗.店舗名称"
	xTable = xTable & "      , M_店舗.業態CD"
	xTable = xTable & ") M_店舗SUB"

	'ﾒﾆｭｰ部門情報取得
	apstrSql = ""
	apstrSql = apstrSql & "SELECT M_店舗SUB.店舗CD"
	apstrSql = apstrSql & "     , M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
	apstrSql = apstrSql & "     , M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称 "
	apstrSql = apstrSql & "  FROM " & xTable
	apstrSql = apstrSql & " INNER JOIN"
	apstrSql = apstrSql & "       M_ﾒﾆｭｰ部門"
	apstrSql = apstrSql & "    ON M_店舗SUB.企業CD = M_ﾒﾆｭｰ部門.企業CD "
	apstrSql = apstrSql & "   AND M_店舗SUB.業態CD = M_ﾒﾆｭｰ部門.業態CD "
	apstrSql = apstrSql & " WHERE M_店舗SUB.企業CD = " & aglngKigyoCd 
	apstrSql = apstrSql & "   AND 店舗CD NOT IN (SELECT 店舗CD FROM M_店舗ﾒﾆｭｰ WHERE 企業CD=" & aglngKigyoCd & " GROUP BY 店舗CD) "
	apstrSql = apstrSql & " UNION "
	apstrSql = apstrSql & "SELECT M_店舗SUB.店舗CD"
	apstrSql = apstrSql & "     , M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
	apstrSql = apstrSql & "     , M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称 "
	apstrSql = apstrSql & "  FROM " & xTable
	apstrSql = apstrSql & " INNER JOIN"
	apstrSql = apstrSql & "       M_店舗ﾒﾆｭｰ部門"
	apstrSql = apstrSql & "    ON M_店舗SUB.企業CD = M_店舗ﾒﾆｭｰ部門.企業CD "
	apstrSql = apstrSql & "   AND M_店舗SUB.店舗CD = M_店舗ﾒﾆｭｰ部門.店舗CD "
	apstrSql = apstrSql & " WHERE M_店舗SUB.企業CD = " & aglngKigyoCd 
	apstrSql = apstrSql & "   AND M_店舗SUB.店舗CD IN (SELECT 店舗CD FROM M_店舗ﾒﾆｭｰ WHERE 企業CD=" & aglngKigyoCd & " GROUP BY 店舗CD)"
	apstrSql = apstrSql & " ORDER BY 1,2"	
'	apstrSql = "select M_店舗.店舗CD,M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD, M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称 " & _
'			   " FROM M_店舗ﾒﾆｭｰ部門 " & _
'			   " INNER JOIN M_店舗 " & _
'			   " ON (M_店舗.店舗CD = M_店舗ﾒﾆｭｰ部門.店舗CD) " & _
'               " AND (M_店舗ﾒﾆｭｰ部門.企業CD = M_店舗.企業CD) " & _
'               " WHERE M_店舗ﾒﾆｭｰ部門.企業CD=" & aglngKigyoCd & ""
'    if agintKBN = "0" then
'		apstrSql = apstrSql & _
'				   " AND M_店舗.店舗CD=" & aplngTenpoCd
'	end if
'*********************************** upd-end   Ver002 By 鈴木 ﾒﾆｭｰ部門表示修正
	
	agblnResultFlg = cfMkArraySearchData(apstrSql,agstrMenuCnt,agstrMenuTbl,True)	'検索データの取得
	select case agblnResultFlg
	case SQL_NG
		'ｴﾗｰ
		Call csOutputLogTxt(Err.number, "afGetTenpo(kensaku.asp):" & Err.Description & "【SQL】" & apstrSql, "Error",Session("PROCID"))
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
		agintError = 3
		exit function
	case else
		'★★★★★★★★★★★★★★★★★★★親子コンボセット
		cgstrSecondValueNm	= "apintMenuCD"		'メニュー部門リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "apstrMenuNm"		'メニュー部門リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "apintMenuCnt"	'メニュー部門リスト親毎カウント JAVA格納配列名
		
		'GLOBAL変数にセットする
		Call csMoveArray(agstrTenpoDataTbl,cgintFirst)
		Call csMoveArray(agstrMenuTbl,cgintSecond)
		Call csMakeSecondArray(agblnResultFlg,agstrTenpoDataCnt,0,0,1,2)
	end select
	
	
	
	
	'★★★★★★★★★★★★★★★★★★★★★★★★★★全店舗分の店舗ｺｰﾄﾞも変数にもっておく
	agstrTenpoData = ""
	for aplngIndex = 0 to ubound(agstrTenpoDataTbl,2)
		if aplngIndex = 0 then
			agstrTenpoData = agstrTenpoDataTbl(0,aplngIndex)
		else
			agstrTenpoData = agstrTenpoData & "," & agstrTenpoDataTbl(0,aplngIndex)
		end if
	next

	afGetTenpo = true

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
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 宮城
'*          　: 2009/10/05 Ver 003 店舗検索ウィンドウ追加 by 鈴木
'************************************************************************
dim apintIdx
dim apintyyyy
dim apintmm
dim apintd
dim apdate
if agintkbn = "1" then%>
	<!--HTML本文開始-->
	<body onload="afInnerHTML();csChgSecondListValue(frmKensaku.selMenuList
				,frmKensaku.selTenpoList.selectedIndex,null,false,true,apintMenuCD
				,apstrMenuNm,apintMenuCnt);afGetYoubi();asjGetCookie();"
	      onunload="asWindowChk();">
<%else%>
	<body onload="afInnerHTML();afGetYoubi();asjGetCookie();" onunload="asWindowChk();">
<%end if%>
	<form action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<!--リセットボタン-->
	<table  ALIGN="center" width="370px" border="0">
		<tr>
		<td width="270px"></td>
		
		<tr>
	</table>
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="370px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td NOWRAP WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" >
		<font color="white">表示件数</font>
		</td>
		<td NOWRAP WIDTH="220px" bgcolor="<% = SELL_TABLE_FIELD %>" >
			<select name="selKensu" style="WIDTH:45px">
				<option value=5>5</option>
				<option value=10 selected>10</option>
				<option value=15>15</option>
				<option value=20>20</option>
				<option value=25>25</option>
			</select>
			件
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="button" value="入力リセット" bgcolor="<% = SELL_TABLE_FIELD %>" style="WIDTH: 100px" id="reset1" name="btnReset" 
				onclick="asWindowChk();
				         reset();
				         afInnerHTML();
				         afGetYoubi();
				         <%If agintkbn = "1" Then%>
				         csChgSecondListValue(frmKensaku.selMenuList,selTenpo.selectedIndex,null,false,true,apintMenuCD,apstrMenuNm,apintMenuCnt);asjGetCookie();
				         <%End If%>
				         ">
		</td>
	</tr>
    <tr>
		<td WIDTH="70px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">売上日</font>
		</td>
		<td WIDTH="250px" noWrap HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" id="idTaisyo" colspan=2>
		</td>
	</tr>


<% if agintkbn = "1" then %>
	<tr>
		<td width="70px" nowrap bgcolor="<% = SELL_TABLE_TITLE %>"><font color="white">店舗名</font>
		</td>
		<td width="317px" bgcolor="<% = SELL_TABLE_FIELD %>">
			<select id="selTenpoList" name="selTenpo" 
			onchange="csChgSecondListValue(frmKensaku.selMenuList,this.selectedIndex,null,false,true,apintMenuCD,apstrMenuNm,apintMenuCnt);"
			style="WIDTH: 200px" >
			<%
			for apintIdx=0 to agstrTenpoDataCnt-1
			%>
			<option value="<% = agstrTenpoDataTbl(0,apintIdx)%>"><% = agstrTenpoDataTbl(1,apintIdx) %></option>
			<%
			next
			%>
			</select>	
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" noWrap>
			<input type="button" value="店舗検索" style="WIDTH:100px" name="btnSrcTenpo" 
			       onclick="asWindowChk();csOpenTenpoOnlySubWinS('frmKensaku.selTenpo', '<%= aglngKigyoCd%>', '<%= agstrDateG_F%>', undefined, 0);">
		</td>
	</tr>
	<tr>
		<td width="70px" nowrap bgcolor="<% = SELL_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ部門</font>
		</td>
		<td width="317px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap colspan="2">
			<select id="selMenuList" name="selMenu" style="WIDTH: 200px" >
					
			</select>
		</td>
	</tr>
<% else %>
	<input type="hidden" name="selTenpo" value="<%=Session("wk_BrcCD")%>">
	<tr>
		<td width="70px" nowrap bgcolor="<% = SELL_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ部門</font>
		</td>
		<td width="317px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap  colspan="2">
			<select id="selMenuList" name="selMenu" style="WIDTH: 200px" >
				<option value="NOSELECT" selected>選択なし</option>
			<%for apintidx = 0 to agstrMenuCnt-1%>
				<option value="<% = agstrMenuTbl(1,apintIdx)%>"><% = agstrMenuTbl(2,apintIdx)%></option>		
			<%next%>	
			</select>
		</td>
	</tr>
<% end if %>	
	
	
	</table>
	
	
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">					<!--企業コード-->
		<input type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">					<!--決算日-->
		<input type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">					<!--決算月-->
		<input type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">					<!--年度フラグ-->
		<input type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">				<!--月度フラグ-->
		<input type="hidden" name="hidSysYear" value="<% = DatePart("yyyy",now) %>">			
		<input type="hidden" name="hidSysMonth" value="<% = DatePart("m",now) %>">
		<input type="hidden" name="hidSysDay" value="<% = DatePart("d",now) %>">
		<input type="hidden" name="hidGatudoy" value="<% = DatePart("yyyy",agstrDateG_F)%>">
		<input type="hidden" name="hidGatudom" value="<% = DatePart("m",agstrDateG_F)%>">
		<input type="hidden" name="hidGatudoPm" value="<% = DatePart("m",agstrDateP_F)%>">
		<input type="hidden" name="hidGatudod" value="<% = DatePart("d",agstrDateG_F)%>">
		<input type="hidden" name="hidGatudoPd" value="<% = DatePart("d",agstrDateP_F)%>">
		<input type="hidden" name="hidkbn" value="<% = agintkbn %>">							<!--店舗区分-->
		<input type="hidden" name="hidTenpoData" value="<% = agstrTenpoData %>">		
		<input type="hidden" name="nextjyoken" value="<%=request("nextjyoken")%>">
		<INPUT type="hidden" name="hidPhase" value=0>
		<INPUT type="hidden" name="hidKensakuHoukou" value=0>
		<INPUT type="hidden" name="hidRcdNumber" value=0>
		<INPUT type="hidden" name="hidUpFlg" value=0>
	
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
'*  版数　　　: 001
'*  機能概要　: 日付HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintIdx

%>
<script Language="JavaScript">
<!--
var agstrSysDate = "" + <%=left(agstrSysDate,4)%> + <%=mid(agstrSysDate,6,2)%> + <%=right(agstrSysDate,2)%>;
var agstrDateG   = "" + <%=left(agstrDateG_F,4)%> + <%=mid(agstrDateG_F,6,2)%> + <%=right(agstrDateG_F,2)%>;

function afInnerHTML()
{
var apstrHTML;

	//対象日
	apstrHTML = "<select size='1' name='Taisyo_Year' style='HEIGHT: 20px; WIDTH: 55px' onchange='afGetYoubi();'>";
	<%	for apintIdx = cint(left(agstrDateG_F,4)) - URIAGE_YEARRANGE to cint(left(agstrDateG_T,4))
	%>	apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
	<%	next
	%>	
	apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
	apstrHTML = apstrHTML + "<select name='Taisyo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi();'>";
	<%	for apintIdx = 1 to 12
	%>	apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
	<%	next
	%>		
	apstrHTML = apstrHTML + "</select>&nbsp;月&nbsp;";
	apstrHTML = apstrHTML + "<select name='Taisyo_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi();'>";
	<%	for apintIdx = 1 to 31
	%>	apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
	<%	next
	%>	apstrHTML = apstrHTML + "</select>&nbsp;日&nbsp;<font id='Youbi'></font>";

	idTaisyo.innerHTML=apstrHTML;
	
	frmKensaku.Taisyo_Year.value=<% = left(agstrSysDate,4) %>;
	frmKensaku.Taisyo_Month.value="<% = mid(agstrSysDate,6,2) %>";
	frmKensaku.Taisyo_Day.value="<% = right(agstrSysDate,2) %>";
	//売上入力から遷移時、値格納
	if (<%=request("hidstart")%>==1){if (<%=request("hidstr")%>==0)
	{
		frmKensaku.Taisyo_Year.value=<% = left(request("hidDate"),4) %>;
		frmKensaku.Taisyo_Month.value="<% = mid(request("hidDate"),6,2) %>";
		frmKensaku.Taisyo_Day.value="<% =right(request("hidDate"),2) %>";
		frmKensaku.selTenpo.value = <% = request("hidTenpocd")%>;
		frmKensaku.selMenuList.focus();
	}
	}
}

//対象日チェック
function afTaisyobiChk()
{
	// ウィンドウを閉じる
	asWindowChk();
	
	//システム日付以降はエラー
	if (afSysDateCompare(document.frmKensaku.Taisyo_Year,document.frmKensaku.Taisyo_Month,document.frmKensaku.Taisyo_Day)==false){return false};
	<%csChkDate "parent.fraKensaku.frmKensaku.Taisyo_Year","parent.fraKensaku.frmKensaku.Taisyo_Month","parent.fraKensaku.frmKensaku.Taisyo_Day"%>	 
	return true;

}

//システム日付大小比較チェック
function afSysDateCompare(xYear,xMonth,xDay)
{
	var xSysYear = document.frmKensaku.hidSysYear.value;
	var xSysMonth = document.frmKensaku.hidSysMonth.value;
	var xSysDay = document.frmKensaku.hidSysDay.value;
	var xGetuY = document.frmKensaku.hidGatudoy.value;
	var xGetuM = document.frmKensaku.hidGatudoPm.value;
	var xGetuD = document.frmKensaku.hidGatudoPd.value;
	var xGetDate
	var xSysDate;
	var xTaisyoTo;
	
	//システム月のフォーマット
	xSysDate = xSysYear;
	if (xSysMonth.length == 1){
		xSysDate = xSysDate + "0" + xSysMonth;
	}else{
		xSysDate = xSysDate + xSysMonth;
	}
	
	//システム日のフォーマット
	if (xSysDay.length == 1){
		xSysDate = xSysDate + "0" + xSysDay;
	}else{
		xSysDate = xSysDate + xSysDay;
	}
	//月のフォーマット
	xGetDate = xSysYear;
	//xGetuM = eval(xGetuM
	if (xGetuM.length == 1){
		xGetDate = xGetDate + "0" + xGetuM;
	}else{
		xGetDate = xGetDate + xGetuM;
	}
	
	//日のフォーマット
	if (xGetuD.length == 1){
		xGetDate = xGetDate + "0" + xGetuD;
	}else{
		xGetDate = xGetDate + xGetuD;
	}
	//対象月TOのフォーマット
	xTaisyo = xYear.value;
	if (xMonth.value.length == 1){
		xTaisyo = xTaisyo + "0" + xMonth.value;
	}else{
		xTaisyo = xTaisyo + xMonth.value;
	}
	
	//対象日TOのフォーマット
	if (xDay.value.length == 1){
		xTaisyo = xTaisyo + "0" + xDay.value;
	}else{
		xTaisyo = xTaisyo + xDay.value;
	}

	//大小比較
	if (eval(xTaisyo) > eval(xSysDate)){
		alert("今日の日付以降は入力できません");
		return false;
	}
	//if (eval(xTaisyo) < eval(xGetDate)){
	//	alert("前々月以前は入力できません");
	//	return false;
	//}
	return true;
}
//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.Taisyo_Year", _
					"document.frmKensaku.Taisyo_Month", _
					"document.frmKensaku.Taisyo_Day","Youbi" %>
	return true;
}
//-->
</script>

<%
end sub
%>
