<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="koshin.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴　　	: 2002/02/12 Ver 001 版数を001とする  by 高松
'*  更新履歴　　	: 2005/04/26 Ver 002 科目追加対応  by toho大森
'*                  : 2005/10/18 Rev 5.10.19 客注対応 by 安倍
'*          　      : 2010/04/05 Rev 10.4.5 閉店店舗非表示対応 by 田坂
'*                  : 2011/02/10 Rev 11.2.10 納品明細書レイアウト変更対応 by M.Iiduka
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

Dim agintTankaKbn               '単価計算区分
Dim agstrSimeYM					'締め年月
Dim agstrDate_F					'対象期間FROM
Dim agstrDate_T					'対象期間TO

Dim agstrKamokuDataTbl()        '科目名保存配列
Dim agintKamokuDataCnt          '科目名保存配列・件数

Dim agstrHaisouPaternDataTbl()  '配送ﾊﾟﾀｰﾝ保存配列
Dim agintHaisouPaternDataCnt        '配送ﾊﾟﾀｰﾝ名保存配列・件数



%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
	
//クッキーセット
function asSetDispCnt()
{
	csSetCookie("DefaultKensu",frmKensaku.hidHyoujiKensu.value);
	csSetCookie("DefaultRayout",frmKensaku.radLayout.value);
	csSetCookie("DefaultIrisu",frmKensaku.chkIrisu.value);
	csSetCookie("DefaultTanka",frmKensaku.chkTanka.value);
	csSetCookie("DefaultKingaku",frmKensaku.chkKingaku.value);
}
//デフォルト表示順設定
function asSetKensu()
{
	var jchkNo
	jchkNo = csGetCookie("DefaultKensu");
	if (jchkNo==""){jchkNo=10}
	frmKensaku.hidHyoujiKensu.value=jchkNo;	
	
	var jradLayout
	jradLayout = csGetCookie("DefaultRayout");
	if (jradLayout=="1"){
		frmKensaku.radLayout[0].checked=true;
		frmKensaku.radLayout[1].checked=false;
	}else{
		frmKensaku.radLayout[0].checked=false;
		frmKensaku.radLayout[1].checked=true;
	}
	frmKensaku.radLayout.value=jradLayout;
	
	var jchkIrisu
	jchkIrisu = csGetCookie("DefaultIrisu");
	if ((jchkIrisu=="") || (jchkIrisu=="1")){
		frmKensaku.chkIrisu.checked=true;
		frmKensaku.chkIrisu.value=1;
	}else{
		frmKensaku.chkIrisu.checked=false;
		frmKensaku.chkIrisu.value=0;
	}
	
	var jchkTanka
	jchkTanka = csGetCookie("DefaultTanka");
	if ((jchkTanka=="") || (jchkTanka=="1")){
		frmKensaku.chkTanka.checked=true;
		frmKensaku.chkTanka.value=1;
	}else{
		frmKensaku.chkTanka.checked=false;
		frmKensaku.chkTanka.value=0;
	}
	
	var jchkKingaku
	jchkKingaku = csGetCookie("DefaultKingaku");
	if ((jchkKingaku=="") || (jchkKingaku=="1")){
		frmKensaku.chkKingaku.checked=true;
		frmKensaku.chkKingaku.value=1;
	}else{
		frmKensaku.chkKingaku.checked=false;
		frmKensaku.chkKingaku.value=0;
	}
}

//選択した改ページ区分のデータを取得
function afSend_Page(apKubun)
{
	document.frmKensaku.radPage.value = apKubun;
}

//選択したヘッダーレイアウトのデータを取得
function afSend_Layout(apKubun)
{
	document.frmKensaku.radLayout.value = apKubun;
}

// 選択した数量区分のデータを取得
function afSend_Suryo(apKubun)
{
	document.frmKensaku.radSuryo.value = apKubun;
}
-->
</script>

</head>

<%

	call csGetCookie
	call csSetCookie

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
'*  更新履歴　: 2002/02/12 Ver 001 版数を001とする  by 高松
'************************************************************************
	
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	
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
	
	'検索条件の部門ﾃﾞｰﾀ取得
	if (afGetBumon=false) then
		call asErrorHTML
		exit sub
	end if

	'科目マスタの情報取得
	if afGetKamoku() = false then
		call asErrorHTML
		exit sub
	end if
	
	'配送ﾊﾟﾀｰﾝマスタの情報取得
	if afGetHaisouPatern() = false then
		call asErrorHTML
		exit sub
	end if
	
''	'在庫ｺﾝﾄﾛｰﾙﾃﾞｰﾀ取得
''	if (afGetZaikoControl=false) then
''		call asErrorHTML
''		exit sub
''	end if
	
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
'*  更新履歴　: 2002/02/12 Ver 001 版数を001とする  by 高松
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    Dim i
    
    afGetHiduke = false
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】:" & apstrSQL, "Error", "ggr040")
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
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/12 Ver 001 版数を001とする  by 高松
'*          　: 2010/04/05 Rev 10.4.5 閉店店舗非表示対応 by 田坂
'************************************************************************
Dim apstrSql		'SQL文
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ

	afGetTenpo = false
	

	'店舗ｺｰﾄﾞが本部か店舗か判断	
	apstrSql = "SELECT 店舗区分 FROM M_店舗" & _
			   " WHERE 店舗CD=" & aglngTenpoCd & " and 企業CD = " & aglngKigyoCd 
 
	Select Case cfGetSearchData(apstrSql,agintKBN,true)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】:" & apstrSQL, "Error", "ggr040")
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 2
		exit function
	case SQL_SUCCESS
	end select
	
	'店舗ﾏｽﾀからﾃﾞｰﾀ取得
	'店舗区分が「店舗」のみ
	apstrSql = " SELECT M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗"
	apstrSql = apstrSql & " LEFT JOIN M_企業修正 "
	apstrSql = apstrSql & "   ON  M_店舗.企業CD = M_企業修正.企業CD"
	apstrSql = apstrSql & " LEFT JOIN M_店舗詳細 "
	apstrSql = apstrSql & "   ON  M_店舗.企業CD = M_店舗詳細.企業CD "
	apstrSql = apstrSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD "	
	apstrSql = apstrSql & " WHERE (CASE WHEN M_店舗詳細.ASPITデータ終了日付<>'9999/99/99' "
	apstrSql = apstrSql & "       THEN CONVERT(VARCHAR,DATEADD(month,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	apstrSql = apstrSql & "       ELSE '9999/99/99' END)>='" & agstrDateG_F & "'"	
	apstrSql = apstrSql & "   AND M_店舗.企業CD=" & aglngKigyoCd
			   
	'自店舗の店舗区分が「本部」の場合のみ全店舗表示
	if agintKBN <> "1" then
		apstrSql = apstrSql & _
				   " AND M_店舗.店舗CD=" & aglngTenpoCd
	end if

	apstrSql = apstrSql & _
		   " ORDER BY M_店舗.店舗CD"
	
	agstrTenpoFlg = cfMkArraySearchData(apstrSql,aglngTenpoCnt,agstrTenpoTbl,true)
	
	select case agstrTenpoFlg
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(Err.Number,"afGetTenpo(kensaku.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", "ggr040")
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
'*  更新履歴　: 2002/02/12 Ver 001 版数を001とする  by 高松
'************************************************************************
Dim apstrSql		'SQL文
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ

	afGetBumon = false
	
	apstrSql = ""
	if agintKBN = "1" then
		apstrSql = apstrSql & " SELECT 店舗CD,部門CD,部門名称" 
		apstrSql = apstrSql & " FROM M_部門" 
		apstrSql = apstrSql & " WHERE 企業CD=" & aglngKigyoCd
		apstrSql = apstrSql & " UNION SELECT 店舗CD,0 AS 部門CD,'未設定' AS 部門名称" 
		apstrSql = apstrSql & " FROM M_店舗" 
		apstrSql = apstrSql & " WHERE 企業CD=" & aglngKigyoCd 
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
		call csOutputLogTxt(err.number, "afGetBumon(kensaku.asp):" & err.Description & "【SQL】:" & apstrSQL, "Error", "ggr040")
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
function afGetKamoku()
'************************************************************************
'*  関数名　　: function afGetKamoku() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の科目データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2005/04/26 Ver 001 版数を001とする  by toho大森
'*            : 2005/10/19 Rev 5.10.19 客注対応 by 安倍
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetKamoku = false
	
	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT 科目CD,科目名称"
	apstrSQL = apstrSQL & " FROM M_科目"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " AND 集計区分 = 0 "
	apstrSQL = apstrSQL & " ORDER BY 科目CD"

	select case cfMkArraySearchData(apstrSQL,agintKamokuDataCnt,agstrKamokuDataTbl,True)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 5
		exit function
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetKamoku(kensaku.asp):" & err.Description & "【SQL】:" & apstrSQL, "Error", "ggr040")
		agintError = SQL_NG
		exit function
	end select
	
	afGetKamoku = true

End function
%>


<%
function afGetHaisouPatern()
'************************************************************************
'*  関数名　　: function afGetHaisouPatern() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の配送パターンデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2013/11/15 Rev 13.11.15 配送ﾊﾟﾀｰﾝ追加対応 by 酒匂
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetHaisouPatern = false
	
	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT 配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称"
	apstrSQL = apstrSQL & " FROM M_配送ﾊﾟﾀｰﾝ"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " UNION SELECT 0 as 配送ﾊﾟﾀｰﾝCD,'基本配送' as 配送ﾊﾟﾀｰﾝ名称"
	apstrSQL = apstrSQL & " ORDER BY 配送ﾊﾟﾀｰﾝCD"

	select case cfMkArraySearchData(apstrSQL,agintHaisouPaternDataCnt,agstrHaisouPaternDataTbl,True)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	'検索データ無し
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetHaisouPatern(kensaku.asp):" & err.Description & "【SQL】:" & apstrSQL, "Error", "ggr040")
		agintError = SQL_NG
		exit function
	end select
	
	afGetHaisouPatern = true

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
'*  更新履歴　: 2002/02/12 Ver 001 版数を001とする  by 高松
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
		call csOutputLogTxt(err.number, "afGetZaikoControl(kensaku.asp):" & err.Description & "【SQL】:" & apstrSQL, "Error", "ggr040")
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
'*  更新履歴　: 2002/02/12 Ver 001 版数を001とする  by 高松
'*            : 2005/11/15         出漁条件に「数量」を追加 by 安倍
'*            : 2011/02/10 Rev 11.2.10 納品明細書レイアウト変更対応 by M.Iiduka
'*            : 2013/11/15 Rev 13.11.15 配送ﾊﾟﾀｰﾝ追加対応 by 酒匂
'************************************************************************

	cgstrSecondValueNm	= "valBumon"									'部門リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtBumon"									'部門リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntBumon"									'部門リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(agstrTenpoTbl,cgintFirst)							'配列セット(店舗)
	call csMoveArray(agstrBumonTbl,cgintSecond)							'配列セット(部門)
	call csMakeSecondArray(agstrBumonFlg,aglngTenpoCnt,0,0,1,2)			'Java配列セット
	call csResetSel
	call csChgSecondListValue()
			
%>
<!--HTML本文開始-->
<body onload="afInnerHTML();asSetKensu();">

	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="550px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
	<%'表示件数%>
    <tr HEIGHT="23px">
		<td width="90px" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">表示件数</font></td>
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
			<select name="hidHyoujiKensu" style="WIDTH: 50px">
				<option value="5">5</option>
				<option value="10">10</option>
				<option value="15">15</option>
				<option value="20">20</option>
				<option value="25">25</option>
				<option value="50">50</option>
				<option value="100">100</option>
			</select>件</td>
		<td nowrap align="center" bgcolor="<% = GG_TABLE_FIELD %>">
			<input type="button" value="入力リセット" style="WIDTH: 100px" id="reset1" name="btnReset" 
				onclick="reset();asSetKensu();afInnerHTML();"></td></tr>
	<%'納品日%>
    <tr HEIGHT="23px">
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">納品日</font></td>
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" id="idTaisyo" colspan="3"></td></tr>
	<%'店舗%>
    <tr HEIGHT="23px">
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">振替元店舗名</font></td>
	<%if agintKBN = "1" then%>	
		<td WIDTH="400px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
			<select name="selTenpo" style="WIDTH: 80%" onchange="afChangeTenpo();">
				<%call csMakeList(agstrTenpoTbl,0,1,null,true,aglngTenpoCnt)%>
			</select></td>
	<%else%>
		<td WIDTH="400px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="3"><%=Session("wk_BrcName")%>
		<input type="hidden" name="selTenpo" value="<% = aglngTenpoCd %>"></td>
	<%end if%>
	<%'部門%>
	</tr>
    <tr HEIGHT="23px">
		<td WIDTH="90px" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">振替元部門名</font></td>
		<td width="400px" bgcolor="<% = GG_TABLE_FIELD %>" id="idBumon" colspan="3"></td></tr>
	<tr height="23px">
		<%'科目%>
		<td width="90px" nowrap bgcolor="<% = GG_TABLE_TITLE %>">
			<font color="white">科目</font></td>
		<td width="200px" nowrap bgcolor="<% = GG_TABLE_FIELD %>">
			<select name="selKamoku" style="WIDTH:100%" size="1">
			<% call csMakeList(agstrKamokuDataTbl,0,1,"NOSELECT",true,agintKamokuDataCnt) %>
			</select></td>
		<!-- 管理番号 -->
		<td width="90px" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">管理番号</font>
		</td>
		<td width="100px" nowrap bgcolor="<% = GG_TABLE_FIELD %>">
			<input type="text" style="text-align:right;" maxlength="10" name="txtKanriNumber">
		</td>
	</tr>
	<tr height="23px">
		<%'配送パターン%>
		<td width="90px" nowrap bgcolor="<% = GG_TABLE_TITLE %>">
			<font color="white">配送パターン</font></td>
		<td width="400px" nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
			<select name="selHaisouPatern" style="WIDTH:80%" size="1">
			<% call csMakeList(agstrHaisouPaternDataTbl,0,1,"NOSELECT",true,agintHaisouPaternDataCnt) %>
			</select></td>
	</tr>	
    <tr HEIGHT="23px">
		<td WIDTH="90px" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">改ページ</font></td>
		<td  nowrap bgcolor="<% = GG_TABLE_FIELD %>">
			<input type="radio" name="radPage" value="0" onclick="afSend_Page(0);">なし
			<input type="radio" name="radPage" value="1" onclick="afSend_Page(1);" checked>店舗毎
			<input type="radio" name="radPage" value="2" onclick="afSend_Page(2);">管理番号毎
		</td>
		<td WIDTH="90px" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">出力区分</font></td>
		<td bgcolor="<% = GG_TABLE_FIELD %>">
			<select name="selKbn" style="WIDTH: 100px">
				<option selected value="0">確定分のみ</option>
				<option value="1">全て</option>
			</select></td>
	</tr>
	<tr HEIGHT="23px">
		<td WIDTH="90px" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">数量</font>
		</td>
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
			<input type="radio" name="radSuryo" value="0" checked onclick="afSend_Suryo(0);">数量が0件のデータを含む
			<input type="radio" name="radSuryo" value="1" onclick="afSend_Suryo(1);">数量有りのデータのみ
		</td>
	</tr>
	<tr HEIGHT="23px">
		<td WIDTH="90px" bgcolor="<% = GG_TABLE_TITLE %>" rowspan="2" nowrap>
			<font color="white">出力</font>
		</td>
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
			<input type="radio" name="radLayout" value="1" onclick="afSend_Layout(1)" checked>ヘッダーNo.1
			<input type="radio" name="radLayout" value="2" onclick="afSend_Layout(2)">ヘッダーNo.2
		</td>
	</tr>
	<tr HEIGHT="23px">
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
			<input type="checkbox" name="chkIrisu" value="1" onclick="if(this.checked==true){this.value=1;}else{this.value=0;}">入数
			<input type="checkbox" name="chkTanka" value="1" onclick="if(this.checked==true){this.value=1;}else{this.value=0;}">単価
			<input type="checkbox" name="chkKingaku" value="1" onclick="if(this.checked==true){this.value=1;}else{this.value=0;}">金額
		</td>
	</tr>
	</table>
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
		<INPUT type="hidden" name="hidHakkoKbn" value="0">								<!--発行区分-->		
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
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/25 Ver 001 版数を001とする  by 山村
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
'*  更新履歴　: 2002/01/10 Ver 001 版数を001とする  by 高松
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
	<%	for apintIdx = cint(left(agstrDateG_F,4)) - ZAIKO_YEARRANGE to cint(left(agstrDateG_T,4))+1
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
	
	apstrHTML = apstrHTML + "&nbsp;～　";
	
	//対象日TO
	apstrHTML = apstrHTML + "<select size='1' name='TaisyoTo_Year' style='HEIGHT: 20px; WIDTH: 55px' " + apOnclick + ">";
	<%for apintIdx = cint(left(agstrDateG_F,4)) - ZAIKO_YEARRANGE to cint(left(agstrDateG_T,4))+1%>	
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
	afGetYoubiFrom();
	afGetYoubiTo();
	afChangeTenpoBumon();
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
		frmKensaku.TaisyoFrom_Year.focus();
		alert("年の範囲指定が誤っています");
		return false;
	}
	
	apstrChkDate = frmKensaku.hidYear.value;
	
	//在庫締日＋２ヶ月度以降はエラー
//	if (eval(apstrChkDate) < eval(frmKensaku.TaisyoTo_Year.value)) {
//		frmKensaku.TaisyoTo_Year.focus();
//		alert("在庫管理日付より未来日付は入力できません");
//		return false;
//	}

	//月	
	//対象年月	(From,To)大小比較チェック
	if (frmKensaku.TaisyoFrom_Year.value + "/" + frmKensaku.TaisyoFrom_Month.value > frmKensaku.TaisyoTo_Year.value + "/" + frmKensaku.TaisyoTo_Month.value) {
		frmKensaku.TaisyoFrom_Month.focus();
		alert("月の範囲指定が誤っています");
		return false;
	}

	apstrChkDate = frmKensaku.hidYear.value + "/" + frmKensaku.hidMonth.value;
	
//	//在庫締日＋２ヶ月度以降はエラー
//	if (apstrChkDate < frmKensaku.TaisyoTo_Year.value + "/" + frmKensaku.TaisyoTo_Month.value) {
//		frmKensaku.TaisyoTo_Year.focus();
//		alert("在庫管理日付より未来日付は入力できません");
//		return false;
//	}
	//日	
	//対象年月日(From,To)妥当チェック
	<% csChkDate "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day" %>
	<% csChkDate "frmKensaku.TaisyoTo_Year", "frmKensaku.TaisyoTo_Month", "frmKensaku.TaisyoTo_Day" %>

	//対象年月日(From,To)大小比較チェック
	<% csDatecompare "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day", _
					 "frmKensaku.TaisyoTo_Year","frmKensaku.TaisyoTo_Month","frmKensaku.TaisyoTo_Day" %>

	//在庫締日＋２ヶ月度以降はエラー
//	if (afSysDateCompare(document.frmKensaku.TaisyoTo_Year,document.frmKensaku.TaisyoTo_Month,document.frmKensaku.TaisyoTo_Day)==false){return false};
		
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
  //  if (eval(xTaisyoTo) > eval(xDate)){
  //      alert("未来日付は指定できません");
  //      return false;
  //  }
	return true;
}

//検索条件(店舗別・部門別)をクリックされた場合
function afChangeTenpoBumon()
{
var apstrHTML;
	if (xTenpoKbn == "1"){
		apstrHTML = "<select name='selBumon' style='WIDTH: 80%'></select>";
		idBumon.innerHTML=apstrHTML;
		csChgSecondListValue(frmKensaku.selBumon,frmKensaku.selTenpo.selectedIndex,null,true,true,valBumon,txtBumon,cntBumon);
	}else{
		apstrHTML = "<select name='selBumon' style='WIDTH: 80%'></select>";
		idBumon.innerHTML=apstrHTML;
		csChgSecondListValue(frmKensaku.selBumon,0,null,false,true,valBumon,txtBumon,cntBumon);
	}
}

//コンボボックスの店舗が変更された場合
function afChangeTenpo()
{
	csChgSecondListValue(frmKensaku.selBumon,frmKensaku.selTenpo.selectedIndex,null,true,true,valBumon,txtBumon,cntBumon);
}

var Win;
//出力用aspをオープンする
function asOpenRpt(){	
	//RptWinは第3ｳｲﾝﾄﾞｳの名前
	Win = window.open("","RptFrame","toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
	frmKensaku.submit();	
}

//-->
</script>
<%
end sub
%>
