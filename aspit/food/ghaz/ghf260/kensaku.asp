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
'*  機能概要　　　: 検索条件を表示
'*  備考　　　　　:
'*  更新履歴	  : 2006/08/04 Rev 6.8.4 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_StyleSheet %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//対象日チェック(プレビューボタン押下時)
function afTaishobiChk()
{
	<% csChkDate "frmKensaku.selFromYearTaisyo","frmKensaku.selFromMonthTaisyo","frmKensaku.selFromDayTaisyo" %>
	<% csChkDate "frmKensaku.selToYearTaisyo","frmKensaku.selToMonthTaisyo","frmKensaku.selToDayTaisyo" %>
	<% csDatecompare "frmKensaku.selFromYearTaisyo","frmKensaku.selFromMonthTaisyo","frmKensaku.selFromDayTaisyo","frmKensaku.selToYearTaisyo","frmKensaku.selToMonthTaisyo","frmKensaku.selToDayTaisyo" %>
	if (frmKensaku.hidFromMenuF.value!=''){
		<% csChkDate "frmKensaku.selFromYearMenuF","frmKensaku.selFromMonthMenuF","frmKensaku.selFromDayMenuF" %>
	}
	if (frmKensaku.hidToMenuF.value!=''){
		<% csChkDate "frmKensaku.selToYearMenuF","frmKensaku.selToMonthMenuF","frmKensaku.selToDayMenuF" %>
		<% csDatecompare "frmKensaku.selFromYearMenuF","frmKensaku.selFromMonthMenuF","frmKensaku.selFromDayMenuF","frmKensaku.selToYearMenuF","frmKensaku.selToMonthMenuF","frmKensaku.selToDayMenuF" %>
	}
	if (frmKensaku.hidFromMenuT.value!=''){
		<% csChkDate "frmKensaku.selFromYearMenuT","frmKensaku.selFromMonthMenuT","frmKensaku.selFromDayMenuT" %>
	}
	if (frmKensaku.hidToMenuT.value!=''){
		<% csChkDate "frmKensaku.selToYearMenuT","frmKensaku.selToMonthMenuT","frmKensaku.selToDayMenuT" %>
		<% csDatecompare "frmKensaku.selFromYearMenuT","frmKensaku.selFromMonthMenuT","frmKensaku.selFromDayMenuT","frmKensaku.selToYearMenuT","frmKensaku.selToMonthMenuT","frmKensaku.selToDayMenuT" %>
	}
	return true;
	

}

function ajSetDate(pCtlNm){

	if (frmKensaku.elements['selFromYear' + pCtlNm].value=='0000' && frmKensaku.elements['selFromMonth' + pCtlNm].value=='00' && frmKensaku.elements['selFromDay' + pCtlNm].value=='00'){
		frmKensaku.elements['hidFrom' + pCtlNm].value="";}
	else{
		frmKensaku.elements['hidFrom' + pCtlNm].value=frmKensaku.elements['selFromYear' + pCtlNm].value + '/' + frmKensaku.elements['selFromMonth' + pCtlNm].value + '/' + frmKensaku.elements['selFromDay' + pCtlNm].value;}
	if (frmKensaku.elements['selToYear' + pCtlNm].value=='0000' && frmKensaku.elements['selToMonth' + pCtlNm].value=='00' && frmKensaku.elements['selToDay' + pCtlNm].value=='00'){
		frmKensaku.elements['hidTo' + pCtlNm].value="";}
	else{
		frmKensaku.elements['hidTo' + pCtlNm].value=frmKensaku.elements['selToYear' + pCtlNm].value + '/' + frmKensaku.elements['selToMonth' + pCtlNm].value + '/' + frmKensaku.elements['selToDay' + pCtlNm].value;}
	
}

function ajSubmit()
{
	if (afTaishobiChk()==false){
		return false;}
	frmKensaku.submit();
}

//-->
</script>



</head>

<%
'変数宣言
Dim aplngKigyoCd				'所属企業コード
Dim aplngTenpoCd				'所属店舗コード
Dim apintComType				'ComType(ログイン情報 3:本部,4:店舗)
Dim apstrChikuData()			'検索結果(地区)データ
Dim apintChikuCnt				'検索結果(地区)データ
Dim apstrGyotaiData()			'検索結果(業態)データ
Dim apintGyotaiCnt				'検索結果(業態)データ
Dim apstrTenpoData()			'検索結果(店舗)データ
Dim apintTenpoCnt				'検索結果(店舗)データ
Dim apstrBumonData()			'検索結果(部門)データ
Dim apintBumonCnt				'検索結果(部門)データ
Dim apstrShireData()			'検索結果(仕入先)データ
Dim apintShireCnt				'検索結果(仕入先)データ
Dim apstrKamokuData()			'検索結果(科目)データ
Dim apintKamokuCnt				'検索結果(科目)データ
Dim apstrDBunruiData()			'検索結果(大分類)データ
Dim apintDBunruiCnt				'検索結果(大分類)データ
Dim apstrMBunruiData1()			'検索結果(ﾒﾆｭｰ分類1)データ
Dim apintMBunruiCnt1			'検索結果(ﾒﾆｭｰ分類1)データ
Dim apstrMBunruiData2()			'検索結果(ﾒﾆｭｰ分類2)データ
Dim apintMBunruiCnt2			'検索結果(ﾒﾆｭｰ分類2)データ
Dim apstrFromDate
Dim apstrToDate

	if cfSessionChk then 
		'データベース接続
		if cfConnectDatabase then
			call asMain()
			call cfCloseDatabase
		else
			call asErrorHTML(99)
		end if
	end if
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/29 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	aplngKigyoCd   = Session("wk_ComCD")		
	aplngTenpoCd   = Session("wk_BrcCD")
	apintComType   = Session("wk_ComType")
	
	'企業,店舗データ取得
	if Not (afGetData()) then
		exit sub
	end if
	
	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: function afGetData() 
'*  版数　　　: 001
'*  機能概要　: 検索条件のデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/29 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql
Dim xKigyoData()
Dim xTemp
Dim xMonth

	afGetData = false

	'企業マスタより情報を取得
	xSql = "SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aplngKigyoCd 
	
	select case cfMkArraySearchData(xSql,xTemp,xKigyoData,false)
	case SQL_DATA_NONE
		call asErrorHTML(1)
		exit function
	case SQL_NG
		call asErrorHTML(99)
		exit function
	end select

	xTemp=Format(now,"yyyy/mm/dd")
	
	call csGetGetudo(xTemp,xKigyoData(0,0),xKigyoData(1,0),xMonth)
	call csGetGetudoDate(xMonth,xKigyoData(0,0),xKigyoData(1,0),apstrFromDate,apstrToDate)
	
	'本部起動時のみ地区、業態データ取得
	if cint(apintComType)=3 then
		'地区マスタからデータ取得
		xSql = "SELECT 地区CD,地区名称 FROM M_地区 " 
		xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd 
		xSql = xSql & " ORDER BY 地区CD" 
	
		select case cfMkArraySearchData(xSql,apintChikuCnt,apstrChikuData,false)
		case SQL_NG
		'エラー
			call asErrorHTML(99)
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			call asErrorHTML(3)
			exit function
		end select

		'業態マスタからデータ取得
		xSql = "SELECT 業態CD,業態名称 FROM M_業態 " 
		xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd 
		xSql = xSql & " ORDER BY 業態CD" 
	
		select case cfMkArraySearchData(xSql,apintGyotaiCnt,apstrGyotaiData,false)
		case SQL_NG
		'エラー
			call asErrorHTML(4)
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			call asErrorHTML(4)
			exit function
		end select
	end if

	'店舗マスタからデータ取得
	xSql = "SELECT M_店舗.店舗CD,店舗名称,M_店舗.業態CD,業態名称,M_店舗.地区CD,地区名称  FROM M_店舗 "
	xSql = xSql & " LEFT JOIN M_業態 ON M_店舗.企業CD=M_業態.企業CD AND M_店舗.業態CD=M_業態.業態CD"
	xSql = xSql & " LEFT JOIN M_地区 ON M_店舗.企業CD=M_地区.企業CD AND M_店舗.地区CD=M_地区.地区CD"
	xSql = xSql & " WHERE M_店舗.企業CD=" & aplngKigyoCd 
	if cint(apintComType)=4 then
		'店舗ﾛｸﾞｲﾝ時
		xSql = xSql & " AND M_店舗.店舗CD = " & aplngTenpoCd 
	end if
	xSql = xSql & " ORDER BY M_店舗.店舗CD" 
	
	select case cfMkArraySearchData(xSql,apintTenpoCnt,apstrTenpoData,false)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(2)
		exit function
	end select
			
	'部門マスタからデータ取得
	xSql = "SELECT LEFT('000'+CONVERT(VARCHAR,部門CD),4) + 部門名称,'(' + convert(varchar,部門CD) + ')' + 部門名称 FROM M_部門 " 
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd 
	if cint(apintComType)=4 then
		'店舗ﾛｸﾞｲﾝ時
		xSql = xSql & " AND 店舗CD = " & aplngTenpoCd 
	end if
	xSql = xSql & " GROUP BY 部門CD,部門名称" 
	xSql = xSql & " ORDER BY 部門CD" 
	
	select case cfMkArraySearchData(xSql,apintBumonCnt,apstrBumonData,false)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	end select

	'分類マスタからデータ取得
	xSql = "SELECT 大分類CD*10000,大分類名称 FROM M_大分類 " 
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd 
	xSql = xSql & " UNION"
	xSql = xSql & " SELECT M_中分類.大分類CD*10000+中分類CD,大分類名称 + '　【' + 中分類名称+ '】'"
	xSql = xSql & " FROM M_中分類 INNER JOIN M_大分類"
	xSql = xSql & " ON M_中分類.企業CD = M_大分類.企業CD AND M_中分類.大分類CD = M_大分類.大分類CD" 
	xSql = xSql & " WHERE M_中分類.企業CD=" & aplngKigyoCd 
	xSql = xSql & " ORDER BY 1,2" 
	select case cfMkArraySearchData(xSql,apintDBunruiCnt,apstrDBunruiData,false)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(6)
		exit function
	end select

	'仕入先マスタからデータ取得
	xSql = "SELECT M_企業仕入先.仕入先CD,仕入先略称 FROM M_企業仕入先 " 
	xSql = xSql & " INNER JOIN M_店舗仕入先選択"
	xSql = xSql & " ON M_企業仕入先.企業CD=M_店舗仕入先選択.企業CD"
	xSql = xSql & " AND M_企業仕入先.仕入先CD=M_店舗仕入先選択.仕入先CD"
	xSql = xSql & " WHERE M_企業仕入先.企業CD=" & aplngKigyoCd 
	if cint(apintComType)=4 then
		'店舗ﾛｸﾞｲﾝ時
		xSql = xSql & " AND M_店舗仕入先選択.店舗CD = " & aplngTenpoCd 
	end if
	xSql = xSql & " GROUP BY M_企業仕入先.仕入先CD,仕入先略称" 
	xSql = xSql & " ORDER BY M_企業仕入先.仕入先CD" 
	
	select case cfMkArraySearchData(xSql,apintShireCnt,apstrShireData,false)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(7)
		exit function
	end select

	'ﾒﾆｭｰ分類ﾏｽﾀ1からデータ取得
	xSql = "SELECT ﾒﾆｭｰ分類CD,ﾒﾆｭｰ分類名称 FROM M_ﾒﾆｭｰ分類 " 
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd 
	xSql = xSql & " AND ﾒﾆｭｰ分類区分=1" 
	xSql = xSql & " ORDER BY ﾒﾆｭｰ分類CD" 
	
	select case cfMkArraySearchData(xSql,apintMBunruiCnt1,apstrMBunruiData1,false)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	end select

	'ﾒﾆｭｰ分類ﾏｽﾀ2からデータ取得
	xSql = "SELECT ﾒﾆｭｰ分類CD,ﾒﾆｭｰ分類名称 FROM M_ﾒﾆｭｰ分類 " 
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd 
	xSql = xSql & " AND ﾒﾆｭｰ分類区分=2" 
	xSql = xSql & " ORDER BY ﾒﾆｭｰ分類CD" 
	
	select case cfMkArraySearchData(xSql,apintMBunruiCnt2,apstrMBunruiData2,false)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	end select
	
	afGetData = true
		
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
'*  更新履歴　: 2004/09/29 Ver 001 版数を001とする  by 山村
'*            : Rev 12.5.26 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xYear_F
Dim xMonth_F
Dim xDay_F
Dim xYear_T
Dim xMonth_T
Dim xDay_T

Dim xIdx

	xYear_F  = cint(DatePart("yyyy",apstrFromDate))
	xMonth_F = cint(DatePart("m",apstrFromDate))
	xDay_F   = cint(DatePart("d",apstrFromDate))

	xYear_T  = cint(DatePart("yyyy",apstrToDate))
	xMonth_T = cint(DatePart("m",apstrToDate))
	xDay_T   = cint(DatePart("d",apstrToDate))


%>
<!--HTML本文開始-->
<body>

	<form action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraDL">
	<!--検索条件-->
	<table ALIGN="center" WIDTH="550px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="22px">
		<td bgcolor="Indigo" width="3%" rowspan="3" align="center">
			<font color="white">集計単位</font></td>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap width="15%">
			<font color="white">組織</font></td>
		<td nowrap bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="3">
			<input type="checkbox" name="chkSoshikiK" value="1">企業
			<input type="checkbox" name="chkSoshikiC" value="1">地区
			<input type="checkbox" name="chkSoshikiG" value="1">業態
			<input type="checkbox" name="chkSoshikiT" value="1">店舗
			<input type="checkbox" name="chkSoshikiB" value="1">部門</td></tr>
	<tr height="22px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">ﾒﾆｭｰ/食材</font></td>
		<td nowrap bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="3">
			<input type="checkbox" name="chkMenuG" value="1">ﾒﾆｭｰｸﾞﾙｰﾌﾟ
			<input type="checkbox" name="chkMenuB" value="1">ﾒﾆｭｰ部門
			<input type="checkbox" name="chkMenu" value="1">ﾒﾆｭｰ
			<input type="checkbox" name="chkSyokuzaiB" value="1">基本食材
			<input type="checkbox" name="chkSyokuzaiS" value="1">企業食材
			</td></tr>
	<tr height="22px">
		<td bgcolor="white" colspan="4">
			&nbsp;上記設定は集計項目の選択支援です。ダウンロード項目を初期段階で絞り込みます。<br>&nbsp;｢項目表示≫｣&nbsp;を押した後も集計単位を変更することができます。</td></tr>
<!--	<tr height="22px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap colspan="2" width="3%">
			<font color="white">出力データ</font></td>
		<td noWrap bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="3">
			<input type="radio" name="rdoOutput" value="0">レシピ
			<input type="radio" name="rdoOutput" value="1" checked>食材出数予測
		</td></tr>-->
	<tr width="42px">
		<td bgcolor="Indigo" rowspan="11" align="center" width="3%">
			<font color="white">絞込条件</font></td>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">対象期間</font></td>
		<td noWrap bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="3">
<%	call asEditDate("Taisyo",1,0)	%>
			</td></tr>
	<tr height="22px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">地区</font></td>
		<td nowrap bgcolor="<% = ORDER_TABLE_FIELD %>" width="34%">
<%	if cint(apintComType)=3 then	%>
			<select name="selChiku" size="3" style="width:100%" multiple>
		<%call csMakeList(apstrChikuData,0,1,"NOSELECT",true,apintChikuCnt)%>
			</select></td>
<%	else	%>
		<input type="hidden" name="selChiku" value="<%=apstrTenpoData(4,0)%>">&nbsp;<%=apstrTenpoData(5,0)%></td>
<%	end if	%>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap width="14%">
			<font color="white">業態</font></td>
		<td nowrap bgcolor="<% = ORDER_TABLE_FIELD %>" width="34%">
<%	if cint(apintComType)=3 then	%>
			<select name="selGyotai" size="3" style="width:100%" multiple>
		<%call csMakeList(apstrGyotaiData,0,1,"NOSELECT",true,apintGyotaiCnt)%>
			</select></td></tr>
<%	else	%>
		<input type="hidden" name="selGyotai" value="<%=apstrTenpoData(2,0)%>">&nbsp;<%=apstrTenpoData(3,0)%></td></tr>
<%	end if	%>
	<tr height="22px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">店舗</font></td>
		<td nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
<%	if cint(apintComType)=3 then	%>
			<select name="selTenpo" size="3" style="width:100%" multiple>
		<%call csMakeList(apstrTenpoData,0,1,"NOSELECT",true,apintTenpoCnt)%>
			</select></td>
<%	else	%>
		<input type="hidden" name="selTenpo" value="<%=apstrTenpoData(0,0)%>">&nbsp;<%=apstrTenpoData(1,0)%></td>
<%	end if	%>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">部門</font></td>
		<td nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<select name="selBumon" size="3" style="width:100%" multiple>
		<%call csMakeList(apstrBumonData,0,1,"NOSELECT",true,apintBumonCnt)%>
			</select></td></tr>
	<tr height="22px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">仕入先</font></td>
		<td nowrap bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="3">
			<select name="selShiire" size="3" style="width:100%" multiple>
		<%call csMakeList(apstrShireData,0,1,"NOSELECT",true,apintShireCnt)%>
			</select></td></tr>
	<tr height="22px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">ﾒﾆｭｰ分類1</font></td>
		<td nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<select name="selMBunrui1" size="3" style="width:100%" multiple>
		<%call csMakeList(apstrMBunruiData1,0,1,"NOSELECT",true,apintMBunruiCnt1)%>
			</select></td>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">ﾒﾆｭｰ分類2</font></td>
		<td nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<select name="selMBunrui2" size="3" style="width:100%" multiple>
		<%call csMakeList(apstrMBunruiData2,0,1,"NOSELECT",true,apintMBunruiCnt2)%>
			</select></td></tr>
	<tr height="22px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">ﾒﾆｭｰ</font></td>
		<td nowrap bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="2">
			<input type="text" name="txtMenuFrom" style="width:110px" maxlength="14">～
			<input type="text" name="txtMenuTo" style="width:110px" maxlength="14">
		</td>
		<td nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">名称
			＊<input type="text" name="txtMenuNm" style="width:120px" maxlength="50">＊
		</td></tr>
	<tr width="42px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">ﾒﾆｭｰ開始日</font></td>
		<td noWrap bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="3">
<%	call asEditDate("MenuF",0,1)	%>
			</td></tr>
	<tr width="42px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">ﾒﾆｭｰ終了日</font></td>
		<td noWrap bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="3">
<%	call asEditDate("MenuT",0,1)	%>
			</td></tr>
	<tr height="22px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">基本食材</font></td>
		<td nowrap bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="2">
			<input type="text" name="txtBSyokuFrom" style="width:110px" maxlength="13">～
			<input type="text" name="txtBSyokuTo" style="width:110px" maxlength="13">
		</td>
		<td nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">名称
			＊<input type="text" name="txtBSyokuNm" style="width:120px" maxlength="50">＊
		</td></tr>
	<tr height="22px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">食材分類<br>【】中分類</font></td>
		<td nowrap bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="3">
			<select name="selDBunrui" size="3" style="width:100%" multiple>
		<%call csMakeList(apstrDBunruiData,0,1,"NOSELECT",true,apintDBunruiCnt)%>
			</select></td></tr>
	<tr height="22px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">企業食材</font></td>
		<td nowrap bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="2">
			<input type="text" name="txtSyokuFrom" style="width:110px" maxlength="13">～
			<input type="text" name="txtSyokuTo" style="width:110px" maxlength="13">
		</td>
		<td nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">名称
			＊<input type="text" name="txtSyokuNm" style="width:120px" maxlength="50">＊
		</td></tr>
	<tr height="22px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap colspan="2">
			<font color="white">ｿｰﾄ順</font></td>
		<td nowrap bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="3">
<!--			<select name="selOrder" size="1" style="width:100%">-->
		<%'call csMakeList(apstrMOrder,0,1,"",false,apintMOrderCnt)%>
<!--			</select>-->
			業態:<input type="text" name="txtOrder" value="" maxlength="2" style="width:21px;text-align:right">
			地区:<input type="text" name="txtOrder" value="" maxlength="2" style="width:21px;text-align:right">
			店舗:<input type="text" name="txtOrder" value="" maxlength="2" style="width:21px;text-align:right">
			部門:<input type="text" name="txtOrder" value="" maxlength="2" style="width:21px;text-align:right">
			ﾒﾆｭｰ:<input type="text" name="txtOrder" value="" maxlength="2" style="width:21px;text-align:right">
			基本食材:<input type="text" name="txtOrder" value="" maxlength="2" style="width:21px;text-align:right">
			企業食材:<input type="text" name="txtOrder" value="" maxlength="2" style="width:21px;text-align:right">
		</td></tr>
	<tr height="22px">
		<td bgcolor="white" colspan="5">
			&nbsp;上記絞込条件はダウンロード項目選択後も変更することができます。</td></tr>
	</table>
	<br>
	<center>
		<input type="hidden" name="rdoOutput" value="1">
		<input type="hidden" name="hidPhase" value="0">
		<input type="reset" name="btnReset" value="リセット" style="width:100px">
		<input type="button" name="btnSubmit" value="項目選択≫" style="width:100px" onclick="ajSubmit();">
	</center>
</form>
</body>

</html>
<%


End Sub
%>

<%
Sub asEditDate(pName,pDefFlg,pFlg)
'************************************************************************
'*  関数名　　: Sub asEditDate() 
'*  版数　　　: 001
'*  機能概要　: 日付設定
'*  引数　　　: pName:ｵﾌﾞｼﾞｪｸﾄ名(一部), pDefFlg:初期日付表示, pFlg:0 空なし,1 空あり
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/01 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xYear_F
Dim xMonth_F
Dim xDay_F
Dim xYear_T
Dim xMonth_T
Dim xDay_T

Dim xIdx
Dim xDefFrom
Dim xDefTo


	xYear_F  = cint(DatePart("yyyy",apstrFromDate))
	xMonth_F = cint(DatePart("m",apstrFromDate))
	xDay_F   = cint(DatePart("d",apstrFromDate))
	xYear_T  = cint(DatePart("yyyy",apstrToDate))
	xMonth_T = cint(DatePart("m",apstrToDate))
	xDay_T   = cint(DatePart("d",apstrToDate))
	
	if pDefFlg="1" then
		xDefFrom = apstrFromDate
		xDefTo   = apstrToDate
	end if
%>
	<!--年From-->
	<select size="1" name="selFromYear<%=pName%>" style="HEIGHT: 20px; WIDTH: 55px" onchange="ajSetDate('<%=pName%>');">
<%
	if cint(pFlg)=1 then
%>			<option value="0000"></option><%
	end if
	for xIdx = xYear_F-1 to xYear_F+1
		if cint(xIdx) = cint(xYear_F) and pDefFlg="1" then	'システム年か？%>
			<option value="<%=xIdx%>" selected><%=xIdx%></option>
		<%else%>
			<option value="<%=xIdx%>"><%=xIdx%></option><%
		end if			
	next 
%>
	</select>年
	<!--月From-->
	<select size="1" name="selFromMonth<%=pName%>" style="HEIGHT: 20px; WIDTH: 40px" onchange="ajSetDate('<%=pName%>');">
<%
	if cint(pFlg)=1 then
%>			<option value="00"></option><%
	end if
	for xIdx = 1 to  12
		if cint(xIdx) = cint(xMonth_F) and pDefFlg="1" then	'システム月か？%>
			<option value="<%=cfZeroFmt(xIdx,2)%>" selected><%=xIdx%></option>
		<%else%>
			<option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option><%
		end if
	next 
%>
	</select>月
	<!--日From-->
	<select size="1" name="selFromDay<%=pName%>" style="HEIGHT: 20px; WIDTH: 40px" onchange="ajSetDate('<%=pName%>');">
<%
	if cint(pFlg)=1 then
%>			<option value="00"></option><%
	end if
	for xIdx = 1 to  31
		if cint(xIdx) = cint(xDay_F) and pDefFlg="1" then	%>
			<option value="<%=cfZeroFmt(xIdx,2)%>" selected><%=xIdx%></option>
		<%else%>
			<option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option><%
		end if			
	next 
%>
	</select>日&nbsp;～
	<input name="hidFrom<%=pName%>" value="<%=xDefFrom%>" type="hidden">
				
	<!--年To-->
	<select size="1" name="selToYear<%=pName%>" style="HEIGHT: 20px; WIDTH: 55px" onchange="ajSetDate('<%=pName%>');">
<%
	if cint(pFlg)=1 then
%>			<option value="0000"></option><%
	end if
	for xIdx = cint(xYear_T)-1 to xYear_T+1
		if cint(xIdx) = cint(xYear_T) and pDefFlg="1" then	'システム年か？%>
			<option value="<%=xIdx%>" selected><%=xIdx%></option>
		<%else%>
			<option value="<%=xIdx%>"><%=xIdx%></option><%
		end if			
	next 
%>
	</select>年
	<!--月To-->
	<select size="1" name="selToMonth<%=pName%>" style="HEIGHT: 20px; WIDTH: 40px" onchange="ajSetDate('<%=pName%>');">
<%
	if cint(pFlg)=1 then
%>			<option value="00"></option><%
	end if
	for xIdx = 1 to  12
		if cint(xIdx) = cint(xMonth_T) and pDefFlg="1" then	'システム月か？%>
			<option value="<%=cfZeroFmt(xIdx,2)%>" selected><%=xIdx%></option>
		<%else%>
			<option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option><%
		end if			
	next 
%>
	</select>月
	<!--日To-->
	<select size="1" name="selToDay<%=pName%>" style="HEIGHT: 20px; WIDTH: 40px" onchange="ajSetDate('<%=pName%>');">
<%
	if cint(pFlg)=1 then
%>			<option value="00"></option><%
	end if
	for xIdx = 1 to  31
		if cint(xIdx) = cint(xDay_T) and pDefFlg="1" then	%>
			<option value="<%=cfZeroFmt(xIdx,2)%>" selected><%=xIdx%></option>
		<%else%>
			<option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option><%
		end if			
	next 
%>
	</select>日
	<input name="hidTo<%=pName%>" value="<%=xDefTo%>" type="hidden">
<%
End Sub
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/29 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = pErr %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>