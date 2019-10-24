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
'*  更新履歴      : 2005/10/24 Rev 5.10.27 by 安倍 新規作成
'*                : 2005/12/08 Rev 5.12.9 by 安倍 検索条件にピッキング日を追加
'*                :                               振替元/先が同一の場合のデータのマージ機能を追加
'*                : Rev 13.11.08 検索部に配送ﾊﾟﾀｰﾝ追加 by minenaga
'*                : Rev 14.02.21 新受発注移行判定追加 by Uchida
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<% 'Rev 13.11.08 jQuery追加 by minenaga %>
<!-- Rev 13.11.08 -->
<script src="../../common/javascript/jquery.js"></script>
<link rel="StyleSheet" type="text/css" href="<% = GG_StyleSheet %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//対象日チェック(プレビューボタン押下時)
function afTaishobiChk()
{
	//日付の妥当性チェック
	<% csChkDate "document.frmKensaku.selFromYear","document.frmKensaku.selFromMonth","document.frmKensaku.selFromDay" %>
	<% csChkDate "document.frmKensaku.selToYear","document.frmKensaku.selToMonth","document.frmKensaku.selToDay" %>

	//大小比較チェック
	<% csDatecompare "document.frmKensaku.selFromYear","document.frmKensaku.selFromMonth","document.frmKensaku.selFromDay","document.frmKensaku.selToYear","document.frmKensaku.selToMonth","document.frmKensaku.selToDay" %>
	

	return true;
}

//曜日名表示
function afGetYoubiFrom()
{
	frmKensaku.hidFromDate.value=frmKensaku.selFromYear.value + "/" + frmKensaku.selFromMonth.value + "/" + frmKensaku.selFromDay.value;
	<% csGetDayname "document.frmKensaku.selFromYear","document.frmKensaku.selFromMonth","document.frmKensaku.selFromDay","YoubiFrom" %>
	return true;
}

function afGetYoubiTo()
{
	frmKensaku.hidToDate.value=frmKensaku.selToYear.value + "/" + frmKensaku.selToMonth.value + "/" + frmKensaku.selToDay.value;
	<% csGetDayname "document.frmKensaku.selToYear","document.frmKensaku.selToMonth","document.frmKensaku.selToDay","YoubiTo" %>
	return true;
}

function ajSubmit()
{
	if (afTaishobiChk()==false){
		return false;}
	frmKensaku.submit();
}

// 対象日付選択ラジオボタン押下時イベントハンドラ
function asChangeTaisyoDate(apVal)
{
	if(apVal == 0) {
		idDate.innerText = "振替日";
	}
	else {
		idDate.innerText = "ﾋﾟｯｷﾝｸﾞ日";
	}
	frmKensaku.hidTaisyoDate.value = apVal;
}

// 対象区分選択ラジオボタン押下時イベントハンドラ
function asChangeTaisyoKbn(apVal)
{
	frmKensaku.hidTaisyoKbn.value = apVal;
}

// マージ条件選択ラジオボタン押下時イベントハンドラ
function asChangeMargeKbn(apVal)
{
	frmKensaku.hidMargeKbn.value = apVal;
}

// onload時Formをリセット(振替元店舗初期選択のため)
function afResetDefault()
{
	frmKensaku.reset();
}

function asSetDefault()
{
	asChangeTaisyoKbn(0);
	asChangeTaisyoDate(0);
	asChangeMargeKbn(0);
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
Dim apstrKamokuData()			'検索結果(科目)データ
Dim apintKamokuCnt				'検索結果(科目)データ
Dim apstrDBunruiData()			'検索結果(大分類)データ
Dim apintDBunruiCnt				'検索結果(大分類)データ

' Rev 13.11.08 配送ﾊﾟﾀｰﾝCD 追加 by minenaga
Dim apstrHaisoPatternData()			'検索結果配送ﾊﾟﾀｰﾝデータ
Dim apintHaisoPatternCnt			'検索結果配送ﾊﾟﾀｰﾝデータ

' add-sta 2014/02/21 新受発注移行判定追加 by Uchida
Dim apintIkoCompFlg			    '新受発注移行完了フラグ(0:未移行 1:移行済)
' add-end 2014/02/21 新受発注移行判定追加 by Uchida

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
'*  更新履歴  : 2005/10/24 Rev 5.10.27 by 安倍 新規作成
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
'*  更新履歴  : 2005/10/24 Rev 5.10.27 by 安倍 新規作成
'*            : Rev 14.02.21 新受発注移行判定追加 by Uchida
'************************************************************************
Dim xSql
Dim xKigyoData()
Dim xTemp
Dim xMonth
Dim xRet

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

	apstrToDate=Format(now,"yyyy/mm/dd")
	
	call csGetGetudo(apstrToDate,xKigyoData(0,0),xKigyoData(1,0),xMonth)
	call csGetGetudoDate(xMonth,xKigyoData(0,0),xKigyoData(1,0),apstrFromDate,xTemp)
	
	'地区マスタからデータ取得
	xSql = "SELECT 地区CD,地区名称 FROM M_地区 " 
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd 
	xSql = xSql & " ORDER BY 地区CD" 
	
	select case cfMkArraySearchData(xSql,apintChikuCnt,apstrChikuData,false)
		'エラー
		case SQL_NG
			call asErrorHTML(99)
			exit function
		'検索データ無し
			case SQL_DATA_NONE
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

	'店舗マスタからデータ取得
	xSql = "SELECT M_店舗.店舗CD,店舗名称,M_店舗.業態CD,業態名称,M_店舗.地区CD,地区名称  FROM M_店舗 "
	xSql = xSql & " LEFT JOIN M_業態 ON M_店舗.企業CD=M_業態.企業CD AND M_店舗.業態CD=M_業態.業態CD"
	xSql = xSql & " LEFT JOIN M_地区 ON M_店舗.企業CD=M_地区.企業CD AND M_店舗.地区CD=M_地区.地区CD"
	xSql = xSql & " WHERE M_店舗.企業CD=" & aplngKigyoCd 
	xSql = xSql & " ORDER BY M_店舗.店舗CD" 
	
	select case cfMkArraySearchData(xSql,apintTenpoCnt,apstrTenpoData,false)
		'エラー
		case SQL_NG
			call asErrorHTML(99)
			exit function
		'検索データ無し
		case SQL_DATA_NONE
			call asErrorHTML(2)
			exit function
	end select
			
	'部門マスタからデータ取得
	xSql = "SELECT LEFT('000'+CONVERT(VARCHAR,部門CD),4) + 部門名称,'(' + convert(varchar,部門CD) + ')' + 部門名称 FROM M_部門 " 
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd 
	xSql = xSql & " GROUP BY 部門CD,部門名称" 
	xSql = xSql & " ORDER BY 部門CD" 
	
	select case cfMkArraySearchData(xSql,apintBumonCnt,apstrBumonData,false)
		'エラー
		case SQL_NG
			call asErrorHTML(99)
			exit function
	end select

	'科目マスタからデータ取得
	xSql = "SELECT 科目CD,科目名称 FROM M_科目 " 
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd & " AND 集計区分<>1"
	xSql = xSql & " ORDER BY 科目CD" 
	
	select case cfMkArraySearchData(xSql,apintKamokuCnt,apstrKamokuData,false)
		'エラー
		case SQL_NG
			call asErrorHTML(99)
			exit function
		'検索データ無し
		case SQL_DATA_NONE
			call asErrorHTML(5)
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
		'エラー
		case SQL_NG
			call asErrorHTML(99)
			exit function
		'検索データ無し
		case SQL_DATA_NONE
			call asErrorHTML(6)
			exit function
	end select
	
' add-sta 2014/02/21 新受発注移行判定追加 by Uchida
	'M_発注ｺﾝﾄﾛｰﾙを参照し新受発注に移行しているか判定
	xSql = "SELECT 企業CD " 
	xSql = xSql & " FROM M_発注ｺﾝﾄﾛｰﾙ " 
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd 
	
	Select Case cfGetSearchData(xSql,xRet,false)
	Case SQL_NG
	'ｴﾗｰ
		call asErrorHTML(99)
		exit function
	Case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
	    '新受発注に移行していない
		apintIkoCompFlg = 0
	Case SQL_SUCCESS
	    '新受発注に移行済み
		apintIkoCompFlg = 1
	End Select
' add-end 2014/02/21 新受発注移行判定追加 by Uchida
	
' mod-sta 2014/02/21 新受発注移行判定追加 by Uchida
    '新受発注に移行済みの企業のみ
	If apintIkoCompFlg = 1 Then
	    ' Rev 13.11.08 配送ﾊﾟﾀｰﾝCD 追加 by minenaga
	    xSql = " SELECT 0 配送ﾊﾟﾀｰﾝCD,'基本配送' 配送ﾊﾟﾀｰﾝ名称 "
    	
	    xSql = xSql & " UNION"
    	
	    xSql = xSql & " SELECT 配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称 FROM M_配送ﾊﾟﾀｰﾝ"
	    xSql = xSql & " WHERE EXISTS ("
	    xSql = xSql & " SELECT 配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称 FROM M_配送ﾊﾟﾀｰﾝ WHERE 企業CD = " & aplngKigyoCd
	    xSql = xSql & " )"
	    xSql = xSql & " AND 企業CD = " & aplngKigyoCd
	    'xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	    xSql = xSql & " ORDER BY 配送ﾊﾟﾀｰﾝCD"
    	
	    select case cfMkArraySearchData(xSql,apintHaisoPatternCnt,apstrHaisoPatternData,false)
		    'エラー
		    case SQL_NG
			    call asErrorHTML(99)
			    exit function
		    '検索データ無し
		    case SQL_DATA_NONE
			    call asErrorHTML(8)
			    exit function
	    end select
	End If
' mod-end 2014/02/21 新受発注移行判定追加 by Uchida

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
'*  更新履歴  : 2005/10/24 Rev 5.10.27 by 安倍 新規作成
'*            : Rev 14.02.21 新受発注移行判定追加 by Uchida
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
<body onload="afResetDefault();afGetYoubiFrom();afGetYoubiTo();asChangeTaisyoDate(0);asChangeTaisyoKbn(0);asChangeMargeKbn(0);">

	<form action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraDL">
		<!--検索条件-->
		<table ALIGN="center" WIDTH="650px" BORDER="1" CELLSPACING="1" CELLPADDING="0"
			bordercolor="<% = GG_TABLE_BORDERCOLOR %>"
			bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>"
			bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
			<tr height="22px">
				<td bgcolor="Indigo" width="3%" rowspan="4" align="center">
					<font color="white">集計単位</font>
				</td>
				<!-- 組織 -->
				<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap width="10%">
					<font color="white">組織</font>
				</td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="4" width="86%">
					<input type="checkbox" name="chkSoshikiK" value="1">企業
					<input type="checkbox" name="chkSoshikiC" value="1">地区
					<input type="checkbox" name="chkSoshikiG" value="1">業態
					<input type="checkbox" name="chkSoshikiT" value="1">店舗
					<input type="checkbox" name="chkSoshikiB" value="1">部門
				</td>
			</tr>
			<tr height="22px">
				<!-- 項目 -->
				<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap width="10%">
					<font color="white">項目</font></td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="4" width="86%">
					<input type="checkbox" name="chkDenpyoH" value="1">日付
					<input type="checkbox" name="chkDenpyoK" value="1">科目
					<input type="checkbox" name="chkDenpyoKN" value="1">管理番号
				</td>
			</tr>
			<tr height="22px">
				<!-- 食材 -->
				<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap width="10%">
					<font color="white">食材</font>
				</td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="4" width="86%">
					<input type="checkbox" name="chkSyokuzaiD" value="1">大分類
					<input type="checkbox" name="chkSyokuzaiC" value="1">中分類
					<input type="checkbox" name="chkSyokuzaiS" value="1">食材
				</td>
			</tr>
			<tr height="22px">
				<td bgcolor="white" colspan="5" width="96%">
					&nbsp;上記設定は集計項目の選択支援です。ダウンロード項目を初期段階で絞り込みます。<br>
					&nbsp;｢項目表示≫｣
					&nbsp;を押した後も集計単位を変更することができます。
				</td>
			</tr>
			<tr width="42px">
				<td bgcolor="Indigo" width="4%" rowspan="15" align="center">
					<font color="white">絞込条件</font>
				</td>
<!-- add-sta 2005/12/08 by Abe -->
			<!-- 絞込み対象日付選択 -->
				<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap width="10%"><font color="white">対象日付</font></td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="4" width="86%">
					<input type="radio" name="rdoTaisyoDate" value="0" checked onclick="asChangeTaisyoDate(this.value);">振替日
					<input type="radio" name="rdoTaisyoDate" value="1" onclick="asChangeTaisyoDate(this.value);">ピッキング日
				</td>
			</tr>
			<tr width="42px">
<!-- add-end 2005/12/08 by Abe -->
				<!-- 振替日 -->
				<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap width="10%">
					<font color="white" id="idDate">振替日</font>
				</td>
				<td noWrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="4" width="86%">
					<!--年From-->
					<select size="1" name="selFromYear" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiFrom();">
			<%	for xIdx = CInt(xYear_F) - 1 to CInt(xYear_F) + 1
					if cint(xIdx) = cint(xYear_F) then	'システム年か？%>
						<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%		else	%>
						<option value="<%=xIdx%>"><%=xIdx%></option>
			<%		end if
				next %>
					</select>年
					<!--月From-->
					<select size="1" name="selFromMonth" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
			<%	for xIdx = 1 to  12
					if cint(xIdx) = cint(xMonth_F) then	'システム月か？%>
						<option value="<%=cfZeroFmt(xIdx,2)%>" selected><%=xIdx%></option>
			<%		else	%>
						<option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
			<%		end if
				next %>
					</select>月
					<!--日From-->
					<select size="1" name="selFromDay" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
			<%	for xIdx = 1 to  31
					if cint(xIdx) = cint(xDay_F) then	%>
						<option value="<%=cfZeroFmt(xIdx,2)%>" selected><%=xIdx%></option>
			<%		else	%>
						<option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
			<%		end if
				next %>
					</select>日
					<font id="YoubiFrom"></font>&nbsp;&nbsp;～&nbsp;&nbsp;
					<input type="hidden" name="hidFromDate" value="<%=apstrFromDate%>">
					<!--年To-->
					<select size="1" name="selToYear" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiTo();">
			<%	for xIdx = cint(xYear_T)-1 to CInt(xYear_T) + 1
					if cint(xIdx) = cint(xYear_T) then	'システム年か？%>
						<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%		else	%>
						<option value="<%=xIdx%>"><%=xIdx%></option>
			<%		end if
				next %>
					</select>年
					<!--月To-->
					<select size="1" name="selToMonth" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
			<%	for xIdx = 1 to  12
					if cint(xIdx) = cint(xMonth_T) then	'システム月か？%>
						<option value="<%=cfZeroFmt(xIdx,2)%>" selected><%=xIdx%></option>
			<%		else	%>
						<option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
			<%		end if
				next	%>
					</select>月
					<!--日To-->
					<select size="1" name="selToDay" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
			<%	for xIdx = 1 to  31
					if cint(xIdx) = cint(xDay_T) then	%>
						<option value="<%=cfZeroFmt(xIdx,2)%>" selected><%=xIdx%></option>
			<%		else	%>
						<option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
			<%		end if
				next	%>
					</select>日
					<font id="YoubiTo"></font>
					<input type="hidden" name="hidToDate" value="<%=apstrToDate%>">
				</td>
			</tr>
			<tr height="22px">
				<!-- 対象区分 -->
				<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap width="10%">
					<font color="white">対象区分</font>
				</td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="4" width="86%">
					<input type="radio" name="rdoTaisyoKbn" value="0" onclick="asChangeTaisyoKbn(this.value);" checked>全件
					<input type="radio" name="rdoTaisyoKbn" value="1" onclick="asChangeTaisyoKbn(this.value);">発注分
					<input type="radio" name="rdoTaisyoKbn" value="2" onclick="asChangeTaisyoKbn(this.value);">振替入力分
					<input type="radio" name="rdoTaisyoKbn" value="3" onclick="asChangeTaisyoKbn(this.value);">管理番号入力分
				</td>
			</tr>
			<tr height="20px">
				<td bgcolor="white" colspan="5" width="96%">
					&nbsp;全件＝発注分＋振替入力分
				</td>
			</tr>
<!-- add-sta 2005/12/08 by Abe -->
			<!-- マージ条件設定 -->
			<tr height="22px">
				<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap width="10%"><font color="white">ﾏｰｼﾞ設定</font></td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="4" width="86%">
					<input type="radio" name="rdoMargeKbn" value="0" onclick="asChangeMargeKbn(this.value);" checked>マージ無し
					<input type="radio" name="rdoMargeKbn" value="1" onclick="asChangeMargeKbn(this.value);">振替元にマージ
					<input type="radio" name="rdoMargeKbn" value="2" onclick="asChangeMargeKbn(this.value);">振替先にマージ
				</td>
			</tr>
<!-- add-end 2005/12/08 by Abe -->
			<tr height="22px">
				<!-- 振替元地区 -->
				<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap width="10%">
					<font color="white">振替元地区</font>
				</td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="38%">
					<select name="selChikuMoto" size="2" style="width:100%" multiple>
			<%			call csMakeList(apstrChikuData,0,1,"NOSELECT",true,apintChikuCnt)%>
					</select>
				</td>
			<!-- 振替先地区 -->
				<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap width="10%">
					<font color="white">振替先地区</font>
				</td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" nowrap="38%">
					<select name="selChikuSaki" size="2" style="width:100%" multiple>
			<%			call csMakeList(apstrChikuData,0,1,"NOSELECT",true,apintChikuCnt)%>
					</select>
				</td>
			</tr>
			<tr height="22px">
				<!-- 振替元業態 -->
				<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap width="10%">
					<font color="white">振替元業態</font>
				</td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="38%">
					<select name="selGyotaiMoto" size="2" style="width:100%" multiple width="38%">
		<%				call csMakeList(apstrGyotaiData,0,1,"NOSELECT",true,apintGyotaiCnt)%>
					</select>
				</td>
				<!-- 振替先業態 -->
				<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap width="10%">
					<font color="white">振替先業態</font>
				</td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="38%">
					<select name="selGyotaiSaki" size="2" style="width:100%" multiple>
		<%				call csMakeList(apstrGyotaiData,0,1,"NOSELECT",true,apintGyotaiCnt)%>
					</select>
				</td>
			</tr>
			<tr height="22px">
				<!-- 振替元店舗 -->
				<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap width="10%">
					<font color="white">振替元店舗</font>
				</td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="38%">
					<select name="selTenpoMoto" size="4" style="width:100%" id="selTenpoMoto" multiple>
		<%				'店舗ログイン時、新受発注移行済み企業の場合はログイン店舗を初期選択する
		                If apintComType = 4 and apintIkoCompFlg = 1 Then
		                    call csMakeList(apstrTenpoData,0,1,aplngTenpoCd,true,apintTenpoCnt)
		                Else
		                    call csMakeList(apstrTenpoData,0,1,"NOSELECT",true,apintTenpoCnt)
		                End If
		%>
					</select>
				</td>
				
				<!-- 振替先店舗 -->
				<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap width="10%">
					<font color="white">振替先店舗</font>
				</td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="38%">
					<select name="selTenpoSaki" size="4" style="width:100%" multiple>
		<%				call csMakeList(apstrTenpoData,0,1,"NOSELECT",true,apintTenpoCnt)%>
					</select>
				</td>
			</tr>
<!-- mod-sta 2014/02/21 新受発注移行判定追加 by Uchida -->
			<%'新受発注に移行している企業のみ表示 %>
			<%If apintIkoCompFlg = 1 Then %>
			    <% ' Rev 13.11.08 配送ﾊﾟﾀｰﾝCD 追加 by minenaga %>
			    <!-- 配送ﾊﾟﾀｰﾝCD -->
			    <tr height="22px">
				    <!-- 振替元配送ﾊﾟﾀｰﾝ -->
				    <td bgcolor="<% = GG_TABLE_TITLE %>" nowrap width="10%">
					    <font color="white">振替元配送ﾊﾟﾀｰﾝ</font>
				    </td>
				    <td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="38%">
					    <select name="selHaisoPattern" id="selHaisoPattern" style="width:100%">
		    <%				call csMakeList(apstrHaisoPatternData,0,1,"NOSELECT",true,apintHaisoPatternCnt)%>
					    </select>
				    </td>
				    <td bgcolor="<% = GG_TABLE_FIELD %>" nowrap colspan='2' width="48%">&nbsp;<font></font></td>
			    </tr>
			<%End If %>
			
<!-- mod-end 2014/02/21 新受発注移行判定追加 by Uchida -->
			
			<tr height="22px">
				<!-- 振替元部門 -->
				<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap width="10%">
					<font color="white">振替元部門</font>
				</td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="38%">
					<select name="selBumonMoto" size="2" style="width:100%" multiple>
		<%				call csMakeList(apstrBumonData,0,1,"NOSELECT",true,apintBumonCnt)%>
					</select>
				</td>
				<!-- 振替先部門 -->
				<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap width="10%">
					<font color="white">振替先部門</font>
				</td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="38%">
					<select name="selBumonSaki" size="2" style="width:100%" multiple>
		<%				call csMakeList(apstrBumonData,0,1,"NOSELECT",true,apintBumonCnt)%>
					</select>
				</td>
			</tr>
			<tr height="22px">
				<!-- 科目 -->
				<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap width="10%">
					<font color="white">科目</font>
				</td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="38%">
					<select name="selKamoku" size="3" style="width:100%" multiple>
		<%				call csMakeList(apstrKamokuData,0,1,"NOSELECT",true,apintKamokuCnt)%>
					</select>
				</td>
				<!-- 食材分類 -->
				<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap width="10%">
					<font color="white">食材分類<br>【】中分類</font>
				</td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="38%">
					<select name="selDBunrui" size="3" style="width:100%" multiple>
		<%				call csMakeList(apstrDBunruiData,0,1,"NOSELECT",true,apintDBunruiCnt)%>
					</select>
				</td>
			</tr>
			<tr height="22px">
				<!-- 食材コード -->
				<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
					<font color="white">食材ｺｰﾄﾞ</font>
				</td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="4">
					<input type="text" name="txtSyokuFrom" style="width:130px" maxlength="13">～
					<input type="text" name="txtSyokuTo" style="width:130px" maxlength="13">
				</td>
			</tr>
			<tr height="22px">
				<!-- 食材名 -->
				<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
					<font color="white">食材名</font>
				</td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="4">
					＊<input type="text" name="txtSyokuNm" style="width:250px" maxlength="50">＊
				</td>
			</tr>
			<tr height="22px">
				<!-- 管理番号 -->
				<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
					<font color="white">管理番号</font>
				</td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="4">
					<input type="text" width="10%" maxlength="10" style="text-align:right" name="txtKanriNumberFrom">
					&nbsp;～&nbsp;
					<input type="text" width="10%" maxlength="10" style="text-align:right" name="txtKanriNumberTo">
				</td>
			</tr>
			<tr height="20px">
				<td bgcolor="white" colspan="5">
					&nbsp;上記絞込条件はダウンロード項目選択後も変更することができます。
				</td>
			</tr>
		</table>
		<table>
			<td></td>
		</table>
		<center>
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidTaisyoKbn" value="0">
<!-- add-sta 2005/12/08 by Abe -->
			<input type="hidden" name="hidTaisyoDate" value="0">
			<input type="hidden" name="hidMargeKbn" value="0">
<!-- add-end 2005/12/08 by Abe -->
<!-- add-sta 2014/02/21 新受発注移行判定追加 by Uchida -->
            <input type="hidden" name="hidIkoCompFlg" value="<%=apintIkoCompFlg %>" />
<!-- add-end 2014/02/21 新受発注移行判定追加 by Uchida -->

			<input type="reset" name="btnReset" value="リセット" style="width:100px" onclick="asSetDefault();">
			<input type="button" name="btnSubmit" value="項目選択≫" style="width:100px" onclick="ajSubmit();">
		</center>
	</form>
</body>

</html>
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
'*  更新履歴  : 2005/10/24 Rev 5.10.27 by 安倍 新規作成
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
