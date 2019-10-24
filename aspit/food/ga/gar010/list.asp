<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001 
'*  機能概要　　　: 会計レポートの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/08/02 Ver 001 版数を001とする  by 田中
'*  更新履歴　　　: 2005/02/23 Ver 002 FC対応版統合  by toho大森
'*  更新履歴      : 2006/11/20 Rev 6.11.21 クレジット明細を下部（チケット売上）に表示できる機能追加 by 安倍
'*  更新履歴      : 2009/09/25 Rev 9.9.25  閉店店舗対応、店舗検索ウィンドウ追加 by 鈴木
'*  更新履歴      : 2010/02/08 Rev 10.2.08  ｻﾞｰ、SVR対応、帳票SVF化対応 by 大庭
'*  更新履歴　　　: 2011/02/08 Rev 11.2,8  総売上表示対応 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//曜日名表示
function afGetYoubiFrom()
{
	
	<% csGetDayname "document.frmSearch.TaisyoFrom_Year", _
					"document.frmSearch.TaisyoFrom_Month", _
					"document.frmSearch.TaisyoFrom_Day","YoubiFrom" %>
					
					
	return true;
}
function afGetYoubiTo()
{
	<% csGetDayname "document.frmSearch.TaisyoTo_Year", _
					"document.frmSearch.TaisyoTo_Month", _
					"document.frmSearch.TaisyoTo_Day","YoubiTo" %>
					
	return true;
}

//プレビューボタン押下時データ処理
function afPreview_Chk()
{
	if (afTaisyoChk()==false){return false};
	if (document.frmSearch.selTenpoList.value==''){
		alert("店舗名を選択してください");
		return false;
	}
	return true;
}		


//対象期間チェック
function afTaisyoChk()
{
	//hidJokenFlgの再設定
	asjSethidJokenFlg();

	var asintJokenFlg = frmSearch.hidJokenFlg.value;
	var apstrChkDate;
	var apstrYF;
	var apstrYT;
	
	//サブウィンドウを閉じる
	asWindowClose();
	
	switch (asintJokenFlg){
	//年
	case "1":
		
		//対象年(From,To)大小比較チェック
		if (frmSearch.TaisyoFrom_Year.value > frmSearch.TaisyoTo_Year.value){
			alert("年の範囲指定が誤っています");
			return false;
		}

		break;
		
	//月	
	case "2":
	

		if (frmSearch.TaisyoFrom_Year.value + "/" + frmSearch.TaisyoFrom_Month.value > frmSearch.TaisyoTo_Year.value + "/" + frmSearch.TaisyoTo_Month.value) {
			alert("月の範囲指定が誤っています");
			return false;
		}
		
		apstrChkDate = frmSearch.hidNendoTrue.value + "/" + frmSearch.hidGatudo.value;
//		apstrChkDate = frmSearch.hidSysYear.value + "/" + frmSearch.hidGatudo.value;


		//システム日付以降はエラー
		if (apstrChkDate < frmSearch.TaisyoTo_Year.value + "/" + frmSearch.TaisyoTo_Month.value) {
			alert("今月度以降は入力できません");
			return false;
		}
		
		break;
		
	//日	
	case "3":

		//対象年月日(From,To)妥当チェック
		<% csChkDate "frmSearch.TaisyoFrom_Year", "frmSearch.TaisyoFrom_Month", "frmSearch.TaisyoFrom_Day" %>
		<% csChkDate "frmSearch.TaisyoTo_Year", "frmSearch.TaisyoTo_Month", "frmSearch.TaisyoTo_Day" %>
				     
		//対象年月日(From,To)大小比較チェック
		<% csDatecompare "frmSearch.TaisyoFrom_Year", "frmSearch.TaisyoFrom_Month", "frmSearch.TaisyoFrom_Day", _
						 "frmSearch.TaisyoTo_Year","frmSearch.TaisyoTo_Month","frmSearch.TaisyoTo_Day" %>
		
		

		
		//システム日付以降はエラー
		if (afSysDateCompare(document.frmSearch.TaisyoTo_Year,document.frmSearch.TaisyoTo_Month,document.frmSearch.TaisyoTo_Day)==false){return false};

		break;	
	}
}

//システム日付大小比較チェック
function afSysDateCompare(xYear,xMonth,xDay)
{
	var xSysYear = document.frmSearch.hidSysYear.value;
	var xSysMonth = document.frmSearch.hidSysMonth.value;
	var xSysDay = document.frmSearch.hidSysDay.value;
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
	
	//対象月TOのフォーマット
	xTaisyoTo = xYear.value;
	if (xMonth.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xMonth.value;
	}else{
		xTaisyoTo = xTaisyoTo + xMonth.value;
	}
	
	//対象日TOのフォーマット
	if (xDay.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xDay.value;
	}else{
		xTaisyoTo = xTaisyoTo + xDay.value;
	}


	//大小比較
	if (eval(xTaisyoTo) > eval(xSysDate)){
		alert("今日の日付以降は入力できません");
		return false;
	}
	return true;
}

//hidJokenFlgの再設定
function asjSethidJokenFlg(){
	
	if (document.frmSearch.rdoJyoken[0].checked==true){document.frmSearch.hidJokenFlg.value=1}
	if (document.frmSearch.rdoJyoken[1].checked==true){document.frmSearch.hidJokenFlg.value=2}
	if (document.frmSearch.rdoJyoken[2].checked==true){document.frmSearch.hidJokenFlg.value=3}
}

var subWin
//ｻﾌﾞｳｨﾝﾄﾞｳのｸﾛｰｽﾞ
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}

-->
</script>
</head>

<%
	
'◆ 変数宣言 ◆
Dim aglngKigyoCd			'引継企業CD
Dim aglngTenpoCd			'引継店舗CD
	
Dim agstrSysDate			'システム日付
Dim agstrDefYear			'システム日付-xTemp日(年)
Dim agstrDefMonth			'システム日付-xTemp日(月)
Dim agstrDefDay				'システム日付-xTemp日(日)
	
Dim agstrKessanM			'決算月
Dim agstrKessanD			'決算日
Dim agintNendoFlg			'年度ﾌﾗｸﾞ
Dim agintGetudoFlg			'月度ﾌﾗｸﾞ
Dim agintKbn				'店舗区分【0：店舗 1：本部】
	
Dim agstrTenpoData()		'店舗検索結果データ
Dim aglngTenpoTotalData		'店舗検索データ総数
Dim agstrResultFlg			'検索結果フラグ
Dim agstrAllTenpoCD			'全店舗CD格納変数
	
Dim agintIndex				'ループカウンタ
Dim agintError				'エラー処理コード

Dim agstrTNendo					'当年度
Dim agstrTGetsudo				'当月度
Dim agstrNendoS_Month			'初期表示範囲開始日(月)
Dim agstrNendoE_Month			'初期表示範囲終了日(月)
Dim agstrNendoS_Day				'初期表示範囲開始日(日)
Dim agstrNendoE_Day				'初期表示範囲終了日(日)

'*********************************** add-start Rev 9.9.25 By 鈴木 閉店店舗対応
Dim agstrDateG_F				'対象期間月度FROM
Dim agstrDateG_T				'対象期間月度TO
'*********************************** add-end   Rev 9.9.25 By 鈴木

	Call csGetCookie
	Call csSetCookie
	
'*********************************** add-start Rev 9.9.25 By 鈴木 店舗検索ウィンドウ追加
	Call csOpenTenpoSubWinS_multiChk()
'*********************************** add-end   Rev 9.9.25 By 鈴木
	
	'メイン
	call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/02 Ver 001 版数を001とする  by 田中
'*  更新履歴　: 2005/02/23 Ver 002 FC対応版統合  by toho大森
'*  更新履歴　: 2009/09/25 Ver 003 店舗検索ウィンドウ追加 by 鈴木
'*  更新履歴  : 2010/02/08 Rev 10.2.08  ｻﾞｰ、SVR対応、帳票SVF化対応 by 大庭
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ログイン情報から企業CDを変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")	
	
	'システム日付を取得(yyyy/mm/dd)
	agstrSysDate = Left(cfSetDatetime(),10)
	
	'M_店舗より店舗区分を取得【0：店舗 1：本部】
	if afGet_Kbn() = false then exit sub
	
	'M_企業より決算日を取得
	if afGet_Kessan() = false then exit sub
	
	'M_店舗を検索し、データを配列に格納
	if afGet_TenpoM() = false then exit sub
	
	'日付HTMLセット
	call asMakeMonth()
	
	
	'HTML文作成
	%>
	<center>
	<body onload="asjSetValue();afInnerHTML(3);frmSearch.hidJokenFlg.value = 3;"
	      onunload="asWindowClose();">
	<table>
	<tr><td align="center">
	
	<form action="crw.asp" method="post" name="frmSearch" target="fraPreview" onsubmit="return false">
		<p>
		<table width="370px" border="1" cellspacing="1" cellpadding="2" 
			bordercolor		="<% = SELL_TABLE_BORDERCOLOR %>" 
			bordercolordark	="<% = SELL_TABLE_BORDERCOLORDARK %>" 
			bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
<%
''Response.Write "[" & Session("PROCID") & "]"
%>
			<!--検索条件-->
			<tr>
				<td nowrap width="60px" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2">
					<font color="white">検索条件</font>
				</td>
				<td width="210px" bgcolor="<% = SELL_TABLE_FIELD %>">
					<input type="radio" value="1" name="rdoJyoken" onclick="afInnerHTML(1);frmSearch.hidJokenFlg.value = 1;">年度
					<input type="radio" value="2" name="rdoJyoken" onclick="afInnerHTML(2);frmSearch.hidJokenFlg.value = 2;">月度
					<input type="radio" value="3" name="rdoJyoken" onclick="afInnerHTML(3);frmSearch.hidJokenFlg.value = 3;" checked>日
				</td>
				
				<!--リセットボタン-->
				<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
					<input type="button" value="入力リセット" style="WIDTH:90px" id="reset1" name="btnReset" 
					       onclick="asWindowClose();reset();asjSetValue();afInnerHTML(3);">
				</td>
			</tr>
			<!--表示金額　add Rev 11.2.8-->
			<tr>
				<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2" align="left">
					<input type="radio" value="0" name="rdoUriageKbn" checked>純売上
					<input type="radio" value="1" name="rdoUriageKbn">総売上
				</td>
			</tr>

			<!--対象期間-->
			<tr>
				<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
					<font color="white">対象期間</font>
				</td>

				<td noWrap HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3" id="idTaisyo"></td>
			</tr>

			<!-- 明細表示 -->
			<tr>
				<td width="60px" bgcolor="<%= SELL_TABLE_TITLE %>" nowrap>
					<font color="white">明細表示</font>
				</td>
				<td nowrap height="20px" bgcolor="<%= SELL_TABLE_FIELD %>" colspan="3">
					<input type="radio" name="rdoMeisaiHyouji" value="1" checked>チケット優先
					<input type="radio" name="rdoMeisaiHyouji" value="2">クレジット優先
				</td>
			</tr>

			<!--店舗名-->
			<%if cint(agintKbn) = 1 then%>
			<tr>
				<td nowrap width="60px" bgcolor="<% = SELL_TABLE_TITLE %>">
					<font color="white">店舗名</font>
				</td>
				<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
					<select size="3" id="TenpoCdList" name="selTenpoList" style="WIDTH:100%" align="left" multiple>
					
						<%'店舗区分が「本部」の場合のみ「選択無し」を追加%>
							<option value="NOSELECT" selected>選択なし</option>
							<%
								agintIndex = 0
						
								Do until agintIndex > ubound(agstrTenpoData,2)
							%>
								<%' = Right("0000" & agstrTenpoData(0,agintIndex),4) %>
								<option value="<% = agstrTenpoData(0,agintIndex) %>"><% = agstrTenpoData(1,agintIndex) %></option>
							<%
								agintIndex = agintIndex + 1
						
								loop
							
							%>
							
						
					</select>
					
				</td>
<%'*********************************** add-start Ver 003 By 鈴木 店舗検索ウィンドウ追加%>
				<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
					<input type="button" value="店舗検索" style="WIDTH:100%" name="btnSearchTenpo" 
					       onclick="csOpenTenpoSubWinS_multiChk('frmSearch.selTenpoList',<%=aglngKigyoCd%>,'<%=agstrDateG_F%>',0,<%=right(trim(SESSION("PROCID")),1)%>,'',undefined,12)">
				</td>
<%'*********************************** add-end   Ver 003 By 鈴木%>
			</tr>
			<%else%>
				<%' = aglngTenpoCd %>
				<input type="hidden" name="selTenpoList" 
				value="<% = RIGHT("0000000" & aglngKigyoCd,8) & RIGHT("000" & aglngTenpoCd,4) %>">
			<%end if%>	
			
		</table>
			
		<!--★プレビュー画面へ★-->
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidTenpoTotalData" value="<% = aglngTenpoTotalData %>">
		<input type="hidden" name="hidTenpoData" value="<% = agstrAllTenpoCD %>">
		<input type="hidden" name="hidSysYear" value="<% = DatePart("yyyy",now) %>">
		<input type="hidden" name="hidSysMonth" value="<% = right("00" & DatePart("m",now),2) %>">
		<input type="hidden" name="hidSysDay" value="<% = DatePart("d",now) %>">
		<input type="hidden" name="hidKessanM" value="<% = right("00" & agstrKessanM,2) %>">
		<input type="hidden" name="hidKessanD" value="<% = right("00" & agstrKessanD,2) %>">
		<input type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
		<input type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
		<input type="hidden" name="hidJokenFlg" value="">
		<input type="hidden" name="hidNendo" value="<% = agstrTNendo %>">
		<input type="hidden" name="hidNendoTrue" value="<%= left(agstrTGetsudo, 4) %>">
		<input type="hidden" name="hidGatudo" value="<% = right(agstrTGetsudo,2) %>">
				
	</form>
	
    </td></tr>
    </table>
    </body>
    </center>
    </html>

	<%
end sub
%>

<%
function afGet_Kessan()
'************************************************************************
'*  関数名　　: function afGet_Kessan() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　: 
'*  更新履歴　: 2001/08/02 Ver 001 版数を001とする  by 田中
'*          　: 2009/09/25 Ver 002 閉店店舗対応 by 鈴木
'************************************************************************
	Dim aplngTotalData				'検索データ総数
	Dim apstrTblData()				'検索結果データ
	Dim xTemp	
	Dim xCol
	
	afGet_Kessan = False

On Error Resume Next

	'M_企業より決算月・決算日を取得
	'SQL文
	xStr = "Select 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付"
	xStr = xStr & " From M_企業 LEFT JOIN M_企業修正 "
	xStr = xStr & " ON M_企業.企業CD=M_企業修正.企業CD "
	xStr = xStr & " Where M_企業.企業CD=" & aglngKigyoCd & "" 
	
	'検索データの取得
	select case cfMkArraySearchData(xStr,aplngTotalData,apstrTblData,true)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	'データ無し処理
		agintError = 0
		call asErrorHTML()
		exit function
	case SQL_NG
	'Dbエラー時処理
		Call csOutputLogTxt(Err.Number, "afGet_Kessan(): " & Err.Description & " : " & xStr, "Error", SESSION("PROCID"))
		agintError = 99
		call asErrorHTML()
		exit function
	end select

	'決算日を求める
	agstrKessanM = right("00" & apstrTblData(0,0),2)	'決算月
	agstrKessanD = right("00" & apstrTblData(1,0),2)	'決算日
	agintNendoFlg = cint(apstrTblData(2,0))		'年度ﾌﾗｸﾞ
	agintGetudoFlg = cint(apstrTblData(3,0))	'月度ﾌﾗｸﾞ

	'月度を検索
	call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,agstrTGetsudo)
	'年度を検索
	agstrTNendo = cfGetTaisyoNendo(agstrTGetsudo,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	
	'初期表示日付を算出
	if agintKbn = "1" then
		xCol = 4
	else
		xCol = 5
	end if
	
	if apstrTblData(xCol,0)="" or isNull(apstrTblData(xCol,0)) then
		xTemp = 0
	else
		xTemp = apstrTblData(xCol,0)
	end if
	agstrDefDay = Format(DateAdd("d",-1*cint(xTemp),agstrSysDate),"yyyy/mm/dd")
	'初期表示月度を検索
	call csGetGetudo(agstrDefDay,agstrKessanD,agintGetudoFlg,agstrDefMonth)
	'初期表示年度を検索
	agstrDefYear = cfGetTaisyoNendo(agstrDefMonth,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	
'*********************************** add-start Ver002 By 鈴木 閉店店舗対応
	Call csGetGetudoDate(agstrDefMonth, agstrKessanD, agintGetudoFlg, agstrDateG_F, agstrDateG_T)
'*********************************** add-end   Ver002 By 鈴木
	
	afGet_Kessan = true
	
end function
%>

<%
function afGet_Kbn()
'************************************************************************
'*  関数名　　: function afGet_Kbn() 
'*  版数　　　: 001
'*  機能概要　: 店舗区分取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2001/08/02 Ver 001 版数を001とする  by 田中
'************************************************************************

	afGet_Kbn = false
	
	'M_店舗より店舗区分を取得
	if right(trim(SESSION("PROCID")),1)="0" then
		'SQL文	
		xStr = "Select 店舗区分 From M_店舗 Where 企業CD=" & aglngKigyoCd & " And 店舗CD=" & aglngTenpoCd & ""
	
		'検索データの取得
		agstrResultFlg = cfGetSearchData(xStr,agintKbn,True)
				 
		select case agstrResultFlg
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			agintError = 1
			call asErrorHTML()
			exit function
		case SQL_NG
		'Dbエラー時処理
			Call csOutputLogTxt(Err.Number, "afGet_Kbn(): " & Err.Description & " : " & xStr, "Error", SESSION("PROCID"))
			agintError = 99
			call asErrorHTML()
			exit function
		end select	
	else
		agintKbn=1
	
	end if
	
	afGet_Kbn = true
	
end function
%>
 
<%
function afGet_TenpoM()
'************************************************************************
'*  関数名　　    : Sub asGet_TenpoM() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件の店舗データ取得
'*  引数　　　    : 無し
'*  戻り値　　    : True : 成功  False : 失敗
'*  備考　　　    : 
'*  更新履歴　    : 2001/08/02 Ver 001 版数を001とする  by 田中
'*          　    : 2005/02/23 Ver 002 FC対応版統合  by toho大森
'*          　    : 2009/09/25 Ver 003 閉店店舗対応 by 鈴木
'*  　　　　      : 2010/02/08 Rev 10.2.08  ｻﾞｰ、SVR対応、帳票SVF化対応 by 大庭
'************************************************************************
	Dim aplngIndex				'ループカウンタ
	
	'戻り値セット
	afGet_TenpoM = false
	
	
	'M_店舗検索
	'SQL文作成
		if right(trim(SESSION("PROCID")),1)="0" then
	'*********************************** upd-start Ver002 By 鈴木 閉店店舗対応
		xStr = ""
		xStr = xStr & "SELECT RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
		xStr = xStr & "     , 店舗名称"
		xStr = xStr & "  FROM M_店舗"
		xStr = xStr & "  LEFT JOIN"
		xStr = xStr & "       M_店舗詳細"
		xStr = xStr & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
		xStr = xStr & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xStr = xStr & "  LEFT JOIN"
		xStr = xStr & "       M_企業修正"
		xStr = xStr & "    ON M_店舗.企業CD = M_企業修正.企業CD"
		xStr = xStr & " WHERE M_店舗.企業CD = " & aglngKigyoCd
		xStr = xStr & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99'"
		xStr = xStr & "             THEN Convert(Varchar, DateAdd(Month, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付), 111)"
		xStr = xStr & "             ELSE '9999/99/99' END) >= '" & agstrDateG_F & "'"
		xStr = xStr & "   AND M_店舗.企業CD = " & aglngKigyoCd
		xStr = xStr & "   AND 店舗区分 = 0"
		If CInt(agintKbn) <> 1 Then
			xStr = xStr & " AND M_店舗.店舗CD=" & aglngTenpoCd
		End If
		xStr = xStr & " ORDER BY M_店舗.店舗CD" 	
	'	'店舗区分が「1:本部」の場合 ⇒ 全店舗表示
	'	if cint(agintKbn) = 1 then
	'		xStr = "SELECT RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4), "
	'		xStr = xStr & "店舗名称 FROM M_店舗 "
	'		xStr = xStr & "WHERE 企業CD=" & aglngKigyoCd & " AND 店舗区分=0 "
	'		xStr = xStr & "ORDER BY 店舗CD"
	'		
	'	'店舗区分が「0:店舗」の場合 ⇒ 自店舗のみ表示
	'	else
	'		xStr = "SELECT RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4), "
	'		xStr = xStr & "店舗名称 FROM M_店舗 "
	'		xStr = xStr & "WHERE 企業CD=" & aglngKigyoCd & " "
	'		xStr = xStr & "AND   店舗CD=" & aglngTenpoCd & " AND 店舗区分=0 "
	'	end if
	'*********************************** upd-end   Ver002 By 鈴木

		'検索データの取得
		agstrResultFlg = cfMkArraySearchData(xStr,aglngTenpoTotalData,agstrTenpoData,True)

		select case agstrResultFlg
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			agintError = 1
			call asErrorHTML()
			exit function
		case SQL_NG
		'Dbエラー時処理
			Call csOutputLogTxt(Err.Number, "afGet_TenpoM(): " & Err.Description & " : " & xStr, "Error", SESSION("PROCID"))
			agintError = 99
			call asErrorHTML()
			exit function
		end select
	else	
	

		'店舗配列取得
		Select Case cfGetTenpoSVR(aglngKigyoCd, SESSION("LogonID"), agstrDateG_F, 0, aglngTenpoTotalData, agstrTenpoData, True)
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			agintError = 1
			call asErrorHTML()
			exit function
		case SQL_NG
		'Dbエラー時処理
			Call csOutputLogTxt(Err.Number, "afGet_TenpoM(): " & Err.Description & " : " & xStr, "Error", SESSION("PROCID"))
			agintError = 99
			call asErrorHTML()
			exit function
		End Select
	end if
	
	'「選択なし」対応のため、全店舗分の店舗CDを変数に格納
	agstrAllTenpoCD = ""
	for aplngIndex = 0 to ubound(agstrTenpoData,2)
		agstrAllTenpoCD = agstrAllTenpoCD & agstrTenpoData(0,aplngIndex)
	next

	'◆ 戻り値セット ◆
	afGet_TenpoM = true
	
end function
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/02 Ver 001 版数を001とする  by 田中
'************************************************************************

	'HTML作成	
%>
	<script language="JavaScript">
	<!--
	function afDATA_NONE_HTML()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body onload="afDATA_NONE_HTML();">
	</body>
	</html>
<%	
end sub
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
'*  更新履歴　: 2001/08/16 Ver 001 版数を001とする  by 林田
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--
function afInnerHTML(apFlg)
{
//apFlg=1･･･年
//apFlg=2･･･月
//apFlg=3･･･日
var apstrHTML;
var apOnclick;
	//対象日FROM
	if (apFlg==3) {
		apOnclick="onclick='afGetYoubiFrom();afGetYoubiTo();'";
	}
	apstrHTML = "<select size='1' name='TaisyoFrom_Year' style='HEIGHT: 20px; WIDTH: 55px' " + apOnclick + ">";
	if (apFlg==1){
		<% for apintIdx = cint(agstrTNendo) - URIAGE_YEARRANGE to cint(agstrTNendo) %>
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next %>	
		apstrHTML = apstrHTML + "</select>&nbsp;年度";
	}else{
		if (apFlg==2){
		<%	for apintIdx = cint(left(agstrTGetsudo,4)) - URIAGE_YEARRANGE to cint(left(agstrTGetsudo,4)) %>
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next %>	
		
		apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
		apstrHTML = apstrHTML + "<select name='TaisyoFrom_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
		<%	for apintIdx = 1 to 12 %>
			apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
		<%	next %>			
			apstrHTML = apstrHTML + "</select>&nbsp;月度";
		}else{
			<%	for apintIdx = cint(left(agstrSysDate,4)) - URIAGE_YEARRANGE to cint(left(agstrSysDate,4)) %>
				apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
			<%	next %>	
		
			apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
			apstrHTML = apstrHTML + "<select name='TaisyoFrom_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
			<%	for apintIdx = 1 to 12 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
			<%	next %>
				apstrHTML = apstrHTML + "</select>&nbsp;月&nbsp;";
				apstrHTML = apstrHTML + "<select name='TaisyoFrom_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
			<%	for apintIdx = 1 to 31 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
			<%	next %>
				apstrHTML = apstrHTML + "</select>&nbsp;日&nbsp;<font id='YoubiFrom'></font>";
		}
	}

	apstrHTML = apstrHTML + "&nbsp;～　<br>";
	
	//対象日TO
	apstrHTML = apstrHTML + "<select size='1' name='TaisyoTo_Year' style='HEIGHT: 20px; WIDTH: 55px' " + apOnclick + ">";

	if (apFlg==1){
		<%	for apintIdx = cint(agstrTNendo) - URIAGE_YEARRANGE to cint(agstrTNendo) %>
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next %>	
		apstrHTML = apstrHTML + "</select>&nbsp;年度";
	}else{
		if (apFlg==2){
		<%	for apintIdx = cint(left(agstrTGetsudo,4)) - URIAGE_YEARRANGE to cint(left(agstrTGetsudo,4)) %>
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next %>	
		apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";

		apstrHTML = apstrHTML + "<select name='TaisyoTo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
		<%	for apintIdx = 1 to 12 %>
			apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
		<%	next %>
			apstrHTML = apstrHTML + "</select>&nbsp;月度";
		}else{
			<%	for apintIdx = cint(left(agstrSysDate,4)) - URIAGE_YEARRANGE to cint(left(agstrSysDate,4)) %>
				apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
			<%	next %>	
			apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
			apstrHTML = apstrHTML + "<select name='TaisyoTo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
			<%	for apintIdx = 1 to 12 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
			<%	next %>
				apstrHTML = apstrHTML + "</select>&nbsp;月&nbsp;";
				apstrHTML = apstrHTML + "<select name='TaisyoTo_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
			<%	for apintIdx = 1 to 31 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
			<%	next %>
				apstrHTML = apstrHTML + "</select>&nbsp;日&nbsp;<font id='YoubiTo'></font>";
		}
	}

	idTaisyo.innerHTML=apstrHTML;
	
	if (apFlg==1){
		frmSearch.TaisyoFrom_Year.value=<% = left(agstrDefYear,4) %>;
		frmSearch.TaisyoTo_Year.value=<% = left(agstrDefYear,4) %>;
	}else{
		if (apFlg==2){
			frmSearch.TaisyoFrom_Year.value="<% = left(agstrDefMonth,4) %>";
			frmSearch.TaisyoFrom_Month.value="<% = right(agstrDefMonth,2) %>";
			frmSearch.TaisyoTo_Year.value="<% = left(agstrDefMonth,4) %>";
			frmSearch.TaisyoTo_Month.value="<% = right(agstrDefMonth,2) %>";
		}else{
			frmSearch.TaisyoFrom_Year.value=<% = left(agstrDefDay,4) %>;
			frmSearch.TaisyoFrom_Month.value="<% = mid(agstrDefDay,6,2) %>";
			frmSearch.TaisyoFrom_Day.value="<% = right(agstrDefDay,2) %>";
			frmSearch.TaisyoTo_Year.value=<% = left(agstrDefDay,4) %>;
			frmSearch.TaisyoTo_Month.value="<% = mid(agstrDefDay,6,2) %>";
			frmSearch.TaisyoTo_Day.value="<% = right(agstrDefDay,2) %>";
			afGetYoubiFrom();
			afGetYoubiTo();
		}
	}
}

function asjSetValue() {
	var apValue;

	// 明細表示のCookie保存値を取得
	apValue = csGetCookie("DefaultMeisaiHyouji");
	if(apValue == "") {
		apValue = 1;
	}

	frmSearch.rdoMeisaiHyouji[0].checked = false;
	frmSearch.rdoMeisaiHyouji[1].checked = false;
	if(apValue == 2) {
		// クレジット優先が選択されていた場合
		frmSearch.rdoMeisaiHyouji[1].checked = true;
	} else {
		// チケット優先が選択されていた場合
		frmSearch.rdoMeisaiHyouji[0].checked = true;
	}
	
	// 表示金額のCookie保存値を取得
	apValue = csGetCookie("DefaultHyoujiUriage");
	if(apValue == "") {
		apValue = 0;
	}
	if(apValue == 1) {
		// 総売上が選択されていた場合
		frmSearch.rdoUriageKbn[0].checked = false;
		frmSearch.rdoUriageKbn[1].checked = true;
	} else {
		// 純売上が選択されていた場合
		frmSearch.rdoUriageKbn[0].checked = true;
		frmSearch.rdoUriageKbn[1].checked = false;
	}
}

//クッキー保存
function asjSetCookie()
{
	var apValue;
	
	//明細表示のｸｯｷｰ保存
	if(frmSearch.rdoMeisaiHyouji[0].checked == true) {
		apValue = 1;
	} else {
		apValue = 2;
	}
	csSetCookie("DefaultMeisaiHyouji", apValue);
	
	//表示金額のｸｯｷｰ保存
	if(frmSearch.rdoUriageKbn[0].checked == true) {
		apValue = 0;
	} else {
		apValue = 1;
	}
	csSetCookie("DefaultHyoujiUriage", apValue);
}

//-->
</script>
<%
end sub
%>
