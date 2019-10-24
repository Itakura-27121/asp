<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : kensaku.asp
'*  版数            : 001
'*  機能概要        : 検索部表示
'*  備考            :
'*  更新履歴        : 2004/05/20 Ver 001 版数を001とする  by 山村
'*                  : 2006/06/05 Ver 6.6.16 検索条件の「業態別」「地区別」に「店舗別」追加
'*                                          検索条件に「店舗順、金額順、客数順、客単価順」追加 by T.Yoshimura
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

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

//対象期間チェック
function afTaisyoChk()
{
	switch (frmSearch.hidJokenFlg.value){
	//年
	case "1":	
		//対象年(From,To)大小比較チェック
		if (frmSearch.TaisyoFrom_Year.value > frmSearch.TaisyoTo_Year.value){
			alert("範囲指定が誤っています");
			return false;
		}
		break;
	//月	
	case "2":
		if (frmSearch.TaisyoFrom_Year.value + "/" + frmSearch.TaisyoFrom_Month.value > frmSearch.TaisyoTo_Year.value + "/" + frmSearch.TaisyoTo_Month.value) {
			alert("範囲指定が誤っています");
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
		break;	
	}
	
	//店舗選択ﾁｪｯｸ
	if (frmSearch.selTenpoList.value==''){
		alert("店舗を選択してください")
		return false;}
	
	return true;
}

//-->
</script>
</head>

<%
	
'◆ 変数宣言 ◆
Dim apFcOwnerKigyoCd		'FCｵｰﾅｰ企業CD(ﾛｸﾞｲﾝ企業)
	
Dim apstrSysDate			'システム日付
Dim apstrDefYear			'システム日付-xTemp日(年)
Dim apstrDefMonth			'システム日付-xTemp日(月)
Dim apstrDefDay				'システム日付-xTemp日(日)
	
Dim apstrKessanM			'決算月
Dim apstrKessanD			'決算日
Dim agintNendoFlg			'年度ﾌﾗｸﾞ
Dim agintGetudoFlg			'月度ﾌﾗｸﾞ
	
Dim apstrKigyoData()		'企業検索結果データ
Dim aglngKigyoCnt			'企業検索データ総数
Dim apstrKigyoResult		'検索結果フラグ
Dim apstrTenpoData()		'店舗検索結果データ
Dim aglngTenpoCnt			'店舗検索データ総数
Dim apstrTenpoResult		'検索結果フラグ


Dim apstrNendoS_Month		'初期表示範囲開始日(月)
Dim apstrNendoE_Month		'初期表示範囲終了日(月)
Dim apstrNendoS_Day			'初期表示範囲開始日(日)
Dim apstrNendoE_Day			'初期表示範囲終了日(日)

	'メイン
	call asMain

Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/05/18 Ver 001 版数を001とする  by 山村
'************************************************************************

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	'ログイン情報から企業CDを変数に格納
	apFcOwnerKigyoCd = Session("wk_ComCD")
	'システム日付を取得(yyyy/mm/dd)
	apstrSysDate = Left(cfSetDatetime(),10)
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if

	'FC企業ﾏｽﾀの取得
	if Not(afGetKigyoM) then
		call cfCloseDatabase
		exit sub
	end if
	
	'M_店舗を検索し、データを配列に格納
	if Not(afGetTenpoM) then
		call cfCloseDatabase
		exit sub
	end if
	
	'日付HTMLセット
	call asMakeHTML()

end sub
%>
	
<%
Sub asMakeHTML()
'************************************************************************
'*  関数名      : asMakeHTML()
'*  版数        : 001
'*  機能概要    : HTML作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/05/18 Ver 001 版数を001とする  by 山村
'*              : 2006/06/05 Ver 6.6.16 検索条件の「業態別」「地区別」に「店舗別」追加
'*                                      検索条件に「店舗順、金額順、客数順、客単価順」追加 by T.Yoshimura
'************************************************************************

	'日付HTMLセット
	call asMakeMonth()

	cgstrSecondValueNm	= "valTenpo"								'仕入先リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'仕入先リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'仕入先リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apstrKigyoData,cgintFirst)						'配列セット(企業)
	call csMoveArray(apstrTenpoData,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(apstrTenpoResult,aglngKigyoCnt,0,0,1,2)	'Java配列セット

	call csChgSecondListValue

	'HTML文作成
%>
<body onload="afInnerHTML(3);frmSearch.hidJokenFlg.value = 3;
      csChgSecondListValue(frmSearch.selTenpoList,0,null,false,true,valTenpo,txtTenpo,cntTenpo)">

<% '2006/06/05 Ver 6.6.16 by T.Yoshimura----BEGIN
'	<table>
'	<tr valign="center"><td align="center">
'2006/06/05 Ver 6.6.16 by T.Yoshimura----END %>
	<form action="crw.asp" method="post" name="frmSearch" target="fraPreview" onsubmit="return false">
		<table width="410px" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<!--検索条件-->
		<tr height="21px">
<% '2006/06/05 Ver 6.6.16 by T.Yoshimura----MODIFY rowspan="2" => rowspan="3" %>
			<td WIDTH="90px" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="3" nowrap>
				<font color="white">検索条件<br>()内は前年対比</font></td>
			<td width="200px" bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="radio" value="1" name="rdoSort" checked>業態別
				<input type="radio" value="2" name="rdoSort">地区別
<% '2006/06/05 Ver 6.6.16 by T.Yoshimura----BEGIN %>
				<input type="radio" value="3" name="rdoSort">店舗別
<% '2006/06/05 Ver 6.6.16 by T.Yoshimura----END %>
			</td>
			<!--リセットボタン-->
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="button" value="入力リセット" style="WIDTH: 100%" id="reset1" name="btnReset" 
				onclick="reset();afInnerHTML(3);csChgSecondListValue(frmSearch.selTenpoList,0,null,false,true,valTenpo,txtTenpo,cntTenpo);"></td></tr>
		<tr height="21px">
			<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
				<input type="radio" value="1" name="rdoJyoken" onclick="afInnerHTML(1);frmSearch.hidJokenFlg.value = 1;">年度
				<input type="radio" value="2" name="rdoJyoken" onclick="afInnerHTML(2);frmSearch.hidJokenFlg.value = 2;">月度
				<input type="radio" value="3" name="rdoJyoken" onclick="afInnerHTML(3);frmSearch.hidJokenFlg.value = 3;" checked>日(同日)	
				<input type="radio" value="4" name="rdoJyoken" onclick="afInnerHTML(4);frmSearch.hidJokenFlg.value = 4;">日(同曜日)</td></tr>		
<% '2006/06/05 Ver 6.6.16 by T.Yoshimura----BEGIN %>
		<tr>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
				<input type="radio" value="1" name="rdoSequence" checked>店舗順
				<input type="radio" value="2" name="rdoSequence">金額順
				<input type="radio" value="3" name="rdoSequence">客数順
				<input type="radio" value="4" name="rdoSequence">客単価順
			</td>
	    </tr>
<% '2006/06/05 Ver 6.6.16 by T.Yoshimura----END %>
		<!--対象期間-->
		<tr height="21px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">対象期間</font></td>
			<td noWrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2" id="idTaisyo"></td></tr>
		<!--企業名-->
		<tr height="21px">
			<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">企業名(R)</font></td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
				<select size="1" id="KigyoCdList" name="selKigyoList" style="WIDTH:100%" align="left" onchange="csChgSecondListValue(frmSearch.selTenpoList,this.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo)">
<%
			call csMakeList(apstrKigyoData,0,1,null,false,aglngKigyoCnt)
%>	
				</select></td></tr>
		<tr>
			<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">店舗名</font></td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
				<select size="3" id="TenpoCdList" name="selTenpoList" style="WIDTH:100%" align="left" multiple>
				</select></td></tr>
		<tr height="21px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">累計表示</font></td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<input type="radio" value="1" name="rdoRuikei" checked>有
			<input type="radio" value="0" name="rdoRuikei">無&nbsp;※年度表示では累計表示はありません</td></tr>
		<tr height="21px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">既存店合計</font></td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<input type="radio" value="0" name="rdoKizon" checked>不要
			<input type="radio" value="1" name="rdoKizon">店舗単位除外
			<input type="radio" value="2" name="rdoKizon">日付単位除外</td></tr>
		</table>
			
		<!--★プレビュー画面へ★-->
		<input type="hidden" name="hidSysYear" value="<% = DatePart("yyyy",now) %>">
		<input type="hidden" name="hidSysMonth" value="<% = right("00" & DatePart("m",now),2) %>">
		<input type="hidden" name="hidSysDay" value="<% = DatePart("d",now) %>">
		<input type="hidden" name="hidJokenFlg">
				
	</form>
	
<% '2006/06/05 Ver 6.6.16 by T.Yoshimura----BEGIN
'    </td></tr>
'    </table>
'2006/06/05 Ver 6.6.16 by T.Yoshimura----END %>
    
</body>
</html>

	<%
end sub
%>

<%
function afGetKigyoM()
'************************************************************************
'*  関数名      : afGetKigyoM()
'*  版数        : 001
'*  機能概要    : 検索条件の企業データ取得
'*  引数        : 無し
'*  戻り値      : True : 成功  False : 失敗
'*  備考        : 
'*  更新履歴    : 2004/05/18 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql 
	
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
	xSql = "SELECT 0,'選択なし',決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,0 FROM M_企業 WHERE 企業CD=" & apFcOwnerKigyoCd
	xSql = xSql & " UNION SELECT M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付 FROM M_企業"
	xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & ") FC_店舗"
	xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD"
	xSql = xSql & " LEFT JOIN M_企業修正" 
	xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD" 
	xSql = xSql & " ORDER BY 1" 

	'検索データの取得
	apstrKigyoResult = cfMkArraySearchData(xSql,aglngKigyoCnt,apstrKigyoData,false)		
	select case apstrKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(10)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit function
	case SQL_SUCCESS
		if aglngKigyoCnt<2 then
			call asErrorHTML(10)
			exit function
		end if	
	end select

	'決算日を求める
	apstrKessanM = cfZeroFmt(apstrKigyoData(2,1),2)	'決算月
	apstrKessanD = cfZeroFmt(apstrKigyoData(3,1),2)	'決算日
	agintNendoFlg = cint(apstrKigyoData(4,1))		'年度ﾌﾗｸﾞ
	agintGetudoFlg = cint(apstrKigyoData(5,1))		'月度ﾌﾗｸﾞ

	if apstrKigyoData(6,1)="" or isNull(apstrKigyoData(6,1)) then
		apstrKigyoData(6,1) = 0
	end if
	apstrDefDay = Format(DateAdd("d",-1*cint(apstrKigyoData(6,1)),apstrSysDate),"yyyy/mm/dd")
	'初期表示月度を検索
	call csGetGetudo(apstrDefDay,apstrKessanD,agintGetudoFlg,apstrDefMonth)
	'初期表示年度を検索
	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth,apstrKessanM,apstrKessanD,agintNendoFlg,agintGetudoFlg)
	
	afGetKigyoM = true	'戻値セット
	
end function
%>


<%
function afGetTenpoM()
'************************************************************************
'*  関数名      : afGetTenpoM()
'*  版数        : 001
'*  機能概要    : 検索条件の店舗データ取得
'*  引数        : 無し
'*  戻り値      : True : 成功  False : 失敗
'*  備考        : 
'*  更新履歴    : 2004/05/18 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql	
	
	afGetTenpoM = false		'戻り値初期化
	
	'SQL文作成
	xSql = " SELECT 0,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)"
	xSql = xSql & ",店舗名称 FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
	xSql = xSql & " UNION SELECT 企業CD,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)"
	xSql = xSql & ",店舗名称 FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
	xSql = xSql & " ORDER BY 1,2"

	'検索データの取得
	apstrTenpoResult = cfMkArraySearchData(xSql,aglngTenpoCnt,apstrTenpoData,false)		
	select case apstrTenpoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(10)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit function
	end select
	
	afGetTenpoM = true		'戻り値セット
	
end function
%>

<%
Sub asErrorHTML(pErrCd)
'************************************************************************
'*  関数名      : asErrorHTML()
'*  版数        : 001
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/05/18 Ver 001 版数を001とする  by 山村
'************************************************************************

	'HTML作成	
%>
<script language="JavaScript">
<!--
function ajSetHTML()
{
	top.location.href = "error.asp?errorCd=<% = pErrCd %>";
}
//-->
</script>

<body onload="ajSetHTML();"></body>

</html>

<%	
end sub
%>

<%
Sub asMakeMonth()
'************************************************************************
'*  関数名      : asMakeMonth()
'*  版数        : 001
'*  機能概要    : 日付HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/05/18 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx
%>
<script Language="JavaScript">
<!--
function afInnerHTML(apFlg)
{
//apFlg=1･･･年
//apFlg=2･･･月
//apFlg=3･･･日
var xjHTML;
var xjOnChange;

	//対象日FROM
	if (apFlg==3 || apFlg==4){xjOnChange="onchange='afGetYoubiFrom();afGetYoubiTo();'";}
		
	xjHTML = "<select size='1' name='TaisyoFrom_Year' style='HEIGHT: 20px; WIDTH: 55px' " + xjOnChange + ">";
	if (apFlg==1){
<%		for xIdx = cint(apstrDefYear) - URIAGE_YEARRANGE to cint(apstrDefYear) %>
			xjHTML = xjHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
<%		next %>	
		xjHTML = xjHTML + "</select>&nbsp;年度";
	}else{
		if (apFlg==2){		
<%		for xIdx = cint(left(apstrDefMonth,4)) - URIAGE_YEARRANGE to cint(left(apstrDefMonth,4)) %>
			xjHTML = xjHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
<%		next %>	
		xjHTML = xjHTML + "</select>&nbsp;年&nbsp;";
		xjHTML = xjHTML + "<select name='TaisyoFrom_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + xjOnChange + ">";

<%			for xIdx = 1 to 12 %>
				xjHTML = xjHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
<%			next %>			
			xjHTML = xjHTML + "</select>&nbsp;月度";
		}else{
<%			for xIdx = cint(left(apstrSysDate,4)) - URIAGE_YEARRANGE to cint(left(apstrSysDate,4)) %>
				xjHTML = xjHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
<%			next %>		
			xjHTML = xjHTML + "</select>&nbsp;年&nbsp;";
			xjHTML = xjHTML + "<select name='TaisyoFrom_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + xjOnChange + ">";
<%			for xIdx = 1 to 12 %>
				xjHTML = xjHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
<%			next %>
				xjHTML = xjHTML + "</select>&nbsp;月&nbsp;";
				xjHTML = xjHTML + "<select name='TaisyoFrom_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + xjOnChange + ">";
<%			for xIdx = 1 to 31 %>
				xjHTML = xjHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
<%			next %>
				xjHTML = xjHTML + "</select>&nbsp;日&nbsp;<font id='YoubiFrom'></font>";
		}
	}
	xjHTML = xjHTML + "&nbsp;～　<br>";
	
	//対象日TO
	xjHTML = xjHTML + "<select size='1' name='TaisyoTo_Year' style='HEIGHT: 20px; WIDTH: 55px' " + xjOnChange + ">";

	if (apFlg==1){
<%		for xIdx = cint(apstrDefYear) - URIAGE_YEARRANGE to cint(apstrDefYear) %>
			xjHTML = xjHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
<%		next %>	
		xjHTML = xjHTML + "</select>&nbsp;年度";
	}else{
		if (apFlg==2){		
<%		for xIdx = cint(left(apstrDefMonth,4)) - URIAGE_YEARRANGE to cint(left(apstrDefMonth,4)) %>
			xjHTML = xjHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
<%		next %>	
		xjHTML = xjHTML + "</select>&nbsp;年&nbsp;";
		xjHTML = xjHTML + "<select name='TaisyoTo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + xjOnChange + ">";

<%			for xIdx = 1 to 12 %>
				xjHTML = xjHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
<%			next %>			
			xjHTML = xjHTML + "</select>&nbsp;月度";
		}else{
<%			for xIdx = cint(left(apstrSysDate,4)) - URIAGE_YEARRANGE to cint(left(apstrSysDate,4)) %>
				xjHTML = xjHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
<%			next %>		
			xjHTML = xjHTML + "</select>&nbsp;年&nbsp;";
			xjHTML = xjHTML + "<select name='TaisyoTo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + xjOnChange + ">";
<%			for xIdx = 1 to 12 %>
				xjHTML = xjHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
<%			next %>
				xjHTML = xjHTML + "</select>&nbsp;月&nbsp;";
				xjHTML = xjHTML + "<select name='TaisyoTo_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + xjOnChange + ">";
<%			for xIdx = 1 to 31 %>
				xjHTML = xjHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
<%			next %>
				xjHTML = xjHTML + "</select>&nbsp;日&nbsp;<font id='YoubiTo'></font>";
		}
	}
	
	idTaisyo.innerHTML=xjHTML;
	
	if (apFlg==1){
		frmSearch.TaisyoFrom_Year.value=<% = left(apstrDefYear,4) %>;
		frmSearch.TaisyoTo_Year.value=<% = left(apstrDefYear,4) %>;
	}else{
		if (apFlg==2){
			frmSearch.TaisyoFrom_Year.value="<% = left(apstrDefMonth,4) %>";
			frmSearch.TaisyoFrom_Month.value="<% = right(apstrDefMonth,2) %>";
			frmSearch.TaisyoTo_Year.value="<% = left(apstrDefMonth,4) %>";
			frmSearch.TaisyoTo_Month.value="<% = right(apstrDefMonth,2) %>";
		}else{
			frmSearch.TaisyoFrom_Year.value=<% = left(apstrDefDay,4) %>;
			frmSearch.TaisyoFrom_Month.value="<% = mid(apstrDefDay,6,2) %>";
			frmSearch.TaisyoFrom_Day.value="<% = right(apstrDefDay,2) %>";
			frmSearch.TaisyoTo_Year.value=<% = left(apstrDefDay,4) %>;
			frmSearch.TaisyoTo_Month.value="<% = mid(apstrDefDay,6,2) %>";
			frmSearch.TaisyoTo_Day.value="<% = right(apstrDefDay,2) %>";
			afGetYoubiFrom();
			afGetYoubiTo();
		}
	}
}

//-->
</script>
<%
end sub
%>
