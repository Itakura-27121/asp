<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　	: kensaku.asp
'*  版数　　　　	: 001
'*  機能概要　　	: 検索部表示
'*  備考　　　　	: ｻﾞｰ機能
'*  更新履歴　　	: 2010/04/01 Ver 001 版数を001とする by oisi
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">
<script Language="JavaScript">
	<!--
		//ブラウザの戻るボタンを無効化
		history.forward();

	//年月チェック(プレビューボタン押下時)
	function afNengetuChk()
	{
		<%csChkDate "document.frmKensaku.Taisho_Year_F","document.frmKensaku.Taisho_Month_F","document.frmKensaku.Taisho_Day_F"%>	 
		var xDate;
		//システム月以後はエラー
		xDate = document.frmKensaku.Taisho_Year_F.value + '/' + document.frmKensaku.Taisho_Month_F.value + '/' + document.frmKensaku.Taisho_Day_F.value;
		if (document.frmKensaku.hidDay.value<xDate){
			alert("未来日付は指定できません");
			return false;
		}
		
		<%csChkDate "document.frmKensaku.Taisho_Year_T","document.frmKensaku.Taisho_Month_T","document.frmKensaku.Taisho_Day_T"%>	 
		var xDate;
		//システム月以後はエラー
		xDate = document.frmKensaku.Taisho_Year_T.value + '/' + document.frmKensaku.Taisho_Month_T.value + '/' + document.frmKensaku.Taisho_Day_T.value;
		if (document.frmKensaku.hidDay.value<xDate){
			alert("未来日付は指定できません");
			return false;
		}
		
		//Rev9.7.16 add-------------------------------------------------------------------------------------------------
		//開始日～終了日 1ヶ月ﾁｪｯｸ
		if (document.frmKensaku.hidOut.value == 1){
			var xStartDate = new Date(frmKensaku.Taisho_Year_F.value + '/' + frmKensaku.Taisho_Month_F.value + '/' + frmKensaku.Taisho_Day_F.value);
			var xEndDate =   new Date(frmKensaku.Taisho_Year_T.value + '/' + frmKensaku.Taisho_Month_T.value + '/' + frmKensaku.Taisho_Day_T.value);
			xStartDate.setMonth(xStartDate.getMonth()+1);
			xStartDate.setDate(xStartDate.getDate()-1);
			if ((xStartDate<xEndDate)==true){
				alert("設定可能な日付の範囲を超えています。");
				return false;
			}
		}
		//開始日<=終了日ﾁｪｯｸ
		<% csDatecompare "document.frmKensaku.Taisho_Year_F","document.frmKensaku.Taisho_Month_F","document.frmKensaku.Taisho_Day_F","document.frmKensaku.Taisho_Year_T","document.frmKensaku.Taisho_Month_T","document.frmKensaku.Taisho_Day_T" %>
			//店舗未選択時			     
	if (frmKensaku.selTenpo.value==""){
		alert("店舗を選択してください")
		return false;
	}
	//by Seike-------------------------------------------------------------------------------------------------
		return true;
	}
	//曜日名表示
function afGetYoubiF()
{
	<% csGetDayname "document.frmKensaku.Taisho_Year_F", _
					"document.frmKensaku.Taisho_Month_F", _
					"document.frmKensaku.Taisho_Day_F","Youbi_F" %>
	return true;
}

function afGetYoubiT()
{
	<% csGetDayname "document.frmKensaku.Taisho_Year_T", _
					"document.frmKensaku.Taisho_Month_T", _
					"document.frmKensaku.Taisho_Day_T","Youbi_T" %>
	return true;
}

// 検索条件ラジオボタン選択値設定
function asSetBetu(apValue)
{
	document.frmKensaku.hidBetu.value = apValue;
}

//Rev9.7.16 add-------------------------------------------------------------------------------------------------	
// 検索条件2(Date)ラジオボタン選択値設定
function asSetOut(apValue)
{
	document.frmKensaku.hidOut.value = apValue;

}
//by Seike-------------------------------------------------------------------------------------------------

// 人件費（実績）区分ラジオボタン選択値設定
function asSetJissekiKbn(apValue)
{
	document.frmKensaku.hidJissekiKbn.value = apValue;
}

// 人件費（予算）区分ラジオボタン選択値設定
function asSetYosanKbn(apValue)
{
	document.frmKensaku.hidYosanKbn.value = apValue;
}

// 仕入金額区分ラジオボタン選択値設定
function asSetSiireKbn(apValue)
{
	document.frmKensaku.hidSiireKbn.value = apValue;
}


//frameをリロード
function asReloadifra(){
	afGetYoubiF();
	afGetYoubiT();
}

// クッキーに値を保存
function asSetCookie()
{
	csSetCookie("DefaultBetu", document.frmKensaku.hidBetu.value);
	
	//Rev.9.7.16 add-------------------------------------------------------------------------------------------
	csSetCookie("DefaultOut", document.frmKensaku.hidOut.value);
	//by Seike-------------------------------------------------------------------------------------------------
	
	csSetCookie("DefaultJissekiKbn", document.frmKensaku.hidJissekiKbn.value);
	csSetCookie("DefaultYosanKbn", document.frmKensaku.hidYosanKbn.value);

	if(document.frmKensaku.rdoSiireKbn!=undefined){
		csSetCookie("DefaultSiireKbn", document.frmKensaku.hidSiireKbn.value);
	}
}

// クッキー値を取得
function asGetCookie()
{
	// 検索条件
	if(csGetCookie("DefaultBetu") == 1) {
		document.frmKensaku.rdoBetu.value = 1;
		document.frmKensaku.hidBetu.value = 1;
		document.frmKensaku.rdoBetu(1).checked = true;
	}
	else {
		document.frmKensaku.rdoBetu.value = 0;
		document.frmKensaku.hidBetu.value = 0;
		document.frmKensaku.rdoBetu(0).checked = true;
	}
	
	//Rev.9.7.16 add-------------------------------------------------------------------------------------------------
	// 検索条件2(Out)

	if(csGetCookie("DefaultOut") == 1) {

		document.frmKensaku.rdoOut.value = 1;
		document.frmKensaku.hidOut.value = 1;
		document.frmKensaku.rdoOut(1).checked = true;
	}
	else {
		document.frmKensaku.rdoOut.value = 0;
		document.frmKensaku.hidOut.value = 0;
		document.frmKensaku.rdoOut(0).checked = true;
	}
	//by Seike-------------------------------------------------------------------------------------------------
	
	// j人件費（実績）区分
	if(csGetCookie("DefaultJissekiKbn") == 1) {
		document.frmKensaku.rdoJissekiKbn.value = 1;
		document.frmKensaku.hidJissekiKbn.value = 1;
		document.frmKensaku.rdoJissekiKbn(1).checked = true;
	}
	else {
		document.frmKensaku.rdoJissekiKbn.value = 0;
		document.frmKensaku.hidJissekiKbn.value = 0;
		document.frmKensaku.rdoJissekiKbn(0).checked = true;
	}
	// 人件費（予算）区分
	if(csGetCookie("DefaultYosanKbn") == 1) {
		document.frmKensaku.rdoYosanKbn.value = 1;
		document.frmKensaku.hidYosanKbn.value = 1;
		document.frmKensaku.rdoYosanKbn(1).checked = true;
	}
	else {
		document.frmKensaku.rdoYosanKbn.value = 0;
		document.frmKensaku.hidYosanKbn.value = 0;
		document.frmKensaku.rdoYosanKbn(0).checked = true;
	}
	if(document.frmKensaku.rdoSiireKbn!=undefined){
	// 仕入金額区分
	if(csGetCookie("DefaultSiireKbn") == 1) {
		document.frmKensaku.rdoSiireKbn.value = 1;
		document.frmKensaku.hidSiireKbn.value = 1;
		document.frmKensaku.rdoSiireKbn(1).checked = true;
	}
	else {
		document.frmKensaku.rdoSiireKbn.value = 0;
		document.frmKensaku.hidSiireKbn.value = 0;
		document.frmKensaku.rdoSiireKbn(0).checked = true;
		}
	}
}

//クッキー取得、ラジオボタンセット、innerHTMLセット
function asjGetCookie()
{
	var xrdoSearch = csGetCookie("rdoSearch");		
	if (xrdoSearch==""){xrdoSearch=0}
	frmKensaku.rdoSearch[xrdoSearch].checked = true
	frmKensaku.selSearch.value = xrdoSearch	
	afInnerHTML(xrdoSearch);
}
//クッキー保存
function asjSetCookie()
{
	csSetCookie("xrdoSearch",frmKensaku.selSearch.value);
}

//店舗ｺｰﾄﾞｾｯﾄ
function asSetTempcd()
{
	if (frmKensaku.selTenpo.selectedIndex==0){
		frmKensaku.hidTenpo.value = 'NOSELECT';
	}
	else {
		frmKensaku.hidTenpo.value = frmKensaku.selTenpo.value;
	}
}

//仕入金額表示切替
function afChgSiire(apSiire)
{
	if (intPatern==0) {
		//表示
		rowSiire.style.display="block"
		rowSiire.style.visibility="visible";
	}else{
		//非表示
		rowSiire.style.display="none"
		rowSiire.style.visibility="hidden";
	}
}
//Rev9.7.16 add-------------------------------------------------------------------------------------------------
var subWin;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk(){
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

// 企業選択変更時処理
function asOnChangeSelKigyo()
{
	// ウィンドウを閉じる
	asWindowChk();
	
	/*
	// 店舗検索ボタンの使用可・不可設定
	if (frmKensaku.selKigyo.options[frmKensaku.selKigyo.selectedIndex].value == "NOSELECT") {
		// 『選択無し』が選択された場合
		frmKensaku.btnSearchTenpo.disabled = true;
	} else {
		// 企業が選択されている場合
		frmKensaku.btnSearchTenpo.disabled = false;
	}
	*/
	
	// 店舗セレクトボックスを『選択無し』のみ選択状態にする
	var i
	for (i = 0; i < frmKensaku.selTenpo.length - 1; i++) {
		if (frmKensaku.selTenpo.options[i].value == "NOSELECT") {
			frmKensaku.selTenpo.options[i].selected = true;
		} else {
			frmKensaku.selTenpo.options[i].selected = false;
		}
	}
}

//店舗検索ボタン押下時処理
function asOnClickSearchTenpo(vZerKigyoCd, vKitenbi)
{
	asWindowChk();
	
	var jKigyouCd = frmKensaku.selKigyoList.options[frmKensaku.selKigyoList.selectedIndex].value
	if (jKigyouCd == 0) {
		jKigyouCd = ''
	}
	csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo', vZerKigyoCd, vKitenbi, 0, 2, jKigyouCd, undefined, 12)
}
//by Seike-------------------------------------------------------------------------------------------------

	//-->
	</script>

</head>

<%
'変数宣言
Dim apFcOwnerKigyoCd			'FCｵｰﾅｰ企業CD(ﾛｸﾞｲﾝ企業)
Dim aglngKigyoCd				'所属企業コード
Dim aglngTenpoCd				'所属店舗コード
Dim agstrSessionID				'セッションID

Dim agvalTblData()				'検索結果データ
Dim agvalTblCnt					'検索結果データ

Dim agintError					'エラー処理コード
Dim agstrSysDate				'システム日付
Dim i							'カウンタ
Dim agintTenpoKbn				'店舗区分（0：店舗 1:本部）
Dim agstrSql					'SQL文
Dim agstrTenpoData              '店舗データ

Dim apstrKigyoData()		'企業検索結果データ
Dim aglngKigyoCnt			'企業検索データ総数
Dim apstrKigyoResult		'検索結果フラグ

Dim apstrFcZeeKigyoData()		'FCジー企業検索結果データ
Dim apstrTenpoData()		'店舗検索結果データ
Dim aglngTenpoCnt			'店舗検索データ総数
Dim apstrTenpoResult		'検索結果フラグ

Dim apstrKessanM	'決算月
Dim apstrKessanD	'決算日
Dim agintNendoFlg	'年度ﾌﾗｸﾞ
Dim agintGetudoFlg	'月度ﾌﾗｸﾞ

Dim apstrDefYear			'システム日付-xTemp日(年)
Dim apstrDefMonth			'システム日付-xTemp日(月)
Dim apstrDefDay				'システム日付-xTemp日(日)

Dim apstrStartDay	'月度開始日
Dim apstrEndDay		'月度終了日

dim agstrProcID
dim intGetResult    'FC区分の有無
'Rev9.7.16 add-------------------------------------------------------------------------------------------------
Dim agstrAllKigyoCd 'All企業コードadd Seike
Dim apstrFcZeeKigyoCnt '
Dim agstrBaseDate
'by Seike-------------------------------------------------------------------------------------------------
	Call csGetCookie
	Call csSetCookie

	call asMain()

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
'*  更新履歴　: 2007/12/01 Ver 001 版数を001とする  by yumiyama
'************************************************************************
	
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	agstrSessionID = session.SessionID
	agstrProcID    = SESSION("PROCID")
	
	Call cfConnectDatabase

	'ログイン情報から企業CDを変数に格納
	apFcOwnerKigyoCd = Session("wk_ComCD")

	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'検索条件の店舗データ取得
	if Not (afGetTenpoKbn()) then
		call asErrorHTML
		exit sub
	end if
	'Rev9.7.16 delete-------------------------------------------------------------------------------------------------
	'M_店舗を検索し、データを配列に格納
	'if Not(afGetTenpoM) then
	'	call asErrorHTML
	'	exit sub
	'end if
	'
'	'本部
'	if (agintTenpoKbn = "1") then
'		'検索条件の店舗データ取得
'		if Not (afGetTenpoM()) then
'			call asErrorHTML
'			exit sub
'		end if
'	end if
	'byseike-------------------------------------------------------------------------------------------------
	'FC企業ﾏｽﾀの取得
	if Not(afGetKigyoM) then
		call cfCloseDatabase
		exit sub
	end if
	'Rev9.7.16 add-------------------------------------------------------------------------------------------------
	if Not(afGetTenpoM) then
		call asErrorHTML
		exit sub
	end if
	'by seike-------------------------------------------------------------------------------------------------
	'HTML作成
	call asMakeHTML
	
End Sub

Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/01 Ver 001 版数を001とする  by yumiyama
'************************************************************************
Dim apintYear_First		'年始め
Dim apintYear_Last		'年終わり
Dim aplngIdx			'ループカウンタ
Dim apintYear
Dim apintMonth
Dim apintDay

Dim apintYear_S
Dim apintMonth_S
Dim apintDay_S


	'本部
	'if (agintTenpoKbn = "1") then
		'agintFcZeeKigyoCnt = UBound(apstrFcZeeKigyoData, 2) - LBound(apstrFcZeeKigyoData, 2) + 1
		cgstrSecondValueNm	= "valTenpo"						'店舗リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtTenpo"							'店舗リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntTenpo"						'企業毎店舗リストカウント JAVA格納配列名
		call csMoveArray(apstrFcZeeKigyoData,cgintFirst)		'配列セット(企業)
		call csMoveArray(apstrTenpoData,cgintSecond)			'配列セット(店舗)
		call csMakeSecondArray(apstrTenpoResult,apstrFcZeeKigyoCnt,0,0,1,2)	'Java配列セット
	'end if
	
	call csChgSecondListValue

	'年始め、終わりセット
	apintYear_First = DatePart("yyyy",dateadd("yyyy",-2,agstrSysDate))
	apintYear_Last = left(agstrSysDate,4)

	apintYear  = cint(DatePart("yyyy",agstrSysDate))
	apintMonth = cint(DatePart("m",agstrSysDate))
	apintDay = cint(DatePart("d",agstrSysDate))

	apintYear_S  = cint(DatePart("yyyy",agstrBaseDate))
	apintMonth_S = cint(DatePart("m",agstrBaseDate))
	apintDay_S = cint(DatePart("d",agstrBaseDate))
%>
	<!--
	<%
	'本部
	if (agintTenpoKbn = "1") then
	%>
	-->
		<body onload="asGetCookie();
		csChgSecondListValue(frmKensaku.selTenpo,0,null,false,true,valTenpo,txtTenpo,cntTenpo,1)
		;frmKensaku.Taisho_Year_F.focus();"onunload= "asWindowChk()">
	<!--
	<%
	else
	%>
		<body onload="asGetCookie();
		;frmKensaku.Taisho_Year_F.focus();">
	<%
	end if
	%>
	-->

	<!--HTML本文開始-->
	<!--<body onload="asGetCookie();frmKensaku.Taisho_Year_F.focus();">-->
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">

	<!--検索条件-->
	<table ALIGN="center" WIDTH="340px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GF_TABLE_BORDERCOLOR %>" bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">
	<!--出力単位-->
	<tr>
		<td WIDTH="100px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap rowspan="2">
			<font color="white">出力単位</font>
		</td>
		<td colspan="3" nowrap bgcolor="<% = GF_TABLE_FIELD %>">
			<input type="radio" value="0" name="rdoBetu" onclick="asSetBetu(0);">業態別
			<input type="radio" value="1" name="rdoBetu" onclick="asSetBetu(1);">地区別	
		</td>
		<td nowrap bgcolor="#fff0f5">
	<!--		
		<%	if agintTenpoKbn = "1" then	%>
	-->
			<input type="button" value="    入力リセット    " name="btnReset"onclick="asWindowChk();reset();asGetCookie('1');asReloadifra();csChgSecondListValue(frmKensaku.selTenpo,0,null,false,true,valTenpo,txtTenpo,cntTenpo,1);">
		<!--
		<%	else%>
				<input type="button" value="    入力リセット    " name="btnReset"onclick="reset();asGetCookie('0');asReloadifra();">
		<%	end if%>
		</td>
		-->
	
	
	</tr>
	<tr>
		<td colspan="4" nowrap bgcolor="<% = GF_TABLE_FIELD %>">
			<input type="radio" value="0" name="rdoOut" onclick="asSetOut(0);">期間集計出力
			<input type="radio" value="1" name="rdoOut" onclick="asSetOut(1);">日別出力
		</td>
	
	</tr>
	<tr>
		<td WIDTH="100px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
			<font color="white">対象期間</font>
		</td>

		<td colspan="4" noWrap HEIGHT="20px" bgcolor="<% = GF_TABLE_FIELD %>">
			<!--対象期間FROM-->
			<!--年-->
			<select size="1" name="Taisho_Year_F" style="HEIGHT: 20px; WIDTH: 55px" onchange="afGetYoubiF();">
			<%
			for aplngIdx = apintYear_First to  apintYear_Last
				if (aplngIdx = apintYear_S) then	'システム年か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
			<!--月-->
			<select size="1" name="Taisho_Month_F" style="HEIGHT: 20px; WIDTH: 40px" onchange="afGetYoubiF();">
			<%
			for aplngIdx = 1 to  12
		
				if (aplngIdx = apintMonth_S) then	'システム月か？%>
					<option value="<%=right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			月
			
			<!--日-->
			<select size="1" name="Taisho_Day_F" style="HEIGHT: 20px; WIDTH: 40px" onchange="afGetYoubiF();">
			<%
			for aplngIdx = 1 to  31
		
				if (aplngIdx = apintDay_S) then	'システム日か？%>
					<option value="<%=right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			日
			<font id="Youbi_F"></font>&nbsp;～&nbsp;<br>
			
			<!--対象期間TO-->
			<!--年-->
			<select size="1" name="Taisho_Year_T" style="HEIGHT: 20px; WIDTH: 55px" onchange="afGetYoubiT();">
			<%
			for aplngIdx = apintYear_First to  apintYear_Last
				if (aplngIdx = apintYear) then	'システム年か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
			<!--月-->
			<select size="1" name="Taisho_Month_T" style="HEIGHT: 20px; WIDTH: 40px" onchange="afGetYoubiT();">
			<%
			for aplngIdx = 1 to  12
		
				if (aplngIdx = apintMonth) then	'システム月か？%>
					<option value="<%=right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			月
			
			<!--日-->
			<select size="1" name="Taisho_Day_T" style="HEIGHT: 20px; WIDTH: 40px" onchange="afGetYoubiT();">
			<%
			for aplngIdx = 1 to  31
		
				if (aplngIdx = apintDay) then	'システム日か？%>
					<option value="<%=right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			日
			<font id="Youbi_T"></font><br>
			
		</td>
	</tr>
<!--
<%
	'本部
	if (agintTenpoKbn = "1") then
%>
-->
	<tr height="22">
	<!-- 企業名（E) -->
	<td nowrap bgcolor="<% = GF_TABLE_TITLE %>" width="70px">
		<font color="white">企業名(E)</font></td>
		<td nowrap bgcolor="<% = GF_TABLE_TITLE %>" colspan="4">
			<select size="1" id="KigyoCdList" name="selKigyoList" style="WIDTH:100%" align="left"
             onchange="asWindowChk();csChgSecondListValue(frmKensaku.selTenpo,this.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo,1)
    ;asSetTempcd();asOnChangeSelKigyo();
    ">
<%		'Rev9.7.16delete-------------------------------------------------------------------------------------------------
		'apstrFcZeeKigyoData(0,0) = "NOSELECT"
		'apstrFcZeeKigyoData(0,1) = CLng(aglngKigyoCd)
		'by Seike-------------------------------------------------------------------------------------------------
	call csMakeList(apstrFcZeeKigyoData,2,1,NULL,false,apstrFcZeeKigyoCnt)
	
%>
			</select>
		</td></tr>
<%
	Dim xIdx
	Dim agstrKigyoAll
	agstrKigyoAll=apstrFcZeeKigyoData(0,0)
	For xIdx = 1 to UBound(apstrFcZeeKigyoData, 2)
		if xIdx = 1 then
			agstrKigyoAll = apstrFcZeeKigyoData(0,1)
		else
			agstrKigyoAll = agstrKigyoAll & "," & apstrFcZeeKigyoData(0,xIdx)
		end if
	Next
%>
	<input type="hidden" name="selKigyoAll" value="<%=agstrKigyoAll%>">

	<tr height="44px">

<%
	'本部
	'if (agintTenpoKbn = "1") then
%>
	<tr">
		<td width="100px" nowrap bgcolor="<% = GF_TABLE_TITLE %>"><font color="white">店舗名</font></td>
		<td nowrap bgcolor="<% = GF_TABLE_FIELD %>" colspan="3">
			<select name="selTenpo" style="WIDTH:100%" multiple size="3" onchange="asSetTempcd();">
				<option selected value="NOSELECT">選択なし</option>
			</select>
		</td>
		<td ALIGN="center" nowrap bgcolor="#fff0f5">
			<input type="button" value="     店舗検索      " name="btnSerch" onclick="asWindowChk();asOnClickSearchTenpo(<%=aglngKigyoCd%>,'<%=agstrBaseDate%>');">	
		</td>
	</tr>
<!--
<%	else	%>
	<input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">
<%
	end if
%>
-->
	<input type="hidden" name="hidTenpo" 
	<% if cint(agintTenpoKbn) = 1 then %> 
		value = "NOSELECT">
	<% else %>
		value = "<%=aglngTenpoCd%>">
	<% end if %>
	
	<!--</tr>-->
	<!-- 人件費(実績) -->
	<tr>
		<td WIDTH="100px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
			<font color="white">人件費(実績)</font>
		</td>
		<td WIDTH="150px" nowrap bgcolor="<% = GF_TABLE_FIELD %>">
			<input type="radio" value="0" name="rdoJissekiKbn" onclick="asSetJissekiKbn(0);">勤怠実績
			<input type="radio" value="1" name="rdoJissekiKbn" onclick="asSetJissekiKbn(1);">経費
		</td>
	<!--</tr>-->
	<!-- 人件費(予算) -->
	<!--<tr>-->
		<td WIDTH="100px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
			<font color="white">人件費(予算)</font>
		</td>
		<td colspan="2" WIDTH="150px" nowrap bgcolor="<% = GF_TABLE_FIELD %>">
			<input type="radio" value="0" name="rdoYosanKbn" onclick="asSetYosanKbn(0);">シフト
			<input type="radio" value="1" name="rdoYosanKbn" onclick="asSetYosanKbn(1);">経費
		</td>
	</tr>
			
<%
	'本部
	'if (agintTenpoKbn = "1") then
	
		'検索条件の店舗データ取得 0:データあり 1:データ無し
		if Not (afGetTenpo_FC(intGetResult)) then
			call asErrorHTML
			exit sub
		end if
		'Rev9.7.16 delete-------------------------------------------------------------------------------------------------
		'if intGetResult = "0" then
%>
		<!--			<tr>
				<td WIDTH="100px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
					<font color="white">仕入金額</font>
				</td>
				<td colspan="4" nowrap bgcolor="<% = GF_TABLE_FIELD %>">
					<input type="radio" value="0" name="rdoSiireKbn" onclick="asSetSiireKbn(0);">本部金額
					<input type="radio" value="1" name="rdoSiireKbn" onclick="asSetSiireKbn(1);">店舗金額
				</td>
			</tr>
		-->	
<%		
		'end if
		'by Seike-------------------------------------------------------------------------------------------------
		
	'end if
%>
		<input type="hidden" name="hidSiireKbn">
		<input type="hidden" name="hidUserId" value="<% = Session("LogonID") %>">
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidSessionId" value="<% = agstrSessionID %>">
		<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
		<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
		<input type="hidden" name="hidDay" value="<%=agstrSysDate%>"> 
		<input type="hidden" name="hidBetu">
		
		<input type="hidden" name="hidAllTenpoCd" value="<%=agstrTenpoData%>">
		
		<input type="hidden" name="hidAllKigyoCd" value="<%=agstrAllKigyoCd%>">
		<input type="hidden" name="hidOut">
		
		<input type="hidden" name="hidJissekiKbn">
		<input type="hidden" name="hidYosanKbn">
	</table>
	
	</form>
	</body>
	<script language="javascript">
	<!--
		afGetYoubiF();
		afGetYoubiT();
	-->
	</script>
	</html>
	
	<%
	call csOpenTenpoSubWinS_multiChk
End Sub
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/01 Ver 001 版数を001とする  by yumiyama
'************************************************************************

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	agstrSql = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & "AND	  M_店舗.店舗CD = " & aglngTenpoCd & ""
			 
	select case cfGetSearchData(agstrSql,agintTenpoKbn,false)
	case SQL_NG
	'DBエラー時処理
		agintError = 99
		call csOutputLogTxt(err.number, "afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gfr112")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS

	end select
	
	afGetTenpoKbn = true
	
End function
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
'*  更新履歴　: 2007/12/01 Ver 001 版数を001とする  by yumiyama
'*			  : 2009/07/16 Rev9.7.16 閉店店舗非表示対応 By Seike
'************************************************************************
Dim apstrSql	'SQL文
Dim apintidx
'Rev9.7.16 add-------------------------------------------------------------------------------------------------
Dim xTempDay
Dim xTempData()
Dim xTemp
Dim xTempGatsudo


	afGetTenpo = false
	
	'ログイン店舗の店舗区分取得（0:店舗 1:本部 2:配送部門）
	apstrSql = "SELECT 店舗区分 FROM M_店舗" 
	apstrSql = apstrSql & " WHERE 店舗CD = " & aglngTenpoCd 
	apstrSql = apstrSql & " and 企業CD = " & aglngKigyoCd 
 
	Select Case cfGetSearchData(apstrSql,agintTenpoKbn,true)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gfr110")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 2
		exit function
	case SQL_SUCCESS
	end select
	
	apstrSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
	select case cfMkArraySearchData(apstrSql,xTemp,xTempData,true)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gfr110")
		agintError = SQL_NG
		exit function
	end select
	
	call csGetGetudo(agstrSysDate,xTempData(0,0),xTempData(1,0),xTempGatsudo)	'月度取得
	call csGetGetudoDate(xTempGatsudo,xTempData(0,0),xTempData(1,0),agstrBaseDate,xTempDay) '月度開始日取得
'by Seike-------------------------------------------------------------------------------------------------
	
	'店舗マスタからデータ取得
	'Rev9.7.16 add-------------------------------------------------------------------------------------------------
	'店舗M検索
	apstrSql = "SELECT M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗"
	apstrSql = apstrSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSql = apstrSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	apstrSql = apstrSql & " WHERE M_店舗.企業CD = " & aglngKigyoCd
	apstrSql = apstrSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	apstrSql = apstrSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	apstrSql = apstrSql & " ELSE '9999/99/99' END)>='" & agstrBaseDate & "'"
	apstrSql = apstrSql & " AND 店舗区分 = 0"	'店舗区分が「店舗」のみ抽出
	'自店舗の店舗区分が「店舗」の場合のみ自店舗のみ表示
	if agintTenpoKbn = "0" then
		apstrSql = apstrSql & " AND 店舗CD=" & aplngTenpoCd
	end if
	apstrSql = apstrSql & " ORDER BY M_店舗.企業CD,M_店舗.店舗CD"
	'by Seike-------------------------------------------------------------------------------------------------
	'Rev9.7.16 delete-------------------------------------------------------------------------------------------------
	'apstrSql = "SELECT 店舗CD, 店舗名称 " _
	'		 & "FROM M_店舗 " _
	'		 & "WHERE 企業CD=" & aglngKigyoCd & " AND 店舗区分 = 0 " _
	'		 & "AND FC区分 = 1 " _
	'		 & "ORDER BY 店舗CD" 
	'by Seike-------------------------------------------------------------------------------------------------
	
	select case  cfMkArraySearchData(apstrSql,agvalTblCnt,agvalTblData,false)
	case SQL_NG
	'DBエラー時処理
		agintError = 99
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gfr112")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS

	end select
	
	'選択無し対応のため、全店舗分の店舗ｺｰﾄﾞも変数にもっておく
	agstrTenpoData = ""
	for apintidx = 0 to ubound(agvalTblData,2)
		if apintidx = 0 then
			agstrTenpoData = agvalTblData(0,apintidx)
		else
			agstrTenpoData = agstrTenpoData & "," & agvalTblData(0,apintidx)
		end if
	next
	
	afGetTenpo = true
	
End function
%>

<%
function afGetTenpo_FC(intResult)
'************************************************************************
'*  関数名　　: function afGetTenpo_FC() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ(FC区分）取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************
dim apstrSql	'SQL文
Dim apintidx

	afGetTenpo_FC = false
	
	intResult = 0
	
	'店舗マスタからデータ取得
	select case agstrProcID
	case "gfr112" 
		apstrSql = "SELECT 店舗CD, 店舗名称 " _
				 & "FROM M_店舗 " _
				 & "WHERE (企業CD=" & aglngKigyoCd & "OR FCｻﾞｰ企業CD=" & aglngKigyoCd & ") AND 店舗区分 = 0 " _
				 & "AND FC区分 = 1 " _
				 & "ORDER BY 店舗CD" 
	end select
	
	select case cfMkArraySearchData(apstrSql,agvalTblCnt,agvalTblData,True)
	case SQL_NG
	'DBエラー時処理
		agintError = 99
		call csOutputLogTxt(err.number, "afGetTenpo_FC(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gfr112")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		intResult = 1
	case SQL_SUCCESS
	'検索データあり
		intResult = 0
	end select
	
	afGetTenpo_FC = true
	
End function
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
'*  更新履歴　: 2007/12/01 Ver 001 版数を001とする  by yumiyama
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gfr110/error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<%
function afGetKigyoM()
'************************************************************************
'*  関数名      : afGetKigyoM() 
'*  版数        : 001
'*  機能概要    : FCジー企業の企業データ取得
'*  引数        : 無し
'*  戻り値      : True : 成功  False : 失敗
'*  備考        : 
'*  更新履歴　: 2007/12/01 Ver 001 版数を001とする  by yumiyama
'************************************************************************
Dim xStr
Dim xTemp
Dim xTempData()
Dim xTempData2()
Dim xidx
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
	'Rev9.7.16 update-------------------------------------------------------------------------------------------------
	'xStr = "SELECT  M_企業.企業CD as ORD企業CD, M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業"
	'xStr = xStr & " LEFT JOIN M_企業修正"
	'xStr = xStr & " ON M_企業.企業CD=M_企業修正.企業CD"
	'xStr = xStr & " WHERE M_企業.企業CD=" & aglngKigyoCd
    'xStr = xStr & " UNION"
    'xStr = xStr & " SELECT M_企業.企業CD AS 企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業"
    'xStr = xStr & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & aglngKigyoCd & ") FC_店舗"
    'xStr = xStr & " ON M_企業.企業CD=FC_店舗.企業CD"
    'xStr = xStr & " LEFT JOIN M_企業修正"
    'xStr = xStr & " ON M_企業.企業CD=M_企業修正.企業CD"
    'xStr = xStr & " UNION"
    'xStr = xStr & " SELECT -99 as 企業CD ,'ALL企業' as 企業略称 ,3 as 決算月, 99 as 決算日, 0 as 年度ﾌﾗｸﾞ,0 as 月度ﾌﾗｸﾞ "
    'xStr = xStr & " UNION"
    'xStr = xStr & " SELECT 0 as 企業CD ,'自企業' as 企業略称 ,3 as 決算月, 99 as 決算日, 0 as 年度ﾌﾗｸﾞ,0 as 月度ﾌﾗｸﾞ "
    'xStr = xStr & " ORDER BY 1"

	xStr = ""
	xStr = xStr & "SELECT -99 AS ORD企業CD"
	xStr = xStr & "     , '選択なし '"
	xStr = xStr & "     , 0 AS 企業CD ,3 as 決算月, 99 as 決算日, 0 as 年度ﾌﾗｸﾞ,0 as 月度ﾌﾗｸﾞ"
	xStr = xStr & " UNION "
	xStr = xStr & "SELECT 0 AS ORD企業CD"
	xStr = xStr & "     , '(自企業)' AS 企業略称"
	xStr = xStr & "     , 企業CD ,3 as 決算月, 99 as 決算日, 0 as 年度ﾌﾗｸﾞ,0 as 月度ﾌﾗｸﾞ"
	xStr = xStr & "  FROM M_企業"
	xStr = xStr & " WHERE M_企業.企業CD = " & aglngKigyoCd
	xStr = xStr & " UNION "
	xStr = xStr & "SELECT M_企業.企業CD AS ORD企業CD"
	xStr = xStr & "     , M_企業.企業略称"
	xStr = xStr & "     , M_企業.企業CD,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ"
	xStr = xStr & "  FROM M_企業"
	xStr = xStr & " INNER JOIN"
	xStr = xStr & "       (SELECT 企業CD"
	xStr = xStr & "         FROM M_店舗"
	xStr = xStr & "        WHERE FCｻﾞｰ企業CD = " & aglngKigyoCd
	xStr = xStr & "       ) FC_店舗"
	xStr = xStr & "    ON M_企業.企業CD=FC_店舗.企業CD"
	xStr = xStr & " GROUP BY"
	xStr = xStr & "       M_企業.企業CD"
	xStr = xStr & "     , M_企業.企業略称, M_企業.決算月, M_企業.決算日, M_企業.年度ﾌﾗｸﾞ, M_企業.月度ﾌﾗｸﾞ"
	xStr = xStr & " ORDER BY"
	xStr = xStr & "       ORD企業CD"
	'by Seike-------------------------------------------------------------------------------------------------
	'検索データの取得
	select case cfMkArraySearchData(xStr,apstrFcZeeKigyoCnt,apstrFcZeeKigyoData,true)
	case SQL_SUCCESS
		'call asSortByValueHairetu(xTempData,xTempData2,CLng(aglngKigyoCd),0,0)
		'Dim insertHairetu(1)
		'insertHairetu(0) = -1
		'insertHairetu(1) = "選択なし"
		'call asInsertHairetu(xTempData2,apstrFcZeeKigyoData,insertHairetu)
		'apstrFcZeeKigyoData(0,1) = 0
		'apstrFcZeeKigyoData(1,1) = "（自社）"
	case SQL_DATA_NONE
		'データ無し処理
		agintError = 3
		exit function
	case SQL_NG
	'DBエラー時処理
		agintError = 99
		call csOutputLogTxt(err.number, "afGetKigyoM(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","gfr112")
		exit function
	end select
	
	
	apstrKessanM = cfZeroFmt(apstrFcZeeKigyoData(3,1),2)	'決算月
	apstrKessanD = cfZeroFmt(apstrFcZeeKigyoData(4,1),2)	'決算日
	agintNendoFlg = cint(apstrFcZeeKigyoData(5,1))		'年度ﾌﾗｸﾞ
	agintGetudoFlg = cint(apstrFcZeeKigyoData(6,1))		'月度ﾌﾗｸﾞ
	apstrDefDay = Format(agstrSysDate,"yyyy/mm/dd")
	'初期表示月度を検索
	call csGetGetudo(apstrDefDay,apstrKessanD,agintGetudoFlg,apstrDefMonth)
	'初期表示年度を検索
	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth,apstrKessanM,apstrKessanD,agintNendoFlg,agintGetudoFlg)
	'月度開始日取得
	call csGetGetudoDate(apstrDefMonth,apstrKessanD,agintGetudoFlg,apstrStartDay,apstrEndDay) '月度開始日取得
	'call csGetGetudoDate(apstrDefMonth,apstrKigyoData(3,0),apstrKigyoData(4,0),apstrStartDay,apstrEndDay) 
	
	afGetKigyoM = true	'戻値セット
	
end function

function afGetTenpoM()
'************************************************************************
'*  関数名      : afGetTenpoM() 
'*  版数        : 001
'*  機能概要    : 検索条件の店舗データ取得
'*  引数        : 無し
'*  戻り値      : True : 成功  False : 失敗
'*  備考        : 
'*  更新履歴　: 2007/12/01 Ver 001 版数を001とする  by yumiyama
'*			  : 2009/07/16 Rev9.7.16 閉店店舗非表示対応 By Seike
'************************************************************************
Dim xStr
Dim xTempData()
	
	afGetTenpoM = false		'戻り値初期化
'Rev9.7.16 add-------------------------------------------------------------------------------------------------
Dim xTemp
Dim xTempGatsudo

Dim xTempDay
Dim xidx

	xStr = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
	select case cfMkArraySearchData(xStr,xTemp,xTempData,true)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","gfr110")
		agintError = SQL_NG
		exit function
	end select

	call csGetGetudo(agstrSysDate,xTempData(0,0),xTempData(1,0),xTempGatsudo)	'月度取得
	call csGetGetudoDate(xTempGatsudo,xTempData(0,0),xTempData(1,0),agstrBaseDate,xTempDay) '月度開始日取得
	
'by Seike-------------------------------------------------------------------------------------------------
	'SQL文作成
	'Rev9.7.16 update-------------------------------------------------------------------------------------------------
	'xStr = "SELECT -99 as 企業CD,M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗"
	'xStr = xStr & "  LEFT JOIN"
	'xStr = xStr & "       M_店舗詳細"
	'xStr = xStr & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	'xStr = xStr & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	'xStr = xStr & "  LEFT JOIN"
	'xStr = xStr & "       M_企業修正"
	'xStr = xStr & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	'xStr = xStr & " WHERE (FCｻﾞｰ企業CD=" & aglngKigyoCd & "or M_店舗.企業CD=" & aglngKigyoCd & ")"
	'xStr = xStr & "   AND 店舗区分 = 0 "
	'xStr = xStr & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
	'xStr = xStr & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	'xStr = xStr & "             ELSE '9999/99/99' END) >= '" & agstrBaseDate & "'"
	'xStr = xStr & " Union "
	'xStr = xStr & " SELECT M_店舗.企業CD,M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗"
	''Rev9.7.16 add-------------------------------------------------------------------------------------------------
	'xStr = xStr & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	'xStr = xStr & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	''by Seike-------------------------------------------------------------------------------------------------
	'xStr = xStr & " WHERE (M_店舗.企業CD = " & aglngKigyoCd
	'xStr = xStr & " OR FCｻﾞｰ企業CD=" & aglngKigyoCd & ")"
	'xStr = xStr & " AND 店舗区分 = 0 "
	''Rev9.7.16 add-------------------------------------------------------------------------------------------------
	'xStr = xStr & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	'xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	'xStr = xStr & " ELSE '9999/99/99' END)>='" & agstrBaseDate & "'"
	''by Seike-------------------------------------------------------------------------------------------------
	'xStr = xStr & " ORDER BY 企業CD,店舗CD"

	xStr = ""
	xStr = xStr & " SELECT -99 as ord企業CD"
	xStr = xStr & " ,case when  M_店舗.企業CD = " & aglngKigyoCd
	xStr = xStr & "		then '00000000'+ right('000' + convert(varchar,M_店舗.店舗CD),4)  "
	xStr = xStr & "		else right('0000000'+ convert(varchar,M_店舗.企業CD),8)+ right('000' + convert(varchar,M_店舗.店舗CD),4) end as 店舗CD "
	xStr = xStr & " ,M_店舗.店舗名称,M_店舗.企業CD "
	xStr = xStr & " FROM M_店舗"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "       M_店舗詳細"
	xStr = xStr & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xStr = xStr & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "       M_企業修正"
	xStr = xStr & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xStr = xStr & " WHERE (M_店舗.企業CD=" & aglngKigyoCd & " or FCｻﾞｰ企業CD=" & aglngKigyoCd & ") AND M_店舗.店舗区分=0 "
	xStr = xStr & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
	xStr = xStr & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & "             ELSE '9999/99/99' END) >= '" & agstrBaseDate & "'"
	xStr = xStr & " UNION SELECT "
	xStr = xStr & "  case when  M_店舗.企業CD = " & aglngKigyoCd
	xStr = xStr & "		then 0 else M_店舗.企業CD end as ord企業CD"
	xStr = xStr & " ,Right('0000000' + Convert(Varchar, M_店舗.企業CD), 8)"
	xStr = xStr & "       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) AS 店舗CD"
	xStr = xStr & " ,M_店舗.店舗名称,M_店舗.企業CD "
	xStr = xStr & " FROM M_店舗"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "       M_店舗詳細"
	xStr = xStr & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xStr = xStr & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "       M_企業修正"
	xStr = xStr & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xStr = xStr & " WHERE (M_店舗.企業CD=" & aglngKigyoCd & " or FCｻﾞｰ企業CD=" & aglngKigyoCd & ") AND M_店舗.店舗区分=0 "
	xStr = xStr & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
	xStr = xStr & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & "             ELSE '9999/99/99' END) >= '" & agstrBaseDate & "'"
	'by Seike-------------------------------------------------------------------------------------------------
	
	'検索データの取得
	apstrTenpoResult = cfMkArraySearchData(xStr,aglngTenpoCnt,xTempData,true)
	select case apstrTenpoResult
	case SQL_SUCCESS
		call asSortByValueHairetu(xTempData,apstrTenpoData,CLng(aglngKigyoCd),0,0)
		Dim apintIdx2
		For apintIdx2 = 0 to UBound(apstrTenpoData,2)
			if CStr(apstrTenpoData(0,apintIdx2)) = CStr(aglngKigyoCd) then
				apstrTenpoData(0,apintIdx2) = 0
			end if
		Next
	case SQL_DATA_NONE
	'データ無し処理
		agintError = 1
		exit function
	case SQL_NG
	'DBエラー時処理
		agintError = 99
		call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","gfr112")
		exit function
	end select
	'Rev9.7.16 add-------------------------------------------------------------------------------------------------
	'agstrAllKigyoTenpoCd = ""
	'for xIdx = 0 to aglngTenpoCnt-1
	'	If CStr(apstrTenpoData(0,xIdx)) <> "-99" Then
	'		if agstrAllKigyoTenpoCd = "" then
	'			agstrAllKigyoTenpoCd = right("0000000" & cstr(apstrTenpoData(3,xIdx)),8) & right("000" & cstr(apstrTenpoData(1,xIdx)),4)
	'		else
	'			agstrAllKigyoTenpoCd = agstrAllKigyoTenpoCd & ", " & right("0000000" & cstr(apstrTenpoData(3,xIdx)),8) & right("000" & cstr(apstrTenpoData(1,xIdx)),4)
	'		end if
	'	End If
	'next
	'by Seike-------------------------------------------------------------------------------------------------
	'Rev9.7.16 add-------------------------------------------------------------------------------------------------
	agstrAllKigyoCd = ""
	for xIdx = 0 to aglngTenpoCnt-1
		If CStr(apstrTenpoData(0,xIdx)) <> "-99" Then
			if agstrAllKigyoCd = "" then
				agstrAllKigyoCd = clng(left((apstrTenpoData(1,xIdx)),8))
			else
				agstrAllKigyoCd = agstrAllKigyoCd & "," & clng(left((apstrTenpoData(1,xIdx)),8))
			end if
		End If
	next
	'選択無し対応のため、全店舗分の店舗ｺｰﾄﾞも変数にもっておく
	agstrTenpoData = ""
	for xIdx = 0 to ubound(xTempData,2)
		if xIdx = 0 then
			agstrTenpoData = xTempData(1,xIdx)
		else
			agstrTenpoData = agstrTenpoData & ", " & xTempData(1,xIdx)
		end if
	next
		
	'by Seike-------------------------------------------------------------------------------------------------
	afGetTenpoM = true		'戻り値セット
	
end function

%>

<%
Sub asSortByValueHairetu(inHairetu(),ByRef outHairetu(),xSelectVal,xSelectIdx1,xSortIdx2)
'************************************************************************
'*  関数名      : Sub asSortByValueHairetu() 
'*  版数        : 001
'*  機能概要    : 指定した値を持つ列を、指定した位置にソートする
'*  引数        : inHairetu : ソート前配列
'*              : outHairetu: ソート後配列(OUT)
'*              : xSelectVal: 指定値
'*              : xSelectIdx1: 指定値の１次Index位置
'*              : xSortIdx2: 指定値の列の移動先２次Index位置
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　: 2007/12/01 Ver 001 版数を001とする  by yumiyama
'************************************************************************
Dim	apintIdx1		'繰返し処理用添え字
Dim	apintIdx2		'繰返し処理用添え字
Dim	apintFirst		'1次元繰返し処理用添え字
Dim	apintSecond		'2次元繰返し処理用添え字
Dim apintIdxChk1
Dim apintIdxChk2

on error resume next

	apintFirst = UBound(inHairetu,1)
	apintSecond = UBound(inHairetu,2)
	Redim outHairetu(apintFirst,apintSecond)
	apintIdxChk1 = 0
	apintIdxChk2 = 0
	' 指定値の列をコピー
	For apintIdx2 = 0 to apintSecond
		if CStr(inHairetu(xSelectIdx1,apintIdx2)) = CStr(xSelectVal) then
			' 一致
			For apintIdx1 = 0 to apintFirst
				outHairetu(apintIdx1,xSortIdx2 + apintIdxChk1) = inHairetu(apintIdx1,apintIdx2)
			Next
			apintIdxChk1 = apintIdxChk1 + 1
		end if
	Next
	' 残りをコピーする
	For apintIdx2 = 0 to apintSecond
		if CStr(inHairetu(xSelectIdx1,apintIdx2)) = CStr(xSelectVal) then
			apintIdxChk1 = apintIdxChk1 - 1
			apintIdxChk2 = apintIdxChk2 - 1
		else
			For apintIdx1 = 0 to apintFirst
				if apintIdx2 < xSortIdx2 then
					outHairetu(apintIdx1,apintIdx2 + apintIdxChk2) = inHairetu(apintIdx1,apintIdx2)
				elseif apintIdx2 = xSortIdx2 then
					outHairetu(apintIdx1,apintIdx2 + apintIdxChk1 + apintIdxChk2) = inHairetu(apintIdx1,apintIdx2)
				else
					outHairetu(apintIdx1,apintIdx2 + apintIdxChk1) = inHairetu(apintIdx1,apintIdx2)
				end if
			Next
		end if
	Next
end Sub
%>

<%
Sub asInsertHairetu(inHairetu(),ByRef outHairetu(),insertHairetu())
'************************************************************************
'*  関数名      : Sub asInsertHairetu() 
'*  版数        : 001
'*  機能概要    : 先頭に指定配列を挿入する
'*  引数        : inHairetu : 挿入前配列
'*              : outHairetu: 挿入後配列(OUT)
'*              : insertHairetu: 先頭に挿入する配列の値
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　: 2007/12/01 Ver 001 版数を001とする  by yumiyama
'************************************************************************
Dim	apintIdx1		'繰返し処理用添え字
Dim	apintIdx2		'繰返し処理用添え字
Dim	apintFirst		'1次元繰返し処理用添え字
Dim	apintSecond		'2次元繰返し処理用添え字
Dim apintIdxChk

on error resume next

	apintFirst = UBound(inHairetu,1)
	apintSecond = UBound(inHairetu,2)
	if isNull(insertHairetu) then
		Redim outHairetu(apintFirst,apintSecond)
		apintIdxChk = 0
		' コピーのみで返却
		For apintIdx2 = 0 to apintSecond
			For apintIdx1 = 0 to apintFirst
				outHairetu(apintIdx1,apintIdx2) = inHairetu(apintIdx1,apintIdx2)
			Next
		Next
	else
		' 挿入列を先頭に
		Redim outHairetu(apintFirst,apintSecond + 1)
		For apintIdx1 = 0 to apintFirst
			if apintIdx1 <= UBound(insertHairetu) then
				outHairetu(apintIdx1,0) = insertHairetu(apintIdx1)
			end if
		Next
		apintIdxChk = 1
		' 残りをコピー
		For apintIdx2 = 0 to apintSecond
			For apintIdx1 = 0 to apintFirst
				outHairetu(apintIdx1,apintIdx2 + 1) = inHairetu(apintIdx1,apintIdx2)
			Next
		Next
	end if
end Sub
%>