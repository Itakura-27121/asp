<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索画面を表示
'*  備考        :
'*  更新履歴    : 2007/12/01 Ver 001 版数を001とする  by yumiyama
'*              : 2008/07/03 Rev8.7.3 FC店舗がある場合に検索画面が正しく表示されない不具合に対応
'*              : 2009/07/16 Rev9.7.16 日別出力に対応 by Seike
'*              : 2010/04/01 Rev 10.4.1 SVF化、ｼﾞｰ/ｻﾞｰ/SVR機能対応 by oisi
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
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
</head>
<%
sub asJavaSet
%>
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
		
		//Rev9.7.16 add	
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
		// by Seike
		
		//開始日<=終了日ﾁｪｯｸ
		<% csDatecompare "document.frmKensaku.Taisho_Year_F","document.frmKensaku.Taisho_Month_F","document.frmKensaku.Taisho_Day_F","document.frmKensaku.Taisho_Year_T","document.frmKensaku.Taisho_Month_T","document.frmKensaku.Taisho_Day_T" %>
		
		return true;
	}
		//日付妥当性チェック
	function asChkDate()
	{
		//日付チェック
		<% csChkDate "frmSearch.selYear","frmSearch.selMonth","frmSearch.selDay" %>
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

//Rev9.7.16 add	
// 検索条件2(Date)ラジオボタン選択値設定
function asSetOut(apValue)
{
	document.frmKensaku.hidOut.value = apValue;

}
//by Seike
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
	//Rev.9.7.16 add
	csSetCookie("DefaultOut", document.frmKensaku.hidOut.value);
	//by Seike
	csSetCookie("DefaultJissekiKbn", document.frmKensaku.hidJissekiKbn.value);
	csSetCookie("DefaultYosanKbn", document.frmKensaku.hidYosanKbn.value);

	if(document.frmKensaku.rdoSiireKbn!=undefined){

	<%if (Session("wk_ComType") = "3") Then%>
		csSetCookie("DefaultSiireKbn", document.frmKensaku.hidSiireKbn.value);
	<%End if%>
	}
}

// クッキー値を取得
function asGetCookie()
{
	// 検索条件
	if(csGetCookie("DefaultBetu") == 1) {
		document.frmKensaku.rdoBetu.value = 1;
		document.frmKensaku.hidBetu.value = 1;
		document.frmKensaku.rdoBetu[1].checked = true;
	}
	else {
		if(csGetCookie("DefaultBetu") == 2) {
		document.frmKensaku.rdoBetu.value = 2;
		document.frmKensaku.hidBetu.value = 2;
		document.frmKensaku.rdoBetu[2].checked = true;
		}
		else {
			document.frmKensaku.rdoBetu.value = 0;
			document.frmKensaku.hidBetu.value = 0;
			document.frmKensaku.rdoBetu[0].checked = true;
		}
	}
	
	//Rev.9.7.16 add
	// 検索条件2(Out)

	if(csGetCookie("DefaultOut") == 1) {

		document.frmKensaku.rdoOut.value = 1;
		document.frmKensaku.hidOut.value = 1;
		document.frmKensaku.rdoOut[1].checked = true;
	}
	else {
		document.frmKensaku.rdoOut.value = 0;
		document.frmKensaku.hidOut.value = 0;
		document.frmKensaku.rdoOut[0].checked = true;
	}
	//by Seike
	
	// j人件費（実績）区分

	if(csGetCookie("DefaultJissekiKbn") == 1) {
		document.frmKensaku.rdoJissekiKbn.value = 1;
		document.frmKensaku.hidJissekiKbn.value = 1;
		document.frmKensaku.rdoJissekiKbn[1].checked = true;
	}
	else {
		document.frmKensaku.rdoJissekiKbn.value = 0;
		document.frmKensaku.hidJissekiKbn.value = 0;
		document.frmKensaku.rdoJissekiKbn[0].checked = true;
	}
	// 人件費（予算）区分

	if(csGetCookie("DefaultYosanKbn") == 1) {
		document.frmKensaku.rdoYosanKbn.value = 1;
		document.frmKensaku.hidYosanKbn.value = 1;
		document.frmKensaku.rdoYosanKbn[1].checked = true;
	}
	else {
		document.frmKensaku.rdoYosanKbn.value = 0;
		document.frmKensaku.hidYosanKbn.value = 0;
		document.frmKensaku.rdoYosanKbn[0].checked = true;
	}
	if(document.frmKensaku.rdoSiireKbn!=undefined){
	// 仕入金額区分
	if(csGetCookie("DefaultSiireKbn") == 1) {
		document.frmKensaku.rdoSiireKbn.value = 1;
		document.frmKensaku.hidSiireKbn.value = 1;
		document.frmKensaku.rdoSiireKbn[1].checked = true;
	}
	else {
		document.frmKensaku.rdoSiireKbn.value = 0;
		document.frmKensaku.hidSiireKbn.value = 0;
		document.frmKensaku.rdoSiireKbn[0].checked = true;
	}
	}
}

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

//店舗検索ボタン押下時処理
function asOnClickSearchTenpo(vKigyoCd, vKitenbi)
{
	asWindowChk();
	csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo', vKigyoCd, vKitenbi, 0, 0, '', undefined, 4);
}

function asOnClickSearchTenpoSVR(vKigyoCd, vKitenbi)
{
	asWindowChk();
	csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo', vKigyoCd, vKitenbi, 0, 3, '', undefined, 12);

}
//by Seike-------------------------------------------------------------------------------------------------

	//-->
	</script>
<%	end sub	%>


<%
'変数宣言
Dim aglngKigyoCd				'所属企業コード
Dim aglngTenpoCd				'所属店舗コード
Dim agstrSessionID				'セッションID

dim agstrProcID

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
    
Dim apstrKessanM	'決算月
Dim apstrKessanD	'決算日
Dim agintNendoFlg	'年度ﾌﾗｸﾞ
Dim agintGetudoFlg	'月度ﾌﾗｸﾞ

Dim apstrDefYear			'システム日付-xTemp日(年)
Dim apstrDefMonth			'システム日付-xTemp日(月)
Dim apstrDefDay				'システム日付-xTemp日(日)

Dim apstrStartDay	'月度開始日
Dim apstrEndDay		'月度終了日

dim intGetResult    'FC区分の有無

Dim agstrBaseDate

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
'*  更新履歴　: 2001/10/18 Ver 001 版数を001とする  by 宮城
'************************************************************************
	
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	agstrSessionID = session.SessionID
	agstrProcID    = SESSION("PROCID")

	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
'	'検索条件の店舗データ取得
'	If agstrProcID = "gfr113" Then
'		agintTenpoKbn = "1"
'	Else
'		if Not (afGetTenpoKbn()) then
'			call asErrorHTML
'			exit sub
'		end if
'	End If
'
'	'検索条件の店舗データ取得 0:データあり 1:データ無し
'	if Not (afGetTenpo_FC(intGetResult)) then
'		call asErrorHTML
'		exit sub
'	end if

	call asJavaSet
	
	'検索条件の店舗データ取得
	if Not (afGetTenpo()) then
		call asErrorHTML
		exit sub
	end if
	
	'企業ﾏｽﾀの取得
	if Not(afGetKigyoM) then
		call asErrorHTML
		exit sub
	end if
	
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
'*  更新履歴　: 2001/10/18 Ver 001 版数を001とする  by 宮城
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

	'年始め、終わりセット
	apintYear_First = DatePart("yyyy",dateadd("yyyy",-URIAGE_YEARRANGE,agstrSysDate))
	apintYear_Last = left(agstrSysDate,4)

	apintYear  = cint(DatePart("yyyy",agstrSysDate))
	apintMonth = cint(DatePart("m",agstrSysDate))
	apintDay = cint(DatePart("d",agstrSysDate))
	
	apintYear_S  = cint(DatePart("yyyy",apstrStartDay))
	apintMonth_S = cint(DatePart("m",apstrStartDay))
	apintDay_S = cint(DatePart("d",apstrStartDay))
	

%>
<!--Rev9.7.16 update-->
	<!--HTML本文開始-->
	<body onload="asGetCookie();frmKensaku.Taisho_Year_F.focus();" onunload= "asWindowChk()">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">

	<!--検索条件-->
	<table ALIGN="center" WIDTH="340px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GF_TABLE_BORDERCOLOR %>" bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">
	<!--出力単位-->
<%
	'本部
	if (agintTenpoKbn = "1") then
%>
	<tr>
		
		<td WIDTH="100px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap rowspan="2">
			<font color="white">出力単位</font>
		</td>
		<td colspan="3" nowrap bgcolor="<% = GF_TABLE_FIELD %>">
			<input type="radio" value="0" name="rdoBetu" onclick="asSetBetu(0);">業態別
			<input type="radio" value="1" name="rdoBetu" onclick="asSetBetu(1);">地区別
		<%	if afGetZee = true then %>
			<input type="radio" value="2" name="rdoBetu" onclick="asSetBetu(2);">ＦＣジー	
		<%  end if %>
		<td ALIGN="center" nowrap bgcolor="#fff0f5">
			<input type="button" value="  入力リセット  " name="btnReset"onclick="reset();asGetCookie('1');asReloadifra(); asWindowChk();">	
		</td>

		</td>
	<tr>
		<td colspan="4" nowrap bgcolor="<% = GF_TABLE_FIELD %>">
			<input type="radio" value="0" name="rdoOut" onclick="asSetOut(0);">期間集計出力
			<input type="radio" value="1" name="rdoOut" onclick="asSetOut(1);">日別出力
		</td>
	</tr>
		<!--<td nowrap bgcolor="#fff0f5">
			<BUTTON type="submit">
			<FONT color="black">入力リセット</font>
		</td>
		-->
		<!--<td align="center" bgcolor="<% = SELL_TABLE_FIELD %>">-->
	
<%
	else
%>
	<tr>
		
		<td WIDTH="100px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap rowspan="2">
			<font color="white">出力単位</font>
		</td>
		<td colspan="4" nowrap bgcolor="<% = GF_TABLE_FIELD %>" style="display:none">
			<input type="radio" value="0" name="rdoBetu" onclick="asSetBetu(0);">業態別
			<input type="radio" value="1" name="rdoBetu" onclick="asSetBetu(1);">地区別
	<%	if afGetZee = true then %>
			<input type="radio" value="2" name="rdoBetu" onclick="asSetBetu(2);">ＦＣジー	
	<%  end if %>
		</td>
	<tr>
		<td colspan="3" nowrap bgcolor="<% = GF_TABLE_FIELD %>">
			<input type="radio" value="0" name="rdoOut" onclick="asSetOut(0);">期間集計出力
			<input type="radio" value="1" name="rdoOut" onclick="asSetOut(1);">日別出力
		</td>
		<td ALIGN="center" nowrap bgcolor="#fff0f5">
			<input type="button" value="  入力リセット  " name="btnReset"onclick="reset();asGetCookie('1');asReloadifra(); asWindowChk();">	
		</td>
	</tr>
<%
	end if
%>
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
	
<%
	'本部
	if (agintTenpoKbn = "1") then
%>
	<!-- 店舗名 -->
	<tr>
		<td WIDTH="100px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font>
		</td>
		<td nowrap bgcolor="<% = GF_TABLE_FIELD %>" colspan="3">
			<select name="selTenpo" style="WIDTH:100%" multiple size="3">
				<option selected value="NOSELECT">選択なし</option>
			<%
				for i=0 to agvalTblCnt-1
			%>
					<option value="<% = agvalTblData(0,i) %>"><%= agvalTblData(1, i)%></option>
			<%
				next
			%>
			</select>
		</td>
		<%select case agstrProcID%>
			<%case  "gfr110"%> 
			<td ALIGN="center" nowrap bgcolor="#fff0f5">
				<input type="button" value="   店舗検索   " name="btnSerch" onclick=" asWindowChk();asOnClickSearchTenpo(<%=aglngKigyoCd%>,'<%=agstrBaseDate%>');">	
			</td>
			<%case  "gfr113"%> 
			<td ALIGN="center" nowrap bgcolor="#fff0f5">
				<input type="button" value="   店舗検索   " name="btnSerch" onclick=" asWindowChk();asOnClickSearchTenpoSVR(<%=aglngKigyoCd%>,'<%=agstrBaseDate%>');">	
			</td>
		<% end select%>
<%
	else
%>
		<input type="hidden" name="selTenpo" value="<% = aglngTenpoCd %>">
<%
	end if
%>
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
	if (agintTenpoKbn = "1") then
	
		'検索条件の店舗データ取得 0:データあり 1:データ無し
		if Not (afGetTenpo_FC(intGetResult)) then
			call asErrorHTML
			exit sub
		end if
		
		if intGetResult = "0" then
%>
			<tr>
				<td WIDTH="100px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
					<font color="white">仕入金額</font>
				</td>
				<td colspan="4" nowrap bgcolor="<% = GF_TABLE_FIELD %>">
					<input type="radio" value="0" name="rdoSiireKbn" onclick="asSetSiireKbn(0);">本部金額
					<input type="radio" value="1" name="rdoSiireKbn" onclick="asSetSiireKbn(1);">店舗金額
				</td>
			</tr>
			
			<input type="hidden" name="hidSiireKbn">
<%
		end if
%>

<%
	else
		'検索条件の店舗データ取得 0:データあり 1:データ無し
		if Not (afGetTenpo_FC(intGetResult)) then
			call asErrorHTML
			exit sub
		end if
		
		if intGetResult = "0" then
%>
			<tr style="display:none">
				<td WIDTH="100px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
					<font color="white">仕入金額</font>
				</td>
				<td colspan="4" nowrap bgcolor="<% = GF_TABLE_FIELD %>">
					<input type="radio" value="0" name="rdoSiireKbn" onclick="asSetSiireKbn(0);">本部金額
					<input type="radio" value="1" name="rdoSiireKbn" onclick="asSetSiireKbn(1);">店舗金額
				</td>
			</tr>
			
			<input type="hidden" name="hidSiireKbn">
<%
		end if
%>

<%
	end if
%>
		<input type="hidden" name="hidUserId" value="<% = Session("LogonID") %>">
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
		<input type="hidden" name="hidSessionId" value="<% = agstrSessionID %>">
		<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
		<input type="hidden" name="hidDay" value="<%=agstrSysDate%>"> 
		<input type="hidden" name="hidAllTenpoCd" value="<%=agstrTenpoData%>">
		<input type="hidden" name="hidBetu">
		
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
<!--Rev9.7.16 by Seike-->	
	<%
	call csOpenTenpoSubWinS_multiChk()
End Sub
%>

<%
function afGetZee()
'************************************************************************
'*  関数名　　: function afGetZee() 
'*  版数　　　: 001
'*  機能概要　: ジー店舗があるかの判定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/02/29 Ver 001 版数を001とする  by 姫原
'************************************************************************
	Dim xTenpoKbn
	afGetZee = false
	
	'店舗マスタからデータ取得
	agstrSql = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & "AND	  M_店舗.FCｵｰﾅｰ企業CD <> 0 " 
			 
	select case cfGetSearchData(agstrSql,xTenpoKbn,True)
	case SQL_NG
	'DBエラー時処理
		agintError = 99
		call csOutputLogTxt(err.number, "afGetZee(kensaku.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gfr110")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS

	end select
	
	afGetZee = true
	
End function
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
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	agstrSql = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & "AND	  M_店舗.店舗CD = " & aglngTenpoCd & ""
			 
	select case cfGetSearchData(agstrSql,agintTenpoKbn,True)
	case SQL_NG
	'DBエラー時処理
		agintError = 99
		call csOutputLogTxt(err.number, "afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gfr110")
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
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*			  : 2009/07/16 Rev9.7.16 閉店店舗非表示対応 By Seike
'************************************************************************
Dim apstrSql	'SQL文
Dim apintidx
'Rev9.7.16 add
Dim xTempDay
Dim xTempData()
Dim xTemp
Dim xTempGatsudo

	If agstrProcID = "gfr110" Then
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
	Else
		agintTenpoKbn = "1"
	End If
	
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
	'by Seike
	'店舗マスタからデータ取得
	select case agstrProcID
	case "gfr110"
		'Rev9.7.16 add
	  	'店舗M検索
		apstrSql = "SELECT M_店舗.店舗CD,M_店舗.店舗名称,業態CD FROM M_店舗"
		apstrSql = apstrSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		apstrSql = apstrSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
		apstrSql = apstrSql & " WHERE M_店舗.企業CD = " & aglngKigyoCd
		apstrSql = apstrSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		apstrSql = apstrSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		apstrSql = apstrSql & " ELSE '9999/99/99' END)>='" & agstrBaseDate & "'"
		apstrSql = apstrSql & " AND 店舗区分 = 0"	'店舗区分が「店舗」のみ抽出
		'自店舗の店舗区分が「店舗」の場合のみ自店舗のみ表示
		if agintTenpoKbn = "0" then
			apstrSql = apstrSql & " AND M_店舗.店舗CD=" & aglngTenpoCd
		end if
		apstrSql = apstrSql & " ORDER BY M_店舗.企業CD,M_店舗.店舗CD"
		'by Seike	
		'Rev9.7.16 delete
		'apstrSql = "SELECT 店舗CD, 店舗名称 " _
		'		 & "FROM M_店舗 " _
		'		 & "WHERE 企業CD=" & aglngKigyoCd & " AND 店舗区分 = 0 " _
		'		 & "ORDER BY 店舗CD"
		'by Seike
				  
	case "gfr113"
		apstrSql = "SELECT right('0000000' + convert(varchar,M_店舗.企業CD),8) +  right('0000' + convert(varchar,M_店舗.店舗CD),4)"
		'apstrSql = "SELECT M_店舗.店舗CD "
		apstrSql = apstrSql & ", CASE WHEN M_店舗.企業CD = M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD " 
		apstrSql = apstrSql & "   THEN M_店舗.店舗名称 "
		apstrSql = apstrSql & "   ELSE M_店舗.店舗名称 + '(' +M_企業.企業略称+')' end "
		apstrSql = apstrSql & ", CASE WHEN M_店舗.企業CD = M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD "
		apstrSql = apstrSql & "   THEN 0 "
		apstrSql = apstrSql & "   ELSE M_店舗.企業CD END  AS ORD企業CD " 
		apstrSql = apstrSql & ", M_企業.企業略称 " 
		apstrSql = apstrSql & " FROM M_店舗 "
		apstrSql = apstrSql & " INNER JOIN M_SVR担当店舗 "
		apstrSql = apstrSql & "   ON  M_店舗.企業CD = M_SVR担当店舗.企業CD AND "
		apstrSql = apstrSql & "       M_店舗.店舗CD = M_SVR担当店舗.店舗CD "
		apstrSql = apstrSql & " INNER JOIN M_企業 "
		apstrSql = apstrSql & "   ON  M_企業.企業CD = M_SVR担当店舗.企業CD "
		'Rev9.7.16 add		
		apstrSql = apstrSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		apstrSql = apstrSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
		apstrSql = apstrSql & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		'by Seike
		'Rev9.7.16 delete
		'apstrSql = apstrSql & " WHERE M_店舗.企業CD = " & aglngKigyoCd
		'apstrSql = apstrSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		'by Seike
		apstrSql = apstrSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		apstrSql = apstrSql & " ELSE '9999/99/99' END)>='" & agstrBaseDate & "'"
		'Rev9.7.16 update WHERE →AND
		apstrSql = apstrSql & " AND M_店舗.店舗区分 = 0 AND "
		'by Seike
		apstrSql = apstrSql & "       M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd & " AND "
		apstrSql = apstrSql & "       M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") &"' "
		apstrSql = apstrSql & " ORDER BY ORD企業CD, M_店舗.店舗CD "
	end select
	
	select case cfMkArraySearchData(apstrSql,agvalTblCnt,agvalTblData,True)
	case SQL_NG
	'エラー
		'DBエラー時処理
		agintError = 99
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gfr110")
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
		if agstrTenpoData = "" then
			agstrTenpoData = agvalTblData(0,apintidx)
		else
			agstrTenpoData = agstrTenpoData & ", " & agvalTblData(0,apintidx)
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
	case "gfr110" 
		apstrSql = "SELECT 店舗CD, 店舗名称 " _
				 & "FROM M_店舗 " _
				 & "WHERE 企業CD=" & aglngKigyoCd & " AND 店舗区分 = 0 " _
				 & "AND FC区分 = 1 " _
				 & "ORDER BY 店舗CD" 
	case "gfr113" 
		apstrSql = "SELECT M_店舗.店舗CD, M_店舗.店舗名称 " _
				 & "FROM M_店舗 " _
				 & " INNER JOIN M_SVR担当店舗" _
				 & " ON M_SVR担当店舗.企業CD = M_店舗.企業CD " _
				 & " AND M_SVR担当店舗.店舗CD = M_店舗.店舗CD " _
				 & " WHERE M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd _ 
				 & " AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") & "'" _
				 & " AND 店舗区分 = 0 " _
				 & " AND M_店舗.FC区分 = 1 " _
				 & "ORDER BY M_店舗.店舗CD"
	end select
	
	select case cfMkArraySearchData(apstrSql,agvalTblCnt,agvalTblData,True)
	case SQL_NG
	'DBエラー時処理
		agintError = 99
		call csOutputLogTxt(err.number, "afGetTenpo_FC(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gfr110")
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
'*  更新履歴　: 2001/10/18 Ver 001 版数を001とする  by 宮城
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
function afGetKigyoM()
'************************************************************************
'*  関数名      : afGetKigyoM()
'*  版数        : 001
'*  機能概要    : 検索条件の企業データ取得
'*  引数        : 無し
'*  戻り値      : True : 成功  False : 失敗
'*  備考        : 
'*  更新履歴    : 2005/03/25 Ver 001 版数を001とする by nishimura
'*				: 2007/08/21 Rev 7.8.21 検索条件に「日付範囲指定」追加 by 田村
'************************************************************************
Dim xStr
	
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
	xStr = "SELECT M_企業.企業CD AS 企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業"
	xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd 
	xStr = xStr & " GROUP BY "
	xStr = xStr & " M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ"
	xStr = xStr & " ORDER BY 企業CD"

	'検索データの取得
	apstrKigyoResult = cfMkArraySearchData(xStr,aglngKigyoCnt,apstrKigyoData,True)
	select case apstrKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
		agintError = 3
		exit function
	case SQL_NG
		'DBエラー時処理
		agintError = 99
		call csOutputLogTxt(err.number, "afGetKigyoM(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gfr110")
		exit function
	case SQL_SUCCESS
	
	end select
	
	'決算日を求める
	apstrKessanM = cfZeroFmt(apstrKigyoData(2,0),2)	'決算月
	apstrKessanD = cfZeroFmt(apstrKigyoData(3,0),2)	'決算日
	agintNendoFlg = cint(apstrKigyoData(4,0))		'年度ﾌﾗｸﾞ
	agintGetudoFlg = cint(apstrKigyoData(5,0))		'月度ﾌﾗｸﾞ
		
	apstrDefDay = Format(agstrSysDate,"yyyy/mm/dd")
	'初期表示月度を検索
	call csGetGetudo(apstrDefDay,apstrKessanD,agintGetudoFlg,apstrDefMonth)
	'初期表示年度を検索
	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth,apstrKessanM,apstrKessanD,agintNendoFlg,agintGetudoFlg)
	'月度開始日取得
	call csGetGetudoDate(apstrDefMonth,apstrKigyoData(3,0),apstrKigyoData(4,0),apstrStartDay,apstrEndDay) 

	afGetKigyoM = true	'戻値セット
		
end function
%>
