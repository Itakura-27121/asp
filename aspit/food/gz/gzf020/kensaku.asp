<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2003/03/05 Ver 001 版数を001とする  by 不老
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
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_StyleSheet %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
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

//曜日名表示
function afGetYoubiF()
{
	<% csGetDayname "document.frmKensaku.selYearF", _
					"document.frmKensaku.selMonthF", _
					"document.frmKensaku.selDayF","YoubiF" %>
	return true;
}	
function afGetYoubiT()
{
	<% csGetDayname "document.frmKensaku.selYearT", _
					"document.frmKensaku.selMonthT", _
					"document.frmKensaku.selDayT","YoubiT" %>
	return true;
}	
	
//日付の妥当性チェック
function afChkYmdF()
{
	<% csChkDate "document.frmKensaku.selYearF","document.frmKensaku.selMonthF","document.frmKensaku.selDayF" %>
	return true;
}
function afChkYmdT()
{
	<% csChkDate "document.frmKensaku.selYearT","document.frmKensaku.selMonthT","document.frmKensaku.selDayT" %>
	return true;
}

//売上日チェック
function afChkKikan()
{
	//日付の妥当性チェック
	<% csChkDate "document.frmKensaku.selYearF","document.frmKensaku.selMonthF","document.frmKensaku.selDayF" %>
	<% csChkDate "document.frmKensaku.selYearT","document.frmKensaku.selMonthT","document.frmKensaku.selDayT" %>

	//大小比較チェック
	<% csDatecompare "document.frmKensaku.selYearF","document.frmKensaku.selMonthF","document.frmKensaku.selDayF","document.frmKensaku.selYearT","document.frmKensaku.selMonthT","document.frmKensaku.selDayT" %>
	return true;
}
	
-->

</script>
</head>

<%	
	Dim aglngIdx				'カウンタ
	Dim aglngKigyoCnt			'レコードカウント数
	Dim agstrKigyo()			'仕入先用配列
	Dim aglngTenpoCnt			'レコードカウント数
	Dim agstrTenpo()			'店舗用配列
	Dim agintError				'ｴﾗｰｺｰﾄﾞ
	Dim agintTenpoFlg			'店舗ﾌﾗｸﾞ
	Dim agintTenpoCd			'店舗ｺｰﾄﾞ
	Dim	agblnResultFlg			'検索結果
	Dim xResultFlg
 
	cgstrSecondValueNm	= "agValTenpo"	'子リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "agTxtTenpo"	'子リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "agCntTenpo"	'子リスト親毎カウント JAVA格納配列名

	call csChgSecondListValue
 
    call Main
 
Sub Main()
   
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'検索ウィンドウJava発行
	call csOpenKigyoSubWin    '企業
	call csOpenTenpoSubWin	  '店舗
	
	'企業データ取得
	if Not (afGetKigyo()) then
		call asErrorHTML
		exit sub
	end if
	
	'店舗データ取得
	if Not (afGetTenpo()) then
		call asErrorHTML
		exit sub
	end if

	'動的コンボボックス用JavaScriptを作成
	call csMoveArray(agstrKigyo,cgintFirst)
	call csMoveArray(agstrTenpo,cgintSecond)
	call csMakeSecondArray(xResultFlg,aglngKigyoCnt,0,2,0,1)

	call asCreate_HTML
	
end sub
%>

<%
function afGetKigyo()
'************************************************************************
'*  関数名　　: function afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/05 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xStr

	afGetKigyo = false
	
	xStr = "SELECT DISTINCT M_企業.企業CD, 企業略称" & _
	       " FROM M_企業" & _
	       " INNER JOIN (SELECT * FROM M_店舗 WHERE 店舗区分 = 0) AS M_店舗" & _
	       " ON M_店舗.企業CD = M_企業.企業CD" & _
	       " WHERE M_企業.企業CD <> 11510471" & _
	       " ORDER BY M_企業.企業CD"
	agblnResultFlg=cfMkArraySearchData(xStr,aglngKigyoCnt,agstrKigyo,true)
	select case agblnResultFlg
	    case SQL_DATA_NONE
			agintError=1
			call asErrorHTML
	    case SQL_NG
			agintError=99
			call asErrorHTML
	end select
	
	afGetKigyo = true
	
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
'*  更新履歴　: 2003/03/05 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xStr

	afGetTenpo= false

	xStr = "SELECT DISTINCT 店舗CD, 店舗名称, 企業CD" & _ 
	       " FROM M_店舗" & _
	       " WHERE 店舗区分 = 0" & _
	       "   AND 企業CD <> 11510471" & _
	       " ORDER BY 企業CD, 店舗CD"
	agblnResultFlg=cfMkArraySearchData(xStr,aglngTenpoCnt,agstrTenpo,true)
	select case agblnResultFlg
	    case SQL_DATA_NONE
			agintError=2
			call asErrorHTML
	    case SQL_NG
			agintError=99
			call asErrorHTML
	end select
	
	afGetTenpo= true
	
End function
%>

<%
Sub asCreate_HTML()
'************************************************************************
'*  関数名　　: asCreate_HTML() 
'*  版数　　　: 001
'*  機能概要　: 画面表示HTML
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/05 Ver 001 版数を001とする  by 不老
'************************************************************************
%>
<body onload="csChgSecondListValue(frmKensaku.selTenpo,frmKensaku.selKigyo.selectedIndex,null,false,false,agValTenpo,agTxtTenpo,agCntTenpo);afGetYoubiF();afGetYoubiT();">
	<Table width="100%" height="100%">
	<tr>
		<td align="center">
		<form action="javascript:void(0);" method="POST" name="frmKensaku" target="_self">
		<table width="380px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" 
			bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
			<!--表示件数／入力リセット-->
			<% call asSetKensu 	%>
			<!--企業名-->
			<% call asSetKigyo 	%>
			<!--店舗名／店舗検索-->
			<% call asSetTenpo 	%>
			<!--売上日-->
			<% call asSetYmd %>
		</table>	
	</form></td></tr></table>

</body>
</html>
<%
end sub
%>

<%
Sub asSetKensu()
'************************************************************************
'*  関数名　　: Sub asSetKensu() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の表示件数／リセットボタンセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/05 Ver 001 版数を001とする  by 不老
'************************************************************************
%>	
	<tr>
		<td WIDTH=20% align="left" bgcolor="<% = PURCHASE_TABLE_TITLE %>" ><font color="white">表示件数</font></td>
		<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" >
			<select size="1" id="selKensu" name="selKensu" style="HEIGHT: 22px; WIDTH: 40px">
			<option value="5">5</option>
			<option value="10" selected>10</option>
			<option value="15">15</option>
			<option value="20">20</option>
			<option value="25">25</option>
			</select><font color="black">件</font>
		</td>
		<td align=center WIDTH=25% bgcolor="<% = PURCHASE_TABLE_FIELD %>" >
			<INPUT type="button" value="入力リセット" style = "Width:75px" id=btnClear name=rstClear
			 onclick="reset();afGetYoubiF();afGetYoubiT();csChgSecondListValue(frmKensaku.selTenpo,frmKensaku.selKigyo.selectedIndex,null,false,false,agValTenpo,agTxtTenpo,agCntTenpo);">
		</td>
	</tr>
<%
end sub
%>

<%
Sub asSetKigyo()
'************************************************************************
'*  関数名　　: Sub asSetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の企業名／企業検索ボタンセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/05 Ver 001 版数を001とする  by 不老
'************************************************************************
%>	
	<tr>
		<td WIDTH=20% align="left" bgcolor="<% = PURCHASE_TABLE_TITLE %>" ><font color="white">企業名</font></td>
		<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<select size="1" id="KigyoList" name="selKigyo" style="HEIGHT: 22px; WIDTH: 100%"
				 onchange="csChgSecondListValue(frmKensaku.selTenpo,frmKensaku.selKigyo.selectedIndex,null,false,false,agValTenpo,agTxtTenpo,agCntTenpo);">
				<%
				'HTML文作成
				'検索データ総数設定
				call asSetCombo(agstrKigyo)
				%>
			</select>
		</td>
		<td bgcolor="<% = PURCHASE_TABLE_FIELD %>" align=center width="25%"></td>
	</tr>
<%
end sub
%>

<%
Sub asSetTenpo()
'************************************************************************
'*  関数名　　: Sub asSetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の店舗名／店舗検索ボタンセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/05 Ver 001 版数を001とする  by 不老
'************************************************************************
%>	
	<tr>
		<td WIDTH=20% align="left" bgcolor="<% = PURCHASE_TABLE_TITLE %>" ><font color="white">店舗名</font></td>
		<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" >
			<select size="1" id="TenpoList" name="selTenpo" style="HEIGHT: 22px; WIDTH: 100%" onchange="">
				<%
				'HTML文作成
				'検索データ総数設定
				call asSetCombo(agstrTenpo)
				%>
			</select>
		</td>
		<td bgcolor="<% = PURCHASE_TABLE_FIELD %>" align=center width="25%"><input type="button" name="btnSearch" value="店舗名検索" style="width:75px"
		      onclick="csOpenTenpoSubWin('frmKensaku.selTenpo',frmKensaku.selKigyo.value);">
		</td>
	</tr>
<%
end sub
%>

<%
Sub asSetCombo(xArray)
'************************************************************************
'*  関数名　　: Sub asSetCombo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部のコンボセット
'*  引数　　　: xArray:表示データ, apstrCtlNm:ｺﾝﾄﾛｰﾙ名
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/05 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim xIdx
%>	
	<%
	for xIdx = 0 to clng(ubound(xArray,2))
	%>
		<option value=<%=xArray(0,xIdx)%>><%=xArray(1,xIdx)%></option>
	<%
	next
	 
end sub
%>

<%
Sub asSetYmd()
'************************************************************************
'*  関数名　　: asSetYmd() 
'*  版数　　　: 001
'*  機能概要　: 年月日コンボセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/05 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim apstrYear_First		'開始年
Dim apstrYear_Now       '現在の年
Dim apstrMonth_Now      '現在の月
Dim apstrDay_Now        '現在の日
Dim xIdx
	
	'年月日セット
	apstrYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))
    apstrYear_Now = DatePart("yyyy",now)
    apstrMonth_Now = DatePart("m",now)
    apstrDay_Now = DatePart("d",now)
%>	
    <tr>
		<td WIDTH="60px" bgcolor="<% = PURCHASE_TABLE_TITLE %>" nowrap>
			<font color="white">売上日</font>
		</td>
		<td noWrap HEIGHT="20px" bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="2">
			<!--年From-->
			<select size="1" name="selYearF" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiF();afChkYmdF();">
			<%
			for xIdx = apstrYear_First to  apstrYear_Now
				if xIdx = apstrYear_Now then	'システム年か？%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
					<option value="<%=xIdx%>"><%=xIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			<!--月From-->
			<select size="1" name="selMonthF" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiF();afChkYmdF();">
			<%
			for xIdx = 1 to  12
				if xIdx = apstrMonth_Now then	'システム月か？%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
					<option value="<%=xIdx%>"><%=xIdx%></option><%
				end if
			next 
			%>
			</select>
			月
			<!--日From-->
			<select size="1" name="selDayF" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiF();afChkYmdF();">
			<%
			for xIdx = 1 to  31
				if xIdx = apstrDay_Now then	%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
					<option value="<%=xIdx%>"><%=xIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<font id="YoubiF"></font>&nbsp;～　<br>
			<!--年To-->
			<select size="1" name="selYearT" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiT();afChkYmdT();">
			<%
			for xIdx = apstrYear_First to  apstrYear_Now
				if xIdx = apstrYear_Now then	'システム年か？%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
					<option value="<%=xIdx%>"><%=xIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			<!--月To-->
			<select size="1" name="selMonthT" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiT();afChkYmdT();">
			<%
			for xIdx = 1 to  12
				if xIdx = apstrMonth_Now then	'システム月か？%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
					<option value="<%=xIdx%>"><%=xIdx%></option><%
				end if			
			next 
			%>
			</select>
			月
			<!--日To-->
			<select size="1" name="selDayT" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiT();afChkYmdT();">
			<%
			for xIdx = 1 to  31
				if (xIdx = apstrDay_Now) then	%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
					<option value="<%=xIdx%>"><%=xIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<font id="YoubiT"></font>
		</td>
	</tr>
<%
end sub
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
'*  更新履歴　: 2001/02/13 Ver 001 版数を001とする  by 山本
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