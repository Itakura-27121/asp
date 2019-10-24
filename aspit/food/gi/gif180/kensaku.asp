<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  ファイル名　　: kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 顧客一覧の検索画面を作成
'*  備考　　　　　:
'*  更新履歴　	 : 2002/01/07 Ver 001 版数を001とする  by 宮城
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
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
		//社員番号　全角⇒半角
	function asToHankaku()
	{	
		<% call csFuncIsNumeric %>
		<% call csFuncToHankaku %>
		if (csFuncToHankaku(document.frmKensaku.txtKokyakuCD)==false){return false;}
		if (csFuncIsNumeric(document.frmKensaku.txtKokyakuCD)==false){return false;}
		
		//最新来店日
		if (frmKensaku.selSaishinYear.value!=0||frmKensaku.selSaishinMonth.value!=0||frmKensaku.selSaishinDay.value!=0){	
		<% csChkDate "frmKensaku.selSaishinYear", "frmKensaku.selSaishinMonth", "frmKensaku.selSaishinDay" %>
		if (afSysDateCompare(document.frmKensaku.selSaishinYear,document.frmKensaku.selSaishinMonth,document.frmKensaku.selSaishinDay)==false){return false};}
		
		return true;
	}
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
	function afGetYoubiSaishin()
	{
		<% csGetDayname "document.frmKensaku.selSaishinYear", _
						"document.frmKensaku.selSaishinMonth", _
						"document.frmKensaku.selSaishinDay","Saishin" %>
		return true;
	}
		//システム日付大小比較チェック
	function afSysDateCompare(xYear,xMonth,xDay)
	{
		var xSysDate = document.frmKensaku.hidSysHiduke.value;
		var xTaisyoTo;
		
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
			alert("システム日付以降は入力できません");
			return false;
		}
		return true;
	}
-->
</script>

</head>

<%
Dim aglngKigyoCd
Dim agstrSQL
Dim agTemp
Dim agintError
Dim agstrTenpoDataTbl()
Dim agstrTenpoDataCnt
Dim agintKbn

	call asMain()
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
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 宮城
'************************************************************************
	
	aglngKigyoCd = Session("wk_ComCD") 
		
	if afGetKbn = false then 
		call ErrorHTML
		exit Sub
	end if
	
	if afGetTenpo() = false then 
		call ErrorHTML
		exit Sub
	end if
	
	'HTML作成
	call asMakeHTML
	
End Sub

function afGetKbn
'************************************************************
'ファイル名	 ：function afGetKbn
'版数		 ：001
'機能概要	 ：店舗区分取得
'戻り値		 ：無し
'備考　　　　 :
'更新履歴　	 : 2002/01/08 Ver 001 版数を001とする  by 宮城
'*************************************************************
	afGetKbn = false
	
	agstrSQL = "SELECT 店舗区分 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCD & " AND 店舗CD = " & Session("WK_BrcCD")
	select case cfGetSearchData(agstrSQL,agTemp,True)	
	case SQL_SUCCESS
		agintKbn = agTemp
	case SQL_DATA_NONE
		agintError = 9999
		exit function
	case SQL_NG
		agintError = SQL_NG
		exit function
	end select
	
	afGetKbn = true
	
end function

function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/24 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrSql		'SQL文
Dim aplngTenpoCd	'店舗ｺｰﾄﾞ
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ

	afGetTenpo = false
	
	aplngTenpoCd = Session("wk_BrcCD")

	'店舗ﾏｽﾀからﾃﾞｰﾀ取得
	'店舗区分が「店舗」のみ
	agstrSQL = " SELECT 店舗CD,店舗名称" & _
			   " FROM M_店舗" & _
			   " WHERE 企業CD=" & aglngKigyoCd & " AND 店舗区分=0 "
			   			   
	'自店舗の店舗区分が「本部」の場合のみ全店舗表示
	if agintKBN = "0" then
		agstrSQL = agstrSQL & _
				   " and 店舗CD = " & aplngTenpoCd
	end if

	agstrSQL = agstrSQL & _
		   " ORDER BY 店舗CD" 
	
	select case cfMkArraySearchData(agstrSQL,agstrTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 9999
		exit function
	case SQL_SUCCESS
	end select

	afGetTenpo = true

End function

Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 宮城
'************************************************************************
dim apintIdx
dim apintyyyy
dim apintmm
dim apintd
dim apdate
%>
	<!--HTML本文開始-->
	<body onUnload="asWindowChk();">
	<form action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="450px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
    <tr>
		<td NOWRAP WIDTH="90px" bgcolor="<% = GI_TABLE_TITLE %>" >
		<font color="white">表示件数</font>
		</td>
		<td NOWRAP WIDTH="210px" bgcolor="<% = GI_TABLE_FIELD %>"  colspan="2">
			<select name="selKensu" style="WIDTH:45px">
				<option value=5>5</option>
				<option value=10 selected>10</option>
				<option value=15>15</option>
				<option value=20>20</option>
				<option value=25>25</option>
			</select>
			件
		</td>
		<td bgcolor="<% = GI_TABLE_FIELD %>" colspan="2">
				<input type="button" value="入力リセット" bgcolor="<% = GI_TABLE_FIELD %>" style="WIDTH: 100px" id="reset1" name="btnReset" 
				onclick="reset();">
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
			<font color="white">登録店舗</font>
		</td>
		<%if agintKBN <> "0" then%>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap>
				<select name="selTenpo" style="WIDTH: 150px">
					<option value="NOSELECT">選択無し</option>
				<%
					for apintidx=0 to ubound(agstrTenpoDataTbl,2)
				%>
					<option value="<% = agstrTenpoDataTbl(0,apintidx)%>"><% = agstrTenpoDataTbl(1,apintidx) %></option>
				<%
					next
				%>
				</select>
			</td>
		<%else%>
			<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap>
				<label><% = agstrTenpoDataTbl(1,0)%></label>
				<input type="hidden" name="selTenpo" value="<% = agstrTenpoDataTbl(0,0)%>">
			</td>
		<%end if%>
		<td  bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
			<font color="white">電話番号</font>
		</td>
		<td  bgcolor="<% = GI_TABLE_FIELD %>"  colspan="2">
			<input type="text" name="txtDenwa" maxlength="12" style="WIDTH: 150px">
		</td>
	</tr>
	<tr>
		<td  bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
			<font color="white">氏名</font>
		</td>
		<td bgcolor="<% = GI_TABLE_FIELD %>">
			*<input type="text" name="txtShimei" maxlength="20" style="WIDTH: 150px">*
		</td>
		<td  bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
			<font color="white">会社名</font>
		</td>
		<td bgcolor="<% = GI_TABLE_FIELD %>" colspan="2">
			*<input type="text" name="txtKaisya" maxlength="20" style="WIDTH: 150px">*
		</td>
	</tr>
	
	<tr>
		<td  bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
			<font color="white">顧客コード</font>
		</td>
		<td bgcolor="<% = GI_TABLE_FIELD %>">
			<input type="text" name="txtKokyakuCD" maxlength="8" style="text-align:right;WIDTH: 100px">
		</td>
		<td  bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
			<font color="white">法人・個人区分</font>
		</td>
		<td bgcolor="<% = GI_TABLE_FIELD %>" colspan="2">
			<select name="selHKKbn">
				<option value="9"></option>
				<option value="0">法人</option>
				<option value="1">個人</option>
			</select>
		</td>
	</tr>
	<tr>
		<td width="90px" bgcolor="<% = GI_TABLE_TITLE %>"><font color="white">最新来店日</font></td>
		<td bgcolor="<% = GI_TABLE_FIELD %>" colspan="2">
			<select name="selSaishinYear" onchange="afGetYoubiSaishin();">
				<option value=0></option>
			<%for apintIdx = datepart("yyyy",now) - 4 to datepart("yyyy",now)  %>
				<option value=<% = right("0000" & cstr(apintIdx),4) %>><%=apintIdx%></option>
			<%next%>
			</select>年
			<select name="selSaishinMonth" onchange="afGetYoubiSaishin();">
				<option value="0"></option>
			<%for apintIdx = 1 to 12%>
				<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
			<%next%>
			</select>月
			<select name="selSaishinDay" onchange="afGetYoubiSaishin();">
				<option value="0"></option>
			<%	for apintIdx = 1 to 31%>
				<option value=<% = right("00" & cstr(apintIdx),2) %>><%=apintIdx%></option>
			<%next%>	
			</select>日<label id="Saishin"></label></td>
		<td bgcolor="<% = GI_TABLE_FIELD %>" width="40px" colspan="2">
			<select name="selDaisyo">
				<option value="0">以前</option>
				<option value="1">以降</option>
			</select>
		</td>
	</tr>
	</table>		
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
	<INPUT type="hidden" name="hidPhase" value=0>
	<INPUT type="hidden" name="hidKensakuHoukou" value=0>
	<INPUT type="hidden" name="hidRcdNumber" value=0>
	<input type="hidden" name="hidSysHiduke" value="<% = format(now,"yyyymmdd") %>">
	</form>
	<script Language="JavaScript">
<!--
	//曜日名表示
	function afGetYoubiSaishin()
	{
		<% csGetDayname "document.frmKensaku.selSaishinYear", _
						"document.frmKensaku.selSaishinMonth", _
						"document.frmKensaku.selSaishinDay","Saishin" %>
		return true;
	}
-->
	</script>
	</body>
	</html>
<%
End Sub
%>
<%sub ErrorHTML
%>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center"><td NOWRAP align="center">
<center>
<%
select case agintError
case 9999
	%>
	<font color="red" ><strong>店舗マスタにデータが存在しませんでした<br></strong></font>
	<%
case SQL_NG
'データベースエラー処理
	%>
	<font color="red" ><strong>処理がタイムアウトになりました。時間をおいて再度実行してください<br></strong></font>
	<%
end select
%>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1>
</form>
</center>
</td></tr></table>
</body>
<SCRIPT Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
-->
</SCRIPT>
<%end sub%>