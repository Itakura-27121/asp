<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : 検索画面を表示
'*  備考        :
'*  更新履歴    : 2000/02/22 Ver 001 ?A???d001?A?・?e  by ???{
'*              : 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by ?N?c
'*              : 2010/08/04 Ver 003 表示区分追加 by 樋野
'*              : Rev 21.10.26 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//検索画面初期時のコマンド画面、明細画面の変更処理
function afCommandRedraw()
{
	parent.fraCommand.location.href="command.asp";
	parent.fraMeisai.location.href="../null.asp";
}

function afGetCookie() {
	var apIdx;
	var jchecked;
	
	jchecked = csGetCookie("DefaultHyojiKbn");
	for (apIdx = 0; apIdx < frmSearch.rdoHyojiKbn.length; apIdx++) {
		if (frmSearch.rdoHyojiKbn[apIdx].value == jchecked) {
			frmSearch.rdoHyojiKbn[apIdx].checked = true;
		}
	}

}

function asReset() {
	frmSearch.reset();
}

-->
</script>
</head>

<%
	
	Dim agstrShiiresakiMData()	'仕入先Mデータ
	Dim aglngShiiresakiCd		'引継仕入先コード
	dim agstrUserId				'引継ﾕｰｻﾞID
	Dim aglngTotalData			'検索データ総数
	Dim agblnResultFlg			'検索結果フラグ
	Dim aglngHyojiFlg			'表示フラグ


	Call csGetCookie
	call csSetCookie
	
	'メイン
	call Main

Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納
	aglngShiiresakiCd = Session("wk_ComCD")
	agstrUserId = Session("LogonID")

	'表示区分の表示有無を判定する
	if afSelect_HyojiKbn() = false then exit sub

%>
	<center>
	<body onload="document.frmSearch.Shime_Year.focus();afCommandRedraw();<%if aglngHyojiFlg = 1 then%>afGetCookie();<%end if%>">
	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidShiiresakiCd" value="<%=aglngShiiresakiCd%>">
	<input type="hidden" name="hidUserId" value="<%=agstrUserId%>">
	
	<p>
	<table height="90%" width="100%" valign="middle" align=center><tr><td>
	<table WIDTH="365px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = BUYING_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = BUYING_TABLE_BORDERCOLORLIGHT %>">
	<tr>
<%	
	'締年月	
		call asSet_ShimeYM 
%>	
		<td bgcolor="<%= BUYING_TABLE_FIELD %>" style="width:100%">		
			<input type="reset" value="入力リセット" style="WIDTH: 80px" id="reset1" name="resClear" 
			onclick="asReset();<%if aglngHyojiFlg = 1 then%>afGetCookie();<%end if%>">
		</td>	
	</tr>

<%		
	'表示区分
	if aglngHyojiFlg = 1 then	
%>
		<tr>
			<td nowrap width="65px" bgcolor="<%= BUYING_TABLE_TITLE %>">
				<font color="white">表示区分</font>
			</td>
			<td nowrap width="300px" bgcolor="<%= BUYING_TABLE_FIELD %>" colspan="2">
				<input type="radio" name="rdoHyojiKbn" value="0" checked>全て
				<input type="radio" name="rdoHyojiKbn" value="1">本締
				<input type="radio" name="rdoHyojiKbn" value="2">仮締
			</td>
		</tr>
<%		
	end if
%>
	</table>	
		<INPUT type="hidden" name="hidHyojiFlg" value="<%=aglngHyojiFlg%>">
	</td></tr></table>
	</form>
	</center>
	</body>
	</html>
<%
end sub
%>

<%
Sub asSet_ShimeYM()
'************************************************************************
'*  関数名　　: Sub asSet_ShimeYM() 
'*  版数　　　: 002
'*  機能概要　: 検索条件部の締年月データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: デフォルト値：システム日付～システム日付の1ヶ月後
'*  更新履歴　: 2000/02/07 Ver 001 版数を001とする  by 中本
'*			  : 2010/08/04 Ver 002 表示区分追加 by 樋野
'************************************************************************
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngIdx			'ループカウンタ

	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-2,now))
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",2,now))
%>	
	<td NOWRAP WIDTH="65px" HEIGHT="20px" bgcolor="<% = BUYING_TABLE_TITLE %>">
		<font color="white">締年月</font>
	</td>
	<td noWrap width="220px" HEIGHT="20px" bgcolor="<% = BUYING_TABLE_FIELD %>">
	<%'年Fromセット%>
		<select id="Shime_Year" name="Shime_Year" style="HEIGHT: 20px; WIDTH: 55px">
		<%
		for aplngIdx = aplngYear_First to  aplngYear_Last
			if aplngIdx = DatePart("yyyy",now) then	'システム年か？%>
				<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
			<%else%>
				<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
			end if			
		next 
		%>
		</select>
		年
			
<%'月Fromセット%>
		<select id="Shime_Month" name="Shime_Month" style="HEIGHT: 20px; WIDTH: 40px">
		<%
		for aplngIdx = 1 to  12
			if aplngIdx = DatePart("m",now) then	'システム月か？%>
				<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
			<%else%>
				<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
			end if			
		next 
		%>
		</select>
		月
	</td>
<%
end sub
%>

<%
function afSelect_HyojiKbn()
'************************************************************************
'*  関数名　　: function afSelect_HyojiKbn() 
'*  版数　　　: 001
'*  機能概要　: 表示区分
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/04 Ver 001 版数を001とする  by 樋野
'************************************************************************
	Dim apShiiresakiTotalData	'仕入先マスタ取得件数

	afSelect_HyojiKbn = false

	'HTML作成		
	xStr = "SELECT isnull(買掛締承認区分,0)  FROM M_企業仕入先 "
	xStr = xStr & "WHERE ((仕入先CD)=" & aglngShiiresakiCd & ") "

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,apShiiresakiTotalData,agstrShiiresakiMData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_ShiiresakiNM(SQL_DATA_NONE)
		exit function
	case SQL_NG
		'エラー時、ログ出力
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gkr100")
		'Dbエラー時処理
		call asErrorHTML_ShiiresakiNM(SQL_NG)
		exit function
	end select
	
	Dim xIdx
	aglngHyojiFlg = 0
	For xIdx = 0 To (apShiiresakiTotalData - 1)
		If agstrShiiresakiMData(0,xIdx) <> "0" Then
			aglngHyojiFlg = 1
		End If	
	Next

	afSelect_HyojiKbn = true

end function
%>