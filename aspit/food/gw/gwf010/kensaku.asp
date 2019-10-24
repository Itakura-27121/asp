
<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: データ送受信管理の検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/0/05 Ver 001 版数を001とする  by 白石
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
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
<link rel="StyleSheet" type="text/css" href="<% = DATA_STYLESHEET %>">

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
//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmSearch.DataFrom_Year","document.frmSearch.DataFrom_Month","document.frmSearch.DataFrom_Day","DataFrom" %>
	return true;
}
function afGetYoubiTo()
{
	<% csGetDayname "document.frmSearch.DataTo_Year","document.frmSearch.DataTo_Month","document.frmSearch.DataTo_Day","DataTo" %>
	return true;
}
-->
</script>
</head>

<%
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	

	
%>
	
	<center>
	<body onload="document.frmSearch.DataFrom_Year.focus();afCommandRedraw();afGetYoubiFrom();afGetYoubiTo();">
	<table>
	<tr>
	<td align="center">
		<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
		<p>
		<table>
		<tr><td>
			<table width="300px" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = DATA_TABLE_BORDERCOLOR %>" 
				bordercolordark="<% = DATA_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = DATA_TABLE_BORDERCOLORLIGHT %>">
				<%
					call asSet_DataHani
				%>
			</table>
		</td>
		<td>
			<table width="200px" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = DATA_TABLE_BORDERCOLOR %>" 
				bordercolordark="<% = DATA_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = DATA_TABLE_BORDERCOLORLIGHT %>">
				<%
					call asSet_DataBunrui
				%>
			</table>
		</td></tr>
		<tr>
		<td>
			<table width="200px" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = DATA_TABLE_BORDERCOLOR %>" 
				bordercolordark="<% = DATA_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = DATA_TABLE_BORDERCOLORLIGHT %>">
				<%
					call asSet_DataSiire
				%>
			</table>
		</td>
		<td>
			<input type="button" value="入力リセット" style="WIDTH: 80px" id="reset1" name="resClear" onclick="reset();afGetYoubiFrom();afGetYoubiTo();">
		</td>
		</tr>
		</table>
		</form>
    </td>
    </tr></table>
    </body>
    </center>
    </html>

	<%
end sub
%>

<%
Sub asSet_DataHani()
'************************************************************************
'*  関数名　　    : Sub asSet_DataHani() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件部の照会範囲日付データセット
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : デフォルト値：システム日付～システム日付
'*  更新履歴　    : 2001/03/05 Ver 001 版数を001とする  by 白石
'************************************************************************
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngIdx			'ループカウンタ

	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))	'システム年 - 1年
	aplngYear_Last = DatePart("yyyy",now)						'システム年 
%>	
	<tr>
	   <td nowrap width="80px" height="40px" bgcolor="<% = DATA_TABLE_TITLE %>" rowspan="2">
			<font color="white">照会範囲</font>
	   </td>
	   <td nowrap width="270px" HEIGHT="20px" bgcolor="<% = DATA_TABLE_FIELD %>">
	   <%'年Fromセット%>
			<select size="1" id="DataFrom_Year" name="DataFrom_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiFrom();">
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",now) then		'システム年%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option><%
				else
					%><option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
	   <%'月Fromセット%>
			<select size="1" id="DataFrom_Month" name="DataFrom_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
			<%
			for aplngIdx = 1 to  12
				if aplngIdx = DatePart("m",now) then	'システム月%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option><%
				else
					%><option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			月
			
	   <%'日Fromセット%>
			<select size="1" id="DataFrom_Day" name="DataFrom_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
			<%
			for aplngIdx = 1 to  31
				if aplngIdx = DatePart("d",now) then	'システム日%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option><%
				else
					%><option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<font id="DataFrom"></font>&nbsp;～　
		</td>
	</tr>
	<tr>
		<td nowrap width="270px" HEIGHT="20px" bgcolor="<% = DATA_TABLE_FIELD %>">   
	   <%'年Toセット%>
			<select size="1" id="DataTo_Year" name="DataTo_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiTo();">
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",now) then		'システム年%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option><%
				else
					%><option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
	   <%'月Toセット%>
			<select size="1" id="DataTo_Month" name="DataTo_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
			<%
			for aplngIdx = 1 to  12
				if aplngIdx = DatePart("m",now) then		'システム月%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option><%
				else
					%><option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			月
			
	   <%'日Toセット%>
			<select size="1" id="DataTo_Day" name="DataTo_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
			<%
			for aplngIdx = 1 to  31
				if aplngIdx = DatePart("d",now) then		'システム日%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option><%
				else
					%><option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<font id="DataTo"></font>
		</td>
	</tr>
	
	<%
end sub

Sub asSet_DataBunrui()
'************************************************************************
'*  関数名　　    : Sub asSet_DataBunrui() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件部の照会分類データセット
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : デフォルト値：選択なし
'*  更新履歴　    : 2001/03/05 Ver 001 版数を001とする  by 白石
'************************************************************************
%>	
	<tr>
	   <td nowrap width="80px" height="40px" bgcolor="<% = DATA_TABLE_TITLE %>" rowspan="2">
			<font color="white">処理分類</font>
	   </td>
	   <td nowrap width="120px" HEIGHT="20px" bgcolor="<% = DATA_TABLE_FIELD %>">
			<select size="1" id="DataBunrui" name="DataBunrui" style="HEIGHT: 25px; WIDTH: 120px">
				<option value="NOSELECT" selected>選択なし</option>
				<option value="1">企業食材ﾃﾞｰﾀ受信</option>
				<option value="2">出荷ﾃﾞｰﾀ受信</option>
				<option value="3">支払ﾃﾞｰﾀ送信</option>
				<option value="4">受注ﾃﾞｰﾀ送信</option>
			</select>


  	   </td>
	</tr>
	<tr>
		<td nowrap width="120px" HEIGHT="20px" bgcolor="<% = DATA_TABLE_FIELD %>">   
			<input type="checkbox" id="DataErrSel" name="DataErrSel" value="ErrOn">エラーのみ
		</td>
	</tr>	
	<%
end sub
Sub asSet_DataSiire()
'************************************************************************
'*  関数名　　    : Sub asSet_DataSiire() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件部の仕入先データセット
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : デフォルト値：選択なし
'*  更新履歴　    : 2001/03/05 Ver 001 版数を001とする  by 白石
'************************************************************************
	Dim asDbKigyoCnt 
	'データベース接続
	call cfConnectDatabase

    xStr = "SELECT 仕入先CD,仕入先略称 FROM M_企業仕入先 ORDER BY 仕入先CD"
    
 	objRS.Open xStr,objConn
%>	
	<tr>
	   <td nowrap width="80px" height="20px" bgcolor="<% = DATA_TABLE_TITLE %>" >
			<font color="white">仕入先名</font>
	   </td>
	   <td nowrap width="270px" HEIGHT="20px" bgcolor="<% = DATA_TABLE_FIELD %>">
			<select size="1" id="DataSiire" name="DataSiire" style="HEIGHT: 25px; WIDTH: 200px">
				<option value="NOSELECT" selected>選択なし</option>
<%			asDbKigyoCnt = 0
		    DO until objRS.EOF	
				asDbKigyoCnt = asDbKigyoCnt + 1	
%>	
				<option value="<%=objRS("仕入先CD")%>"><%= objRS("仕入先略称")%></option>
<%	
			objRS.movenext
			LOOP
%>
			</select>

  	   </td>
	</tr>
<%
	'データベース接続解除
	call cfCloseDatabase
'	ログ出力	2001/3/23 白石
	call csInsLog(0,xStr,asDbKigyoCnt,ERR.NUMBER,ERR.DESCRIPTION,True)

end sub
%>
<SCRIPT Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
-->
</SCRIPT>
