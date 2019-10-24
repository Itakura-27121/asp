<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名	: list.asp
'*  版数		: 003
'*  機能概要	: 検索画面を作成
'*  備考		:
'*  更新履歴	: 2001/02/13 Ver 001 ?A???d001?A?・?e  by ?c??
'*				: 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by ?N?c
'*				: 2006/06/19 Ver 6.6.20 優先出力コード、表示順の追加 by T.Yoshimura
'************************************************************************
	
	Dim aglngKigyoCd
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Buying_StyleSheet %>">
<script Language="JavaScript">
<!--

// ブラウザの戻るボタンを無効化
history.forward();

// 曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "frmSearch.selFrom_Y", "frmSearch.selFrom_M", "frmSearch.selFrom_D", "YoubiFrom" %>
	return true;
}
function afGetYoubiTo()
{
	<% csGetDayname "frmSearch.selTo_Y", "frmSearch.selTo_M", "frmSearch.selTo_D", "YoubiTo" %>
	return true;
}

// クッキー値を保存(command.aspから呼び出し)
function afjSetCookie()
{
	csSetCookie("gkr020_Disp", frmSearch.hidDisp.value);
	csSetCookie("gkr020_Sort", frmSearch.hidSort.value);
}


// クッキー保存値を取得
function afjGetCookie()
{
	var i;
	
	// 優先出力コード取得
	var xintDisp = csGetCookie("gkr020_Disp");
	if (xintDisp == "") {xintDisp = 1;}
	frmSearch.hidDisp.value = xintDisp;
	frmSearch.rdoDisp[0].checked = true
	for (i = 0; i < frmSearch.rdoDisp.length; i++) {
		frmSearch.rdoDisp[i].checked = (frmSearch.rdoDisp[i].value == xintDisp);
	}
	
	// 表示順取得
	var xintSort = csGetCookie("gkr020_Sort");
	if (xintSort == "") {xintSort = 1;}
	frmSearch.hidSort.value = xintSort;
	frmSearch.rdoSort[0].checked = true
	for (i = 0; i < frmSearch.rdoSort.length; i++) {
		frmSearch.rdoSort[i].checked = (frmSearch.rdoSort[i].value == xintSort);
	}
	
}

// 支払予定日チェック(command.aspから呼び出し)
function afShiharaiYoteiChk()
{
	// 妥当チェック
	<% csChkDate "frmSearch.selFrom_Y", "frmSearch.selFrom_M", "frmSearch.selFrom_D" %>
	<% csChkDate "frmSearch.selTo_Y", "frmSearch.selTo_M", "frmSearch.selTo_D" %>
			     
	// 支払予定日(From,To)大小比較チェック
	<% csDatecompare "frmSearch.selFrom_Y", "frmSearch.selFrom_M", "frmSearch.selFrom_D", _
					 "frmSearch.selTo_Y", "frmSearch.selTo_M", "frmSearch.selTo_D"%>

	// 支払予定日(From)大小比較チェック(システム日付との比較)
	<% csDatecompare "frmSearch.hidSysYear", "frmSearch.hidSysMonth", "frmSearch.hidSysDay", _
					 "frmSearch.selFrom_Y", "frmSearch.selFrom_M", "frmSearch.selFrom_D" %>

	return true;
}

-->
</script>
</head>

<%
	'クッキー値操作
	Call csGetCookie
	Call csSetCookie
	
	'メイン
	Call asMain
%>

<%
Sub asMain()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'引継情報を変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	
	'検索画面HTMLを作成
	Call asMakeHTML
	
End Sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名      : Sub asMakeHTML()
'*  版数        : 001
'*  機能概要    : 検索条件部のHTML作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : 2001/02/13 Ver 001 版数を001とする  by 田中
'*              : 2001/05/21 Ver 002 デフォルト値を変更  by 田中
'*				: 2006/06/19 Ver 6.6.20 優先出力コード、表示順の追加、入力リセットの移動 by T.Yoshimura
'************************************************************************
	Dim xIdx
	Dim xintY
	Dim xintM
	Dim xintD
	Dim xintY_To
	Dim xintM_To
	Dim xintD_To
	
	'システム日付取得
	xintY = CInt(DatePart("yyyy", Now))
	xintM = CInt(DatePart("m", Now))
	xintD = CInt(DatePart("d", Now))
	xintY_To = CInt(DatePart("yyyy", DateAdd("d", -1, DateAdd("m", 1, Now))))
	xintM_To = CInt(DatePart("m", DateAdd("d", -1, DateAdd("m", 1, Now))))
	xintD_To = CInt(DatePart("d", DateAdd("d", -1, DateAdd("m", 1, Now))))
	
%>

<body onload="frmSearch.selFrom_Y.focus();afGetYoubiFrom();afGetYoubiTo();afjGetCookie();">
<center>
<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<table width="430px" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = BUYING_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = BUYING_TABLE_BORDERCOLORLIGHT %>">
	<%'支払予定日From、入力リセットボタン%>
	<tr>
		<td nowrap width="80px" bgcolor="<% = BUYING_TABLE_TITLE %>" rowspan="2">
		 	<font color="white">支払予定日</font>
		</td>
		
		<td nowrap width="270px" bgcolor="<% = BUYING_TABLE_FIELD %>">
			<select size="1" name="selFrom_Y" onChange="afGetYoubiFrom();" style="width:55px;">
				<%For xIdx = xintY To xintY + 2%>
				<option value="<%=xIdx%>" <%If xIdx = xintY Then Response.Write("selected") End If%>><%=xIdx%></option>		
				<%Next%>
			</select>年
			<select size="1" name="selFrom_M" onChange="afGetYoubiFrom();" style="width:40px;">
				<%For xIdx = 1 To 12%>
				<option value="<%= Right("0" & xIdx, 2)%>" <%If xIdx = xintM Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%Next%>
			</select>月
			<select size="1" name="selFrom_D" onChange="afGetYoubiFrom();" style="width:40px;">
				<%For xIdx = 1 To 31%>
				<option value="<%= Right("0" & xIdx, 2)%>" <%If xIdx = xintD Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%Next%>
			</select>日
			<font id="YoubiFrom"></font>&nbsp;～　
		</td>
		<td nowrap width="80px" bgcolor="<% = BUYING_TABLE_FIELD %>" rowspan="4">
			<input type="button" value="入力リセット" style="height:26px; width:100%" onclick="reset();afGetYoubiFrom();afGetYoubiTo();afjGetCookie();" name="btnReset">
		</td>
	</tr>
	<%'支払予定日To%>
	<tr>
		<td nowrap bgcolor="<% = BUYING_TABLE_FIELD %>">   
			<select size="1" name="selTo_Y" onChange="afGetYoubiTo();" style="width:55px;">
				<%For xIdx = xintY To xintY + 2%>
				<option value="<%=xIdx%>" <%If xIdx = xintY_To Then Response.Write("selected") End If%>><%=xIdx%></option>		
				<%Next%>
			</select>年
			<select size="1" name="selTo_M" onChange="afGetYoubiTo();" style="width:40px;">
				<%For xIdx = 1 To 12%>
				<option value="<%= Right("0" & xIdx, 2)%>" <%If xIdx = xintM_To Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%Next%>
			</select>月
			<select size="1" name="selTo_D" onChange="afGetYoubiTo();" style="width:40px;">
				<%For xIdx = 1 To 31%>
				<option value="<%= Right("0" & xIdx, 2)%>" <%If xIdx = xintD_To Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%Next%>
			</select>日
			<font id="YoubiTo"></font>
		</td>
	</tr>
	<%'優先出力コード%>
	<tr>
		<td nowrap bgcolor="<% = BUYING_TABLE_TITLE %>">
			<font color="white">優先出力コード</font>
		</td>
		<td nowrap bgcolor="<% = BUYING_TABLE_FIELD %>">
			<input type="hidden" value="1" name="hidDisp">
			<input type="radio" value="1" name="rdoDisp" onclick="frmSearch.hidDisp.value=1" checked>仕入先コード
			<input type="radio" value="2" name="rdoDisp" onclick="frmSearch.hidDisp.value=2">自社仕入先コード
		</td>
	</tr>
	<%'表示順%>
	<tr>
		<td nowrap bgcolor="<% = BUYING_TABLE_TITLE %>">
			<font color="white">表示順</font>
		</td>
		<td nowrap bgcolor="<% = BUYING_TABLE_FIELD %>">
			<input type="hidden" value="1" name="hidSort">
			<input type="radio" value="1" name="rdoSort" onclick="frmSearch.hidSort.value=1" checked>支払予定日
			<input type="radio" value="2" name="rdoSort" onclick="frmSearch.hidSort.value=2">仕入先コード
		</td>
	</tr>
	</table>
	<%'hidden項目%>
	<input type="hidden" name="hidKigyoCd"  value="<%= aglngKigyoCd%>">
	<input type="hidden" name="hidSysYear"  value="<%= xintY%>">
	<input type="hidden" name="hidSysMonth" value="<%= xintM%>">
	<input type="hidden" name="hidSysDay"   value="<%= xintD%>">
</form>
</body>
</center>
</html>	
<%
End Sub
%>