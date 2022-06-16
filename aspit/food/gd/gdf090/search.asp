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
'*  ファイル名	    : search.asp
'*  版数			: 001
'*  機能概要		: 検索条件表示
'*  備考			:
'*  更新履歴　　	: 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'*                  : Rev 22.6.16　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//表示件数セット
function asSetCookie(jKensu){
	csSetCookie("DefaultKensu",jKensu);
}

//デフォルト表示件数の取得
function asSetKensu(){
	var jKensu = csGetCookie("DefaultKensu");
	if (jKensu==""){jKensu=10;}
		
	frmSearch.selHyoujiKensuList.value=jKensu;
}


//-->
</script>

<%
	Call csSetCookie
	Call csGetCookie

	Dim apdateDafault	'初期表示年月
	Dim apintHyoujiKensu

   Call Main
   

Sub Main()
'************************************************************************
'*  関数名		: Main
'*  版数		: 001
'*  機能概要	: ﾒｲﾝ処理
'*  備考		:
'*  更新履歴　  : 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xTemp()

	xSql = "SELECT 今回支払年月 FROM D_請求ｺﾝﾄﾛｰﾙ WHERE ID=0"

	Select case cfMkArraySearchData(xSql,xCnt,xTemp,True)
	Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
		Call asDisplayMsg(1)
		Exit Sub
	Case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "Main(search.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
		Call asDisplayMsg(99)
		Exit Sub
	End Select
	
	apdateDafault = xTemp(0,0)
	apintHyoujiKensu = Request("selHyoujiKensuList")
	
	'HTML表示
	Call asEditHTML
	
End Sub

Sub asEditHTML()
'************************************************************************
'*  関数名		: asEditHTML
'*  版数		: 001
'*  機能概要	: HTML表示
'*  備考		:
'*  更新履歴　  : 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************
	Dim xIdx
%>	
<body onload="asSetKensu();">
	<form action="list.asp" method="post" name="frmSearch" target="fraList" onsubmit="return false">
	<table width="100%" height="100%">
	<tr>
		<td align="center" valign="middle">
			<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
			<tr height="23px">
				<td NOWRAP WIDTH="70px" bgcolor="<% = GD_TABLE_TITLE %>" >
					<font color="white">表示件数</font></td>
				<td noWrap WIDTH="200px" bgcolor="<% = GD_TABLE_FIELD %>">
					<select size="1" name="selHyoujiKensuList" style="WIDTH:45px"> <!-- onchange="asSetCookie(this.value)"> -->
					<%
					For xIdx=5 To 50 Step 5
						If xIdx=CInt(apintHyoujiKensu) Then%>
						<option value="<%=xIdx%>" selected><%=xIdx%></option>
					<%	Else%>
						<option value="<%=xIdx%>"><%=xIdx%></option><%
						End If
					Next
					%>
					</select>件</td>
				<td NOWRAP bgcolor="<% = GD_TABLE_TITLE %>" width="50px">
					<font color="white">ｺｰﾄﾞ</font></td>
				<td noWrap bgcolor="<% = GD_TABLE_FIELD %>" width="200px" >
					<input type="text" name="txtCdF" style="WIDTH:80px" maxlength="8">～
					<input type="text" name="txtCdT" style="WIDTH:80px" maxlength="8"></td>
				<td noWrap bgcolor="<% = GD_TABLE_FIELD %>" rowspan="3" align="center" valign="middle">
					<input type="button" value="リセット" style="WIDTH: 60px" name="resClear" onclick="reset();asSetKensu();"></td>
			</tr>
			<tr height="23px">
				<td NOWRAP bgcolor="<% = GD_TABLE_TITLE %>" >
					<font color="white">支払年月</font></td>
				<td noWrap bgcolor="<% = GD_TABLE_FIELD %>">
					<%'年Fromセット%>
					<select name="selYear" style="HEIGHT: 20px; WIDTH: 55px">
					<%
					For xIdx = CInt(left(apdateDafault,4))-1 To CInt(left(apdateDafault,4))+1
						If xIdx = CInt(left(apdateDafault,4)) Then	%>
							<option value="<%=xIdx%>" selected><%=xIdx%></option>
					<%	Else%>
							<option value="<%=xIdx%>"><%=xIdx%></option><%
						End If			
					Next
					%>
					</select>年
					<%'月Fromセット%>
					<select name="selMonth" style="HEIGHT: 20px; WIDTH: 40px">
					<%
					For xIdx = 1 To 12
						If xIdx = CInt(right(apdateDafault,2)) Then%>
							<option value="<%=cfZeroFmt(xIdx,2)%>" selected><%=xIdx%></option>
					<%	Else%>
							<option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option><%
						End If			
					Next 
					%>
					</select>月</td>
				<td NOWRAP bgcolor="<% = GD_TABLE_TITLE %>">
					<font color="white">名称</font></td>
				<td noWrap bgcolor="<% = GD_TABLE_FIELD %>" >
					＊<input type="text" name="txtLikeName" style="WIDTH:200px" maxlength="30">＊</td>
			</tr>
			<tr height="23px">
				<td nowrap bgcolor="<%= GD_TABLE_TITLE %>">
					<font color="white">支払処理</font></td>
				<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
					<input type="radio" name="rdoShimeKbn" value="1" checked>本集計処理
					<input type="radio" name="rdoShimeKbn" value="0">仮集計処理</td>

				<td NOWRAP bgcolor="<% = GD_TABLE_TITLE %>">
					<font color="white">処理</font></td>
				<td noWrap bgcolor="<% = GD_TABLE_FIELD %>">
					<input type="radio" name="rdoSyori" value="0" checked>未
					<input type="radio" name="rdoSyori" value="1">済
					<input type="radio" name="rdoSyori" value="2">全て</td>
			</tr>
			</table>
		</td>
	</tr>
	<input type="hidden" name="hidPhase" value="0">
	</table>
	</center>
	</form>
</body>
</html>
<%
End sub
%>

<%
Sub asDisplayMsg(pErr)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************
Dim xMsg

	Select Case pErr
	Case 1
		xMsg = "請求コントロールマスタが登録されていません"
	Case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
	
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=xMsg%></strong></font>
				</center>
			</td>
		</tr>
	</table>
</body>
</html>
<%
End Sub
%>
