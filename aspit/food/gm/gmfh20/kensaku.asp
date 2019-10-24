<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/08/26 Ver 001 版数を001とする  by 神田
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="const.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=MASTER_STYLESHEET%>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>


<%

Dim apstrData()		'企業ﾃﾞｰﾀ
Dim apintCnt		'企業ﾃﾞｰﾀ数
Dim selKigyo		'select部
Dim apintIdx		'ｶｳﾝﾀ

	'メイン
	Call asMain


Sub asMain()
	
	'企業ﾃﾞｰﾀ取得
	If afSetKigyo = False Then Exit Sub
%>
<center>
<body>
	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<table>
	<tr>
	<td align="center">
		<tr><td></td></tr>
		<table width="380px" border="1" cellspacing="1" cellpadding="2" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" 
			bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
			
			<!--表示件数・入力リセット表示-->
			<tr>
				<td nowrap width="80px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">企業名</font>
				</td>
				<td nowrap width="210px" align="left" bgcolor="<%=MASTER_TABLE_FIELD%>">
					<select size="5" name="selKigyo" style="width:100%" multiple>
					<option value="NoSelected" selected>選択なし</option>
					<%for apintIdx=0 to ubound(apstrData,2)%>
					<option value="<%=apstrData(0,apintIdx)%>"><%=apstrData(1,apintIdx)%></option>
					<%next%>
				</select>
				</td>	
				<td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>" width="90px" align="center">
					<input type="button" value="企業検索" style="HEIGHT:20px; WIDTH:80px" id="btnKensaku" name="btnKensaku"
						onclick="csOpenKigyoSubWin('frmSearch.selKigyo');">
				</td>
			</tr>
			<!--hidden項目-->
			<input type="hidden" name="hidGyoshaCd"		value="<%=Request("hidGyoshaCd")%>">	<%'業者ｺｰﾄﾞ%>
			<input type="hidden" name="hidGSyokuzaiCD"	value="<%=Request("hidGSyokuzaiCD")%>">	<%'業者食材ｺｰﾄﾞ%>
			<%for apintIdx=0 to ubound(apstrData,2)%>
			<input type="hidden" name="hidAllKigyoCd"	value="<%=apstrData(0,apintIdx)%>">		<%'全企業ｺｰﾄﾞ%>
			<%next%>
			<input type="hidden" name="hidPhase"		value="<%=G_CON_SHINKI%>">				<%'ﾌｪｰｽﾞ%>
		</table>
	</td>
	</tr>
    </table>
    </form>
</body>
</center>
</html>

<%
End Sub
%>

<%
Function afSetKigyo()
'************************************************************************
'*  関数名　　: Function afSetKigyo()
'*  版数　　　: 001
'*  機能概要　: 業者と取引のある企業ﾃﾞｰﾀを取得
'*  引数　　　: 無し
'*  戻り値　　: True :ﾃﾞｰﾀ取得成功
'*			  : False:ﾃﾞｰﾀ取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/08/26 Ver 001 版数を001とする  by 神田
'************************************************************************
	Dim xSql	'SQL文
	Dim xResult	'検索結果
	
	afSetKigyo = False
	
	'■■SQL文■■
	xSql = ""
	xSql = xSql & " SELECT M_企業仕入先.企業CD,M_企業.企業名称"
	xSql = xSql & " FROM M_企業仕入先"
	xSql = xSql & " INNER JOIN M_企業"
	xSql = xSql & " ON M_企業仕入先.企業CD = M_企業.企業CD"
	xSql = xSql & " WHERE M_企業仕入先.仕入先CD =" & Request("hidGyoshaCd")
	xSql = xSql & " ORDER BY M_企業仕入先.企業CD"
	
	'■■検索データの取得■■
	xResult = cfMkArraySearchData(xSql,apintCnt,apstrData,True)
	
	Select Case xResult
	Case SQL_DATA_NONE	'ﾃﾞｰﾀ無し処理	
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function
		
	Case SQL_NG 		'ｴﾗｰ時
		Call asErrorHTML(SQL_NG)
		Exit Function
		
	End Select
	
	afSetKigyo = True

End Function
%>

<%
call csOpenKigyoSubWin()
%>

<%
Sub asErrorHTML(xErrorCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: xErrorCd :ｴﾗｰｺｰﾄﾞ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/26 Ver 001 版数を001とする  by 神田
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError(jErrorCd)
	{
		top.location.href = "error.asp?ErrorCd=" + jErrorCd;
	}
	-->
	</script>
	<body OnLoad="GotoError(<%=xErrorCd%>);"></body>
<%
End Sub
%>