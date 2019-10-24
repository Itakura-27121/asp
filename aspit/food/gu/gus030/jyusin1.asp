
<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : sousin1.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 受信選択画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/13 Ver 001 版数を001とする  by 白石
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
<link rel="StyleSheet" type="text/css" href="<% = SELLING_STYLESHEET %>">
<%
	Dim  asDbKigyoCnt
	call asMeisaiHTML
%>
<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: データ受信のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 白石
'*  　　　　　: 2005/01/06 Ver 002 年月コンボの設定変更  by toho大森
'************************************************************************
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngIdx			'ループカウンタ

	'年始め、終わりセット
'	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",5,now))	'システム年 +5年
'	aplngYear_First = DatePart("yyyy",now)					'システム年 
	aplngYear_First = DatePart("yyyy",Dateadd("yyyy",-1,now))	'システム年 -1年
	aplngYear_Last =  DatePart("yyyy",Dateadd("yyyy",1,now))	'システム年 +1年
	
	'データベース接続
	call cfConnectDatabase
	'SQL文作成
	xStr ="select M_企業選択.仕入先CD,M_企業選択.企業CD,M_企業.企業略称 from M_企業選択 ,M_企業" 
	xStr = xStr & " where M_企業選択.仕入先CD = " & Session("wk_ComCD") & "and M_企業選択.企業CD = M_企業.企業CD" 

	objRS.Open xStr,objConn
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
%>
		<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center">
		<td nowrap align="center">
		<center>
		<font color="red" size="4"><strong>対象となる企業が選択されてません</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
<%
	else
	'正常処理
		'HTML作成
%>
		<BODY>
		<form action="jyusin2.asp" method="post" name="frmJyusin" target="fraMeisai" >
		<br><br><br><br><br><br>
		<center>
		<table border="1" cellspacing="1" cellpadding="2" 
			bordercolor=<% = SELLING_TABLE_BORDERCOLOR %> 
			bordercolordark=<% = SELLING_TABLE_BORDERCOLORDARK %> 
				bordercolorlight=<% = SELLING_TABLE_BORDERCOLORLIGHT %>>
			<tr>
				<td bgcolor="<% = SELLING_TABLE_TITLE %>" width=100px height=12px nowrap>
					<font color="white">企業</font>
				</td>
				<td colspan="3" nowrap bgcolor="<% = SELLING_TABLE_FIELD %>"  height=12px width=200px>
					<select size="1" id="DataBunrui" name="DataBunrui" style="HEIGHT: 25px; WIDTH: 160px">
<%
					asDbKigyoCnt = 0
					Do UNTIL objRS.EOF
						asDbKigyoCnt = asDbKigyoCnt + 1
%>
						<option value="<%=objRS("企業CD")%>"><%=objRS("企業略称")%></option>
<%
					objRS.MoveNext			
					loop
%>
					</select>
				</td>
			</tr>
			<tr>
				<td bgcolor="<% = SELLING_TABLE_TITLE %>" width=100px height=12px nowrap>
					<font color="white">対象年月</font>
				</td>
				<td colspan="3" nowrap bgcolor="<% = SELLING_TABLE_FIELD %>"  height=12px width=200px>
					<select size="1" id="Data_Year" name="Data_Year" style="HEIGHT: 20px; WIDTH: 55px" >
<%
					for aplngIdx = aplngYear_First to  aplngYear_Last
						if aplngIdx = DatePart("yyyy",now) then		'システム年%>
							<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
<%						else	%>
							<option value=<%=aplngIdx%>><%=aplngIdx%></option>
<%						end if			
					next 
%>
					</select>年
					<select size="1" id="Data_Month" name="Data_Month" style="HEIGHT: 20px; WIDTH: 40px" >
<%
					for aplngIdx = 1 to  12
						if aplngIdx = DatePart("m",now) then	'システム月%>
							<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
<%						else	%>
							<option value=<%=aplngIdx%>><%=aplngIdx%></option>
<%						end if			
					next 
%>
					</select>月
				</td>
			</tr>
		</table>
		<br><br>
		<input type="submit" value="ダウンロード" style="HEIGHT: 25px; WIDTH: 110px" id=submit1 name=submit1 >
		<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput"></td>
		</center>
		</form>
		</BODY>
		</html>
<%
	end if
	call cfCloseDatabase
'	ログ出力	2001/3/23 白石
	call csInsLog(0,xStr,asDbKigyoCnt,ERR.NUMBER,ERR.DESCRIPTION,True)

End sub
%>
<SCRIPT Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
-->
</SCRIPT>
