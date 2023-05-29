<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : pop.asp
'*  版数            : 1.0.0
'*  機能概要        : 店舗毎単価設定ウィンドウを表示
'*  備考            :
'*  更新履歴        : Rev 23.05.24 V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 山下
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
	<title>店舗毎単価設定</title>
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">	
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
<%
Dim agSyokuzaiId        '食材ID


	'メイン
	call asMain
	
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 23.05.24 V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 山下
'************************************************************************


%>
<body>
	<div style="margin: 20px">
		<table width="340px" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
				bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td nowrap width="90px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">食材コード</FONT>
				</td>
				<td nowrap width="250px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<!--食材コードの値-->
				</td>
			</tr>
			<tr>
				<td nowrap width="90px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">食材名称</FONT>
				</td>
				<td nowrap width="250px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<!--食材名称の値-->
				</td>
			</tr>
			<tr>
				<td nowrap width="90px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">規格</FONT>
				</td>
				<td nowrap width="250px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<!--規格の値-->
				</td>
			</tr>
			<tr>
				<td nowrap width="90px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">相場品区分</FONT>
				</td>
				<td nowrap width="250px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<!--相場品区分の値-->
				</td>
			</tr>
			<tr>
				<td nowrap width="90px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">更新条件新単価開始日</FONT>
				</td>
				<td nowrap width="250px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<!--更新条件新単価開始日の値-->
				</td>
			</tr>
		</table>
	</div>
	<center>
	<!--店舗毎単価の明細表示-->
		<div style="margin: 20px">
		<!--見出し・明細部-->
		<!--明細項目表示-->
		<TABLE  ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
			   bordercolor		="<% = MASTER_TABLE_BORDERCOLOR %>" 
			   bordercolordark	="<% = MASTER_TABLE_BORDERCOLORDARK %>" 
			   bordercolorlight	="<% = MASTER_TABLE_BORDERCOLORLIGHT %>"
			   WIDTH="90%">

			<TR>
				<TD noWrap width="10%" height="14px" align="center" rowspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">店舗コード</FONT>
				</TD>
				<TD noWrap width="28%" height="14px" align="center" rowspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">店舗名称</FONT>
				</TD>
				<TD noWrap width="8%" height="14px" align="center" rowspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">新単価<br>開始日</FONT>
				</TD>
				<TD noWrap width="8%" height="14px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">本部単価</FONT>
				</TD>
				<TD noWrap width="8%" height="14px" align="center" rowspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">本部変更後<br>単価</FONT>
				</TD>
				<TD noWrap width="8%" height="14px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">店舗単価</FONT>
				</TD>
				<TD noWrap width="8%" height="14px" align="center" rowspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">店舗変更後<br>単価</FONT>
				</TD>
			</TR>
			<TR>
				<TD noWrap width="8%" height="14px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">本部新単価</FONT>
				</TD>
				<TD noWrap width="8%" height="14px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">店舗新単価</FONT>
				</TD>
			</TR>			
		</TABLE>
		</div>
		
		<!--明細を表示する-->

		<div>
		<!--ボタンの表示-->
		<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
		<tr align="center">
			<td>
				<input type="button" name="btnUpdate" id="btnUpdate" style="HEIGHT: 25px; WIDTH: 110px" 
				 value="更新" onclick="<!--更新処理-->;">
			</td>
			<td>
				<input type="button" name="reset1" id="reset1" style="HEIGHT: 25px; WIDTH: 110px"
				 value="入力リセット" onclick="<!--入力リセット処理-->;">
			</td>
			<td>
				<input type="button" name="close1" id="close1" style="HEIGHT: 25px; WIDTH: 110px"
				 value="閉じる" onclick="<!--閉じる処理-->;">
			</td>
		</tr>
		</table>
		</div>
		
	</center>
</body>
</html>
<%
end Sub
%>