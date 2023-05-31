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
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
	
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
Dim agSyokuzaiName      '食材名称
Dim agKikaku            '規格
Dim agSoubahin          '相場品区分
Dim agTankaFromDate     '新単価開始日

Dim agstrSQL            'SQL文

Dim apblnConst_DebugMode    'デバッグモード

apblnConst_DebugMode = False
agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)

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

	
	'フィールド項目セット
	agSyokuzaiId = Request("hidSyokuzaiId")
	agTankaFromDate = Request("hidTankaFromNen") & "/" & right("00" & Request("hidTankaFromTuki"),2) & "/" & right("00" & Request("hidTankaFromHi"),2)

	'明細上部データ取得
	Call asSyokuzaiGetData(agSyokuzaiId)
	
	'明細データ取得
	Call asGetData()
	
	'HTML表示
	Call asEditHTML()
	
End Sub
%>

<%
sub asSyokuzaiGetData(apSyokuzaiId)
'************************************************************************
'*  関数名　　: sub afGetData()
'*  版数　　　: 001
'*  機能概要　: M_業者企業食材よりデータ取得
'*  引数　　　: apSyokuzaiId 食材ID
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2023/05/30 Ver 001 版数を001とする  by 山下
'************************************************************************
	Dim xParameterList
	Dim apTempCnt
	Dim apTempTbl()

	'データベース接続
	call cfConnectDatabase
	
	
	Set xParameterList = New ParameterList
	'SQL文作成
	agstrSQL = "SELECT 業者食材名称,規格,相場品区分 "
	agstrSQL = agstrSQL & "FROM M_業者企業食材 "
	agstrSQL = agstrSQL & "WHERE 業者食材CD = ? " 
	Call xParameterList.AddVarchar(apSyokuzaiId, 13)   '食材ID:Varchar(13)

	Select Case cfMkArraySearchData_Param(agstrSQL, xParameterList, apTempCnt, apTempTbl, "asSyokuzaiGetData(pop.asp)", SESSION("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
	    Set xParameterList = Nothing
		Exit Sub
	Case Else
	    agSyokuzaiName = apTempTbl(0,0)
	    agKikaku = apTempTbl(1,0)
	    agSoubahin = apTempTbl(2,0)
	End Select
	
	Set xParameterList = Nothing
	
	'データベース接続解除
	call cfCloseDatabase
End Sub
%>

<%
sub asGetData()
'************************************************************************
'*  関数名　　: sub afGetData()
'*  版数　　　: 001
'*  機能概要　: M_業者企業食材_店舗毎よりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2023/05/30 Ver 001 版数を001とする  by 山下
'************************************************************************


End Sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名      : Sub asEditHTML()
'*  版数        : 001
'*  機能概要    : 店舗毎単価設定のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　: 2023/05/30 Ver 001 版数を001とする  by 山下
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
					<% =agSyokuzaiId %>
				</td>
			</tr>
			<tr>
				<td nowrap width="90px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">食材名称</FONT>
				</td>
				<td nowrap width="250px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<% =agSyokuzaiName %>
				</td>
			</tr>
			<tr>
				<td nowrap width="90px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">規格</FONT>
				</td>
				<td nowrap width="250px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<% =agKikaku %>
				</td>
			</tr>
			<tr>
				<td nowrap width="90px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">相場品区分</FONT>
				</td>
				<td nowrap width="250px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<% =agSoubahin %>
				</td>
			</tr>
			<tr>
				<td nowrap width="90px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">更新条件新単価開始日</FONT>
				</td>
				<td nowrap width="250px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<% =agTankaFromDate %>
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
		<div>
		<!--明細を表示する-->
		<TABLE  ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
			   bordercolor		="<% = MASTER_TABLE_BORDERCOLOR %>" 
			   bordercolordark	="<% = MASTER_TABLE_BORDERCOLORDARK %>" 
			   bordercolorlight	="<% = MASTER_TABLE_BORDERCOLORLIGHT %>"
			   WIDTH="90%">
		<?
		</div>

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