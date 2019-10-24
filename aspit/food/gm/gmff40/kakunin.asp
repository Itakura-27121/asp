<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 登録内容確認画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/06/16 Rev 8.6.16 新規作成 by 安倍
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

<html>
	<head>
		<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
		<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
		<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
	</head>

<script language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>

<%
	Dim agstrButtonNm		'フォームボタン名(value)
	Dim aglngKigyoCd		'企業CD
	Dim aglngTenpoCd		'店舗CD
	Dim agstrTenpoNm		'店舗名
	Dim aglngBumonCd		'部門CD
	Dim agstrBumonNm		'部門名
	Dim aglngBunruiCd		'売上分類CD
	Dim agstrBunruiNm		'売上分類名

	'メイン
	call Main

Sub Main()
	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Request("hidTenpoCd")
	If aglngTenpoCd = "" Or IsNull(aglngTenpoCd) Then
		aglngTenpoCd = 0
	End If
	agstrTenpoNm = Request("hidTenpoNm")
	If agstrTenpoNm = "" Or IsNull(agstrTenpoNm) Then
		agstrTenpoNm = ""
	End If
	aglngBumonCd = Request("hidBumonCd")
	If CStr(aglngBumonCd) = "NOSELECT" Or aglngBumonCd = "" Or IsNull(aglngBumonCd) Then
		aglngBumonCd = 0
	End If
	agstrBumonNm = Request("hidBumonNm")
	aglngBunruiCd = Request("hidBunruiCd")
	agstrBunruiNm = Request("hidBunruiNm")

'' Response.Write "<br>[" & aglngKigyoCd & "]"
'' Response.Write "<br>[" & aglngTenpoCd & "], " & "[" & agstrTenpoNm & "]"
'' Response.Write "<br>[" & aglngBumonCd & "], " & "[" & agstrBumonNm & "]"
'' Response.Write "<br>[" & aglngBunruiCd & "], " & "[" & agstrBunruiNm & "]"
'' Response.Write "<br>[" & Request("hidPhase") & "]"

	Select Case Request("hidPhase")
		case 7
			'削除
			'データチェック
			if not afDelChk then exit sub
%>
	<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td nowrap align="center">
					<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
						<p><center><font color="red">以下の内容を削除しますか？</font></center>
						<input type="hidden" name="hidPhase" value="1">
<%
			agstrButtonNm = "削除"
			Call asEditHTML
		Case 8
			'新規登録
			'データチェック
			If Not afTourokuChk Then Exit Sub
%>
	<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
			<tr align="center"><td nowrap align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
					<p><center><font color="red">以下の内容を登録しますか？</font></center>
					<input type="hidden" name="hidPhase" value="3">
<%
			agstrButtonNm = "登録"
			Call asEditHTML_Add
		Case 9
			'更新
			'データチェック
			If Not afKoushinChk Then Exit Sub
%>
	<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
			<tr align="center"><td nowrap align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
					<p><center><font color="red">以下の内容で更新しますか？</font></center>
					<input type="hidden" name="hidPhase" value="1">
<%
			agstrButtonNm = "更新"
			Call asEditHTML
	End Select
End Sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 確認画面のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/18 Rev 8.6.16 新規作成 by 安倍
'************************************************************************
	Dim agblnResultFlg
%>
					<table align="center" border="1" cellpadding="0" cellspacing="0" width="500px"
							bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
							bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
							bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<%					If CStr(Session("wk_ComType")) <> CStr(CON_TENPO) Then %>
						<tr>
							<td nowrap width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>">
								<font color="white">店舗名称</font>
							</td>
							<td nowrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
								<label><%=Request("hidTenpoNm")%></label>
							</td>
						</tr>
<%					End If %>
						<input type="hidden" name="hidTenpoCd" value="<%=Request("hidTenpoCd") %>">
						<input type="hidden" name="hidTenpoNm" value="<%=Request("hidTenpoNm") %>">
<%					If CStr(aglngBumonCd) = "0" Then %>
<%						' 部門が選択されていない場合 %>
						<input type="hidden" name="hidBumonCd" value="<% = Request("hidBumonCd") %>">
						<input type="hidden" name="hidBumonNm" value="<%=Request("hidBumonNm") %>">
<%					Else	%>
						<tr>
							<td bgcolor="<% = MASTER_TABLE_TITLE %>">
								<font color="white">部門コード</font>
							</td>
							<td nowrap width="400px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
								<label><%=Request("hidBumonCd") %></label>
								<input type="hidden" name="hidBumonCd" value="<% = Request("hidBumonCd") %>">
							</td>
						</tr>
						<tr>
							<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>">
								<font color="white">部門名称</font>
							</td>
							<td nowrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
								<label><%=Request("hidBumonNm") %></label>
								<input type="hidden" name="hidBumonNm" value="<%=Request("hidBumonNm") %>">
							</td>
						</tr>
<%					End If	%>
						<tr>
							<td bgcolor="<% = MASTER_TABLE_TITLE %>">
								<font color="white">売上分類コード</font>
							</td>
							<td height="26px" width="400px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
								<label><% = Request("hidBunruiCd") %></label>
								<input type="hidden" name="hidBunruiCd" value="<%=Request("hidBunruiCd") %>">
							</td>
						</tr>
						<tr>
							<td bgcolor="<% = MASTER_TABLE_TITLE %>">
								<font color="white">売上分類名称</font>
							</td>
							<td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
								<label><% = Request("hidBunruiNm") %></label>
								<input type="hidden" name="hidBunruiNm" value="<%=Request("hidBunruiNm") %>">
							</td>
						</tr>
					</table>
					<p>
					<table align="center" border="0" cellpadding="0" cellspacing="2" width="350px">
						<td nowrap align="center">
							<input type="button" value="<% = agstrButtonNm %>" style="height: 25px; width: 110px"
								onclick="frmKoushin.hidPhase.value=<%=Request("hidPhase") %>;frmKoushin.submit();"
								id="button1" name="btnKakunin">
						</td>
						<td nowrap align="center">
							<input type="submit" value="戻る" style="height: 25px; width: 110px" id="button2" name="subReturn">
						</td>
					</table>
					<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
				</form>
			</td></tr>
		</table>
	</body>
</html>
<%
End sub
%>

<%
Sub asEditHTML_Add()
'************************************************************************
'*  関数名　　: asEditHTML_TOUROKU 
'*  版数　　　: 001
'*  機能概要　: 確認画面のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/18 Rev 8.6.16 新規作成 by 安倍
'************************************************************************
%>
					<table align="center" border="1" cellpadding="0" cellspacing="0" width="500px"
							bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
							bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
							bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<%					If CStr(Session("wk_ComType")) <> CStr(CON_TENPO) Then %>
						<tr>
							<td nowrap width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>">
								<font color="white">店舗名称</font>
							</td>
							<td nowrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
								<label><%=Request("hidTenpoNm")%></label>
							</td>
						</tr>
<%					End If %>
						<input type="hidden" name="hidTenpoCd" value="<%=Request("hidTenpoCd") %>">
						<input type="hidden" name="hidTenpoNm" value="<%=Request("hidTenpoNm") %>">
<%					If CStr(aglngBumonCd) = "0" Then %>
<%						' 部門が選択されていない場合 %>
						<input type="hidden" name="hidBumonCd" value="<% = Request("hidBumonCd") %>">
						<input type="hidden" name="hidBumonNm" value="<%=Request("hidBumonNm") %>">
<%					Else	%>
						<tr>
							<td bgcolor="<% = MASTER_TABLE_TITLE %>">
								<font color="white">部門コード</font>
							</td>
							<td nowrap width="400px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
								<label><%=Request("hidBumonCd") %></label>
								<input type="hidden" name="hidBumonCd" value="<% = Request("hidBumonCd") %>">
							</td>
						</tr>
						<tr>
							<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>">
								<font color="white">部門名称</font>
							</td>
							<td nowrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
								<label><%=Request("hidBumonNm") %></label>
								<input type="hidden" name="hidBumonNm" value="<%=Request("hidBumonNm") %>">
							</td>
						</tr>
<%					End If	%>
						<tr>
							<td bgcolor="<% = MASTER_TABLE_TITLE %>">
								<font color="white">売上分類コード</font>
							</td>
							<td height="26px" width="400px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
								<label><% = Request("hidBunruiCd") %></label>
								<input type="hidden" name="hidBunruiCd" value="<%=Request("hidBunruiCd") %>">
							</td>
						</tr>
						<tr>
							<td bgcolor="<% = MASTER_TABLE_TITLE %>">
								<font color="white">売上分類名称</font>
							</td>
							<td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
								<label><% = Request("hidBunruiNm") %></label>
								<input type="hidden" name="hidBunruiNm" value="<%=Request("hidBunruiNm") %>">
							</td>
						</tr>
					</table>
					<p>
					<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
						<td nowrap align="center">
							<input type="button" value="<% = agstrButtonNm %>" style="height: 25px; width: 110px"
								onclick="frmKoushin.hidPhase.value=<%=Request("hidPhase")%>;frmKoushin.submit();"
								id="button1" name="btnKakunin">
						</td>
						<td nowrap align="center">
							<input type="submit" value="戻る" style="height: 25px; width: 110px" id="button2" name="subReturn">
						</td>
					</table>
					<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
				</form>
			</td></tr>
		</table>
	</body>
</html>
<%
End sub
%>

<%
function afTourokuChk()
'************************************************************************
'*  関数名　　: afTourokuChk
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2008/06/18 Rev 8.6.16 新規作成 by 安倍
'************************************************************************
	afTourokuChk = true

	Call cfConnectDatabase
	On Error Resume Next

	'データ重複チェック
	xStr ="select 売上分類CD from M_売上分類" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd
	xStr = xStr & " and 店舗CD = " & aglngTenpoCd
	xStr = xStr & " and 部門CD = " & aglngBumonCd
	xStr = xStr & " and 売上分類CD = " & aglngBunruiCd
	objRS.Open xStr,objConn
	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, "afTourokuChk(kakunin.asp)：" & Err.Description & "【SQL】" & xStr, "Error", "gmff40")
		Call asErrorHTML
		afTourokuChk = False
		Exit Function
	End If

	If objRS.EOF = False Then
		afTourokuChk = false
%>
	<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td nowrap align="center">
					<center>
						<font color="red"><strong>売上分類コード「<% = aglngBunruiCd %>」はすでに登録済みです</strong></font>
						<p>
						<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmMeisai">
							<input type="hidden" name="hidPhase" value="3">
							<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
							<input type="hidden" name="hidTenpoCd" value="<%=aglngTenpoCd%>">
							<input type="hidden" name="hidTenpoNm" value="<%=agstrTenpoNm%>">
							<input type="hidden" name="hidBumonCd" value="<%=aglngBumonCd%>">
							<input type="hidden" name="hidBumonNm" value="<%=agstrBumonNm%>">
							<input type="hidden" name="hidBunruiCd" value="<%=aglngBunruiCd%>">
							<input type="hidden" name="hidBunruiNm" value="<%=agstrBunruiNm%>">
							<input type="submit" value="戻る" style="height: 25px; width: 110px" id="reset1" name="reset1">
						</form>
					</center>
				</td>
			</tr>
		</table>
	</body>
</html>
<%
	End If

	Call cfCloseDatabase
	Exit Function
End Function
%>

<%
Function afKoushinChk()
'************************************************************************
'*  関数名　　: afKoushinChk
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2008/06/18 Rev 8.6.16 新規作成 by 安倍
'************************************************************************

	afKoushinChk = True
	call cfConnectDatabase
	On Error Resume Next

	xStr ="select 売上分類CD from M_売上分類" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd
	xStr = xStr & " and 店舗CD = " & aglngTenpoCd
	xStr = xStr & " and 部門CD = " & aglngBumonCd
	xStr = xStr & " and 売上分類CD = " & aglngBunruiCd
	'データ重複チェック
	objRS.Open xStr,objConn
	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, "afKoushinChk(kakunin.asp)：" & Err.Description & "【SQL】" & xStr, "Error", "gmff40")
		afKoushinChk = False
		Exit Function
	End If

	If objRS.EOF Then
		afKoushinChk = False
%>
	<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td nowrap align="center">
					<center>
						<font color="red"><strong>売上分類コード「<%=aglngBunruiCd%>」は、ユーザにより<br>すでにデータが削除されてます</strong></font>
					</center>
				</td>
			</tr>
		</table>
	</body>
</html>
<%
	End If

	Call cfCloseDatabase
	Exit Function
End Function
%>

<%
Function afDelChk()
'************************************************************************
'*  関数名　　: afDelChk 
'*  版数　　　: 001
'*  機能概要　: データ削除時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2008/06/18 Rev 8.6.16 新規作成 by 安倍
'************************************************************************

	afDelChk = True
	call cfConnectDatabase
	On Error Resume Next

	xStr ="select 売上分類CD from M_売上分類" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd
	xStr = xStr & " and 店舗CD = " & aglngTenpoCd
	xStr = xStr & " and 部門CD = " & aglngBumonCd
	xStr = xStr & " and 売上分類CD = " & aglngBunruiCd
	objRS.Open xStr,objConn
	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, "afDelChk(kakunin.asp)：" & Err.Description & "【SQL】" & xStr, "Error", "gmff40")
		afDelChk = False
		Exit Function
	End If

	If objRS.EOF Then
		afDelChk = false
%>
	<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td nowrap align="center">
					<center>
						<font color="red"><strong>売上分類コード「<%=aglngBunruiCd%>」は、ユーザにより<br>すでにデータが削除されてます</strong></font>
					</center>
				</td>
			</tr>
		</table>
	</body>
</html>
<%
	End If

	Call cfCloseDatabase
	Exit Function
End Function
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/18 Rev 8.6.16 新規作成 by 安倍
'************************************************************************
%>
	<body>
		<center>
			<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
		</center>
	</body>
</html>
<%
End Sub
%>
