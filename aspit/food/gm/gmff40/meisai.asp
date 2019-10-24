<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/06/16 Rev 8.6.16 新規作成 by 安倍
'************************************************************************

	Dim aplngKigyoCd
	Dim aplngTenpoCd
	Dim apstrTenpoNm
	Dim aplngBumonCd
	Dim apstrBumonNm
	Dim aplngBunruiCd
	Dim apstrBunruiNm
	Dim apintPhase

	Dim apstrTenpoTbl()
	Dim aplngTenpoCount
	Dim aplngTenpoResult
	Dim apstrBumonTbl()
	Dim aplngBumonCount
	Dim aplngBumonResult

	'メイン
	call asMain

sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	aplngKigyoCd  = Request("hidKigyoCd")
	aplngTenpoCd  = Request("hidTenpoCd")
	apstrTenpoNm  = Request("hidTenpoNm")
	aplngBumonCd  = Request("hidBumonCd")
	If aplngBumonCd = "NOSELECT" Or aplngBumonCd = "" Or IsNull(aplngBumonCd) Then
		aplngBumonCd = 0
	End If
	apstrBumonNm  = Request("hidBumonNm")
	aplngBunruiCd = Request("hidBunruiCd")
	apstrBunruiNm = Request("hidBunruiNm")

	apintPhase    = Request("hidPhase")

 '' Response.Write "<br>[" & aplngKigyoCd & "]"
 '' Response.Write "<br>[" & aplngTenpoCd & "], " & "[" & apstrTenpoNm & "]"
''  Response.Write "<br>[" & aplngBumonCd & "], " & "[" & apstrBumonNm & "]"
''  Response.Write "<br>[" & aplngBunruiCd & "], " & "[" & apstrBunruiNm & "]"
''  Response.Write "<br>[" & apintPhase & "]"

	'データベース接続
	If cfConnectDatabase = False Then
		Call asDisplayMsg(99)
		Exit sub
	End If

	Select Case apintPhase
		Case 0
			If afDelChk = True Then
				'明細表示
				Call asGetMeisai
			End If
		Case 1
			'更新キャンセル時表示
			Call asGetMeisai
		Case 2, 3, 4
			If CLng(apintPhase) = 2 Then
''			If CLng(apintPhase) <> 3 Then
				aplngKigyoCd = Session("wk_ComCd")
				aplngTenpoCd = Session("wk_BrcCd")
				apstrTenpoNm = Session("wk_BrcNm")
			End If
			'新規登録
			Call asShinkiHTML
		Case 7
			'データ削除終了
			Call asDeleteHTML
		Case 8
			'データ登録終了
			Call asTourokuHTML
		Case 9
			'データ更新終了
			Call asKoushinHTML
	End Select

	'データベース接続解除
	Call cfCloseDatabase
End sub
%>

<%
Sub asGetMeisai
'************************************************************************
'*  関数名　　: asGetMeisai 
'*  版数　　　: 001
'*  機能概要　: 売上分類が選択されたときの初期表示画面を作成 
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16 新規作成 by 安倍
'************************************************************************
	Dim apstrEnable
	
	If CStr(Session("ComType")) = CStr(CON_ASPIT) Then
		apstrEnable=""
	Else
		apstrEnable="disabled"
	End If
%>
<html>
	<head>
		<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
		<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
		<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>

<script Language="JavaScript">
<!--//
	//ブラウザの戻るボタンを無効化
	history.forward();

	function afChkKakunin() {
		// シングルクォートやダブルクォートは省きます
<%		csIsBlank "frmKakunin.hidBunruiCd", "売上分類コード"	%>
<%		csIsCode "frmKakunin.hidBunruiCd"	%>
<%		csIsBlank "frmKakunin.hidBunruiNm", "売上分類名称"	%>
<%		csChkLength "frmKakunin.hidBunruiNm", "50"	%>
		return true;
	}
	function ajReset() {
		frmKakunin.reset();
		if(frmKakunin.selTenpoList != undefined) {
			csChgSecondListValue(frmKakunin.selBumonList, frmKakunin.selTenpoList.selectedIndex, <%=aplngBumonCd%>, false, true, valBumon, txtBumon, cntBumon);
		}
		return true;
	}
//-->
</script>

	<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td nowrap align="center">
					<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
						<input type="hidden" name="hidPhase">
						<table width="500px" height="26px" align="center" border="1" cellspacing="0" cellpadding="0"
								bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
								bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
								bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<%					If CStr(Session("wk_ComType")) = CStr(CON_TENPO) Then	%>
<%						' 店舗ログイン時は非表示	%>
							<input type="hidden" name="hidTenpoCd" value="<% = aplngTenpoCd %>">
							<input type="hidden" name="hidTenpoNm" value="<% = apstrTenpoNm %>">
<%					Else	%>
							<tr height="26px">
								<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">店舗名称</font>
								</td>
								<td nowrap width="400px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = apstrTenpoNm %>
									<input type="hidden" name="hidTenpoCd" value="<% = aplngTenpoCd %>">
									<input type="hidden" name="hidTenpoNm" value="<% = apstrTenpoNm %>">
								</td>
							</tr>
<%					End If	%>
<%					If CLng(aplngBumonCd) = 0 Then %>
<%						' 部門の指定が無い場合は非表示 %>
							<input type="hidden" name="hidBumonCd" value="<%= aplngBumonCd %>">
							<input type="hidden" name="hidBumonNm" value="<%= apstrBumonNm %>">
<%					Else	%>
							<tr height="26px">
								<td bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">部門コード</font>
								</td>
								<td nowrap width="400px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<%= aplngBumonCd%>
									<input type="hidden" name="hidBumonCd" value="<%= aplngBumonCd %>">
								</td>
							</tr>
							<tr height="26px">
								<td bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">部門名称</font>
								</td>
								<td nowrap width="400px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<%= apstrBumonNm%>
									<input type="hidden" name="hidBumonNm" value="<%= apstrBumonNm %>">
								</td>
							</tr>
<%					End If	%>
							<tr height="26px">
								<td bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">売上分類コード</font>
								</td>
								<td nowrap width="400px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<%= aplngBunruiCd%>
									<input type="hidden" name="hidBunruiCd" value="<%= aplngBunruiCd %>">
								</td>
							</tr>
							<tr height="26px">
								<td bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">売上分類名称</font>
								</td>
								<td nowrap width="400px" bgcolor="<%= MASTER_TABLE_FIELD %>">
									<input type="text" name="hidBunruiNm" style="width:85%; text-align: left;" maxlength="50" value="<%=apstrBunruiNm%>">
									<img src="../../common/images/necessary.gif" width="41px" height="17px">
								</td>
							</tr>
						</table>
						<p>
						<table align="center" border="0" cellpadding="0" cellSpacing="2" width="340px">
							<tr>
								<td>
									<input type="button" value="更新" name="txt" style="height: 25px; width: 110px"
										onclick="frmKakunin.hidPhase.value=9;
											if (afChkKakunin()){frmKakunin.hidPhase.value=9;frmKakunin.submit();}"
										id="button1" name="button1">
								</td>
								<td>
									<input type="button" value="入力リセット" style="height: 25px; width: 110px;"
										onclick="ajReset();" id="reset1" name="reset1">
								</td>
								<td>
									<input type="button" value="削除" style="height: 25px; width: 110px;"
										onclick="frmKakunin.hidPhase.value=7; frmKakunin.submit();"
										id="button2" name="button2" <%=apstrEnable%>>
								</td>
								<td align="center">
									<input type="button" value="複写登録" style="height: 25px; width: 110px"
										onclick="frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;frmKakunin.submit();"
										id="button2" name="btnCopyAdd">
								</td>
							</tr>
						</table>
						<input type="hidden" name="hidKigyoCd" value="<%=aplngKigyoCd%>">
					</form>
				</td>
			</tr>
		</table>
	</body>
</html>

<%
End Sub
%>

<%
Sub asMeisaiHTML
End Sub
%>

<%
Sub asShinkiHTML
'************************************************************************
'*  関数名　　: asShinkiHTML 
'*  版数　　　: 001
'*  機能概要　: 
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16 新規作成 by 安倍
'************************************************************************
	Dim apstrEnable

	If CStr(Session("ComType")) = CStr(CON_ASPIT) Then
		apstrEnable=""
	Else
		apstrEnable="disabled"
	End If

	' 店舗・部門配列取得
	If afGetData = False Then
		Exit Sub
	End If

	' 店舗と部門のセレクトボックスを親子関係に設定
	cgstrSecondValueNm = "valBumon"
	cgstrSecondTextNm  = "txtBumon"
	cgstrSecondCountNm = "cntBumon"
	Call csMoveArray(apstrTenpoTbl, cgintFirst)
	Call csMoveArray(apstrBumonTbl, cgintSecond)
	Call csMakeSecondArray(aplngBumonResult, aplngTenpoCount, 0, 0, 1, 2)
	Call csChgSecondListValue
%>
<html>
	<head>
		<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
		<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
		<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>

<script Language="JavaScript">
<!--//
	//ブラウザの戻るボタンを無効化
	history.forward();

	function afChkKakunin() {
		// シングルクォートやダブルクォートは省きます
<%		csIsBlank "frmKakunin.hidBunruiCd", "売上分類コード"	%>
<%		csIsCode "frmKakunin.hidBunruiCd"	%>
<%		csIsBlank "frmKakunin.hidBunruiNm", "売上分類名称"	%>
<%		csChkLength "frmKakunin.hidBunruiNm", "50"	%>

<%		If CStr(Session("wk_ComType")) <> CStr(CON_TENPO) Then	%>
			frmKakunin.hidTenpoCd.value = frmKakunin.selTenpoList.value;
			frmKakunin.hidTenpoNm.value = frmKakunin.selTenpoList.options[frmKakunin.selTenpoList.selectedIndex].text;
<%		End If	%>
		frmKakunin.hidBumonCd.value = frmKakunin.selBumonList.value;
		frmKakunin.hidBumonNm.value = frmKakunin.selBumonList.options[frmKakunin.selBumonList.selectedIndex].text;
		return true;
	}
	function asSetTenpoValue(apObj) {
		frmKakunin.hidTenpoCd.value = apObj.value;
		frmKakunin.hidTenpoNm.value = apObj.options[apObj.selectedIndex].text;
		return true;
	}
	function asSetBumonValue(apObj) {
		frmKakunin.hidBumonCd.value = apObj.value;
		frmKakunin.hidBumonNm.value = apObj.options[apObj.selectedIndex].text;
		return true;
	}
	function asSelectList(apObj, apValue) {
		var apIdx;

		for(apIdx = 0 ; apIdx < apObj.length ; apIdx++) {
			if(apObj.options[apIdx].value == apValue) {
				// この店舗を選択
				apObj.options[apIdx].selected = true;
				return true;
			}
		}
		return true;
	}
	function ajReset() {
		frmKakunin.reset();
		if(frmKakunin.selTenpoList != undefined) {
			asSelectList(frmKakunin.selTenpoList, <%=aplngTenpoCd%>);
			csChgSecondListValue(frmKakunin.selBumonList, frmKakunin.selTenpoList.selectedIndex, <%=aplngBumonCd%>, false, true, valBumon, txtBumon, cntBumon);
			asSelectList(frmKakunin.selBumonList, <%=aplngBumonCd%>);
			asSetTenpoValue(frmKakunin.selTenpoList); asSetBumonValue(frmKakunin.selBumonList);
		} else {
			if(frmKakunin.selBumonList != undefined) {
				asSelectList(frmKakunin.selBumonList, <%=aplngBumonCd%>);
				asSetBumonValue(frmKakunin.selBumonList);
			}
		}
		return true;
	}
//-->
</script>
<%	If CStr(Session("wk_ComType")) = CStr(CON_TENPO) Then	%>
	<body onload="if(frmKakunin.selBumonList != undefined){asSelectList(frmKakunin.selBumonList, <%=aplngBumonCd%>);};">
<%	Else	%>
	<body onload="asSelectList(frmKakunin.selTenpoList, <%=aplngTenpoCd%>);
			csChgSecondListValue(frmKakunin.selBumonList, frmKakunin.selTenpoList.selectedIndex, null, false, true, valBumon, txtBumon, cntBumon);
			asSelectList(frmKakunin.selBumonList, <%=aplngBumonCd%>);
			asSetTenpoValue(frmKakunin.selTenpoList); asSetBumonValue(frmKakunin.selBumonList);
	">
<%	End If	%>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td nowrap align="center">
					<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
						<input type="hidden" name="hidPhase">
						<table width="500px" height="26px" align="center" border="1" cellspacing="0" cellpadding="0"
								bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
								bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
								bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<%					If CStr(Session("wk_ComType")) = CStr(CON_TENPO) Then	%>
<%							' 店舗ログイン時は非表示	%>
							<input type="hidden" name="hidTenpoCd" value="<% = aplngTenpoCd %>">
							<input type="hidden" name="hidTenpoNm" value="<% = apstrTenpoNm %>">
<%					Else	%>
							<tr height="26px">
								<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">店舗名称</font>
								</td>
								<td nowrap width="400px" bgcolor="<% = MASTER_TABLE_FIELD %>">
									<select name="selTenpoList" id="TenpoList" style="width:85%"
										onchange="asSetTenpoValue(frmKakunin.selTenpoList);
											csChgSecondListValue(frmKakunin.selBumonList, this.selectedIndex, null, false, true, valBumon, txtBumon, cntBumon);">
<%								Call csMakeList(apstrTenpoTbl, 0, 1, 0, false, aplngTenpoCount)	%>
									</select>
									<img src="../../common/images/necessary.gif" width="41px" height="17px">
									<input type="hidden" name="hidTenpoCd" value="<%=aplngTenpoCd%>">
									<input type="hidden" name="hidTenpoNm" value="<%=apstrTenpoNm%>">
								</td>
							</tr>
<%					End If	%>
							<tr height="26px">
								<td bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">部門名称</font>
								</td>
								<td nowrap width="400px" bgcolor="<% = MASTER_TABLE_FIELD %>">
									<select name="selBumonList" id="BumonList" style="width:85%"
											onchange="asSetBumonValue(frmKakunin.selBumonList);">
<%								Call csMakeList(apstrBumonTbl, 1, 2, 0, true, aplngBumonCount)	%>
									</select>
									<input type="hidden" name="hidBumonCd" value="<%=aplngBumonCd%>">
									<input type="hidden" name="hidBumonNm" value="<%=apstrBumonNm%>">
								</td>
							</tr>
							<tr height="26px">
								<td bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">売上分類コード</font>
								</td>
								<td nowrap width="400px" bgcolor="<% = MASTER_TABLE_FIELD %>">
									<input type="text" name="hidBunruiCd" style="width:20%; text-align:right;" maxlength="4" value="<%= aplngBunruiCd %>">
									<img src="../../common/images/necessary.gif" width="41px" height="17px">
								</td>
							</tr>
							<tr height="26px">
								<td bgcolor="<% = MASTER_TABLE_TITLE %>">
									<font color="white">売上分類名称</font>
								</td>
								<td nowrap width="400px" bgcolor="<% = MASTER_TABLE_FIELD %>">
									<input type="text" name="hidBunruiNm" style="width:85%; text-align:left;" maxlength="50" value="<%= apstrBunruiNm %>">
									<img src="../../common/images/necessary.gif" width="41px" height="17px">
								</td>
							</tr>
						</table>
						<p>
						<table align="center" border="0" cellpadding="0" cellSpacing="2" width="340px">
							<tr>
								<td>
									<input type="button" value="登録" name="txt" style="height: 25px; width: 110px"
										onclick="frmKakunin.hidPhase.value=8;
											if (afChkKakunin()){frmKakunin.hidPhase.value=8;frmKakunin.submit();}"
										id="button1" name="button1">
								</td>
								<td>
									<input type="button" value="入力リセット" style="height: 25px; width: 110px"
										onclick="ajReset();" id="reset1" name="reset1">
								</td>
							</tr>
						</table>
						<input type="hidden" name="hidKigyoCd" value="<%=aplngKigyoCd%>">
					</form>
				</td>
			</tr>
		</table>
	</body>
</html>
<%
End Sub
%>

<%
Sub asDeleteHTML
'************************************************************************
'*  関数名　　: asDeleteHTML 
'*  版数　　　: 001
'*  機能概要　: 
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xResultCnt

	On Error Resume Next

	xSql = "delete from M_売上分類 "
	xSql = xSql & " where 企業CD = " & aplngKigyoCd
	xSql = xSql & " and 店舗CD = " & aplngTenpoCd
	xSql = xSql & " and 部門CD = " & aplngBumonCd
	xSql = xSql & " and 売上分類CD = " & aplngBunruiCd
	objConn.Execute xSql, xResultCnt
	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, "asDeleteHTML(meisai.asp)：" & Err.Description & "【SQL】" & xSql, "Error", "gmff40")
		Call csInsLog(1, xSql, xResultCnt, Err.Number, Err.Description, False)
		Call asDisplayMsg(90)
		Exit Sub
	Else
		Call csInsLog(1, xSql, xResultCnt, Err.Number, Err.Description, False)
		Call asDisplayMsg(91)
	End If

	Exit Sub
End Sub
%>

<%
Sub asTourokuHTML
'************************************************************************
'*  関数名　　: asTourokuHTML 
'*  版数　　　: 001
'*  機能概要　: 
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xResultCnt

	On Error Resume Next

	xSql = "select 売上分類CD from M_売上分類 "
	xSql = xSql & " where 企業CD = " & aplngKigyoCd
	xSql = xSql & " and 店舗CD = " & aplngTenpoCd
	xSql = xSql & " and 部門CD = " & aplngBumonCd
	xSql = xSql & " and 売上分類CD = " & aplngBunruiCd
	objRS.Open xSql, objConn
	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, "asDeleteHTML(meisai.asp)：" & Err.Description & "【SQL】" & xSql, "Error", "gmff40")
		Call asDisplayMsg(99)
		Exit Sub
	End If
	If objRS.EOF = False Then
		' 既に登録されている場合
		Call asDisplayMsg(30)
		Exit Sub
	End If
	objRS.Close

	xSql = "insert into M_売上分類 ( "
	xSql = xSql & " 企業CD, 店舗CD, 部門CD, 売上分類CD, 売上分類名称, ユーザID, 更新日付 "
	xSql = xSql & ") values ( "
	xSql = xSql & aplngKigyoCd & ", " & aplngTenpoCd & ", " & aplngBumonCd
	xSql = xSql & ", " & aplngBunruiCd & ", '" & apstrBunruiNm & "' "
	xSql = xSql & ", '" & Session("LogonId") & "', '" & cfSetDateTime() & "' "
	xSql = xSql & ") "
	objConn.Execute xSql, xResultCnt
	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp)：" & Err.Description & "【SQL】" & xSql, "Error", "gmff40")
		Call csInsLog(0, xSql, xResultCnt, Err.Number, Err.Description, False)
		Call asDisplayMsg(92)
		Exit Sub
	Else
		Call csInsLog(0, xSql, xResultCnt, Err.Number, Err.Description, False)
		Call asDisplayMsg(93)
	End If

	Exit Sub
End Sub
%>

<%
Sub asKoushinHTML
'************************************************************************
'*  関数名　　: asKoushinHTML 
'*  版数　　　: 001
'*  機能概要　: 
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xResultCnt

	On Error Resume Next

	xSql = "select 売上分類CD from M_売上分類 "
	xSql = xSql & " where 企業CD = " & aplngKigyoCd
	xSql = xSql & " and 店舗CD = " & aplngTenpoCd
	xSql = xSql & " and 部門CD = " & aplngBumonCd
	xSql = xSql & " and 売上分類CD = " & aplngBunruiCd
	objRS.Open xSql, objConn
	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, "asDeleteHTML(meisai.asp)：" & Err.Description & "【SQL】" & xSql, "Error", "gmff40")
		Call asDisplayMsg(99)
		Exit Sub
	End If
	If objRS.EOF = True Then
		' 既に削除されている場合
		Call asDisplayMsg(40)
		Exit Sub
	End If
	objRS.Close

	xSql = "update M_売上分類 set "
	xSql = xSql & " 売上分類名称 = '" & apstrBunruiNm & "' "
	xSql = xSql & ", ユーザID    = '" & Session("LogonId") & "' "
	xSql = xSql & ", 更新日付    = '" & cfSetDateTime() & "' "
	xSql = xSql & " where 企業CD   = " & aplngKigyoCd
	xSql = xSql & " and 店舗CD     = " & aplngTenpoCd
	xSql = xSql & " and 部門CD     = " & aplngBumonCd
	xSql = xSql & " and 売上分類CD = " & aplngBunruiCd
	objConn.Execute xSql, xResultCnt
	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp)：" & Err.Description & "【SQL】" & xSql, "Error", "gmff40")
		Call csInsLog(0, xSql, xResultCnt, Err.Number, Err.Description, False)
		Call asDisplayMsg(94)
		Exit Sub
	Else
		Call csInsLog(0, xSql, xResultCnt, Err.Number, Err.Description, False)
		Call asDisplayMsg(95)
	End If

	Exit Sub
End Sub
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　: afGetData 
'*  版数　　　: 001
'*  機能概要　: 店舗・部門の情報を取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常 False:異常
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16 新規作成 by 安倍
'************************************************************************
	Dim xSql

	afGetData = False

	' 店舗配列を取得
	xSql = "select 店舗CD, 店舗名称 from M_店舗 where 店舗区分 = 0 "
	xSql = xSql & " and 企業CD = " & aplngKigyoCd
	If CStr(Session("wk_ComType")) = CStr(CON_TENPO) Then
		' 店舗ログイン時は自店舗のみ
		xSql = xSql & " and 店舗CD = " & aplngTenpoCd
	End If
	xSql = xSql & " order by 店舗CD "
	aplngTenpoResult = cfMkArraySearchData(xSql, aplngTenpoCount, apstrTenpoTbl, False)
	Select Case aplngTenpoResult
		Case SQL_SUCCESS
		Case SQL_DATA_NONE, SQL_DATA_DEL
			Call asDisplayMsg(1)
			Exit Function
		Case Else
			Call csOutputLogTxt(Err.Number, "afGetData(meisai.asp)：" & Err.Description & "【SQL】" & xSql, "Error", "gmff40")
			Call asDisplayMsg(99)
			Exit Function
	End Select

	' 部門配列を取得
	xSql = "select 店舗CD, 部門CD, 部門名称 from M_部門 "
	xSql = xSql & " where 企業CD = " & aplngKigyoCd
	If CStr(Session("wk_ComType")) = CStr(CON_TENPO) Then
		' 店舗ログイン時は自店舗のみ
		xSql = xSql & " and 店舗CD = " & aplngTenpoCd
	End If
	xSql = xSql & " order by 店舗CD, 部門CD "
	aplngBumonResult = cfMkArraySearchData(xSql, aplngBumonCount, apstrBumonTbl, False)
	Select Case aplngBumonResult
		Case SQL_SUCCESS, SQL_DATA_NONE
		Case SQL_DATA_DEL
			Call asDisplayMsg(1)
			Exit Function
		Case Else
			Call csOutputLogTxt(Err.Number, "afGetData(meisai.asp)：" & Err.Description & "【SQL】" & xSql, "Error", "gmff40")
			Call asDisplayMsg(99)
	End Select

	afGetData = True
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
	Dim xSql

	afDelChk = True
	On Error Resume Next

	xSql ="select 売上分類CD from M_売上分類" 
	xSql = xSql & " where 企業CD = " & aplngKigyoCd
	xSql = xSql & " and 店舗CD = " & aplngTenpoCd
	xSql = xSql & " and 部門CD = " & aplngBumonCd
	xSql = xSql & " and 売上分類CD = " & aplngBunruiCd
	objRS.Open xSql,objConn
	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, "afDelChk(meisai.asp)：" & Err.Description & "【SQL】" & xSql, "Error", "gmff40")
		afDelChk = False
		Exit Function
	End If

	If objRS.EOF Then
		afDelChk = false
		Call asDisplayMsg(40)
	End If

	Exit Function
End Function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16 新規作成 by 安倍
'************************************************************************
	Dim apstrMsg

	Select Case apintMsgCd
		case 1
			apstrMsg = "店舗マスタに該当データがありません"
		Case 10
			apstrMsg = "検索データはありませんでした"
		Case 20
			apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
		Case 30
			apstrMsg = "売上分類コード『" & aplngBunruiCd & "』は登録済みです"
		Case 40
			apstrMsg = "売上分類コード『" & aplngBunruiCd & "』は削除済みです"
		Case 90
			apstrMsg = "削除に失敗しました"
		Case 91
			apstrMsg = "削除が成功しました"
		Case 92
			apstrMsg = "登録に失敗しました"
		Case 93
			apstrMsg = "登録が成功しました"
		Case 94
			apstrMsg = "更新に失敗しました"
		Case 95
			apstrMsg = "更新が成功しました"
		Case Else
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select
%>
<html>
	<head>
		<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
		<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
		<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>

	<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
			<tr><td>
			<center>
				<strong><font color="red"><%=apstrMsg%></font></strong>
			</center>
			</td></tr>
		</table>
	</body>
</html>
<%
End Sub
%>

