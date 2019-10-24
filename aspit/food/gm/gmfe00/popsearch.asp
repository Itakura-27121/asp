<%@ Language=VBScript %> <% Option Explicit %>
<%
'************************************************************************
'*  ファイル名      : popsearch.asp
'*  版数            : 001
'*  機能概要        : 検索条件指定画面を表示
'*  備考            :
'*  更新履歴        : 2007/01/10 Rev6.12.27 新規作成 by 安倍
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp" -->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>オーダブック作成支援</title>
</head>

<script Language="JavaScript">
<!--
	history.forward();
-->
</script>

<%
	' グローバル変数定義
	Dim aglngKigyoCd
	Dim aglngTenpoCd
	Dim aglngTenpoKubun
	Dim agstrSessionId
	Dim agstrSakuseiJikan
	Dim aglngHyoujiKensu
	Dim agstrKensakuJyouken		' 検索条件(0:業態 1:店舗)
	Dim aglngKeyCd				' 業態CD or 店舗CD
	Dim agstrKeyNm				' 業態名称 or 店舗名称
	Dim aglngHattyuBunruiCd		' 業態発注分類CD or 発注分類CD
	Dim agstrHattyuBunruiNm		' 業態発注分類名称 or 発注分類名称
	Dim aglngSyokuzaiKensu		' 登録食材件数

	Dim agstrShiiresakiTbl()
	Dim aglngShiiresakiCnt
	Dim aglngShiiresakiResult
	Dim agstrSyokuzaiDaibunruiTbl()
	Dim aglngSyokuzaiDaibunruiCnt
	Dim aglngSyokuzaiDaibunruiResult
	Dim agstrSyokuzaiTyubunruiTbl()
	Dim aglngSyokuzaiTyubunruiCnt
	Dim aglngSyokuzaiTyubunruiResult

	Call csGetCookie()
	Call asMain()

Sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	' セッションチェック
	If Not cfSessionChk Then Exit Sub

	aglngKigyoCd = Session("wk_ComCd")
	aglngTenpoCd = Session("wk_BrcCd")
	agstrSessionId = Request("hidSessionId")
	agstrSakuseiJikan = Request("hidSakuseJikan")
	agstrKensakuJyouken = Request("hidKensakuJyouken")
	aglngKeyCd = Request("hidKeyCd")
	agstrKeyNm = Request("hidKeyNm")
	aglngHattyuBunruiCd = Request("hidHattyuBunruiCd")
	agstrHattyuBunruiNm = Request("hidHattyuBunruiNm")
	aglngSyokuzaiKensu = Request("hidSyokuzaiKensu")
	aglngHyoujiKensu = Request("selPopHyoujiKensu")

	If Not cfConnectDatabase Then
		Call csOutputLogTxt(Err.Number, Err.Description, "Error", "gmfe00")
		Exit Sub
	End If

	' 店舗区分を取得
	If afGetTenpoKubun = False Then
		Call cfCloseDatabase()
		Exit Sub
	End If

	' 仕入先を取得
	If afGetShiiresaki = False Then
		Call cfCloseDatabase()
		Exit Sub
	End If
	' 食材大分類を取得
	If afGetSyokuzaiDaibunrui = False Then
		Call cfCloseDatabase()
		Exit Sub
	End If
	' 食材中分類を取得
	If afGetSyokuzaiTyubunrui = False Then
		Call cfCloseDatabase()
		Exit Sub
	End If

	' 検索条件指定画面HTML作成
	Call asEditHTML()

	Call cfCloseDatabase()
	Exit Sub
End Sub
%>

<%
Sub asEditHTML
'************************************************************************
'*  関数名      : Sub asEditHTML()
'*  版数        : 001
'*  機能概要    : HTML作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xIdx
	Dim xChecked()
	Dim xName

	If agstrKensakuJyouken = 1 Then
		xName = "店舗名"
	Else
		xName = "業態名"
	End If

%>
<script language ="JavaScript">
<!--
// リセットボタンハンドラ
function afReset() {
	var	apIdx;
	frmPopSearch.reset();
	asGetCookie();
	return true;
}
// Cookieから初期値を取得
function asGetCookie() {
	var apTemp;

	// 表示件数
	apTemp = csGetCookie("DefaultPopHyoujiKensu");
	if(apTemp == ""){apTemp = 10;};
	frmPopSearch.selPopHyoujiKensu.value = apTemp;

	return false;
}

-->
</script>

<body onload="asGetCookie();">
	<form name="frmPopSearch" method="post" action="" target="" onsubmit="return false;">
	<table align="center" width="680px" border="1" cellspacing="1" cellpadding="1"
		bordercolor="<%= MASTER_TABLE_BORDERCOLOR %>"
		bordercolordark="<%= MASTER_TABLE_BORDERCOLORDARK %>"
		bordercolorlight="<%= MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="23px">
			<!-- 業態名 or 店舗名 -->
			<td align="left" width="75px" bgcolor="<%= MASTER_TABLE_TITLE %>"><font color="white"><%=xName%></font></td>
			<td width="265px" bgcolor="<%= MASTER_TABLE_FIELD %>"><%= agstrKeyNm %></td>
			<!-- 表示件数 and 入力リセット -->
			<td align="left" width="75ox" bgcolor="<%= MASTER_TABLE_TITLE %>"><font color="white">表示件数</font></td>
			<td width="165px" bgcolor="<%= MASTER_TABLE_FIELD %>">
				<select name="selPopHyoujiKensu">
<%	For xIdx = 0 To 100 Step 5 %>
<%		Select Case xIdx %>
<%			Case 5, 10, 15, 20, 25, 50, 100 %>
<%				If xIdx = CLng(aglngHyoujiKensu) Then %>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
<%				Else %>
					<option value="<%=xIdx%>"><%=xIdx%></option>
<%				End If %>
<%		End Select %>
<%	Next %>
				</select>件
			</td>
			<td align="center" width="100px" bgcolor="<%= MASTER_TABLE_FIELD %>">
				<input type="button" name="btnReset" value="入力リセット" onclick="afReset();">
			</td>
		</tr>
		<tr height="23px">
			<!-- 発注分類名 -->
			<td align="left" width="75px" bgcolor="<%= MASTER_TABLE_TITLE %>"><font color="white">発注分類名</font></td>
			<td width="265px" bgcolor="<%= MASTER_TABLE_FIELD %>"><%= agstrHattyuBunruiNm %></td>
			<!-- 現設定件数 -->
			<td align="left" width="75px" bgcolor="<%= MASTER_TABLE_TITLE %>"><font color="white">現設定件数</font></td>
			<td colspan="2" width="265px" bgcolor="<%= MASTER_TABLE_FIELD %>"><%= aglngSyokuzaiKensu %>件</td>
		</tr>
		<tr height="23px">
			<!-- 表示食材-->
			<td align="left" width="75px" bgcolor="<%= MASTER_TABLE_TITLE %>"><font color="white">表示食材</font></td>
			<td width="605px" bgcolor="<%= MASTER_TABLE_FIELD %>" colspan="4">
				<input type="checkbox" name="chkSentaku" checked onclick="">選択&nbsp;&nbsp;
				<input type="checkbox" name="chkNoSentaku" onclick="">選択無&nbsp;&nbsp;
				<input type="checkbox" name="chkShinki" onclick="">新規追加&nbsp;&nbsp;
				<input type="checkbox" name="chkNoModify" onclick="">変更無&nbsp;&nbsp;
				<input type="checkbox" name="chkDelete" onclick="">削除&nbsp;&nbsp;
				<input type="checkbox" name="chkNone" onclick="">未設定(全発注分類)&nbsp;&nbsp;
				<input type="checkbox" name="chkAll" onclick="">全て
			</td>
		</tr>
		<tr height="23px">
			<!-- 仕入先 -->
			<td align="left" width="75px" bgcolor="<%= MASTER_TABLE_TITLE %>"><font color="white">仕入先</font></td>
			<td width="605px" bgcolor="<%= MASTER_TABLE_FIELD %>" colspan="4">
				<select name="selShiiresaki" style="width:100%" multiple size="3">
<%	For xIdx = 0 To UBound(agstrShiiresakiTbl, 2) %>
<%		If xIdx = 0 Then %>
					<option value="<%=agstrShiiresakiTbl(0, xIdx)%>" selected><%=agstrShiiresakiTbl(1, xIdx)%></option>
<%		Else %>
					<option value="<%=agstrShiiresakiTbl(0, xIdx)%>"><%=agstrShiiresakiTbl(1, xIdx)%></option>
<%		End If %>
<%	Next %>
				</select>
			</td>
		</tr>
		<tr height="23px">
			<!-- 食材大分類 -->
			<td align="left" width="75px" bgcolor="<%= MASTER_TABLE_TITLE %>"><font color="white">食材大分類</font></td>
			<td width="265px" bgcolor="<%= MASTER_TABLE_FIELD %>">
				<select name="selDaibunrui" style="width:100%" multiple size="3">
<%	For xIdx = 0 To UBound(agstrSyokuzaiDaibunruiTbl, 2) %>
<%		If xIdx = 0 Then %>
					<option value="<%=agstrSyokuzaiDaibunruiTbl(0, xIdx)%>" selected><%=agstrSyokuzaiDaibunruiTbl(1, xIdx)%></option>
<%		Else %>
					<option value="<%=agstrSyokuzaiDaibunruiTbl(0, xIdx)%>"><%=agstrSyokuzaiDaibunruiTbl(1, xIdx)%></option>
<%		End If %>
<%	Next %>
				</select>
			</td>
			<!-- 食材中分類 -->
			<td align="left" width="75px" bgcolor="<%= MASTER_TABLE_TITLE %>"><font color="white">食材中分類</font></td>
			<td colspan="2" width="265px" bgcolor="<%= MASTER_TABLE_FIELD %>">
				<select name="selTyubunrui" style="width:100%" multiple size="3">
<%	For xIdx = 0 To UBound(agstrSyokuzaiTyubunruiTbl, 2) %>
<%		If xIdx = 0 Then %>
					<option value="<%=agstrSyokuzaiTyubunruiTbl(1, xIdx)%>" selected><%=agstrSyokuzaiTyubunruiTbl(2, xIdx)%></option>
<%		Else %>
					<option value="<%=agstrSyokuzaiTyubunruiTbl(1, xIdx)%>"><%=agstrSyokuzaiTyubunruiTbl(2, xIdx)%></option>
<%		End If %>
<%	Next %>
				</select>
			</td>
		</tr>
		<tr height="23px">
			<!-- 食材コード -->
			<td align="left" width="75px" bgcolor="<%= MASTER_TABLE_TITLE %>"><font color="white">食材ｺｰﾄﾞ</font></td>
			<td width="605px" bgcolor="<%= MASTER_TABLE_FIELD %>" colspan="4">
				<input type="text" name="txtSyokuzaiCdFrom" style="width:120px; text-align:right" maxlength="13">&nbsp;～&nbsp;
				<input type="text" name="txtSyokuzaiCdTo"   style="width:120px; text-align:right" maxlength="13">
			</td>
		</tr>
		<tr height="23px">
			<!-- 食材名称 -->
			<td align="left" width="75px" bgcolor="<%= MASTER_TABLE_TITLE %>"><font color="white">食材名称</font></td>
			<td width="605px" bgcolor="<%= MASTER_TABLE_FIELD %>" colspan="4">
				&nbsp;＊<input type-"text" name="txtSyokuzaiNm" style="width:250px; text-align:left;">＊
			</td>
		</tr>
	</table>
		<input type="hidden" name="hidSessionId" value="<%= agstrSessionId %>">
		<input type="hidden" name="hidSakuseJikan" value="<%= agstrSakuseiJikan %>">
		<input type="hidden" name="hidKensakuJyouken" value="<%= agstrKensakuJyouken %>">
		<input type="hidden" name="hidKeyCd" value="<%= aglngKeyCd %>">
		<input type="hidden" name="hidKeyNm" value="<%= agstrKeyNm %>">
		<input type="hidden" name="hidHattyuBunruiCd" value="<%= aglngHattyuBunruiCd %>">
		<input type="hidden" name="hidHattyuBunruiNm" value="<%= agstrHattyuBunruiNm %>">
		<input type="hidden" name="hidSyokuzaiKensu" value="<%= aglngSyokuzaiKensu %>">
		<input type="hidden" name="hidKensakuHoukou" value="<%= Request("hidKensakuHoukou")%>">
	</form>
</body>
<%
End Sub
%>
<%
Function afGetTenpoKubun()
'************************************************************************
'*  関数名      : Function afTenpoKubun()
'*  版数        : 001
'*  機能概要    : 店舗区分を取得
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	afGetTenpoKubun = False

	xSql = "select 店舗区分 from M_店舗 where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
	Call cfGetSearchData(xSql, aglngTenpoKubun, false)

	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
		Exit Function
	End If

	afGetTenpoKubun = True
	Exit Function
End Function
%>
<%
Function afGetShiiresaki()
'************************************************************************
'*  関数名      : Function afGetShiiresaki()
'*  版数        : 001
'*  機能概要    : 仕入先リストボックス用配列を作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	afGetShiiresaki = False

	xSql = " select M_店舗仕入先選択.仕入先CD, M_企業仕入先.仕入先略称 "
	xSql = xSql & " from M_店舗仕入先選択 inner join M_企業仕入先 on "
	xSql = xSql & " M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD "
	xSql = xSql & " and M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD "
''
	xSql = xSql & " left join M_店舗 on "
	xSql = xSql & " M_店舗仕入先選択.企業CD = M_店舗.企業CD and M_店舗仕入先選択.店舗CD = M_店舗.店舗CD "
''
	xSql = xSql & " where M_店舗仕入先選択.企業CD = " & aglngKigyoCd
	If CStr(agstrKensakuJyouken) = "0" Then
		' 業態
		xSql = xSql & " and M_店舗.業態CD = " & aglngKeyCd
	Else
		' 店舗
		xSql = xSql & " and M_店舗仕入先選択.店舗CD = " & aglngKeyCd
	End If
''	If CLng(aglngTenpoKubun) = 0 Then
''		xSql = xSql & " and M_店舗仕入先選択.店舗CD = " & aglngTenpoCd
''	End If
	xSql = xSql & " group by M_店舗仕入先選択.仕入先CD, M_企業仕入先.仕入先略称 "
	xSql = xSql & " union select 0, '選択なし' from M_店舗仕入先選択 "
	xSql = xSql & " order by M_店舗仕入先選択.仕入先CD "

	Select Case cfMkArraySearchData(xSql, aglngShiiresakiCnt, agstrShiiresakiTbl, false)
		Case SQL_DATA_NONE
			Call asErrorHTML(1)
			Exit Function
		Case SQL_SUCCESS
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & " :[" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
	End Select

	afGetShiiresaki = True
	Exit Function

End Function
%>
<%
Function afGetSyokuzaiDaibunrui()
'************************************************************************
'*  関数名      : Function afGetSyokuzaiDaibunrui()
'*  版数        : 001
'*  機能概要    : 食材大分類マスタから情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	afGetSyokuzaiDaibunrui = False

	xSql = "select M_大分類.大分類CD, M_大分類.大分類名称 from M_大分類 "
	xSql = xSql & " where M_大分類.企業CD = " & aglngKigyoCd
	xSql = xSql & " union select 0, '選択なし' from M_大分類 "
	xSql = xSql & " order by M_大分類.大分類CD "

	Select Case cfMkArraySearchData(xSql, aglngSyokuzaiDaibunruiCnt, agstrSyokuzaiDaibunruiTbl, false)
		Case SQL_DATA_NONE
			Call asErrorHTML(2)
			Exit Function
		Case SQL_SUCCESS
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & " :[" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
	End Select

	afGetSyokuzaiDaibunrui = True
	Exit Function
End Function
%>
<%
Function afGetSyokuzaiTyubunrui()
'************************************************************************
'*  関数名      : Function afGetSyokuzaiTyubunrui()
'*  版数        : 001
'*  機能概要    : 食材中分類マスタから情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	afGetSyokuzaiTyubunrui = False

	xSql = "select M_中分類.大分類CD, M_中分類.中分類CD, M_中分類.中分類名称 from M_中分類 "
	xSql = xSql & " where M_中分類.企業CD = " & aglngKigyoCd
	xSql = xSql & " union select 0, 0, '選択なし' from M_中分類 "
	xSql = xSql & " order by M_中分類.大分類CD, M_中分類.中分類CD "

	Select Case cfMkArraySearchData(xSql, aglngSyokuzaiTyubunruiCnt, agstrSyokuzaiTyubunruiTbl, false)
		Case SQL_DATA_NONE
			Call asErrorHTML(3)
			Exit Function
		Case SQL_SUCCESS
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & " :[" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
	End Select

	afGetSyokuzaiTyubunrui = True
	Exit Function
End Function
%>
<%
Sub asErrorHTML(aplngErrNo)
'************************************************************************
'*  関数名      : Sub asErrorHTML()
'*  版数        : 001
'*  機能概要    : エラー画面HTML作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xMsg

	Select Case aplngErrNo
		Case 1
			xMsg = "仕入先が登録されていません"
		Case 2
			xMsg = "食材大分類が登録されていません"
		Case 3
			xMsg = "食材中分類が登録されていません"
		Case Else
			xMsg = "処理がタイムアウトになりました<br>時間を置いて再度実行してください"
	End Select

%>
	<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<td nowrap align="center">
			<center>
				<p align="center"><font color="red"><strong><%= xMsg %></strong></font></p>
			</center>
		</td>
		</table>
	</body>
</html>
<%
End Sub
%>



