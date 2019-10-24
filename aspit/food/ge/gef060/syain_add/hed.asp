<%@ Language=VBScript %>
<% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<!--#INCLUDE FILE="../../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名　　: hed.asp
'*  機能概要　　　: 検索部の表示
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../../common/ss_subwin.css">
</head>

<%
	Dim aplngKigyoCd	'企業CD
	Dim aplngTenpoCnt	'店舗ﾃﾞｰﾀ総数
	Dim apstrTenpoData()'店舗ﾃﾞｰﾀ
	Dim aplngBushoCnt	'部署ﾃﾞｰﾀ総数
	Dim apstrBushoData()'部署ﾃﾞｰﾀ
	Dim aplngKanriCnt	'管理区分ﾃﾞｰﾀ総数
	Dim apstrKanriData()'管理区分ﾃﾞｰﾀ
	
	'メイン
	Call asMain

Sub asMain()

	'セッションチェック
	If Not cfSessionChk() Then Exit Sub
	
	aplngKigyoCd = Request.QueryString("hidKigyoCd")
	
	'店舗ﾃﾞｰﾀ取得
	If Not afGetTenpo() Then Exit Sub
	
	'部署ﾃﾞｰﾀ取得
	If Not afGetBusho() Then Exit Sub
	
	'管理区分ﾃﾞｰﾀ取得
	If Not afGetKanriKubun() Then Exit Sub
	
	'HTML文作成
%>
<body bgcolor="papayawhip">

<form action="body.asp" method="post" name="frmSearch" target="fraBody">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<table WIDTH="240px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>" align="center">
		<tr bgcolor="<% = SUBWIN_TABLE_TITLE %>">
			<td align="center"><font color="white">従業員選択</font>
			<input type="hidden" name="hidKigyoCd"    value="<%=aplngKigyoCd%>">
			<input type="hidden" name="hidDate"       value="<%= Request.QueryString("hidDate")%>">
			<input type="hidden" name="hidBaseDate"   value="<%= Request.QueryString("hidBaseDate")%>">
			<input type="hidden" name="hidSessionId"  value="<%= Replace(Request.QueryString("hidSessionId"),"'","")%>">
			<input type="hidden" name="hidCreateDate" value="<%= Replace(Request.QueryString("hidCreateDate"),"'","")%>">
			<input type="hidden" name="hidKaisiTime"  value="<%= Request.QueryString("hidKaisiTime") %>">
			<input type="hidden" name="hidTenpoCd"    value="<%= Request.QueryString("hidTenpoCd") %>">
			<input type="hidden" name="hidBushoCd"    value="<%= Request.QueryString("hidBushoCd") %>">
		</td>
		</tr>
	</table>
			
	<table WIDTH="240px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>" align="center">
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
				<font color="white">表示件数</font>
			</td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
				<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
					<option value="5">5</option>
					<option value="10" selected>10</option>
					<option value="15">15</option>
					<option value="20">20</option>
					<option value="25">25</option>
				</select>件
			</td>
		</tr>
<%	If Cstr(SESSION("wk_ComType")) <> CON_TENPO Then%>
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
				<font color="white">店舗</font>
			</td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
				<select name="selTenpo" size="1" style="width:100%">
					<%Call csMakeList(apstrTenpoData,0,1,Request("hidTenpoCd"),True,aplngTenpoCnt)%>
				</select>
			</td>
		</tr>
<%	End If%>
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
				<font color="white">部署</font>
			</td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
				<select name="selBusho" size="1" style="width:100%">
					<%Call csMakeList(apstrBushoData,0,1,Request("hidBushoCd"),True,aplngBushoCnt)%>
				</select>
			</td>
		</tr>
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
				<font color="white">管理区分</font>
			</td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
				<select name="selKanriKubun" size="4" style="width:100%" multiple>
					<%Call csMakeList(apstrKanriData,0,1,"NOSELECT",True,aplngKanriCnt)%>
				</select>
			</td>
		</tr>
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
				<font color="white">コード</font>
			</td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
				<input type="text" name="txtFrom" style="height:20px; width:63px; ime-mode:disabled;" maxlength="8" style="text-align:right">
				～
				<input type="text" name="txtTo" style="height:20px; width:63px; ime-mode:disabled;" maxlength="8" style="text-align:right">
			</td>
		</tr>
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
				<font color="white">名称</font>
			</td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
				＊<input type="text" name="txtKana" style="height:22px; width:135px; ime-mode:active;">＊
<%	If Cstr(SESSION("wk_ComType")) = CON_TENPO Then%>
				<input type="hidden" name="selTenpo" value="<%=Request("hidTenpoCd")%>">
<%	End If%>
			</td>
		</tr>
	</table>
</form>
</body>
</html>
<%
End Sub
%>

<%
Function afGetTenpo()
'************************************************************************
'*  関数名　　: Function afGetTenpo()
'*  機能概要　: 店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
Dim xSql
	
	afGetTenpo = False	'初期化
	
	'店舗M検索
	xSql = "SELECT M_店舗.店舗CD,M_店舗.店舗名称"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99'"
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111)"
	xSql = xSql & "             ELSE '9999/99/99' END)>='" & Request.QueryString("hidBaseDate") & "'"
	xSql = xSql & " ORDER BY M_店舗.店舗CD"
	Select Case cfMkArraySearchData(xSql,aplngTenpoCnt,apstrTenpoData,True)
		Case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afGetTenpo(hed.asp):" & err.Description & "【SQL】" & xSql, "Error","syain_add")
			Call asDisplayMsg(99)
			Exit Function
		Case SQL_DATA_NONE
		'検索データ無し
			Call asDisplayMsg(1)
			Exit Function
	End Select

	afGetTenpo = True	'戻値ｾｯﾄ

End Function
%>

<%
Function afGetBusho()
'************************************************************************
'*  関数名　　: Function afGetBusho()
'*  機能概要　: 部署データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
Dim xSql

	afGetBusho = False	'初期化
	
	'部署M検索
	xSql = "SELECT 部署CD,部署名称"
	xSql = xSql & "  FROM M_部署"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & " ORDER BY 部署CD"
	Select Case cfMkArraySearchData(xSql,aplngBushoCnt,apstrBushoData,True)
		Case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afGetBusho(hed.asp):" & err.Description & "【SQL】" & xSql, "Error","syain_add")
			Call asDisplayMsg(99)
			Exit Function
		Case SQL_DATA_NONE
		'検索データ無し
			Call asDisplayMsg(2)
			Exit Function
	End Select

	afGetBusho = True	'戻値ｾｯﾄ

End Function
%>

<%
Function afGetKanriKubun()
'************************************************************************
'*  関数名　　: Function afGetKanriKubun()
'*  機能概要　: 管理区分データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
Dim xSql
	
	afGetKanriKubun = False	'初期化
	
	'管理区分M検索
	xSql = "SELECT 管理区分CD,管理区分名称"
	xSql = xSql & "   FROM M_管理区分"
	xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "  ORDER BY 管理区分CD"
	Select Case cfMkArraySearchData(xSql,aplngKanriCnt,apstrKanriData,True)
		Case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afGetKanriKubun(hed.asp):" & err.Description & "【SQL】" & xSql, "Error","syain_add")
			Call asDisplayMsg(99)
			Exit Function
		Case SQL_DATA_NONE
		'検索データ無し
	End Select

	afGetKanriKubun = True	'戻値ｾｯﾄ

End Function
%>

<%
Sub asDisplayMsg(vMessageCd)
'************************************************************************
'*  関数名　　: Sub asDisplayMsg
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: vMessageCd : ﾒｯｾｰｼﾞCD
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
Dim xMessage

	Select Case Cint(vMessageCd)
		Case 1
			xMessage = "店舗マスタが登録されていません"
		Case 1
			xMessage = "部署マスタが登録されていません"
		Case 99
			xMessage = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
	
%>
	<script Language="JavaScript">
	<!--
		top.location.href = "error.asp?errorMsg=<% = xMessage %>";
	-->
	</script>
<%
End Sub
%>