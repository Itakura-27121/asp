<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="../<% = SUBWIN_STYLESHEET %>">
</head>

<%
    '物流センター利用企業CD
    Const P_CON_BUTSURYU_KIGYO_CODE      = "92005000"
    Const P_CON_BUTSURYU_SHIIRESAKI_CODE = "11101692"
    '変数宣言
	Dim xDaibunruiTblData()	'大分類情報格納配列
	Dim xDaibunriCnt		'大分類情報取得件数

	'メイン
	call asMain

Sub asMain()

	'大分類情報の取得
	CALL asGetDaibunrui
	
'HTML文作成
%>
<body bgcolor="papayawhip">

	<form action="body.asp" method="post" name="frmSearch" target="fraBody">
	<table WIDTH="100%" height="18px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>" align="center">
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidButsuCenCd" value="<%=Request("hidButsuCenCd")%>">
		<input type="hidden" name="hidButsuCenShiireCd" value="<%=Request("hidButsuCenShiireCd")%>">
		<input type="hidden" name="hidRcdNumber" value="0">
	<tr  height="18px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
		<td ALIGN="center"><font color="white">企業食材選択</font></td></tr>
	</table>
	
	<table WIDTH="100%" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>" align="center">
	<tr height="22px">
		<td NOWRAP WIDTH="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
			<font color="white">表示件数</font></td>
		<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
				<option value="5">5</option>
				<option value="10" selected>10</option>
				<option value="15">15</option>
				<option value="20">20</option>
				<option value="25">25</option>
			</select>件</td></tr>
	<tr height="22px">
		<td NOWRAP WIDTH="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
			<font color="white">大分類</font></td>
		<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			<select SIZE="1" NAME="selDaibunrui" style="width:100%;HEIGHT:20px">
<%	CALL csMakeList(xDaibunruiTblData,0,1,null,true,xDaibunriCnt) %>
			</select></td></tr>
	<tr height="22px">
		<td NOWRAP WIDTH="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
			<font color="white">コード</font></td>
		<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			<input type="text" name="txtFrom" style="HEIGHT: 20px; WIDTH: 100px;ime-mode:disabled;" maxlength="13" style="text-align:right" onfocus="this.focus();">
			～
			<input type="text" name="txtTo" style="HEIGHT: 20px; WIDTH: 100px;ime-mode:disabled;" maxlength="13" style="text-align:right" onfocus="this.focus();">
		</td></tr>
	<tr height="22px">
		<td NOWRAP WIDTH="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">名称</font></td>
		<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			＊<input type="text" name="txtKana" style="HEIGHT: 20px; WIDTH: 180px">＊</td></tr>
	<tr height="22px">
		<td NOWRAP WIDTH="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">規格</font></td>
		<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			＊<input type="text" name="txtKikaku" style="HEIGHT: 20px; WIDTH: 180px">＊</td></tr>
	<tr height="22px">
		<td NOWRAP WIDTH="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">取扱</font></td>
		<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			<input type="radio" id="rdoHandling0" name="rdoHandling" value="0" checked>
				<label for="rdoHandling0">取扱中</label>
			</input>
			<input type="radio" id="rdoHandling1" name="rdoHandling" value="1">
				<label for="rdoHandling1">全て</label>
			</input>
			<input type="radio" id="rdoHandling2" name="rdoHandling" value="2">
				<label for="rdoHandling2">取扱終了</label>
			</input>
		</td></tr>
	</table>
	</form>
	
</body>
</html>
<%
end sub
%>

<% 
SUB asGetDaibunrui()
'************************************************************************
'*  関数名　　: Sub asGetDaibunrui() 
'*  版数　　　: 001
'*  機能概要　: 大分類情報の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/17 Ver 001 版数を001とする  by Yama。
'*            : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
Dim xSql

	'SQL文
	xSql = Empty
	xSql = xSql & " SELECT 大分類CD,大分類名称 FROM M_大分類 WHERE "
	'企業ログイン時
 	if CStr(Session("wk_ComType"))=CStr(CON_HONBU) then
		xSql = xSql & " 企業CD = " & Session("wk_ComCd")
	'仕入先ログイン時
 	elseif CStr(Session("wk_ComType"))=CStr(CON_SIIRE) then
		xSql = xSql & " 企業CD = " 
		xSql = xSql & " (SELECT DISTINCT "
        xSql = xSql & "         M_物流ｾﾝﾀｰ営業所店舗関連.企業CD "
		xSql = xSql & "  FROM   M_物流ｾﾝﾀｰ営業所店舗関連 "
		xSql = xSql & "  WHERE  M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = " & CStr(Session("wk_ComCD"))
        If CStr(Session("wk_ComCD")) = P_CON_BUTSURYU_SHIIRESAKI_CODE Then
            'Ｅ＆仕入先の場合、物流センター利用企業以外の企業CDは見ない
		    xSql = xSql & " AND M_物流ｾﾝﾀｰ営業所店舗関連.企業CD   = " & P_CON_BUTSURYU_KIGYO_CODE
        End If
		xSql = xSql & " )"	
	end if
	xSql = xSql & " ORDER BY 大分類CD "
	
	'検索データの取得
	call cfMkArraySearchData(xSql,xDaibunriCnt,xDaibunruiTblData,true)
	
END SUB
%>