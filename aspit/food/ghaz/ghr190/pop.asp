<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
	Dim apstrLblNouhinbiDate	'納品日ラベル
	'納品日ラベル取得
	If Not afGetLblNouhinbiDate(SESSION("WK_ComCD"), apstrLblNouhinbiDate) Then
		apstrLblNouhinbiDate = "納品日"
	End If
	
Function afGetLblNouhinbiDate(ByVal vKigyoCd, ByRef rValue)
'************************************************************************
'*	関数名		: Function afGetLblNouhinbiDate()
'*	機能概要	: 納品日ラベル取得
'*	引数		: ByVal vKigyoCd      :企業CD(IN)
'*				: ByRef rValue        :納品日ラベル(OUT)
'*	戻り値		: True:成功 False:失敗
'*	備考		: 
'*	更新履歴	: Rev 12.6.26 【案件No.369】[アイビイケイ] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*  　　　　　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'************************************************************************
Dim xTemp
	
	afGetLblNouhinbiDate = False
	
	'M_部門検索
	xStr = ""
	xStr = xStr & "SELECT 置換ﾗﾍﾞﾙ"
	xStr = xStr & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	xStr = xStr & " WHERE 企業区分=3"
	xStr = xStr & "   AND 企業CD=" & vKigyoCd
	xStr = xStr & "   AND 元ﾗﾍﾞﾙ='納品日'"
	'SQL実行
	Select Case cfGetSearchData(xStr, xTemp, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblNouhinbiDate(pop.asp):" & err.Description & "【SQL】" & xStr, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			rValue = "納品日"
		Case SQL_SUCCESS
			rValue = xTemp
	End Select
	
	'正常終了
	afGetLblNouhinbiDate = True
	
End Function

Dim xRowspan

if Trim(request("hidHattyuCommentReportFlg")) = "1" then
	xRowspan = 3
else
	xRowspan = 2
end if

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<title>項目説明</title>
</head>

<body>

	<center>
	<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" 
		 bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
    <tr height="22px" bgcolor="<% = ORDER_TABLE_TITLE %>"> 
		<td width="90px" nowrap align="center">
			<font color="white">項目</font></td> 
		<td width="465px" nowrap align="center" colspan="2">
			<font color="white">内容</font></td> 
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="center" rowspan="<%=xRowspan%>" bgcolor="<% = ORDER_TABLE_TITLE %>">
			<font color="white">出力区分</font></td> 
		<td nowrap align="left">発注実績</td> 
 		<td nowrap align="left">発注入力で入力した数量です(締前のデータも表示されます)。<br>週間発注入力分も含みます。</td></tr>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="left" >納品予定</td> 
 		<td nowrap align="left">締後の入荷予定です。仕入先様より発行した新規伝票も含みます。</td></tr>

<%if Trim(request("hidHattyuCommentReportFlg")) = "1" then%> 		
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="left" >発注コメント表示</td> 
 		<td align="left">入力された発注コメントを表示します。<br>
 								以下条件が全て満たされた場合のみ表示されます。<br>
 								&lt;条件&gt;<br>
 								発注コメント表示&nbsp;：&nbsp;チェック有<br>
 								表示内容&nbsp;：&nbsp;数量<br>
 								出力順&nbsp;：&nbsp;&quot;仕入先CD、食材CD&quot;<br>&nbsp;&nbsp;&nbsp;&nbsp;または &quot;仕入先CD、大分類CD、食材CD&quot;<br>&nbsp;&nbsp;&nbsp;&nbsp;または &quot;仕入先CD、大分類CD、中分類CD、食材CD&quot;<br>
 								</td></tr>
<%end if%>
	<tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="center" bgcolor="<% = ORDER_TABLE_TITLE %>"><font color="white">出力順</font></td>
		<td align="left" colspan="2">表示される明細の出力順を選択します。「仕入先」が含まれている場合は仕入先の情報も表示します。また、「科目」が含まれている場合は科目の情報も表示します。</td> 
	</tr>

    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="center" rowspan="2" bgcolor="<% = ORDER_TABLE_TITLE %>">
			<font color="white">表示単位</font></td> 
		<td nowrap align="left">発注単位</td> 
 		<td nowrap align="left">発注単位での数量を表示します。<br>入荷予定で発注単位を選択した場合、端数は四捨五入されます。</td></tr>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="left">単価単位</td> 
 		<td nowrap align="left">単価単位(在庫単位)での数量を表示します。<br>単価単位(数量)=発注単位(数量)×発注入数</td></tr>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="center" bgcolor="<% = ORDER_TABLE_TITLE %>">
			<font color="white">基点<% = apstrLblNouhinbiDate %></font></td> 
 		<td nowrap align="left" colspan="2">指定した基点<% = apstrLblNouhinbiDate %>から1週間(7日間)のデータを表示します。</td></tr>
	</table><br>
 	<input type="button" name="btnClose" onclick="parent.close();" value="閉じる">
	</center>
	
</BODY>
</HTML>
