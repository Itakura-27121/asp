<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 店舗メニューマスタの明細表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/07/30 Ver 001 版数を001とする  by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>

<%
	Dim agstrButtonNm		'フォームボタン名(value)
	
	'メイン
	call Main
	
Sub Main()
Dim xMsg
Dim xPhase

	'セッションチェック
	if not cfSessionChk then exit sub

	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if
		
	Select case Request("hidPhase")
	case 7
	'削除
		xMsg="以下の内容を削除しますか？"
		xPhase=1
		agstrButtonNm = "削除"
	case 8
	'新規登録
		'データチェック
		if not afTourokuChk then exit sub
		xMsg="以下の内容を登録しますか？"
		xPhase=3
		agstrButtonNm = "登録"
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		xMsg="以下の内容で更新しますか？"
		xPhase=1
		agstrButtonNm = "更新"
	End select
	%>
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
			<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
			<p><center><font color="red"><%=xMsg%></font></center>
			<input type="hidden" name="hidPhase" value="<%=xPhase%>">
	<%

	call asEditHTML

	'データベース接続解除
	call cfCloseDatabase

End sub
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
'*  更新履歴　: 2004/07/30 Ver 001 版数を001とする  by 山村
'************************************************************************
	'HTML作成
%>
	<table align="center" border="1" cellpadding="2" cellSpacing="1" width="520px" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="25px">
		<td width="17%" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">企業名称(R)</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;<% = Request("hidKigyoNM") %>
			<input type="hidden" name="hidKigyoNm" value="<% = Request("hidKigyoNm") %>">
			<input type="hidden" name="selKigyoCd" value="<% = Request("selKigyoCd") %>"></td></tr>
	<tr height="25px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">店舗コード</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;<% = Request("selTenpoCd") %>
			<input type="hidden" name="selTenpoCd" value="<% = Request("selTenpoCd") %>"></td></tr>
	<tr height="25px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">店舗名称</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;<% = Request("hidTenpoNm") %>
			<input type="hidden" name="hidTenpoNm" value="<% = Request("hidTenpoNm") %>"></td></tr>
	<tr height="25px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">ﾒﾆｭｰｺｰﾄﾞ</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;<% = Request("txtMenuCd") %>
			<input type="hidden" name="txtMenuCd" value="<% = Request("txtMenuCd") %>"></td></tr>
	<tr height="25px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">終了日</font></td>
		<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<%if request("hidEndYear") & "/" & request("hidEndMonth") & "/" & request("hidEndDay") = "/99/99" then%>
				&nbsp;
			<%else%>
				&nbsp;<%=request("hidEndYear") & "/" & request("hidEndMonth") & "/" & request("hidEndDay")%>
			<%end if%>
			<input type="hidden" name="hidEndYear" value="<%=request("hidEndYear")%>">
			<input type="hidden" name="hidEndMonth" value="<%=request("hidEndMonth")%>">
            <input type="hidden" name="hidEndDay" value="<%=request("hidEndDay")%>">
          </td></tr>
    <tr height="25px">
		<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>">&nbsp;</td>
		<td width="43%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center">
			<font color="white">現情報</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center">
			<font color="white">新情報</font></td></tr>
	<tr height="25px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">予約日</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%if request("hidStrYearOld") & "/" & request("hidStrMonthOld") & "/" & request("hidStrDayOld") = "/99/99" then%>
				&nbsp;
			<%else%>
				&nbsp;<%=request("hidStrYearOld") & "/" & request("hidStrMonthOld") & "/" & request("hidStrDayOld")%>
			<%end if%>
			<input type="hidden" name="hidStrYearOld" value="<%=request("hidStrYearOld")%>">
			<input type="hidden" name="hidStrMonthOld" value="<%=request("hidStrMonthOld")%>">
            <input type="hidden" name="hidStrDayOld" value="<%=request("hidStrDayOld")%>">
        <td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%if request("hidStrYearNew") & "/" & request("hidStrMonthNew") & "/" & request("hidStrDayNew") = "/99/99" OR request("hidStrYearNew") & "/" & request("hidStrMonthNew") & "/" & request("hidStrDayNew") = "//" then%>
				&nbsp;
			<%else%>
				&nbsp;<%=request("hidStrYearNew") & "/" & request("hidStrMonthNew") & "/" & request("hidStrDayNew")%>
			<%end if%>
			<input type="hidden" name="hidStrYearNew" value="<%=request("hidStrYearNew")%>">
			<input type="hidden" name="hidStrMonthNew" value="<%=request("hidStrMonthNew")%>">
            <input type="hidden" name="hidStrDayNew" value="<%=request("hidStrDayNew")%>"></td></tr>
	<tr height="25px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ名称</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = Request("hidMenuNmOld") %>
			<input type="hidden" name="hidMenuNmOld" value="<% = Request("hidMenuNmOld") %>"></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = Request("hidMenuNmNew") %>
			<input type="hidden" name="hidMenuNmNew" value="<% = Request("hidMenuNmNew") %>"></td></tr>
	<tr height="25px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ部門名称</font></td>
		<td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = Request("hidBumonNmOld") %>
			<input type="hidden" name="selBumonCdOld" value="<% = Request("selBumonCdOld") %>"></td>
		<td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
		<%if Request("selBumonCdNew") <> "NOSELECT" AND Request("hidBumonNmNew") <> "選択なし" then%>
			&nbsp;<% = Request("hidBumonNmNew") %>
		<%end if%>
		&nbsp;<input type="hidden" name="selBumonCdNew" value="<% = Request("selBumonCdNew") %>"></td></tr>
	<tr height="25px">
		<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">売価</font></td>
		<td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = formatnumber(Request("txtBaikaOld"),0,-1,0,-1) %>
			<input type="hidden" name="txtBaikaOld" value="<% = Request("txtBaikaOld") %>"></td>
		<td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
		<%if Request("txtBaikaNew") <> "" then%>
			&nbsp;<% = formatnumber(Request("txtBaikaNew"),0,-1,0,-1) %>
		<%end if%>
			&nbsp;<input type="hidden" name="txtBaikaNew" value="<% = Request("txtBaikaNew") %>"></td></tr>
	<tr height="25px">
		<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">原価</font></td>
		<td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = formatnumber(Request("txtGenkaOld"),0,-1,0,-1) %>
			<input type="hidden" name="txtGenkaOld" value="<% = Request("txtGenkaOld") %>"></td>
		<td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
		<%if Request("txtGenkaNew") <> "" then%>
			&nbsp;<% = formatnumber(Request("txtGenkaNew"),0,-1,0,-1) %>
		<%end if%>	
			&nbsp;<input type="hidden" name="txtGenkaNew" value="<% = Request("txtGenkaNew") %>"></td></tr>
	<tr height="25px">
		<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">原価率</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = formatnumber(Request("txtGenkaRateOld"),2,-1,0,-1) %>
			<input type="hidden" name="txtGenkaRateOld" value="<% = Request("txtGenkaRateOld") %>"></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>">
		<%if Request("txtGenkaRateNew") <> "" then%>
			&nbsp;<% = formatnumber(Request("txtGenkaRateNew"),2,-1,0,-1) %>
		<%end if%>	
			&nbsp;<input type="hidden" name="txtGenkaRateNew" value="<% = Request("txtGenkaRateNew") %>"></td></tr>
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
	<tr>
		<td NOWRAP align="center">
			<input type="button" value="<% = agstrButtonNm %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="btnKakunin"></td>
		<td NOWRAP align="center">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="subReturn"></td></tr>
	</table>
	</form>
	</td></tr></table>
	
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
'*  更新履歴　: 2001/09/13 Ver 001 版数を001とする  by 山村
'*          　: 2012/05/29 Rev 12.5.29 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************

on error resume next

	afTourokuChk = false

	'データ重複チェック
	xStr ="SELECT ﾒﾆｭｰCD FROM M_店舗ﾒﾆｭｰ" 
	xStr = xStr & " WHERE 企業CD = " & Request("selKigyoCd") 
	xStr = xStr & " AND 店舗CD = " & Request("selTenpoCd") 
	xStr = xStr & " AND ﾒﾆｭｰCD = '" & Request("txtMenuCd") & "'"
	objRS.Open xStr,objConn

	if err<>0 then
		call asDisplayMsg(99)
		exit function
	end if

	if objRS.EOF then
		afTourokuChk = true
	else
		call asDisplayMsg(1)
	end if
	
end function
%>

<%
function afKoushinChk()
'************************************************************************
'*  関数名　　: afKoushinChk
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/09/13 Ver 001 版数を001とする  by 山村
'*          　: 2012/05/29 Rev 12.5.29 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************

on error resume next

	afKoushinChk = false
	
	'データ削除チェック
	xStr ="SELECT ﾒﾆｭｰCD FROM M_店舗ﾒﾆｭｰ" 
	xStr = xStr & " WHERE 企業CD = " & Request("selKigyoCd")
	xStr = xStr & " AND 店舗CD = " & Request("selTenpoCd") 
	xStr = xStr & " AND ﾒﾆｭｰCD = '" & Request("txtMenuCd") & "'"
	objRS.Open xStr,objConn
	if err<>0 then
		call asDisplayMsg(99)
		exit function
	end if

	if objRS.EOF then
		call asDisplayMsg(2)
		exit function
	else
		afKoushinChk = true
	end if
	
end function
%>


<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "メニューコード「" & Request("txtMenuCd") & "」は、すでに登録済みです"
	case 2
		apstrMsg = "メニューコード「" & Request("txtMenuCd") & "」は、他のユーザによりデータが削除されています"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
%>
	
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font>
			</center>
<%
	if apintMsgCd=1 then
%>
			<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmMeisai">
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="selKigyoCd" value="<% = Request("selKigyoCd") %>">
				<input type="hidden" name="selTenpoCd" value="<% = Request("selTenpoCd") %>">
				<input type="hidden" name="txtMenuCd" value="<% = Request("txtMenuCd") %>">
				
				<input type="hidden" name="hidMenuNmOld" value="<% = Request("hidMenuNmOld") %>">
				<input type="hidden" name="txtBaikaOld" value="<% = Request("txtBaikaOld") %>">
				<input type="hidden" name="selBumonCdOld" value="<% = Request("selBumonCdOld") %>">
				<input type="hidden" name="txtGenkaOld" value="<% = Request("txtGenkaOld") %>">
				<input type="hidden" name="txtGenkaRateOld" value="<% = Request("txtGenkaRateOld") %>">
				
				<input type="hidden" name="hidMenuNmNew" value="<% = Request("hidMenuNmNew") %>">
				<input type="hidden" name="txtBaikaNew" value="<% = Request("txtBaikaNew") %>">
				<input type="hidden" name="selBumonCdNew" value="<% = Request("selBumonCdNew") %>">
				<input type="hidden" name="txtGenkaNew" value="<% = Request("txtGenkaNew") %>">
				<input type="hidden" name="txtGenkaRateNew" value="<% = Request("txtGenkaRateNew") %>">
				<input type="hidden" name="hidEndYear" value="<%=request("hidEndYear")%>">
				<input type="hidden" name="hidEndMonth" value="<%=request("hidEndMonth")%>">
                <input type="hidden" name="hidEndDay" value="<%=request("hidEndDay")%>">
				<input type="hidden" name="hidStrYearOld" value="<%=request("hidStrYearOld")%>">
				<input type="hidden" name="hidStrMonthOld" value="<%=request("hidStrMonthOld")%>">
                <input type="hidden" name="hidStrDayOld" value="<%=request("hidStrDayOld")%>">
                <input type="hidden" name="hidStrYearNew" value="<%=request("hidStrYearNew")%>">
				<input type="hidden" name="hidStrMonthNew" value="<%=request("hidStrMonthNew")%>">
                <input type="hidden" name="hidStrDayNew" value="<%=request("hidStrDayNew")%>">
                    
				<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">
				</form>
			<form action="command.asp" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
				<input type="hidden" name="hidCommandPhase">
				<input type="hidden" name="selHyoujiKensuList"></form>
<%	
	end if
%>
		</td></tr>
	</table>
</body>
	
</html>
<% 

End sub
%>

