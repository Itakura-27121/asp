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
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: POSﾒﾆｭｰﾘﾝｸﾏｽﾀの登録
'*  備考　　　　　:
'*  更新履歴　　　: 2004/10/13 Ver 001 版数を001とする  by 山村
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
//ブラウザの戻るﾎﾞﾀﾝの無効化
	history.forward(); 

function ajChange(jIndex)
{
	var jRyo;
	if (idNaiyo.length>0){
		jRyo=Number(frmUpdate.txtRyo[jIndex].value)+Number(frmUpdate.txtRyo[jIndex].value*frmUpdate.selUp[jIndex].value/100);
		if (isNaN(jRyo)==false){
			frmUpdate.hidRyo[jIndex].value=jRyo;
			idNaiyo[jIndex].innerText=jRyo;}}
	else{
		jRyo=Number(frmUpdate.txtRyo.value)+Number(frmUpdate.txtRyo.value*frmUpdate.selUp.value/100);
		if (isNaN(jRyo)==false){
			frmUpdate.hidRyo.value=jRyo;
			idNaiyo.innerText=jRyo;}}
	
}	

function ajSentaku(jFlg)
{
	var jIdx;
	if (frmUpdate.chkOn.length>0){
		for (jIdx=0;jIdx<frmUpdate.chkOn.length;jIdx++){
			frmUpdate.chkOn[jIdx].checked=jFlg;}}
	else{
		frmUpdate.chkOn.checked=jFlg;}
}
function ajChkSu()
{
	var jIdx;
	if (frmUpdate.chkOn.length>0){
		for (jIdx=0;jIdx<frmUpdate.chkOn.length;jIdx++){
			if (csFuncIsCode(frmUpdate.txtRyo[jIdx],0)==false){return false;}					
			if (frmUpdate.txtRyo[jIdx].value==''){
				frmUpdate.hidRyo[jIdx].value=0}}}
	else{
		if (csFuncIsCode(frmUpdate.txtRyo,0)==false){return false;}					
		if (frmUpdate.txtRyo.value==''){
			frmUpdate.txtRyo.value=0;}}
			
	frmUpdate.submit();
}
<%
	call csFuncIsCode
%>

//-->
</script>
<%
Dim aplngKigyoCd			'企業CD
Dim apSelTenpoCd			'店舗CD
Dim apSelMenuCd				'ﾒﾆｭｰCD
Dim apstrMenuData()			'ﾒﾆｭｰﾃﾞｰﾀ
Dim apstrPosMenuData()		'ﾒﾆｭｰﾃﾞｰﾀ
Dim apintPhase

	'メイン
	call asMain
	
sub asMain()
	
	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	aplngKigyoCd = Session("wk_ComCD")		'企業コード
	apSelTenpoCd = Request("selTenpoCd")	'店舗CD
	apSelMenuCd = Request("selMenuCd")		'店舗CD
	apintPhase = Request("hidPhase")		'ﾌｪｰｽﾞ

	select case cint(apintPhase)
	case 9
		if Not(afUpdData()) then exit sub
		call asDisplayMsg(10)	
	case else
		if afGetMenu() then	
			call asEditHTML()
		end if
	end select
	
	call cfCloseDatabase()
	
End sub
%>


	
<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx
Dim xLoop
Dim xDmChecked
Dim xChecked
Dim xBgColor
Dim xTemp
Dim xTmpRyo

%>
<body>
	<table height="100%" width="100%">
	<tr align="center" valign="top">
		<td NOWRAP align="center" WIDTH="100%">
		<form action="meisai.asp" method="post" name="frmUpdate" target="fraMeisai" onsubmit="return false">
			<table WIDTH="650px">
			<tr height="20px" valign="bottom">
				<td width="110px" align="left">
					<input type="button" value="全選択" style="HEIGHT: 20px; WIDTH: 50px" onclick="ajSentaku(true);" name="btnSerch">
					<input type="button" value="全解除" style="HEIGHT: 20px; WIDTH: 50px" onclick="ajSentaku(false);" name="btnSerch"></td>
				<td width="15px" align="right" valign="bottom" nowrap>
					<table valign="bottom" width="15px" height="15px"><tr><td bgcolor="LightGrey"></td></tr></table></td>
				<td align="left">他ﾒﾆｭｰ設定済(選択すると現在設定されているﾒﾆｭｰからは削除されます)</td>
				<td align="right">
					<input type="button" value="更新" style="HEIGHT: 25px; WIDTH: 70px" onclick="ajChkSu();" name="btnSerch">
				</td></tr>
			</table>
			<input type="hidden" name="hidPhase" value="9">
			<input type="hidden" name="selMenuCd" value="<% = apSelMenuCd %>">
			<input type="hidden" name="selTenpoCd" value="<% = apSelTenpoCd %>">
			<table WIDTH="650px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr height="20px" align="left">
				<td width="10%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
				<td width="30%" bgcolor="<% = MASTER_TABLE_FIELD %>"><%=apstrMenuData(2,0)%></td>
				<td width="10%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ名称</font></td>
				<td width="30%" bgcolor="<% = MASTER_TABLE_FIELD %>"><%=apstrMenuData(0,0)%></td>
				<td width="10%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">内容量</font></td>
				<td width="10%" bgcolor="<% = MASTER_TABLE_FIELD %>" align="right"><%=FormatNumber(apstrMenuData(1,0),0,-1,0,-1)%>
					<input type="hidden" name="hidMRyo" value="<%=apstrMenuData(1,0)%>"></td></tr>
			</table>
			<table WIDTH="650px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr height="20px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<td width="5%"><font color="white">選択</font></td>
				<td width="14%"><font color="white">POSﾒﾆｭｰｺｰﾄﾞ</font></td>
				<td width="35%"><font color="white">POSﾒﾆｭｰ名称</font></td>
				<td width="14%"><font color="white">基本量(ｸﾞﾗﾑ)</font></td>
				<td width="14%"><font color="white">増量</font></td>
				<td width="14%"><font color="white">内容量(ｸﾞﾗﾑ)</font></td>
				<td width="4%"><font color="white">DM</font></td></tr>
<%
		for xLoop=0 to ubound(apstrPosMenuData,2)	
			if clng(apstrPosMenuData(0,xLoop))=clng(apstrPosMenuData(2,xLoop)) then
				xChecked="checked"
			else
				xChecked=""
			end if
			if cint(apstrPosMenuData(5,xLoop))=1 then
				xDmChecked="checked"
			else
				xDmChecked=""
			end if
			if cint(apstrPosMenuData(6,xLoop))=0 then
				xBgColor=MASTER_TABLE_FIELD
			else
				xBgColor="LightGrey"
			end if
			if apstrPosMenuData(3,xLoop)="0" then
				xTemp=""
			else
				xTemp=apstrPosMenuData(3,xLoop)
			end if
			xTmpRyo = ccur(apstrPosMenuData(3,xLoop))/(1+ccur(apstrPosMenuData(4,xLoop)))
%>
			<tr height="20px" align="center" bgcolor="<%=xBgColor%>">
				<td align="center"><input type="checkbox" name="chkOn" value="<%=apstrPosMenuData(0,xLoop)%>" <%=xChecked%>></td>
				<td align="right"><%=apstrPosMenuData(0,xLoop)%></td>
				<td align="left"><%=apstrPosMenuData(1,xLoop)%></td>
				<td align="left">
					<input type="hidden" name="hidPosMenuCd" value="<%=apstrPosMenuData(0,xLoop)%>">
					<input type="text" name="txtRyo" value="<%=xTmpRyo%>" style="WIDTH:100%;TEXT-ALIGN:RIGHT;ime-mode:disabled" onchange="ajChange(<%=xLoop%>);"></td>
					<input type="hidden" name="hidRyo" value="<%=apstrPosMenuData(3,xLoop)%>">
				<td align="left">
					<select name="selUp" size="1" style="WIDTH:100%" onchange="ajChange(<%=xLoop%>);">
						<option value="0"></option>
<%					for xIdx=10 to 100 step 10
						if xIdx=ccur(apstrPosMenuData(4,xLoop))*100 then	%>
						<option value="<%= xIdx%>" selected><%= xIdx%>%増量</option>
<%						else	%>
						<option value="<%= xIdx%>"><%= xIdx%>%増量</option>
<%						end if
					next	%>
					</select></td>
				</td>
				<td align="right" id="idNaiyo">&nbsp;<%=apstrPosMenuData(3,xLoop)%></td>
				<td align="center">
					<input type="checkbox" <%=xDmChecked%> name="chkDm" value="<%=apstrPosMenuData(0,xLoop)%>"></td>
	
<%		next	
%>
			</table>
		</form>
		</td></tr>
	</table>
</body>
</html>
<%
End sub
%>

<%
function afUpdData()
'************************************************************************
'*  関数名　　: afUpdData() 
'*  版数　　　: 001
'*  機能概要　: ﾒﾆｭｰﾃﾞｰﾀ更新
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/10/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql		'SQL文
Dim xMenu		'POSﾒﾆｭｰCD
Dim xDm			'DM区分
Dim xSel		'選択
Dim xRyo		'内容量
Dim xUpRyo		'増量
Dim xUpdData()	'更新POSﾒﾆｭｰ
Dim xIdx
Dim xRow

	afUpdData=false
	
	on error resume next

	xMenu = Split(Request("hidPosMenuCd"),",")
	xSel = Split(Request("chkOn"),",")
	xDm = Split(Request("chkDm"),",")
	xRyo = Split(Request("hidRyo"),",")
	xUpRyo = Split(Request("selUp"),",")
	redim xUpdData(4,ubound(xMenu))
	
	objconn.beginTrans
	
	for xIdx=0 to ubound(xMenu)
		xUpdData(0,xIdx)=clng(xMenu(xIdx))
		xUpdData(1,xIdx)=0
		xUpdData(2,xIdx)=0
		xUpdData(3,xIdx)=ccur(xRyo(xIdx))
		xUpdData(4,xIdx)=clng(xUpRyo(xIdx))/100
		if Request("chkDm")<>"" then
			for xRow=0 to ubound(xDm)
				if clng(xDm(xRow))=clng(xMenu(xIdx)) then
					xUpdData(1,xIdx)=1
					exit for
				end if
			next
		end if
		if Request("chkOn")<>"" then
			for xRow=0 to ubound(xSel)
				if clng(xSel(xRow))=clng(xMenu(xIdx)) then
					xUpdData(2,xIdx)=1
					exit for
				end if
			next
		end if
	
		if cint(xUpdData(2,xIdx))=1 then
			xSql = "DELETE FROM M_POSﾒﾆｭｰﾘﾝｸ"
			xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
			xSql = xSql & " AND 店舗CD=" & apSelTenpoCd
			xSql = xSql & " AND POSﾒﾆｭｰCD=" & xUpdData(0,xIdx)
		else
			xSql = "DELETE FROM M_POSﾒﾆｭｰﾘﾝｸ"
			xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
			xSql = xSql & " AND 店舗CD=" & apSelTenpoCd
			xSql = xSql & " AND POSﾒﾆｭｰCD=" & xUpdData(0,xIdx)
			xSql = xSql & " AND ﾒﾆｭｰCD=" & apSelMenuCd
		end if
		
		objconn.execute xSql
	
		if err<>0 then
			objconn.rollbacktrans
			call asDisplayMsg(99)
			exit function
		end if

		if cint(xUpdData(2,xIdx))=1 then
			xSql = " INSERT INTO M_POSﾒﾆｭｰﾘﾝｸ (企業CD,店舗CD,POSﾒﾆｭｰCD,ﾒﾆｭｰCD,内容量,増量,DM区分,ﾕｰｻﾞID,更新日付)"
			xSql = xSql & " VALUES ("
			xSql = xSql & aplngKigyoCd & "," & apSelTenpoCd & "," & xUpdData(0,xIdx) & "," & apSelMenuCd
			xSql = xSql & "," & xUpdData(3,xIdx) & "," & xUpdData(4,xIdx) & "," & xUpdData(1,xIdx)
			xSql = xSql & ",'" & Session("LogonID") & "','" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "')"
		end if
		
		objconn.execute xSql
		
		if err<>0 then
			objconn.rollbacktrans
			call asDisplayMsg(99)
			exit function
		end if
	
	next
	
	objconn.committrans
	
	afUpdData=true
	
end function
%>

<%
function afGetMenu()
'************************************************************************
'*  関数名　　: afGetMenu() 
'*  版数　　　: 001
'*  機能概要　: ﾒﾆｭｰﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/10/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql				'SQL文
Dim xCnt

	afGetMenu = false
	
	'店舗マスタからデータ取得
	xSql = "SELECT M_ｻﾝ店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称,M_ｻﾝ店舗ﾒﾆｭｰ.内容量,M_店舗.店舗名称 FROM M_ｻﾝ店舗ﾒﾆｭｰ"
	xSql = xSql & " LEFT JOIN M_店舗"
	xSql = xSql & " ON M_ｻﾝ店舗ﾒﾆｭｰ.企業CD=M_店舗.企業CD"
	xSql = xSql & " AND M_ｻﾝ店舗ﾒﾆｭｰ.店舗CD=M_店舗.店舗CD"
	xSql = xSql & " WHERE M_ｻﾝ店舗ﾒﾆｭｰ.企業CD=" & aplngKigyoCd 
	xSql = xSql & " AND M_ｻﾝ店舗ﾒﾆｭｰ.店舗CD=" & apSelTenpoCd 
	xSql = xSql & " AND M_ｻﾝ店舗ﾒﾆｭｰ.ﾒﾆｭｰCD=" & apSelMenuCd 
	select case cfMkArraySearchData(xSql,xCnt,apstrMenuData,false)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
		exit function
	end select

	'店舗マスタからデータ取得
	xSql = "SELECT M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD,M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称"
	xSql = xSql & ",isNull(M_POSﾒﾆｭｰﾘﾝｸ.POSﾒﾆｭｰCD,0),isNull(M_POSﾒﾆｭｰﾘﾝｸ.内容量,0),isNull(M_POSﾒﾆｭｰﾘﾝｸ.増量,0),isNull(M_POSﾒﾆｭｰﾘﾝｸ.DM区分,0)"
	xSql = xSql & ",isNull(M_全POSﾒﾆｭｰﾘﾝｸ.POSﾒﾆｭｰCD,0)"
	xSql = xSql & " FROM M_店舗ﾒﾆｭｰ"
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_POSﾒﾆｭｰﾘﾝｸ WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & apSelTenpoCd & " AND ﾒﾆｭｰCD=" & apSelMenuCd & ") M_POSﾒﾆｭｰﾘﾝｸ"
	xSql = xSql & " ON M_店舗ﾒﾆｭｰ.企業CD=M_POSﾒﾆｭｰﾘﾝｸ.企業CD"
	xSql = xSql & " AND M_店舗ﾒﾆｭｰ.店舗CD=M_POSﾒﾆｭｰﾘﾝｸ.店舗CD"
	xSql = xSql & " AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD=M_POSﾒﾆｭｰﾘﾝｸ.POSﾒﾆｭｰCD"
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_POSﾒﾆｭｰﾘﾝｸ WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD=" & apSelTenpoCd & " AND ﾒﾆｭｰCD<>" & apSelMenuCd & ") M_全POSﾒﾆｭｰﾘﾝｸ"
	xSql = xSql & " ON M_店舗ﾒﾆｭｰ.企業CD=M_全POSﾒﾆｭｰﾘﾝｸ.企業CD"
	xSql = xSql & " AND M_店舗ﾒﾆｭｰ.店舗CD=M_全POSﾒﾆｭｰﾘﾝｸ.店舗CD"
	xSql = xSql & " AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD=M_全POSﾒﾆｭｰﾘﾝｸ.POSﾒﾆｭｰCD"
	xSql = xSql & " WHERE M_店舗ﾒﾆｭｰ.企業CD=" & aplngKigyoCd 
	xSql = xSql & " AND M_店舗ﾒﾆｭｰ.店舗CD=" & apSelTenpoCd
	if Request("selBumon")<>"NOSELECT" then 
		xSql = xSql & " AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD=" & Request("selBumon") 
	end if
	if Request("txtFrom")<>"" then 
		xSql = xSql & " AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD>=" & Request("txtFrom") 
	end if
	if Request("txtTo")<>"" then 
		xSql = xSql & " AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD<=" & Request("txtTo") 
	end if
	if Request("txtKana")<>"" then 
		xSql = xSql & " AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称 LIKE '%" & Request("txtKana") & "%'" 
	end if
	select case Request("radSel")
	case "1"
		xSql = xSql & " AND Not M_POSﾒﾆｭｰﾘﾝｸ.POSﾒﾆｭｰCD is Null" 
	case "2"
		xSql = xSql & " AND M_POSﾒﾆｭｰﾘﾝｸ.POSﾒﾆｭｰCD is Null"
	end select
	
	select case cfMkArraySearchData(xSql,xCnt,apstrPosMenuData,false)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(2)
		exit function
	end select
	
	afGetMenu = true
	
End function
%>

<%
Sub asDisplayMsg(pErr)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	select case pErr
	case 1
		xMsg = "ﾒﾆｭｰが削除されています"
	case 2
		xMsg = "検索条件にあてはまるPOSﾒﾆｭｰがありません"
	case 10
		xMsg = "正常に登録が終了しました"
	case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
%>
<body>
	<table width="100%" height="100%">
	<tr height="100%" valign="middle">
		<td width="100%" align="center">
			<strong><font color="red"><%=xMsg%></font></strong></td></tr>
	</table>
</body>
</html>
<%
	
end sub
%>
