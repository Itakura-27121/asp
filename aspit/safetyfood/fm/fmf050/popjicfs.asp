<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : popJicfs.asp
'*  版数　　　　　: 001
'*  機能概要　　　: JICFSｺｰﾄﾞ選択ﾎﾟｯﾌﾟｱｯﾌﾟｳｨﾝﾄﾞｳを表示
'*  備考　　　　　: 
'*  更新履歴　    : 2008/11/20 Rev 8.11.20 新規作成  by 土井 
'************************************************************************
%>
<html>
<head>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<base target="_top">
</head>
<script language="JavaScript">
<!--

//ﾃﾞｰﾀｾｯﾄ
function afSetDataL()
{
	document.frmJICFS.hidPhase.value = 0;
	frmJICFS.submit();
}
function afSetDataL(pLargeCD,pLargeName)
{
	document.frmJICFS.hidPhase.value = 1;
	document.frmJICFS.hidLargeCD.value = pLargeCD;
	document.frmJICFS.hidLargeName.value = pLargeName;
	frmJICFS.submit();
}
function afSetDataM(pLargeCD,pLargeName,pMiddleCD,pMiddleName)
{
	document.frmJICFS.hidPhase.value = 2;
	document.frmJICFS.hidLargeCD.value = pLargeCD;
	document.frmJICFS.hidLargeName.value = pLargeName;
	document.frmJICFS.hidMiddleCD.value = pMiddleCD;
	document.frmJICFS.hidMiddleName.value = pMiddleName;
	frmJICFS.submit();
}
function afSetDataS(pLargeCD,pLargeName,pMiddleCD,pMiddleName,pSmallCD,pSmallName)
{
	document.frmJICFS.hidPhase.value = 3;
	document.frmJICFS.hidLargeCD.value = pLargeCD;
	document.frmJICFS.hidLargeName.value = pLargeName;
	document.frmJICFS.hidMiddleCD.value = pMiddleCD;
	document.frmJICFS.hidMiddleName.value = pMiddleName;
	document.frmJICFS.hidSmallCD.value = pSmallCD;
	document.frmJICFS.hidSmallName.value = pSmallName;
	frmJICFS.submit();
}

//商品情報登録画面に値をｾｯﾄ
function afSetDataD(pLargeCD,pMiddleCD,pSmallCD,pDetailCD,pLargeName,pMiddleName,pSmallName,pDetailName)
{
	var xValue
	var xName
	xValue = String(pLargeCD) + String(pMiddleCD) + String(pSmallCD) + String(pDetailCD);   

    xName = pLargeName;

    if (pMiddleName != "") {
        xName = xName + "/" + pMiddleName;
        
        if (pSmallName != "") {
            xName = xName + "/" + pSmallName;

            if (pDetailName != "") {  
                xName = xName + "/" + pDetailName;
               
            }    
        }
    
    }

	var ren = parent.window.opener.parent.fraMeisai.frmMeisai.selJICFS.length;
	for (i = 0 ; i < ren ; i++) {
		if (parent.window.opener.parent.fraMeisai.frmMeisai.selJICFS.options[i].text==xName) {
		    return;
		}
	}
	
    parent.window.opener.parent.fraMeisai.frmMeisai.selJICFS.length++;	
	
	var ren = ren + 1;	
	parent.window.opener.parent.fraMeisai.frmMeisai.selJICFS.options[ ren - 1 ].text = xName;
	parent.window.opener.parent.fraMeisai.frmMeisai.selJICFS.options[ ren - 1 ].value = xValue;
    
	if (ren == 0 ){
	    parent.window.opener.parent.fraMeisai.frmMeisai.selJICFS.options[ ren ].text = "";
    }

	xName.value = "";
}

function winClose()
{
	top.window.close();
}

//-->
</script>
<script language="JavaScript1.2" fptype="dynamicanimation" src="../../../food/common/animate.js">
</script>

<%
Dim apPhase				'表示ﾌﾗｸﾞ
Dim apLargeCtgry()		'大分類
Dim apLargeCD
Dim apLargeName
Dim apMiddleCtgry()		'中分類
Dim apMiddleCD
Dim apMiddleName
Dim apSmallCtgry()		'小分類
Dim apSmallCD
Dim apSmallName
Dim apDetailCtgry()		'細分類
Dim apDetailCD

	apPhase = Request("hidPhase")
	apLargeCD = Request("hidLargeCD")
	apLargeName = Request("hidLargeName")
	apMiddleCD = Request("hidMiddleCD")
	apMiddleName = Request("hidMiddleName")
	apSmallCD = Request("hidSmallCD")
	apSmallName = Request("hidSmallName")

	call asMain	

sub asMain

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続
	if not cfConnectDatabase() then 
		Call asDispHtml(99)
		exit sub
	end If
	
	'項目名表示
	call asEditHTML()
	
end sub

sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井 
'************************************************************************
Dim xSql		'SQL

%>
<title>JICFSコード選択</title>
<BODY>
<form name="frmJICFS" action="popJicfs.asp" method="post" target="_self" >
<%
	select case apPhase
	case 0
		'初期表示
		call asEditHTMLLarge()	
	case 1
		'中分類表示
		call asEditHTMLMiddle(apLargeCD)
	case 2
		'小分類表示
		call asEditHTMLSmall(apLargeCD,apMiddleCD)	
	case 3
		'細分類表示
		call asEditHTMLDetail(apLargeCD,apMiddleCD,apSmallCD)	
	end select
%>

<br>
<table  width="90%"  ALIGN="center" height="50">
	<tr align="center"><td width="50%">
		<input type="button" name="btnClose" value="閉じる" onclick="top.window.close();" style="width:110px;">	</td>
	</tr>
</table>
</form>
</BODY>
</HTML>
<%end sub%>

<% 
sub asEditHTMLLarge()
'************************************************************************
'*  関数名　　: asEditHTMLLarge() 
'*  版数　　　: 001
'*  機能概要　: JICFS大分類情報表示
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/11/20 Rev 8.11.20 新規作成  by 土井
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xIdx

	'大分類項目取得
	xSql = "SELECT 大分類CD, 大分類名称 "
	xSql = xSql & "FROM M_FDB_JICFSｺｰﾄﾞ大分類 "
	xSql = xSql & "ORDER BY 大分類CD"    
	xResult = cfMkArraySearchData(xSql,xTemp,apLargeCtgry,true)	
	select case xResult 
	case SQL_NG
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "asEditHTMLLarge(popJicfs.asp):" & err.Description & "【SQL】" & xSql, "Error","menu")
		exit sub
	case SQL_DATA_NONE
		call asDisplayMsg(0)
		exit sub
	end select
%>
<strong>トップ&nbsp;&nbsp;&gt;&nbsp;&nbsp;</strong>
<br><br>
<div style="width:100%; height:300px; overflow:auto;">
<table  width="100%"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="black">
<%
for xIdx=0 to ubound(apLargeCtgry,2)
%>
	<tr>
	<td width="70%">&nbsp;&nbsp;<a href="javascript:afSetDataD(<%=apLargeCtgry(0,xIdx)%>,'','','','<%=apLargeCtgry(1,xIdx)%>','','','');"><%=apLargeCtgry(1,xIdx)%></a></td>
	<td width="30%"><input type="button" name="<%=apLargeCtgry(1,xIdx)%>" value="ひとつ下へ" 
	style="width:100%;background-color:tomato;color:white;" 
	onclick="afSetDataL(<%=apLargeCtgry(0,xIdx)%>,'<%=apLargeCtgry(1,xIdx)%>');">
<%
next
%>
	<input type="hidden" name="hidLargeCD">
	<input type="hidden" name="hidLargeName">
	<input type="hidden" name="hidPhase">
</table>
</div>
<%	
end sub
%>

<% 
sub asEditHTMLMiddle(ByVal intLargeCD)
'************************************************************************
'*  関数名　　: afGetMiddleCtgry() 
'*  版数　　　: 001
'*  機能概要　: JICFS中分類情報表示
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/11/20 Rev 8.11.20 新規作成  by 土井
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xIdx
		
	'中分類項目取得
	xSql = "SELECT M_FDB_JICFSｺｰﾄﾞ中分類.大分類CD, M_FDB_JICFSｺｰﾄﾞ中分類.中分類CD, "
	xSql = xSql & "M_FDB_JICFSｺｰﾄﾞ大分類.大分類名称, M_FDB_JICFSｺｰﾄﾞ中分類.中分類名称  "
	xSql = xSql & "FROM M_FDB_JICFSｺｰﾄﾞ中分類 INNER JOIN M_FDB_JICFSｺｰﾄﾞ大分類 "
	xSql = xSql & "ON (M_FDB_JICFSｺｰﾄﾞ大分類.大分類CD = M_FDB_JICFSｺｰﾄﾞ中分類.大分類CD) "
	xSql = xSql & "WHERE M_FDB_JICFSｺｰﾄﾞ中分類.大分類CD = " & intLargeCD & " "
	xSql = xSql & "ORDER BY M_FDB_JICFSｺｰﾄﾞ中分類.中分類CD"    
	xResult = cfMkArraySearchData(xSql,xTemp,apMiddleCtgry,true)	
	select case xResult 
	case SQL_NG
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "asEditHTMLMiddle(popJicfs.asp):" & err.Description & "【SQL】" & xSql, "Error","menu")
		exit sub
	case SQL_DATA_NONE
%>
	<strong>
	<a href="popJicfs.asp?hidPhase=0">トップ</a>&nbsp;&nbsp;&gt;&nbsp;&nbsp;<%=apLargeName%>
	</strong>
	<br><br>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="40%" width="100%">
		<tr><td NOWRAP align="center">
			<font color="red"><strong><%=apLargeName%>に該当する項目はありません。</strong></font></center>
		</td></tr>
	</table>
<%
	case SQL_SUCCESS
%>
	<strong>
	<a href="popJicfs.asp?hidPhase=0">トップ</a>&nbsp;&nbsp;&gt;&nbsp;&nbsp;<%=apLargeName%>
	</strong>
	<br><br>
<div style="width:100%; height:300px; overflow:auto;">
	<table  width="100%"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="black">
	<%
	for xIdx=0 to ubound(apMiddleCtgry,2)
	%>
		<tr>
		<td width="70%">&nbsp;&nbsp;
		<a href="javascript:afSetDataD('<%=apMiddleCtgry(0,xIdx)%>','<%=apMiddleCtgry(1,xIdx)%>','','','<%=apMiddleCtgry(2,xIdx)%>','<%=apMiddleCtgry(3,xIdx)%>','','');"><%=apMiddleCtgry(3,xIdx)%></a></td>
		<td width="30%"><input type="button" name="<%=apMiddleCtgry(2,xIdx)%>" value="ひとつ下へ" 
		style="width:100%;background-color:tomato;color:white;" 
		onclick="afSetDataM('<%=apMiddleCtgry(0,xIdx)%>','<%=apMiddleCtgry(2,xIdx)%>','<%=apMiddleCtgry(1,xIdx)%>','<%=apMiddleCtgry(3,xIdx)%>');">
	<%
	next
	%>
	</table>
<%
	end select
%>
</div>
	<input type="hidden" name="hidLargeCD">
	<input type="hidden" name="hidLargeName">
	<input type="hidden" name="hidMiddleCD">
	<input type="hidden" name="hidMiddleName">
	<input type="hidden" name="hidPhase">
<%		
end sub
%>
<% 
sub asEditHTMLSmall(ByVal intLargeCD, ByVal intMiddleCD)
'************************************************************************
'*  関数名　　: asEditHTMLSmall() 
'*  版数　　　: 001
'*  機能概要　: JICFS小分類情報表示
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/11/20 Rev 8.11.20 新規作成  by 土井
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xIdx
		
	'小分類項目取得
	xSql = "SELECT M_FDB_JICFSｺｰﾄﾞ小分類.大分類CD, M_FDB_JICFSｺｰﾄﾞ小分類.中分類CD, "
	xSql = xSql & "M_FDB_JICFSｺｰﾄﾞ小分類.小分類CD, M_FDB_JICFSｺｰﾄﾞ大分類.大分類名称, "
	xSql = xSql & "M_FDB_JICFSｺｰﾄﾞ中分類.中分類名称, M_FDB_JICFSｺｰﾄﾞ小分類.小分類名称 "
	xSql = xSql & "FROM M_FDB_JICFSｺｰﾄﾞ小分類 INNER JOIN M_FDB_JICFSｺｰﾄﾞ大分類 "
	xSql = xSql & "ON (M_FDB_JICFSｺｰﾄﾞ小分類.大分類CD = M_FDB_JICFSｺｰﾄﾞ大分類.大分類CD) "
	xSql = xSql & "INNER JOIN M_FDB_JICFSｺｰﾄﾞ中分類 ON "
	xSql = xSql & "(M_FDB_JICFSｺｰﾄﾞ小分類.中分類CD = M_FDB_JICFSｺｰﾄﾞ中分類.中分類CD "
	xSql = xSql & "AND M_FDB_JICFSｺｰﾄﾞ小分類.大分類CD = M_FDB_JICFSｺｰﾄﾞ中分類.大分類CD) "
	xSql = xSql & "WHERE M_FDB_JICFSｺｰﾄﾞ小分類.大分類CD = " & intLargeCD & " "
	xSql = xSql & "AND M_FDB_JICFSｺｰﾄﾞ小分類.中分類CD = " & intMiddleCD
	xSql = xSql & "ORDER BY M_FDB_JICFSｺｰﾄﾞ小分類.小分類CD"    
	xResult = cfMkArraySearchData(xSql,xTemp,apSmallCtgry,true)	
	select case xResult 
	case SQL_NG
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "asEditHTMLSmall(popJicfs.asp):" & err.Description & "【SQL】" & xSql, "Error","menu")
		exit sub
	case SQL_DATA_NONE
%>
	<strong>
	<a href="popJicfs.asp?hidPhase=0">トップ</a>&nbsp;&nbsp;&gt;&nbsp;&nbsp;
	<a href="popJicfs.asp?hidPhase=1&hidLargeCD=<%=apLargeCD%>&hidLargeName=<%=apLargeName%>"><%=apLargeName%></a>
	&nbsp;&nbsp;&gt;&nbsp;&nbsp;<%=apMiddleName%>
	</strong>
	<br><br>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="40%" width="100%">
		<tr><td NOWRAP align="center">
			<font color="red"><strong><%=apMiddleName%>に該当する項目はありません。</strong></font></center>
		</td></tr>
	</table>
<%
	case SQL_SUCCESS
%>
	<strong>
	<a href="popJicfs.asp?hidPhase=0">トップ</a>&nbsp;&nbsp;&gt;&nbsp;&nbsp;
	<a href="popJicfs.asp?hidPhase=1&hidLargeCD=<%=apLargeCD%>&hidLargeName=<%=apLargeName%>"><%=apLargeName%></a>
	&nbsp;&nbsp;&gt;&nbsp;&nbsp;<%=apMiddleName%>
	</strong>
	<br><br>
<div style="width:100%; height:300px; overflow:auto;">
	<table  width="100%"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="black">
	<%
	for xIdx=0 to ubound(apSmallCtgry,2)
	%>
		<tr>
		<td width="70%">&nbsp;&nbsp;<a href="javascript:afSetDataD('<%=apSmallCtgry(0,xIdx)%>','<%=apSmallCtgry(1,xIdx)%>','<%=apSmallCtgry(2,xIdx)%>','','<%=apSmallCtgry(3,xIdx)%>','<%=apSmallCtgry(4,xIdx)%>','<%=apSmallCtgry(5,xIdx)%>','');"><%=apSmallCtgry(5,xIdx)%></a></td>
		<td width="30%"><input type="button" name="<%=apSmallCtgry(2,xIdx)%>" value="ひとつ下へ" 
		style="width:100%;background-color:tomato;color:white;" 
		onclick="afSetDataS('<%=apSmallCtgry(0,xIdx)%>','<%=apSmallCtgry(3,xIdx)%>','<%=apSmallCtgry(1,xIdx)%>','<%=apSmallCtgry(4,xIdx)%>',<%=apSmallCtgry(2,xIdx)%>,'<%=apSmallCtgry(5,xIdx)%>');">
	<%
	next
	%>
	</table>
<%
	end select
%>
</div>
	<input type="hidden" name="hidLargeCD">
	<input type="hidden" name="hidLargeName">
	<input type="hidden" name="hidMiddleCD">
	<input type="hidden" name="hidMiddleName">
	<input type="hidden" name="hidSmallCD">
	<input type="hidden" name="hidSmallName">
	<input type="hidden" name="hidPhase">

<%
end sub
%>

<% 
sub asEditHTMLDetail(ByVal intLargeCD, ByVal intMiddleCD, ByVal intSmallCD)
'************************************************************************
'*  関数名　　: asEditHTMLDetail() 
'*  版数　　　: 001
'*  機能概要　: JICFS細分類情報表示
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/11/20 Rev 8.11.20 新規作成  by 土井
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xIdx
		
	'小分類項目取得
	xSql = "SELECT M_FDB_JICFSｺｰﾄﾞ細分類.大分類CD, M_FDB_JICFSｺｰﾄﾞ細分類.中分類CD, "
	xSql = xSql & "M_FDB_JICFSｺｰﾄﾞ細分類.小分類CD, M_FDB_JICFSｺｰﾄﾞ細分類.細分類CD, "
	xSql = xSql & "M_FDB_JICFSｺｰﾄﾞ大分類.大分類名称,M_FDB_JICFSｺｰﾄﾞ中分類.中分類名称,  "
	xSql = xSql & "M_FDB_JICFSｺｰﾄﾞ小分類.小分類名称,M_FDB_JICFSｺｰﾄﾞ細分類.細分類名称 "
	xSql = xSql & "FROM M_FDB_JICFSｺｰﾄﾞ細分類 INNER JOIN M_FDB_JICFSｺｰﾄﾞ大分類 "
	xSql = xSql & "ON (M_FDB_JICFSｺｰﾄﾞ細分類.大分類CD = M_FDB_JICFSｺｰﾄﾞ大分類.大分類CD) "
	xSql = xSql & "INNER JOIN M_FDB_JICFSｺｰﾄﾞ中分類 ON "
	xSql = xSql & "(M_FDB_JICFSｺｰﾄﾞ細分類.中分類CD = M_FDB_JICFSｺｰﾄﾞ中分類.中分類CD "
	xSql = xSql & "AND M_FDB_JICFSｺｰﾄﾞ細分類.大分類CD = M_FDB_JICFSｺｰﾄﾞ中分類.大分類CD) "
	xSql = xSql & "INNER JOIN M_FDB_JICFSｺｰﾄﾞ小分類 ON "
	xSql = xSql & "(M_FDB_JICFSｺｰﾄﾞ細分類.小分類CD = M_FDB_JICFSｺｰﾄﾞ小分類.小分類CD "
	xSql = xSql & "AND M_FDB_JICFSｺｰﾄﾞ細分類.中分類CD = M_FDB_JICFSｺｰﾄﾞ小分類.中分類CD "
	xSql = xSql & "AND M_FDB_JICFSｺｰﾄﾞ細分類.大分類CD = M_FDB_JICFSｺｰﾄﾞ小分類.大分類CD) "
	xSql = xSql & "WHERE M_FDB_JICFSｺｰﾄﾞ細分類.大分類CD = " & intLargeCD & " "
	xSql = xSql & "AND M_FDB_JICFSｺｰﾄﾞ細分類.中分類CD = " & intMiddleCD & " "
	xSql = xSql & "AND M_FDB_JICFSｺｰﾄﾞ細分類.小分類CD = " & intSmallCD & " "
	xSql = xSql & "ORDER BY M_FDB_JICFSｺｰﾄﾞ細分類.細分類CD"    
	xResult = cfMkArraySearchData(xSql,xTemp,apDetailCtgry,true)	
	select case xResult 
	case SQL_NG
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "asEditHTMLDetail(popJicfs.asp):" & err.Description & "【SQL】" & xSql, "Error","menu")
		exit sub
	case SQL_DATA_NONE
%>
	<strong>
	<a href="popJicfs.asp?hidPhase=0">トップ</a>&nbsp;&nbsp;&gt;&nbsp;&nbsp;
	<a href="popJicfs.asp?hidPhase=1&hidLargeCD=<%=apLargeCD%>&hidLargeName=<%=apLargeName%>"><%=apLargeName%></a>&nbsp;&nbsp;&gt;&nbsp;&nbsp;
	<a href="popJicfs.asp?hidPhase=2&hidLargeCD=<%=apLargeCD%>&hidLargeName=<%=apLargeName%>&hidMiddleCD=<%=apMiddleCD%>&hidMiddleName=<%=apMiddleName%>"><%=apMiddleName%></a>
	&nbsp;&nbsp;&gt;&nbsp;&nbsp;<%=apSmallName%>
	</strong>
	<br><br>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="40%" width="100%">
		<tr><td NOWRAP align="center">
			<font color="red"><strong><%=apSmallName%>に該当する項目はありません。</strong></font></center>
		</td></tr>
	</table>
<%
	case SQL_SUCCESS
%>
	<strong>
	<a href="popJicfs.asp?hidPhase=0">トップ</a>&nbsp;&nbsp;&gt;&nbsp;&nbsp;
	<a href="popJicfs.asp?hidPhase=1&hidLargeCD=<%=apLargeCD%>&hidLargeName=<%=apLargeName%>"><%=apLargeName%></a>&nbsp;&nbsp;&gt;&nbsp;&nbsp;
	<a href="popJicfs.asp?hidPhase=2&hidLargeCD=<%=apLargeCD%>&hidLargeName=<%=apLargeName%>&hidMiddleCD=<%=apMiddleCD%>&hidMiddleName=<%=apMiddleName%>"><%=apMiddleName%></a>
	&nbsp;&nbsp;&gt;&nbsp;&nbsp;<%=apSmallName%>
	</strong>
	<br><br>
<div style="width:100%; height:300px; overflow:auto;">
	<table  width="100%"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="black">
	<%
	for xIdx=0 to ubound(apDetailCtgry,2)
	%>
		<tr>
		<td>&nbsp;&nbsp;<a href="javascript:afSetDataD('<%=apDetailCtgry(0,xIdx)%>','<%=apDetailCtgry(1,xIdx)%>','<%=apDetailCtgry(2,xIdx)%>','<%=apDetailCtgry(3,xIdx)%>','<%=apDetailCtgry(4,xIdx)%>','<%=apDetailCtgry(5,xIdx)%>','<%=apDetailCtgry(6,xIdx)%>','<%=apDetailCtgry(7,xIdx)%>');"><%=apDetailCtgry(7,xIdx)%></a></td>
		</tr>
	<%
	next
	%>
	</table>
<%
	end select
%>
</div>
	<input type="hidden" name="hidLargeCD">
	<input type="hidden" name="hidMiddleCD">
	<input type="hidden" name="hidSmallCD">
	<input type="hidden" name="hidSmallName">
	<input type="hidden" name="hidPhase">

<%
end sub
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
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井
'************************************************************************
	Dim xstrMsg	'ﾒｯｾｰｼﾞ

	Select Case apintMsgCd
		Case 0
			xstrMsg = "表示できるメニューがありません(管理者に問い合わせてください)"
		Case 99
			xstrMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis" id=button1 name=button1>
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="80%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=xstrMsg%></strong></font></center></td></tr>
	</table>
</body>
	
</html>
<% 
End sub
%>