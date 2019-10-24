<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common/include.asp"-->
<!--#INCLUDE FILE="../common_t/vbs_vbscript_view.asp"-->
<%
'************************************************************************
'*  ファイル名　  : hed.asp
'*  版数　　　　　: 004
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴	  : 2001/01/29 Ver 001 初期登録  by sidou 
'*				  : 2001/04/17 Ver 003 METAﾀｸﾞ追加　by 林田
'*  　　　　　　　: 2001/09/11 Ver 004 全面改訂  by 山村
'*  　　　　　　　: 2009/04/06 Rev 9.4.6 メーカー対応  by 土井
'*  　　　　　　　: 2009/09/09 Rev 9.9.9 ポータル再作成  by 大庭
'*                : Rev 17.12.20 No.17_075 発注締状況表示機能の改修(s-796) by 吉村み
'************************************************************************
%>
<html>
<head>
<%'2001/04/17 METAﾀｸﾞの位置変更　by 林田%>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="ss_menu.css">
</head>
<style type="text/css">
<!-- body {
	BACKGROUND-IMAGE: url("images/imgMenuBack.gif");
	 background-repeat: no-repeat;
	 background-position-x: center 	
	} 
-->
</style>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

var subShime;

function ajPopShime()
{
	var url
	var option

    
	url = '<%cwStr(LOAD_MAPPATH_2)%>' + '/food/juchu/tjf370'

	option = 'width=450,height=150,'
	option = option + 'toolbar=no,menubar=no,scrollbars=yes,'
	option = option + 'status=no,location=no,resizable=no'

	subShime = window.open(url,'subWindow',option);
	subShime.moveTo(0,0);
}
function ajPopClose()
{
	if (subShime!=null){
		subShime.close();
	}
}
//-->

</script>
<%
	Dim ComName		'ﾛｸﾞｲﾝﾕｰｻﾞ表示用
	Dim agShimeWindow
	Dim agShimeClose
	Dim xSql
	Dim xUserName
	Dim xMenuId
	
	xMenuId = Request("MenuId")
	If xMenuId = "" Then
		xMenuId = Session("MenuId")
	End If
	
'Edit Rev9.9.9 ユーザ名をDBではなくｾｯｼｮﾝから取得　by oba
	
  'ADD Rev 9.4.6 ユーザ名取得  by doi
'	xUserName = ""
'	xSql = "SELECT ﾕｰｻﾞ名 FROM M_ユーザ "
'	xSql = xSql & "WHERE ﾕｰｻﾞID='" & SESSION("LogonID") & "' AND 企業CD=" & SESSION("ComCD") & " AND 店舗CD=" & SESSION("BrcCD")
'	call cfGetSearchData(xSql, xUserName, true)
	

	xUserName = SESSION("UserName")
'Edit end by oba

	Select Case cstr(Session("WK_ComType"))
	Case CON_ASPIT
	'ASPIT
		ComName = "<font color=blue>" & Session("ComName") & "</font>"
		if xUserName="" or isnull(xUserName) then
			ComName = "<font color=blue>" & Session("ComName") & "</font>"
		else
			ComName = "<font color=blue>" & xUserName & "</font>"			
		end if	
	Case else

	'仕入先・企業・メーカー
		ComName = "<font color='red'>" &  Session("WK_ComName") 
		'店舗・営業所選択判断
		if cint(Session("WK_BrcCD"))<>0 then
			ComName = ComName & "   " & Session("WK_BrcName")
		end if
		ComName = ComName & "</font>" 
		if cstr(Session("ComType"))=CON_ASPIT then
		'ASPIT以外
			ComName = "<font color=blue></font>&nbsp;" & ComName & "<font color=blue>&nbsp;でログオン中</font>"
		else
		'ASPITから企業･業者･メーカーメニュー時(ﾕｰｻﾞ名が入っている場合はﾕｰｻﾞ名を表示）
			if xUserName="" or isnull(xUserName) then
				ComName = "<font color=blue>ようこそ</font>&nbsp;" & ComName & "<font color=blue>&nbsp;さん</font>"
			else
				ComName = "<font color=blue>ようこそ</font><font color='red'>&nbsp;" & xUserName & "</font><font color=blue>&nbsp;さん</font>"				
			end if
		end if
	End Select 
	
	
	if (cstr(Session("WK_ComType"))=CON_SIIRE) And (xMenuId<>"820") then
		agShimeWindow="ajPopShime();"
		agShimeClose="ajPopClose();"
	else
		agShimeWindow=""
		agShimeClose=""
	end if
%>

<body bgcolor="#FFFFFF" background="images/imgMenuBack.gif" onload="<%=agShimeWindow%>" onunload="<%=agShimeClose%>">
	<table width="100%" height=100%">
	<tr>
		<td valign="middle" align="center" width="100%" >
			<b><%=ComName%></b>
	 	<form name="frmSearch" method="post" target="_parent" action="default.asp">
			<input type="hidden" name="hidComCD">
			<input type="hidden" name="hidComName">
			<input type="hidden" name="hidBrcCD">
			<input type="hidden" name="hidBrcName">
			<input type="hidden" name="hidMenuType"></form></td></tr>
	</table>
	<div id="idLogo" style="position:absolute; width:100px; z-index:2; left:30px;top:20px">
		<img src="images/imgAspitLogo.gif" WIDTH="78" HEIGHT="28">
	</div>
	<div id="idCatch" style="position:absolute; width:100px; z-index:2; right:10px;top:2px">
		<img src="images/imgMenuCatch.gif" WIDTH="161" HEIGHT="63">
	</div>
</body>
</html>
