<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : command.asp
'*  版数            : 001
'*  機能概要        : コマンド画面を表示
'*  備考            :
'*  更新履歴        : 2002/11/29 Ver 001 版数を001とする  by 山村
'*                  : 2006/10/16 Ver 6.10.16 違算消込機能追加 by T.Yoshimura
'*                  : 2019/05/21 Rev 19.05.21 No.18_015 軽減税率対応(s-57) by 石川
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
Const MSG_CONFIRM = "売上日・出荷量・出荷単価に合わせて、精算仕入日・買掛量・買掛単価を訂正します"
Dim apEnableIsanTorikeshi
Dim xKigyoCd
Dim xDenpyoNo
Dim xShiireCd
	xKigyoCd = Request("hdnselKigyo")
	xDenpyoNo = Request("hdnDenpyoNo")
	xShiireCd = Request("hdnSiireCD")

On Error Resume Next
    
	'ボタンの押下可否判定
	If cfConnectDatabase Then
		If afIsKenpin(xKigyoCd, xDenpyoNo) Then
			'検品済み
			If afIsKaikakeshime(xKigyoCd, xDenpyoNo, xShiireCd) Then
				'買掛締済み
				apEnableIsanTorikeshi = False
			Else
				'未締
                '内税未対応モード
                If cint(Request("hdnOldFlg")) = 1 Then
                    If CLng(Request("hdnSai")) = 0 then
                        '差異金額無し
					    apEnableIsanTorikeshi = False
                    Else
    					If afIsSyukka(xKigyoCd, xDenpyoNo) Then
						    '出荷確定済み
						    apEnableIsanTorikeshi = True
    					Else
						    '未出荷
						    apEnableIsanTorikeshi = False
					    End If
                    End If
                '内税対応モード
                Else
                    'S_違算伝票明細の有無を確認
                    If afIsIsan(xKigyoCd, xDenpyoNo) = False Then
                        '違算無
                        apEnableIsanTorikeshi = False
                    Else
        				If afIsSyukka(xKigyoCd, xDenpyoNo) Then
						    '出荷確定済み
						    apEnableIsanTorikeshi = True
    					Else
						    '未出荷
						    apEnableIsanTorikeshi = False
					    End If
                    End If
                End If
			End If
		Else
			'未検品
			apEnableIsanTorikeshi = False
		End If
		Call cfCloseDatabase
	Else
		apEnableIsanTorikeshi = False
	End If
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
	history.forward();

//コマンドボタン動作処理
<%
	If apEnableIsanTorikeshi Then
%>
//違算消込
function afIsanTorikeshiimg1()
{
	if (imgIsanTorikeshi.disabled==false){
		document.imgIsanTorikeshi.src="../images/isankeshikomi_on.gif";
	}
}
function afIsanTorikeshiimg2()
{
	if (imgIsanTorikeshi.disabled==false){
		document.imgIsanTorikeshi.src="../images/isankeshikomi.gif";
	}
}
<% 
	End If
%>
//閉じる
function afTojiruimg1()
{
	document.imgTojiru.src="../images/tojiru_on.gif";
}
function afTojiruimg2()
{
	document.imgTojiru.src="../images/tojiru.gif";
}

//ボタン無効化
function asDisableButtons()
{
<%
	If apEnableIsanTorikeshi Then
%>	imgIsanTorikeshi.disabled=true;
	imgIsanTorikeshi.src="../images/isankeshikomi_disable.gif";
<% 
	End If
%>
}

//ボタン有効化
function asEnableButtons()
{
}
<% 
	If apEnableIsanTorikeshi Then
%>
//違算消込ボタン押下時の処理
function ajIsanTorikeshi(){
	if (window.confirm("<% = MSG_CONFIRM %>")) {
		asDisableButtons();
		frmIsanTorikeshi.submit();
	}
}
<% 
	End If
%>
-->
</script>
</head>

<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
	<table align="center" border="0" cellspacing="0" cellpadding="0">
<% 
	If apEnableIsanTorikeshi Then
%>		<tr>
			<!--違算消込(使用可)-->
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afIsanTorikeshiimg1()" onMouseOut="afIsanTorikeshiimg2()">
				<img src="../images/isankeshikomi.gif" name="imgIsanTorikeshi" alt="違算消込"
				 onclick="ajIsanTorikeshi();" border="0" width="90" height="18"></a></td>
		</tr>
<%
	Else
%>		<tr>
			<!--違算消込(使用不可)-->
			<td nowrap align="center">
				<img src="../images/isankeshikomi_disable.gif" name="imgIsanTorikeshi" alt="違算消込"
				 border="0" width="90" height="18"></td>
		</tr>
<% 
	End If
%>		<tr>
			<!--閉じる(使用可)-->
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afTojiruimg1()" onMouseOut="afTojiruimg2()">
				<img src="../images/tojiru.gif" name="imgTojiru" alt="閉じる"
				 onclick="frmItiran.submit();" border="0" width="90" height="18"></a></td>
		</tr>
	</table>
	</td></tr>
	</table>
<% 
	If apEnableIsanTorikeshi Then
%>	
	<!--違算消込-->
	<form action="meisai.asp" method="post" name="frmIsanTorikeshi" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hdnselKigyo" value="<%=Request("hdnselKigyo")%>">
		<input type="hidden" name="hdnSiireCD" value="<%=Request("hdnSiireCD")%>">
		<input type="hidden" name="hdnTenpoCD" value="<%=Request("hdnTenpoCD")%>">
		<input type="hidden" name="hdnDenpyoNo" value="<%=Request("hdnDenpyoNo")%>">
        <input type="hidden" name="hdnOldFlg" value="<%=Request("hdnOldFlg")%>">
		<input type="hidden" name="hidPhase" value="1">
	</form>
<% 
	End If
%>	
	<!--閉じる-->
	<form action="Javascript:window.close();" method="POST" name="frmItiran" target="_parent" onsubmit="return false">
	</form>
	
</body>
</html>
<% 
Function afIsKenpin(xKigyoCd, xDenpyoNo)
'************************************************************************
'*  関数名      : Function afIsKenpin()
'*  版数        : 001
'*  機能概要    : 検品済の判定
'*  引数        : xKigyoCd : 企業CD
'*              : xDenpyoNo : 伝票番号
'*  戻り値      : True:検品済み、False:未検品
'*  備考        :
'*  更新履歴    : 2006/10/26 Ver 6.10.2 伝票制御機能追加 by T.Yoshimura
'************************************************************************
Dim xSql
Dim xTemp()
Dim xRecCont
	
	afIsKenpin = False
	'SQL文
	xSql = "SELECT * FROM S_仕入伝票HF"
	xSql = xSql & " WHERE 企業CD = " & xKigyoCd
	xSql = xSql & " AND 企業伝票番号 = " & xDenpyoNo
	'Response.Write vbCRLF & "<!--" & xSql & "-->"
	If cfMkArraySearchData(xSql,xRecCont,xTemp,False) = SQL_SUCCESS Then
		'検品済
		afIsKenpin = True
	End If
	
End Function


Function afIsSyukka(xKigyoCd, xDenpyoNo)
'************************************************************************
'*  関数名      : Function afIsSyukka()
'*  版数        : 001
'*  機能概要    : 出荷確定の判定
'*  引数        : xKigyoCd : 企業CD
'*              : xDenpyoNo : 伝票番号
'*  戻り値      : True:出荷確定済み、False:未出荷
'*  備考        :
'*  更新履歴    : 2006/10/26 Ver 6.10.2 伝票制御機能追加 by T.Yoshimura
'************************************************************************
Dim xSql
Dim xTemp()
Dim xRecCont
	
	afIsSyukka = False
	'SQL文
	xSql = "SELECT * FROM S_売上伝票HF"
	xSql = xSql & " WHERE 企業CD=" & xKigyoCd
	xSql = xSql & " AND 企業伝票番号=" & xDenpyoNo
	'Response.Write vbCRLF & "<!--" & xSql & "-->"
	If cfMkArraySearchData(xSql,xRecCont,xTemp,False) = SQL_SUCCESS Then
		'出荷確定済
		afIsSyukka = True
	End If
	
End Function


Function afIsKaikakeshime(xKigyoCd, xDenpyoNo, xShiireCd)
'************************************************************************
'*  関数名      : Function afIsKaikakeshime()
'*  版数        : 001
'*  機能概要    : 買掛締の判定
'*  引数        : xKigyoCd : 企業CD
'*              : xDenpyoNo : 伝票番号
'*              : xShiireCd : 仕入先CD
'*  戻り値      : True:買掛締済み、False:未締
'*  備考        :
'*  更新履歴    : 2006/10/26 Ver 6.10.2 伝票制御機能追加 by T.Yoshimura
'************************************************************************
Dim xSql
Dim xResult
	
	afIsKaikakeshime = False
	'SQL文
	xSql = "SELECT CASE WHEN 精算仕入日<=("
	xSql = xSql & "SELECT Max(買掛締年月日) FROM S_買掛締F"
	xSql = xSql & " WHERE 企業CD=" & xKigyoCd & " AND 仕入先CD=" & xShiireCd
	xSql = xSql & ") THEN 1 ELSE 0 END"
	xSql = xSql & " FROM S_仕入伝票HF"
	xSql = xSql & " WHERE 企業CD=" & xKigyoCd & " AND 企業伝票番号=" & xDenpyoNo
	'Response.Write vbCRLF & "<!--" & xSql & "-->"
	If cfGetSearchData(xSql,xResult,False) = SQL_SUCCESS Then
		If xResult = 1 Then
			'買掛締済
			afIsKaikakeshime = True
		End If
	End If
	
End Function


Function afIsIsan(xKigyoCd, xDenpyoNo)
'************************************************************************
'*  関数名      : Function afIsIsan()
'*  版数        : 001
'*  機能概要    : 違算伝票の有無判定
'*  引数        : xKigyoCd : 企業CD
'*              : xDenpyoNo : 伝票番号
'*  戻り値      : True:違算伝票有、False:無
'*  備考        :
'*  更新履歴    : 2019/05/21 Rev 19.05.21 No.18_015 軽減税率対応(s-57) by 石川
'************************************************************************
Dim xSql
Dim xResult
	
	afIsIsan = False
	'SQL文
    xSql = " SELECT"  
    xSql = xSql & " COUNT(*)" 
    xSql = xSql & " FROM S_違算伝票明細" 
    xSql = xSql & " WHERE 企業CD = " & xKigyoCd
    xSql = xSql & " AND 企業伝票番号 = " & xDenpyoNo

	If cfGetSearchData(xSql,xResult,False) = SQL_SUCCESS Then
		If xResult <> 0 Then
			afIsIsan = True
		End If
	End If
	
End Function
%>

