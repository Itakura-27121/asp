<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : command.asp
'*  版数            : 001
'*  機能概要        : コマンド画面を表示
'*  備考            :
'*  更新履歴        : 2001/01/23 Ver 001 版数を001とする  by 林田
'*                  : 2006/10/24 Ver 6.10.24 違算消込機能追加 by T.Yoshimura
'*                  : 2010/07/27 Ver 10.7.27 金額表示区分追加　by 樋野
'*         　　     : Rev 14.4.22 出荷訂正(新OR旧)画面起動判断処理追加 by 西野
'*                  : Rev 14.10.16 違算消込制御変更 by 西野
'*  　　　　　　　  : 2019/05/27 Rev 19.5.27 No.18_015 軽減税率対応(s-57) by 石川
'*				    : 2024/01/11 Rev 24.1.11 V2A9-861トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
Const MSG_CONFIRM = "精算仕入日・買掛量・買掛単価に合わせて、売上日・出荷量・出荷単価を訂正します"

Dim apEnableSyukkaTeisei
Dim apEnableIsanTorikeshi
Dim aphidPhase
Dim xKigyoCd
Dim xDenpyoNo
Dim xShiireCd
	xKigyoCd = Request("KigyoCD")
	xDenpyoNo = Request("DenpyoNo")
	xShiireCd = Session("wk_comCd")

On Error Resume Next

	'ボタンの押下可否判定
	apEnableSyukkaTeisei = False
	apEnableIsanTorikeshi = False
	
	If cfConnectDatabase Then
		If afIsSyukka(xKigyoCd, xDenpyoNo) Then
			'出荷確定済み
			If (afIsKaikakeshime(xKigyoCd, xDenpyoNo, xShiireCd)) Then
			        '買掛締済みの場合は違算消込不可
			        '売上伝票の仕様と合わせる
			ElseIf(afIsDenpyoSeigyo(xKigyoCd, xDenpyoNo, xShiireCd)) Then
				'伝票制御対象
                '内税未対応モード
                If cint(Request("hdnOldFlg")) = 1 Then
					If CLng(Request("SaiKingaku")) <> 0 Then
						'違算あり
						If afIsKenpin(xKigyoCd, xDenpyoNo) Then
							'検品済み
'							apEnableSyukkaTeisei = True
							apEnableIsanTorikeshi = True
						End If
					End If
                '内税対応モード
                Else
                    'S_違算伝票明細の有無を確認
                    If afIsIsan(xKigyoCd, xDenpyoNo) Then
                        '検品済み
                        If afIsKenpin(xKigyoCd, xDenpyoNo) Then
                            apEnableIsanTorikeshi = True
                        End If
        			End If
    			End If
			Else
				'買掛未締 ＆ 伝票制御なし
				apEnableSyukkaTeisei = True
                '内税未対応モード
                If cint(Request("hdnOldFlg")) = 1 Then
					If CLng(Request("SaiKingaku")) <> 0 Then
						'違算あり
						If afIsKenpin(xKigyoCd, xDenpyoNo) Then
							'検品済み
							apEnableIsanTorikeshi = True
						End If
					End If
                '内税対応モード
                Else
                    'S_違算伝票明細の有無を確認
                    If afIsIsan(xKigyoCd, xDenpyoNo) Then
                        '検品済み
                        If afIsKenpin(xKigyoCd, xDenpyoNo) Then
                            apEnableIsanTorikeshi = True
                        End If
        			End If
    			End If
			End If
		End If
    
		Call cfCloseDatabase
	End If
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELLING_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
	history.forward();

//コマンドボタン動作処理
<%
	If apEnableSyukkaTeisei Then
%>
//出荷訂正
function afTeiseiimg1()
{
	if (imgTeisei.disabled==false){
		document.imgTeisei.src="images/syukkateisei_on.gif";
	}
}
function afTeiseiimg2()
{
	if (imgTeisei.disabled==false){
		document.imgTeisei.src="images/syukkateisei.gif";
	}
}
<% 
	End If
%>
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

var subWin;
//出力用aspをオープンする
function asOpenWin(){
	
	asWindowClose();
	url = '';
	option = 'width=1000,height=650,'
	option = option + 'toolbar=no,menubar=no,scrollbars=yes,'
	option = option + 'status=no,location=no,resizable=yes'
	subWin = window.open(url,'winuriageDepyo',option);
	
	frmUpdDenpyo.submit();
}

//サブウィンドウのクローズ
function asWindowClose()
{
	if (subWin!=null) {
		subWin.close();
		subWin = null;
	}
}

//ボタン無効化
function asDisableButtons()
{
<%
	If apEnableSyukkaTeisei Then
%>
	imgTeisei.disabled=true;
	imgTeisei.src="images/syukkateisei_disable.gif";
<% 
	End If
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
<%
	If apEnableSyukkaTeisei Then
%>
	imgTeisei.disabled=false;
	imgTeisei.src="images/syukkateisei.gif";
<% 
	End If
%>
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

<body onunload="asWindowClose();">
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
	<table align="center" border="0" cellspacing="0" cellpadding="0">
<%
	If apEnableSyukkaTeisei Then
%>		<tr>
			<!--出荷訂正(使用可)-->
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afTeiseiimg1()" onMouseOut="afTeiseiimg2()">
				<img src="images/syukkateisei.gif" name="imgTeisei" alt="出荷訂正"
				 onclick="asOpenWin();" border="0" width="90" height="18"></a></td>
		</tr>
<%
	Else
%>		<tr>
			<!--出荷訂正(使用不可)-->
			<td nowrap align="center">
				<img src="images/syukkateisei_disable.gif" name="imgTeisei" alt="出荷訂正"
				 border="0" width="90" height="18"></td>
		</tr>
<% 
	End If
	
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
	If apEnableSyukkaTeisei Then
%>	
	<!--出荷訂正-->
	<form action="<%=LOAD_MAPPATH_2 + "/food/juchu/tjf060"%>" method="post" name="frmUpdDenpyo" target="winuriageDepyo" onsubmit="return false">
		<input type="hidden" name="motoProgramId" value="guf020">
        <input type="hidden" name="isModify" value="1">
        <input type="hidden" name="kigyoCode" value="<%=Request("KigyoCd")%>">
        <input type="hidden" name="denpyoNumber" value="<%=Request("DenpyoNo")%>">
		<input type="hidden" name="popup" value="1">
		<input type="hidden" name="isChoai" value="<%=Request("isChoai") %>">
        <input type="hidden" name="juchuShiiresakiCode" value="<%=Request("juchuShiiresakiCD")%>">
        <input type="hidden" name="juchuEigyoshoCode" value="<%=Request("juchuEigyoshoCD")%>">
	</form>
<% 
	End If
	
	If apEnableIsanTorikeshi Then
%>	
	<!--違算消込-->
	<form action="meisai.asp" method="post" name="frmIsanTorikeshi" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="KigyoCd" value="<%=Request("KigyoCd")%>">
		<input type="hidden" name="TenpoCD" value="<%=Request("TenpoCD")%>">
		<input type="hidden" name="DenpyoNo" value="<%=Request("DenpyoNo")%>">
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
'*  更新履歴    : 2006/10/24 Ver 6.10.24 違算消込機能追加 by T.Yoshimura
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
'*  更新履歴    : 2006/10/24 Ver 6.10.24 違算消込機能追加 by T.Yoshimura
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
'*  更新履歴    : 2006/10/24 Ver 6.10.24 違算消込機能追加 by T.Yoshimura
'*              : Rev 14.10.16 違算消込制御の買掛締ﾁｪｯｸTBL変更 by 西野
'************************************************************************
Dim xSql
Dim xResult
	
	afIsKaikakeshime = False
	'SQL文
	xSql = "SELECT CASE WHEN 売上日<=("
	xSql = xSql & "SELECT Max(買掛締年月日) FROM VJ_買掛締"
	xSql = xSql & " WHERE 企業CD=" & xKigyoCd & " AND 仕入先CD=" & xShiireCd
	xSql = xSql & ") THEN 1 ELSE 0 END"
	xSql = xSql & " FROM S_売上伝票HF"
	xSql = xSql & " WHERE 企業CD=" & xKigyoCd & " AND 企業伝票番号=" & xDenpyoNo
	'Response.Write vbCRLF & "<!--" & xSql & "-->"
	If cfGetSearchData(xSql,xResult,False) = SQL_SUCCESS Then
		If xResult = 1 Then
			'買掛締済
			afIsKaikakeshime = True
		End If
	End If
	
End Function


Function afIsDenpyoSeigyo(xKigyoCd, xDenpyoNo, xShiireCd)
'************************************************************************
'*  関数名      : Function afIsDenpyoSeigyo()
'*  版数        : 001
'*  機能概要    : 伝票制御の判定
'*  引数        : xKigyoCd : 企業CD
'*              : xDenpyoNo : 伝票番号
'*              : xShiireCd : 仕入先CD
'*  戻り値      : True:伝票制御対象、False:対象外
'*  備考        :
'*  更新履歴    : 2006/10/24 Ver 6.10.24 違算消込機能追加 by T.Yoshimura
'************************************************************************
Dim xSql
Dim xResult
Dim apintDenpyoSeigyoKubun
	
	afIsDenpyoSeigyo = False
	'SQL文
	xSql = "SELECT 伝票制御区分 FROM M_企業仕入先"
	xSql = xSql & " WHERE 企業CD=" & xKigyoCd & " AND 仕入先CD=" & xShiireCd
	'Response.Write vbCRLF & "<!--" & xSql & "-->"
	If cfGetSearchData(xSql,apintDenpyoSeigyoKubun,False) = SQL_SUCCESS Then
		apintDenpyoSeigyoKubun = CInt(apintDenpyoSeigyoKubun)
		If apintDenpyoSeigyoKubun = 1 or apintDenpyoSeigyoKubun = 2 Then
			xSql = "SELECT 発注日 FROM S_売上伝票HF"
			xSql = xSql & " WHERE 企業CD=" & xKigyoCd & " AND 企業伝票番号=" & xDenpyoNo
			'Response.Write vbCRLF & "<!--" & xSql & "-->"
			If cfGetSearchData(xSql,xResult,False) = SQL_SUCCESS Then
				If xResult <> "" Then
					'発注伝票
					afIsDenpyoSeigyo = True
					Exit Function
				End If
			End If
		End If
		If apintDenpyoSeigyoKubun = 2 or apintDenpyoSeigyoKubun = 3 Then
			xSql = "SELECT S_売上伝票HF.企業伝票番号"
			xSql = xSql & " FROM (SELECT 企業CD,企業伝票番号 FROM S_売上伝票HF"
			xSql = xSql & " WHERE 企業CD=" & xKigyoCd & " AND 企業伝票番号=" & xDenpyoNo
			xSql = xSql & ") AS S_売上伝票HF"
			xSql = xSql & " INNER JOIN (SELECT 企業CD,企業伝票番号 FROM S_仕入伝票HF"
			xSql = xSql & " WHERE 企業CD=" & xKigyoCd & " AND 企業伝票番号=" & xDenpyoNo
			xSql = xSql & ") AS S_仕入伝票HF"
			xSql = xSql & " ON S_仕入伝票HF.企業CD=S_売上伝票HF.企業CD"
			xSql = xSql & " AND S_仕入伝票HF.企業伝票番号=S_売上伝票HF.企業伝票番号"
			'Response.Write vbCRLF & "<!--" & xSql & "-->"
			If cfGetSearchData(xSql,xResult,False) = SQL_SUCCESS Then
				'双方確定済み
				afIsDenpyoSeigyo = True
				Exit Function
			End If
		End If
	End If
	
End Function
%>

<%
Function afIsIsan(xKigyoCd, xDenpyoNo)
'************************************************************************
'*  関数名      : Function afIsIsan()
'*  版数        : 001
'*  機能概要    : 違算伝票の有無判定
'*  引数        : xKigyoCd : 企業CD
'*              : xDenpyoNo : 伝票番号
'*  戻り値      : True:違算伝票有、False:無
'*  備考        :
'*  更新履歴　  : 2019/05/27 Rev 19.5.27 No.18_015 軽減税率対応(s-57) by 石川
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
