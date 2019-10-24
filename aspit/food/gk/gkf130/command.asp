<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : command.asp
'*  版数            : 001
'*  機能概要        : コマンド画面を表示
'*  備考            :
'*  更新履歴        : 2001/04/13 Ver 001 版数を001とする  by 林田
'*                  : 2006/10/13 Ver 6.10.13 違算消込機能追加 by T.Yoshimura
'*         　　　   : 2007/01/24 Rev 7.1.23 FCザー対応 by 香山
'*         　　     : Rev 14.4.22 仕入訂正(新OR旧)画面起動判断処理追加 by 西野
'*                  : Rev 19.5.8 軽減税率対応(s-57)のため処理を追加 by 小川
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
Dim apEnableShiireTeisei
Dim apEnableIsanTorikeshi
Dim xKigyoCd
Dim xDenpyoNo
Dim xShiireCd
Dim apstrChangeUrl
Dim agintOldFlg

	xKigyoCd = Request("hidKigyoCd")
	xDenpyoNo = Request("hidDenpyoNo")
	xShiireCd = Request("hidShiiresakiCd")
	agintOldFlg = Request("hdnOldFlg")

   
On Error Resume Next

	'ボタンの押下可否判定
	apEnableShiireTeisei = False
	apEnableIsanTorikeshi = False

	'仕入訂正
	if Request("hidShiireTeisei") = 1 then
		apEnableShiireTeisei = true
	end if
	
	'違算消込
	if Request("hidIsanKeshikomi") = 1 then
		apEnableIsanTorikeshi = true
	end if
	
'	If cfConnectDatabase Then
'		If afIsKenpin(xKigyoCd, xDenpyoNo) Then
'			'検品済み
'			If Not(afIsKaikakeshime(xKigyoCd, xDenpyoNo, xShiireCd)) Then
'				'買掛未締
'				If afIsDenpyoSeigyo(xKigyoCd, xDenpyoNo, xShiireCd) Then
'					'伝票制御対象
'					If CLng(Request("hidSagaku")) <> 0 Then
'						'違算あり
'						If afIsSyukka(xKigyoCd, xDenpyoNo) Then
'							'出荷確定済み
'							apEnableShiireTeisei = True
'							apEnableIsanTorikeshi = True
'						End If
'					End If
'				Else
'					'伝票制御なし
'					apEnableShiireTeisei = True
'					If CLng(Request("hidSagaku")) <> 0 Then
'						'違算あり
'						If afIsSyukka(xKigyoCd, xDenpyoNo) Then
'							'出荷確定済み
'							apEnableIsanTorikeshi = True
'						End If
'					End If
'				End If
'			End If
'		End If
'		Call cfCloseDatabase
'	End If
	    
    '仕入訂正(新OR旧)画面起動判断
    apstrChangeUrl = LOAD_MAPPATH_2 & "/food/shiire/tsf050"
    'Call afCheckUseFunction_TSF050(apstrChangeUrl)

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
	If apEnableShiireTeisei Then
%>
//仕入訂正
function afTeiseiimg1()
{
	if (imgTeisei.disabled==false){
		document.imgTeisei.src="images/shiireteisei_on.gif";
	}
}
function afTeiseiimg2()
{
	if (imgTeisei.disabled==false){
		document.imgTeisei.src="images/shiireteisei.gif";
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
<%
    If apstrChangeUrl = "../../gs/gsf050/default.asp" Then
%>
    //gsf050起動
	url = '';
	option = 'width=789,height=545,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'
<%
    Else
 %>	
    //tsf05*起動
	option = 'width=1000,height=650,'
	option = option + 'toolbar=no,menubar=no,scrollbars=yes,'
	option = option + 'status=no,location=no,resizable=yes'
<% 
    End If
%>
	subWin = window.open(url,'winShireDepyo',option);
	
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
	If apEnableShiireTeisei Then
%>
	imgTeisei.disabled=true;
	imgTeisei.src="images/shiireteisei_disable.gif";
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
	If apEnableShiireTeisei Then
%>
	imgTeisei.disabled=false;
	imgTeisei.src="images/shiireteisei.gif";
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

<body onload="frmMeisai.submit();" onunload="asWindowClose();">
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
	<table align="center" border="0" cellspacing="0" cellpadding="0">
<%
	If apEnableShiireTeisei Then
%>		<tr>
			<!--仕入訂正(使用可)-->
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afTeiseiimg1()" onMouseOut="afTeiseiimg2()">
				<img src="images/shiireteisei.gif" name="imgTeisei" alt="仕入訂正"
				 onclick="asOpenWin();" border="0" width="90" height="18"></a></td>
		</tr>
<%
	Else
%>		<tr>
			<!--仕入訂正(使用不可)-->
			<td nowrap align="center">
				<img src="images/shiireteisei_disable.gif" name="imgTeisei" alt="仕入訂正"
				 border="0" width="90" height="18"></td>
		</tr>
<% 
	End If
	if Session("Wk_ComType")<>"4" then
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
	end if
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
	If apEnableShiireTeisei Then
%>	
	<!--仕入訂正-->
	<form action="<%=apstrChangeUrl%>" method="post" name="frmUpdDenpyo" target="winShireDepyo" onsubmit="return false">
		<!--新画面用-->
		<input type="hidden" name="kigyoCode" value="<%=Request("hidKigyoCd")%>">
		<input type="hidden" name="denpyoNo" value="<%=Request("hidDenpyoNo")%>">
		<input type="hidden" name="requestMode" value="0">
		<input type="hidden" name="popup" value="1">
		
		<!--旧画面用-->
        <!--
		<input type="hidden" name="hidDenpyoNo" value="<%=Request("hidDenpyoNo")%>">
		<input type="hidden" name="hidKigyoCd" value="<%=Request("hidKigyoCd")%>">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidStartMode" value="2">
        -->
	</form>
<% 
	End If
	
	If apEnableIsanTorikeshi Then
%>	
	<!--違算消込-->
	<form action="meisai.asp" method="post" name="frmIsanTorikeshi" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hdnKigyoCd" value="<%=Request("hidKigyoCd")%>">
		<input type="hidden" name="hdnSiireCD" value="<%=Request("hidShiiresakiCd")%>">
		<input type="hidden" name="hdnTenpoCD" value="<%=Request("hidTenpoCd")%>">
		<input type="hidden" name="hdnDenpyoNo" value="<%=Request("hidDenpyoNo")%>">
		<input type="hidden" name="hidPhase" value="1">
	</form>
<% 
	End If
%>	
	<!--閉じる-->
	<form action="Javascript:window.close();" method="POST" name="frmItiran" target="_parent" onsubmit="return false">
	</form>
	
	<!--明細部ｰ-->
	<form name="frmMeisai" action="meisai.asp" target="fraMeisai" method="post">
		<input type="hidden" name="hdnDenpyoNo" value="<%=Request("hidDenpyoNo")%>">
		<input type="hidden" name="hdnKigyoCD" value="<%=Request("hidKigyoCd")%>">
		<input type="hidden" name="hdnTenpoCD" value="<%=Request("hidTenpoCd")%>">
		<input type="hidden" name="hdnShiiresakiCD" value="<%=Request("hidShiiresakiCd")%>">
		<input type="hidden" name="hdnKingakuKbn" value="<%=Request("hidKingakuKbn")%>">
		<input type="hidden" name="hdnOldFlg" value="<%=Request("hdnOldFlg")%>">
		<input type="hidden" name="hdnReducedTaxStartFlg" value="<%=Request("hdnReducedTaxStartFlg")%>">
	</form> 

</body>
</html>
<% 
'Function afIsKenpin(xKigyoCd, xDenpyoNo)
''************************************************************************
''*  関数名      : Function afIsKenpin()
''*  版数        : 001
''*  機能概要    : 検品済の判定
''*  引数        : xKigyoCd : 企業CD
''*              : xDenpyoNo : 伝票番号
''*  戻り値      : True:検品済み、False:未検品
''*  備考        :
''*  更新履歴    : 2006/10/26 Ver 6.10.2 伝票制御機能追加 by T.Yoshimura
''************************************************************************
'Dim xSql
'Dim xTemp()
'Dim xRecCont
'	
'	afIsKenpin = False
'	'SQL文
'	xSql = "SELECT * FROM S_仕入伝票HF"
'	xSql = xSql & " WHERE 企業CD = " & xKigyoCd
'	xSql = xSql & " AND 企業伝票番号 = " & xDenpyoNo
'	'Response.Write vbCRLF & "<!--" & xSql & "-->"
'	If cfMkArraySearchData(xSql,xRecCont,xTemp,False) = SQL_SUCCESS Then
'		'検品済
'		afIsKenpin = True
'	End If
'	
'End Function
'
'
'Function afIsSyukka(xKigyoCd, xDenpyoNo)
''************************************************************************
''*  関数名      : Function afIsSyukka()
''*  版数        : 001
''*  機能概要    : 出荷確定の判定
''*  引数        : xKigyoCd : 企業CD
''*              : xDenpyoNo : 伝票番号
''*  戻り値      : True:出荷確定済み、False:未出荷
''*  備考        :
''*  更新履歴    : 2006/10/26 Ver 6.10.2 伝票制御機能追加 by T.Yoshimura
''************************************************************************
'Dim xSql
'Dim xTemp()
'Dim xRecCont
'	
'	afIsSyukka = False
'	'SQL文
'	xSql = "SELECT * FROM S_売上伝票HF"
'	xSql = xSql & " WHERE 企業CD=" & xKigyoCd
'	xSql = xSql & " AND 企業伝票番号=" & xDenpyoNo
'	'Response.Write vbCRLF & "<!--" & xSql & "-->"
'	If cfMkArraySearchData(xSql,xRecCont,xTemp,False) = SQL_SUCCESS Then
'		'出荷確定済
'		afIsSyukka = True
'	End If
'	
'End Function
'
'
'Function afIsKaikakeshime(xKigyoCd, xDenpyoNo, xShiireCd)
''************************************************************************
''*  関数名      : Function afIsKaikakeshime()
''*  版数        : 001
''*  機能概要    : 買掛締の判定
''*  引数        : xKigyoCd : 企業CD
''*              : xDenpyoNo : 伝票番号
''*              : xShiireCd : 仕入先CD
''*  戻り値      : True:買掛締済み、False:未締
''*  備考        :
''*  更新履歴    : 2006/10/26 Ver 6.10.2 伝票制御機能追加 by T.Yoshimura
''************************************************************************
'Dim xSql
'Dim xResult
'	
'	afIsKaikakeshime = False
'	'SQL文
'	xSql = "SELECT CASE WHEN 精算仕入日<=("
'	xSql = xSql & "SELECT Max(買掛締年月日) FROM S_買掛締F"
'	xSql = xSql & " WHERE 企業CD=" & xKigyoCd & " AND 仕入先CD=" & xShiireCd
'	xSql = xSql & ") THEN 1 ELSE 0 END"
'	xSql = xSql & " FROM S_仕入伝票HF"
'	xSql = xSql & " WHERE 企業CD=" & xKigyoCd & " AND 企業伝票番号=" & xDenpyoNo
'	'Response.Write vbCRLF & "<!--" & xSql & "-->"
'	If cfGetSearchData(xSql,xResult,False) = SQL_SUCCESS Then
'		If xResult = 1 Then
'			'買掛締済
'			afIsKaikakeshime = True
'		End If
'	End If
'	
'End Function
'
'
'Function afIsDenpyoSeigyo(xKigyoCd, xDenpyoNo, xShiireCd)
''************************************************************************
''*  関数名      : Function afIsDenpyoSeigyo()
''*  版数        : 001
''*  機能概要    : 伝票制御の判定
''*  引数        : xKigyoCd : 企業CD
''*              : xDenpyoNo : 伝票番号
''*              : xShiireCd : 仕入先CD
''*  戻り値      : True:伝票制御対象、False:対象外
''*  備考        :
''*  更新履歴    : 2006/10/26 Ver 6.10.2 伝票制御機能追加 by T.Yoshimura
''************************************************************************
'Dim xSql
'Dim xResult
'Dim apintDenpyoSeigyoKubun
'	
'	afIsDenpyoSeigyo = False
'	'SQL文
'	xSql = "SELECT 伝票制御区分 FROM M_企業仕入先"
'	xSql = xSql & " WHERE 企業CD=" & xKigyoCd & " AND 仕入先CD=" & xShiireCd
'	'Response.Write vbCRLF & "<!--" & xSql & "-->"
'	If cfGetSearchData(xSql,apintDenpyoSeigyoKubun,False) = SQL_SUCCESS Then
'		apintDenpyoSeigyoKubun = CInt(apintDenpyoSeigyoKubun)
'		If apintDenpyoSeigyoKubun = 1 or apintDenpyoSeigyoKubun = 2 Then
'			xSql = "SELECT 発注日 FROM S_仕入伝票HF"
'			xSql = xSql & " WHERE 企業CD=" & xKigyoCd & " AND 企業伝票番号=" & xDenpyoNo
'			'Response.Write vbCRLF & "<!--" & xSql & "-->"
'			If cfGetSearchData(xSql,xResult,False) = SQL_SUCCESS Then
'				If xResult <> "" Then
'					'発注伝票
'					afIsDenpyoSeigyo = True
'					Exit Function
'				End If
'			End If
'		End If
'		If apintDenpyoSeigyoKubun = 2 or apintDenpyoSeigyoKubun = 3 Then
'			xSql = "SELECT S_仕入伝票HF.企業伝票番号"
'			xSql = xSql & " FROM (SELECT 企業CD,企業伝票番号 FROM S_仕入伝票HF"
'			xSql = xSql & " WHERE 企業CD=" & xKigyoCd & " AND 企業伝票番号=" & xDenpyoNo
'			xSql = xSql & ") AS S_仕入伝票HF"
'			xSql = xSql & " INNER JOIN (SELECT 企業CD,企業伝票番号 FROM S_売上伝票HF"
'			xSql = xSql & " WHERE 企業CD=" & xKigyoCd & " AND 企業伝票番号=" & xDenpyoNo
'			xSql = xSql & ") AS S_売上伝票HF"
'			xSql = xSql & " ON S_売上伝票HF.企業CD=S_仕入伝票HF.企業CD"
'			xSql = xSql & " AND S_売上伝票HF.企業伝票番号=S_仕入伝票HF.企業伝票番号"
'			'Response.Write vbCRLF & "<!--" & xSql & "-->"
'			If cfGetSearchData(xSql,xResult,False) = SQL_SUCCESS Then
'				'双方確定済み
'				afIsDenpyoSeigyo = True
'				Exit Function
'			End If
'		End If
'	End If
'	
'End Function


'Function afCheckUseFunction_TSF050(ByRef rstrChangeUrl) 
''*******************************************************************************************************************
''*  関数名      : Sub asCheckUseFunction_TSF050()
''*  版数        : 001
''*  機能概要    : 新画面の仕入訂正を使用できるかチェックする
''*  引数        : rstrChangeUrl:遷移先URL 
''*  備考        :
''*  更新履歴　  : Rev.14.4.22 新規作成 by 西野
''*******************************************************************************************************************
'	Dim xSql
'	Dim xResult
'
'On Error Resume Next
'
'	If CLng(Session("ComType")) = 1 Then
'		'対象ﾕｰｻﾞが管理者ならば全ての画面は表示可能
'		rstrChangeUrl = "../../ts/tsf05" & Right(Request("hdnProcid"),1) & "/default.asp"
'		Exit Function
'	End If
'
'	xSql = ""
'	xSql = xSql & " SELECT * FROM M_ﾒﾆｭｰ定義 "
'	xSql = xSql & " WHERE ﾒﾆｭｰID IN ("
'	xSql = xSql & "     SELECT ﾒﾆｭｰ番号 FROM M_ﾒﾆｭｰ管理 "
'	xSql = xSql & "     WHERE 企業CD = " & Session("ComCD")             '企業CD:Numeric(8, 0)
'	xSql = xSql & "       AND ユーザID = '" & Session("LogonID") & "'"  'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
'	xSql = xSql & "       AND LinkURL LIKE '%tsf05%' "
'	xSql = xSql & "     )"
'	xSql = xSql & " AND GPID = " & Session("ComType")
'	xSql = xSql & " AND ﾒﾆｭｰID NOT IN ( "
'	xSql = xSql & "     SELECT ﾒﾆｭｰID FROM M_未使用PGﾒﾆｭｰ "
'	xSql = xSql & "     WHERE 企業CD = " & Session("ComCD")             '企業CD:Numeric(8, 0)
'	xSql = xSql & "       AND ユーザID = '" & Session("LogonID") & "'"  'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
'	xSql = xSql & "       AND GPID = " & Session("ComType")             '利用者区分:Numeric(1, 0)
'	xSql = xSql & "       AND 表示ﾌﾗｸﾞ = 0"
'	xSql = xSql & "       AND LinkURL LIKE '%tsf05%' "
'	xSql = xSql & "     )"
'	              
'    If cfGetSearchData(xSql, xResult, True) = SQL_SUCCESS Then
'        ' 該当ﾕｰｻﾞは対象画面の使用が認められている
'        ' 新仕入伝票へ遷移
'        rstrChangeUrl = "../../ts/tsf05" & Right(Request("hdnProcid"),1) & "/default.asp"
'    Else
'    	' 該当ﾕｰｻﾞは対象画面の使用が認められていない 
'		' 旧仕入伝票へ遷移
'        rstrChangeUrl = "../../gs/gsf050/default.asp"
'    End If
'    
'    Call cfCloseDatabase
'
'End Function
%>