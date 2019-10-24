<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>項目表示順設定</title>
</head>
<script Language="JavaScript">

function ajSelect(pjIdx){
	frmOrder.hidCount.value=Number(frmOrder.hidCount.value)+1;
	if (frmOrder.hidCount.value>90){
		alert("修正回数が多すぎます。最初からやり直してください");
		return false;
	}
	parent.fraUpdate.frmOrder.hidCheck[pjIdx].value=frmOrder.hidCount.value;
	parent.fraUpdate.frmOrder.submit();
}
//-->
</script>
<%
	
Dim apintAutoKbn
Dim agDispOrder(24)
Dim aglngKigyoCd
Dim agSelBunrui
Dim apTekiyoDispKbn			'摘要表示区分

	if cfConnectDatabase = false then	'DB接続
	
	
		call asDispHTML
	else
		'メイン処理
		call Main		
		call cfCloseDatabase	'DB接続解除
	end if
	
Sub Main()
'************************************************************************
'*  関数名　　: Main() 
'*  版数　　　: 001
'*  機能概要　: Main処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/08/18 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2007/06/26 Revision 7.6.26          by 田村 　摘要区分使用可否チェック追加
'************************************************************************
Dim xTemp
Dim xTmpAry()

	aglngKigyoCd=Session("Wk_ComCd") 
	'自動発注区分の取得
	xStr = "SELECT 自動発注区分 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd 
	xStr = xStr & "AND 自動発注区分 <>0 " 
	select case cfMkArraySearchData(xStr,xTemp,xTmpAry,false)		
	case SQL_SUCCESS
			apintAutoKbn=xTmpAry(0,0)
	case SQL_NG
	'エラーログ
		call csOutputLogTxt(err.number, "Main(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error", "gmfc20")
		call asDispHTML
		exit Sub
	case else
		apintAutoKbn=0
	end select
	
	if Not(afGetDispOrder) then exit sub
	
		
	'摘要区分使用可否チェック
	if afTekiyoCheck = false then exit sub
	
	
	call asEditHtml
	
end sub




Sub asEditHtml
'************************************************************************
'*  関数名　　: asEditHtml() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/08/18 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2007/06/26 Revision 7.6.26          by 田村 　摘要項目追加
'************************************************************************
Dim xCheck(1)

	xCheck(agSelBunrui)="checked"
	
	
%>
<body onload="frmUpdate.submit();">
	<center>
	<table width="300px" align="center">
	<tr height="23px" valign="top"><td>
	発注分類：選択なし　
		<input type="radio" value="0" name="radSelBunrui" <%=xCheck(0)%> onclick="parent.fraUpdate.idBunrui.innerText='有り';parent.fraUpdate.frmOrder.radBunrui.value=0">有り　
		<input type="radio" value="1" name="radSelBunrui" <%=xCheck(1)%> onclick="parent.fraUpdate.idBunrui.innerText='無し';parent.fraUpdate.frmOrder.radBunrui.value=1">無し
 	</td></tr>
	<tr valign="top"><td>
	<form action="poporder.asp" method="POST" name="frmOrder" target="_self">
	<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
		 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
    <tr height="22px" bgcolor="<% = MASTER_TABLE_TITLE %>"> 
		<td width="120px" nowrap align="center">
			<font color="white">項目</font></td> 
		<td width="50px" nowrap align="center">
			<font color="white">表示順</font></td>
		<td width="40px" nowrap align="center">
			<font color="white">省略</font></td>
		<td width="40px" nowrap align="center">
			<font color="white">選択</font></td></tr>
	<%If apTekiyoDispKbn = 1 Then%>		
	<tr height="22px" bgcolor=<% = MASTER_TABLE_FIELD %>>
		<td nowrap align="left">摘要</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(0),0)%>&nbsp;</td>
		<td nowrap align="center">△</td>
		<td nowrap align="center"> 
		<input type="button" name="btnSel" value="選択" onclick="ajSelect(0);this.disabled=true;"></td></tr>
	<%Else%>
	<input type="hidden" name="btnSel" value="dummy">
	<%End If%>
    <tr height="22px" bgcolor=<% = MASTER_TABLE_FIELD %>>
		<td width="120px" nowrap align="left">食材名称【規格】</td> 
 		<td width="50px" nowrap align="right"><%=afSetZeroNull(agDispOrder(1),0)%>&nbsp;</td>
		<td width="40px" nowrap align="center">△</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(1);this.disabled=true;"></td></tr>
    <tr height="22px" bgcolor=<% = MASTER_TABLE_FIELD %>>
		<td nowrap align="left">ﾒﾆｭｰ分</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(2),0)%>&nbsp;</td>
		<td nowrap align="center">△</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(2);this.disabled=true;"></td></tr>
<%	if cint(apintAutokbn) = 0 then	%>
	<input type="hidden" name="btnSel" value="dummy">
<%	else%> 
    <tr height="22px" bgcolor=<% = MASTER_TABLE_FIELD %>>
		<td nowrap align="left">自動計算分</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(3),0)%>&nbsp;</td>
		<td nowrap align="center">△</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(3);this.disabled=true;"></td></tr>
<%	end if	%>
    <tr height="22px" bgcolor=<% = MASTER_TABLE_FIELD %>>
		<td nowrap align="left">単位</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(4),0)%>&nbsp;</td>
		<td nowrap align="center">△</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(4);this.disabled=true;"></td></tr>
    <tr height="22px" bgcolor="LightCoral">
		<td nowrap align="left">発注量</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(5),0)%>&nbsp;</td>
		<td nowrap align="center">×</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(5);this.disabled=true;"></td></tr>
    <tr height="22px" bgcolor=<% = MASTER_TABLE_FIELD %>>
		<td nowrap align="left">発注済量</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(6),0)%>&nbsp;</td>
		<td nowrap align="center">△</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(6);this.disabled=true;"></td></tr>
    <tr height="22px" bgcolor=<% = MASTER_TABLE_FIELD %>>
		<td nowrap align="left">発注単位</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(7),0)%>&nbsp;</td>
		<td nowrap align="center">△</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(7);this.disabled=true;"></td></tr>
    <tr height="22px" bgcolor=<% = MASTER_TABLE_FIELD %>>
		<td nowrap align="left">入数</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(8),0)%>&nbsp;</td>
		<td nowrap align="center">△</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(8);this.disabled=true;"></td></tr>
    <tr height="22px" bgcolor=<% = MASTER_TABLE_FIELD %>>
		<td nowrap align="left">納品日</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(9),0)%>&nbsp;</td>
		<td nowrap align="center">△</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(9);this.disabled=true;"></td></tr>
<%	if cint(apintAutokbn) <> 0 then	%>
    <tr height="22px" bgcolor="SandyBrown">
		<td nowrap align="left">発注方法</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(10),0)%>&nbsp;</td>
		<td nowrap align="center">○</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(10);this.disabled=true;"></td></tr>
    <tr height="22px" bgcolor="SandyBrown">
		<td nowrap align="left">在庫数</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(11),0)%>&nbsp;</td>
		<td nowrap align="center">○</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(11);this.disabled=true;"></td></tr>
    <tr height="22px" bgcolor="SandyBrown">
		<td nowrap align="left">発注点</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(12),0)%>&nbsp;</td>
		<td nowrap align="center">○</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(12);this.disabled=true;"></td></tr>
    <tr height="22px" bgcolor="SandyBrown">
		<td nowrap align="left">定量数</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(13),0)%>&nbsp;</td>
		<td nowrap align="center">○</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(13);this.disabled=true;"></td></tr>
    <tr height="22px" bgcolor="SandyBrown">
		<td nowrap align="left">適正在庫</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(14),0)%>&nbsp;</td>
		<td nowrap align="center">○</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(14);this.disabled=true;"></td></tr>
    <tr height="22px" bgcolor="SandyBrown">
		<td nowrap align="left">安全在庫</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(15),0)%>&nbsp;</td>
		<td nowrap align="center">○</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(15);this.disabled=true;"></td></tr>
    <tr height="22px" bgcolor="SandyBrown">
		<td nowrap align="left">反映期限</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(16),0)%>&nbsp;</td>
		<td nowrap align="center">○</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(16);this.disabled=true;"></td></tr>
<%	else %>
	<input type="hidden" name="btnSel" value="dummy">
	<input type="hidden" name="btnSel" value="dummy">
	<input type="hidden" name="btnSel" value="dummy">
	<input type="hidden" name="btnSel" value="dummy">
	<input type="hidden" name="btnSel" value="dummy">
	<input type="hidden" name="btnSel" value="dummy">
	<input type="hidden" name="btnSel" value="dummy">
<%	end if %>
   <tr height="22px" bgcolor=<% = MASTER_TABLE_FIELD %>>
		<td nowrap align="left">単価</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(17),0)%>&nbsp;</td>
		<td nowrap align="center">△</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(17);this.disabled=true;"></td></tr>
    <tr height="22px" bgcolor=<% = MASTER_TABLE_FIELD %>>
		<td nowrap align="left">金額</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(18),0)%>&nbsp;</td>
		<td nowrap align="center">△</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(18);this.disabled=true;"></td></tr>
    <tr height="22px" bgcolor="SandyBrown">
		<td nowrap align="left">前週実績</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(19),0)%>&nbsp;</td>
		<td nowrap align="center">○</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(19);this.disabled=true;"></td></tr>
    <tr height="22px" bgcolor="SandyBrown">
		<td nowrap align="left">前回発注日</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(20),0)%>&nbsp;</td>
		<td nowrap align="center">○</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(20);this.disabled=true;"></td></tr>
    <tr height="22px" bgcolor="SandyBrown">
		<td nowrap align="left">前回実績</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(21),0)%>&nbsp;</td>
		<td nowrap align="center">○</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(21);this.disabled=true;"></td></tr>
    <tr height="22px" bgcolor="SandyBrown">
		<td nowrap align="left">仕入先名</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(22),0)%>&nbsp;</td>
		<td nowrap align="center">○</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(22);this.disabled=true;"></td></tr>
    <tr height="22px" bgcolor="SandyBrown">
		<td nowrap align="left">大分類名</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(23),0)%>&nbsp;</td>
		<td nowrap align="center">○</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(23);this.disabled=true;"></td></tr>
    <tr height="22px" bgcolor="SandyBrown">
		<td nowrap align="left">食材ｺｰﾄﾞ</td> 
 		<td nowrap align="right"><%=afSetZeroNull(agDispOrder(24),0)%>&nbsp;</td>
		<td nowrap align="center">○</td>
		<td nowrap align="center">
			<input type="button" name="btnSel" value="選択" onclick="ajSelect(24);this.disabled=true;"></td></tr>
	</table>
		<input type="hidden" name="hidCount" value="0">
	</td></tr>
</table>
 	</form>
 	<form action="update.asp" method="POST" name="frmUpdate" target="fraUpdate">
 		<input type="hidden" name="radBunrui" value="<%=agSelBunrui%>">
 	</form>
	</center>
</BODY>
</HTML>
<%
end sub
%>

<%
function afGetDispOrder()
'************************************************************************
'*  関数名　　: function afGetDispOrder() 
'*  版数　　　: 001
'*  機能概要　: 表示目の表示順取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/08/11 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2007/06/26 Revision 7.6.26          by 田村 　摘要項目,エラーログ追加
'************************************************************************
Dim xTemp					'temp変数
Dim xOrder()
Dim xWkIdx
Dim xWkNo
Dim xCnt
Dim xIdx


	afGetDispOrder = false
	
	xStr = "SELECT 摘要"
	xStr = xStr & ",食材名称"
	xStr = xStr & ",ﾒﾆｭｰ分"
	xStr = xStr & ",自動計算分"
	xStr = xStr & ",単位"
	xStr = xStr & ",発注量"
	xStr = xStr & ",発注済量"
	xStr = xStr & ",発注単位"
	xStr = xStr & ",入数"
	xStr = xStr & ",納品日"
	xStr = xStr & ",発注方法"
	xStr = xStr & ",在庫数"
	xStr = xStr & ",発注点"
	xStr = xStr & ",定量数"
	xStr = xStr & ",適正在庫"
	xStr = xStr & ",安全在庫"
	xStr = xStr & ",反映期限"
	xStr = xStr & ",単価"
	xStr = xStr & ",金額"
	xStr = xStr & ",前週実績"
	xStr = xStr & ",前回発注日"
	xStr = xStr & ",前回実績"
	xStr = xStr & ",仕入先名"
	xStr = xStr & ",大分類名"
	xStr = xStr & ",食材ｺｰﾄﾞ"
	xStr = xStr & ",OB選択表示区分"
	xStr = xStr & " FROM M_発注入力項目設定"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	

	select case cfMkArraySearchData(xStr,xTemp,xOrder,false)
	case SQL_NG
	'エラーログ
	    call csOutputLogTxt(err.number, "afGetDispOrder(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error", "gmfc20")
		call asDispHTML
		exit function
	case SQL_DATA_NONE
	'検索データ無しエラー
		for xIdx=0 to 24
			agDispOrder(xIdx)=0
		next
		agSelBunrui=0
	case SQL_SUCCESS
			for xIdx=0 to 24
			agDispOrder(xIdx)=xOrder(xIdx,0)
		next
		agSelBunrui=xOrder(25,0)
	end select

	afGetDispOrder = true
	
End function
%>

<%
function afSetZeroNull(pSu,pKbn)
'************************************************************************
'*  関数名　　: afSetZeroNull() 
'*  版数　　　: 001
'*  機能概要　: 0→Null(空文字), Null(空文字)→0
'*  引数　　　: pSu：変換対象数, pKbn:0 0→Null 1 Null→0
'*  戻り値　　: 変換後数
'*  備考　　　:
'*  更新履歴　: 2005/08/11 Ver 001 版数を001とする  by 山村
'************************************************************************

	if cint(pKbn)=0 then
		if cstr(pSu)="0" then 
			afSetZeroNull=""
		else
			afSetZeroNull=pSu
		end if
	else
		if cstr(pSu)="" then 
			afSetZeroNull=0
		else
			afSetZeroNull=pSu
		end if
	end if
	
end function
%>

<%
Sub asDispHTML()
'************************************************************************
'*  関数名　　: Sub asDispHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/08/18 Ver 001 版数を001とする  by 山村
'************************************************************************
'HTML作成
Dim xMsg

	xMsg="処理がタイムアウトになりました<br>時間をおいて再度実行してください"
%>
<body>
	
	<table width="100%" height="100%">
	<TR align="center" ><TD align=center>
		<strong><font color="red"><%=xMsg%></font></strong>
	</TD></TR>
	</TABLE>
</body>
</html>
<%
end sub
%>

<%
Function afTekiyoCheck()
'************************************************************************
'*  関数名　　: afTekiyoCheck() 
'*  版数　　　: 001
'*  機能概要　: 摘要可否チェック
'*  引数　　　: 無し
'*  戻り値　　: True or False
'*  備考　　　: 2007/06/26 Revision 7.6.26 版数を001とする by 田村
'************************************************************************
Dim xSql
Dim xValue
	afTekiyoCheck = false

	xSql = "SELECT 摘要区分"
	xSql = xSql & " FROM M_摘要管理 "
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql &   " AND 摘要区分>0"
	
	
	select case cfGetSearchData(xSql,xValue,false)
	case SQL_SUCCESS 
	'データありの場合、摘要表示
		apTekiyoDispKbn=1
	case SQL_NG
		'エラーログ
		call csOutputLogTxt(err.number, "afTekiyoCheck(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gmfc20")
		call asDispHTML
		exit function
	case else
		apTekiyoDispKbn=0
	end select
	
	afTekiyoCheck = true

end Function

%>
