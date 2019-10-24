<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴      : 2007/12/10 Rev 7.12.10 新規作成 by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
</head>
<script Language="JavaScript">
<!--

function ajSelect(vjIdx){
var jValue;

	if (parent.fraMeisai.frmMeisai==undefined && frmlist.hidCount.value>0){
		return;}
		
	frmlist.hidCount.value=Number(frmlist.hidCount.value)+1;
	
	if (frmlist.btnSel.length>0){
		frmlist.btnSel[vjIdx].disabled=true;
		jValue=frmlist.chkSum[vjIdx].value;
		if (frmlist.chkSum[vjIdx].checked){
			frmlist.hidSum.value=1;
		}else{
			frmlist.hidSum.value=0;}	
	}else{
		frmlist.btnSel.disabled=true;
		jValue=frmlist.chkSum.value;
		if (frmlist.chkSum.checked){
			frmlist.hidSum.value=1;
		}else{
			frmlist.hidSum.value=0;}	
	}
	frmlist.hidKomokuNo.value=jValue;
	if (frmlist.hidCount.value>1){
		frmlist.txtDLFileNm.value=parent.fraMeisai.frmMeisai.txtDLFileNm.value;
		frmlist.txtPatternNm.value=parent.fraMeisai.frmMeisai.txtPatternNm.value;
		if (parent.fraMeisai.frmMeisai.chkInsert.checked){
			frmlist.chkInsert.value="1";
		}else{
			frmlist.chkInsert.value="0";}
		if (parent.fraMeisai.frmMeisai.rdoFormat[1].checked){
			frmlist.rdoFormat.value="2";
		}else{
			frmlist.rdoFormat.value="1";}
	}
	frmlist.submit();
}

//-->
</script>

<%
Dim apintTblID				'DLﾃｰﾌﾞﾙID
Dim apintColumnCnt			'DLﾃｰﾌﾞﾙ項目数
Dim apstrColmunData()		'DLﾃｰﾌﾞﾙ項目配列
Dim aplngDLKigyoCd			'DL企業CD
Dim apintRiyoKbn			'利用区分(kensaku.aspより遷移)

	'メイン処理
	call Main		

	
Sub Main()
'************************************************************************
'*  関数名　　: Main() 
'*  版数　　　: 001
'*  機能概要　: Main処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/08 Rev 7.12.8 新規作成 by 山村
'************************************************************************
	
	apintTblID = Request("hidDLTblID")			'DLﾃｰﾌﾞﾙID
	aplngDLKigyoCd = request("hidDLKigyoCd")	'DL企業CD
	apintRiyoKbn = request("hidRiyoKbn")		'DL利用区分

	'セッションチェック
	if not cfSessionChk then exit sub
	
	if cfConnectDatabase = false then	'DB接続
		call asDispHTML
		exit sub
	end if
	
	if Not(afGetKoumokuNm) then exit sub
					
	call asEditHtml
	
	call cfCloseDatabase	'DB接続解除

	
end sub


Sub asEditHtml
'************************************************************************
'*  関数名　　: asEditHtml() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/08 Rev 7.12.8 新規作成 by 山村
'************************************************************************
Dim xIdx
Dim xFileNm
Dim xSearchKey
	
Const CON_RETUNO=0
Const CON_KOMOKUNM=1
Const CON_SUM=2
Const CON_FILENM=3
Const CON_SEARCHKEY=4
%>
<body>

	<center>
	<table width="300px" align="center">
	<tr valign="top"><td>
		<form action="meisai.asp" method="POST" name="frmlist" target="fraMeisai">
		<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
		<tr height="22px" align="center" bgcolor="<% = GI_TABLE_TITLE %>">
			<td width="200px">
				<font color="white">項目</font></td>
			<td width="50px">
				<font color="white">選択</font></td>
			<td width="50px">
				<font color="white">集計</font></td></tr>
<%
	 for xIdx=0 to apintColumnCnt-1	
		xFileNm=apstrColmunData(CON_FILENM,xIdx)
		if apstrColmunData(CON_SEARCHKEY,xIdx)="1" then
			xSearchKey=apstrColmunData(CON_KOMOKUNM,xIdx)
		end if
%>
		<tr height="22px"> 
			<td width="120px" nowrap align="left" bgcolor="<% = GI_TABLE_TITLE %>">
				<font color="white"><%=apstrColmunData(CON_KOMOKUNM,xIdx)%></font></td> 
			<td nowrap align="center" bgcolor="<% = GI_TABLE_FIELD %>">
				<input type="button" name="btnSel" value="選択" onclick="ajSelect(<%=xIdx%>);"></td>
			<td align="center" bgcolor="<% = GI_TABLE_FIELD %>">
				<% if cint(apstrColmunData(CON_SUM,xIdx)) = 0 then	%>
					<input type="hidden" name="chkSum" value="<%=apstrColmunData(CON_RETUNO,xIdx)%>">&nbsp;
				<% else	%>
					<input type="checkbox" name="chkSum" value="<%=apstrColmunData(CON_RETUNO,xIdx)%>">
				<% end if	%>
			</td>
		</tr>
<% 
	next
%>
		</table>
		<input type="hidden" name="hidDLTblID" value="<%=apintTblID%>">
		<input type="hidden" name="hidDLKigyoCd" value="<%=aplngDLKigyoCd%>">
		<input type="hidden" name="hidRiyoKbn" value="<%=apintRiyoKbn%>">
		<input type="hidden" name="hidCount" value="0">
		<input type="hidden" name="hidKomokuNo" value="0">
		<input type="hidden" name="hidSum" value="0">
		<input type="hidden" name="hidKengen" value="<%=Request("hidKengen")%>">
		<input type="hidden" name="hidSysDateTime" value="<%=cfSetDatetime%>">
		<input type="hidden" name="hidPatternID" value="0">
 		<input type="hidden" name="txtDLFileNm" Value="<%=xFileNm%>">
		<input type="hidden" name="txtPatternNm">
		<input type="hidden" name="hidSearchKey" value="<%=xSearchKey%>">
		<input type="hidden" name="chkInsert">
		<input type="hidden" name="rdoFormat">
		</form>
	</center>
	
</body>
</html>
<%
end sub
%>

<%
function afGetKoumokuNm()
'************************************************************************
'*  関数名　　: function afGetKoumokuNm() 
'*  版数　　　: 001
'*  機能概要　: 表示目の表示順取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev 7.12.10 新規作成 by 山村
'************************************************************************
Dim xSql

	afGetKoumokuNm = false
	
	xSql = " SELECT M_DL管理.項目列番,M_DL管理.DL項目名,M_DL管理.集計対象区分,M_ﾃｰﾌﾞﾙ管理.正式名称,M_DL管理.日付対象区分 "
	xSql = xSql & " FROM M_DL管理"
	xSql = xSql & " LEFT JOIN M_ﾃｰﾌﾞﾙ管理"
	xSql = xSql & " ON M_DL管理.DLﾃｰﾌﾞﾙID=M_ﾃｰﾌﾞﾙ管理.DLﾃｰﾌﾞﾙID"
	xSql = xSql & " WHERE M_DL管理.DLﾃｰﾌﾞﾙID = " & apintTblID
	xSql = xSql &   " AND M_DL管理.企業CD = " & aplngDLKigyoCd
	xSql = xSql &   " AND M_DL管理.利用区分=" & apintRiyoKbn
	xSql = xSql & " ORDER BY 項目列番"

	select case cfMkArraySearchData(xSql,apintColumnCnt,apstrColmunData,false)
	case SQL_NG
	'エラーログ
	    call csOutputLogTxt(err.number, "afGetKoumokuNm(list.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		call asDispHTML
		exit function
	case SQL_DATA_NONE
	case SQL_SUCCESS
	end select

	afGetKoumokuNm = true
	
End function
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
'*  更新履歴　: 2007/12/10 Rev 7.12.10 新規作成 by 山村
'************************************************************************
'HTML作成
Dim xMsg

	xMsg="データベースエラー(管理者に問い合わせてください)"
%>
<body>
	
	<table width="100%" height="100%">
	<tr align="center"><td align="center">
		<b><font color="red"><%=xMsg%></font></b></td></tr>
	</table>
</body>
</html>
<%
end sub
%>

