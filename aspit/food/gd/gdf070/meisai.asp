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
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾀﾞｳｳﾝﾛｰﾄﾞ項目選択
'*  備考　　　　　:
'*  更新履歴　　　: 2006/06/20 Ver 001 版数を001とする  by 山村
'*                : Rev 22.6.16　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
</head>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajInnerHTML(pjdx,pjValue){
var jHTML;

	if (pjValue==0){
		jHTML="<input type='text' name='txtJoukenF" + pjdx + "' value='' maxlength='100' style='width:115px'>～&nbsp;"
		jHTML=jHTML+"<input type='text' name='txtJoukenT" + pjdx + "' value='' maxlength='100' style='width:115px'>"
		idJouken[pjdx-1].innerHTML = jHTML;}
	else {
		jHTML="<input type='text' name='txtJoukenF" + pjdx + "' value='' maxlength='100' style='width:99%'>"
		jHTML=jHTML+"<input type='hidden' name='txtJoukenT" + pjdx + "' value='' >"
		idJouken[pjdx-1].innerHTML = jHTML;}		
}

function ajInnerText(pjName){
var jIdx=1;
	while (jIdx<6){
		if (frmDownLoad.elements["hidWhere"+jIdx].value==""){
			idJoukenNm[jIdx-1].innerText = pjName;
			frmDownLoad.elements["hidWhere"+jIdx].value = pjName;
			return;}
		jIdx++;
	}
}

function ajAllSet(pjOn){
var jCnt;
var jIdx;

	jCnt=frmDownLoad.chkField.length;
	if (jCnt>0){
		for (jIdx=0;jIdx<jCnt;jIdx++){
			frmDownLoad.chkField[jIdx].checked=pjOn;
			if (pjOn==false){
				frmDownLoad.txtSort[jIdx].value="";}
		}
	}
	else{
		frmDownLoad.chkField.checked=pjOn;
		if (pjOn==false){
			frmDownLoad.txtSort.value="";}
	}
}

function ajOff(pjIdx){
var jCnt;

	jCnt=frmDownLoad.chkField.length;
	if (jCnt>0){
		if (frmDownLoad.chkField[pjIdx].checked==false){
			frmDownLoad.txtSort[pjIdx].value="";
		}
	}
	else{
		if (frmDownLoad.chkField.checked==false){
			frmDownLoad.txtSort.value="";}
	}
}

function ajDownload(){
var jIdx;
var jCnt;
		
	for (jIdx=1;jIdx<6;jIdx++){
		csFuncChkSQL(frmDownLoad.elements["txtJoukenF" + jIdx]);
		csFuncChkSQL(frmDownLoad.elements["txtJoukenT" + jIdx]);
	}
	csFuncChkSQL(frmDownLoad.txtFile);

	jCnt=frmDownLoad.txtSort.length;
	if (jCnt>0){
		for (jIdx=0;jIdx<jCnt;jIdx++){
			csFuncToHankaku(frmDownLoad.txtSort[jIdx]);
			if (csFuncIsNumeric(frmDownLoad.txtSort[jIdx])==false){return;}
			if (frmDownLoad.txtSort[jIdx].value!="" && frmDownLoad.chkField[jIdx].checked==false){
				alert("選択指定ない項目は表示順設定できません");
				return;}
		}
	}
	else{
		csFuncToHankaku(frmDownLoad.txtSort);
		if (csFuncIsNumeric(frmDownLoad.txtSort)==false){return;}
		if (frmDownLoad.txtSort.value!="" && frmDownLoad.chkField.checked==false){
			alert("選択指定がない項目は表示順設定できません");
			return;}
	}
	
	if (confirm("ダウンロード処理を実行しますか?")==false){return}

	ajOpenWin();
	frmDownLoad.btnDL.disabled=true;
	frmDownLoad.submit();
}

var dlWin;
//出力用aspをオープンする
function ajOpenWin(){
	ajWindowClose();
	var screenh=(parent.window.screen.height-100)/2;
	var screenw=(parent.window.screen.width-400)/2;
	
	dlWin = window.open('','DownLoadWin','Width=400,Height=100,left=' + screenw + ',top=' + screenh + ',toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=no');
}

//ｻﾌﾞｳｨﾝﾄﾞｳのｸﾛｰｽﾞ
function ajWindowClose()
{
	if (dlWin!=null){
		dlWin.close();
	}
}

<%	call csFuncChkSQL	%>
<%	call csFuncToHankaku	%>
<%	call csFuncIsNumeric	%>

//-->
</script>

<%	
Dim apstrTblNm		'DL対象ﾃｰﾌﾞﾙ
Dim apintTblNo		'DL対象ﾃｰﾌﾞﾙ番号
Dim apstrDispNm		'正式名称
Dim apstrFileNm		'ﾌｧｲﾙ名称
Dim apstrField()	'DL項目
Dim apstrSum		'集計項目(項目番号)
Dim apstrWhere		'検索条件(項目番号)
	
	'メイン
	call asMain
	
sub asMain()
Dim xIdx

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'引継ぎ変数取得
	apintTblNo=Request("hidNo")

	'ﾃﾞｰﾀﾍﾞｰｽ接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(0)
		exit sub
	end if

	if not(asGetField) then exit sub		'ﾌｨｰﾙﾄﾞﾃﾞｰﾀ取得 	
	call asEditHTML		'表示

	call cfCloseDataBase
		
end sub
%>

<%
function asGetField()
'************************************************************************
'*  関数名　　: asGetField 
'*  版数　　　: 001
'*  機能概要　: Fieldデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/05/21 Ver 001 版数を001とする  by 山村
'*            : 2007/03/20 Ver 7.3.20 エラーログ出力追加  by 飯塚
'************************************************************************
Dim xTemp()
Dim xCnt
Dim xSql
	
	asGetField = false		'戻り値初期化
	
	xSql = "SELECT ﾃｰﾌﾞﾙ名,正式名称,ﾌｧｲﾙ名称"
	xSql = xSql & ",検索条件設定項目,集計対象項目"
	xSql = xSql & " FROM D_請求ﾀﾞｳﾝﾛｰﾄﾞ管理"
	xSql = xSql & " WHERE ﾃｰﾌﾞﾙ番号=" & apintTblNo
	'検索データの取得
	select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "asGetData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf070")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_DEL,SQL_DATA_NONE
		call asDisplayMsg(1)
		exit function
	case else
		apstrTblNm=xTemp(0,0)
		apstrDispNm=xTemp(1,0)
		apstrFileNm=xTemp(2,0)
		if xTemp(3,0)="" or IsNull(xTemp(3,0)) then				'ﾀﾞﾐｰ項目",0"付(無指定対策)
			xTemp(3,0)="0"
		else
			xTemp(3,0)=xTemp(3,0) & ",0"
		end if
		if xTemp(4,0)="" or IsNull(xTemp(4,0)) then				'ﾀﾞﾐｰ項目",0"付(無指定対策)
			xTemp(4,0)="0"
		else
			xTemp(4,0)=xTemp(4,0) & ",0"
		end if
		apstrWhere=Split(xTemp(3,0),",")	
		apstrSum=Split(xTemp(4,0),",")		
	end select
		
	'ﾌｨｰﾙﾄﾞ名取得
	xSql = "SELECT dbo.syscolumns.name,dbo.syscolumns.colorder " 
	xSql = xSql & " FROM dbo.sysobjects"
	xSql = xSql & " LEFT JOIN dbo.syscolumns"
	xSql = xSql & "   ON dbo.sysobjects.id=dbo.syscolumns.id" 
	xSql = xSql & " WHERE dbo.sysobjects.name= '" & apstrTblNm & "'" 
	xSql = xSql & " ORDER BY dbo.syscolumns.colorder"

	'検索データの取得
	select case cfMkArraySearchData(xSql,xCnt,apstrField,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "asGetData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf070")
		call asDisplayMsg(99)
	case SQL_DATA_DEL,SQL_DATA_NONE
		call asDisplayMsg(2)
	case else
		asGetField = true		'戻り値ｾｯﾄ	
	end select

end function
%>

<%
sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML 
'*  版数　　　: 001
'*  機能概要　: HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/06/20 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx
Dim xWhereIdx
Dim xSumIdx

	xWhereIdx=0
	xSumIdx=0
%>

<body onunload="ajWindowClose();">

	<form action="pop.asp" method="POST" name="frmDownLoad" target="DownLoadWin" onsubmit="return false">
	<table WIDTH="300px" ALIGN="left" BORDER="0" CELLSPACING="2" CELLPADDING="2">
	<tr height="23px" align="center" nowrap>
		<td align="right">ファイル名：
			<input type="text" name="txtFile" value="<%=apstrFileNm%>"style="width:120px">.csv
			<input type="button" name="btnDL" value="ダウンロード" onclick="ajDownload();"></td></tr>
	<tr height="23px" align="center" nowrap>
		<td align="right">
			<table WIDTH="300px" ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
			<tr height="23px" align="center">
				<td width="*" align="center" bgcolor="<% = GD_TABLE_TITLE %>" colspan="2">
					<font color="white">ダウンロード条件設定</font></td></tr>
<%	for xIdx=1 to 5	%>
			<tr height="23px" align="center">
				<td width="15%" align="left" bgcolor="<% = GD_TABLE_TITLE %>" rowspan="3">
					<font color="white">条件<%=xIdx%></font></td>
				<td width="*" align="left" bgcolor="<% = GD_TABLE_FIELD %>" id="idJoukenNm">&nbsp;</td></tr>
			<tr height="23px" align="center">
				<td width="*" align="left" bgcolor="<% = GD_TABLE_FIELD %>" id="idJouken">
					<input type="text" name="txtJoukenF<%=xIdx%>" value="" maxlength="100" style="width:115px">～
					<input type="text" name="txtJoukenT<%=xIdx%>" value="" maxlength="100" style="width:115px">
				</td></tr>
			<tr height="23px" align="center">
				<td width="*" align="left" bgcolor="<% = GD_TABLE_FIELD %>">
					<input type="radio" name="radJouken<%=xIdx%>" value="0" checked onclick=" ajInnerHTML(<%=xIdx%>,this.value)">範囲指定
					<input type="radio" name="radJouken<%=xIdx%>" value="1" onclick=" ajInnerHTML(<%=xIdx%>,this.value)">値指定
					<input type="hidden" name="hidWhere<%=xIdx%>" value="">
				</td></tr>
<%	next	%>
			</table></td></tr>
	</table>
	<div id="Layer_Right" style="position:absolute; width:330px; height:60px; z-index:1; left:350px; top: 15px;">
	<!--ダウンロード項目-->
	<table WIDTH="300px" ALIGN="left" BORDER="0" CELLSPACING="2" CELLPADDING="2">
	<tr height="23px" align="center">
		<td align="right">
			<input type="button" value="全選択" name="btnAllSet" style="WIDTH:80px" onclick="ajAllSet(true);">
			<input type="button" value="選択解除" id=button1 name="btnKaijo" style="WIDTH:80px" onclick="ajAllSet(false);"></td>
	</tr>
	<tr height="23px" align="center">
		<td align="right">
			<input type="hidden" name="hidNo" value="<%=apintTblNo%>">
		<table WIDTH="300px" ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
		<tr height="23px" align="center">
			<td width="25%" align="left" bgcolor="<% = GD_TABLE_TITLE %>">
				<font color="white">業務名称</font></td>
			<td width="*" align="left" bgcolor="<% = GD_TABLE_FIELD %>" colspan="3">&nbsp;<%=apstrDispNm%></td>
		<tr height="22px" align="center">
			<td width="65%" align="center" bgcolor="<% = GD_TABLE_TITLE %>" colspan="2">
				<font color="white">ダウンロード項目</font></td>
			<td width="15%" align="center" bgcolor="<% = GD_TABLE_TITLE %>">
				<font color="white">選択</font></td>
			<td width="20%" align="center" bgcolor="<% = GD_TABLE_TITLE %>">
				<font color="white">表示順</font></td></tr>
		</table>
	</td></tr></table>	
	</div>
	<div id="Layer_Right" style="position:absolute; width:330px; height:80%;overflow: auto; z-index:0; left:350px; top: 92px;">
	<!--ダウンロード項目-->
	<table WIDTH="300px" ALIGN="left" BORDER="0" CELLSPACING="2" CELLPADDING="2">
	<tr height="23px" align="center">
		<td align="right">
	<table WIDTH="300px" ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
<%
	for xIdx = 0 to ubound(apstrField,2)
%>
	<tr height="15px" align="center">
<%		if cint(xIdx+1)=cint(apstrSum(xSumIdx)) then	
			xSumIdx=xSumIdx+1%>
		<td width="65%" align="left" bgcolor="Sienna">&nbsp;
			<font color="white"><%= apstrField(0,xIdx)%></font></td>
<%		else	%>
		<td width="65%" align="left" bgcolor="<%= GD_TABLE_TITLE%>" >&nbsp;
<%			if cint(xIdx+1)=cint(apstrWhere(xWhereIdx)) then	
				xWhereIdx=xWhereIdx+1%>
			<font color="white"><a href="javascript:ajInnerText('<%=apstrField(0,xIdx)%>');"><font color=Yellow><b><%= apstrField(0,xIdx)%></b></font></a></font></td>
<%			else	%>
			<font color="white"><%= apstrField(0,xIdx)%></font></td>
<%			end if	
		end if%>
		<td width="15%" align="center" bgcolor="<% = GD_TABLE_FIELD %>">
			<input type="checkbox" name="chkField" checked value="<%= apstrField(1,xIdx)%>" onclick="ajOff(<%=xIdx%>);"></td>
		<td width="20%" align="center" bgcolor="<% = GD_TABLE_FIELD %>">
			<input type="text" name="txtSort" style="width:100%;TEXT-ALIGN:right" maxlength="3">
		</td></tr>				
<%
	next
%>
	</table></td></tr>
	<tr height="23px" align="center">
		<td align="left"><font color="red"><b>※<font color="Sienna">■</font>の項目は集計対象項目です</b></font></td>
	</tr>
	</table>
	</div>
</body>
</html>
<%

End sub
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
'*  更新履歴　: 2001/05/08 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	select case pErr
	case 0
		xMsg = "データベースの接続に失敗しました<br>システム担当者にご連絡ください"
	case 1
		xMsg = "指定したデータのダウンロードできません<br>システム管理者にご連絡ください"
	case 2
		xMsg = "指定したデータの項目が取得できません<br>システム管理者にご連絡ください"
	case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
%>
<body>
	<table width="100%" height="90%">
	<tr><td align="center" valign="center">
		<strong><font color="red"><%=xMsg%></font></strong>
	</td></tr></table>
</body>
</html>
<%
	
end sub
%>