<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : pop.asp
'*  版数            : 1.0.0
'*  機能概要        : 店舗毎単価設定ウィンドウを表示
'*  備考            :
'*  更新履歴        : Rev 23.05.24 V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 山下
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
	
<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title>店舗毎単価設定</title>
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">	
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->

<%
	call csFuncIsBlank
	call csFuncIsNumeric2
	call csFuncToHankaku
	call csFuncChkLength
	call csFuncChkSQL
	call csFuncChkZenkaku
	call csFuncIsNumeric
%>

function afChkTenpoData(){
	var apintIdx;
	var apintKousin;
	var apstrRet;
	var apstrHonbuTan
	var apstrTenpoTan
	var apFlg=0;
	
	apintKousin = 0;
	if(document.frmTenpoMeisai.hidDispCnt.value == 1){
		if (((document.frmTenpoMeisai.txtHonbuTanKa.value!="") && (document.frmTenpoMeisai.txtTenpoTanKa.value==""))
			|| ((document.frmTenpoMeisai.txtTenpoTanKa.value!="") && (document.frmTenpoMeisai.txtHonbuTanKa.value==""))){
				alert("両方の売価を設定して下さい");
				return false;
		}
		//本部売価
		if ((document.frmTenpoMeisai.txtHonbuTanKa.value != "") && (document.frmTenpoMeisai.txtHonbuTanKa.value != null)){
			if (afChkNumber(frmTenpoMeisai.txtHonbuTanKa,'本部売価',7,2,10,false,agSoubahin,1)==false){
				return false;
			}
			if (parseFloat(document.frmTenpoMeisai.txtHonbuTanKa.value) != parseFloat(document.frmTenpoMeisai.hidHonbuTanKa.value)){
				apintKousin = 1;
			}
		}
		//店舗単価
		if ((document.frmTenpoMeisai.txtTenpoTanKa.value != "") && (document.frmTenpoMeisai.txtTenpoTanKa.value != null)){
			if (afChkNumber(frTenpomMeisai.txtTenpoTanKa,'店舗単価',7,2,10,false,agSoubahin,0)==false){
				return false;
			}
			if (parseFloat(document.frmTenpoMeisai.txtTenpoTanKa.value) != parseFloat(document.frmTenpoMeisai.hidTenpoTanKa.value)){
				apintKousin = 1;
			}
		}
	}
	else{
		apintIdx = 0;
		while (apintIdx < document.frmTenpoMeisai.hidDispCnt.value ){
			if (((frmTenpoMeisai.txtHonbuTanKa[apintIdx].value!="") && (frmTenpoMeisai.txtTenpoTanKa[apintIdx].value==""))
				|| ((frmTenpoMeisai.txtTenpoTanKa[apintIdx].value!="") && (frmTenpoMeisai.txtHonbuTanKa[apintIdx].value==""))){
					apFlg=1;	
			}
			//本部売価
			if ((document.frmTenpoMeisai.txtHonbuTanKa[apintIdx].value != "") && (document.frmTenpoMeisai.txtHonbuTanKa[apintIdx].value != null)){
				if (afChkNumber(document.frmTenpoMeisai.txtHonbuTanKa[apintIdx],'本部売価',7,2,10,false,frmTenpoMeisai.hidSoubahin,1)==false){
				return false;
				}
				if (parseFloat(document.frmTenpoMeisai.txtHonbuTanKa[apintIdx].value) != parseFloat(document.frmTenpoMeisai.hidHonbuTanKa[apintIdx].value)){
					apintKousin = 1;
				}
			}
			//店舗単価
			if ((document.frmTenpoMeisai.txtTenpoTanKa[apintIdx].value != "") && (document.frmTenpoMeisai.txtTenpoTanKa[apintIdx].value != null)){
				if (afChkNumber(document.frmTenpoMeisai.txtTenpoTanKa[apintIdx],'店舗単価',7,2,10,false,frmTenpoMeisai.hidSoubahin,0)==false){
				return false;
				}
				if (parseFloat(document.frmTenpoMeisai.txtTenpoTanKa[apintIdx].value) != parseFloat(document.frmTenpoMeisai.hidTenpoTanKa[apintIdx].value)){
					apintKousin = 1;
				}
			}
			
			apintIdx = apintIdx +1
		}
		if (apintKousin == 1){
			apstrRet = confirm("新単価開始日『" + document.frmTenpoMeisai.hidTankaFromUpDate.value + "』で更新後、改頁します。" + "\r" + "よろしいですか？");
			if (apstrRet == true){
				if (KaisibiChk() == false){
					return false;
				}
				if ((apFlg==1)==true){
					alert("両方の売価を設定して下さい");
					return false;
				}
				document.frmTenpoMeisai.hidKousin.value = 1;
			}
			else{
				document.frmTenpoMeisai.hidKousin.value = 0;
			}
		}
		else{
			alert("変更後単価が設定されていません");
		}
	}
	frmTenpoMeisai.submit();
	return true;
}

//数値チェック
function afChkNumber(apCtlNm,agstrMsg,aglngKeta,aglngKeta1,aglngKeta2,apblnBlk,apSouba,apKubun)
{
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	csFuncToHankaku(apCtlNm);											//全角⇒半角
	if (aglngKeta1 == 0){
		if (csFuncIsNumeric(apCtlNm)==false){return false};					//数値チェック
	}
	else{
		if (csFuncIsNumeric2(apCtlNm,aglngKeta,aglngKeta1)==false){return false};		//数値チェック
	}
	if (csFuncChkLength(apCtlNm,aglngKeta2)==false){return false};		//桁数チェック
	if (apSouba.value!=2 && apCtlNm.value==0){
		alert("相場品(通常),通常品の食材は単価を設定してください");
		apCtlNm.focus();
		return false;}
	else{
		if (apSouba.value==2 && apCtlNm.value==0 && apKubun==0){
			alert("相場品の食材は店舗単価を設定してください");
			apCtlNm.focus();
			return false;}
		}
	
}

//開始日妥当チェック
function KaisibiChk()
{
	var apstrRet;
	
	//更新条件の際に入力した新単価開始日
	apstrTo = document.frmTenpoMeisai.hidToNen.value + document.frmTenpoMeisai.hidToTuki.value + document.frmTenpoMeisai.hidToHi.value;
	//システム日付
	apstrFrom = document.frmTenpoMeisai.hidFromNen.value + document.frmTenpoMeisai.hidFromTuki.value + document.frmTenpoMeisai.hidFromHi.value;
	
	if ( apstrFrom > apstrTo){
		apstrRet = confirm("新単価開始日に過去日付が設定されています。" + "\r" + "よろしいですか？");
		if (apstrRet == false){
			return false;
		}
		
	}
	
}

</script>
<%
Dim agSyokuzaiId        '食材ID
Dim agSyokuzaiName      '食材名称
Dim agKikaku            '規格
Dim agSoubahin          '相場品区分
Dim agTankaFromUpDate   '更新条件新単価開始日
Dim agKigyoCd           '企業CD

Dim agstrSQL            'SQL文
Dim agTenpoTblData()    '検索結果データ
Dim agTenpoCnt          '店舗カウント
Dim agintDispCnt	    '表示明細数
Dim Kousin        '更新処理フラグ


Dim apblnConst_DebugMode    'デバッグモード

apblnConst_DebugMode = False
agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)

	'メイン
	call asMain
	
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 23.05.24 V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 山下
'************************************************************************

	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'フィールド項目セット
	agSyokuzaiId = Request("hidSyokuzaiId")
	agTankaFromUpDate = Request("hidTankaFromNen") & "/" & right("00" & Request("hidTankaFromTuki"),2) & "/" & right("00" & Request("hidTankaFromHi"),2)


		if Request("hidKousin") = 1 then
	'更新処理
		Call asTenpoUpData()
	end if
	
	'明細上部データ取得
	Call asSyokuzaiGetData(agSyokuzaiId)
	
	'明細データ取得
	Call asTenpoGetData(agSyokuzaiId, agKigyoCd)
	
	'HTML表示
	Call asEditHTML()


	
End Sub
%>

<%
sub asSyokuzaiGetData(apSyokuzaiId)
'************************************************************************
'*  関数名　　: sub afGetData()
'*  版数　　　: 001
'*  機能概要　: M_業者企業食材よりデータ取得
'*  引数　　　: apSyokuzaiId 食材ID
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2023/05/30 Ver 001 版数を001とする  by 山下
'************************************************************************
	Dim xParameterList
	Dim apSQL
	Dim apCnt
	Dim apTbl()
	
	'データベース接続
	call cfConnectDatabase
	
	
	Set xParameterList = New ParameterList
	'SQL文作成
	apSQL = "SELECT 業者食材名称,規格,相場品区分,企業CD "
	apSQL = apSQL & "FROM M_業者企業食材 "
	apSQL = apSQL & "WHERE 業者食材CD = ? " 
	Call xParameterList.AddVarchar(apSyokuzaiId, 13)   '食材ID:Varchar(13)

	Select Case cfMkArraySearchData_Param(apSQL, xParameterList, apCnt, apTbl, "asSyokuzaiGetData(pop.asp)", SESSION("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
	    Set xParameterList = Nothing
		Exit Sub
	Case Else
	    agSyokuzaiName = apTbl(0,0)
	    agKikaku = apTbl(1,0)
	    agSoubahin = apTbl(2,0)
	    agKigyoCd = apTbl(3,0)
	End Select
	
	Set xParameterList = Nothing
	
	'データベース接続解除
	call cfCloseDatabase
End Sub
%>

<%
sub asTenpoGetData(apSyokuzaiId, apKigyoCd)
'************************************************************************
'*  関数名　　: sub afGetData()
'*  版数　　　: 001
'*  機能概要　: M_業者企業食材_店舗毎よりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2023/05/30 Ver 001 版数を001とする  by 山下
'************************************************************************
	Dim xParameterList

	'データベース接続
	call cfConnectDatabase
	
	
	Set xParameterList = New ParameterList
	'SQL文作成
	agstrSQL = "SELECT M_業者企業食材_店舗毎.店舗CD,店舗名称,業者新単価開始日,業者本部旧売価,業者本部新売価,業者店舗旧売価,業者店舗新売価, "
	agstrSQL = agstrSQL & "CASE WHEN (業者本部旧売価<>本部旧売価 OR 業者本部新売価<>本部新売価 OR 業者店舗旧売価<>店舗旧売価 OR 業者店舗新売価<>店舗新売価) "
	agstrSQL = agstrSQL & "THEN 'UNMATCH' ELSE 'MATCH' END "
	agstrSQL = agstrSQL & "FROM M_業者企業食材_店舗毎 LEFT JOIN M_店舗 ON M_業者企業食材_店舗毎.店舗CD = M_店舗.店舗CD "
	agstrSQL = agstrSQL & "AND 企業CD = ? "
	Call xParameterList.AddNumeric(apKigyoCd, 8, 0)   '店舗:Numeric(8, 0)
	agstrSQL = agstrSQL & "WHERE 食材ID = ? " 
	Call xParameterList.AddNumeric(apSyokuzaiId, 12, 0)   '食材ID:Numeric(12, 0)

	Select Case cfMkArraySearchData_Param(agstrSQL, xParameterList, agTenpoCnt, agTenpoTblData, "asSyokuzaiGetData(pop.asp)", SESSION("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		call asErrorHTML
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
		call asNullHTML
	    Set xParameterList = Nothing
		Exit Sub
	Case Else
		
	End Select
	
	Set xParameterList = Nothing
	
	'データベース接続解除
	call cfCloseDatabase

End Sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名      : Sub asEditHTML()
'*  版数        : 001
'*  機能概要    : 店舗毎単価設定のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　: 2023/05/30 Ver 001 版数を001とする  by 山下
'************************************************************************
	Dim apintI
	Dim apstrColor		'bgcolor
	Dim xIndex

%>
<body>
	<div style="margin: 20px">
		<table width="340px" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
				bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td nowrap width="90px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">食材コード</FONT>
				</td>
				<td nowrap width="250px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<% =agSyokuzaiId %>
				</td>
			</tr>
			<tr>
				<td nowrap width="90px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">食材名称</FONT>
				</td>
				<td nowrap width="250px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<% =agSyokuzaiName %>
				</td>
			</tr>
			<tr>
				<td nowrap width="90px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">規格</FONT>
				</td>
				<td nowrap width="250px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<% =agKikaku %>
				</td>
			</tr>
			<tr>
				<td nowrap width="90px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">相場品区分</FONT>
				</td>
				<td nowrap width="250px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<% =agSoubahin %>
				</td>
			</tr>
			<tr>
				<td nowrap width="90px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">更新条件新単価開始日</FONT>
				</td>
				<td nowrap width="250px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<% =agTankaFromUpDate %>
				</td>
			</tr>
		</table>
	</div>
	<form action="pop.asp" method="post" name="frmTenpoMeisai" target="fraTenpoMeisai" onsubmit="return false">
	<center>
	<!--店舗毎単価の明細表示-->
		<div style="margin: 20px">
		<!--見出し・明細部-->
		<!--明細項目表示-->
		<TABLE  ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
			   bordercolor		="<% = MASTER_TABLE_BORDERCOLOR %>" 
			   bordercolordark	="<% = MASTER_TABLE_BORDERCOLORDARK %>" 
			   bordercolorlight	="<% = MASTER_TABLE_BORDERCOLORLIGHT %>"
			   WIDTH="90%">

			<TR>
				<TD noWrap width="10%" height="14px" align="center" rowspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">店舗コード</FONT>
				</TD>
				<TD noWrap width="28%" height="14px" align="center" rowspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">店舗名称</FONT>
				</TD>
				<TD noWrap width="8%" height="14px" align="center" rowspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">新単価<br>開始日</FONT>
				</TD>
				<TD noWrap width="8%" height="14px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">本部単価</FONT>
				</TD>
				<TD noWrap width="8%" height="14px" align="center" rowspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">本部変更後<br>単価</FONT>
				</TD>
				<TD noWrap width="8%" height="14px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">店舗単価</FONT>
				</TD>
				<TD noWrap width="8%" height="14px" align="center" rowspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">店舗変更後<br>単価</FONT>
				</TD>
			</TR>
			<TR>
				<TD noWrap width="8%" height="14px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">本部新単価</FONT>
				</TD>
				<TD noWrap width="8%" height="14px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<FONT color="white">店舗新単価</FONT>
				</TD>
			</TR>			
		<!--明細を表示する-->
			<%  For apintI = 0 To agTenpoCnt-1 
				'単価アンマッチ時のbgcolor変更
				if agTenpoTblData(7,apintI) = "UNMATCH" then
					apstrColor = MASTER_TABLE_SUBFIELD
				else
					apstrColor = MASTER_TABLE_FIELD
				end if
				
				if ubound(agTenpoTblData,2)=0 then
					xIndex=""
				else
					xIndex="[" & apintI & "]"
				end if
			%>
			<TR style="height:14px" bgcolor="<% = apstrColor %>">
				<!--店舗CD-->
				<TD noWrap width="10%" align="center" rowspan="2" >
					<% =agTenpoTblData(0, apintI) %>
				</TD>
				<!--店舗名称-->
				<TD noWrap width="28%" align="center" rowspan="2" >
					<% =agTenpoTblData(1, apintI) %>
				</TD>
				<!--新単価開始日-->
				<TD noWrap width="8%" align="center" rowspan="2" >
					<% =agTenpoTblData(2, apintI) %>
				</TD>
				<!--本部単価-->
				<TD noWrap width="8%" align="center" >
					<% =agTenpoTblData(3, apintI) %>
				</TD>
				<!--本部変更後単価-->
				<TD noWrap width="8%" align="center" rowspan="2" >
					<input name="txtHonbuTanKa" maxlength="10" value="" style="width: 100%;height: 20px;text-align:right" 
					onchange="if (((document.frmTenpoMeisai.txtTenpoTanKa<%=xIndex%>.value==0||document.frmTenpoMeisai.txtTenpoTanKa<%=xIndex%>.value=='')==true))
					{document.frmTenpoMeisai.txtTenpoTanKa<%=xIndex%>.value=this.value;}" onfocus="this.focus();">
				</TD>
				<!--店舗単価-->
				<TD noWrap width="8%" align="center" >
					<% =agTenpoTblData(5, apintI) %>
				</TD>
				<!--店舗変更後単価-->
				<TD noWrap width="8%" align="center" rowspan="2" >
					<input name="txtTenpoTanKa" maxlength="10" value="" style="width: 100%;height: 20px;text-align:right" onfocus="this.focus();">
				</TD>
			</TR>
			<TR style="height:14px" bgcolor="<% = apstrColor %>">
				<!--本部新単価-->
				<TD noWrap width="8%" align="center" >
					<INPUT type="hidden" name="hidHonbuTanKa" value="<% =agTenpoTblData(4, apintI) %>">
				</TD>
				<!--店舗新単価-->
				<TD noWrap width="8%" align="center" >
					<INPUT type="hidden" name="hidTenpoTanKa" value="<% =agTenpoTblData(6, apintI) %>">
				</TD>
			</TR>
			<% Next 
				agintDispCnt = apintI
			%>
		</TABLE>
		</div>
		<div>
		<!--ボタンの表示-->
		<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
		<tr align="center">
			<td>
				<input type="button" name="btnUpdate" id="btnUpdate" style="HEIGHT: 25px; WIDTH: 110px" 
				 value="更新" onclick="afChkTenpoData();
				">
			</td>
			<td>
				<input type="button" name="reset1" id="reset1" style="HEIGHT: 25px; WIDTH: 110px"
				 value="入力リセット" onclick="<!--入力リセット処理-->;">
			</td>
			<td>
				<input type="button" name="close1" id="close1" style="HEIGHT: 25px; WIDTH: 110px"
				 value="閉じる" onclick="top.window.close();">
			</td>
		</tr>
		</table>
		</div>
	</center>
	
	<input type="hidden" name="hidDispCnt" value="<%= agintDispCnt %>">
	<input type="hidden" name="hidSoubahin" value="<% =agSoubahin %>">
	<input type="hidden" name="hidTankaFromUpDate" value="<% =agTankaFromUpDate %>">
	<input type="hidden" name="hidFromNen" value="<%=DatePart("yyyy",now)%>">
	<input type="hidden" name="hidFromTuki" value="<%=right("00" & DatePart("m",now),2)%>">
	<input type="hidden" name="hidFromHi" value="<%=right("00" & DatePart("d",now),2)%>">
	<input type="hidden" name="hidToNen" value="<%=Request("hidTankaFromNen")%>">
	<input type="hidden" name="hidToTuki" value="<%=right("00" & Request("hidTankaFromTuki"),2)%>">
	<input type="hidden" name="hidToHi" value="<%=right("00" & Request("hidTankaFromHi"),2)%>">
	<input type="hidden" name="hidKousin" value = "0">
	<input type="hidden" name="hidSyokuzaiId" value="<%= agSyokuzaiId %>">
	<input type="hidden" name="hidTankaFromNen" value="<%= Request("hidTankaFromNen") %>">
	<input type="hidden" name="hidTankaFromTuki" value="<%= Request("hidTankaFromTuki") %>">
	<input type="hidden" name="hidTankaFromHi" value="<%= Request("hidTankaFromHi") %>">
	
	</form>
</body>
</html>
<%
end Sub
%>
<%
Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2023/05/31 Ver 001 版数を001とする  by 山下
'************************************************************************

	'HTML作成
	%>
	<BODY onload="CommandRedrawNone();">
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red" size="4">
				<strong>検索データはありませんでした
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</CENTER>
	</BODY>
	</HTML>
<%
end sub
%>
<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/26 Ver 001 版数を001とする  by 白石
'************************************************************************

	'HTML作成
	%>
	<BODY onload="CommandRedrawNone();">
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red" size="4">
				<strong>データベースエラー<br>管理者にお問い合わせください
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</CENTER>
	</BODY>
	</HTML>
<%
end sub
%>

<%
Sub asTenpoUpData()
'************************************************************************
'*  関数名　　: sub asTenpoUpData() 
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/26 Ver 001 版数を001とする  by 山下
'************************************************************************

	Dim Idx
	Dim apstrTemp	'業者新単価開始日格納用
	Dim apintAutoApproveKubun   '自動承認区分
	Dim agintMode
	Dim apintShoninKubun        '承認区分
	Dim apblnAutoApproveFlg     '自動承認ﾌﾗｸﾞ
	Dim apblnSoubahinFlg        '相場品ﾌﾗｸﾞ
	Dim apblnShoninTsuchiFlg    '相場品の売価変更通知ﾌﾗｸﾞ
	
	'データベース接続
	call cfConnectDatabase
	
	'▼▼トランザクションの開始▼▼
    objConn.begintrans
    for Idx=1 to cInt(agintDispCnt)
    
    	xStr ="select 業者新単価開始日 from M_業者企業食材" 
		xStr = xStr & " where 食材ID = " & Request("hidSyokuzaiId")
		xStr = xStr & " AND 店舗CD = " & agTenpoTblData(0, Idx)
		
		agintResultFlg = cfGetSearchData(xStr,apstrTemp,false)
		
		if objRS.EOF then
			if agintResultFlg = SQL_DATA_NONE then
				'データがすでに削除されている時の処理
%>
				<body onload="CommandRedrawNone();">
					<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
					<tr align="center">
						<td NOWRAP align="center">
						<center><font color="red" size="4"><strong>業者コード「<% = Session("wk_ComCD") %>」・業者食材コード「<% = Request("hidSyokuzaiId") %>」・<br>
							企業コード「<% = agKigyoCd %>」は、他のユーザにより<br>
							データが削除されています</strong></font></center></td></tr>
					</table>
				</body>
				</html>
<%				call cfCloseDatabase
				exit Sub
			else
				
				'ﾃﾞｰﾀがあったときのみ更新
				if agintResultFlg = SQL_SUCCESS then
					
					'自動承認区分の取得
	                If Not afGetAutoApproveKubun(agKigyoCd,apintAutoApproveKubun) Then
	                    agintMode = 99
						objConn.rollbacktrans	'ロールバック
						exit for
	                End If
					
					'食材の承認区分の取得
	                If Not afGetShokuzaiShoninKubun(Request("hidSyokuzaiId"),apintShoninKubun) Then
	                    agintMode = 99
						objConn.rollbacktrans	'ロールバック
						exit for
	                End If
	                
	                '自動承認ﾌﾗｸﾞの設定
	                apblnAutoApproveFlg = False
	                Select Case apintAutoApproveKubun
	                Case P_CON_AUTOAPPROVE_KUBUN_BOTH
	                    apblnAutoApproveFlg = True
	                Case P_CON_AUTOAPPROVE_KUBUN_SHINKI_ONLY
	                    If apintShoninKubun = P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI Then
	                        apblnAutoApproveFlg = True
	                    End If
	                Case P_CON_AUTOAPPROVE_KUBUN_KOUSHIN_ONLY
	                    If apintShoninKubun > P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI Then
	                        apblnAutoApproveFlg = True
	                    End If
	                End Select
	                
	                '対象の食材が相場品かどうかの取得
	                If Not afGetShokuzaiSoubahinKubun(Request("hidSyokuzaiId"), apintShoninKubun, apblnSoubahinFlg) Then
	                    agintMode = 99
						objConn.rollbacktrans	'ロールバック
						exit for
	                End If
	                
	                If apblnSoubahinFlg Then
	                    '食材登録ルールの相場品の売価変更通知設定の取得
	                    If Not afGetRegistRule_HenkouTsuchi(agKigyoCd,apblnShoninTsuchiFlg) Then
	                        agintMode = 99
						    objConn.rollbacktrans	'ロールバック
						    exit for
						End If
					Else
	 					 apblnShoninTsuchiFlg = True
					End If 
					
					
					'データ更新
					xStr = " UPDATE M_業者企業食材_店舗毎 SET" 
					xStr = xStr & " M_業者企業食材_店舗毎.業者新単価開始日='" & agKigyoCd & "'"		'新単価開始日
					
					
					
					xStr = xStr & " FROM M_業者企業食材_店舗毎 left join VM_企業食材一覧 on "
					xStr = xStr & " M_業者企業食材.食材ID = VM_企業食材一覧.食材ID "
					xStr = xStr & " where M_業者企業食材.食材ID = " & Request("hidSyokuzaiId")
					
					objConn.execute xStr,aglngRecCnt
					
					
					
					
				end if
			end if
		end if
    Next
    objConn.committrans
    '▲▲トランザクションの終了▲▲
    
    'データベース接続解除
	call cfCloseDatabase

End Sub
%>

<%
Function afGetAutoApproveKubun(ByVal vlngKigyoCd, ByRef rintAutoApproveKubun)
'************************************************************************
'*  関数名      : Function afGetAutoApproveKubun
'*  機能概要    : M_企業仕入先の自動承認区分の取得
'*  引数        : ByVal vlngKigyoCd          : 企業CD
'*              : ByRef rintAutoApproveKubun : 自動承認区分
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        : 
'*  更新履歴    : Rev 14.2.25  M_業者企業食材_承認履歴更新処理追加 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTemp
	
	afGetAutoApproveKubun = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [食材自動承認区分]"
	xSql = xSql & " FROM [M_企業仕入先]"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [仕入先CD] = ?"
	Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)	'仕入先CD:Numeric(8, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, rintAutoApproveKubun, "afGetAutoApproveKubun(meisai.asp)", SESSION("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
	    Set xParameterList = Nothing
	    Exit Function
	Case SQL_DATA_NONE
	    rintAutoApproveKubun = P_CON_AUTOAPPROVE_KUBUN_NONE
	Case SQL_SUCCESS
	    rintAutoApproveKubun = cfTryCInt(rintAutoApproveKubun,0)
	End Select 
	
	afGetAutoApproveKubun = True
	
	Set xParameterList = Nothing
    
End Function
%>

<%
Function afGetShokuzaiShoninKubun(ByVal vlngShokuzaiId, ByRef rintShoninKubun)
'************************************************************************
'*  関数名      : Function afGetShokuzaiShoninKubun
'*  機能概要    : 食材の承認区分の取得
'*  引数        : ByVal vlngShokuzaiId  : 食材ID
'*              : ByRef rintShoninKubun : 承認区分
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.2.25  M_業者企業食材_承認履歴更新処理追加 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTemp
	
	afGetShokuzaiShoninKubun = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " CASE WHEN 承認履歴.[ステータス] IS NULL "
	xSql = xSql & "   THEN ( CASE WHEN [M_業者企業食材].[企業反映日付] IS NULL "
    xSql = xSql & "			THEN 0 "
    xSql = xSql & "	        WHEN [M_業者企業食材].[企業反映日付] < ISNULL([M_業者企業食材].[修正日付],[M_業者企業食材].[登録日付]) "
    xSql = xSql & "			THEN 1 "
    xSql = xSql & "			ELSE 2 "
    xSql = xSql & "			END) "
	xSql = xSql & "	ELSE 承認履歴.[ステータス] "
    xSql = xSql & "	END AS 承認区分 "
    xSql = xSql & " FROM [M_業者企業食材] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN ("
	xSql = xSql & " SELECT * FROM M_業者企業食材_承認履歴 "
    xSql = xSql & " WHERE NOT EXISTS ( "
    xSql = xSql & " 	SELECT * FROM M_業者企業食材_承認履歴 TMP "
    xSql = xSql & " 	WHERE TMP.食材ID = M_業者企業食材_承認履歴.食材ID "
    xSql = xSql & " 	AND TMP.更新日時 > M_業者企業食材_承認履歴.更新日時  "
    xSql = xSql & " ) "
	xSql = xSql & " ) AS 承認履歴"
	xSql = xSql & " ON 承認履歴.[食材ID] = [M_業者企業食材].[食材ID]"
	
	xSql = xSql & " WHERE [M_業者企業食材].[食材ID] = ?"
	Call xParameterList.AddNumeric(vlngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetShokuzaiShoninKubun(meisai.asp)", SESSION("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	    Set xParameterList = Nothing
		Exit Function
	Case Else
	    rintShoninKubun = CInt(xTemp) 
	End Select
	
	Set xParameterList = Nothing
	
	afGetShokuzaiShoninKubun = True
	
End Function
%>

<%
Function afGetShokuzaiSoubahinKubun(ByVal vlngShokuzaiId, ByVal vintShoninKubun, ByRef rblnSoubahinFlg)
'************************************************************************
'*  関数名      : Function afGetShokuzaiSoubahinKubun
'*  機能概要    : 対象の食材が相場品かどうかの取得
'*  引数        : ByVal vlngShokuzaiId  : 食材ID
'*              : ByVal vintShoninKubun : 承認区分
'*              : ByRef rblnSoubahinFlg : 相場品ﾌﾗｸﾞ
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.2.25  M_業者企業食材_承認履歴更新処理追加 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTemp
	
	afGetShokuzaiSoubahinKubun = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " CASE WHEN VM_企業食材一覧.使用区分 = 1"
	xSql = xSql & " AND (M_業者企業食材.相場品区分 = M_業者企業食材.業者相場品区分 AND M_業者企業食材.相場品区分 = 2) "
	xSql = xSql & " THEN 1 "
	xSql = xSql & " ELSE 0 END AS 相場品ﾌﾗｸﾞ "
	xSql = xSql & " FROM M_業者企業食材 "
	xSql = xSql & " LEFT JOIN VM_企業食材一覧 "
	xSql = xSql & " ON M_業者企業食材.食材ID = VM_企業食材一覧.食材ID "
	xSql = xSql & " WHERE M_業者企業食材.食材ID = ? "
	Call xParameterList.AddNumeric(vlngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetShokuzaiSoubahinKubun(meisai.asp)", SESSION("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	    Set xParameterList = Nothing
		Exit Function
	Case Else
	    If vintShoninKubun = P_CON_SHONIN_KUBUN_APPROVED Then
	        rblnSoubahinFlg = (CInt(xTemp) = 1) 
	    Else
	        rblnSoubahinFlg = False
	    End If
	End Select
	
	Set xParameterList = Nothing
	
	afGetShokuzaiSoubahinKubun = True
	

End Function
%>

<%
Function afGetRegistRule_HenkouTsuchi(ByVal vlngKigyoCd, ByRef rblnShoninTsuchiFlg)
'************************************************************************
'*  関数名      : Function afGetRegistRule
'*  機能概要    : 食材登録ルールマスタデータの取得処理
'*  引数        : ByVal vlngKigyoCd : 企業CD(IN)
'*              : ByRef rblnShoninTsuchiFlg：相場品の売価変更通知 (OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.25  M_業者企業食材_承認履歴更新処理追加 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetRegistRule_HenkouTsuchi = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [相場品の売価変更承認通知]"
	xSql = xSql & " FROM [M_食材登録ﾙｰﾙ] WITH(NOLOCK)"
	
	xSql = xSql & " WHERE [M_食材登録ﾙｰﾙ].[仕入先CD] in (0, ?) "
	    Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)		'仕入先CD:Numeric(8, 0)
	xSql = xSql & " AND [M_食材登録ﾙｰﾙ].[企業CD] = ? "
	    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)		        '企業CD:Numeric(8, 0)
	xSql = xSql & " ORDER BY [仕入先CD] DESC"
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetRegistRule_HenkouTsuchi(meisai.asp)", SESSION("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		rblnShoninTsuchiFlg = False
	Case Else
		'SQL_SUCCESS
		rblnShoninTsuchiFlg = (CInt(xTempTbl(0,0)) = 2)
	End Select
	
	Set xParameterList = Nothing
	
	afGetRegistRule_HenkouTsuchi = True
	
End Function
%>
