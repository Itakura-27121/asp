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
				<% Call afTenpoUpData %>
			}
		}
		else{
			alert("変更後単価が設定されていません");
		}
	}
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
	
	apstrTo = document.frmTenpoMeisai.hidToNen.value + document.frmTenpoMeisai.hidToTuki.value + document.frmTenpoMeisai.hidToHi.value;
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

	
	'フィールド項目セット
	agSyokuzaiId = Request("hidSyokuzaiId")
	agTankaFromUpDate = Request("hidTankaFromNen") & "/" & right("00" & Request("hidTankaFromTuki"),2) & "/" & right("00" & Request("hidTankaFromHi"),2)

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
				 value="更新" onclick="afChkTenpoData();">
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
Sub afTenpoUpData()
'************************************************************************
'*  関数名　　: sub asTenpoUpData() 
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/26 Ver 001 版数を001とする  by 山下
'************************************************************************

	
	'データベース接続
	call cfConnectDatabase
	
	'▼▼トランザクションの開始▼▼
    objConn.begintrans
    %>
    confirm("新単価開始日『』で更新後、改頁します。" + "\r" + "よろしいですか？");
    <%
    objConn.committrans
    '▲▲トランザクションの終了▲▲
    
    'データベース接続解除
	call cfCloseDatabase


End Sub
%>
