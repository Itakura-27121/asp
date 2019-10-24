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
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾀﾞｳﾝﾛｰドﾃｰﾌﾞﾙのリストを作成
'*  備考　　　　　:
'*  更新履歴　　　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'*				  : Rev 12.12.13 ﾗｼﾞｵﾎﾞﾀﾝの選択をﾗﾍﾞﾙ押下でできるよう修正 by 高木
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

//-->
</script>

<%
	Dim aglngKigyoCd			'ﾛｸﾞｲﾝ企業CD
	Dim agintComType			'利用区分(0:共通,1:管理者,2:業者,3:企業本部,4:店舗,5:SVR(ﾛｸﾞｲﾝ情報))
	Dim agDLDataTotal			'ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ総数
	Dim agDLTblData()			'ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ(配列)
	Dim agDLPatternDataTotal	'ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝ総数
	Dim agDLPatternTblData()	'ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝ(配列)
	Dim agstrSysDate			'ｼｽﾃﾑ日付
	Dim agintPhase				'ﾌｪｲｽﾞ(0:表示処理,1:削除処理)
	Dim agDataNasiFlg			'ﾃﾞｰﾀ有無(0:有,1:無)
	Dim agintError

	Const CON_SUBKBN =1			'ｻﾌﾞ区分(売上=1)

	'メイン
	call asMain

	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	'ログイン情報から変数に格納
	aglngKigyoCd   = Session("wk_ComCD")
	agintComType   = Session("wk_ComType")

	'システム日付取得
	agstrSysDate=cfSetDatetime
	
	agintPhase=request("hidPhase")

	'データベース接続
	if not(cfConnectDatabase) then
		exit sub
	end if
	
	if agintPhase=0 then
		'ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ取得
		if not (afDLGetData()) then 
			exit sub
		end if
		'ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝﾃﾞｰﾀ取得
		if not (afDLGetPatternData()) then 
			exit sub
		end if
				
		call asMakeList()
		
		call asEditHTML()
				
	else
		'削除処理
		if not (afDelDLPattern()) then
			exit sub
		end if
				
		call asSubmit()
				
	end if
	
	call cfCloseDatabase
	
end sub
%>
<%
function afDLGetData()
'************************************************************************
'*  関数名　　: afDLGetData
'*  版数　　　: 001
'*  機能概要　: ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'************************************************************************
Dim xStr

	afDLGetData=false

	xStr = " SELECT M_DL管理.DLﾃｰﾌﾞﾙID"
	xStr = xStr & ",M_ﾃｰﾌﾞﾙ管理.正式名称"
	xStr = xStr & ",M_ﾃｰﾌﾞﾙ管理.月日区分"
	xStr = xStr & ",M_DL管理.利用区分"
	xStr = xStr & ",M_DL管理.企業CD "
	xStr = xStr & " FROM M_DL管理"
	xStr = xStr & " LEFT JOIN M_ﾃｰﾌﾞﾙ管理"
	xStr = xStr &   " ON M_DL管理.DLﾃｰﾌﾞﾙID=M_ﾃｰﾌﾞﾙ管理.DLﾃｰﾌﾞﾙID"
	xStr = xStr & " WHERE M_DL管理.ｻﾌﾞ区分=" & CON_SUBKBN
	xStr = xStr &   " AND M_DL管理.企業CD = (SELECT MAX(企業CD) FROM M_DL管理"
	xStr = xStr &                           " WHERE 企業CD IN (" & aglngKigyoCd & ",0) AND ｻﾌﾞ区分=" & CON_SUBKBN
	xStr = xStr &                             " AND M_DL管理.利用区分 IN (0," & agintComType & "))"
	xStr = xStr &   " AND M_DL管理.利用区分 IN (0," & agintComType & ")"
	xStr = xStr & " GROUP BY M_DL管理.DLﾃｰﾌﾞﾙID,M_ﾃｰﾌﾞﾙ管理.正式名称,M_ﾃｰﾌﾞﾙ管理.月日区分,M_DL管理.利用区分,M_DL管理.企業CD"
	xStr = xStr & " ORDER BY M_DL管理.DLﾃｰﾌﾞﾙID,M_DL管理.利用区分"

	select case cfMkArraySearchData(xStr,agDLDataTotal,agDLTblData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afDLGetData(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		agintError = 99
		asErrorHTML()
		call cfCloseDatabase
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 6
		asErrorHTML()
		call cfCloseDatabase
		exit function
	case SQL_SUCCESS
	end select
	
	afDLGetData=true

end function
%>
<%
function afDLGetPatternData()
'************************************************************************
'*  関数名　　: afDLGetPatternData
'*  版数　　　: 001
'*  機能概要　: ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'*  更新履歴　: 2009/07/10 Rev 9.7.10 店舗ﾛｸﾞｲﾝ時は自店舗登録分のﾊﾟﾀｰﾝのみ表示 by 大庭
'************************************************************************
Dim xStr

	afDLGetPatternData=false

	if cint(agintComType)<>4 then
		xStr = "select M_DL管理.DLﾃｰﾌﾞﾙID,ﾊﾟﾀｰﾝ名称,月日区分,M_DLﾊﾟﾀｰﾝ.利用区分,M_DLﾊﾟﾀｰﾝ.企業CD,ﾊﾟﾀｰﾝID,0,1 as 削除ﾎﾞﾀﾝﾌﾗｸﾞ "
	else
		xStr = "select M_DL管理.DLﾃｰﾌﾞﾙID,ﾊﾟﾀｰﾝ名称,月日区分,M_DLﾊﾟﾀｰﾝ.利用区分,M_DLﾊﾟﾀｰﾝ.企業CD,ﾊﾟﾀｰﾝID,M_DLﾊﾟﾀｰﾝ.店舗CD,(case when 店舗CD<>0 then 1 else 0 end)削除ﾎﾞﾀﾝﾌﾗｸﾞ "
	end if
	xStr = xStr & " FROM M_DL管理,M_ﾃｰﾌﾞﾙ管理,M_DLﾊﾟﾀｰﾝ "
	xStr = xStr & " where M_DL管理.DLﾃｰﾌﾞﾙID = M_ﾃｰﾌﾞﾙ管理.DLﾃｰﾌﾞﾙID "
	xStr = xStr & " and M_DL管理.DLﾃｰﾌﾞﾙID = M_DLﾊﾟﾀｰﾝ.DLﾃｰﾌﾞﾙID "
	xStr = xStr & " and M_DL管理.ｻﾌﾞ区分=" & CON_SUBKBN
	if cint(agintComType)<>4 then
		xStr = xStr & " and M_DL管理.利用区分 = M_DLﾊﾟﾀｰﾝ.利用区分 "
	end if
	xStr = xStr & " and M_DLﾊﾟﾀｰﾝ.企業CD=" & aglngKigyoCd 
	xStr = xStr & " and (M_DLﾊﾟﾀｰﾝ.利用区分 = 0 or M_DLﾊﾟﾀｰﾝ.利用区分 = " & agintComType & ") "
	if cint(agintComType)<>4 then
		xStr = xStr & " group by M_DL管理.DLﾃｰﾌﾞﾙID,ﾊﾟﾀｰﾝ名称,月日区分,M_DLﾊﾟﾀｰﾝ.利用区分,M_DLﾊﾟﾀｰﾝ.企業CD,ﾊﾟﾀｰﾝID "
	else
		xStr = xStr & "  and M_DLﾊﾟﾀｰﾝ.店舗CD=" & Session("wk_BrcCD")
		xStr = xStr & " group by M_DL管理.DLﾃｰﾌﾞﾙID,ﾊﾟﾀｰﾝ名称,月日区分,M_DLﾊﾟﾀｰﾝ.利用区分,M_DLﾊﾟﾀｰﾝ.企業CD,ﾊﾟﾀｰﾝID,店舗CD "
	end if
	xStr = xStr & " order by M_DL管理.DLﾃｰﾌﾞﾙID "

	select case cfMkArraySearchData(xStr,agDLPatternDataTotal,agDLPatternTblData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afDLGetPatternData(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		agintError = 99
		call asErrorHTML
		call cfCloseDatabase
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agDataNasiFlg=1
	case SQL_SUCCESS
		agDataNasiFlg=0
	end select
	
	afDLGetPatternData=true

end function
%>
<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'*			  : Rev 12.12.13 ﾗｼﾞｵﾎﾞﾀﾝの選択をﾗﾍﾞﾙ押下でできるよう修正 by 高木
'************************************************************************
Dim apblnMastBtn
Dim apblnTranBtn
Dim xPhase
Dim apintDLKensakuJoken
Dim apintKensakuJokenChecked(1)
Dim xIdx

	if agDataNasiFlg<>1 then	'パターンデータ無し=1
		if request("hidDLKensakuJoken")<>"" then
			apintDLKensakuJoken=request("hidDLKensakuJoken")
		else
			apintDLKensakuJoken=0
		end if
	else
		apintDLKensakuJoken=0
	end if

	for xIdx=0 to 1
		apintKensakuJokenChecked(xIdx) = ""
	next
	
	apintKensakuJokenChecked(apintDLKensakuJoken) = "checked"
	
'HTML作成

%>
		<body onload="afDLData(<%=apintDLKensakuJoken%>)" onunload="afjWinClose()">
			<form action="list.asp" method="post" name="frmKensaku" target="fraList">
				<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>">
					<tr bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px">
						<td NOWRAP align="center" width="50%">
							<input type="radio" name="rdoDLKensakuData" id="rdoDLKensakuData_0" value="0" <% =apintKensakuJokenChecked(0) %> onclick="hidDLKensakuJoken.value=this.value;afDLData(0);">
							<label for="rdoDLKensakuData_0">データ検索</label>
						</td>
						<td NOWRAP align="center" width="50%">
							<input type="radio" name="rdoDLKensakuData" id="rdoDLKensakuData_1" value="1" <% =apintKensakuJokenChecked(1) %> onclick="hidDLKensakuJoken.value=this.value;afDLData(1);">
							<label for="rdoDLKensakuData_1">パターン指定</label>
						</td>
						<input type="hidden" name="hidDLKensakuJoken" value="<%=request("hidDLKensakuJoken")%>">
					</tr>					
				</table>
				
				<div id="innerDLData" ></div>
				
				<input type="hidden" name="hidDLTblID" >
				<input type="hidden" name="hidPhase" value="0">
				<input type="hidden" name="hidchksu" value="0">
				<input type="hidden" name="hidRiyoKbn" value="0">
				<input type="hidden" name="hidDLKigyoCd" value="0">
				<input type="hidden" name="hidTukihiKbn">
				
				<input type="hidden" name="hidPatternID" >
			</form>
			<form action="meisai.asp" method="post" name="frmKensakuData" target="fraMeisai">
				<input type="hidden" name="hidPhase" value="0">
				<input type="hidden" name="hidDLTblID" >
				<input type="hidden" name="hidRiyoKbn" value="0">
				<input type="hidden" name="hidDLKigyoCd" value="0">
				<input type="hidden" name="hidTukihiKbn">
				<input type="hidden" name="hidDLPatternID">
				<input type="hidden" name="hidDLTenpoCd">
			</form>
		</body>
		</html>
<%
end sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'************************************************************************


Dim apstrMsg
Dim apintIdx

	select case apintMsgCd
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
%>
<body onload="frmCommand.submit();">
	<table width="100%" height="100%">
	<form action="command.asp?hidCommandPhase=0" method="post" name="frmCommand" target="fraCommand"></form>
	<tr><td align="center" valign="center">
		<strong><font color="red"><%=apstrMsg%></font></strong>
	</td></tr></table>
</body>
</html>
<%
	
end sub
Sub asMakeList()
'************************************************************************
'*  関数名    : Sub asMakeList() 
'*  版数      : 001
'*  機能概要  : 日付HTML作成
'*  引数      : 無し
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴  : 2007/10/10 Rev 7.10.10 新規作成  by 田村
'************************************************************************

%>
<script Language="JavaScript">
<!--

function afDLData(xValue)
{
var xHTML
<% Dim xIdx	%>
var xjPkoumokusu=""

								
	switch(xValue){
		case 0:
			xHTML = "<table WIDTH=240px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=1 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>";
			xHTML=xHTML+ "<tr height=23px><td width=236px colspan=2 bgcolor=<%=MASTER_TABLE_TITLE%>><font color=white>ダウンロードデータ</font></td></tr>"
			<% for xIdx=0 to agDLDataTotal-1	%>
				<% if xIdx=0 then	%>
					xHTML=xHTML+ "<tr height=23px><td nowrap bgcolor='<% = MASTER_TABLE_FIELD %>'>"				
					xHTML=xHTML+ "<a href='javascript:afDataSet(<%=agDLTblData(0,xIdx)%>,<%=agDLTblData(2,xIdx)%>,<%=agDLTblData(3,xIdx)%>,<%=agDLTblData(4,xIdx)%>,0);'>"
					xHTML=xHTML+ "<%=agDLTblData(1,xIdx)%>"
					xHTML=xHTML+ "</a></td></tr>"
				<% else	%>
					<% if cint(agDLTblData(0,xIdx -1))=cint(agDLTblData(0,xIdx)) then	%>					
						<% if cint(agDLTblData(3,xIdx -1))=cint(agDLTblData(3,xIdx)) then	%>						
						<% else	%>
							xHTML=xHTML+ "<tr height=23px><td nowrap bgcolor='<% = MASTER_TABLE_FIELD %>'>"				
							xHTML=xHTML+ "<a href='javascript:afDataSet(<%=agDLTblData(0,xIdx)%>,<%=agDLTblData(2,xIdx)%>,<%=agDLTblData(3,xIdx)%>,<%=agDLTblData(4,xIdx)%>,0);'>"
							xHTML=xHTML+ "<%=agDLTblData(1,xIdx)%>"
							xHTML=xHTML+ "</a></td></tr>"
						<% end if	%>
					<% else	%>
						xHTML=xHTML+ "<tr height=23px><td nowrap bgcolor='<% = MASTER_TABLE_FIELD %>'>"				
						xHTML=xHTML+ "<a href='javascript:afDataSet(<%=agDLTblData(0,xIdx)%>,<%=agDLTblData(2,xIdx)%>,<%=agDLTblData(3,xIdx)%>,<%=agDLTblData(4,xIdx)%>,0);'>"
						xHTML=xHTML+ "<%=agDLTblData(1,xIdx)%>"
						xHTML=xHTML+ "</a></td></tr>"
					<% end if	%>
				<% end if	%>
			<% next	%>
			xHTML=xHTML+ "</table>"
			frmKensaku.hidPhase.value=1
			frmKensakuData.hidPhase.value=0
			break;
		case 1:
		<% if agDataNasiFlg<>1 then	%>
			xHTML = "<table nowrap WIDTH=240px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=1 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>";
			xHTML=xHTML+ "<tr height=23px><td nowrap width=196px bgcolor=<%=MASTER_TABLE_TITLE%>><font color=white>ダウンロードパターン</font></td>"
			xHTML=xHTML+ "<td nowrap width=40px align=center bgcolor=<%=MASTER_TABLE_TITLE%>><font color=white>削除</font></td></tr>"
			<% for xIdx=0 to agDLPatternDataTotal-1	%>
				xHTML=xHTML+ "<tr height=23px><td nowrap width=196px bgcolor='<% = MASTER_TABLE_FIELD %>'>"
				xHTML=xHTML+ "<a href='javascript:afDataSet(<%=agDLPatternTblData(0,xIdx)%>,<%=agDLPatternTblData(2,xIdx)%>,<%=agDLPatternTblData(3,xIdx)%>,<%=agDLPatternTblData(4,xIdx)%>,<%=agDLPatternTblData(5,xIdx)%>,<%=agDLPatternTblData(6,xIdx)%>);'>"
				xHTML=xHTML+ "<%=agDLPatternTblData(1,xIdx)%>"
				xHTML=xHTML+ "</a></td>"
				xHTML=xHTML+ "<td nowrap align=center bgcolor='<% = MASTER_TABLE_FIELD %>'>"
				<% if cint(agintComType)<>4 then	%>
					xHTML=xHTML+ "<input type=checkbox value=0 name=chkDelFlg<%=xIdx%> style='height:15px;' onclick='afSetChksu(<%=xIdx%>);' >"
				<% else	%>
					<% if cint(agDLPatternTblData(7,xIdx))<>0 then	%>
						xHTML=xHTML+ "<input type=checkbox value=0 name=chkDelFlg<%=xIdx%> style='height:15px;' onclick='afSetChksu(<%=xIdx%>);' >"
					<% else	%>
						xHTML=xHTML+ " &nbsp; "
					<% end if	%>
				<% end if	%>
				xHTML=xHTML+ "</td></tr>"
				xHTML=xHTML+ "<input type=hidden name=hidSyokiDLTblID value=<%=agDLPatternTblData(0,xIdx)%>>"
				xHTML=xHTML+ "<input type=hidden name=hidSyokiPatternID value=<%=agDLPatternTblData(5,xIdx)%>>"
			<% next	%>
			xHTML=xHTML+ "<table align=center border=0 cellpadding=0 cellspacing=2 width=100%>"
			xHTML=xHTML+ "<tr><td nowrap valign=bottom align=right>"
			xHTML=xHTML+ "<input type=button value=削除 name=btnDelete style='HEIGHT: 25px; WIDTH: 80px' disabled onclick='if(askDel()){afDelHoukouSet(<%=agDLPatternDataTotal%>);}'>"
			xHTML=xHTML+ "</td></tr>"
			xHTML=xHTML+ "</table>"
		<% else	%>
			xHTML = "<table WIDTH=240px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=1 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>";
			xHTML=xHTML+ "<tr height=23px><td width=196px bgcolor=<%=MASTER_TABLE_TITLE%>><font color=white>ダウンロードパターン</font></td>"
			xHTML=xHTML+ "<td width=40px align=center bgcolor=<%=MASTER_TABLE_TITLE%>><font color=white>削除</font></td></tr>"
			xHTML=xHTML+ "</table>"
		<% end if	%>
		frmKensaku.hidPhase.value=0
		frmKensakuData.hidPhase.value=2
			break;
	}
	
	innerDLData.innerHTML=xHTML;
}

function afSetChksu(xBasyo){
	var jIchksu=""
	jIchksu=frmKensaku.hidchksu.value
	if (frmKensaku.elements["chkDelFlg"+xBasyo].checked==true){
		jIchksu=eval(jIchksu) +1
	}else{
		jIchksu=eval(jIchksu) -1
	}
	frmKensaku.hidchksu.value=jIchksu
	if (eval(jIchksu)==0){
		frmKensaku.btnDelete.disabled=true
	}else{
		frmKensaku.btnDelete.disabled=false
	}
}
//削除確認
function askDel(){
	if (confirm("削除しますか？")==false)return false;
	return true;
}
//削除ﾌｪｰｽﾞｾｯﾄ
function afDelHoukouSet(apKoumokuSousu){
	var xjIdx
	var apDelDLTblID=""
	var apDelPatternID=""
	
	if(apKoumokuSousu>1){
		for (xjIdx=0;xjIdx<apKoumokuSousu;xjIdx++){
			if(frmKensaku.elements["chkDelFlg"+xjIdx]!=undefined){
				if(frmKensaku.elements["chkDelFlg"+xjIdx].checked==true){
					apDelDLTblID = apDelDLTblID + "," + frmKensaku.hidSyokiDLTblID[xjIdx].value
					apDelPatternID = apDelPatternID + "," + frmKensaku.hidSyokiPatternID[xjIdx].value
				}
			}
		}
	frmKensaku.hidDLTblID.value=apDelDLTblID.substr(1);
	frmKensaku.hidPatternID.value=apDelPatternID.substr(1);	
	}else{
		frmKensaku.hidDLTblID.value=frmKensaku.hidSyokiDLTblID.value
		frmKensaku.hidPatternID.value=frmKensaku.hidSyokiPatternID.value		
	}
	
	frmKensaku.hidPhase.value=1;
	frmKensaku.action='kensaku.asp'
	frmKensaku.target='fraKensaku'
	frmKensaku.submit();
	
	if (parent.fraMeisai.frmMeisai!=undefined){
		parent.fraMeisai.frmMeisai.action='../null.asp'
		parent.fraMeisai.frmMeisai.target='_self'
		parent.fraMeisai.frmMeisai.submit();
	}
}

function afDataSet(apDLTblID,apTukihiKbn,apRiyoKbn,apDLKigyoCd,apDLPatternID,apTenpoCd){
	if(parent.fraSearch.frmSearch.hidKikanFlg.value!=apTukihiKbn){
		parent.fraSearch.afInnerHTML(apTukihiKbn)
		parent.fraSearch.frmSearch.hidKikanFlg.value=apTukihiKbn
	}
	frmKensakuData.hidDLTblID.value=apDLTblID
	frmKensakuData.hidRiyoKbn.value=apRiyoKbn
	frmKensakuData.hidDLKigyoCd.value=apDLKigyoCd
	frmKensakuData.hidTukihiKbn.value=apTukihiKbn
	frmKensakuData.hidDLPatternID.value=apDLPatternID
	frmKensakuData.hidDLTenpoCd.value=apTenpoCd
	frmKensakuData.submit();
	
	if (frmKensaku.hidDLKensakuJoken.value!=1){
		frmKensaku.hidDLTblID.value=apDLTblID
		frmKensaku.hidRiyoKbn.value=apRiyoKbn
		frmKensaku.hidDLKigyoCd.value=apDLKigyoCd
		frmKensaku.hidTukihiKbn.value=apTukihiKbn
		frmKensaku.action="list.asp"
		frmKensaku.submit();
	}else{
		frmKensaku.action="../null.asp"
		frmKensaku.submit();
	}

}

	
//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}	
//-->
</script>
<%
end sub
%>
<%
function afDelDLPattern()
'************************************************************************
'*  関数名    : function afDelDLPattern() 
'*  版数      : 001
'*  機能概要  : ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝ項目削除
'*  引数      : 無し
'*  戻り値    : 無し
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'************************************************************************
Dim xStr
Dim xCnt
Dim apDLTblID
Dim apDelPatternID

on error resume next

	afDelDLPattern=false
	
	
	apDLTblID = request("hidDLTblID")
	apDelPatternID = request("hidPatternID")
	
	objConn.BeginTrans
	

	xStr = "delete from M_DLﾊﾟﾀｰﾝ where 企業CD=" & aglngKigyoCd & " and ﾊﾟﾀｰﾝID in (" & apDelPatternID & ")"
	
	objConn.execute xStr,xCnt
						
	if err<>0 then
		Call csOutputLogTxt(Err.Number,"asDelDLPattern(kensaku.asp):" & Err.Description & "【SQL】" & xStr, "Error", Session("PROCID"))
		call asDisplayMsg(99)
		objConn.RollbackTrans
		call cfCloseDatabase
		exit function
	end if	

	xStr = "delete from M_DLﾊﾟﾀｰﾝ詳細 where ﾊﾟﾀｰﾝID in (" & apDelPatternID & ")"
	
	objConn.execute xStr,xCnt
						
	if err<>0 then
		Call csOutputLogTxt(Err.Number,"asDelDLPattern(kensaku.asp):" & Err.Description & "【SQL】" & xStr, "Error", Session("PROCID"))
		call asDisplayMsg(99)
		objConn.RollbackTrans
		call cfCloseDatabase
		exit function
	end if	

	objConn.CommitTrans

	afDelDLPattern=true

end function
%>

<%
sub asSubmit()
'************************************************************************
'*  関数名    : sub asSubmit() 
'*  版数      : 001
'*  機能概要  : ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝ項目削除
'*  引数      : 無し
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'************************************************************************

%>

<body>
	<form action="kensaku.asp" method="post" name="frmKensaku" target="fraKensaku">
		<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>">
		</table>
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidDLKensakuJoken" value="<%=request("hidDLKensakuJoken")%>">
	</form>
	<form action="../null.asp" method="post" name="frmList" target="fraList">
	</form>
</body>
</html>


<script Language="JavaScript">
<!--
	frmList.submit();
	frmKensaku.submit();

//-->
</script>
<%
end sub
%>
<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>
