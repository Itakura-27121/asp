<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="log.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴      : 2007/12/10 Rev 7.12.10 新規作成 by 山村
'*			      : Rev 12.12.10 ﾀﾞｳﾝﾛｰﾄﾞ項目(画面右下)表示時にﾊﾟﾀｰﾝ削除できないﾊﾞｸﾞ修正 by 高木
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
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

function ajChangePage(){
	frmKensaku.target="_self";
	frmKensaku.action="kensaku.asp"
	frmKensaku.submit();
}

function ajSetDL(vjId,vjKigyo,vjKbn,vjSearchKbn,vjPattern){

	if (vjPattern!=0){
		frmKensaku.target="fraMeisai";
		frmKensaku.action="meisai.asp";
		parent.fraList.location.href = "../null.asp";}
	else{
		frmKensaku.target="fraList";
		frmKensaku.action="list.asp";
		parent.fraMeisai.location.href = "../null.asp";}

//	parent.fraSearch.frmSearch.hidKikanFlg.value=vjSearchKbn;
	parent.fraSearch.ajSetHTML(vjSearchKbn);
	frmKensaku.hidDLTblID.value=vjId;
	frmKensaku.hidRiyoKbn.value=vjKbn;
	frmKensaku.hidDLKigyoCd.value=vjKigyo;
	frmKensaku.hidPatternID.value=vjPattern;
	frmKensaku.submit();
}

function ajDelChk(){
var jIdx;	
var jFlg=false;

	if (frmKensaku.chkDel.length>0){
		for (jIdx=0;jIdx<frmKensaku.chkDel.length;jIdx++){
			if(frmKensaku.chkDel[jIdx].checked){
				jFlg=true;
				break;}
		}
	}else{
		if(frmKensaku.chkDel.checked){
			jFlg=true;}		
	}
	if (jFlg==false){
		frmKensaku.btnDel.disabled=true;
	}else{
		frmKensaku.btnDel.disabled=false;
	}
}

function ajDel(){
	frmKensaku.target="_self";
	frmKensaku.action="kensaku.asp";
	frmKensaku.hidPhase.value=1;
	frmKensaku.submit();
}
//-->
</script>

<%
	Dim apintDispPhase
	
	Dim aplngKigyoCd		'ﾛｸﾞｲﾝ企業CD
	Dim apintTenpoCd		'ﾛｸﾞｲﾝ店舗CD
	Dim apintKengen			'権限
	
	Dim agintComType			'利用区分(0:共通,1:管理者,2:業者,3:企業本部,4:店舗,5:SVR(ﾛｸﾞｲﾝ情報))
	Dim apintDLTblCnt		'ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ総数
	Dim apstrDLTblData()			'ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ(配列)

	Dim agstrSysDate			'ｼｽﾃﾑ日付
	Dim agintPhase				'ﾌｪｲｽﾞ(0:表示処理,1:削除処理)
	Dim agDataNasiFlg			'ﾃﾞｰﾀ有無(0:有,1:無)
	Dim agintError

Const COL_TBLID = 0
Const COL_TBLNAME = 1
Const COL_SEARCHKBN = 2
Const COL_RIYOKBN = 3
Const COL_KIGYO = 4
Const COL_PATTERN = 5
Const COL_DELFLG = 6

Const CON_PATTERN_PHASE = 1
Const CON_SUBKBN = 3

	'メイン
	call asMain
	call cfCloseDatabase	'DB接続解除
	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	'ログイン情報から変数に格納
	aplngKigyoCd   = Session("wk_ComCD")
	apintTenpoCd   = Session("Wk_BrcCd")
	agintComType   = Session("wk_ComType")
	
	'システム日付取得
	agstrSysDate=cfSetDatetime
	
	agintPhase=request("hidPhase")
	apintDispPhase=Request("rdoDLKensakuData")
	if apintDispPhase="" then
		apintDispPhase="0"
	end if

	'データベース接続
	if not(cfConnectDatabase) then
		exit sub
	end if

	if Session("ComType")<>"1" then
		'権限取得
		if not (afGetUser()) then exit sub
	
		if cint(apintKengen)<>1 then
			'一般ﾕｰｻﾞはﾊﾟﾀｰﾝ指定のみ
			apintDispPhase="1"
		end if
	else
		apintKengen=1
	end if
	
	if agintPhase=0 then
		if apintDispPhase="0" then
			'ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ取得
			if not (afDLGetData()) then exit sub
		else
			'ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝﾃﾞｰﾀ取得
			if not (afDLGetPatternData()) then exit sub
		end if
						
		call asEditHTML()				
	else
		'削除処理
		if not (afDelDLPattern()) then exit sub
		'ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝﾃﾞｰﾀ取得
		if not (afDLGetPatternData()) then exit sub
				
		call asEditHTML()
				
	end if
	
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
'*  更新履歴  : 2007/12/10 Rev 7.12.10 新規作成 by 山村
'************************************************************************
Dim xSql

	afDLGetData=false
	
	xSql = " SELECT M_DL管理.DLﾃｰﾌﾞﾙID"
	xSql = xSql & ",M_ﾃｰﾌﾞﾙ管理.正式名称"
	xSql = xSql & ",M_ﾃｰﾌﾞﾙ管理.月日区分"
	xSql = xSql & ",M_DL管理.利用区分"
	xSql = xSql & ",M_DL管理.企業CD "
	xSql = xSql & ",0 ﾊﾟﾀｰﾝID"
	xSql = xSql & " FROM M_DL管理"
	xSql = xSql & " LEFT JOIN M_ﾃｰﾌﾞﾙ管理"
	xSql = xSql &   " ON M_DL管理.DLﾃｰﾌﾞﾙID=M_ﾃｰﾌﾞﾙ管理.DLﾃｰﾌﾞﾙID"
	xSql = xSql & " WHERE M_DL管理.ｻﾌﾞ区分=" & CON_SUBKBN
	xSql = xSql &   " AND M_DL管理.企業CD = (SELECT MAX(企業CD) FROM M_DL管理"
	xSql = xSql &                           " WHERE 企業CD IN (" & aplngKigyoCd & ",0) AND ｻﾌﾞ区分=" & CON_SUBKBN
	xSql = xSql &                             " AND M_DL管理.利用区分 IN (0," & agintComType & "))"
	xSql = xSql &   " AND M_DL管理.利用区分 IN (0," & agintComType & ")"
	xSql = xSql & " GROUP BY M_DL管理.DLﾃｰﾌﾞﾙID,M_ﾃｰﾌﾞﾙ管理.正式名称,M_ﾃｰﾌﾞﾙ管理.月日区分,M_DL管理.利用区分,M_DL管理.企業CD"
	xSql = xSql & " ORDER BY M_DL管理.DLﾃｰﾌﾞﾙID,M_DL管理.利用区分"

	select case cfMkArraySearchData(xSql,apintDLTblCnt,apstrDLTblData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afDLGetData(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		asDispHTML()
		exit function
	case SQL_DATA_NONE
	'検索データ無し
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
'*  更新履歴  : 2007/12/10 Rev 7.12.10 新規作成 by 山村
'************************************************************************
Dim xSql

	afDLGetPatternData=false
	
	xSql = " SELECT"
	xSql = xSql & " TMP_DLﾊﾟﾀｰﾝ.DLﾃｰﾌﾞﾙID"
	xSql = xSql & ",TMP_DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
	xSql = xSql & ",M_ﾃｰﾌﾞﾙ管理.月日区分"
	xSql = xSql & ",TMP_DLﾊﾟﾀｰﾝ.利用区分"
	xSql = xSql & ",TMP_DLﾊﾟﾀｰﾝ.企業CD"
	xSql = xSql & ",TMP_DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝID"

	if cint(agintComType)<>4 then
		xSql = xSql & ",1 削除ﾌﾗｸﾞ"
	else
		xSql = xSql & ",(CASE WHEN TMP_DLﾊﾟﾀｰﾝ.店舗CD<>0 THEN 1 ELSE 0 END) 削除ﾌﾗｸﾞ"
	end if
	xSql = xSql & " FROM (SELECT * FROM M_DLﾊﾟﾀｰﾝ WHERE 利用区分 IN (0," & agintComType & ")"
	if cint(apintKengen)<>1 then
		xSql = xSql & " AND ﾊﾟﾀｰﾝID IN (SELECT ﾊﾟﾀｰﾝID FROM M_DLﾊﾟﾀｰﾝﾕｰｻﾞ管理 WHERE 企業CD=" & aplngKigyoCd & " AND 利用可能ﾕｰｻﾞID='" & Session("LogonID") & "')"
	end if
	xSql = xSql & ") TMP_DLﾊﾟﾀｰﾝ"
	xSql = xSql & " LEFT JOIN M_DL管理"
	xSql = xSql &   " ON TMP_DLﾊﾟﾀｰﾝ.DLﾃｰﾌﾞﾙID=M_DL管理.DLﾃｰﾌﾞﾙID"
	xSql = xSql &  " AND TMP_DLﾊﾟﾀｰﾝ.利用区分=M_DL管理.利用区分"
	xSql = xSql & " LEFT JOIN M_ﾃｰﾌﾞﾙ管理"
	xSql = xSql &   " ON M_DL管理.DLﾃｰﾌﾞﾙID=M_ﾃｰﾌﾞﾙ管理.DLﾃｰﾌﾞﾙID"
	xSql = xSql & " WHERE M_DL管理.ｻﾌﾞ区分=3"
	if cint(agintComType)=4 then
		xSql = xSql & " AND 店舗CD IN (0," & apintTenpoCd & ")"
	end if
	xSql = xSql & " GROUP BY TMP_DLﾊﾟﾀｰﾝ.DLﾃｰﾌﾞﾙID,TMP_DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称,月日区分,TMP_DLﾊﾟﾀｰﾝ.利用区分,TMP_DLﾊﾟﾀｰﾝ.企業CD,TMP_DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝID "
	if cint(agintComType)=4 then
		xSql = xSql & ",TMP_DLﾊﾟﾀｰﾝ.店舗CD" 
	end if
	xSql = xSql & " ORDER BY TMP_DLﾊﾟﾀｰﾝ.DLﾃｰﾌﾞﾙID"
	if cint(agintComType)=4 then
		xSql = xSql & ",TMP_DLﾊﾟﾀｰﾝ.店舗CD" 
	end if
		
	select case cfMkArraySearchData(xSql,apintDLTblCnt,apstrDLTblData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afDLGetData(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		call asDispHTML()
		exit function
	end select
	
	afDLGetPatternData=true

end function
%>

<%
function afGetUser()
'************************************************************************
'*  関数名　　: afGetUser
'*  版数　　　: 001
'*  機能概要　: M_ユーザより権限取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/12/10 Rev 7.12.10 新規作成 by 山村
'************************************************************************
Dim xSql
Dim xTempAry()
Dim xCnt

	afGetUser=false
	
	xSql = " SELECT"
	xSql = xSql & " 権限区分"
	xSql = xSql & " FROM M_ユーザ"
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
	xSql = xSql &   " AND ﾕｰｻﾞID='" & Session("LogonID") & "'"
		
	select case cfMkArraySearchData(xSql,xCnt,xTempAry,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetUser(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		call asDispHTML()
		exit function
	end select
	
	apintKengen=xTempAry(0,0)
	
	afGetUser=true

end function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev 7.12.10 新規作成 by 山村
'************************************************************************
Dim xTblCheck
Dim xPtnCheck
Dim xDelHTML
Dim xTitle
Dim xColSpan
Dim xIdx

	if cint(apintDispPhase)=CON_PATTERN_PHASE then
		xPtnCheck="checked"
		xTblCheck=""
		if cint(apintKengen)=1 then
			xDelHTML="<td NOWRAP align=center><font color=white>削除</font></td>"
		else
			xDelHTML=""
		end if
		xTitle="ダウンロードパターン"
		xColSpan="1"
	else
		xPtnCheck=""
		xTblCheck="checked"
		xDelHTML=""
		xTitle="ダウンロードデータ"
		xColSpan="2"
	end if
	
	
'HTML作成

%>
<body>
	<form action="kensaku.asp" method="post" name="frmKensaku" target="_self">
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolor="<% = GI_TABLE_BORDERCOLOR %>">
<%
	if cint(apintKengen)=1 or Session("ComType")="1" then
%>
	<tr bgcolor="<% = GI_TABLE_FIELD %>" height="20px">
		<td NOWRAP align="center" width="100%" colspan="2">
			<input type="radio" name="rdoDLKensakuData" value="0" <% =xTblCheck %> onclick="ajChangePage();">データ検索
			<input type="radio" name="rdoDLKensakuData" value="1" <% =xPtnCheck %> onclick="ajChangePage();">パターン指定
		</td>
		<input type="hidden" name="hidDLKensakuJoken" value="<%=request("hidDLKensakuJoken")%>">
	</tr>
<%	
	end if
%>					
	<tr bgcolor="<% = GI_TABLE_TITLE %>" height="20px">
		<td NOWRAP align="center" width="80%"><font color="white"><%=xTitle%></font></td><%=xDelHTML%></tr>
<%				
	for xIdx=0 to apintDLTblCnt-1
%>
	<tr bgcolor="<% = GI_TABLE_FIELD %>" height="20px">
		<td NOWRAP align="left" colspan="<%=xColSpan%>">
			<a href="javascript:ajSetDL(<%=apstrDLTblData(COL_TBLID,xIdx)%>,<%=apstrDLTblData(COL_KIGYO,xIdx)%>,<%=apstrDLTblData(COL_RIYOKBN,xIdx)%>,<%=apstrDLTblData(COL_SEARCHKBN,xIdx)%>,<%=apstrDLTblData(COL_PATTERN,xIdx)%>);"><%=apstrDLTblData(COL_TBLNAME,xIdx)%></a></td>
<%
	if cint(apintDispPhase)=CON_PATTERN_PHASE and cint(apintKengen)=1 then
%>
		<td NOWRAP align="center">
<%	
		if apstrDLTblData(COL_DELFLG,xIdx)="1" then
%>
			<input type="checkbox" name="chkDel" value="<%=apstrDLTblData(COL_PATTERN,xIdx)%>" onclick="ajDelChk();"></td>
<%
		else
			Response.Write "&nbsp;"
		end if
	end if
%>
	</tr>
<%
	next
%>				
			<input type="hidden" name="hidDLTblID">
			<input type="hidden" name="hidRiyoKbn">
			<input type="hidden" name="hidDLKigyoCd">
			<input type="hidden" name="hidPatternID">
			<input type="hidden" name="hidKengen" value="<%=apintKengen%>">
				
			<input type="hidden" name="hidPhase" value="0">
			
	</table>
<%
	if cint(apintDispPhase)=CON_PATTERN_PHASE and cint(apintKengen)=1 then
%>
	<br>
	<center><input type="button" name="btnDel" value="削除" style="width:70px;height=25px;" onclick="ajDel();" disabled></center>
<%
	end if
%>
	</form>
</body>
</html>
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
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 山村
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx
Dim xTempAry()

on error resume next

	afDelDLPattern=false

	xSql = "SELECT ﾊﾟﾀｰﾝID,ﾊﾟﾀｰﾝ名称 FROM M_DLﾊﾟﾀｰﾝ "
	xSql = xSql & " WHERE ﾊﾟﾀｰﾝID IN (" & Request("chkDel") & ")"
	select case cfMkArraySearchData(xSql,xCnt,xTempAry,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afDelDLPattern(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		call asDispHTML()
		exit function
	end select
	
	for xIdx=0 to xCnt-1
		call asInsLogKokyaku(agstrSysDate,xTempAry(0,xIdx),xTempAry(1,xIdx),"","ﾊﾟﾀｰﾝ削除","")
	next
	
	objConn.BeginTrans
	
	xSql = "DELETE FROM M_DLﾊﾟﾀｰﾝ "
	xSql = xSql & " WHERE ﾊﾟﾀｰﾝID IN (" & Request("chkDel") & ")"
	
	objConn.execute xSql,xCnt
						
	if err<>0 then
		Call csOutputLogTxt(Err.Number,"asDelDLPattern(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		call asDispHTML()
		objConn.RollbackTrans
		exit function
	end if	

	xSql = "DELETE FROM M_DLﾊﾟﾀｰﾝ詳細"
	xSql = xSql & " WHERE ﾊﾟﾀｰﾝID IN (" & Request("chkDel") & ")"
	
	objConn.execute xSql,xCnt
						
	if err<>0 then
		Call csOutputLogTxt(Err.Number,"asDelDLPattern(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		call asDispHTML()
		objConn.RollbackTrans
		exit function
	end if	

	xSql = "DELETE FROM M_DLﾊﾟﾀｰﾝﾕｰｻﾞ管理"
	xSql = xSql & " WHERE ﾊﾟﾀｰﾝID IN (" & Request("chkDel") & ")"
	
	objConn.execute xSql,xCnt
						
	if err<>0 then
		Call csOutputLogTxt(Err.Number,"asDelDLPattern(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		call asDispHTML()
		objConn.RollbackTrans
		exit function
	end if	


	objConn.CommitTrans
	
	afDelDLPattern=true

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
'*  更新履歴　: 2007/12/10 Rev 7.12.10 新規作成 by 山村
'************************************************************************
'HTML作成
Dim xMsg

	xMsg="データベースエラー<br>(管理者に問い合わせてください)"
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

