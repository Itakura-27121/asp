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
'*  機能概要　　　: ﾀﾞｳﾝﾛｰドﾃｰﾌﾞﾙﾘｽﾄ表示
'*  備考　　　　　:
'*  更新履歴　　　: 2007/12/10 Rev 7.12.10 新規作成 by 山村
'*			      : Rev 12.12.10 ﾌｧｲﾙ名・ﾊﾟﾀｰﾝ名の文字数ﾁｪｯｸ、禁則文字ﾁｪｯｸ処理追加
'*				  :				 ﾊﾟﾀｰﾝ選択(連続押下)時のDBｴﾗｰ対応	by 高木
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

<% call csFuncChkLength%>
<% Call csFuncChkSQL %>

function ajDownLoad(vjFlg){

	parent.fraSearch.frmSearch.hidSysDateTime.value=frmMeisai.hidSysDateTime.value;
	if (parent.fraSearch.afNengapiChk()){
		// ■ダウンロードファイル名
		csFuncChkSQL(frmMeisai.txtDLFileNm);												//-- 禁則文字ﾁｪｯｸ
		frmMeisai.txtDLFileNm.value = afCheckDLFileName(frmMeisai.txtDLFileNm.value);		//-- 不正文字除去

		if (frmMeisai.txtDLFileNm.value==""){												//	-- ﾌﾞﾗﾝｸﾁｪｯｸ
			alert("ダウンロードファイル名を指定してください")
			frmMeisai.txtDLFileNm.focus();
			return false;}

		if (csFuncChkLength(frmMeisai.txtDLFileNm,50)==false){return false;}				//-- 文字数ﾁｪｯｸ(文字数制限)

		if (vjFlg==0){
			// ■ダウンロードパターン名
			csFuncChkSQL(frmMeisai.txtPatternNm)											//-- 禁則文字チェック

			if (frmMeisai.txtPatternNm.value=="" && frmMeisai.chkInsert.checked){			//	-- ﾌﾞﾗﾝｸﾁｪｯｸ
				alert("ダウンロードパターン名を指定してください")
				frmMeisai.txtPatternNm.focus();
				return false;}

			if (csFuncChkLength(frmMeisai.txtPatternNm,50)==false){return false;}			//-- 文字数ﾁｪｯｸ(文字数制限)
			
			parent.fraSearch.frmSearch.txtPatternNm.value=frmMeisai.txtPatternNm.value;
			if (frmMeisai.chkInsert.checked){
				parent.fraSearch.frmSearch.chkInsert.value=1;
			}else{
				parent.fraSearch.frmSearch.chkInsert.value=0;}
		}
		frmMeisai.btnDL.disabled=true;
<%	if request("hidKengen")="1" then	%>
		frmMeisai.btnUser.disabled=true;
<%	end if	%>
		parent.fraSearch.frmSearch.hidPatternID.value=frmMeisai.hidPatternID.value;
		parent.fraSearch.frmSearch.txtDLFileNm.value=frmMeisai.txtDLFileNm.value;
		parent.fraSearch.frmSearch.hidDLKigyoCd.value=frmMeisai.hidDLKigyoCd.value;
		parent.fraSearch.frmSearch.hidDLTblID.value=frmMeisai.hidDLTblID.value;
		parent.fraSearch.frmSearch.hidRiyoKbn.value=frmMeisai.hidRiyoKbn.value;
		parent.fraSearch.frmSearch.hidSearchKey.value=frmMeisai.hidSearchKey.value;
		if (frmMeisai.rdoFormat[0].checked){
			parent.fraSearch.frmSearch.rdoFormat.value=1;
		}else{
			parent.fraSearch.frmSearch.rdoFormat.value=2;}
	
		parent.fraSearch.ajChkSearch();
		frmPw.submit();	
	}
}

//機能概要  ファイル名に使用不可の文字を削除して返却
function afCheckDLFileName(xTarget) {
	xTarget = xTarget.split("\\").join("");
	xTarget = xTarget.split("/").join("");
	xTarget = xTarget.split(":").join("");
	xTarget = xTarget.split("*").join("");
	xTarget = xTarget.split("?").join("");
	xTarget = xTarget.split('"').join("");
	xTarget = xTarget.split("<").join("");
	xTarget = xTarget.split(">").join("");
	xTarget = xTarget.split("|").join("");
	xTarget = xTarget.split("&").join("");
	xTarget = xTarget.split("#").join("");
	xTarget = xTarget.split(";").join("");
	xTarget = xTarget.split("%").join("");
	xTarget = xTarget.split(" ").join("");
	xTarget = xTarget.split("+").join("");
	return xTarget;
}

function ajSetUser(){
	parent.fraCommand.ajOpenWin(400,700);
	frmUser.hidPatternID.value=frmMeisai.hidPatternID.value;
	frmUser.submit();
}

//-->
</script>
<%
	
Dim apintPhase
Dim apstrSessionID
Dim apstrWkSysDateTime
Dim apintTblID				'DLﾃｰﾌﾞﾙID
Dim aplngDLKigyoCd			'DL企業CD
Dim apintRiyoKbn			'利用区分(kensaku.aspより遷移)
Dim apintKengen				'権限
Dim aplngPattern			'DLﾊﾟﾀｰﾝ

Dim apintDLTblCnt		'ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ総数
Dim apstrDLTblData()			'ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ(配列)
Dim apstrDLPatternData()			'ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ(配列)
Dim apstrSearchKey

Const CON_SUBKBN = 3
Const COL_SYUKEICOLOR = "SkyBlue"

	'メイン処理
	call Main		
	call cfCloseDatabase	'DB接続解除
%>

<%
Sub Main()
'************************************************************************
'*  関数名　　: Main() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev 7.12.10 新規作成 by 山村
'************************************************************************

'	apintPhase=Request("hidPhase")					'ﾌｪｰｽﾞ
	apstrSessionID=session.SessionID				'SessionID
	apstrWkSysDateTime=Request("hidSysDateTime")	'WK作成日時
	apintTblID = Request("hidDLTblID")				'DLﾃｰﾌﾞﾙID
	aplngDLKigyoCd = request("hidDLKigyoCd")		'DL企業CD
	apintRiyoKbn = request("hidRiyoKbn")			'DL利用区分
	aplngPattern = request("hidPatternID")			'DLﾊﾟﾀｰﾝID
	apintKengen = request("hidKengen")				'権限区分

	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	if not(cfConnectDatabase) then
		exit sub
	end if

	if aplngPattern="0" then
		If not(afInsWk) then exit sub
	else
		If not(afInsWkPattern) then exit sub
		if Request("rdoFormat")="" then
		'初回のみ取得
			If not(afGetDLPattern) then exit sub
		end if
	end if
		If not(afGetSelectKomoku) then exit sub
		call asEditPatternHtml
	'else
	'end if
	
end sub
%>

<%
function afInsWk()
'************************************************************************
'*  関数名　　: afInsWk() 
'*  版数　　　: 001
'*  機能概要　: WK作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev 7.12.10 新規作成 by 山村
'************************************************************************
Dim xSql

On error resume next

	afInsWk=false
	
	xSql = "INSERT INTO WM_DLﾊﾟﾀｰﾝ詳細"
	xSql = xSql & " (SESSIONID,作成日時,表示順位,項目列番,集計区分"
	xSql = xSql & " ) VALUES ("
	xSql = xSql & " '" & apstrSessionID & "'"
	xSql = xSql & ",'" & apstrWkSysDateTime & "'"
	xSql = xSql & "," & Request("hidcount")
	xSql = xSql & "," & Request("hidKomokuNo")
	xSql = xSql & "," & Request("hidSum") & ")"
	
	objConn.execute xSql
	
	if err<>0 then
		Call csOutputLogTxt(Err.Number,"afInsWk(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		call asDispHTML(99)
		exit function
	end if	
	
	afInsWk=True
	
end function
%>

<%
function afInsWkPattern()
'************************************************************************
'*  関数名　　: afInsWkPattern() 
'*  版数　　　: 001
'*  機能概要　: WK作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev 7.12.10 新規作成 by 山村
'*			  : Rev 12.12.10 ﾊﾟﾀｰﾝ選択(連続押下)時のDBｴﾗｰ対応 by 高木
'************************************************************************
Dim xSql

On error resume next

	afInsWkPattern=false
	
	apstrWkSysDateTime=cfSetDatetime
	
	'-- delete
	xSql = ""
	xSql = xSql & " DELETE FROM WM_DLﾊﾟﾀｰﾝ詳細"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrWkSysDateTime & "'"
	objConn.execute xSql
	
	xSql = "INSERT INTO WM_DLﾊﾟﾀｰﾝ詳細"
	xSql = xSql & " (SESSIONID,作成日時,表示順位,項目列番,集計区分"
	xSql = xSql & " ) SELECT "
	xSql = xSql & " '" & apstrSessionID & "'"
	xSql = xSql & ",'" & apstrWkSysDateTime & "'"
	xSql = xSql & ",M_DLﾊﾟﾀｰﾝ詳細.表示順位"
	xSql = xSql & ",M_DLﾊﾟﾀｰﾝ詳細.項目列番"
	xSql = xSql & ",M_DLﾊﾟﾀｰﾝ詳細.集計区分"
	xSql = xSql & " FROM M_DLﾊﾟﾀｰﾝ詳細"
	xSql = xSql & " WHERE M_DLﾊﾟﾀｰﾝ詳細.ﾊﾟﾀｰﾝID=" & aplngPattern
	
	objConn.execute xSql
	
	if err<>0 then
		Call csOutputLogTxt(Err.Number,"afInsWkPattern(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		call asDispHTML(99)
		exit function
	end if	

	xSql = "SELECT DL項目名 FROM M_DL管理"
	xSql = xSql & " INNER JOIN M_DLﾊﾟﾀｰﾝ"
	xSql = xSql & " ON M_DL管理.DLﾃｰﾌﾞﾙID=M_DLﾊﾟﾀｰﾝ.DLﾃｰﾌﾞﾙID"
	xSql = xSql & " WHERE M_DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝID=" & aplngPattern
	xSql = xSql & " AND M_DL管理.日付対象区分=1"

	if cfGetSearchData(xSql,apstrSearchKey,false)=SQL_NG then
		Call csOutputLogTxt(Err.Number,"afInsWkPattern(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		call asDispHTML(99)
		exit function
	end if	
	
	
	afInsWkPattern=True
	
end function
%>

<%
function afGetDLPattern()
'************************************************************************
'*  関数名　　: afGetDLPattern() 
'*  版数　　　: 001
'*  機能概要　: DLﾊﾟﾀｰﾝ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev 7.12.10 新規作成 by 山村
'************************************************************************
Dim xSql
Dim xCnt

On error resume next

	afGetDLPattern=false
	
	xSql = "SELECT "
	xSql = xSql & " M_DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
	xSql = xSql & ",M_DLﾊﾟﾀｰﾝ.ﾌｧｲﾙ名称"
	xSql = xSql & ",M_DLﾊﾟﾀｰﾝ.出力ﾌｫｰﾏｯﾄ"
	xSql = xSql & " FROM M_DLﾊﾟﾀｰﾝ"
	xSql = xSql & " WHERE  M_DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝID=" & aplngPattern
	select case cfMkArraySearchData(xSql,xCnt,apstrDLPatternData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetDLPattern(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		call asDispHTML()
		exit function
	end select
		
	afGetDLPattern=True
	
end function
%>

<%
function afGetSelectKomoku()
'************************************************************************
'*  関数名　　: afGetSelectKomoku() 
'*  版数　　　: 001
'*  機能概要　: 選択項目取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev 7.12.10 新規作成 by 山村
'************************************************************************
Dim xSql

On error resume next

	afGetSelectKomoku=false
	
	xSql = "SELECT "
	xSql = xSql & " M_DL管理.DL項目名"
	xSql = xSql & ",TMP_DLﾊﾟﾀｰﾝ詳細.集計区分"
	xSql = xSql & " FROM (SELECT * FROM WM_DLﾊﾟﾀｰﾝ詳細 WHERE SESSIONID='" & apstrSessionID & "' AND 作成日時='" & apstrWkSysDateTime & "') TMP_DLﾊﾟﾀｰﾝ詳細"
	xSql = xSql & " INNER JOIN M_DL管理"
	xSql = xSql &    " ON TMP_DLﾊﾟﾀｰﾝ詳細.項目列番=M_DL管理.項目列番"
	xSql = xSql & " WHERE M_DL管理.ｻﾌﾞ区分=" & CON_SUBKBN
	'xSql = xSql &  " AND M_DL管理.企業CD=" & aplngDLKigyoCd
	xSql = xSql &  " AND M_DL管理.利用区分=" & apintRiyoKbn
	xSql = xSql &  " AND M_DL管理.DLﾃｰﾌﾞﾙID=" & apintTblID
	xSql = xSql &  " ORDER BY 表示順位"
	select case cfMkArraySearchData(xSql,apintDLTblCnt,apstrDLTblData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetSelectKomoku(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		call asDispHTML()
		exit function
	end select
		
	afGetSelectKomoku=True
	
end function
%>

<%
Sub asEditPatternHtml
'************************************************************************
'*  関数名　　: asEditPatternHtml() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev 7.12.10 新規作成 by 山村
'************************************************************************
Dim xIdx
Dim xColor
Dim xCsvCheck
Dim xDatCheck
Dim xFileNm
Dim xCheck
Dim xSearchKey

Const COL_KOMOKU=0
Const COL_SUM=1

Const COL_PATTERNNM=0
Const COL_FILENM=1
Const COL_FILEPATTERN=2

	if aplngPattern="0" then
		if Request("rdoFormat")="" then
			xCsvCheck="checked"
			xDatCheck=""
		else
			if Request("rdoFormat")="2" then
				xCsvCheck=""
				xDatCheck="checked"
			else
				xCsvCheck="checked"
				xDatCheck=""
			end if
		end if
		if Request("chkInsert")="1" then
			xCheck="checked"
		else
			xCheck=""
		end if
		xFileNm=Request("txtDLFileNm")
		xSearchKey=Request("hidSearchKey")
	else
		if apstrDLPatternData(COL_FILEPATTERN,0)="2" then
			xCsvCheck=""
			xDatCheck="checked"
		else
			xCsvCheck="checked"
			xDatCheck=""
		end if
		xFileNm=apstrDLPatternData(COL_FILENM,0)
		xSearchKey=apstrSearchKey
	end if		
%>
<body>

	<form action="meisai.asp" method="POST" name="frmMeisai" target="_self">
	<table align="center" width="350px" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr align="left" height="10px">
		<td width="15px" bgcolor="<%=COL_SYUKEICOLOR%>"></td>
		<td>&nbsp;集計項目</td></tr>
	</table>

	<table width="350px" align="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
	<tr height="22px" bgcolor="<% = GI_TABLE_TITLE %>"> 
		<td width="100%" nowrap align="center"><font color="white">ダウンロード項目</font></td></tr>
<%	
	for xIdx=0 to apintDLTblCnt -1  
		if cint(apstrDLTblData(COL_SUM,xIdx))<>1 then
			xColor=GI_TABLE_FIELD
		else
			xColor=COL_SYUKEICOLOR
		end if
			
%>  
	<tr height="22px" bgcolor="<% = xColor %>">
		<td nowrap align="left"><%=apstrDLTblData(COL_KOMOKU,xIdx)%></td></tr>
<%
	next
%>
	</table>
	<br>
	<br>
	<table width="350px" align="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
<%
	if cint(apintKengen)=1 and aplngPattern="0" then
%>
	<tr height="22px" bgcolor="<% = GI_TABLE_TITLE %>">
		<td width="230px" nowrap align="center"><font color="white">ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝ名</font></td>
		<td align="center"><font color="white">登録</font></td></tr>
	<tr height="22px" bgcolor="<% = GI_TABLE_FIELD %>">
		<td nowrap><input type="text" name="txtPatternNm" maxlength="50" style="width:100%; height:100%;" value="<%=Request("txtPatternNm")%>"></td>
		<td align="center">
			<input type="checkbox" name="chkInsert" <%=xCheck%>></td></tr>
<%
	end if
%>
	<tr height="22px" bgcolor="<% = GI_TABLE_TITLE %>">
		<td width="230px" nowrap align="center"><font color="white">ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ名</font></td>
		<td align="center"><font color="white">出力ﾌｫｰﾏｯﾄ</font></td></tr>
	<tr height="22px" bgcolor="<% = GI_TABLE_FIELD %>">
		<td nowrap><input type="text" name="txtDLFileNm" maxlength="50" style="width:100%; height:100%;" value="<%=xFileNm%>"></td>
		<td align="center">
			<input type="radio" name="rdoFormat" <%=xCsvCheck%> value="1">CSV		
			<input type="radio" name="rdoFormat" <%=xDatCheck%> value="2">固定長</td></tr>
		<input type="hidden" name="hidSysDateTime" value="<%=apstrWkSysDateTime%>">
		<input type="hidden" name="hidKengen" value="<%=apintKengen%>">
		<input type="hidden" name="hidPatternID" value="<%=aplngPattern%>">
		<input type="hidden" name="hidRiyoKbn" value="<%=apintRiyoKbn%>">
		<input type="hidden" name="hidDLKigyoCd" value="<%=aplngDLKigyoCd%>">
		<input type="hidden" name="hidDLTblID" value="<%=apintTblID%>">
		<input type="hidden" name="hidSearchKey" value="<%=xSearchKey%>">
	</table>
	<br>
	<center>
		<input type="button" name="btnDL" value="ダウンロード" style="width=100px;height=25px;" onclick="ajDownLoad(<%=aplngPattern%>);">
<%
	if cint(apintKengen)=1 then
%>
		　　　　　　　　　<input type="button" name="btnUser" style="width=100px;height=25px;" value="ユーザ設定のみ" onclick="ajSetUser();">
<%	
	end if
%>	
	</center>

 	</form>
 	<form action="password.asp" method="POST" name="frmPw" target="StatusWin"></form>
 	<form action="userpopdefault.asp" method="POST" name="frmUser" target="StatusWin">
		<input type="hidden" name="hidPatternID" value="<%=aplngPattern%>">
 	</form>

</body>
</html>
<%
end sub
%>

<%
Sub asDispHTML(vErr)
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

	select case cint(vErr)
	case else
		xMsg="データベースエラー<br>(管理者に問い合わせてください)"
	end select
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
