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
//ブラウザの戻るボタンを無効化
history.forward();

function ajUpdate(){
	frmlist.submit();
}

function ajSentaku(vjBool){
var jIdx;
	
	if (frmlist.chkUser.length>1){
		for(jIdx=0;jIdx<frmlist.chkUser.length;jIdx++){
			frmlist.chkUser[jIdx].checked=vjBool;
		}
	}else{
		frmlist.chkUser.checked=vjBool;
	}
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
	
	if cfConnectDatabase = false then	'DB接続
		call asDispHTML
		exit sub
	end if

	if request("hidPhase")="1" then
		'ﾕｰｻﾞ情報取得	
		if Not(afUpdate) then exit sub
		call asDispHTML(1)
	else
		'ﾕｰｻﾞ情報取得	
		if Not(afGetUser) then exit sub
		'一覧表示
		call asEditHtml
	end if
	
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
Dim xCheck
Dim xBgcolor
	
Const CON_USERID=0
Const CON_USERNM=1
Const CON_KIGYO=2
Const CON_CHK=3
%>
<body>

	<center>
	<table width="350px" align="center">
	<tr valign="top"><td align="center">
		<input type="button" name="btnUpdate" value="更新" onclick="ajUpdate();" style="width:80px;height:23px;">
		<form action="userset.asp" method="POST" name="frmlist" target="_self">
		<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
		<tr height="70px" align="center" bgcolor="<% = GI_TABLE_TITLE %>">
			<td width="270px" colspan="2">
				<font color="white">ダウンロード可能ユーザ</font></td>
			<td><font color="white">使用可否</font><br>
				<input type="button" name="btnAllOn" value="全選択" onclick="ajSentaku(true);" style="width:80px;height:23px;"><br>
				<input type="button" name="btnAllOff" value="全解除" onclick="ajSentaku(false);" style="width:80px;height:23px;">
			</td></tr>
<%
	 for xIdx=0 to apintColumnCnt-1	
		if apstrColmunData(CON_CHK,xIdx)="" then
			xBgcolor="DarkGray"
			xCheck=""
		else
			xBgcolor=GI_TABLE_FIELD
			xCheck="checked"
		end if
%>
		<tr height="22px" bgcolor="<% = xBgcolor %>">
			<td width="80px" align="left" ><%=apstrColmunData(CON_USERID,xIdx)%></td> 
			<td nowrap align="left"><%=apstrColmunData(CON_USERNM,xIdx)%></td>
			<td align="center">
				<input type="checkbox" name="chkUser" value="<%=cfZeroFmt(clng(apstrColmunData(CON_KIGYO,xIdx)),8) & apstrColmunData(CON_USERID,xIdx)%>" <%=xCheck%>></td>
		</tr>
<% 
	next
%>
		</table>
		<br>
		<input type="hidden" name="hidPhase" value="1">
		<input type="hidden" name="hidPatternID" value="<%=Request("hidPatternID")%>">
		<input type="button" name="btnUpdate" value="更新" onclick="ajUpdate();" style="width:80px;height:23px;">
		</form>
	</td></tr></table>
	</center>
	
</body>
</html>
<%
end sub
%>

<%
function afGetUser()
'************************************************************************
'*  関数名　　: function afGetUser() 
'*  版数　　　: 001
'*  機能概要　: ﾕｰｻﾞ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev 7.12.10 新規作成 by 山村
'************************************************************************
Dim xSql

	afGetUser = false
	
	xSql = " SELECT M_ユーザ.ﾕｰｻﾞID,IsNull(M_ユーザ.店舗名称,'スパーバイザー'),M_ユーザ.企業CD,IsNull(M_DLﾊﾟﾀｰﾝﾕｰｻﾞ管理.利用可能ﾕｰｻﾞID,'') "
	xSql = xSql & " FROM M_ユーザ"
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_DLﾊﾟﾀｰﾝﾕｰｻﾞ管理 WHERE ﾊﾟﾀｰﾝID=" & Request("hidPatternID") & ") M_DLﾊﾟﾀｰﾝﾕｰｻﾞ管理"
	xSql = xSql &   " ON M_ユーザ.企業CD=M_DLﾊﾟﾀｰﾝﾕｰｻﾞ管理.企業CD"
	xSql = xSql &  " AND M_ユーザ.ﾕｰｻﾞID=M_DLﾊﾟﾀｰﾝﾕｰｻﾞ管理.利用可能ﾕｰｻﾞID"
	xSql = xSql & " WHERE M_ユーザ.利用者区分 IN (3,4,5)"
	xSql = xSql &   " AND (RIGHT('0000000'+CONVERT(Varchar,M_ユーザ.企業CD),8)+RIGHT('000'+CONVERT(Varchar,M_ユーザ.店舗CD),4) IN ("
	xSql = xSql &       " SELECT RIGHT('0000000'+CONVERT(Varchar,企業CD),8)+RIGHT('000'+CONVERT(Varchar,店舗CD),4) FROM M_店舗"
	xSql = xSql &       " WHERE 企業CD=" & Session("Wk_ComCD") & " OR FCｵｰﾅｰ企業CD=" & Session("Wk_ComCD") & " OR FCｻﾞｰ企業CD=" & Session("Wk_ComCD") & ")"
	xSql = xSql &    " OR RIGHT('0000000'+CONVERT(Varchar,M_ユーザ.企業CD),8)+M_ユーザ.ﾕｰｻﾞID IN ("
	xSql = xSql &       " SELECT RIGHT('0000000'+CONVERT(Varchar,ﾛｸﾞｲﾝ企業CD),8)+ﾛｸﾞｲﾝﾕｰｻﾞID FROM M_SVR担当店舗"
	xSql = xSql &       " WHERE 企業CD=" & Session("Wk_ComCD") & "))"
	
	if Request("txtUser")<>"" then
		xSql = xSql &  " AND M_ユーザ.店舗名称 LIKE '%" & Request("txtUser") & "%'"
	end if
	if Request("txtUserIDF")<>"" then
		xSql = xSql &  " AND M_ユーザ.ﾕｰｻﾞID >='" & Request("txtUserIDF") & "'"
	end if
	if Request("txtUserIDT")<>"" then
		xSql = xSql &  " AND M_ユーザ.ﾕｰｻﾞID <='" & Request("txtUserIDT") & "'"
	end if
	select case Request("rdoRiyo")
	case "1"
		xSql = xSql &  " AND Not M_DLﾊﾟﾀｰﾝﾕｰｻﾞ管理.利用可能ﾕｰｻﾞID Is Null"
	case "2"
		xSql = xSql &  " AND M_DLﾊﾟﾀｰﾝﾕｰｻﾞ管理.利用可能ﾕｰｻﾞID Is Null"
	case else
	end select
	xSql = xSql & " ORDER BY M_ユーザ.ﾕｰｻﾞID"
call csOutputLogTxt(err.number, "afGetUser(userset.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))

	select case cfMkArraySearchData(xSql,apintColumnCnt,apstrColmunData,false)
	case SQL_NG
	'エラーログ
	    call csOutputLogTxt(err.number, "afGetUser(userset.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		call asDispHTML(99)
		exit function
	case SQL_DATA_NONE
		call asDispHTML(2)
		exit function
	case SQL_SUCCESS
	end select

	afGetUser = true
	
End function
%>

<%
function afUpdate()
'************************************************************************
'*  関数名　　: afUpdate() 
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev 7.12.10 新規作成 by 山村
'************************************************************************
Dim xSql
Dim xIdx
Dim xCnt
Dim xTaisyo
Dim xTempAry()
Dim xPtnNm

On error Resume Next

	afUpdate = false

	xSql = "SELECT ﾊﾟﾀｰﾝ名称 FROM M_DLﾊﾟﾀｰﾝ "
	xSql = xSql & " WHERE 企業CD=" & Session("WK_ComCD") 
	xSql = xSql &   " AND ﾊﾟﾀｰﾝID = " & Request("hidPatternID")
	select case cfMkArraySearchData(xSql,xCnt,xTempAry,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afUpdate(userset.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		call asDispHTML(99)
		exit function
	case SQL_SUCCESS
		xPtnNm=xTempAry(0,0)
	end select
	
	xSql = " INSERT INTO M_履歴_DLﾊﾟﾀｰﾝﾕｰｻﾞ管理"
	xSql = xSql & "  (ﾊﾟﾀｰﾝID,企業CD,利用可能ﾕｰｻﾞID,ﾕｰｻﾞID,更新日付,変更日付)"
	xSql = xSql & " SELECT ﾊﾟﾀｰﾝID,企業CD,利用可能ﾕｰｻﾞID,ﾕｰｻﾞID,更新日付,'" & cfSetDatetime & "'"
	xSql = xSql & " FROM M_DLﾊﾟﾀｰﾝﾕｰｻﾞ管理 WHERE ﾊﾟﾀｰﾝID=" & Request("hidPatternID")

	objConn.execute xSql 
	if err<>0 then
		Call csOutputLogTxt(Err.Number,"afUpdate(userset.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		call asDispHTML(99)
		exit function
	end if	


	xSql = " DELETE FROM M_DLﾊﾟﾀｰﾝﾕｰｻﾞ管理 WHERE ﾊﾟﾀｰﾝID=" & Request("hidPatternID")

	objConn.execute xSql 
	if err<>0 then
		Call csOutputLogTxt(Err.Number,"afUpdate(userset.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		call asDispHTML(99)
		exit function
	end if	
	
	call asInsLogKokyaku(cfSetDatetime,Request("hidPatternID"),xPtnNm,"","ﾊﾟﾀｰﾝﾕｰｻﾞ削除",xSql)
	
	if Request("chkUser")<>"" then
		xTaisyo=Split(Request("chkUser"),",")
		for xIdx=0 to ubound(xTaisyo,1)
			xSql = "INSERT INTO M_DLﾊﾟﾀｰﾝﾕｰｻﾞ管理"
			xSql = xSql & "(ﾊﾟﾀｰﾝID"
			xSql = xSql & ",企業CD"
			xSql = xSql & ",利用可能ﾕｰｻﾞID"
			xSql = xSql & ",ﾕｰｻﾞID"
			xSql = xSql & ",更新日付"
			xSql = xSql & ")VALUES("
			xSql = xSql & Request("hidPatternID")
			xSql = xSql & "," & left(Trim(xTaisyo(xIdx)),8)
			xSql = xSql & ",'" & mid(Trim(xTaisyo(xIdx)),9) & "'"
			xSql = xSql & ",'" & Session("LogonID") & "'"
			xSql = xSql & ",'" & cfSetDatetime & "')"
			objConn.execute xSql 
			if err<>0 then
				Call csOutputLogTxt(Err.Number,"afUpdate(userset.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				call asDispHTML(99)
				exit function
			end if	
		next
	end if
	
	call asInsLogKokyaku(cfSetDatetime,Request("hidPatternID"),xPtnNm,"","ﾊﾟﾀｰﾝﾕｰｻﾞ設定",Request("chkUser"))

	afUpdate = true
	
End function
%>

<%
Sub asDispHTML(vErr)
'************************************************************************
'*  関数名　　: Sub asDispHTML() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev 7.12.10 新規作成 by 山村
'************************************************************************
'HTML作成
Dim xMsg

	select case cint(vErr)
	case 1
		xMsg="登録が正常に終了しました"
	case 2
		xMsg="対象データはありませんでした"
	case else
		xMsg="データベースエラー(管理者に問い合わせてください)"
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

