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
'*  ファイル名　  : list_mail.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 発注ｺﾒﾝﾄﾒｰﾙ受信設定一覧画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.6 新規作成  by tamura
'************************************************************************

Dim apstrData()			'登録ﾃﾞｰﾀ格納配列
Dim apintCnt			'ﾃﾞｰﾀ件数
Dim aplngKigyoCd		'選択企業CD
Dim apstrKigyoNm		'選択企業名

%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

function ajUpdate(jEigyo,jMail){
	frmIchiran.txtMail.value=jMail;
	frmIchiran.selEigyo.value=jEigyo;
	frmIchiran.submit();
}

//-->
</script>
</head>
<%
	'メイン
	call Main
	
sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'ﾃﾞｰﾀﾍﾞｰｽ接続
	if Not(cfConnectDatabase) then
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "Main(list_mail.asp):ﾃﾞｰﾀﾍﾞｰｽ接続失敗 " & Err.Description & "【SQL】" & xSql, "Error","gmfd90")
		call asDisplayMsg(99)
		exit sub
	end if

	aplngKigyoCd	= Request("hidKigyoCd")
	apstrKigyoNm	= Request("hidKigyoNm")	

	'データ取得
	if Not(afGetData) then exit sub
	call asEditHTML

End sub
%>
<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData() 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.8.6 新規作成  by tamura
'************************************************************************
Dim xSql
Dim xResult
	
	afGetData=false
	
	xSql = "SELECT"
	xSql = xSql & " M_発注ｺﾒﾝﾄﾒｰﾙ受信設定.営業所CD"
	xSql = xSql & ",CASE WHEN M_発注ｺﾒﾝﾄﾒｰﾙ受信設定.営業所CD=9999 THEN '全営業所' ELSE IsNull(M_仕入先営業所.営業所名称,'') END"
	xSql = xSql & ",M_発注ｺﾒﾝﾄﾒｰﾙ受信設定.ﾒｰﾙｱﾄﾞﾚｽ"
	xSql = xSql & ",M_発注ｺﾒﾝﾄﾒｰﾙ受信設定.受信区分"
	xSql = xSql & ",M_発注ｺﾒﾝﾄﾒｰﾙ受信設定.受信時刻"
	'FROM
	xSql = xSql & " FROM M_発注ｺﾒﾝﾄﾒｰﾙ受信設定"
	'JOIN
	xSql = xSql & " LEFT JOIN M_仕入先営業所"
	xSql = xSql &   " ON M_発注ｺﾒﾝﾄﾒｰﾙ受信設定.仕入先CD=M_仕入先営業所.仕入先CD"
	xSql = xSql &  " AND CONVERT(MONEY,M_発注ｺﾒﾝﾄﾒｰﾙ受信設定.営業所CD)=CONVERT(MONEY,M_仕入先営業所.営業所CD)"
	'WHERE
	xSql = xSql & " WHERE M_発注ｺﾒﾝﾄﾒｰﾙ受信設定.仕入先CD =" & Session("WK_ComCD")
	xSql = xSql & " AND M_発注ｺﾒﾝﾄﾒｰﾙ受信設定.企業CD =" & aplngKigyoCd
	'ORDER
	xSql = xSql & " ORDER BY M_発注ｺﾒﾝﾄﾒｰﾙ受信設定.営業所CD,M_発注ｺﾒﾝﾄﾒｰﾙ受信設定.ﾒｰﾙｱﾄﾞﾚｽ"
		
	xResult = cfMkArraySearchData(xSql, apintCnt, apstrData, false)

	Select Case xResult
	Case SQL_NG			'SQLエラー発生
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afGetData(list_mail.asp):" & Err.Description & "【SQL】" & xSql, "Error","gmfd90")
		Call asDisplayMsg(99)
		Exit Function
	End Select

	afGetData=true
	
End Function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.8.6 新規作成  by tamura
'************************************************************************
Dim xIdx
Dim xKbnNm
Dim xBgcolor
Dim xMsg
Dim xJyushinJikoku

	if apintCnt=0 then
		xMsg="設定なし"
	else
		xMsg=apintCnt & "件"
	end if
	
'HTML作成
%>
<body onload="parent.opener.asHattyuCommentJyushinSettei(<%=apintCnt%>);">

	<form action="update_mail.asp" method="post" name="frmIchiran" target="fraUpdate" onsubmit="return false">
		<table border="1" cellspacing="1" cellpadding="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
			bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="23px" nowrap>
				<font color="white">企業コード</font></td>
			<td colspan="3" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" height="23px" width="150px">
				<% = request("hidKigyoCd") %></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="23px" nowrap>
				<font color="white">企業名</font></td>
			<td colspan="3" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" height="23px" width="150px">
				<% = apstrKigyoNm %></td></tr>
		</table>
		<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" width="300px"
		  bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="22px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center">
				<font color="white">件数：</font>
				<font color="white"><strong><% = apintCnt %>件</strong></font></td>
		</table>
		<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" width="90%"
		  bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="22px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<td width="25%" NOWRAP ALIGN="center"><font color="white">営業所名</font></td>
			<td width="*" NOWRAP ALIGN="center"><font color="white">メールアドレス</font></td>
			<td width="10%" NOWRAP ALIGN="center"><font color="white">受信区分</font></td>
			<td width="10%" NOWRAP ALIGN="center"><font color="white">受信時刻</font></td></tr>
<%
	for xIdx=0 to apintCnt-1
		if apstrData(3,xIdx)="0" then
			xKbnNm="常時"
		else
			xKbnNm="ｺﾒﾝﾄ有時"
		end if
		if xIdx mod 2 = 0 then
			xBgcolor="#ffefd5"
		else
			xBgcolor=MASTER_TABLE_FIELD
		end if
		if Trim(apstrData(4,xIdx)) = "" then
			xJyushinJikoku = "指定無し"
		else
			xJyushinJikoku = Trim(apstrData(4,xIdx))
		end if
%>
		<tr height="22px" bgcolor="<% = xBgcolor %>">
			<td width="25%" NOWRAP ALIGN="left">&nbsp;<%=apstrData(1,xIdx)%></td>
			<td width="*" NOWRAP ALIGN="left">
				&nbsp;<a href="Javascript:ajUpdate('<%=apstrData(0,xIdx)%>','<%=apstrData(2,xIdx)%>')"><%=apstrData(2,xIdx)%></a></td>
			<td width="10%" NOWRAP ALIGN="center">&nbsp;<%=xKbnNm%></td>
			<td width="10%" NOWRAP ALIGN="center">&nbsp;<%=xJyushinJikoku%>&nbsp;</td></tr>
<%
	next
%>	
	</table>
		<input type="hidden" name="hidPhase" value="0"> 
		<input type="hidden" name="hidKigyoCd" value="<%=aplngKigyoCd%>">
		<input type="hidden" name="hidKigyoNm" value="<%=apstrKigyoNm%>">
		<input type="hidden" name="txtMail">
		<input type="hidden" name="selEigyo">
	</form>
</body>
</html>
<%
end sub
%>

<%
Sub asDisplayMsg(pErr)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.8.6 新規作成  by tamura
'************************************************************************
Dim xMsg

	select case pErr
	case else
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select

'HTML作成
%>
<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
		<center><font color="red" ><strong><%=xMsg%></strong></font></center></td></tr>
	</table>
	
</body>
</html>
<%	
end sub
%>
