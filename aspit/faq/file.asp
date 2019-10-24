<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : file.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 添付ファイル・インラインフレーム
'*  備考　　　　　: 
'*  更新履歴　　  : 2009/08/27 Rev 9.8.27 新規作成		by M.Iiduka
'*  　　　　　　  : 2009/09/11 Rev 9.9.11 FAQ用に変更	by Seike
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<title>FAQ</title>
</head>

<%
Dim agstrSessionID          'セッションID
Dim agStrCreateDate         'システム日付
Dim agstrUploadFile()		'ファイル情報配列
Dim agintUploadFileCnt		'ファイル情報数
Dim agstrFileNm             'ファイル名
'Rev9.9.11
Dim agstrQID				'問合せID
'by Seike

	call asMain()

    'データベース接続解除
	call cfCloseDatabase
	
Sub asMain()

	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub

	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(file.asp):データベース接続エラー " &  err.Description, "Error","FAQ")
		call asErrorHTML(999)
		exit sub
	end if

	'セッションID
	agstrSessionID = Request("hidSessionId")
	'システム日付
	agStrCreateDate = Request("hidCreateDate")
	'問合せID
	agstrQID = Request("hidID")

	select case CStr(Request("hidPhase"))
	case "2" '削除(新)
		if not afDeleteUploadFileData() then exit sub
	end select
	
	'ファイル情報取得
	if not afGetWKUploadFileData() then exit sub

	'登録画面表示
	call asHTML()
	
End Sub
%>
<%
Function afGetWKUploadFileData()
'************************************************************************
'*  関数名　　: Function afGetWKUploadFileData() 
'*  版数　　　: 001
'*  機能概要　: ファイル情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/27 Rev 9.8.27 新規作成		by M.Iiduka
'*  　　　　　: 2009/09/11 Rev 9.9.11 FAQ用に変更	by Seike
'************************************************************************
Dim xSql
Dim xFileNm
Dim xIdx

	afGetWKUploadFileData = false
	
	if agStrCreateDate<>"" then
		xSql = "SELECT ファイル名 "
		xSql = xSql & "FROM WM_ファイルアップロード "
		xSql = xSql & "WHERE SESSIONID=" & agStrSessionId & " AND 作成日時 = " & agStrCreateDate
	else
		xSql = "SELECT ファイル名 "
		xSql = xSql & "FROM KN_回答 "
		xSql = xSql & "WHERE 問合ID = " & Request("hidID")
	end if
	
	select case cfMkArraySearchData(xSql,agintUploadFileCnt,agstrUploadFile,false)
	case SQL_NG	'エラー
		call csOutputLogTxt(err.number, "afGetWKUploadFileData(file.asp):" & err.Description & "【SQL】" & xSql, "Error","FAQ")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE	'データ無し
		agintUploadFileCnt = 0
	case SQL_SUCCESS	'成功
		agstrFileNm = agstrUploadFile(0,0)
	end select
	afGetWKUploadFileData = true
End Function
%>
<%
Function afDeleteUploadFileData()
'************************************************************************
'*  関数名　　: Function afDeleteUploadFileData() 
'*  版数　　　: 001
'*  機能概要　: ファイル削除
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/27 Rev 9.8.27 新規作成		by M.Iiduka
'*  　　　　　: 2009/09/11 Rev 9.9.11 FAQ用に変更	by Seike
'************************************************************************
Dim xSql

on error resume next

	afDeleteUploadFileData = false

	objConn.BeginTrans	'トランザクション開始

	'【削除】
	xSql = "DELETE FROM WM_ファイルアップロード "
	xSql = xSql & "WHERE SESSIONID=" & agStrSessionId & " AND 作成日時 = " & agStrCreateDate

	objConn.EXECUTE xSql
	
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afDeleteUploadFileData(file.asp):" & err.Description & "【SQL】" & xSql, "Error","FAQ")
		call asErrorHTML(99)
		objConn.RollbackTrans 'ロールバック
		exit function
	end if
	
	objConn.CommitTrans 'コミット

	afDeleteUploadFileData = true

End Function
%>
<%
Sub asHTML()
'************************************************************************
'*  関数名　　: asHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/27 Rev 9.8.27 新規作成		by M.Iiduka
'*  　　　　　: 2009/09/11 Rev 9.9.11 FAQ用に変更	by Seike
'************************************************************************
%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
<body style="margin:0px;">
<!-- 処理ﾎﾞﾀﾝ -->
<%'ファイルアップロード用FORM%>
<form action="fileupload.asp" method="POST" name="frmUpLoad" enctype="multipart/form-data">
	<table cellspacing="0" cellpadding="0" border="0" width="750px">
		<tr>
			<td>
				<table width="100%" cellspacing="0" border="0" align="center">
					<% if CInt(agintUploadFileCnt) > 0 then %>
					<tr>
						<td WIDTH="133px" align="right"><img Src="../image/midashi/tempfile.gif" WIDTH="73" HEIGHT="17"></td>
						<td width="40px"></td>
						<td width="500px">
							<%=agstrUploadFile(0,0)%>
							<input type="button" value="削除" onClick="frmFile.hidID.value=<%=agStrQId%>;frmFile.hidPhase.value=2;frmFile.submit();" name="btnDelete">
						</td>
						<td>&nbsp;</td>
					</tr>
					<% else %>
					<tr>
						<td WIDTH="133px" align="right"><img Src="../image/midashi/tempfile.gif" WIDTH="73" HEIGHT="17"></td>
						<td width="40px"></td>
						<td width="600px">
							<input type="file" name="filSansho" width="240px" height="15" size="60">
							<input type="button" value="クリア" onClick="frmFile.hidPhase.value=0;frmFile.submit();" name="btnClear">
						</td>
						<td>&nbsp;</td>
					</tr>
					<% end if %>
				</table>
			</td>
		</tr>
		<tr>
			<td width="100%">&nbsp;</td>
		</tr>
			<input type="hidden" name="hidSessionId" value="<%=agStrSessionId%>">
			<input type="hidden" name="hidCreateDate" value="<%=agStrCreateDate%>">
			<input type="hidden" name="hidToukouNo" value="<%=Request("hidToukouNo")%>">
			<input type="hidden" name="hidUploadFileCnt" value="<%=agintUploadFileCnt%>">
	</table>
</form>
<form action="file.asp" method="post" name="frmFile" target="ifra_File">
	<input type="hidden" name="hidSessionId" value="<%=agStrSessionId%>">
	<input type="hidden" name="hidCreateDate" value="<%=agStrCreateDate%>">
	<input type="hidden" name="hidPhase" value="0">
	<input type="hidden" name="hidID" value="<%=agStrQId%>">
</form>
</body>
</html>
<% 
End sub
%>
<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/27 Rev 9.8.27 新規作成  by M.Iiduka
'*  　　　　　: 2009/09/11 Rev 9.9.11 FAQ用に変更	by Seike
'************************************************************************
Dim apstrMsg

	select case apintError
	case 999
		apstrMsg = "データベース接続に失敗しました"
	case 99
		apstrMsg = "ファイルアップロードはできません"
	end select	
	
	%>
	<body style="margin:0px;">
	<table width="750px" cellspacing="0" cellpadding="0" border="0">
		<tr>
			<td>
				<tr>
					<td>
						<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
							<tr align="center">
								<td NOWRAP align="center">
									<center>
										<font color="red"><strong><%=apstrMsg%></strong></font>
									</center>
								</td>
							</tr>
							<tr>
								<td>
									&nbsp;
								</td>
							</tr>
						</table>
					</td>
				</tr>
				<form action="fileupload.asp" method="POST" name="frmUpLoad" enctype="multipart/form-data">
					<input type="hidden" name="hidUploadFileCnt" value="999">
				</form>
			</td>
		</tr>
	</table>
	</body>
	</html>
<% 
End sub
%>