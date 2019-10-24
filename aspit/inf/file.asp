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
'*  ファイル名　  : toukou.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 添付ファイル・インラインフレーム
'*  備考　　　　　: 
'*  更新履歴　　  : 2009/09/10 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<title>ＡＳＰＩＴからのお知らせ</title>
</head>

<%
Dim agstrSessionID          'セッションID
Dim agStrCreateDate         'システム日付
Dim agstrUploadFile()		'ファイル情報配列
Dim agintUploadFileCnt		'ファイル情報数
Dim agstrImageFlg           '画像ファイルフラグ(1:画像ファイル)
Dim agstrPdfFlg             'PDFファイルフラグ(1:PDFファイル)
Dim agstrFileNm             'ファイル名

	call asMain()

    'データベース接続解除
	call cfCloseDatabase
	
Sub asMain()

	'セッションチェック
	if not cfPortalSessionChk then exit sub
	
	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(file.asp):データベース接続エラー " &  err.Description, "Error","inf")
		call asErrorHTML(999)
		exit sub
	end if
	
	'セッションID
	agstrSessionID = Request("hidSessionId")
	'システム日付
	agStrCreateDate = Request("hidCreateDate")
	
	select case CStr(Request("hidPhase"))
	case "2" '削除(新)
		if not afDeleteUploadFileData() then exit sub
	end select
	
	if CStr(Request("hidFileNmOld")) = "" then '新形式
		'ファイル情報取得
		if not afGetWKUploadFileData() then exit sub
	end if
	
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
'*  更新履歴　: 2009/09/10 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim xFileNm
Dim xIdx

	afGetWKUploadFileData = false
	
	xSql = "SELECT ファイル名 "
	xSql = xSql & "FROM WM_ファイルアップロード "
	xSql = xSql & "WHERE SESSIONID=" & agStrSessionId & " AND 作成日時 = " & agStrCreateDate 
	select case cfMkArraySearchData(xSql,agintUploadFileCnt,agstrUploadFile,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetWKUploadFileData(file.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'データ無し
		agintUploadFileCnt = 0
	case SQL_SUCCESS
		for xIdx = 0 to Len(agstrUploadFile(0,0)) - 1 
			if CStr(mid(agstrUploadFile(0,0),Len(agstrUploadFile(0,0))-xIdx,1))="." then
				exit for
			end if
			xFileNm = mid(agstrUploadFile(0,0),Len(agstrUploadFile(0,0))-xIdx,1) & xFileNm
		next
		agstrImageFlg = 0
		agstrPdfFlg = 0
		for xIdx = 0 to UBound(agarrPouUpFileExtentionsImage)
			if LCase(agarrPouUpFileExtentionsImage(xIdx))=LCase(xFileNm) then 
				agstrImageFlg = 1 '画像ファイル
				exit for
			end if
		next
		for xIdx = 0 to UBound(agarrPouUpFileExtentionsPdf)
			if LCase(agarrPouUpFileExtentionsPdf(xIdx))=LCase(xFileNm) then 
				agstrPdfFlg = 1 'PDFファイル
				exit for
			end if
		next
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
'*  更新履歴　: 2009/09/30 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql

on error resume next

	afDeleteUploadFileData = false
	
	objConn.BeginTrans	'トランザクション開始
	
	'【削除】WM_ファイルアップロード
	xSql = "DELETE FROM WM_ファイルアップロード "
	xSql = xSql & "WHERE SESSIONID=" & agStrSessionId & " AND 作成日時 = " & agStrCreateDate

	objConn.EXECUTE xSql
	
	if err<>0 then
	'エラー
		call csOutputLogTxt(err.number, "afDeleteUploadFileData(file.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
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
'*  機能概要　: お知らせ情報表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/28 Rev 9.8.27 新規作成  by M.Iiduka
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
	<tr><td>
	<table width="100%" cellspacing="0" border="0" align="center">
	<% if CStr(Request("hidFileNmOld")) <> "" and CStr(Request("hidPhase")) <> "3" then '旧形式 
		agintUploadFileCnt = 999 %>
		<tr>
		<td width="85px" align="right"><img Src="../image/midashi/tempfile.gif" WIDTH="85" HEIGHT="19"></td>
		<td width="5px"></td>
		<td width="500px">
			<%=Request("hidFileNmOld")%>
			<input type="button" value="削除" name="btnDelete" style="width:55;height:19;font-size:12;"
			onClick="frmFile.hidPhase.value=3;frmFile.submit();parent.frmToukou.hidFileRealOld.value=''">
		</td>
		<td>&nbsp;</td>
		</tr>
	<% else %>
		<% if CInt(agintUploadFileCnt) > 0 then %>
			<tr>
		    <td width="85px" align="right"><img Src="../image/midashi/tempfile.gif" WIDTH="73" HEIGHT="17"></td>
			<td width="5px"></td>
			<td width="500px">
				<%=agstrUploadFile(0,0)%>
				<input type="button" value="削除" style="width:55;height:19;font-size:13;"
				onClick="frmFile.hidPhase.value=2;frmFile.submit();" name="btnDelete">
			</td>
			<td>&nbsp;</td>
		    </tr>
		<% else %>
			<tr>
		    <td width="85px" align="right"><img Src="../image/midashi/tempfile.gif" WIDTH="73" HEIGHT="17"></td>
			<td width="5px"></td>
			<td width="600px">
					<input type="file" name="filSansho" width="240px" size="60">
					<input type="button" value="クリア" onClick="frmFile.hidPhase.value=0;frmFile.submit();" name="btnClear"
					 style="width:55;height:19;font-size:13;">
			</td>
			<td>&nbsp;</td>
		    </tr>
		<% end if %>
	<% end if %>
    </table>
	</td></tr>
	<tr><td width="100%">&nbsp;</td></tr>
	<input type="hidden" name="hidImageFlg" value=<%=agstrImageFlg%>>
	<input type="hidden" name="hidPdfFlg" value=<%=agstrPdfFlg%>>
	<input type="hidden" name="hidSessionId" value="<%=agStrSessionId%>">
	<input type="hidden" name="hidCreateDate" value="<%=agStrCreateDate%>">
	<input type="hidden" name="hidToukouNo" value="<%=Request("hidToukouNo")%>">
	<input type="hidden" name="hidUploadFileCnt" value="<%=agintUploadFileCnt%>">
</table>
</form>
<form action="file.asp" method="post" name="frmFile" target="ifra_File">
	<input type="hidden" name="hidSessionId" value="<%=agStrSessionId%>">
	<input type="hidden" name="hidCreateDate" value="<%=agStrCreateDate%>">
	<input type="hidden" name="hidPhase" value=0>
	<input type="hidden" name="hidFileNmOld" value="<%=Request("hidFileNmOld")%>">
	<input type="hidden" name="hidFileRealOld" value="<%=Request("hidFileRealOld")%>">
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
'*  更新履歴　: 2009/09/10 Rev 9.8.27 新規作成  by M.Iiduka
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
	<table width="750px" cellspacing="0" cellpadding="0" border="0"><tr><td>
		<tr><td>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		<tr><td>&nbsp;</td></tr>
		</table>
		</td></tr>
		<form action="fileupload.asp" method="POST" name="frmUpLoad" enctype="multipart/form-data">
		<input type="hidden" name="hidUploadFileCnt" value=999>
		</form>
	</table>
	</body>
	</html>
	<% 

End sub
%>

