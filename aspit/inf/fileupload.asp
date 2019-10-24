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
'*  ファイル名　  : fileupload.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ファイル操作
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
<script Language="JavaScript">
<!--
history.forward();
-->
</script>
</head>
<%

	Dim apstrSysDate
	Dim apstrFileNm
	Dim apChuFlg
	
	call Main

sub Main()	

	'セッションチェック
	if not cfPortalSessionChk then exit sub
	
	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(fileupload.asp):データベース接続エラー " &  err.Description, "Error","inf")
		exit sub
	end if
		
	'ファイルをワークに登録
	if afFileInsert() = false then
		exit sub
	end if
	
	call asEditSetHtml()
		
	call cfCloseDatabase

end sub    

%>
<%
function afFileInsert()
'************************************************************************
'*  関数名　　: afFileInsert() 
'*  機能概要　: ファイルをワークに登録
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim bary
Dim baspObj
Dim cn
Dim xFileData
Dim xFilePath
Dim xPathLength
Dim xIdx
Dim xtempStr
Dim xSessionId
Dim xCreateDate

on error resume next

	afFileInsert = false
	
	bary=Request.BinaryRead(Request.TotalBytes)
	
	set baspObj = Server.CreateObject("BASP21")
	
	xFileData=baspObj.FormBinary(bary,"filSansho")
	xFilePath=baspObj.FormFileName(bary,"filSansho",0)
	
	xSessionId=baspObj.Form(bary,"hidSessionId",0)    'セッションID
	xCreateDate=baspObj.Form(bary,"hidCreateDate",0)  '作成日時
	
	'取得したﾊﾟｽからﾌｧｲﾙ名を切り出し
    xPathLength = Len(xFilePath)
    For xIdx = 1 To xPathLength
        xtempStr = Right(xFilePath, xIdx)
        xtempStr = Left(xtempStr, 1)
        If xtempStr = "\" Then
            xIdx = xIdx - 1
            apstrFileNm = Right(xFilePath, xIdx)
            Exit For
        End If
    Next

	if len(xFileData)<> 0 then
		'ワークにINSERT
		Set cn=Server.CreateObject ("ADODB.command")
	
		cn.Activeconnection=objConn
		cn.CommandText="INSERT INTO WM_ファイルアップロード(SESSIONID,作成日時,ﾌｧｲﾙ名,ﾌｧｲﾙ) VALUES(?,?,?,?)"
	
		cn.Parameters(0).value=replace(xSessionId,"'","")
		cn.Parameters(1).value=replace(xCreateDate,"'","")
		cn.Parameters(2).value=apstrFileNm
		cn.Parameters(3).value=xFileData
		cn.execute 
	
		set baspobj=nothing
    
		if err <> 0 then
			call csOutputLogTxt(err.number, "afFileInsert(fileUpload.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")	
			call asEditErrorHtml("システムエラー（管理者に連絡してください）")
			exit function
		end if
	else
		set baspobj=nothing
	end if
	
	afFileInsert = true

end function
%>
<%
sub asEditSetHtml()
'************************************************************************
'*  関数名　　: asEditSetHtml() 
'*  機能概要　: 元画面へ戻るHTML作成
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
%>
<body onload="parent.frmToukou.hidFileNm.value='<%=apstrFileNm%>';parent.frmToukou.submit();">
</body>
</html>
<%
end sub
%>
<%
sub asEditErrorHtml(ByVal vMsg)
'************************************************************************
'*  関数名　　: asEditErrorHtml() 
'*  機能概要　: エラー画面表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
%>
<body class="subWin" onload="location.href='file.asp?hidMsg=<%=vMsg%>'">
</body>
</html>
<%
end sub
%>