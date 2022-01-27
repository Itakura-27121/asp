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
'*  ファイル名  : fileupload.asp
'*  機能概要    : ファイル操作
'*  備考        : 
'*  更新履歴    : 2009/09/16 Rev 9.9.14 新規作成  by M.Iiduka
'*              : Rev 22.1.27  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<title>アップロード</title>
<script Language="JavaScript">
<!--
history.forward();
-->
</script>
</head>
<%
	Dim apstrFileNm
	Dim agstrSessionID          'セッションID
	Dim agStrCreateDate         'システム日付
	
	call Main

sub Main()	

	'セッションチェック
	if not cfPortalSessionChk then exit sub
	
	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(fileupload.asp):データベース接続エラー " &  err.Description, "Error","pdl")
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
'*  関数名      : afFileInsert() 
'*  機能概要    : ファイルをワークに登録
'*  引数        : なし
'*  戻り値      : true 成功； false 失敗
'*  備考        :
'*  更新履歴    : 2009/09/16 Rev 9.9.14 新規作成  by M.Iiduka
'*              : Rev 22.1.27  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim bary
Dim baspObj
Dim cn
Dim xFileData
Dim xFilePath
Dim xIdx

on error resume next

	afFileInsert = false
	
	bary=Request.BinaryRead(Request.TotalBytes)
	
	set baspObj = Server.CreateObject("BASP21")
	
	xFileData=baspObj.FormBinary(bary,"filSansho")
	xFilePath=baspObj.FormFileName(bary,"filSansho",0)
	
	agstrSessionID=baspObj.Form(bary,"hidSessionId",0)    'セッションID
	agStrCreateDate=baspObj.Form(bary,"hidCreateDate",0)  '作成日時
	
	'取得したﾊﾟｽからﾌｧｲﾙ名を切り出し
    'call csOutputLogTxt(err.number, "afFileInsert(fileupload.asp):xFilePath=" & xFilePath, "Debug","pdl")
    xIdx = InstrRev(xFilePath, "\")
    If xIdx > 0 Then
        apstrFileNm = Mid(xFilePath, xIdx + 1)
    Else
        apstrFileNm = xFilePath
    End If
    'call csOutputLogTxt(err.number, "afFileInsert(fileupload.asp):apstrFileNm=" & apstrFileNm, "Debug","pdl")

	if len(xFileData)<> 0 then
		'ワークにINSERT
		Set cn=Server.CreateObject ("ADODB.command")
	
		cn.Activeconnection=objConn
		cn.CommandText="INSERT INTO WM_ファイルアップロード(SESSIONID,作成日時,ﾌｧｲﾙ名,ﾌｧｲﾙ) VALUES(?,?,?,?)"
	
		cn.Parameters(0).value=replace(agstrSessionID,"'","")
		cn.Parameters(1).value=replace(agStrCreateDate,"'","")
		cn.Parameters(2).value=apstrFileNm
		cn.Parameters(3).value=xFileData
		cn.execute 
	
		if err <> 0 then
			call csOutputLogTxt(err.number, "afFileInsert(fileUpload.asp):" & err.Description & "【SQL】" & cn.CommandText, "Error","pdl")
			call asEditErrorHtml()
			set baspobj=nothing
			exit function
		end if
	end if
	set baspobj=nothing
	
	afFileInsert = true

end function
%>
<%
sub asEditSetHtml()
'************************************************************************
'*  関数名　　: asEditSetHtml() 
'*  機能概要　: 元画面再表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴  : 2009/09/16 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
%>
<body onload="frmFile.submit();">
<form action="file.asp" method="post" name="frmFile" target="_self">
	<input type="hidden" name="hidSessionId" value="<%=agstrSessionID%>">
	<input type="hidden" name="hidCreateDate" value="<%=agStrCreateDate%>">
<form>
</body>
</html>
<%
end sub
%>
<%
sub asEditErrorHtml()
'************************************************************************
'*  関数名      : asEditErrorHtml() 
'*  機能概要    : エラー画面表示
'*  引数        : なし
'*  備考        :
'*  更新履歴    : 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'*              : Rev 22.1.27  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<body class="subWin" onload="location.href='file.asp?hidPhase=9'">
</body>
</html>
<%
end sub
%>