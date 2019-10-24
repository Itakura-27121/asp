<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../../TBiz/common/const.asp"-->
<%
'************************************************************************
'*  ファイル名　  : maintenance/fileUpload.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ファイルアップロード処理
'*  備考　　　　　:
'*  更新履歴	  : 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'*  更新履歴	  : 2009/05/11 Rev 9.5.11 ｾﾐﾅｰ案内機能追加  by 大庭
'*  更新履歴	  : Rev 14.5.13 ファイルUL処理不具合対応 by 土井
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache"> 
<meta http-equiv="Cache-Control" content="no-cache"> 
<meta http-equiv="Expires" content="0"> 
<link rel="StyleSheet" type="text/css" href="../common/ss_tbiz.css">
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

	'データベース接続
	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	call cfConnectDatabase
	
	apstrSysDate=cfSetDateTime()
	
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
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim bary
Dim baspObj
Dim cn
Dim xFileData
Dim xFilePath
Dim xPathLength
Dim xIdx
Dim xtempStr

on error resume next

	afFileInsert = false
	
	bary=Request.BinaryRead(Request.TotalBytes)
	
	set baspObj = Server.CreateObject("BASP21")
	
	xFileData=baspObj.FormBinary(bary,"inputFile")
	xFilePath=baspObj.FormFileName(bary,"inputFile",0)
	apChuFlg=baspObj.Form(bary,"hidChuFlg",0)
	
	'Rev 14.5.13 edit ファイル名切り出し不要。
	''取得したﾊﾟｽからﾌｧｲﾙ名を切り出し
    	'xPathLength = Len(xFilePath)
    	'For xIdx = 1 To xPathLength
        '    xtempStr = Right(xFilePath, xIdx)
        '    xtempStr = Left(xtempStr, 1)
        '    If xtempStr = "\" Then
        '        xIdx = xIdx - 1
        '        apstrFileNm = Right(xFilePath, xIdx)
        '        Exit For
        '    End If
        'Next
	apstrFileNm = xFilePath

	'ワークにINSERT
	Set cn=Server.CreateObject ("ADODB.command")
	
	cn.Activeconnection=objConn
	cn.CommandText="INSERT INTO WM_品質管理ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ(SESSIONID,作成日時,ﾌｧｲﾙ名,ﾌｧｲﾙ) VALUES(?,?,?,?)"
	
	cn.Parameters(0).value=session.SessionID 
	cn.Parameters(1).value=apstrSysDate
	if len(xFileData)<> 0 then
		cn.parameters(2).value=apstrFileNm
		cn.Parameters(3).value=xFileData
	else
		cn.parameters(2).value=""
		cn.Parameters(3).value=null
	end if
	cn.execute 
	
    set baspobj=nothing
    
    if err <> 0 then
		call csOutputLogTxt(err.number, "afFileInsert(fileUpload.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_maintenance")	
		call asEditErrorHtml("システムエラー（管理者に連絡してください）")
		exit function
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
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'*  更新履歴  : 2009/05/11 Rev 9.5.11 ｾﾐﾅｰ案内機能追加  by 大庭
'************************************************************************
%>
<% select case trim(apChuFlg) %>
<% case "99999" %>
<body  
onload="parent.frmContent.hidFileInsertTime.value='<%=apstrSysDate%>';
        parent.frmContent.hidFileNm.value='<%=apstrFileNm%>';
        parent.frmContent.submit();">
<% case "0" %>
<body class="subWin" 
onload="parent.frmContent.hidFileInsertTimeChu.value='<%=apstrSysDate%>';
        parent.asjUploadChuFile(3);">
<% case else %>
<body class="subWin" 
onload="parent.frmContent.hidFileInsertTimeSyo.value='<%=apstrSysDate%>';
        parent.frmContent.hidFileNmSyo.value='<%=apstrFileNm%>';
        parent.frmContent.submit();">
<% end select %>  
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
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<body class="subWin" onload="location.href='file.asp?hidMsg=<%=vMsg%>'">
</body>
</html>
<%
end sub
%>