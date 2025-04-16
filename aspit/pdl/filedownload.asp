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
'*  ファイル名  : filedownload.asp
'*  機能概要    : ファイル操作
'*  備考        : 
'*  更新履歴    : Rev 9.9.14   新規作成  by M.Iiduka
'*              : Rev 25.2.7   V2A9-1196 TOPページのダウンロードに動画を上げてほしい (help-13000)  by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<title>添付ファイル</title>
</head>

<BODY>
<%
	
	'ダウンロード
	call asDownload

sub asDownload()
'************************************************************************
'*  関数名      : asDownload()
'*  機能概要    : ダウンロード
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 9.9.14   新規作成  by M.Iiduka
'*              : Rev 25.2.7   V2A9-1196 TOPページのダウンロードに動画を上げてほしい (help-13000)  by 吉村
'************************************************************************
Dim FileNm			'ダウンロード対象ファイル名
Dim Buffer
Dim FSO				'FileSystemObject
Dim xSql
Dim objBASP
Dim xFileName
Dim xBinaryData
Dim xBufferSize
Dim xOffset

	'セッションチェック
	if not cfPortalSessionChk then exit sub

	on error resume next

	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(filedownload.asp):データベース接続エラー " &  err.Description, "Error","pdl")
		exit sub
	end if

	if CStr(Request("hidGamenFlg")) = "0" then
		xSql = "SELECT ファイル FROM M_ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ "
		xSql = xSql & "WHERE 投稿番号='" & Request("hidToukouNo") & "' "
		xSql = xSql & "AND ﾌｧｲﾙ名 = '" & Request("hidFileNm") & "'"
	else
		xSql = "SELECT ファイル "
		xSql = xSql & "FROM WM_ファイルアップロード "
		xSql = xSql & "WHERE SESSIONID = '" & Request("hidSessionId") & "' AND 作成日時 = '" & Request("hidCreateDate") & "' "
		xSql = xSql & "AND ﾌｧｲﾙ名 = '" & Request("hidFileNm") & "'"
	end if
	
	Set objRs = objConn.Execute(xSql)

	Response.Expires = 0
	Response.Buffer = TRUE
	Response.Clear

	xFileName = request("hidFileNm")
    'ファイルデータをバイナリで読み込み
    xBinaryData = objRs("ファイル")
    
    Set objBASP = Server.CreateObject("BASP21")
    Response.ContentType = "application/octet-stream;name=" & xFileName
    Response.AddHeader "Content-Disposition","attachment;filename=" & xFileName
    Response.AddHeader "Content-Length", (UBound(xBinaryData)+1)
    '4MBを超える場合は小分け(4MBを超えない容量)に分けて都度都度Flushで出力する
    If (UBound(xBinaryData)+1) < 4000000 Then
        Response.BinaryWrite xBinaryData
    Else
        '-- 3900000 バイトづつ出力
        xBufferSize = 3900000
        For xOffset = 0 To UBound(xBinaryData) Step xBufferSize
            '-- バッファに出力
            Response.BinaryWrite objBASP.MidB(xBinaryData, xOffset, xBufferSize)
            Response.Flush()
        Next
    End If
    Set objBASP=nothing
	Set objRs=nothing
	
	'データベース接続解除
	call cfCloseDatabase
	
    Response.End
end sub
%>