<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : FileDL.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 
'*  備考          : 作成したファイルのDLを行う
'*  更新履歴      : 2010/01/15 Rev 10.1.13 新規作成 by 池松
'*                : Rev 19.1.25 No.18_058 食の安心の改善要件(s-902) ファイルダウンロード時にsubmitが複数回走る不具合の修正 by 藤本
'************************************************************************

call asMain()


sub asMain()

	Dim ReadDirectory	'読み込みファイル格納ディレクトリ
	Dim FileNm
	Dim objBASP
	Dim Buffer
	Dim FSO				'FileSystemObject

	ReadDirectory = Request("hidOutPutPath")
	FileNm = Request("hidOutPutFile")

	Set FSO = CreateObject("Scripting.FileSystemObject")
	If not FSO.FileExists(ReadDirectory & FileNm) Then
		Response.Write Err.Description
	End If
	
	Set objBASP = Server.CreateObject("BASP21")
	Buffer = objBASP.BinaryRead(ReadDirectory & FileNm)
	
	Response.Buffer = TRUE
	Response.Clear
	
	If InStr(Request.ServerVariables("HTTP_USER_AGENT"), " MSIE 5.5;") > 0 Then
	'IE 5.5 の場合の回避策
		Response.ContentType = "application/octet-stream-dummy"
	Else
	'その他のブラウザ
		Response.ContentType = "application/octet-stream"
	End If
	
	Response.AddHeader "content-disposition", "attachment;filename=メニュー別商品情報" & Right(FileNm, 4)
	Response.BinaryWrite Buffer
	'FSO.deleteFile ReadDirectory & FileNm

	Set objBASP = Nothing
	Response.Flush 
	
	Set FSO = Nothing
	Response.Clear 
	'Response.Buffer = False	
end sub
%>