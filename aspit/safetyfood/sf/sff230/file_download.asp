<%@ Language=VBScript %>
<% Option Explicit %>
<!-- file_download.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : file_download.asp
'*  機能概要    : ファイルのダウンロードダイアログを開く
'*  備考        :
'*  更新履歴    : Rev 12.11.6 新規作成 by 神田
'************************************************************************
Dim objBASP
Dim xFileName
Dim xFilePath

	Set objBASP = Server.CreateObject("BASP21")
	
	xFileName = Trim(CStr(Request("hidFileName")))
	xFilePath = Trim(CStr(Request("hidFilePath"))) & "\" & xFileName
	If CStr(Trim(Request("hidExcelDownloadFlag"))) = "1" Then
		'エクセルダウンロードの場合
		xFileName = "見積CSV編集用Excel.xls"
		xFilePath = Server.MapPath(LOAD_MAPPATH) & "\safetyfood\sf\sff230\" & xFileName
		Dim objFso
		Set objFso = CreateObject("Scripting.FileSystemObject")	
		'ﾌｫｰﾏｯﾄﾌｧｲﾙが存在しない場合
		If Not objFso.FileExists(xFilePath) then%>
			<script type="text/javascript">
			<!--
				alert('ファイルが存在しません');
			// -->
			</script>
<%			Response.End()
		End If
		Set objFso = Nothing
	End If
	
	'HTTPレスポンスの生成
	Response.Clear()
	Response.ContentType = "application/octet-stream"
	Response.AddHeader "Content-disposition", "attachment; filename=""" & xFileName & """"
	Response.BinaryWrite objBASP.BinaryRead(xFilePath)

	Set objBASP = Nothing
	
	Response.End()
%>
