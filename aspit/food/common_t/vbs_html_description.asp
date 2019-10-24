<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common_t/include_core.asp"-->
<%
'************************************************************************
'*  モジュール名    : vbs_html_description.asp
'*  機能概要        : 項目説明用HTML(ajax)
'*  備考            : ★★★ 注意事項 ★★★
'*                  : Ajax化に伴い、大きく実装が変わっています。
'*                  : 項目説明の内容はdescription配下にtxtファイルを配置してください。
'*  更新履歴        : Rev 14.7.7   Ajax化対応 by 吉村
'*                  : Rev 14.7.8   description分割 by 吉村
'*                  : Rev 14.7.10  INCLUDE変更 by 吉村
'************************************************************************
Dim apstrKeyId
Dim apstrSecond
Dim apstrResult
	apstrKeyId = Request("strKeyId")
	apstrSecond = Request("strSecond")
	
	Call asMain()
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	Response.Write apstrResult
	
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.8   新規作成 by 吉村
'************************************************************************
	Const ForReading	= 1 '読み込み
	Dim objFSO
	Dim objFile
	Dim xFilePath
	
On Error Resume Next
	
	xFilePath = Server.MapPath(LOAD_MAPPATH) & "\food\common_t\description\" & apstrKeyId & ".txt"
	
	Set objFSO = CreateObject("Scripting.FileSystemObject")
	If Not objFSO.FileExists(xFilePath) Then
		apstrResult = ""
		apstrResult = apstrResult & "<div style=""width:500px;height:80px;"">"
		apstrResult = apstrResult & "<img src=""" & G_CON_IMG_BTN_CLOSE_LAYER & """ alt=""閉じる"" title=""閉じる"" class=""img_button img_right PopupCloser"">"
		apstrResult = apstrResult & "<div class=""divTitleBox1""><div class=""divTitleBox2""><div class=""divTitleBox3"">項目説明</div></div></div>"
		apstrResult = apstrResult & "<div class=""divDescriptionFrame"" style=""margin-top: 10px;"">ヘルプを参照してください。</div>"
		apstrResult = apstrResult & "<!-- [" & apstrKeyId & "] -->"
		apstrResult = apstrResult & "</div>"
		Exit Sub
	End If
	Set objFile = objFSO.OpenTextFile(xFilePath, ForReading)
	If err <> 0 Then
		apstrResult = xFilePath & ":" & Err.Number & ":" & Err.Description
		Exit Sub
	End If
	
	apstrResult = objFile.ReadAll
	If err <> 0 Then
		apstrResult = xFilePath & ":" & Err.Number & ":" & Err.Description
		Exit Sub
	End If
	If apstrResult <> "" Then
		apstrResult = Replace(apstrResult, "%SECOND%", apstrSecond)
		apstrResult = Replace(apstrResult, "%G_CON_IMG_BTN_CLOSE_LAYER%", G_CON_IMG_BTN_CLOSE_LAYER)
		apstrResult = Replace(apstrResult, "%MASTER_TABLE_TITLE%", MASTER_TABLE_TITLE)
		apstrResult = Replace(apstrResult, "%MASTER_TABLE_FIELD%", MASTER_TABLE_FIELD)
	End If
	
	objInFile.Close
	Set objFile = Nothing
	Set objFSO = Nothing
End Sub
%>
