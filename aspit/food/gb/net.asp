<%@ Language=VBScript %>
<% Response.Buffer = True %>
<%

	dim FSO
	Dim objFS
	Dim objFolder
	Dim WshNetwork
	dim str

	On Error Resume Next

	Set objFS = Server.CreateObject("Scripting.FileSystemObject")
	Set WshNetwork = CreateObject("WScript.Network")

'	WshNetwork.MapNetworkDrive "w:", "\\ntsvf04\yisi",,"aaa\f410",""

'	WshNetwork.RemoveNetworkDrive "w:",true,true

'	Response.Write "エラーコード=[" & err.number & "]" & "エラー=[" & err.description & "]"
	
'	Response.end

    Set oDrives = WshNetwork.EnumNetworkDrives
    Set oPrinters = WshNetwork.EnumPrinterConnections

	Response.Write "<table border=1>"
'    Response.Write  "<tr><td>ドメイン</td><td>" &  WshNetwork.UserDomain & "</td></tr>"
    Response.Write  "<tr><td>コンピュータ名</td><td>" & WshNetwork.ComputerName  & "</td></tr>"
 '   Response.Write  "<tr><td>ユーザー名</td><td>" & WshNetwork.UserName  & "</td></tr>"
    Response.Write  "<tr><td colspan=2>ネットワーク ドライブ割り当て</td>"

	'指定ドライブの存在チェック
	for i = 65 to 90
		if objFS.DriveExists(chr(i)) then
		   Response.Write  "<tr><td>使用中ドライブ</td><td>" & chr(i) & "</td></tr>"
		end if
	next
		
'    For i = 0 to oDrives.Count - 1 Step 2
'       Response.Write  "<tr><td>ドライブ [" & oDrives.Item(i) &"]</td><td>" & oDrives.Item(i+1)   & "</td></tr>"
'    Next
    
'	WshNetwork.RemoveNetworkDrive "w:"
	Response.Write "</table>"




	
	'指定ドライブの存在チェック
'	if not objFS.DriveExists("w") then
'		WshNetwork.MapNetworkDrive "w:", "\\ntsvf04\yisi",,"aaa\f410",""
'	end if

'
'LOGというフォルダの存在チェックをして、なければ作成する。
'
'	If objFS.FolderExists("w:\\tohotest3") Then
'		objFS.DeleteFolder("w:\\tohotest3")
'	End If
'	Set objFolder = objFS.CreateFolder("w:\\tohotest3")
'
'割り当てた共有フォルダを削除する。
'
'	WshNetwork.RemoveNetworkDrive "w:"

	Set WshNetwork = Nothing
	Set objFS = Nothing
'	Set objFolder = Nothing
	Response.end

%>
