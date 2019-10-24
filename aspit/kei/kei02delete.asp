<%@ LANGUAGE="VBscript" %>
<% Option Explicit %>


<%
'-------------------------------------------------------------------------------
' タイトル  ：添付ファイルの削除（掲示板）
' ファイル名：KEI01Delete.asp
' 処理内容  ：ファイルを（画面から）削除する
' 備考      ：
' 著作権    ：All Rights Reserved. Copyright (C) 2001 日本ユニシス株式会社
'-------------------------------------------------------------------------------
%>
<HTML>
<HEAD>
<META http-equiv="Content-Type" content="text/html; charset=shift_jis">
<META name="GENERATOR" content="UNISYS Bizaction 2.11">
<LINK REL=stylesheet TYPE="text/css" HREF="../enquete.css">
</HEAD>
<%
    Const CL_SelfName  = "KEI02Delete.asp"         ' 当該ファイル名
    Const CL_ReturnURL = "KEI02Enquete.asp"        ' 戻り先ＵＲＬ

    Dim strCommand                              ' 処理内容
    Dim strUploadPath                           ' アップロード先
    Dim strFolderName                           ' アップロードするフォルダ名
    Dim objNTFile                               ' ファイル転送ＯＢＪ
    Dim intIndex                                ' インデックス
    Dim strFormData                             ' フォームデータ
    Dim vntFormNames                            ' フォームデータの名前
    Dim strFile
'    Dim strFolder
    Dim strTemp
Dim strTarget
Dim aDeleteTarget
Dim nLimit

    '*** 初期設定 ***
    On Error Resume Next
    Err.Clear
    vntFormNames = array("text1","KigenNen","KigenTuki","KigenHi","textarea1", "text3", "radiobtn1")    

    '*** 処理内容の取得 ***
    strCommand = Trim(Request.QueryString("command"))
    strTarget = Trim(Request.QueryString("target"))
    strFolderName = session("TempFolderName")

    '*** NTFileオブジェクトを生成 ***
    Set objNTFile = Server.CreateObject("IBFT.NTFile")

    '*** サブミット用のフォームを生成
    Response.Write "<FORM NAME=""mainForm2"" METHOD=""POST"" ACTION=""" _
                   & CL_ReturnURL & "?command=REFRESH&TempFolder=" _
                   & strFolderName & """>" & vbLf

    '*** 各フィールドを取り出す ***
    '***（取り出す順番が重要らしいので vntFormNames の設定は慎重に) ***
    For intIndex = 0 To Ubound(vntFormNames)
        objNTFile.FormName = CStr( vntFormNames(intIndex) )
        strFormData = objNTFile.GetFormData

        '*** フォームのデータをセット ***
        Response.Write "<INPUT TYPE=""hidden"" " & _
                              "NAME=""" & vntFormNames(intIndex) & """ " & _
                              "VALUE=""" & strFormData & """>" & vbLf
    Next

	Set objNTFile     = Nothing

	if strTarget = "delete1" then
	%>
		<INPUT type="hidden" name="deleteBack1" value="true">
	<%
	end if

	if strTarget = "delete2" then
	%>
		<INPUT type="hidden" name="deleteBack2" value="true">
	<%
	end if

    Response.Write "</FORM>" & vbLf

    '*** 画面切り替え
    Response.Write "<BODY>" + vbLf & _
                   "<SCRIPT LANGUAGE=""JavaScript"">" & vbLf & _
                   "window.document.mainForm2.submit();" & vbLf & _
                   "</SCRIPT>" & vbLf & _
                   "</BODY>" & vbLf
%>
</HTML>
