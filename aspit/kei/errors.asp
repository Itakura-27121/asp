<%@ LANGUAGE = VBSCRIPT %>
<% Response.Buffer = True %>

<!-- #include file="./BizCommon.inc" -->
<!-- #include file="./Bizfunc.inc" -->

<%

Dim ErrNo  ' エラー番号
Dim Msg    ' 追加メッセージ

'ロギングＣＯＭ用--Start
Dim LogonID '認証ＩＤ

'オブジェクト生成（最初の一回だけ）
if vartype(Session("objWebAudit")) = 0 then
	Set Session("objWebAudit") = Server.CreateObject("BZWebAudit.BZLogging")
end if	

'ログオンＩＤのセット
if Session("LogonID") = "" then
	LogonID = Session("UserID")
else
	LogonID = Session("LogonID")
end if	
'ロギングＣＯＭ用--End

ErrNo = Request("ErrorNo")
Msg = Request("Msg")
AppID = Request("AppID")

If ErrNo = "" Then
	ErrNo = Session("ErrorID")
	Msg = Session("ErrorMsg")
End If

'WebEDI＆基本 TG 専用
if Session("Error") <> "" then
	Msg = "【詳細情報】" & Msg & " " & Session("Error") & ":" & Session("ErrorDescription")
end if
if Session("ErrorSQL") <> "" then
	Msg = Msg & " SQL= " & Session("ErrorSQL")
end if

Session("ErrorID") = ""
Session("ErrorMsg") = ""

' 機能 : エラー画面を出力する。
' 引数 : intErrorNo   : エラー番号
'      : strMsg       : エラーメッセージ以外に表示するメッセージ
'      : AppID	      : アプリケーションID
' 戻り値 : なし
Sub DisplayError( intErrorNo, strMsg, AppID )
	Dim objErr
	Dim ErrMsg
	Dim objFS
	Dim objFile

	Set objErr = Server.CreateObject("BizCommon.Errors")
	If ErrFileName = "" Then
		'エラーファイル名がなければ省略時のファイルを使用
		objErr.FileName = Application("strErrFileName")
	Else
		objErr.FileName = ErrFileName
	End If
	If ErrNo <> "" Then
		'エラー番号があれば、対応するメッセージを取得
		ErrMsg = objErr.GetErrMsg(CStr(ErrNo))
	End If
	Set objErr = Nothing

	'ログ出力
	If AppID <> "" Then
		WriteLog AppID,"",intErrorNo,strMsg
	End If

	Response.Clear
	Response.Write "<!DOCTYPE HTML PUBLIC ""-//W3C//DTD HTML 3.2//EN"">" & vbCrLf
	Response.Write "<HTML>" & vbCrLf
	Response.Write "<HEAD>" & vbCrLf
	Response.Write "<META HTTP-EQUIV=""Content-Type"" NAME="""" CONTENT=""text/html; charset=x-sjis"">" & vbCrLf
	Response.Write "<TITLE>Error</TITLE>" & vbCrLf
	Response.Write "</HEAD>" & vbCrLf

    ' 本文の出力
    Response.Write "<CENTER><font size=""+1"">" & vbCrLf
    Response.Write "<BR>" & "エラー" & intErrorNo & ":" & ErrMsg & "<BR>" & vbCrLf
	Response.Write "<BR>" & strMsg & "<BR>" & vbCrLf
    Response.Write "</font><CENTER><BR><BR>" & vbCrLf

    ' アンカーの出力
	Response.Write "<CENTER>" & vbCrLf
	Response.Write "<TABLE>" & vbCrLf
	Response.Write "<TD>&nbsp;<A HREF=""javascript:void(0);"" onClick=""history.back();return false;"">前のページに戻る</A>&nbsp;</TD>" & vbCrLf
	Response.Write "</TABLE>" & vbCrLf
	Response.Write "</CENTER>" & vbCrLf

    ' フッタの出力
	Response.Write "</BODY>" & vbCrLf
	Response.Write "</HTML>" & vbCrLf
	Response.Flush
	Response.End

End Sub
'ロギングＣＯＭに書き出し
Session("objWebAudit").LogMsg cstr(AppID),Session.SessionID,Session("UserID"),Session("BeforeURL"),9,0,cstr(ChangeForDB(Msg))

DisplayError ErrNo,Msg,AppID

%>
