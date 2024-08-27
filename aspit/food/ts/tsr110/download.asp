<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>


<!--▼エラー表示用-->



<%
	'--------------------------------------------------
	' ダウンロード処理
	'--------------------------------------------------
	'ダウンロードできるかの確認
    Dim xStrCsv
    Dim xHeader

    Response.Expires = 0
    Response.Buffer = true
    Response.Clear
 	Response.AddHeader "Content-Disposition","filename=" & "test" & ".csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"
	
	'ﾍｯﾀﾞｰ出力
    xHeader="test1"
    xstrCsv = xHeader & VbNewLine
    Response.Write xstrCsv 
	Response.flush
        
    Response.End


%>