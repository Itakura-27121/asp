<%@ Language=VBScript %>
<% Option Explicit %>
<!-- downloadAjax_StatusCheck.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf060/include_ajax.asp"-->
<%
'************************************************************************
'*  ファイル名		: downloadAjax_StatusCheck.asp
'*  機能概要		: ダウンロードの処理状況を読み込む
'*  備考			: 
'*  更新履歴        : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
Dim xStatus
Dim xPath
Dim xFileName
Dim xDBResult
Dim xParameterList

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfValidateSessionConnection()) Then
        Response.End
    End If

	'パラメータ取得
	apstrWorkCreateDate			= Trim(CStr(Request("strCreateDate")))
	
    'DB接続
    If cfConnectDatabase Then
        Set xParameterList = New ParameterList
	    '処理率情報取得
	    xStr = ""
	    xStr = xStr & "SELECT"
	    xStr = xStr & " 処理率"
	    xStr = xStr & ",ﾌｧｲﾙ名"
	    xStr = xStr & ",保存先ﾊﾟｽ"
	    xStr = xStr & " FROM WT_処理状況2"
	    xStr = xStr & " WHERE SESSIONID = ?"
	    xStr = xStr & " AND 作成日時 = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)	

        Set xDBResult = cfSelectArrayData(xStr, xParameterList, "(downloadAjax_StatusCheck.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
		    xStatus = CLng(xDBResult.RecordTbl(0, 0))
		    If xStatus = 100 Then
			    xFileName = Trim(CStr(xDBResult.RecordTbl(1, 0)))
			    xPath = Trim(CStr(xDBResult.RecordTbl(2, 0)))
			    If Right(xPath,1) = "\" Then
				    xPath = Left(xPath,InstrRev(xPath, "\") - 1)
			    End If
			
			    xPath = Mid(xPath, InstrRev(xPath, "\") + 1)
		    End If
        Case SQL_DATA_NONE
            xStatus = 999
        Case Else
            'SQL_NG
            If xDBResult.IsSystemRetryPossible() Then
                xStatus = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                xStatus = 999
            End If
        End Select

        Set xParameterList = Nothing
    Else
        xStatus = 999
    End If

	'HTML作成
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="download_Check_Status" value="<% cwStr(xStatus) %>">
<% If xStatus = 100 Then %>
<a href="/tempcab/<% cwStr(xPath) %>/<% cwStr(xFileName) %>">
<% cwStr(Trim(CStr(xDBResult.RecordTbl(1, 0))))%>
</a>
<% End If %>

