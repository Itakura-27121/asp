<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tsr110/include_ajax.asp"-->




<!--▼エラー表示用-->



<% '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
'    Dim xSql
'    Dim xParameterList
'    Dim xDataTbl()
'    Dim xintTempCnt
'    Dim xIdx_r
'    Dim xstrSessionID
'
'    xstrSessionID = session.SessionID
'    Set apRequestDataMap = New RequestDataMap
'    agstrLogName        = apRequestDataMap.GetStr("strLogName")
'    apdateShiireDateFrom = Cstr(Request("hidDay")) & "/" & Cstr(Request("hidDay1"))
'    apdateShiireDateTo = Cstr(Request("hidDay2")) & "/" & Cstr(Request("hidDay3"))
'    aplngMonthCnt = DateDiff("m",apdateShiireDateFrom,apdateShiireDateTo) + 1
'

    
    '--------------------------------------------------
	' DB接続
	'--------------------------------------------------
'	If cfConnectDatabase = False Then
'		Call asInitialize_Default(P_CON_ERR_CODE_ERROR_ELSE)
'		Response.End
'	End If

    '--------------------------------------------------
	' ダウンロード用データ抽出
	'--------------------------------------------------


	'--------------------------------------------------
	' ダウンロード処理
	'--------------------------------------------------
	'ダウンロードできるかの確認
    Dim xStrCsv
    Dim xHeader
    Dim xIdx

    'ﾍｯﾀﾞｰに情報入力'
    xHeader = "企業CD,企業名,期間,地区CD,地区名,店舗CD,店舗名,食材CD,現在単価,単位,食材名称(規格),実績種別"

'    For xIdx = 0 to aplngMonthCnt - 1
'        xHeader = xHeader & "," & xIdx & "月目"
'    Next
    xHeader = xHeader & ",合計,構成比," & session.SessionID

    Response.Expires = 0
    Response.Buffer = true
    Response.Clear
 	Response.AddHeader "Content-Disposition","filename=" & "test" & ".csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"
	
	'ﾍｯﾀﾞｰ出力
    xstrCsv = xHeader & VbNewLine

    '明細行出力

    Response.Write xstrCsv 
	Response.flush
        
    Response.End


%>