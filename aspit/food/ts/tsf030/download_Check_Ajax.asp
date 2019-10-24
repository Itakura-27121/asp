<%@ Language=VBScript %>
<% Option Explicit %>
<!-- download_Check_Ajax.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->

<!--#INCLUDE FILE="../tsf030/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tsf030/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : download_Check_Ajax.asp
'*  機能概要    : ダウンロードの処理状況を読み込む
'*  備考        : 
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応・CInt→CLng by 吉村
'*              : Rev.16.5.19  No.16_007 ホンダ開発 仕入実績ＤＬの部分を改修 by 吉村
'************************************************************************
Dim xTempCnt
Dim xTempTbl()
Dim xStatus
Dim xPath
Dim xFileName
Dim xstrSessionId
Dim xstrCreateDate
Dim xPatternCd
Dim xParameterList
Dim xResultCode
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfValidateSessionConnection()) Then
        Response.End
    End If

    'パラメータ取得
    xstrSessionId           = Trim(CStr(Request("strSessionID")))
    xstrCreateDate          = Trim(CStr(Request("strCreateDate")))

    'DB接続
    If cfConnectDatabase Then
        Set xParameterList = New ParameterList
        
        '処理率情報取得
        '※2016/06/23吉村コメント
        '  この機能では実際のＤＬは無いようなのでファイル名とパスの取得をつぶしておく。
        '  ＤＬをさせたい場合、ＤＬ用のaspでファイルパスを取得させた方が良い。
        xStr = ""
        xStr = xStr & "SELECT"
        xStr = xStr & " ログ.[処理ｽﾃｰﾀｽ]"
        'xStr = xStr & ",ログ.[ﾌｧｲﾙ名]"
        'xStr = xStr & ",ログ.[保存先ファイルパス]"
        xStr = xStr & " FROM [L_ダウンロードログF] AS ログ WITH(NOLOCK)"
        xStr = xStr & " WHERE ログ.[ProgramId] = ?"
        xStr = xStr & " AND ログ.[SESSIONID] = ?"
        xStr = xStr & " AND ログ.[作成日時] = ?"
        xStr = xStr & " AND ログ.[サーバー名] = ?"
        Call xParameterList.AddVarchar("tsf030", 20)            '<ProgramId, varchar(8),>
        Call xParameterList.AddVarchar(xstrSessionId, 20)       '<SESSIONID, varchar(20),>
        Call xParameterList.AddVarchar(xstrCreateDate, 19)      '<作成日時, varchar(19),>
        Call xParameterList.AddVarchar(cfGetServerName(), 20)   '<サーバー名, varchar(20),>
        
        xResultCode = cfSelectArrayData_CPT(xStr, xParameterList, xTempCnt, xTempTbl, "download_Check_Ajax.asp", SESSION("PROCID"), apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
            xStatus = CLng(xTempTbl(0, 0))
        Case SQL_DATA_NONE
            xStatus = 999
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                xStatus = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                xStatus = 999
            End If
        End Select
        Set xParameterList = Nothing
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        xStatus = 999
    End If

    '結果JSON返却
    '※2016/06/23吉村コメント
    '  ファイル名とパスの返却をつぶしておく。
    '  サーバー上の物理パスをブラウザに返却するのはたとえ画面で見えなくても厳禁。
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Response.Write "{""status"":" & xStatus
    'Response.Write ",""fileName"":" & """" & xFileName & """"
    'Response.Write ",""path"":" & """" & xPath & """"
    Response.Write "}"
%>
