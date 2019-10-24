<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tafb30/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_update_uriagecomment.asp
'*  機能概要    : 売上コメント更新処理時のajax処理
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If

    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate         = apRequestDataMap.GetStr("strWorkCreateDate")
    apdateUriageDate            = apRequestDataMap.GetStr("hiddateUriageDate")
    apstrStartDay_Week          = apRequestDataMap.GetStr("hiddateStartDay_Week")
    apstrEndDay_Week            = apRequestDataMap.GetStr("hiddateEndDay_Week")
    apstrStartDay_Month         = apRequestDataMap.GetStr("hiddateStartDay_Month")
    apstrEndDay_Month           = apRequestDataMap.GetStr("hiddateEndDay_Month")
    aplngKigyoCd                = apRequestDataMap.GetLng("hidlngKigyoCd",0)
    apintGyotaiCd               = apRequestDataMap.GetInt("hidintGyotaiCd",0)
    apintTenpoCd                = apRequestDataMap.GetInt("hidintTenpoCd",0)
    apintColKbn                 = apRequestDataMap.GetInt("CommentInsertLayer_ColKbn", 0)
    apintRowKbn                 = apRequestDataMap.GetInt("CommentInsertLayer_RowKbn", 0)
    apstrUriageCommentText      = apRequestDataMap.GetStr("strUriageComment_LayeyText")
    apstrUriageCommentText      = afConvertCRLFTovbCrLf(apstrUriageCommentText)
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL

    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If

    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'ﾄﾗﾝｻﾞｸｼｮﾝ開始
    objConn.BeginTrans

    If afMain_Update() Then
        'ｺﾐｯﾄ
        objConn.CommitTrans
    Else
        'ﾛｰﾙﾊﾞｯｸ
        objConn.RollbackTrans
        apintResultCode = G_CON_RESULT_CODE_NG
    End If

    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase


    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON_MeisaiUpdate()
    Set apRequestDataMap = Nothing

Function afMain_Update()
'************************************************************************
'*  関数名      : Function afMain_Update()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    afMain_Update = False
    
    Call csMonitorLog("kensakuAjax_update_uriagecomment.asp", "afMain_Update:BEGIN")
    
    '--------------------------------------------------------
    ' ワークテーブルの更新
    '--------------------------------------------------------
    If Not afUpdateUriageComment() Then
        Exit Function
    End If

    Call csMonitorLog("kensakuAjax_update_uriagecomment.asp", "afMain_Update:END" & vbCrLf)

    afMain_Update = True
End Function

Function afUpdateUriageComment()
'************************************************************************
'*  関数名      : Function afUpdateUriageComment
'*  機能概要    : テーブルの更新（売上コメント）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xUpdateTime

    xUpdateTime = cfSetDatetime()

    afUpdateUriageComment = False
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    Select Case apintColKbn
        Case P_CON_COLKBN_DAY
        '日ｺﾒﾝﾄ
            xSql = xSql & " UPDATE WTA_営業日報_ｺﾒﾝﾄ_日F "

        Case P_CON_COLKBN_WEEK
        '週ｺﾒﾝﾄ
            xSql = xSql & " UPDATE WTA_営業日報_ｺﾒﾝﾄ_週F "
        Case P_CON_COLKBN_MONTH
        '月ｺﾒﾝﾄ
            xSql = xSql & " UPDATE WTA_営業日報_ｺﾒﾝﾄ_月F "
    End Select
    xSql = xSql & "    SET ｺﾒﾝﾄ" & apintRowKbn & " = ? "
    xSql = xSql & "       ,更新ﾕｰｻﾞ企業CD = ? "
    xSql = xSql & "       ,ﾕｰｻﾞID = ? "
    xSql = xSql & "       ,更新日付 = ? "
    Call xParameterList.AddVarchar(apstrUriageCommentText, 1000)  'ｺﾒﾝﾄ内容, varchar(1000)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)            '更新ﾕｰｻﾞ企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)           'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(xUpdateTime, 19)               '更新日付, varchar(19)
    xSql = xSql & "  WHERE SESSIONID = ? "
    xSql = xSql & "    AND 作成日時 = ? "
    xSql = xSql & "    AND ｻｰﾊﾞｰ名 = ? "
    xSql = xSql & "    AND 企業CD = ? "
    xSql = xSql & "    AND 店舗CD = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバ名, varchar(19)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)            '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)            '店舗CD, numeric(4, 0)
    Select Case apintColKbn
        Case P_CON_COLKBN_DAY
        '日ｺﾒﾝﾄ
            xSql = xSql & "    AND 売上日 = ? "
            Call xParameterList.AddVarchar(apdateUriageDate, 10)          '売上日, varchar(10)
        Case P_CON_COLKBN_WEEK
        '週ｺﾒﾝﾄ
            xSql = xSql & "    AND 週開始日 = ? "
            Call xParameterList.AddVarchar(apstrStartDay_Week, 10)        '週開始日, varchar(10)
        Case P_CON_COLKBN_MONTH
        '月ｺﾒﾝﾄ
            xSql = xSql & "    AND 月開始日 = ? "
            Call xParameterList.AddVarchar(apstrStartDay_Month, 10)     '月開始日, varchar(10)
    End Select

    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateUriageComment(kensakuAjax_update_uriagecomment.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    Set xParameterList = Nothing

    afUpdateUriageComment = True

End Function


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xMessage
    Dim xarrUriageComment
    Dim xstrUriageComment
    Dim xIdx
    
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"更新が終了しました。"
        xMessage = MSG_INF021 & "<BR><BR>一時保存内容は、営業コメント入力登録時に本登録されます。"
    Case Else
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    End Select
   
   '改行変換
    xarrUriageComment = split(apstrUriageCommentText, vbCrLf)
    xstrUriageComment = "["
    For xIdx = 0 To UBound(xarrUriageComment)
        If xIdx <> 0 Then
            xstrUriageComment = xstrUriageComment & ","
        End If
        xstrUriageComment = xstrUriageComment & """"
        xstrUriageComment = xstrUriageComment & xarrUriageComment(xIdx)
        xstrUriageComment = xstrUriageComment & """"
    Next
    xstrUriageComment = xstrUriageComment & "]"
    xstrUriageComment = replace(xstrUriageComment,vbCrLf,"")

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"          : <% cwStr(apintResultCode) %>
,"strResultMessage"       : "<% Response.Write xMessage %>"
,"strResultChangeComment" : <% Response.Write xstrUriageComment %>
,"intResultCommentCol"    : <% cwStr(apintColKbn) %>
,"intResultCommentRow"    : <% cwStr(apintRowKbn) %>
}
<%
End Sub
%>
