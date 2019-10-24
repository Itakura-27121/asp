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
'*  ファイル名  : kensakuAjax_insert_comment.asp
'*  機能概要    : コメント入力更新時のajax処理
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
    apstrCommentCreateDate      = apRequestDataMap.GetStr("strCommentCheckDate")
    apdateUriageDate            = apRequestDataMap.GetStr("hiddateUriageDate")
    aplngKigyoCd                = apRequestDataMap.GetLng("hidlngKigyoCd",0)
    apintGyotaiCd               = apRequestDataMap.GetInt("hidintGyotaiCd",0)
    apintTenpoCd                = apRequestDataMap.GetInt("hidintTenpoCd",0)
    '▼回答ｺﾒﾝﾄ用
    apintCommentInsertUpdateFlg  = apRequestDataMap.GetInt("hidCommentInsertUpdateFlg",0)
    apintKaitoshaYouKaitoNum     = apRequestDataMap.GetInt("hidKaitoshaYouKaitoNum",1)
    apintKaitoshaYouKakuninNum   = apRequestDataMap.GetInt("hidKaitoshaYouKakuninNum",2)
    apintKaitoshaKakuninHuyoNum  = apRequestDataMap.GetInt("hidKaitoshaKakuninHuyoNum",3)
    apstrCommentInfo_Comment     = apRequestDataMap.GetStr("strCommnetInfo_CommentLayeyText")
    apstrCommentInfo_Comment     = afConvertCRLFTovbCrLf(apstrCommentInfo_Comment)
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

        If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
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
    Dim xIdx
    Dim xKaitoshaKigyoCD
    Dim xKaitoshaUserId
    Dim xNipoKigyoCD
    Dim xNipoUserId
    Dim xintKaitoKakuninKbn
    Dim xintKaitoshaFlg
    Dim xstrKakuninDate
    Dim xstrKaitoDate
    Dim xstrKinyushaKigyoCD_Before
    Dim xstrKinyushaUserID_Before
    Dim xblnKinyushaIsChangedFlg             '記入者変更ﾌﾗｸﾞ

    afMain_Update = False
    
    Call csMonitorLog("kensakuAjax_insert_comment.asp", "afMain_Update:BEGIN")
    
    xKaitoshaKigyoCD      = apRequestDataMap.Getlng("hidCommentKaitosha_KigyoCD",0)
    xKaitoshaUserId       = apRequestDataMap.GetStr("hidCommentKaitosha_UserId")
    xNipoKigyoCD          = apRequestDataMap.Getlng("hidCommentNipo_KigyoCD",0)
    xNipoUserId           = apRequestDataMap.GetStr("hidCommentNipo_UserId")
    xintKaitoKakuninKbn   = apRequestDataMap.GetInt("intCommentInputKaitKakuninKbn",0)
    
    '--------------------------------------------------------
    ' 他ユーザチェック
    '--------------------------------------------------------
    Select Case afValidate_Exist_CommentJokyoTable(xKaitoshaKigyoCD, xKaitoshaUserId,apstrCommentCreateDate)
        Case SQL_NG
            Exit Function
        Case SQL_SUCCESS
            '他ユーザによる更新あり
            apintResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
            Exit Function
    End Select
    
    If apintCommentInsertUpdateFlg = 0 Then
        '--------------------------------------------------------
        ' コメントテーブルの更新
        '--------------------------------------------------------
        If Not afUpdateCommentJokyoTable_KakuninJotai(xKaitoshaKigyoCD, xKaitoshaUserId) Then
            Exit Function
         End If
         
        '--------------------------------------------------------
        ' コメントテーブル更新内容取得
        '--------------------------------------------------------
        If Not aGetfUpdateCommentJokyo(xKaitoshaKigyoCD, xKaitoshaUserId, xstrKinyushaKigyoCD_Before,xstrKinyushaUserID_Before, xstrKakuninDate, xstrKaitoDate) Then
            Exit Function
         End If

        If xNipoKigyoCD = xstrKinyushaKigyoCD_Before And xNipoUserId = xstrKinyushaUserID_Before Then
           xblnKinyushaIsChangedFlg = False
        Else
            xblnKinyushaIsChangedFlg = True
        End If
        
        '--------------------------------------------------------
        ' 実テーブルの登録
        '--------------------------------------------------------
        If Not afInsertCommentJokyoTable(xKaitoshaKigyoCD, xKaitoshaUserId, xNipoKigyoCD, xNipoUserId, xintKaitoKakuninKbn, xblnKinyushaIsChangedFlg, xstrKakuninDate, xstrKaitoDate) Then
           Exit Function
        End If
    Else
        '--------------------------------------------------------
        ' 実テーブルの更新
        '--------------------------------------------------------
        If Not afUpdateCommentJokyoTable(xKaitoshaKigyoCD, xKaitoshaUserId, xNipoKigyoCD, xNipoUserId, xintKaitoKakuninKbn) Then
           Exit Function
        End If
    End If
    
    Call csMonitorLog("kensakuAjax_insert_comment.asp", "afMain_Update:END" & vbCrLf)
    
    afMain_Update = True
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
    Dim xUpdateTime
    
    xUpdateTime = cfSetDatetime()
    
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"更新が終了しました。"
        xMessage = MSG_INF003
    Case G_CON_RESULT_CODE_UPDATED_OTHER
		'"他ユーザからの更新があったため更新できませんでした。<br />検索処理から再度行ってください。"
		xMessage = MSG_ERR052
    Case Else
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    End Select

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"    : <% cwStr(apintResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
,"strUpdateTime"    : "<% Response.Write xUpdateTime %>"
}
<%
End Sub
%>
