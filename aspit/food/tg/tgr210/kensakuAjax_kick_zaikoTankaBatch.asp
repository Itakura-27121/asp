
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--include_ajax.aspファイルはRev 23.8.18で追加したインクルードファイル(include_ajax_shokuzai_kick_zaikoTankaBatch等)にまとめました-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_kick_zaikoTankaBatch.asp
'*  機能概要    : 在庫単価計算共通バッチを実行する。待ち合わせも担う。
'*  備考        : 以下の流れで処理する。
'*              : 【バッチ実行時】
'*              : 　①W_在庫単価計算対象 に登録
'*              : 　②W_バッチ実行経過 に登録
'*              : 　③在庫単価計算共通バッチ を実行
'*              : 【バッチ待ち合わせ時】
'*              : 　①W_バッチ実行経過 の処理ステータスを取得
'*              : 　②処理ステータスを返却
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName            = apRequestDataMap.GetStr("strLogName")
    apstrExeKickDateTime    = apRequestDataMap.GetStrNullToDefault("strExeKickDateTime", cfSetDatetime())
 
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL

    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then

        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        apintResultCode = G_CON_RESULT_CODE_NG
    End If

    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Call asCreateJSON()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    '・引継パラメータ
    Dim xblnIsKick     'true：バッチ実行、false：待ち合わせ

    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    xblnIsKick            = apRequestDataMap.GetBool("blnIsKick")
    

    ' TODO : あとで実装
    If xblnIsKick Then
        'バッチ実行
   
	    '操作監視履歴(開始)
	    If PG_KANSHI="ON" Then
		    Call cfSrchWriteLog_Param(apstrExeKickDateTime)
	    End If

        '--------------------------------------------------------
        ' W_在庫単価計算対象 登録
        '--------------------------------------------------------

        ' TODO : default_vbsfunction.asp に実装

        'If Not afDeleteWork_MeisaiSearch() Then
        '    Exit Sub
        'End If

        '--------------------------------------------------------
        ' W_バッチ実行経過 登録
        '--------------------------------------------------------
    
        ' TODO : このファイル に実装

        'If Not afDeleteWork_MeisaiSearch() Then
        '    Exit Sub
        'End If
        
        '--------------------------------------------------------
        ' バッチ起動
        '--------------------------------------------------------
    
        ' TODO : このファイル に実装

        'If Not afInsertWork_MeisaiSearch() Then
        '    Exit Sub
        'End If
        
        '操作監視履歴(終了)は、 明細表示終了時 or 帳票表示終了時 にて実施
	    'If PG_KANSHI="ON" Then
		'   Call cfSrchWriteEndLog_Param(apstrExeKickDateTime)
	    'End If

        apintResultCode = P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT
    
    Else
        '待ち合わせ
    
        '--------------------------------------------------------
        ' W_バッチ実行経過 取得
        '--------------------------------------------------------

        ' TODO : このファイル に実装

        'If Not afDeleteWork_MeisaiSearch() Then
        '    Exit Sub
        'End If

    End If

End Sub


Sub asCreateJSON()
'************************************************************************
'*  関数名      : Sub asCreateJSON()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL , P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT
        xMessage = ""
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。"
        xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"      : <% cwStr(apintResultCode) %>
,"strResultMessage"   : "<% Response.Write xMessage %>"
,"strExeKickDateTime" : "<% cwStr(apstrExeKickDateTime) %>"
}
<%
End Sub
%>