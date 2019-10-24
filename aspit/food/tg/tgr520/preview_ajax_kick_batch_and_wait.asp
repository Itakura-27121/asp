<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../tgr520/const.asp"-->
<!--#INCLUDE FILE="../tgr520/default_vbs.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : preview_ajax_kick_batch_and_wait.asp
'*  機能概要    : 出荷情報引落バッチ起動(+待機)のajax処理
'*  備考        : 
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
    Dim apRequestDataMap
    Dim apstrProcessStartDate   '処理開始日時
    Dim aplngResultCode         '結果コード
    Dim aplngTenpoCode          '店舗CD
    Dim aplngTenpoIndex         '店舗INDEX
    Dim apblnBatchKickFlg       'バッチ実行フラグ(True:バッチ実行 , False:実行後待機)
    Dim apIsProcessing          '処理中ﾌﾗｸﾞ(L_出荷情報引落状況)
    Dim apstrShoriId            '処理ID
    Dim aplngBatchProcessStatus 'バッチ処理進捗率

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrProcessStartDate       = cfSetDatetime()
    apstrKitenDay               = apRequestDataMap.GetStr("strKitenDay")       '基点日
    aplngTenpoIndex             = apRequestDataMap.GetLng("lngTenpoCode" ,aplngLogonTenpoCd)
    apstrShoriId                = apRequestDataMap.GetStr("strShoriId")
    apblnBatchKickFlg           = (apstrShoriId = "0")
    aplngResultCode = G_CON_RESULT_CODE_NG    
    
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
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************

    If apblnBatchKickFlg Then

        '店舗ログイン時以外は選択された店舗CDを取得する
        If apstrComType <> CON_TENPO Then
            If Not(afGetTenpo(aplngTenpoIndex, aplngTenpoCode)) Then 
                Response.Clear()
                Response.Write("err")
	            Response.End
            End If   
        Else
            aplngTenpoCode   = aplngLogonTenpoCd     
        End If

        '[L_出荷情報引落状況]取得
        If Not afGetStatusFromLShukkaHikiotoshiJokyo() Then
            aplngResultCode = G_CON_RESULT_CODE_NG
            Exit Sub
        End If

        '対象の企業店舗が出荷情報引落処理中であればエラーで処理終了
        If apIsProcessing Then
            aplngResultCode = P_CON_RESULT_CODE_BATCH_PROCESSING_NG
            Exit Sub
        End If

        '----------------------------
        '---出荷情報引落バッチ起動---
        '----------------------------

        '操作監視履歴作成処理（開始）
        Call cfSrchWriteLog_Param(apstrProcessStartDate)

        'Z_バッチ起動サービス管理へバッチ監視用データを登録
        objConn.BeginTrans
        If afInsertZBatchStartServiceKanri() Then
            objConn.CommitTrans
        Else
            objConn.RollbackTrans
            Exit Sub
        End If

        '出荷情報引落バッチ起動
        If Not afKickShukkaInfoHikiotoshiBatch() Then
            Exit Sub
        End If

        '操作監視履歴作成処理（終了）
        Call cfSrchWriteEndLog_Param(apstrProcessStartDate)
    
        aplngResultCode = P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT
    Else
        '--------------------------------
        '---出荷情報引落バッチ終了待機---
        '--------------------------------
        '[Z_バッチ起動サービス管理].[バッチ処理進捗率]の取得
        If Not afGetStatusFromZBatchStartServiceKanri() Then 
            Exit Sub
        End If

        '[バッチ処理進捗率]よりメッセージの判断を行う
        If aplngBatchProcessStatus < 100 Then
            aplngResultCode = P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT
        ElseIf aplngBatchProcessStatus = 100 Then
            aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
        ElseIf aplngBatchProcessStatus = 998 Then
            aplngResultCode = P_CON_RESULT_CODE_BATCH_PROCESSING_NG
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End If

End Sub


Function afGetStatusFromLShukkaHikiotoshiJokyo()
'************************************************************************
'*  関数名      : Sub afGetStatusFromLShukkaHikiotoshiJokyo()
'*  機能概要    : L_出荷情報引落状況の取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
    Dim xParameterList
    Dim xSql
    Dim xDBResult

    afGetStatusFromLShukkaHikiotoshiJokyo = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT 処理中フラグ "
    xSql = xSql & " FROM [L_出荷情報引落状況] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & "   AND [店舗CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ﾛｸﾞｵﾝ企業CD…Numeric(8, 0)	
	Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)        '店舗CD…Numeric(8, 0)	
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetStatusFromLShukkaHikiotoshiJokyo(preview_ajax_kick_batch_and_wait.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apIsProcessing = CBool(xDBResult.FirstData)
    Case SQL_DATA_NONE
        apIsProcessing = False
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    afGetStatusFromLShukkaHikiotoshiJokyo = True

End Function

Function afInsertZBatchStartServiceKanri()
'************************************************************************
'*  関数名      : Sub afInsertZBatchStartServiceKanri()
'*  機能概要    : [Z_バッチ起動サービス管理]登録処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    Dim xStrCommand
    
    afInsertZBatchStartServiceKanri = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [Z_バッチ起動サービス管理] ("
    xSql = xSql & "  [ProgramID]"
    xSql = xSql & " ,[コマンド]"
    xSql = xSql & ") VALUES ( "
    xSql = xSql & "   '" & SESSION("PROCID") & "'"  'プログラムID
    xSql = xSql & " , '' "                   'コマンド
    xSql = xSql & " )"     

    'INSERT実行
    On Error Resume Next
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
		Call csOutputLogTxt(err.number, "afInsertZBatchStartServiceKanri(preview_ajax_kick_batch_and_wait.asp):" & err.Description & "【SQL】" & xSql, "Error",agstrLogName)
		Exit Function
	End If
    On Error GoTo 0

    xSql = ""
	xSql = xSql & " ;SELECT SCOPE_IDENTITY() AS SCOPE "

	'SELECT (最新のIDを変数に格納)
	Select Case cfGetSearchData(xSql, apstrShoriId, False)
		Case SQL_NG
            aplngResultCode = G_CON_RESULT_CODE_NG
			Call csOutputLogTxt(err.number, "afInsertZBatchStartServiceKanri(preview_ajax_kick_batch_and_wait.asp):" & err.Description & "【SQL】" & xSql, "Error",agstrLogName)
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
            aplngResultCode = G_CON_RESULT_CODE_NG
			Call csOutputLogTxt(err.number, "afInsertZBatchStartServiceKanri(preview_ajax_kick_batch_and_wait.asp):[Z_バッチ起動サービス管理].[ID]取得失敗", "Error",agstrLogName)
			Exit Function
	End Select

    Set xParameterList = Nothing

    afInsertZBatchStartServiceKanri = True

End Function 
    
'************************************************************************
'*  関数名      : Sub afKickShukkaInfoHikiotoshiBatch()
'*  機能概要    : バッチ起動処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
Function afKickShukkaInfoHikiotoshiBatch()

    Dim xExe        '実行するバッチコマンドのフルパス＋引数
    Dim xWshShell   'WScript.Shellオブジェクト
    
    afKickShukkaInfoHikiotoshiBatch = False

    'TGP510.exe (処理ID) (企業CD) (店舗CD)
    xExe = ""
    xExe = xExe & SERVER_EXEPATH & "\BATCH\TGP510\TGP510.exe"
    xExe = xExe & " """ & apstrShoriId & """"
    xExe = xExe & " """ & aplngLogonKigyoCd & """"
    xExe = xExe & " """ & aplngTenpoCode & """"
    If agblnDebugMode Then
        Call csWriteDebugLog("afKickShukkaInfoHikiotoshiBatch(preview_ajax_kick_batch_and_wait.asp)", "xExe=" & xExe)
    End If
    
On Error Resume Next 'Require For ExecuteBatch : バッチ起動の為に必要
    
    'EXE実行
    Set xWshShell = Server.CreateObject("WScript.Shell")
    xWshShell.Run xExe
    Set xWshShell = Nothing
    If err <> 0 Then
        Call csWriteErrorLog("afKickShukkaInfoHikiotoshiBatch(preview_ajax_kick_batch_and_wait.asp)", "バッチ起動エラー:" & err.Description)
        Exit Function
    End If

On Error GoTo 0

    afKickShukkaInfoHikiotoshiBatch = True

End Function 

'************************************************************************
'*  関数名      : Sub afGetStatusFromZBatchStartServiceKanri()
'*  機能概要    : Z_バッチ起動サービス管理の[バッチ処理進捗率]を取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
Function afGetStatusFromZBatchStartServiceKanri()

    Dim xParameterList
    Dim xSql
    Dim xDBResult
    
    afGetStatusFromZBatchStartServiceKanri = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT バッチ処理進捗率 "
    xSql = xSql & " FROM [Z_バッチ起動サービス管理] WITH(NOLOCK)"
    xSql = xSql & " WHERE [処理ID] = ?"
	Call xParameterList.AddNumeric(apstrShoriId, 32, 0)     '処理ID
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "preview_ajax_kick_batch_and_wait(preview_ajax_kick_batch_and_wait.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngBatchProcessStatus = CLng(xDBResult.FirstData)
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    afGetStatusFromZBatchStartServiceKanri = True
    
End Function 

Sub asCreateJSON()
'************************************************************************
'*  関数名      : Sub asCreateJSON()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL , P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT
        xMessage = ""
    Case P_CON_RESULT_CODE_BATCH_PROCESSING_NG
        xMessage = "他ユーザもしくは、定時タスクにより出荷情報引き落とし中です。<br>しばらく時間をあけてから再度実行してください。"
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
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
,"strShoriId"       : "<% cwStr(apstrShoriId) %>"
}
<%
End Sub
%>
