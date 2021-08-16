<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../thf040/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_order_cpt.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_update.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'*              : Rev 21.8.11  No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID削除 AspitID追加 by 横尾  
'************************************************************************
    Dim apListOfNoShimeTime     '締時間無しによる未処理リスト
    Dim apListOfShimeTimeOver   '締時間またぎエラーによる未処理リスト
    Dim apListOfExistShimeZumi  '締済みデータありによる未処理リスト
    Dim apListOfUpdateOther     '他ユーザ更新ありによる未処理リスト
    Dim apListOfUpdateError     '更新処理エラーによる未処理リスト
    Dim aplngRecordCnt          'レコード件数
    Dim aplngUpdateCnt          '更新件数
    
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
    agstrLogName        = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate = apRequestDataMap.GetStr("strWorkCreateDate")
    apdateNouhinDate    = apRequestDataMap.GetStr("dateNouhinDate")
    apstrKigyoShokuzai  = apRequestDataMap.GetStr("strKigyoShokuzai")
    aplngRecordCnt      = apRequestDataMap.GetLng("lngRecordCnt", 0)
    aplngUpdateCnt      = 0
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    Call csCollectOperationLog("更新")
    Call csWriteDebugLog("(kensakuLoad_update.asp)", "apstrWorkCreateDate＝【" & apstrWorkCreateDate & "】")
    
    '--------------------------------------------------------
    ' 未処理情報リスト初期化
    '--------------------------------------------------------
    Set apListOfNoShimeTime     = New UntreatedInfoList
    Set apListOfShimeTimeOver   = New UntreatedInfoList
    Set apListOfExistShimeZumi  = New UntreatedInfoList
    Set apListOfUpdateOther     = New UntreatedInfoList
    Set apListOfUpdateError     = New UntreatedInfoList
    apListOfNoShimeTime.Message     = MSG_ERR049 '"以下のデータは締時間設定が無いため更新できませんでした。"
    apListOfShimeTimeOver.Message   = MSG_ERR050 '"締時間を跨いで入力した以下条件の発注データは更新できませんでした。"
    apListOfExistShimeZumi.Message  = MSG_ERR051 '"以下条件のデータは一部の食材が既に締められていたため更新できませんでした。<br />検索処理から再度行ってください。"
    apListOfUpdateOther.Message     = MSG_ERR052 '"他ユーザからの更新があったため更新できませんでした。<br />検索処理から再度行ってください。"
    apListOfUpdateError.Message     = MSG_ERR053 '"以下条件の発注データの更新処理に失敗しました。<br />検索処理から再度行ってください。"
    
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
    Call asCreateHtml_MeisaiUpdate()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Const X_COL_TENPO_CD            = 0 '店舗CD
    Const X_COL_BUMON_CD            = 1 '部門CD
    Const X_COL_SHIIRESAKI_CD       = 2 '仕入先CD
    Const X_COL_HAISOU_BUMON_CD     = 3 '配送部門CD
    Const X_COL_EIGYOSHO_CD         = 4 '営業所CD
    Const X_COL_HAISOU_PATTERN_CD   = 5 '配送パターンCD
    Const X_COL_NOUHIN_DATE         = 6 '納品日
    Dim xUpdateTargetDBResult       '更新対象リストのDBResult
    Dim xShimeJikiKubun             '締時機区分
    Dim xObjVbsOrder
    Dim xShimeTime
    Dim xReturnValue
    Dim xDummy
    Dim xIdx
    
    '--------------------------------------------------------
    ' 画面の内容をワークテーブルに反映
    '--------------------------------------------------------
    If Not afUpdateWork_Input() Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 更新処理ココカラ
    '--------------------------------------------------------
    Set xObjVbsOrder = New vbs_order_cpt
    Call xObjVbsOrder.SetRequiredItem(P_CON_PROCID, agblnDebugMode)
    
    '○アクションログ出力(更新開始)
    Call csPutUserActionLog(P_CON_PROCID, "□更新処理開始")
    
    '○日付跨ぎチェック
    If Not xObjVbsOrder.cfCheckDateOver(apstrWorkCreateDate) Then
        aplngResultCode = P_CON_RESULT_CODE_UPDATE_DATE_PAST
        Exit Sub
    End If
    
    '○更新対象リストの取得
    If Not afGetListOfUpdateTarget(xUpdateTargetDBResult) Then
        Exit Sub
    End If
    
    '○発注想定日の取得
    apstrReqHatchuSoteibi = xObjVbsOrder.cfGetHatchuSoteibi()
    
    '○発注入力ﾃﾞｰﾀの締時機の取得
    If Not afGetShimeJikiKubun(xShimeJikiKubun) Then
        Exit Sub
    End If
    
    '○更新対象レコード単位処理
    For xIdx = 0 To xUpdateTargetDBResult.RecordCnt - 1
        Do '※１回だけ実行するDo-Loopステートメント("Exit Do"するとForループのNextへ)
            '○アクションログの出力を行う(更新処理対象)
            Call csPutUserActionLog(P_CON_PROCID, "  [処理対象]      ：店舗CD:" & xUpdateTargetDBResult.RecordTbl(X_COL_TENPO_CD, xIdx) & _
                                                                    "  部門CD:" & xUpdateTargetDBResult.RecordTbl(X_COL_BUMON_CD, xIdx) & _
                                                                    "  仕入先CD:" & xUpdateTargetDBResult.RecordTbl(X_COL_SHIIRESAKI_CD, xIdx) & _
                                                                    "  配送部門CD:" & xUpdateTargetDBResult.RecordTbl(X_COL_HAISOU_BUMON_CD, xIdx) & _
                                                                    "  配送パターンCD:" & xUpdateTargetDBResult.RecordTbl(X_COL_HAISOU_PATTERN_CD, xIdx) & _
                                                                    "  納品日:" & xUpdateTargetDBResult.RecordTbl(X_COL_NOUHIN_DATE, xIdx))
            
            '○システム日時を更新日時として取得
            apstrUpdateDate = cfSetDatetime()
            
            
            '○発注締時間の取得
            If CLng(xUpdateTargetDBResult.RecordTbl(X_COL_SHIIRESAKI_CD, xIdx)) > 0 Then
                '※仕入先の場合
                xShimeTime = xObjVbsOrder.cfGetShiireShimeTime(aplngLogonKigyoCd _
                                                              ,xUpdateTargetDBResult.RecordTbl(X_COL_TENPO_CD, xIdx) _
                                                              ,xUpdateTargetDBResult.RecordTbl(X_COL_SHIIRESAKI_CD, xIdx) _
                                                              ,xUpdateTargetDBResult.RecordTbl(X_COL_EIGYOSHO_CD, xIdx) _
                                                              ,xUpdateTargetDBResult.RecordTbl(X_COL_HAISOU_PATTERN_CD, xIdx) _
                                                              ,apstrReqHatchuSoteibi _
                                                              ,xDummy)
            End If
            If CLng(xUpdateTargetDBResult.RecordTbl(X_COL_HAISOU_BUMON_CD, xIdx)) > 0 Then
                '※配送部門の場合
                xShimeTime = xObjVbsOrder.cfGetHaisoShimeTime(aplngLogonKigyoCd _
                                                             ,xUpdateTargetDBResult.RecordTbl(X_COL_TENPO_CD, xIdx) _
                                                             ,xUpdateTargetDBResult.RecordTbl(X_COL_HAISOU_BUMON_CD, xIdx) _
                                                             ,xUpdateTargetDBResult.RecordTbl(X_COL_HAISOU_PATTERN_CD, xIdx) _
                                                             ,apstrReqHatchuSoteibi _
                                                             ,xDummy)
            End If
            Select Case xShimeTime
            Case SQL_NG '処理エラー
                Call apListOfUpdateError.Add(xUpdateTargetDBResult, xIdx, "")
                Exit Do
            Case ""     'データ無し
                Call apListOfNoShimeTime.Add(xUpdateTargetDBResult, xIdx, "設定無し")
                Exit Do
            Case Else   'データあり
                '有効なHH:mm形式の締時間
            End Select
            
            
            '○締時間またぎチェック
            If xObjVbsOrder.cfCheckShimeTimeOver(xShimeTime, apstrWorkCreateDate, apstrUpdateDate) Then
                Call csPutUserActionLog(P_CON_PROCID, "  [更新前チェック]：締時間跨ぎチェック OK")
            Else
                Call csPutUserActionLog(P_CON_PROCID, "  [更新前チェック]：締時間跨ぎチェック NG")
                Call apListOfShimeTimeOver.Add(xUpdateTargetDBResult, xIdx, xShimeTime)
                Exit Do
            End If
            
            
            '○締済みデータ存在チェック
            Select Case xObjVbsOrder.cfCheckShimeZumi(apstrWorkCreateDate _
                                                     ,xUpdateTargetDBResult.RecordTbl(X_COL_TENPO_CD, xIdx) _
                                                     ,xUpdateTargetDBResult.RecordTbl(X_COL_BUMON_CD, xIdx) _
                                                     ,0 _
                                                     ,xUpdateTargetDBResult.RecordTbl(X_COL_SHIIRESAKI_CD, xIdx) _
                                                     ,xUpdateTargetDBResult.RecordTbl(X_COL_HAISOU_BUMON_CD, xIdx) _
                                                     ,xUpdateTargetDBResult.RecordTbl(X_COL_HAISOU_PATTERN_CD, xIdx) _
                                                     ,xUpdateTargetDBResult.RecordTbl(X_COL_NOUHIN_DATE, xIdx) _
                                                     ,apstrUpdateDate)
            Case 0  '締済みデータ無し
                Call csPutUserActionLog(P_CON_PROCID, "  [更新前チェック]：締済みチェック OK")
            Case 1  '締済みデータ有り
                Call csPutUserActionLog(P_CON_PROCID, "  [更新前チェック]：締済みチェック NG")
                Call apListOfExistShimeZumi.Add(xUpdateTargetDBResult, xIdx, xShimeTime)
                Exit Do
            Case Else '処理エラー
                Call csPutUserActionLog(P_CON_PROCID, "  [更新前チェック]：締済みチェック NG")
                Call apListOfUpdateError.Add(xUpdateTargetDBResult, xIdx, xShimeTime)
                Exit Do
            End Select
            
            
            '○他ユーザ更新チェック
            Select Case xObjVbsOrder.cfCheckUpdateAnotherUser(apstrWorkCreateDate _
                                                             ,xUpdateTargetDBResult.RecordTbl(X_COL_TENPO_CD, xIdx) _
                                                             ,xUpdateTargetDBResult.RecordTbl(X_COL_BUMON_CD, xIdx) _
                                                             ,0 _
                                                             ,xUpdateTargetDBResult.RecordTbl(X_COL_SHIIRESAKI_CD, xIdx) _
                                                             ,xUpdateTargetDBResult.RecordTbl(X_COL_HAISOU_BUMON_CD, xIdx) _
                                                             ,xUpdateTargetDBResult.RecordTbl(X_COL_HAISOU_PATTERN_CD, xIdx) _
                                                             ,xUpdateTargetDBResult.RecordTbl(X_COL_NOUHIN_DATE, xIdx) _
                                                             ,False)
            Case 0  '他ユーザ更新無し
                Call csPutUserActionLog(P_CON_PROCID, "  [更新前チェック]：他ユーザ更新チェック OK")
            Case 1  '他ユーザ更新有り
                Call csPutUserActionLog(P_CON_PROCID, "  [更新前チェック]：他ユーザ更新チェック NG")
                Call apListOfUpdateOther.Add(xUpdateTargetDBResult, xIdx, xShimeTime)
                Exit Do
            Case Else '処理エラー
                Call apListOfUpdateError.Add(xUpdateTargetDBResult, xIdx, xShimeTime)
                Exit Do
            End Select
            
            
            '○トランザクション開始
            objConn.BeginTrans
            '○[H_発注F]への登録（更新）
            xReturnValue = xObjVbsOrder.cfUpdateHacchuF(xShimeJikiKubun _
                                                       ,apstrWorkCreateDate _
                                                       ,xUpdateTargetDBResult.RecordTbl(X_COL_TENPO_CD, xIdx) _
                                                       ,xUpdateTargetDBResult.RecordTbl(X_COL_BUMON_CD, xIdx) _
                                                       ,0 _
                                                       ,xUpdateTargetDBResult.RecordTbl(X_COL_SHIIRESAKI_CD, xIdx) _
                                                       ,xUpdateTargetDBResult.RecordTbl(X_COL_HAISOU_BUMON_CD, xIdx) _
                                                       ,xUpdateTargetDBResult.RecordTbl(X_COL_HAISOU_PATTERN_CD, xIdx) _
                                                       ,xUpdateTargetDBResult.RecordTbl(X_COL_NOUHIN_DATE, xIdx) _
                                                       ,apstrUpdateDate)
            Select Case xReturnValue
            Case -99    '処理エラー
                objConn.RollbackTrans
                Call apListOfUpdateError.Add(xUpdateTargetDBResult, xIdx, xShimeTime)
                Exit Do
            Case 0      '更新対象無し
                objConn.CommitTrans
            Case Else   '更新あり
                objConn.CommitTrans
                aplngUpdateCnt = aplngUpdateCnt + xReturnValue
            End Select
        Loop While False
    Next
    
    '○アクションログの出力を行う(更新終了)
    Call csPutUserActionLog(P_CON_PROCID, "  [更新処理結果]  ：更新処理終了 (" & aplngUpdateCnt & "件)")
    
End Sub


Function afGetListOfUpdateTarget(ByRef rDBResult)
'************************************************************************
'*  関数名      : Function afGetListOfUpdateTarget
'*  機能概要    : 更新対象リストの取得
'*  引数        : ByRef rDBResult : 更新対象リストのDBResult(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'*              : Rev 21.8.10   No.253 SESSIONID削除 AspitID追加 by 横尾  
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetListOfUpdateTarget = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [WH_発注入力更新2014].[店舗CD]"         '0
    xSql = xSql & ",[WH_発注入力更新2014].[部門CD]"         '1
    xSql = xSql & ",[WH_発注入力更新2014].[仕入先CD]"       '2
    xSql = xSql & ",[WH_発注入力更新2014].[配送部門CD]"     '3
    xSql = xSql & ",[WH_発注入力更新2014].[営業所CD]"       '4
    xSql = xSql & ",[WH_発注入力更新2014].[配送ﾊﾟﾀｰﾝCD]"    '5
    xSql = xSql & ",[WH_発注入力更新2014].[納品日]"         '6
    xSql = xSql & ",[M_店舗].[店舗名称]"                    '7
    xSql = xSql & ",[M_部門].[部門名称]"                    '8
    xSql = xSql & ",[WH_発注入力更新2014].[仕入先名]"       '9
    xSql = xSql & ",[WH_発注入力更新2014].[配送ﾊﾟﾀｰﾝ名称]"  '10
    xSql = xSql & " FROM [WH_発注入力更新2014] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " ON [M_店舗].[企業CD] = [WH_発注入力更新2014].[企業CD]"
    xSql = xSql & " AND [M_店舗].[店舗CD] = [WH_発注入力更新2014].[店舗CD]"
    xSql = xSql & " LEFT JOIN [M_部門] WITH(NOLOCK)"
    xSql = xSql & " ON [M_部門].[企業CD] = [WH_発注入力更新2014].[企業CD]"
    xSql = xSql & " AND [M_部門].[店舗CD] = [WH_発注入力更新2014].[店舗CD]"
    xSql = xSql & " AND [M_部門].[部門CD] = [WH_発注入力更新2014].[部門CD]"
    xSql = xSql & " WHERE [WH_発注入力更新2014].[作成日時] = ?"
    xSql = xSql & " AND [WH_発注入力更新2014].[AspitID] = ?"
    xSql = xSql & " AND [WH_発注入力更新2014].[企業CD] = ?"
    xSql = xSql & " AND [WH_発注入力更新2014].[更新ﾌﾗｸﾞ] = 1"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [WH_発注入力更新2014].[店舗CD]"
    xSql = xSql & ",[WH_発注入力更新2014].[部門CD]"
    xSql = xSql & ",[WH_発注入力更新2014].[仕入先CD]"
    xSql = xSql & ",[WH_発注入力更新2014].[配送部門CD]"
    xSql = xSql & ",[WH_発注入力更新2014].[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[WH_発注入力更新2014].[納品日]"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID, nvarchar(60)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD, numeric(8,0)
    
    Set rDBResult = cfSelectArrayData(xSql, xParameterList, "afGetListOfUpdateTarget(kensakuLoad_update.asp)")
    Select Case rDBResult.Code
    Case SQL_SUCCESS
        'OK
        afGetListOfUpdateTarget = True
    Case SQL_DATA_NONE
        '更新対象のデータがありませんでした。
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    Case Else
        'SQL_NG
        If rDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afGetShimeJikiKubun(ByRef rShimeJikiKubun)
'************************************************************************
'*  関数名      : Function afGetShimeJikiKubun
'*  機能概要    : 発注入力ﾃﾞｰﾀの締時機の取得
'*  引数        : ByRef rShimeJikiKubun : 締時機区分(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetShimeJikiKubun = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [食の安心情報ｻｰﾋﾞｽ使用区分]"
    xSql = xSql & " FROM [M_企業修正] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD, numeric(8,0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetShimeJikiKubun(kensakuLoad_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
        rShimeJikiKubun = xDBResult.FirstData
        afGetShimeJikiKubun = True
    Case SQL_DATA_NONE
        Call csWriteErrorLog("afGetShimeJikiKubun(kensakuLoad_update.asp)", "DATA_NONE:" & xSql)
        aplngResultCode = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Sub asCreateHtml_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiUpdate()
'*  機能概要    : 処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<div class="messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" style="width:900px; text-align:center;">
    <%
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Response.Write aplngUpdateCnt & " / " & aplngRecordCnt & " 件 の発注データを確かに更新しました。<br />"
        Response.Write "<br />"
        Response.Write "<br />"
        Response.Write "引続き発注入力する場合、検索条件を指定して、検索実行ボタンを押してください。<br />"
        Response.Write "入力済みの食材を確認する場合、発注入力済検索実行ボタンを押してください。"
    Else
        Response.Write afGetMessage(aplngResultCode)
    End If
    %>
    </div>
</div>
<%
    Call apListOfNoShimeTime.CreateHtml()
    Call apListOfShimeTimeOver.CreateHtml()
    Call apListOfExistShimeZumi.CreateHtml()
    Call apListOfUpdateOther.CreateHtml()
    Call apListOfUpdateError.CreateHtml()
    
End Sub


'******
'*----- 未処理情報リスト格納用のUntreatedInfoList
'******

Class UntreatedInfoList
'************************************************************************
'*  クラス名    : Class UntreatedInfoList
'*  機能概要    : 未処理情報リスト格納用クラス
'*  備考        : 
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Public Message          'エラーメッセージ
    Private m_RecordCnt     '未処理情報レコード数
    Private m_RecordTbl()   '未処理情報レコード配列
    
    Public Sub Class_Initialize() '初期化処理（定義必須）
        m_RecordCnt = 0
    End Sub
    
    Public Sub Class_Terminate() '後処理（定義必須）
        m_RecordCnt = 0
        Erase m_RecordTbl
    End Sub
    
    Public Sub Add(ByVal vUpdateTargetDBResult, ByVal vIdx, ByVal vShimeTime)
    '************************************************************************
    '*  関数名      : Public Sub Add
    '*  機能概要    : 未処理情報の追加
    '*  引数        : ByVal vUpdateTargetDBResult   : 更新対象リストのDBResult(IN)
    '*              : ByVal vIdx                    : 更新対象リスト用INDEX(IN)
    '*              : ByVal vShimeTime              : 締時間(IN)
    '************************************************************************
        Const X_COL_NOUHIN_DATE         = 6     '納品日
        Const X_COL_TENPO_NAME          = 7     '店舗名
        Const X_COL_BUMON_NAME          = 8     '部門名
        Const X_COL_SHIIRESAKI_NAME     = 9     '仕入先名
        Const X_COL_HAISOU_PATTERN_NAME = 10    '配送パターン名
        Redim Preserve m_RecordTbl(5, m_RecordCnt)
        m_RecordTbl(0, m_RecordCnt) = vUpdateTargetDBResult.RecordTbl(X_COL_TENPO_NAME, vIdx)
        m_RecordTbl(1, m_RecordCnt) = vUpdateTargetDBResult.RecordTbl(X_COL_BUMON_NAME, vIdx)
        m_RecordTbl(2, m_RecordCnt) = vUpdateTargetDBResult.RecordTbl(X_COL_SHIIRESAKI_NAME, vIdx)
        m_RecordTbl(3, m_RecordCnt) = vUpdateTargetDBResult.RecordTbl(X_COL_HAISOU_PATTERN_NAME, vIdx)
        m_RecordTbl(4, m_RecordCnt) = vUpdateTargetDBResult.RecordTbl(X_COL_NOUHIN_DATE, vIdx)
        m_RecordTbl(5, m_RecordCnt) = vShimeTime
        m_RecordCnt = m_RecordCnt + 1
    End Sub
    
    Public Sub CreateHtml()
    '************************************************************************
    '*  関数名      : Public Sub CreateHtml
    '*  機能概要    : 未処理情報HTMLを出力する
    '*  引数        : 無し
    '************************************************************************
        Dim xIdx
        If m_RecordCnt > 0 Then
%>
<div class="messageBlock" style="width:900px; margin:20px;">
    <div class="forMessage" style="width:900px; text-align:center;"><% Response.Write Message %></div>
    <table class="tbl_radius tbl_shadow tbl_border" style="width:900px; margin-top: 5px;">
    <tr>
        <td class="cell_header cell_center">店舗名</td>
        <td class="cell_header cell_center">部門名</td>
        <td class="cell_header cell_center">仕入先（配送部門）名</td>
        <td class="cell_header cell_center">配送パターン</td>
        <td class="cell_header cell_center">納品日</td>
        <td class="cell_header cell_center">締時間</td>
    </tr>
    <% For xIdx = 0 To m_RecordCnt - 1 %>
    <tr>
        <td class="cell_field cell_left"><% cwStr(m_RecordTbl(0, xIdx)) %></td>
        <td class="cell_field cell_left"><% cwStr(m_RecordTbl(1, xIdx)) %></td>
        <td class="cell_field cell_left"><% cwStr(m_RecordTbl(2, xIdx)) %></td>
        <td class="cell_field cell_left"><% cwStr(m_RecordTbl(3, xIdx)) %></td>
        <td class="cell_field cell_center"><% cwStr(m_RecordTbl(4, xIdx)) %></td>
        <td class="cell_field cell_center"><% cwStr(m_RecordTbl(5, xIdx)) %></td>
    </tr>
    <% Next %>
    </table>
</div>
<%
        End If
    End Sub
    
End Class
%>
