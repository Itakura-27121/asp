<!-- vbs_ReferLimitDate.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : vbs_ReferLimitDate.asp
'*  機能概要    : テーブル参照下限日付取得用のVBScript共通関数
'*  備考        : 以下の2つのINCLUDEが前提
'*              : ・food/common_t/include_core.asp
'*              : ・food/common_t/selectbox_param/common.asp
'*  更新履歴    : Rev 17.4.28  No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村
'*              : Rev 23.4.6   V2A9-453 納品明細書の保持期間の延長対応(s-1207)・[MNT_プログラム別参照テーブル管理]を参照するように機能強化 by 吉村
'************************************************************************


'************************************************************************
'*  クラス名    : Class ReferLimitDate
'*  機能概要    : テーブル参照下限日付オブジェクト用クラス
'*  備考        : 後述の以下の関数の戻り値用。
'*              : ・cfGetReferLimitDateByKey_ForKigyoUser
'*              : ・cfGetReferLimitDateByKey_ByWorkTable
'*              : ・cfGetReferLimitDate_ForKigyoUser
'*              : ・cfGetReferLimitDate_ByWorkTable
'*  更新履歴    : Rev 17.4.28  No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村
'*              : Rev 23.4.6   V2A9-453 納品明細書の保持期間の延長対応(s-1207) by 吉村
'************************************************************************
Class ReferLimitDate
    Private m_strLimitDate       '下限日付（yyyy/MM/dd形式文字列） 
    Private m_strLimitGatsudo    '下限月度（yyyy/MM形式文字列） 
    Private m_strLimitNendo      '下限年度（yyyy形式文字列） 
    
    Public Sub Class_Initialize() '初期化処理（定義必須）
        m_strLimitDate = ""
        m_strLimitGatsudo = ""
        m_strLimitNendo = ""
    End Sub
    
    Public Sub Class_Terminate() '後処理（定義必須）
        m_strLimitDate = ""
        m_strLimitGatsudo = ""
        m_strLimitNendo = ""
    End Sub
    
    '************************************************************************
    '*  関数名      : Public Sub InitializeByDateAndFlags
    '*  機能概要    : 日付を指定する初期化処理
    '*  引数        : ByVal vstrLimitDate  : 下限日付
    '*              : ByVal vlngKessanM    : 年度締月（決算月・1～12）
    '*              : ByVal vlngKessanD    : 月度締日（決算日・1～28、99:月末）
    '*              : ByVal vlngNendoFlg   : 年度ﾌﾗｸﾞ（0:開始年、1:終了年）
    '*              : ByVal vlngGatsudoFlg : 月度ﾌﾗｸﾞ（0:開始年、1:終了年）
    '*  備考        : 日付以外を設定した場合、下限なしとみなし空文字で初期化する
    '************************************************************************
    Public Sub InitializeByDateAndFlags(ByVal vstrLimitDate, ByVal vlngKessanM, ByVal vlngKessanD, ByVal vlngNendoFlg, ByVal vlngGatsudoFlg)
        Dim xstrNendoDateF
        Dim xstrNendoDateT
        m_strLimitDate = ""
        m_strLimitGatsudo = ""
        m_strLimitNendo = ""
        If IsNull(vstrLimitDate) Then
            Exit Sub
        End If
        If Not(IsDate(vstrLimitDate)) Then
            Exit Sub
        End If
        m_strLimitDate = cfFormatDateYMD(CDate(vstrLimitDate))
        '下限月度を取得
        Call csGetGetudo(CDate(m_strLimitDate), vlngKessanD, vlngGatsudoFlg, m_strLimitGatsudo)
        '下限年度を取得
        m_strLimitNendo = cfGetTaisyoNendo(m_strLimitGatsudo, CStr(vlngKessanM), CStr(vlngKessanD), CLng(vlngNendoFlg), CStr(vlngGatsudoFlg))
        '下限年度の年度開始日 < 開始日の場合、下限年度に＋１年
        Call csChangeNendo(m_strLimitNendo, CStr(vlngKessanM), CStr(vlngKessanD), CLng(vlngNendoFlg), CStr(vlngGatsudoFlg), xstrNendoDateF, xstrNendoDateT)
        If DateDiff("d", xstrNendoDateF, m_strLimitDate) > 0 Then
            m_strLimitNendo = CStr(CLng(m_strLimitNendo) + 1)
        End If
    End Sub
    
    '************************************************************************
    '*  関数名      : Public Sub InitializeByLimit
    '*  機能概要    : 下限日付・下限月度・下限年度を指定する初期化処理
    '*  引数        : ByVal vstrLimitDate    : 下限日付
    '*              : ByVal vstrLimitGatsudo : 下限月度
    '*              : ByVal vstrLimitNendo   : 下限年度
    '*  備考        : 
    '************************************************************************
    Public Sub InitializeByLimit(ByVal vstrLimitDate, ByVal vstrLimitGatsudo, ByVal vstrLimitNendo)
        m_strLimitDate = vstrLimitDate
        m_strLimitGatsudo = vstrLimitGatsudo
        m_strLimitNendo = vstrLimitNendo
    End Sub
    
    '************************************************************************
    '*  関数名      : Public Property Get LimitDate
    '*  機能概要    : 下限日付の取得
    '*  引数        : 無し
    '*  戻り値      : 下限日付（yyyy/MM/dd形式） ※下限なしの場合空文字
    '************************************************************************
    Public Property Get LimitDate()
        LimitDate = m_strLimitDate
    End Property
    
    '************************************************************************
    '*  関数名      : Public Property Get LimitGatsudo
    '*  機能概要    : 下限月度の取得
    '*  引数        : 無し
    '*  戻り値      : 下限月度（yyyy/MM形式） ※下限なしの場合空文字
    '************************************************************************
    Public Property Get LimitGatsudo()
        LimitGatsudo = m_strLimitGatsudo
    End Property
    
    '************************************************************************
    '*  関数名      : Public Property Get LimitNendo
    '*  機能概要    : 下限年度の取得
    '*  引数        : 無し
    '*  戻り値      : 下限年度（yyyy形式） ※下限なしの場合空文字
    '************************************************************************
    Public Property Get LimitNendo()
        LimitNendo = m_strLimitNendo
    End Property
    
    '************************************************************************
    '*  関数名      : Public Property Get LimitText
    '*  機能概要    : 参照下限期間表示用テキストの取得
    '*  引数        : 無し
    '*  戻り値      : 参照下限期間表示用テキスト ※下限なしの場合空文字
    '************************************************************************
    Public Property Get LimitText()
        If m_strLimitNendo = "" Or m_strLimitGatsudo = "" Or m_strLimitDate = "" Then
            LimitText = ""
        Else
            LimitText = "年度：" & m_strLimitNendo & "、月度：" & m_strLimitGatsudo & "、日：" & m_strLimitDate & "以降のデータが参照可能です。"
        End If
    End Property
    
    '************************************************************************
    '*  関数名      : Public Property Get LimitDateText
    '*  機能概要    : 参照下限期間表示用テキスト(日)の取得
    '*  引数        : 無し
    '*  戻り値      : 参照下限期間表示用テキスト(日) ※下限なしの場合空文字
    '************************************************************************
    Public Property Get LimitDateText()
        If m_strLimitDate = "" Then
            LimitDateText = ""
        Else
            LimitDateText = m_strLimitDate & "以降のデータが参照可能です。"
        End If
    End Property
    
    '************************************************************************
    '*  関数名      : Public Property Get LimitGatsudoText
    '*  機能概要    : 参照下限期間表示用テキスト(月度)の取得
    '*  引数        : 無し
    '*  戻り値      : 参照下限期間表示用テキスト(月度) ※下限なしの場合空文字
    '************************************************************************
    Public Property Get LimitGatsudoText()
        If m_strLimitGatsudo = "" Then
            LimitGatsudoText = ""
        Else
            LimitGatsudoText = m_strLimitGatsudo & "月度以降のデータが参照可能です。"
        End If
    End Property
    
    '************************************************************************
    '*  関数名      : Public Property Get LimitNendoText
    '*  機能概要    : 参照下限期間表示用テキスト(年度)の取得
    '*  引数        : 無し
    '*  戻り値      : 参照下限期間表示用テキスト(年度) ※下限なしの場合空文字
    '************************************************************************
    Public Property Get LimitNendoText()
        If m_strLimitNendo = "" Then
            LimitNendoText = ""
        Else
            LimitNendoText = m_strLimitNendo & "年度以降のデータが参照可能です。"
        End If
    End Property
End Class


'************************************************************************
'*  関数名      : Function cfGetReferLimitDateByKey_ForKigyoUser
'*  機能概要    : テーブル参照下限日付オブジェクト取得処理（企業ユーザ用）
'*  引数        : ByVal vstrProgramKey  : プログラム識別キー(IN)
'*              : ByRef rReferLimitDate : テーブル参照下限日付オブジェクト(OUT)
'*  戻り値      : 処理中のＤＢアクセスの結果コード
'*              : SQL_SUCCESS     : 成功(テーブル参照下限日付をrReferLimitDateで返却)
'*              : SQL_NG_TIMEOUT  : 異常終了(タイムアウト)
'*              : SQL_NG_DEADLOCK : 異常終了(デッドロック)
'*              : SQL_NG          : 異常終了(その他のエラー)
'*  備考        : 事前にDB接続を行うこと
'*              : 
'*              : 呼び出し例）
'*              : Dim xResultCode
'*              : Dim xReferLimitDate
'*              : xResultCode = cfGetReferLimitDateByKey_ForKigyoUser("SAMPLE", xReferLimitDate)
'*              : Select Case xResultCode
'*              : Case SQL_SUCCESS
'*              :     'ＯＫ
'*              :     Call csWriteDebugLog("sample", "参照下限期間表示用テキスト＝" & xReferLimitDate.LimitText)
'*              : Case Else
'*              :     'SQL_NG
'*              :     If cfSystemRetryPossible(xResultCode) Then
'*              :         aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
'*              :     Else
'*              :         aplngResultCode = G_CON_RESULT_CODE_NG
'*              :     End If
'*              :     Exit Sub
'*              : End Select
'*              : 
'*  更新履歴    : Rev 23.4.6   V2A9-453 納品明細書の保持期間の延長対応(s-1207) by 吉村
'************************************************************************
Function cfGetReferLimitDateByKey_ForKigyoUser(ByVal vstrProgramKey, ByRef rReferLimitDate)
    Dim xstrTableNames
    Dim xDBResultCode
    
    cfGetReferLimitDateByKey_ForKigyoUser = SQL_NG
    
    xDBResultCode = cfGetTableNamesByProgramKey(vstrProgramKey, xstrTableNames)
    Select Case xDBResultCode
    Case SQL_SUCCESS
        cfGetReferLimitDateByKey_ForKigyoUser = cfGetReferLimitDate_ForKigyoUser(xstrTableNames, rReferLimitDate)
    Case SQL_DATA_NONE
        Call csWriteErrorLog("cfGetReferLimitDateByKey_ForKigyoUser(vbs_ReferLimitDate.asp)", Replace(MSG_INF005, "{0}", "プログラム別参照テーブル管理"))
        Exit Function
    Case Else
        'SQL_NG
        cfGetReferLimitDateByKey_ForKigyoUser = xDBResultCode
    End Select
    
End Function


'************************************************************************
'*  関数名      : Function cfInitializeReferLimitDateWorkTableByKey
'*  機能概要    : テーブル参照下限日付のワークテーブル初期化処理（主にFCジー・FCザー・SVRユーザ用）
'*  引数        : ByVal vstrProgramKey       : プログラム識別キー(IN)
'*              : ByVal vstrWorkCreateDate   : ワーク作成日時(IN)
'*              : ByVal vlngFcMode           : 0:通常、1:FCジー、2:FCザー、3:SVR(IN)
'*              : ByVal vlngTenpoKbn         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDate        : 閉店基点日(IN)
'*              : ByVal vstrFilterParameters : 追加のデータ絞込み指定情報（形式は後述）(IN)
'*  戻り値      : 処理中のＤＢアクセスの結果コード
'*              : SQL_SUCCESS     : 成功
'*              : SQL_NG_TIMEOUT  : 異常終了(タイムアウト)
'*              : SQL_NG_DEADLOCK : 異常終了(デッドロック)
'*              : SQL_NG          : 異常終了(その他のエラー)
'*  備考        : 事前にDB接続を行うこと
'*              : 
'*              : 年度締月、月度締日には当面の所[M_企業]の[決算月]、[決算日]を使用する。
'*              : 
'*              : ★「vstrFilterParameters」の指定方法について
'*              :   この引数は企業絞込みのためのパラメータとして作用する。
'*              :   特に絞り込みなしの場合は「""（空文字）」でよい。
'*              :   形式は「key=value,key=value,…」とする。
'*              :   現在はkeyとして以下の1つだけが有効
'*              :   ・DataFilterKubun:データ絞込区分（0:絞込なし、1:[M_在庫ｺﾝﾄﾛｰﾙ]の存在する企業のみに絞り込み、2:[M_在庫コントロール].[データ移行済フラグ]=1の企業のみに絞り込み）
'*              :   現時点の指定例）
'*              :     "DataFilterKubun=1"
'*              :   ※「vstrFilterParameters」将来の拡張に備えて文字列としている。
'*              : 
'*  更新履歴    : Rev 23.4.6   V2A9-453 納品明細書の保持期間の延長対応(s-1207) by 吉村
'************************************************************************
Function cfInitializeReferLimitDateWorkTableByKey(ByVal vstrProgramKey, ByVal vstrWorkCreateDate, ByVal vlngFcMode, ByVal vlngTenpoKbn, ByVal vstrKitenDate, ByVal vstrFilterParameters)
    Dim xstrTableNames
    Dim xDBResultCode
    
    cfInitializeReferLimitDateWorkTableByKey = SQL_NG
    
    xDBResultCode = cfGetTableNamesByProgramKey(vstrProgramKey, xstrTableNames)
    Select Case xDBResultCode
    Case SQL_SUCCESS
        cfInitializeReferLimitDateWorkTableByKey = cfInitializeReferLimitDateWorkTable(xstrTableNames, vstrWorkCreateDate, vlngFcMode, vlngTenpoKbn, vstrKitenDate, vstrFilterParameters)
    Case SQL_DATA_NONE
        Call csWriteErrorLog("cfInitializeReferLimitDateWorkTableByKey(vbs_ReferLimitDate.asp)", Replace(MSG_INF005, "{0}", "プログラム別参照テーブル管理"))
        Exit Function
    Case Else
        'SQL_NG
        cfInitializeReferLimitDateWorkTableByKey = xDBResultCode
    End Select
    
End Function


'************************************************************************
'*  関数名      : Function cfGetReferLimitDateByKey_ByWorkTable
'*  機能概要    : ワークテーブルを使用したテーブル参照下限日付オブジェクト取得処理（主にFCジー・FCザー・SVRユーザ用）
'*  引数        : ByVal vstrProgramKey     : プログラム識別キー(IN)
'*              : ByVal vstrKigyoCodes     : 企業CD（カンマ区切り文字列・省略時空文字）(IN)
'*              : ByVal vstrWorkCreateDate : ワーク作成日時(IN)
'*              : ByRef rReferLimitDate    : テーブル参照下限日付オブジェクト(OUT)
'*  戻り値      : 処理中のＤＢアクセスの結果コード
'*              : SQL_SUCCESS     : 成功(テーブル参照下限日付をrReferLimitDateで返却)
'*              : SQL_NG_TIMEOUT  : 異常終了(タイムアウト)
'*              : SQL_NG_DEADLOCK : 異常終了(デッドロック)
'*              : SQL_NG          : 異常終了(その他のエラー)
'*  備考        : 事前にDB接続を行うこと
'*              : 
'*              : 呼び出し例）
'*              : Dim xResultCode
'*              : Dim xReferLimitDate
'*              : xResultCode = cfGetReferLimitDateByKey_ByWorkTable("SAMPLE", "12340001", xstrWorkCreateDate, xReferLimitDate)
'*              : Select Case xResultCode
'*              : Case SQL_SUCCESS
'*              :     'ＯＫ
'*              :     Call csWriteDebugLog("sample", "参照下限期間表示用テキスト＝" & xReferLimitDate.LimitText)
'*              : Case Else
'*              :     'SQL_NG
'*              :     If cfSystemRetryPossible(xResultCode) Then
'*              :         aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
'*              :     Else
'*              :         aplngResultCode = G_CON_RESULT_CODE_NG
'*              :     End If
'*              :     Exit Sub
'*              : End Select
'*              : 
'*  更新履歴    : Rev 23.4.6   V2A9-453 納品明細書の保持期間の延長対応(s-1207) by 吉村
'************************************************************************
Function cfGetReferLimitDateByKey_ByWorkTable(ByVal vstrProgramKey, ByVal vstrKigyoCodes, ByVal vstrWorkCreateDate, ByRef rReferLimitDate)
    Dim xstrTableNames
    Dim xDBResultCode
    
    cfGetReferLimitDateByKey_ByWorkTable = SQL_NG
    
    xDBResultCode = cfGetTableNamesByProgramKey(vstrProgramKey, xstrTableNames)
    Select Case xDBResultCode
    Case SQL_SUCCESS
        cfGetReferLimitDateByKey_ByWorkTable = cfGetReferLimitDate_ByWorkTable(xstrTableNames, vstrKigyoCodes, vstrWorkCreateDate, rReferLimitDate)
    Case SQL_DATA_NONE
        Call csWriteErrorLog("cfGetReferLimitDateByKey_ByWorkTable(vbs_ReferLimitDate.asp)", Replace(MSG_INF005, "{0}", "プログラム別参照テーブル管理"))
        Exit Function
    Case Else
        'SQL_NG
        cfGetReferLimitDateByKey_ByWorkTable = xDBResultCode
    End Select
    
End Function


'************************************************************************
'*  関数名      : Function cfGetTableNamesByProgramKey
'*  機能概要    : テーブル名取得処理（内部用関数）
'*  引数        : ByVal vstrProgramKey : プログラム識別キー(IN)
'*              : ByRef rstrTableNames : テーブル名（カンマ区切り文字列）(OUT)
'*  戻り値      : 処理中のＤＢアクセスの結果コード
'*              : SQL_SUCCESS     : 成功(テーブル名をrstrTableNamesで返却)
'*              : SQL_NG_TIMEOUT  : 異常終了(タイムアウト)
'*              : SQL_NG_DEADLOCK : 異常終了(デッドロック)
'*              : SQL_NG          : 異常終了(その他のエラー)
'*  備考        : 以下の３つの関数用
'*              : ・cfGetReferLimitDateByKey_ForKigyoUser
'*              : ・cfInitializeReferLimitDateWorkTableByKey
'*              : ・cfGetReferLimitDateByKey_ByWorkTable
'*  更新履歴    : Rev 23.4.6   V2A9-453 納品明細書の保持期間の延長対応(s-1207) by 吉村
'************************************************************************
Function cfGetTableNamesByProgramKey(ByVal vstrProgramKey, ByRef rstrTableNames)
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    
    cfGetTableNamesByProgramKey = SQL_NG
    
    Set xParameterList = New ParameterList
    xSql = "SELECT [参照テーブル] FROM [MNT_プログラム別参照テーブル管理] WHERE [プログラム識別キー] = ? ORDER BY [参照テーブル]"
    Call xParameterList.AddVarchar(vstrProgramKey, 10) 'プログラム識別キー:varchar(10)
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "cfGetTableNamesByProgramKey(vbs_ReferLimitDate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rstrTableNames = ""
        For xIdx = 0 To xDBResult.RecordCnt - 1
            If xIdx > 0 Then
                rstrTableNames = rstrTableNames & ","
            End If
            rstrTableNames = rstrTableNames & CStr(xDBResult.RecordTbl(0, xIdx))
        Next
    Case SQL_DATA_NONE
        rstrTableNames = ""
    Case Else
        'SQL_NG
        cfGetTableNamesByProgramKey = xDBResult.Code
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    cfGetTableNamesByProgramKey = SQL_SUCCESS
    
End Function


'************************************************************************
'*  関数名      : Function cfGetReferLimitDate_ForKigyoUser
'*  機能概要    : テーブル参照下限日付オブジェクト取得処理（企業ユーザ用）
'*  引数        : ByVal vstrTableNames  : テーブル名（カンマ区切り文字列）(IN)
'*              : ByRef rReferLimitDate : テーブル参照下限日付オブジェクト(OUT)
'*  戻り値      : 処理中のＤＢアクセスの結果コード
'*              : SQL_SUCCESS     : 成功(テーブル参照下限日付をrReferLimitDateで返却)
'*              : SQL_NG_TIMEOUT  : 異常終了(タイムアウト)
'*              : SQL_NG_DEADLOCK : 異常終了(デッドロック)
'*              : SQL_NG          : 異常終了(その他のエラー)
'*  備考        : 事前にDB接続を行うこと
'*              : 
'*              : 呼び出し例）
'*              : Dim xResultCode
'*              : Dim xReferLimitDate
'*              : xResultCode = cfGetReferLimitDate_ForKigyoUser("A_日別売上F,A_日別売上予算F", xReferLimitDate)
'*              : Select Case xResultCode
'*              : Case SQL_SUCCESS
'*              :     'ＯＫ
'*              :     Call csWriteDebugLog("sample", "参照下限期間表示用テキスト＝" & xReferLimitDate.LimitText)
'*              : Case Else
'*              :     'SQL_NG
'*              :     If cfSystemRetryPossible(xResultCode) Then
'*              :         aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
'*              :     Else
'*              :         aplngResultCode = G_CON_RESULT_CODE_NG
'*              :     End If
'*              :     Exit Sub
'*              : End Select
'*              : 
'*  更新履歴    : Rev 17.4.28  No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村
'************************************************************************
Function cfGetReferLimitDate_ForKigyoUser(ByVal vstrTableNames, ByRef rReferLimitDate)
    Dim xstrLimitDate   '下限日付
    Dim xlngKessanM     '決算月
    Dim xlngKessanD     '決算日
    Dim xlngNendoFlg    '年度ﾌﾗｸﾞ
    Dim xlngGatsudoFlg  '月度ﾌﾗｸﾞ
    Dim xstrSysDate     'システム日付
    Dim xstrSysGatsudo  'システム月度
    Dim xstrSysNendo    'システム年度
    Dim xlngReferKubun  '参照区分
    Dim xlngReferRange  '参照期間
    Dim xstrTempDate    '下限日付（テーブル別）
    Dim xstrTempGatsudo '下限月度（テーブル別）
    Dim xstrTempNendo   '下限年度（テーブル別）
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xDummy
    Dim xArray
    Dim xIdx
    
    cfGetReferLimitDate_ForKigyoUser = SQL_NG
    
    If IsNull(vstrTableNames) Or vstrTableNames = "" Then
        Call csWriteErrorLog("cfGetReferLimitDate_ForKigyoUser(vbs_ReferLimitDate.asp)", "vstrTableNamesが未指定です")
        Exit Function
    End If
    
    
    Set xParameterList = New ParameterList
    'SQL文(ログイン企業の情報取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [決算月]"
    xSql = xSql & ",[決算日]"
    xSql = xSql & ",[年度ﾌﾗｸﾞ]"
    xSql = xSql & ",[月度ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0) '企業CD:numeric(8, 0)
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "cfGetReferLimitDate_ForKigyoUser(vbs_ReferLimitDate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        xlngKessanM     = CLng(xDBResult.RecordTbl(0,0))
        xlngKessanD     = CLng(xDBResult.RecordTbl(1,0))
        xlngNendoFlg    = CLng(xDBResult.RecordTbl(2,0))
        xlngGatsudoFlg  = CLng(xDBResult.RecordTbl(3,0))
        
        'システム日付・月度・年度取得
        xstrSysDate = cfFormatDateYMD(Now)
        Call csGetGetudo(xstrSysDate, xlngKessanD, xlngGatsudoFlg, xstrSysGatsudo)
        xstrSysNendo = cfGetTaisyoNendo(xstrSysGatsudo, xlngKessanM, xlngKessanD, xlngNendoFlg, xlngGatsudoFlg)
        
    Case SQL_DATA_NONE
        Call csWriteErrorLog("cfGetReferLimitDate_ForKigyoUser(vbs_ReferLimitDate.asp)", Replace(MSG_INF005, "{0}", "企業"))
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        cfGetReferLimitDate_ForKigyoUser = xDBResult.Code
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " ISNULL([M_ﾃｰﾌﾞﾙ保存企業別期間管理].[参照区分], [M_ﾃｰﾌﾞﾙ保存期間管理].[参照区分]) AS 参照区分"
    xSql = xSql & ",ISNULL([M_ﾃｰﾌﾞﾙ保存企業別期間管理].[参照期間], [M_ﾃｰﾌﾞﾙ保存期間管理].[参照期間]) AS 参照期間"
    xSql = xSql & " FROM [M_ﾃｰﾌﾞﾙ保存期間管理] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_ﾃｰﾌﾞﾙ保存企業別期間管理] WITH(NOLOCK)"
    xSql = xSql & " ON [M_ﾃｰﾌﾞﾙ保存企業別期間管理].[ﾃｰﾌﾞﾙID] = [M_ﾃｰﾌﾞﾙ保存期間管理].[ﾃｰﾌﾞﾙID]"
    xSql = xSql & " AND [M_ﾃｰﾌﾞﾙ保存企業別期間管理].[企業CD] = ?"
    Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0) '企業CD:numeric(8, 0)
    xSql = xSql & " AND [M_ﾃｰﾌﾞﾙ保存企業別期間管理].[参照期間] <> 0"
    xArray = Split(vstrTableNames, ",")
    xSql = xSql & " WHERE [M_ﾃｰﾌﾞﾙ保存期間管理].[ﾃｰﾌﾞﾙ名] IN ("
    For xIdx = 0 To UBound(xArray)
        If xIdx > 0 Then
            xSql = xSql & ", ?"
        Else
            xSql = xSql & "?"
        End If
        Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 50)      'ﾃｰﾌﾞﾙ名:varchar(50)
    Next
    xSql = xSql & ")"
    xSql = xSql & " AND ISNULL([M_ﾃｰﾌﾞﾙ保存企業別期間管理].[参照期間], [M_ﾃｰﾌﾞﾙ保存期間管理].[参照期間]) <> 0"
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "cfGetReferLimitDate_ForKigyoUser(vbs_ReferLimitDate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        xstrLimitDate = ""
        
        For xIdx = 0 To xDBResult.RecordCnt - 1
            xlngReferKubun = CLng(xDBResult.RecordTbl(0, xIdx))
            xlngReferRange = CLng(xDBResult.RecordTbl(1, xIdx))
            
            Select Case xlngReferKubun
            Case 0  '年
                '対象年度の年度開始日を取得
                xstrTempNendo = CStr(CLng(xstrSysNendo) - xlngReferRange)
                Call csChangeNendo(xstrTempNendo, xlngKessanM, xlngKessanD, xlngNendoFlg, xlngGatsudoFlg, xstrTempDate, xDummy)
            Case 1  '月
                '対象月度の月度開始日を取得
                xstrTempGatsudo = Left(cfFormatDateYMD(DateAdd("m", (-1) * xlngReferRange, CDate(xstrSysGatsudo & "/01"))), 7)
                Call csGetGetudoDate(xstrTempGatsudo, xlngKessanD, xlngGatsudoFlg, xstrTempDate, xDummy)
            Case 2  '日
                xstrTempDate = cfFormatDateYMD(DateAdd("d", (-1) * xlngReferRange, CDate(xstrSysDate)))
            End Select
            
            '最新日（値が最大）を求める
            If xstrLimitDate < xstrTempDate Then
                xstrLimitDate = xstrTempDate
            Else
                'Call csWriteDebugLog("cfGetReferLimitDate_ForKigyoUser(vbs_ReferLimitDate.asp)", xstrLimitDate & " >= " & xstrTempDate & "なので置き換えない")
            End If
        Next
    Case SQL_DATA_NONE
        xstrLimitDate = ""
    Case Else
        'SQL_NG
        cfGetReferLimitDate_ForKigyoUser = xDBResult.Code
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set rReferLimitDate = New ReferLimitDate
    Call rReferLimitDate.InitializeByDateAndFlags(xstrLimitDate, xlngKessanM, xlngKessanD, xlngNendoFlg, xlngGatsudoFlg)
    
    cfGetReferLimitDate_ForKigyoUser = SQL_SUCCESS
    
End Function


'************************************************************************
'*  関数名      : Function cfInitializeReferLimitDateWorkTable
'*  機能概要    : テーブル参照下限日付のワークテーブル初期化処理（主にFCジー・FCザー・SVRユーザ用）
'*  引数        : ByVal vstrTableNames       : テーブル名（カンマ区切り文字列）(IN)
'*              : ByVal vstrWorkCreateDate   : ワーク作成日時(IN)
'*              : ByVal vlngFcMode           : 0:通常、1:FCジー、2:FCザー、3:SVR(IN)
'*              : ByVal vlngTenpoKbn         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDate        : 閉店基点日(IN)
'*              : ByVal vstrFilterParameters : 追加のデータ絞込み指定情報（形式は後述）(IN)
'*  戻り値      : 処理中のＤＢアクセスの結果コード
'*              : SQL_SUCCESS     : 成功
'*              : SQL_NG_TIMEOUT  : 異常終了(タイムアウト)
'*              : SQL_NG_DEADLOCK : 異常終了(デッドロック)
'*              : SQL_NG          : 異常終了(その他のエラー)
'*  備考        : 事前にDB接続を行うこと
'*              : 
'*              : 年度締月、月度締日には当面の所[M_企業]の[決算月]、[決算日]を使用する。
'*              : 
'*              : ★「vstrFilterParameters」の指定方法について
'*              :   この引数は企業絞込みのためのパラメータとして作用する。
'*              :   特に絞り込みなしの場合は「""（空文字）」でよい。
'*              :   形式は「key=value,key=value,…」とする。
'*              :   現在はkeyとして以下の1つだけが有効
'*              :   ・DataFilterKubun:データ絞込区分（0:絞込なし、1:[M_在庫ｺﾝﾄﾛｰﾙ]の存在する企業のみに絞り込み、2:[M_在庫コントロール].[データ移行済フラグ]=1の企業のみに絞り込み）
'*              :   現時点の指定例）
'*              :     "DataFilterKubun=1"
'*              :   ※「vstrFilterParameters」将来の拡張に備えて文字列としている。
'*              : 
'*  更新履歴    : Rev 17.4.28  No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村
'*              : Rev 23.4.6   V2A9-453 納品明細書の保持期間の延長対応(s-1207)・[MNT_プログラム別参照テーブル管理]を参照するように機能強化 by 吉村
'************************************************************************
Function cfInitializeReferLimitDateWorkTable(ByVal vstrTableNames, ByVal vstrWorkCreateDate, ByVal vlngFcMode, ByVal vlngTenpoKbn, ByVal vstrKitenDate, ByVal vstrFilterParameters)
    Dim xlngLogonKigyoCd    'ログオン企業CD
    Dim xstrLogonUserId     'ログオンユーザ
    Dim xstrSysDate         'システム日付
    Dim xlngDataFilterKubun 'データ絞込区分（0:絞込なし、1:[M_在庫ｺﾝﾄﾛｰﾙ]の存在する企業のみに絞り込み、2:[M_在庫コントロール].[データ移行済フラグ]=1の企業のみに絞り込み）
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xKeyValue
    Dim xIdx
    
    cfInitializeReferLimitDateWorkTable = SQL_NG
    
    If IsNull(vstrTableNames) Or vstrTableNames = "" Then
        Call csWriteErrorLog("cfInitializeReferLimitDateWorkTable(vbs_ReferLimitDate.asp)", "vstrTableNamesが未指定です")
        Exit Function
    End If
    If IsNull(vstrWorkCreateDate) Or vstrWorkCreateDate = "" Then
        Call csWriteErrorLog("cfInitializeReferLimitDateWorkTable(vbs_ReferLimitDate.asp)", "vstrWorkCreateDateが未指定です")
        Exit Function
    End If
    
    
    xlngLogonKigyoCd = cfTryCLng(Trim(Session("wk_ComCd")), 0)
    xstrLogonUserId = Trim(Session("LogonId"))
    xstrSysDate = cfFormatDateYMD(Now)
    xlngDataFilterKubun = G_CON_KIGYO_DATA_FILTER_NONE
    
    If vstrFilterParameters > "" Then
        xArray = Split(vstrFilterParameters, ",")
        For xIdx = 0 To UBound(xArray)
            xKeyValue  = Split(Trim(xArray(xIdx)), "=")
            If UBound(xKeyValue) = 1 Then
                If Trim(xKeyValue(0)) = "DataFilterKubun" Then
                    xlngDataFilterKubun = cfTryCLng(Trim(xKeyValue(1)), G_CON_KIGYO_DATA_FILTER_NONE)
                End If
            End If
        Next
    End If
    
    Set xParameterList = New ParameterList
    'SQL文(事前削除)
    xSql = ""
    xSql = xSql & "DELETE FROM [WM_テーブル参照下限期間]"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)  '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'サーバー名, varchar(20)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "cfInitializeReferLimitDateWorkTable(vbs_ReferLimitDate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        cfInitializeReferLimitDateWorkTable = xDBResult.Code
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    'SQL文(一括登録)
    xSql = ""
    xSql = xSql & "INSERT INTO [WM_テーブル参照下限期間] "
    xSql = xSql & "([作成日時]"
    xSql = xSql & ",[SESSIONID]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[テーブルID]"
    xSql = xSql & ",[テーブル名]"
    xSql = xSql & ",[参照区分]"
    xSql = xSql & ",[参照期間]"
    xSql = xSql & ",[年度締月]"
    xSql = xSql & ",[月度締日]"
    xSql = xSql & ",[年度ﾌﾗｸﾞ]"
    xSql = xSql & ",[月度ﾌﾗｸﾞ]"
    xSql = xSql & ",[下限日付]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [作成日時]"
    xSql = xSql & ",? AS [SESSIONID]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)  '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'サーバー名, varchar(20)
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[ﾃｰﾌﾞﾙID]"
    xSql = xSql & ",[ﾃｰﾌﾞﾙ名]"
    xSql = xSql & ",参照区分"
    xSql = xSql & ",参照期間"
    xSql = xSql & ",年度締月"
    xSql = xSql & ",月度締日"
    xSql = xSql & ",[年度ﾌﾗｸﾞ]"
    xSql = xSql & ",[月度ﾌﾗｸﾞ]"
    xSql = xSql & ",CASE 参照区分"
    xSql = xSql & " WHEN 0" '年：システム日の対象期間年前の年度開始日（※システム年の年度開始日に対して、対象期間年前または対象期間+1年を求めて算出）
    xSql = xSql & " THEN"
    xSql = xSql & "     CASE WHEN 月度締日 = 99"
    xSql = xSql & "     THEN"
    xSql = xSql & "         CONVERT(varchar, DATEADD(YEAR"
    xSql = xSql & "             , (CASE WHEN DATEPART(MONTH, ?) > 年度締月"
    xSql = xSql & "                THEN -1 * 参照期間"
    xSql = xSql & "                ELSE -1 * (参照期間+1)"
    xSql = xSql & "                END)"
    xSql = xSql & "             , DATEADD(MONTH, 1, CONVERT(date, LEFT(?, 5) + CONVERT(varchar,年度締月) + '/01')) ), 111)"
    Call xParameterList.AddVarchar(xstrSysDate, 10)   'システム日付, varchar(10)
    Call xParameterList.AddVarchar(xstrSysDate, 10)   'システム日付, varchar(10)
    xSql = xSql & "     ELSE"
    xSql = xSql & "         CONVERT(varchar, DATEADD(YEAR"
    xSql = xSql & "             , (CASE WHEN DATEPART(MONTH, ?) > 年度締月 Or (DATEPART(MONTH, ?) = 年度締月 And DATEPART(DAY, ?) > 月度締日)"
    xSql = xSql & "                THEN -1 * 参照期間"
    xSql = xSql & "                ELSE -1 * (参照期間+1)"
    xSql = xSql & "                END)"
    xSql = xSql & "             , DATEADD(DAY, 1, CONVERT(date, LEFT(?, 5) + CONVERT(varchar,年度締月) + '/' + CONVERT(varchar,月度締日))) ), 111)"
    Call xParameterList.AddVarchar(xstrSysDate, 10)   'システム日付, varchar(10)
    Call xParameterList.AddVarchar(xstrSysDate, 10)   'システム日付, varchar(10)
    Call xParameterList.AddVarchar(xstrSysDate, 10)   'システム日付, varchar(10)
    Call xParameterList.AddVarchar(xstrSysDate, 10)   'システム日付, varchar(10)
    xSql = xSql & "     END"
    xSql = xSql & " WHEN 1" '月：システム日の対象期間月前の月度開始日（※システム年月の月度開始日に対して、対象期間か月前または対象期間+1か月前を求めて算出）
    xSql = xSql & " THEN"
    xSql = xSql & "     CASE WHEN 月度締日 = 99"
    xSql = xSql & "     THEN CONVERT(VARCHAR, DATEADD(MONTH, -1 * 参照期間, LEFT(?, 8) + '01'), 111)"
    Call xParameterList.AddVarchar(xstrSysDate, 10)   'システム日付, varchar(10)
    xSql = xSql & "     ELSE"
    xSql = xSql & "         CONVERT(varchar, DATEADD(MONTH"
    xSql = xSql & "             , (CASE WHEN DATEPART(DAY, ?) > 月度締日"
    xSql = xSql & "                THEN -1 * 参照期間"
    xSql = xSql & "                ELSE -1 * (参照期間+1)"
    xSql = xSql & "                END)"
    xSql = xSql & "             , DATEADD(DAY, 1, CONVERT(date, LEFT(?, 8) + CONVERT(varchar,月度締日))) ), 111)"
    Call xParameterList.AddVarchar(xstrSysDate, 10)   'システム日付, varchar(10)
    Call xParameterList.AddVarchar(xstrSysDate, 10)   'システム日付, varchar(10)
    xSql = xSql & "     END"
    xSql = xSql & " WHEN 2" '日：システム日の対象期間日前
    xSql = xSql & " THEN CONVERT(varchar, DATEADD(DAY, -1 * 参照期間, ?), 111)"
    Call xParameterList.AddVarchar(xstrSysDate, 10)   'システム日付, varchar(10)
    xSql = xSql & " ELSE ''"
    xSql = xSql & " END AS 下限日付"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [M_企業].[企業CD]"
    xSql = xSql & ",[M_ﾃｰﾌﾞﾙ保存期間管理].[ﾃｰﾌﾞﾙID]"
    xSql = xSql & ",[M_ﾃｰﾌﾞﾙ保存期間管理].[ﾃｰﾌﾞﾙ名]"
    xSql = xSql & ",ISNULL([M_ﾃｰﾌﾞﾙ保存企業別期間管理].[参照区分], [M_ﾃｰﾌﾞﾙ保存期間管理].[参照区分]) AS 参照区分"
    xSql = xSql & ",ISNULL([M_ﾃｰﾌﾞﾙ保存企業別期間管理].[参照期間], [M_ﾃｰﾌﾞﾙ保存期間管理].[参照期間]) AS 参照期間"
    xSql = xSql & ",[M_企業].[決算月] AS 年度締月"
    xSql = xSql & ",[M_企業].[年度ﾌﾗｸﾞ]"
    xSql = xSql & ",[M_企業].[決算日] AS 月度締日"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_ﾃｰﾌﾞﾙ保存期間管理] WITH(NOLOCK)"
    xSql = xSql & " CROSS JOIN [M_企業] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_ﾃｰﾌﾞﾙ保存企業別期間管理] WITH(NOLOCK)"
    xSql = xSql & " ON [M_ﾃｰﾌﾞﾙ保存企業別期間管理].[ﾃｰﾌﾞﾙID] = [M_ﾃｰﾌﾞﾙ保存期間管理].[ﾃｰﾌﾞﾙID]"
    xSql = xSql & " AND [M_ﾃｰﾌﾞﾙ保存企業別期間管理].[企業CD] = [M_企業].[企業CD]"
    xSql = xSql & " AND [M_ﾃｰﾌﾞﾙ保存企業別期間管理].[参照期間] <> 0"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM ("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vlngFcMode, xlngLogonKigyoCd, xstrLogonUserId, vlngTenpoKbn, vstrKitenDate, "0", "0", xParameterList)
    xSql = xSql & ") AS WK_店舗"
    xSql = xSql & " WHERE WK_店舗.[企業CD] = [M_企業].[企業CD]"
    xSql = xSql & ")"
    If xlngDataFilterKubun = G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_CONTROL Or xlngDataFilterKubun = G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_MIGRATION Then
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_在庫ｺﾝﾄﾛｰﾙ]"
        xSql = xSql & " WHERE [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = [M_企業].[企業CD]"
        If xlngDataFilterKubun = G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_MIGRATION Then
            xSql = xSql & " AND [M_在庫ｺﾝﾄﾛｰﾙ].[ﾃﾞｰﾀ移行済ﾌﾗｸﾞ] = 1"
        End If
        xSql = xSql & ")"
    End If
    xArray = Split(vstrTableNames, ",")
    xSql = xSql & " AND [M_ﾃｰﾌﾞﾙ保存期間管理].[ﾃｰﾌﾞﾙ名] IN ("
    For xIdx = 0 To UBound(xArray)
        If xIdx > 0 Then
            xSql = xSql & ", ?"
        Else
            xSql = xSql & "?"
        End If
        Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 50)      'ﾃｰﾌﾞﾙ名:varchar(50)
    Next
    xSql = xSql & ")"
    xSql = xSql & " AND ISNULL([M_ﾃｰﾌﾞﾙ保存企業別期間管理].[参照期間], [M_ﾃｰﾌﾞﾙ保存期間管理].[参照期間]) <> 0"
    xSql = xSql & ") AS TMP"
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "cfInitializeReferLimitDateWorkTable(vbs_ReferLimitDate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        cfInitializeReferLimitDateWorkTable = xDBResult.Code
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    'SQL文(月度算出)
    xSql = ""
    xSql = xSql & "UPDATE [WM_テーブル参照下限期間] SET"
    xSql = xSql & " [下限月度] = dbo.fn_GetGetsudo([下限日付], [月度締日], [月度ﾌﾗｸﾞ])"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)  '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'サーバー名, varchar(20)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "cfInitializeReferLimitDateWorkTable(vbs_ReferLimitDate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        cfInitializeReferLimitDateWorkTable = xDBResult.Code
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    'SQL文(年度算出)
    xSql = ""
    xSql = xSql & "UPDATE [WM_テーブル参照下限期間] SET"
    xSql = xSql & " [下限年度] = dbo.fn_GetNendo([下限月度], [年度締月], [月度締日], [年度ﾌﾗｸﾞ], [月度ﾌﾗｸﾞ])"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)  '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'サーバー名, varchar(20)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "cfInitializeReferLimitDateWorkTable(vbs_ReferLimitDate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        cfInitializeReferLimitDateWorkTable = xDBResult.Code
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    'SQL文(年度開始日算出)
    xSql = ""
    xSql = xSql & "UPDATE [WM_テーブル参照下限期間] SET"
    xSql = xSql & " [年度開始日] = LEFT(dbo.fn_GetNendoHanni2([下限年度], [年度締月], [月度締日], [年度ﾌﾗｸﾞ], [月度ﾌﾗｸﾞ]), 10)"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)  '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'サーバー名, varchar(20)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "cfInitializeReferLimitDateWorkTable(vbs_ReferLimitDate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        cfInitializeReferLimitDateWorkTable = xDBResult.Code
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    cfInitializeReferLimitDateWorkTable = SQL_SUCCESS
    
End Function


'************************************************************************
'*  関数名      : Function cfGetReferLimitDate_ByWorkTable
'*  機能概要    : ワークテーブルを使用したテーブル参照下限日付オブジェクト取得処理（主にFCジー・FCザー・SVRユーザ用）
'*  引数        : ByVal vstrTableNames     : テーブル名（カンマ区切り文字列・省略時空文字）(IN)
'*              : ByVal vstrKigyoCodes     : 企業CD（カンマ区切り文字列・省略時空文字）(IN)
'*              : ByVal vstrWorkCreateDate : ワーク作成日時(IN)
'*              : ByRef rReferLimitDate    : テーブル参照下限日付オブジェクト(OUT)
'*  戻り値      : 処理中のＤＢアクセスの結果コード
'*              : SQL_SUCCESS     : 成功(テーブル参照下限日付をrReferLimitDateで返却)
'*              : SQL_NG_TIMEOUT  : 異常終了(タイムアウト)
'*              : SQL_NG_DEADLOCK : 異常終了(デッドロック)
'*              : SQL_NG          : 異常終了(その他のエラー)
'*  備考        : 事前にDB接続を行うこと
'*              : 
'*              : 呼び出し例）
'*              : Dim xResultCode
'*              : Dim xReferLimitDate
'*              : xResultCode = cfGetReferLimitDate_ByWorkTable("", "12340001,12340002", xstrWorkCreateDate, xReferLimitDate)
'*              : Select Case xResultCode
'*              : Case SQL_SUCCESS
'*              :     'ＯＫ
'*              :     Call csWriteDebugLog("sample", "参照下限期間表示用テキスト＝" & xReferLimitDate.LimitText)
'*              : Case Else
'*              :     'SQL_NG
'*              :     If cfSystemRetryPossible(xResultCode) Then
'*              :         aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
'*              :     Else
'*              :         aplngResultCode = G_CON_RESULT_CODE_NG
'*              :     End If
'*              :     Exit Sub
'*              : End Select
'*              : 
'*  更新履歴    : Rev 17.4.28  No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村
'*              : Rev 23.4.6   V2A9-453 納品明細書の保持期間の延長対応(s-1207)・[MNT_プログラム別参照テーブル管理]を参照するように機能強化 by 吉村
'************************************************************************
Function cfGetReferLimitDate_ByWorkTable(ByVal vstrTableNames, ByVal vstrKigyoCodes, ByVal vstrWorkCreateDate, ByRef rReferLimitDate)
    Dim xLimitArray(2)
    Dim xLimitIdx
    Dim xNendoFrom
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    cfGetReferLimitDate_ByWorkTable = SQL_NG
    
    If IsNull(vstrWorkCreateDate) Or vstrWorkCreateDate = "" Then
        Call csWriteErrorLog("cfGetReferLimitDate_ByWorkTable(vbs_ReferLimitDate.asp)", "vstrWorkCreateDateが未指定です")
        Exit Function
    End If
    
    
    Set xParameterList = New ParameterList
    For xLimitIdx = 0 To 2
        'SQL文
        xSql = ""
        xSql = xSql & "SELECT TOP 1"
        Select Case xLimitIdx
        Case 0
            xSql = xSql & " [下限日付]"
        Case 1
            xSql = xSql & " [下限月度]"
        Case 2
            xSql = xSql & " [下限年度],[年度開始日]"
        End Select
        xSql = xSql & " FROM [WM_テーブル参照下限期間] WITH(NOLOCK)"
        xSql = xSql & " WHERE [作成日時] = ?"
        xSql = xSql & " AND [SESSIONID] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
        Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)  '作成日時, varchar(19)
        Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)   'サーバー名, varchar(20)
        If vstrKigyoCodes > "" Then
            xArray = Split(vstrKigyoCodes, ",")
            xSql = xSql & " AND [企業CD] IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 8, 0)    '企業CD:numeric(8, 0)
            Next
            xSql = xSql & ")"
        End If
        If vstrTableNames > "" Then
            xArray = Split(vstrTableNames, ",")
            xSql = xSql & " AND [ﾃｰﾌﾞﾙ名] IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 50)      'ﾃｰﾌﾞﾙ名:varchar(50)
            Next
            xSql = xSql & ")"
        End If
        xSql = xSql & " ORDER BY"
        Select Case xLimitIdx
        Case 0
            xSql = xSql & " [下限日付] DESC"
        Case 1
            xSql = xSql & " [下限月度] DESC"
        Case 2
            xSql = xSql & " [下限年度] DESC"
        End Select
        
        Set xDBResult = cfSelectArrayData(xSql, xParameterList, "cfGetReferLimitDate_ByWorkTable(vbs_ReferLimitDate.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            xLimitArray(xLimitIdx) = CStr(xDBResult.RecordTbl(0, 0))
            If xLimitIdx = 2 Then
                xNendoFrom = CStr(xDBResult.RecordTbl(1, 0))
            End If
        Case SQL_DATA_NONE
            xLimitArray(xLimitIdx) = ""
            xNendoFrom = ""
        Case Else
            'SQL_NG
            cfGetReferLimitDate_ByWorkTable = xDBResult.Code
            Set xParameterList = Nothing
            Exit Function
        End Select
        xParameterList.Clear
    Next
    Set xParameterList = Nothing
    
    If xNendoFrom > "" Then
        If DateDiff("d", xNendoFrom, xLimitArray(0)) > 0 Then
            '下限年度の年度開始日 < 下限日付の場合、下限年度に＋１年
            xLimitArray(2) = CStr(CLng(xLimitArray(2)) + 1)
        End If
    End If
    
    Set rReferLimitDate = New ReferLimitDate
    Call rReferLimitDate.InitializeByLimit(xLimitArray(0), xLimitArray(1), xLimitArray(2))
    
    cfGetReferLimitDate_ByWorkTable = SQL_SUCCESS
    
End Function
%>
