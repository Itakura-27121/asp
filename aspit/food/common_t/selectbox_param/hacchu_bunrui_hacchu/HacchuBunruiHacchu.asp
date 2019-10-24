<!-- HacchuBunruiHacchu.asp -->

<%
'************************************************************************
'*  モジュール名: HacchuBunruiHacchu.asp
'*  機能概要    : 発注分類セレクト共通処理(発注関係)
'*  備考        : ★★★★★★★★★★★★★★★★★★★★★★★★
'*              : ★  この発注分類はselectbox_param/shiiresaki  ★
'*              : ★  とは連動出来ないので注意！！              ★
'*              : ★★★★★★★★★★★★★★★★★★★★★★★★
'*  更新履歴    : Rev 13.11.11 新規作成 by 安田
'*              : Rev 13.12.1  OB制御区分を出力するモードを追加 by 田坂
'*              : Rev 14. 1.30 全体的に改修 by 田坂
'*              : Rev 16.11.25 [H_発注方法管理F]の参照を除去（必要な場合画面側で「(ID名)_InitValue」に指定） by 吉村
'************************************************************************


Function cfIsExistHacchuBunruiHacchuList_Param( _
                                               ByVal vTenpoCD _
                                             , ByVal vBumonCD _
                                             , ByVal vShiiresakiKubun _
                                             , ByVal vShiiresakiCD _
                                             , ByVal vOutputType _
                                             , ByVal vblnLogFlg _
                                             )
'************************************************************************
'*  関数名      : Function cfIsExistHacchuBunruiHacchuList_Param
'*  機能概要    : 発注分類リストデータの存在チェック
'*  引数        : ByVal vTenpoCD        ：店舗CD(指定しない時は"")
'*              : ByVal vBumonCD        ：部門CD(指定しない時は"")
'*              : ByVal vShiiresakiKubun：仕入先区分(1：仕入先、2：配送部門)(指定しない時は"")
'*              : ByVal vShiiresakiCD   ：仕入先CD(指定しない時は"")
'*              : ByVal vOutputType     ：出力区分(指定しない時は"")
'*              : ByVal vblnLogFlg      ：デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13.11.11 新規作成 by 安田
'*              : Rev 14. 1.30 全体的に改修 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xobjMHacchuControl
    
    cfIsExistHacchuBunruiHacchuList_Param = False
    
    '[M_発注ｺﾝﾄﾛｰﾙ]情報の取得
    Set xobjMHacchuControl = New MHacchuControl_hacchu_bunrui_hacchu
    If Not xobjMHacchuControl.afLoadByLogonKigyoCd(Session("wk_ComCd")) Then
        Call csOutputLogTxt(err.number, "(HacchuBunruiHacchu.asp):[M_発注ｺﾝﾄﾛｰﾙ]なし", "Error", "selectbox_param")
        Set xobjMHacchuControl = Nothing
        Exit Function
    End If
    
    Set xParameterList = New ParameterList
    
    'SQL生成
    Call asCreateSqlhacchu_bunrui_hacchu(xSql _
                                        ,xParameterList _
                                        ,Session("wk_ComCd") _
                                        ,cfTryCLng(vTenpoCD, 0) _
                                        ,cfTryCLng(vBumonCD, 0) _
                                        ,cfTryCLng(vShiiresakiKubun, 0) _
                                        ,cfTryCLng(vShiiresakiCD, 0) _
                                        ,cfTryCLng(vOutputType, 0) _
                                        ,xobjMHacchuControl _
                                        )
    'SQL実行
    If cfIsExistData_Param(xSql, xParameterList, "cfIsExistHacchuBunruiHacchuList_Param(HacchuBunruiHacchu.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
        cfIsExistHacchuBunruiHacchuList_Param = True
    End If
    
    Set xParameterList = Nothing
    Set xobjMHacchuControl = Nothing
    
End Function

'************************************************************************
'*  クラス名    : Class MHacchuControl_hacchu_bunrui_hacchu
'*  機能概要    : [M_発注ｺﾝﾄﾛｰﾙ]情報格納用クラス
'*  備考        : ★重要★
'*              : このClassは発注分類セレクト(発注関係)共通部品内専用であり、
'*              : 他の共通部品・各画面で使用してはならない。
'*  更新履歴    : Rev 16.11.25 新規作成・[H_発注方法管理F]の参照を除去（必要な場合画面側で「(ID名)_InitValue」に指定） by 吉村
'************************************************************************
Class MHacchuControl_hacchu_bunrui_hacchu
    Private m_Use_NoSelect,m_Use_Unregistered,m_Use_Registered,m_ControlHB_Bumon,m_ControlHB_Shiiresaki
    
    Public Sub Class_Initialize() '初期化処理（定義必須）
    End Sub
    
    Public Sub Class_Terminate() '後処理（定義必須）
    End Sub
    
    '************************************************************************
    '*  関数名      : Public Property Get Use_NoSelect
    '*  機能概要    : [M_発注ｺﾝﾄﾛｰﾙ].[発注分類表示内容_選択なし]
    '************************************************************************
    Public Property Get Use_NoSelect()
        Use_NoSelect = m_Use_NoSelect
    End Property
    
    '************************************************************************
    '*  関数名      : Public Property Get Use_Unregistered
    '*  機能概要    : [M_発注ｺﾝﾄﾛｰﾙ].[発注分類表示内容_未登録]
    '************************************************************************
    Public Property Get Use_Unregistered()
        Use_Unregistered = m_Use_Unregistered
    End Property
    
    '************************************************************************
    '*  関数名      : Public Property Get Use_Registered
    '*  機能概要    : [M_発注ｺﾝﾄﾛｰﾙ].[発注分類表示内容_全食材]
    '************************************************************************
    Public Property Get Use_Registered()
        Use_Registered = m_Use_Registered
    End Property
    
    '************************************************************************
    '*  関数名      : Public Property Get ControlHB_Bumon
    '*  機能概要    : [M_発注ｺﾝﾄﾛｰﾙ].[発注分類表示制御使用ﾌﾗｸﾞ_部門]
    '************************************************************************
    Public Property Get ControlHB_Bumon()
        ControlHB_Bumon = m_ControlHB_Bumon
    End Property
    
    '************************************************************************
    '*  関数名      : Public Property Get ControlHB_Shiiresaki
    '*  機能概要    : [M_発注ｺﾝﾄﾛｰﾙ].[発注分類表示制御使用ﾌﾗｸﾞ_仕入先]
    '************************************************************************
    Public Property Get ControlHB_Shiiresaki()
        ControlHB_Shiiresaki = m_ControlHB_Shiiresaki
    End Property
    
    '************************************************************************
    '*  関数名      : afLoadByLogonKigyoCd
    '*  機能概要    : 初期化処理
    '*  引数        : ByVal vlngLogonKigyoCd：ログオン企業CD
    '*  戻り値      : True:正常時、False:異常時
    '*  備考        : 事前にDB接続を行うこと
    '*  更新履歴    : Rev 16.11.25 新規作成 by 吉村
    '************************************************************************
    Public Function afLoadByLogonKigyoCd(ByVal vlngLogonKigyoCd)
        Dim xSql
        Dim xParameterList
        Dim xResultCd
        Dim xTempCnt
        Dim xTempTbl()
        
        afLoadByLogonKigyoCd = False
        
        Set xParameterList = New ParameterList
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " [発注分類表示内容_選択なし]"
        xSql = xSql & ",[発注分類表示内容_未登録]"
        xSql = xSql & ",[発注分類表示内容_全食材]"
        xSql = xSql & ",[発注分類表示制御使用ﾌﾗｸﾞ_仕入先]"
        xSql = xSql & ",[発注分類表示制御使用ﾌﾗｸﾞ_部門]"
        xSql = xSql & " FROM [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)  '企業CD
        
        xResultCd = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afLoadByLogonKigyoCd(HacchuBunruiHacchu.asp)", "selectbox_param", agblnDebugMode)
        Select Case xResultCd
        Case SQL_SUCCESS
            m_Use_NoSelect          = CLng(xTempTbl(0,0))
            m_Use_Unregistered      = CLng(xTempTbl(1,0))
            m_Use_Registered        = CLng(xTempTbl(2,0))
            m_ControlHB_Shiiresaki  = CLng(xTempTbl(3,0))
            m_ControlHB_Bumon       = CLng(xTempTbl(4,0))
            afLoadByLogonKigyoCd = True
        Case Else
            'SQL_NG,SQL_DATA_NONE
        End Select
        Set xParameterList = Nothing
        
    End Function
End Class


'************************************************************************
'*  関数名      : asCreateSqlhacchu_bunrui_hacchu
'*  機能概要    : SQL生成
'*  引数        : ByRef rSql              ：生成結果SQL
'*              : ByRef rParameterList    ：生成結果パラメーターリスト
'*              : ByVal vlngLogonKigyoCd   ：ログオン企業CD
'*              : ByVal vlngTenpoCD          ：店舗CD
'*              : ByVal vlngBumonCD          ：部門CD
'*              : ByVal vlngShiiresakiKubun  ：仕入先区分(1：仕入先、2：配送部門)
'*              : ByVal vlngShiiresakiCD     ：仕入先CD
'*              : ByVal vlngOutputType       ：出力区分
'*              : ByVal vobjMHacchuControl：[M_発注ｺﾝﾄﾛｰﾙ]情報
'*  備考        : ★重要★
'*              : この関数は発注分類セレクト(発注関係)共通部品内専用であり、
'*              : 他の共通部品・各画面で使用してはならない。
'*  更新履歴    : Rev 14. 1.30 新規作成 by 田坂
'*              : Rev 14. 2. 4 H_発注方法管理Fの追加 by 安田
'*              : Rev 14. 6.10 発注分類規定値優先フラグ追加 by 安田
'*              : Rev 16.11.25 [H_発注方法管理F]の参照を除去（必要な場合画面側で「(ID名)_InitValue」に指定） by 吉村
'************************************************************************
Sub asCreateSqlhacchu_bunrui_hacchu(ByRef rSql _
                                   ,ByRef rParameterList _
                                   ,ByVal vlngLogonKigyoCd _
                                   ,ByVal vlngTenpoCD _
                                   ,ByVal vlngBumonCD _
                                   ,ByVal vlngShiiresakiKubun _
                                   ,ByVal vlngShiiresakiCD _
                                   ,ByVal vlngOutputType _
                                   ,ByVal vobjMHacchuControl _
                                   )
    rSql = ""
    rParameterList.Clear()
    
    Select Case vlngOutputType
    Case 1
        '○オーダーブック追加用
        '店舗発注分類
        rSql = rSql & afGetSelectSqlHacchuBunruiHacchu_Tenpo_HB(rParameterList, vlngLogonKigyoCd, vlngTenpoCD, vlngBumonCD, vlngShiiresakiKubun, vlngShiiresakiCD, vlngOutputType, vobjMHacchuControl)
    Case 2
        '○オーダーブック関連項目出力なし
        '選択無し、店舗発注分類、業態発注分類
        rSql = rSql & afGetSelectSqlHacchuBunruiHacchu_NoSelect(vobjMHacchuControl)
        rSql = rSql & " UNION ALL "
        rSql = rSql & afGetSelectSqlHacchuBunruiHacchu_Tenpo_HB(rParameterList, vlngLogonKigyoCd, vlngTenpoCD, vlngBumonCD, vlngShiiresakiKubun, vlngShiiresakiCD, vlngOutputType, vobjMHacchuControl)
        rSql = rSql & " UNION ALL "
        rSql = rSql & afGetSelectSqlHacchuBunruiHacchu_Gyotai_HB(rParameterList, vlngLogonKigyoCd, vlngTenpoCD, vlngBumonCD, vlngShiiresakiKubun, vlngShiiresakiCD, vlngOutputType, vobjMHacchuControl)
    Case Else
        '○全て
        '選択無し、店舗発注分類、業態発注分類、オーダーブック未登録食材、オーダーブック登録済み食材
        rSql = rSql & afGetSelectSqlHacchuBunruiHacchu_NoSelect(vobjMHacchuControl)
        rSql = rSql & " UNION ALL "
        rSql = rSql & afGetSelectSqlHacchuBunruiHacchu_Tenpo_HB(rParameterList, vlngLogonKigyoCd, vlngTenpoCD, vlngBumonCD, vlngShiiresakiKubun, vlngShiiresakiCD, vlngOutputType, vobjMHacchuControl)
        rSql = rSql & " UNION ALL "
        rSql = rSql & afGetSelectSqlHacchuBunruiHacchu_Gyotai_HB(rParameterList, vlngLogonKigyoCd, vlngTenpoCD, vlngBumonCD, vlngShiiresakiKubun, vlngShiiresakiCD, vlngOutputType, vobjMHacchuControl)
        rSql = rSql & " UNION ALL "
        rSql = rSql & afGetSelectSqlHacchuBunruiHacchu_Unregistered(vobjMHacchuControl)
        rSql = rSql & " UNION ALL "
        rSql = rSql & afGetSelectSqlHacchuBunruiHacchu_Registered(vobjMHacchuControl)
    End Select
    rSql = rSql & " ORDER BY 表示順用"
    
End Sub

'************************************************************************
'*  関数名      : afGetSelectSqlHacchuBunruiHacchu_NoSelect
'*  機能概要    : 『選択無し』のSELECT SQL生成
'*  引数        : ByVal vobjMHacchuControl：[M_発注ｺﾝﾄﾛｰﾙ]情報
'*  戻り値      : SELECT SQL
'*  備考        :
'*  更新履歴    : Rev 16.11.25 新規作成（[H_発注方法管理F]の参照を除去（必要な場合画面側で「(ID名)_InitValue」に指定）） by 吉村
'************************************************************************
Function afGetSelectSqlHacchuBunruiHacchu_NoSelect(ByVal vobjMHacchuControl)
    Dim xSql
    
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " '0'        AS VALUE用"
    xSql = xSql & ",'選択無し' AS TEXT用"
    xSql = xSql & ",0          AS 表示順用"
    If vobjMHacchuControl.Use_NoSelect <> 1 Then
        '発注基本設定の「発注分類リストに「選択なし」を表示する」が有効な場合に表示
        xSql = xSql & " WHERE 1 = 0"
    End If
    
    afGetSelectSqlHacchuBunruiHacchu_NoSelect = xSql
    
End Function

'************************************************************************
'*  関数名      : afGetSelectSqlHacchuBunruiHacchu_Tenpo_HB
'*  機能概要    : 『店舗発注分類』のSELECT SQL生成
'*  引数        : ByRef rParameterList     ：生成結果パラメーターリスト
'*              : ByVal vlngLogonKigyoCd   ：ログオン企業CD
'*              : ByVal vlngTenpoCD        ：店舗CD
'*              : ByVal vlngBumonCD        ：部門CD
'*              : ByVal vlngShiiresakiKubun：仕入先区分(1：仕入先、2：配送部門)
'*              : ByVal vlngShiiresakiCD   ：仕入先CD
'*              : ByVal vlngOutputType     ：出力区分
'*              : ByVal vobjMHacchuControl ：[M_発注ｺﾝﾄﾛｰﾙ]情報
'*  戻り値      : SELECT SQL
'*  備考        :
'*  更新履歴    : Rev 16.11.25 新規作成（[H_発注方法管理F]の参照を除去（必要な場合画面側で「(ID名)_InitValue」に指定）） by 吉村
'************************************************************************
Function afGetSelectSqlHacchuBunruiHacchu_Tenpo_HB(ByRef rParameterList, ByVal vlngLogonKigyoCd, ByVal vlngTenpoCD, _
                                                   ByVal vlngBumonCD, ByVal vlngShiiresakiKubun, ByVal vlngShiiresakiCD, _
                                                   ByVal vlngOutputType, ByVal vobjMHacchuControl)
    Dim xSql
    
    '例）VALUE用 ：0912345
    '    TEXT用  ：'○○発注分類'
    '    表示順用：1
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " '0'"
    xSql = xSql & " + CONVERT(VARCHAR, ISNULL(CASE WHEN [M_発注分類制御_店舗].[OB制御区分] = 2 THEN 9 ELSE [M_発注分類制御_店舗].[OB制御区分] END, 0))"
    xSql = xSql & " + RIGHT('0000' + CONVERT(VARCHAR, 発注分類マスタ.[発注分類CD]),5) AS VALUE用"
    xSql = xSql & ",発注分類マスタ.[発注分類名称] AS TEXT用"
    xSql = xSql & ",1 AS 表示順用"
    xSql = xSql & " FROM [M_発注分類] AS 発注分類マスタ WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_発注分類制御_店舗] WITH(NOLOCK)"
    xSql = xSql & " ON [M_発注分類制御_店舗].[企業CD] = 発注分類マスタ.[企業CD]"
    xSql = xSql & " AND [M_発注分類制御_店舗].[店舗CD] = 発注分類マスタ.[店舗CD]"
    xSql = xSql & " AND [M_発注分類制御_店舗].[発注分類CD] = 発注分類マスタ.[発注分類CD]"
    xSql = xSql & " WHERE 発注分類マスタ.[企業CD] = ?"
    Call rParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)  '企業CD
    If vlngTenpoCD > 0 Then
        xSql = xSql & " AND 発注分類マスタ.[店舗CD] = ?"
        Call rParameterList.AddNumeric(vlngTenpoCD, 4, 0)   '店舗CD
    End If
    xSql = xSql & " AND 発注分類マスタ.[使用開始日] <= CONVERT(VARCHAR, GETDATE(), 111)"
    xSql = xSql & " AND 発注分類マスタ.[使用終了日] >= CONVERT(VARCHAR, GETDATE(), 111)"
    xSql = xSql & " AND 発注分類マスタ.[使用区分] IN (0, 1)"
    If vlngOutputType = 1 And CStr(Session("Wk_ComType")) = CON_TENPO Then
        xSql = xSql & " AND ISNULL([M_発注分類制御_店舗].[OB制御区分], 0) = 0"
    End If
    
    If vobjMHacchuControl.ControlHB_Bumon = 1 And vlngBumonCD > 0 And vlngBumonCD < 10000 Then
        '「部門ごとの発注分類表示:あり」かつ部門CDの指定がある場合、『部門別表示制御』を加味する
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_部門発注分類選択] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_部門発注分類選択].[企業CD] = 発注分類マスタ.[企業CD]"
        xSql = xSql & " AND [M_部門発注分類選択].[店舗CD] = 発注分類マスタ.[店舗CD]"
        xSql = xSql & " AND [M_部門発注分類選択].[発注分類CD] = 発注分類マスタ.[発注分類CD]"
        xSql = xSql & " AND [M_部門発注分類選択].[業店判断ﾌﾗｸﾞ] = 1"
        xSql = xSql & " AND [M_部門発注分類選択].[部門CD] = ?"
        xSql = xSql & ")"
        Call rParameterList.AddNumeric(vlngBumonCD, 8, 0)       '部門CD
    End If
    If vobjMHacchuControl.ControlHB_Shiiresaki = 1 And vlngShiiresakiKubun = 1 And vlngShiiresakiCD > 0 Then
        '「仕入先ごとの発注分類表示:あり」かつ仕入先CDの指定がある場合、『仕入先別表示制御』を加味する
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_発注分類選択] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_発注分類選択].[企業CD] = 発注分類マスタ.[企業CD]"
        xSql = xSql & " AND [M_発注分類選択].[店舗CD] = 発注分類マスタ.[店舗CD]"
        xSql = xSql & " AND [M_発注分類選択].[発注分類CD] = 発注分類マスタ.[発注分類CD]"
        xSql = xSql & " AND [M_発注分類選択].[業店判断ﾌﾗｸﾞ] = 1"
        xSql = xSql & " AND [M_発注分類選択].[仕入先CD] = ?"
        xSql = xSql & ")"
        Call rParameterList.AddNumeric(vlngShiiresakiCD, 8, 0)  '仕入先CD
    End If
    
    afGetSelectSqlHacchuBunruiHacchu_Tenpo_HB = xSql
    
End Function

'************************************************************************
'*  関数名      : afGetSelectSqlHacchuBunruiHacchu_Gyotai_HB
'*  機能概要    : 『業態発注分類』のSELECT SQL生成
'*  引数        : ByRef rParameterList     ：生成結果パラメーターリスト
'*              : ByVal vlngLogonKigyoCd   ：ログオン企業CD
'*              : ByVal vlngTenpoCD        ：店舗CD
'*              : ByVal vlngBumonCD        ：部門CD
'*              : ByVal vlngShiiresakiKubun：仕入先区分(1：仕入先、2：配送部門)
'*              : ByVal vlngShiiresakiCD   ：仕入先CD
'*              : ByVal vlngOutputType     ：出力区分
'*              : ByVal vobjMHacchuControl ：[M_発注ｺﾝﾄﾛｰﾙ]情報
'*  戻り値      : SELECT SQL
'*  備考        :
'*  更新履歴    : Rev 16.11.25 新規作成（[H_発注方法管理F]の参照を除去（必要な場合画面側で「(ID名)_InitValue」に指定）） by 吉村
'************************************************************************
Function afGetSelectSqlHacchuBunruiHacchu_Gyotai_HB(ByRef rParameterList, ByVal vlngLogonKigyoCd, ByVal vlngTenpoCD, _
                                                    ByVal vlngBumonCD, ByVal vlngShiiresakiKubun, ByVal vlngShiiresakiCD, _
                                                    ByVal vlngOutputType, ByVal vobjMHacchuControl)
    Dim xSql
    
    '例）VALUE用 ：1912345
    '    TEXT用  ：'○○発注分類'
    '    表示順用：2
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " '19' + RIGHT('0000' + CONVERT(VARCHAR, 発注分類マスタ.[発注分類CD]),5) AS VALUE用"
    xSql = xSql & ",'(業態)' + 発注分類マスタ.[発注分類名称] AS TEXT用"
    xSql = xSql & ",2 AS 表示順用"
    xSql = xSql & " FROM [M_業態発注分類] AS 発注分類マスタ WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_店舗] WITH (NOLOCK)"
    xSql = xSql & " ON [M_店舗].[企業CD] = 発注分類マスタ.[企業CD]"
    xSql = xSql & " AND [M_店舗].[業態CD] = 発注分類マスタ.[業態CD]"
    xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
    Call rParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)  '企業CD
    If vlngTenpoCD > 0 Then
        xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
        Call rParameterList.AddNumeric(vlngTenpoCD, 4, 0)   '店舗CD
    End If
    xSql = xSql & " AND 発注分類マスタ.[使用開始日] <= CONVERT(VARCHAR, GETDATE(), 111)"
    xSql = xSql & " AND 発注分類マスタ.[使用終了日] >= CONVERT(VARCHAR, GETDATE(), 111)"
    xSql = xSql & " AND 発注分類マスタ.[使用区分] IN (0, 1)"
    
    If vobjMHacchuControl.ControlHB_Bumon = 1 And vlngBumonCD > 0 And vlngBumonCD < 10000 Then
        '「部門ごとの発注分類表示:あり」かつ部門CDの指定がある場合、『部門別表示制御』を加味する
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_部門発注分類選択] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_部門発注分類選択].[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & " AND [M_部門発注分類選択].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & " AND [M_部門発注分類選択].[発注分類CD] = 発注分類マスタ.[発注分類CD]"
        xSql = xSql & " AND [M_部門発注分類選択].[業店判断ﾌﾗｸﾞ] = 0"
        xSql = xSql & " AND [M_部門発注分類選択].[部門CD] = ?"
        xSql = xSql & ")"
        Call rParameterList.AddNumeric(vlngBumonCD, 8, 0)       '部門CD
    End If
    If vobjMHacchuControl.ControlHB_Shiiresaki = 1 And vlngShiiresakiKubun = 1 And vlngShiiresakiCD > 0 Then
        '「仕入先ごとの発注分類表示:あり」かつ仕入先CDの指定がある場合、『仕入先別表示制御』を加味する
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_発注分類選択] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_発注分類選択].[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & " AND [M_発注分類選択].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & " AND [M_発注分類選択].[発注分類CD] = 発注分類マスタ.[発注分類CD]"
        xSql = xSql & " AND [M_発注分類選択].[業店判断ﾌﾗｸﾞ] = 0"
        xSql = xSql & " AND [M_発注分類選択].[仕入先CD] = ?"
        xSql = xSql & ")"
        Call rParameterList.AddNumeric(vlngShiiresakiCD, 8, 0)  '仕入先CD
    End If
    
    afGetSelectSqlHacchuBunruiHacchu_Gyotai_HB = xSql
    
End Function

'************************************************************************
'*  関数名      : afGetSelectSqlHacchuBunruiHacchu_Unregistered
'*  機能概要    : 『オーダーブック未登録食材』のSELECT SQL生成
'*  引数        : ByVal vobjMHacchuControl：[M_発注ｺﾝﾄﾛｰﾙ]情報
'*  戻り値      : SELECT SQL
'*  備考        :
'*  更新履歴    : Rev 16.11.25 新規作成（[H_発注方法管理F]の参照を除去（必要な場合画面側で「(ID名)_InitValue」に指定）） by 吉村
'************************************************************************
Function afGetSelectSqlHacchuBunruiHacchu_Unregistered(ByVal vobjMHacchuControl)
    Dim xSql
    
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " '0999998'                  AS VALUE用"
    xSql = xSql & ",'オーダーブック未登録食材' AS TEXT用"
    xSql = xSql & ",3                          AS 表示順用"
    If vobjMHacchuControl.Use_Unregistered <> 1 Then
        '発注基本設定の「発注分類リストに「オーダーブック未登録食材」を表示する」が有効な場合に表示
        xSql = xSql & " WHERE 1 = 0"
    End If
    
    afGetSelectSqlHacchuBunruiHacchu_Unregistered = xSql
    
End Function

'************************************************************************
'*  関数名      : afGetSelectSqlHacchuBunruiHacchu_Registered
'*  機能概要    : 『オーダーブック登録済み食材』のSELECT SQL生成
'*  引数        : ByVal vobjMHacchuControl：[M_発注ｺﾝﾄﾛｰﾙ]情報
'*  戻り値      : SELECT SQL
'*  備考        :
'*  更新履歴    : Rev 16.11.25 新規作成（[H_発注方法管理F]の参照を除去（必要な場合画面側で「(ID名)_InitValue」に指定）） by 吉村
'************************************************************************
Function afGetSelectSqlHacchuBunruiHacchu_Registered(ByVal vobjMHacchuControl)
    Dim xSql
    
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " '0999999'                    AS VALUE用"
    xSql = xSql & ",'オーダーブック登録済み食材' AS TEXT用"
    xSql = xSql & ",4                            AS 表示順用"
    If vobjMHacchuControl.Use_Registered <> 1 Then
        '発注基本設定の「発注分類リストに「オーダーブック登録済み全食材」を表示する」が有効な場合に表示
        xSql = xSql & " WHERE 1 = 0"
    End If
    
    afGetSelectSqlHacchuBunruiHacchu_Registered = xSql
    
End Function


'************************************************************************
'*  関数名      : cfGetSelectDefaultValue_HacchuBunruiHacchu_Shiiresaki
'*  機能概要    : 仕入先別設定の規定値の取得
'*  引数        : ByVal vlngLogonKigyoCd   ：ログオン企業CD
'*              : ByVal vlngTenpoCD        ：店舗CD
'*              : ByVal vlngShiiresakiKubun：仕入先区分(1：仕入先、2：配送部門)
'*              : ByVal vlngShiiresakiCD   ：仕入先CD
'*              : ByVal vobjMHacchuControl ：[M_発注ｺﾝﾄﾛｰﾙ]情報
'*  戻り値      : 発注分類既定値（※異常時は""）
'*  備考        : 事前にDB接続を行うこと
'*              : 旧cfGetSelectDefaultValue_HacchuBunruiHacchuを分割
'*  更新履歴    : Rev 16.12.14 新規作成（「(ID名)_InitValue_Second」を追加） by 吉村
'************************************************************************
Function cfGetSelectDefaultValue_HacchuBunruiHacchu_Shiiresaki(ByVal vlngLogonKigyoCd, ByVal vlngTenpoCD, ByVal vlngShiiresakiKubun, ByVal vlngShiiresakiCD, ByVal vobjMHacchuControl)
    Dim xSql
    Dim xParameterList
    Dim xResultCd
    Dim xDefaultValue
    
    cfGetSelectDefaultValue_HacchuBunruiHacchu_Shiiresaki = ""
    
    If vobjMHacchuControl.ControlHB_Shiiresaki = 1 And vlngShiiresakiKubun = 1 And vlngShiiresakiCD > 0 Then
        '仕入先別設定の規定値を取得可能
    Else
        '取得不可
        Exit Function
    End If
    
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " CASE 発注分類選択.[業店判断ﾌﾗｸﾞ]"
    xSql = xSql & " WHEN 1"
    xSql = xSql & " THEN '0'"
    xSql = xSql & " + CONVERT(VARCHAR, ISNULL(CASE WHEN [M_発注分類制御_店舗].[OB制御区分] = 2 THEN 9 ELSE [M_発注分類制御_店舗].[OB制御区分] END, 0))"
    xSql = xSql & " + RIGHT('0000' + CONVERT(VARCHAR, 発注分類選択.[発注分類CD]),5)"
    xSql = xSql & " WHEN 0"
    xSql = xSql & " THEN '19' + RIGHT('0000' + CONVERT(VARCHAR, 発注分類選択.[発注分類CD]),5)"
    xSql = xSql & " ELSE ''"
    xSql = xSql & " END AS 既定値"
    xSql = xSql & " FROM [M_発注分類選択] AS 発注分類選択 WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_発注分類制御_店舗] WITH(NOLOCK)"
    xSql = xSql & " ON [M_発注分類制御_店舗].[企業CD] = 発注分類選択.[企業CD]"
    xSql = xSql & " AND [M_発注分類制御_店舗].[店舗CD] = 発注分類選択.[店舗CD]"
    xSql = xSql & " AND [M_発注分類制御_店舗].[発注分類CD] = 発注分類選択.[発注分類CD]"
    xSql = xSql & " WHERE 発注分類選択.[企業CD] = ?"
    xSql = xSql & " AND 発注分類選択.[店舗CD] = ?"
    xSql = xSql & " AND 発注分類選択.[仕入先CD] = ?"
    xSql = xSql & " AND 発注分類選択.[規定値ﾌﾗｸﾞ] = 1"
    Call xParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)  '企業CD
    Call xParameterList.AddNumeric(vlngTenpoCD, 4, 0)       '店舗CD
    Call xParameterList.AddNumeric(vlngShiiresakiCD, 8, 0)  '仕入先CD
    
    xResultCd = cfSelectFirstData_CPT(xSql, xParameterList, xDefaultValue, "cfGetSelectDefaultValue_HacchuBunruiHacchu_Shiiresaki(HacchuBunruiHacchu.asp)", "selectbox_param", agblnDebugMode)
    Select Case xResultCd
    Case SQL_SUCCESS
        cfGetSelectDefaultValue_HacchuBunruiHacchu_Shiiresaki = CStr(xDefaultValue)
    Case Else
        'SQL_NG,SQL_DATA_NONE
    End Select
    Set xParameterList = Nothing
    
End Function


'************************************************************************
'*  関数名      : cfGetSelectDefaultValue_HacchuBunruiHacchu_Bumon
'*  機能概要    : 部門別設定の規定値の取得
'*  引数        : ByVal vlngLogonKigyoCd   ：ログオン企業CD
'*              : ByVal vlngTenpoCD        ：店舗CD
'*              : ByVal vlngBumonCD        ：部門CD
'*              : ByVal vobjMHacchuControl ：[M_発注ｺﾝﾄﾛｰﾙ]情報
'*  戻り値      : 発注分類既定値（※異常時は""）
'*  備考        : 事前にDB接続を行うこと
'*              : 旧cfGetSelectDefaultValue_HacchuBunruiHacchuを分割
'*  更新履歴    : Rev 16.12.14 新規作成（「(ID名)_InitValue_Second」を追加） by 吉村
'************************************************************************
Function cfGetSelectDefaultValue_HacchuBunruiHacchu_Bumon(ByVal vlngLogonKigyoCd, ByVal vlngTenpoCD, ByVal vlngBumonCD, ByVal vobjMHacchuControl)
    Dim xSql
    Dim xParameterList
    Dim xResultCd
    Dim xDefaultValue
    
    cfGetSelectDefaultValue_HacchuBunruiHacchu_Bumon = ""
    
    If vobjMHacchuControl.ControlHB_Bumon = 1 And vlngBumonCD > 0 And vlngBumonCD < 10000 Then
        '部門別設定の規定値を取得可能
    Else
        '取得不可
        Exit Function
    End If
    
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " CASE 発注分類選択.[業店判断ﾌﾗｸﾞ]"
    xSql = xSql & " WHEN 1"
    xSql = xSql & " THEN '0'"
    xSql = xSql & " + CONVERT(VARCHAR, ISNULL(CASE WHEN [M_発注分類制御_店舗].[OB制御区分] = 2 THEN 9 ELSE [M_発注分類制御_店舗].[OB制御区分] END, 0))"
    xSql = xSql & " + RIGHT('0000' + CONVERT(VARCHAR, 発注分類選択.[発注分類CD]),5)"
    xSql = xSql & " WHEN 0"
    xSql = xSql & " THEN '19' + RIGHT('0000' + CONVERT(VARCHAR, 発注分類選択.[発注分類CD]),5)"
    xSql = xSql & " ELSE ''"
    xSql = xSql & " END AS 既定値"
    xSql = xSql & " FROM [M_部門発注分類選択] AS 発注分類選択 WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_発注分類制御_店舗] WITH(NOLOCK)"
    xSql = xSql & " ON [M_発注分類制御_店舗].[企業CD] = 発注分類選択.[企業CD]"
    xSql = xSql & " AND [M_発注分類制御_店舗].[店舗CD] = 発注分類選択.[店舗CD]"
    xSql = xSql & " AND [M_発注分類制御_店舗].[発注分類CD] = 発注分類選択.[発注分類CD]"
    xSql = xSql & " WHERE 発注分類選択.[企業CD] = ?"
    xSql = xSql & " AND 発注分類選択.[店舗CD] = ?"
    xSql = xSql & " AND 発注分類選択.[部門CD] = ?"
    xSql = xSql & " AND 発注分類選択.[規定値ﾌﾗｸﾞ] = 1"
    Call xParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)  '企業CD
    Call xParameterList.AddNumeric(vlngTenpoCD, 4, 0)       '店舗CD
    Call xParameterList.AddNumeric(vlngBumonCD, 8, 0)       '部門CD
    
    xResultCd = cfSelectFirstData_CPT(xSql, xParameterList, xDefaultValue, "cfGetSelectDefaultValue_HacchuBunruiHacchu_Bumon(HacchuBunruiHacchu.asp)", "selectbox_param", agblnDebugMode)
    Select Case xResultCd
    Case SQL_SUCCESS
        cfGetSelectDefaultValue_HacchuBunruiHacchu_Bumon = CStr(xDefaultValue)
    Case Else
        'SQL_NG,SQL_DATA_NONE
    End Select
    Set xParameterList = Nothing
    
End Function


'************************************************************************
'*  関数名      : cfContainDefaultValue_HacchuBunruiHacchu
'*  機能概要    : 指定したvDefaultValueがvDataListTblに含まれるかどうか検査する
'*  引数        : ByVal vDataListCnt  ：リスト件数
'*              : ByVal vDataListTbl()：リスト
'*              : ByVal vDefaultValue ：検査するデフォルト値
'*  戻り値      : True:含まれる、False:含まれない
'*  備考        : 
'*  更新履歴    : Rev 16.11.25 新規作成（[H_発注方法管理F]の参照を除去（必要な場合画面側で「(ID名)_InitValue」に指定）） by 吉村
'************************************************************************
Function cfContainDefaultValue_HacchuBunruiHacchu(ByVal vDataListCnt, ByVal vDataListTbl(), ByVal vDefaultValue)
    Dim xIdx
    
    cfContainDefaultValue_HacchuBunruiHacchu = False
    
    For xIdx = 0 To vDataListCnt - 1
        If CStr(vDataListTbl(0,xIdx)) = vDefaultValue Then
            cfContainDefaultValue_HacchuBunruiHacchu = True
            Exit For
        End If
    Next
    
End Function
%>
