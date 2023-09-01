<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : maisai_vbs.asp
'*  機能概要    : 
'*  備考        : 更新履歴コメント部追記（Rev 23.8.18）
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************

'■変数宣言
'エラーコード
Dim apintDefault_ErrCd
    apintDefault_ErrCd = 0

'セレクトボックス要素用配列
Dim aparrMeisai_KigyoList()     '企業リスト配列
Dim apintMeisai_KigyoListCnt    '企業リスト配列件数
    
Dim aplngTenpoCd                '店舗ｺｰﾄﾞ
Dim apintTenpoKbn               '店舗区分(0:店舗ログイン,1:本部ログイン)

Dim apblnBumonFlg               '部門存在フラグ
Dim apblnChubunruiFlg           '中分類存在フラグ
Dim apblnHaikiLossMngFlg        '廃棄ロス管理フラグ
Dim apblnTheoreticalValueFlg    '棚卸理論値使用企業フラグ

Dim apblnSelectedKigyo_BumonFlg               '選択企業_部門存在フラグ(ｼﾞｰ、ｻﾞ-ログイン時のみ使用)
Dim apblnSelectedKigyo_ChubunruiFlg           '選択企業_中分類存在フラグ(ｼﾞｰ、ｻﾞ-ログイン時のみ使用)
Dim apblnSelectedKigyo_HaikiLossFlg           '選択企業_廃棄ロス管理フラグ(ｼﾞｰ、ｻﾞ-ログイン時のみ使用)
Dim apblnSelectedKigyo_TheoreticalValueFlg    '選択企業_棚卸理論値使用企業フラグ(ｼﾞｰ、ｻﾞ-ログイン時のみ使用)

Dim apintTenpoIndex             '店舗CDの表示順(店舗ログイン時のみ使用)

Dim apstrKitenDay               '基点日
Dim apstrGetudo                 '月度
Dim apstrEndDay                 '月度終了日

Dim apintKessanDay              '決算日
Dim apintGetudoFlg              '月度フラグ

Dim apdatePrevTanaoroshiDate    '前回棚卸日
Dim apdateThisTanaoroshiDate    '今回棚卸日
Dim apstrTaishoMonth            '対象月度

Dim apstrZaikoShimeYM           '在庫締め年月
Dim apstrZaikoShimeYM_third     '在庫締め年月の三か月後
Dim apstrZaikoShimeYM_third_F   '在庫締め年月の三か月後の月度開始日
Dim apstrZaikoShimeYM_Next      '在庫締め年月の翌月
Dim apstrZaikoShimeYM_CheckMsg  '在庫締年月の翌々月(入力チェックのメッセージに使用)

'ajax処理用
Dim apRequestDataMap


Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai() 
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    
    '--------------------------------------------------
    '初期処理
    '--------------------------------------------------
    aplngTenpoCd = Session("wk_BrcCD")
    
    If Trim(Session("Wk_ComType")) = CON_TENPO Then
        '店舗
        apintTenpoKbn = 0
        '店舗CDの表示順を取得
        apintTenpoIndex = cfGetLogonTenpoIndex(apintFcMode, aplngLogonKigyoCd, aplngTenpoCd, apstrLogonUserId, False)
    Else
        '本部
        apintTenpoKbn = 1
    End If
    
    '検索条件の日付ﾃﾞｰﾀ取得
    if Not (afGetHiduke) then
        '「企業マスタより決算月・決算日を取得できませんでした」
        apintDefault_ErrCd = P_CON_ERROR_CODE_KESSAN_FAILED
        Exit Sub
    end if
    
    '店舗一覧をワークに登録
    If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
        apintDefault_ErrCd = P_CON_ERROR_CODE_TENPO_NONE
        Exit Sub
    End If

    '--------------------------------------------------
    'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
    '--------------------------------------------------
    '企業
    If Not cfIsExistKigyoList_Param_2(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, P_CON_TENPO_ALL, apstrKitenDay, G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_MIGRATION, apblnConst_DebugMode) Then
        '企業リストが存在しません"
        apintDefault_ErrCd = P_CON_ERROR_CODE_KIGYO_NONE
        Exit Sub
    End If
    
    '店舗
    If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, P_CON_TENPO_ALL, apstrKitenDay, apblnConst_DebugMode) Then
        '店舗リストが存在しません
        apintDefault_ErrCd = P_CON_ERROR_CODE_TENPO_NONE
        Exit Sub
    End If
    
    
    '仕入先
    If Not cfIsExistShiiresakiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, P_CON_TENPO_ALL, apstrKitenDay, apblnConst_DebugMode) Then
        '仕入先リストが存在しません
        apintDefault_ErrCd = P_CON_ERROR_CODE_SHIIRE_NONE
        Exit Sub
    End If

    
    '大分類
    If Not cfIsExistShokuzaiDaiBunruiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, P_CON_TENPO_ALL, apstrKitenDay, apblnConst_DebugMode) Then
        '大分類リストが存在しません
        apintDefault_ErrCd = P_CON_ERROR_CODE_DAIBUNRUI_NONE
        Exit Sub
    End If
    
    '部門
    If Not cfIsExistBumonList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, P_CON_TENPO_ALL, apstrKitenDay, apblnConst_DebugMode) Then
        'データなし
        apblnBumonFlg = False
        apblnSelectedKigyo_BumonFlg = False
    Else
        'データあり
        apblnBumonFlg = True
        '※本部、店舗、SVRログイン時の値でセット
        '（ｼﾞｰ、ｻﾞｰログイン時の正確な値は初期表示の企業セレクトchangeイベントで取得する）
        apblnSelectedKigyo_BumonFlg = True
        
    End if
    
    '中分類
    If Not cfIsExistShokuzaiChuBunruiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, P_CON_TENPO_ALL, apstrKitenDay, apblnConst_DebugMode) Then
        'データなし
        apblnChubunruiFlg = False
        apblnSelectedKigyo_ChubunruiFlg = False
    Else
        'データあり
        apblnChubunruiFlg = True
        '※本部、店舗、SVRログイン時の値でセット
        '（ｼﾞｰ、ｻﾞｰログイン時の正確な値は初期表示の企業セレクトchangeイベントで取得する）
        apblnSelectedKigyo_ChubunruiFlg = True
        
    End if
    
    '--------------------------------------------------
    '廃棄ロス管理フラグ等の取得
    '--------------------------------------------------
    Call afGetShowHaikiJyokenFlg(P_CON_CALL_KUBUN_DEFAULT _
                                ,aplngLogonKigyoCd _
                                ,apblnHaikiLossMngFlg _
                                ,apblnSelectedKigyo_HaikiLossFlg _
                                ,apblnTheoreticalValueFlg _
                                ,apblnSelectedKigyo_TheoreticalValueFlg)
    
    
End Sub


function afGetHiduke()
'************************************************************************
'*  関数名      : function afGetHiduke() 
'*  機能概要    : 決算日取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
Dim xSql           'SQL文字列
Dim xstrSysDate    'ｼｽﾃﾑ日付

Dim xParameterList
Dim xTempCnt
Dim xTempTbl()
    
    
    afGetHiduke = false
    
    'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    xstrSysDate = Left(cfSetDatetime(), 10)
    
    
    Set xParameterList = New ParameterList
    
    'SQL文
    xSql = "SELECT"
    xSql = xSql & " [M_企業].[決算日]"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_企業]"
    xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetHiduke(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
    Case SQL_DATA_NONE
    Case Else
        'SQL_SUCCESS
        apintKessanDay = CInt(xTempTbl(0,0))
        apintGetudoFlg = CInt(xTempTbl(1,0))
        
        '当月度を検索
        call csGetGetudo(xstrSysDate, apintKessanDay, apintGetudoFlg, apstrGetudo)    '月度取得
        call csGetGetudoDate(apstrGetudo, apintKessanDay, apintGetudoFlg, apstrKitenDay, apstrEndDay) '月度開始日・月度終了日取得
        
        
        
        '前回棚卸日・今回棚卸日の初期値を取得
        Call asGetInitialTanaoroshiDate(apstrKitenDay, apdatePrevTanaoroshiDate, apdateThisTanaoroshiDate, apstrTaishoMonth)
        afGetHiduke = True
    End Select
    
    
    Set xParameterList = Nothing
    
End function


Function afGetShowHaikiJyokenFlg(ByVal vintCallKubun _
                                ,ByVal vlngKigyoCd _
                                ,ByRef rblnHaikiLossMngFlg _
                                ,Byref rblnKigyo_HaikiLossMngFlg _
                                ,Byref rblnTheoreticalValueFlg _
                                ,ByRef rblnKigyo_TheoreticalValueFlg)
'************************************************************************
'*  関数名      : Function afGetShowHaikiJyokenFlg
'*  機能概要    : 廃棄ロス管理フラグを取得
'*  引数        : ByVal vintCallKubun                   : 呼び出し元区分(IN)(0:初期表示時 1:企業セレクト変更時)※本部、店舗、SVRログイン時は0のみ
'*              : ByVal vlngKigyoCd                     : 企業CD(IN)
'*              : ByRef rblnHaikiLossMngFlg             : 廃棄ロス管理フラグ(OUT)
'*              : ByRef rblnKigyo_HaikiLossMngFlg       : 選択企業_廃棄ロス管理フラグ(OUT)※ｼﾞｰ、ｻﾞｰログイン時のみ使用
'*              : ByRef rblnTheoreticalValueFlg         : 棚卸理論値使用企業フラグ(OUT)
'*              : ByRef rblnKigyo_TheoreticalValueFlg   : 選択企業_棚卸理論値使用企業フラグ(OUT)※ｼﾞｰ、ｻﾞｰログイン時のみ使用
'*  戻り値      : True:正常時、False:異常時
'*  備考        : [M_在庫ｺﾝﾄﾛｰﾙ]を取得できなければエラーとする
'*              : ｼﾞｰ、ｻﾞｰログイン時は企業セレクト変更時に選択した企業の情報を取得する
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xTemp()
    Dim xCnt
    Dim xTempDate
    
    afGetShowHaikiJyokenFlg = False
    
    '戻り値の初期値セット
    rblnHaikiLossMngFlg             = False
    rblnKigyo_HaikiLossMngFlg       = False
    rblnTheoreticalValueFlg         = False
    rblnKigyo_TheoreticalValueFlg   = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = "SELECT"
    xSql = xSql & "  [企業CD]"
    xSql = xSql & " ,[廃棄ロス管理フラグ]"
    xSql = xSql & " ,[締年月]"
    xSql = xSql & " ,[棚卸理論値使用区分]"
    xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER And vintCallKubun = P_CON_CALL_KUBUN_DEFAULT Then
        'ｼﾞｰ、ｻﾞｰログインの初期表示時は選択可能な企業分確認する
        xSql = xSql & " WHERE EXISTS ("
        xSql = xSql & "SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, P_CON_TENPO_ALL, apstrKitenDay, "0", "0", xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD]"
        xSql = xSql & ")"
    Else
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)    '企業CD:Numeric(8, 0)
    End If
    xSql = xSql & " AND [ﾃﾞｰﾀ移行済ﾌﾗｸﾞ] = 1"
    
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xCnt,xTemp, "afGetShowHaikiJyokenFlg(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintDefault_ErrCd = P_CON_ERROR_CODE_ELSE
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        '在庫基本マスタが登録されていません
        apintDefault_ErrCd = P_CON_ERROR_CODE_ZAIKOKIHON_NONE
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
    End Select
    
    For xIdx = 0 To UBound(xTemp,2)
        If cfTryCLng(xTemp(0, xIdx),0) = vlngKigyoCd Then
            '選択企業分の情報をセット
            If cfTryCStr(xTemp(2,xIdx)) = "" Then
                '締年月が取得できなければエラー(在庫基本マスタが登録されていません)
                apintDefault_ErrCd = P_CON_ERROR_CODE_ZAIKOKIHON_NONE
                Set xParameterList = Nothing
                Exit Function
            End If
            
            '--廃棄ロス管理フラグ
            If (cfTryCInt(xTemp(1,xIdx), 0) = 1) Then
                rblnHaikiLossMngFlg = True
                rblnKigyo_HaikiLossMngFlg = True
            End If
            '--締年月
            apstrZaikoShimeYM = left(xTemp(2,xIdx),4) & "年" & cint(right(xTemp(2,xIdx),2)) & "月"
            apstrZaikoShimeYM_third = Left(cfFormatDateYMD(DateAdd("m", 3, xTemp(2,xIdx) & "/01")), 7)
            apstrZaikoShimeYM_CheckMsg = cfFormatDateYMD(DateAdd("m", 2, xTemp(2,xIdx) & "/01"))
            apstrZaikoShimeYM_CheckMsg = cfYear(apstrZaikoShimeYM_CheckMsg) & "年" & cfMonth(apstrZaikoShimeYM_CheckMsg) & "月"
            apstrZaikoShimeYM_Next = cfFormatDateYMD(DateAdd("m", 1, xTemp(2,xIdx) & "/01"))
            apstrZaikoShimeYM_Next = cfYear(apstrZaikoShimeYM_Next) & "年" & cfMonth(apstrZaikoShimeYM_Next) & "月"
            call csGetGetudoDate(apstrZaikoShimeYM_third, apintKessanDay, apintGetudoFlg, apstrZaikoShimeYM_third_F, xTempDate) '月度開始日・月度終了日取得
            '--棚卸理論値使用区分
            If (cfTryCInt(xTemp(3,xIdx), 0) = 1) Then
                rblnTheoreticalValueFlg = True
                rblnKigyo_TheoreticalValueFlg = True
            End If
        Else
            'その他企業の情報をチェック(ｼﾞｰ、ｻﾞｰログイン時用)
            '--廃棄ロス管理フラグ
            If (cfTryCInt(xTemp(1,xIdx), 0) = 1) Then
                rblnHaikiLossMngFlg = True
            End If
            '--棚卸理論値使用区分
            If (cfTryCInt(xTemp(3,xIdx), 0) = 1) Then
                rblnTheoreticalValueFlg = True
            End If
            
        End If
    Next

    afGetShowHaikiJyokenFlg = True
    
    
    Set xParameterList = Nothing
    
End Function

Function afIsExistBumon_SelectedKigyo(ByVal vlngKigyoCd ,ByRef rblnKigyo_BumonFlg)
'************************************************************************
'*  関数名      : Function afIsExistBumon_SelectedKigyo
'*  機能概要    : 選択企業に[M_部門]が存在するかチェック
'*  引数        : ByVal vlngKigyoCd          : 企業CD(IN)
'*              : ByRef rblnKigyo_BumonFlg   : 選択企業_部門存在フラグ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ｼﾞｰ、ｻﾞｰログイン時のみ使用
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afIsExistBumon_SelectedKigyo = False
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " SELECT 1 WHERE EXISTS (SELECT * FROM [M_部門] WITH(NOLOCK) WHERE [企業CD] = ?)"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    
    Select Case cfIsExistData_Param(xSql, xParameterList, "afIsExistBumon_SelectedKigyo(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
    Case SQL_DATA_NONE
        rblnKigyo_BumonFlg = False
        afIsExistBumon_SelectedKigyo = True    
    Case SQL_SUCCESS
        rblnKigyo_BumonFlg = True
        afIsExistBumon_SelectedKigyo = True
    End Select
    
    Set xParameterList = Nothing

End Function

Function afIsExistChubunrui_SelectedKigyo(ByVal vlngKigyoCd ,ByRef rblnKigyo_ChubunruiFlg)
'************************************************************************
'*  関数名      : Function afIsExistChubunrui_SelectedKigyo
'*  機能概要    : 選択企業に[M_中分類]が存在するかチェック
'*  引数        : ByVal vlngKigyoCd             : 企業CD(IN)
'*              : ByRef rblnKigyo_ChubunruiFlg  : 選択企業_中分類存在フラグ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ｼﾞｰ、ｻﾞｰログイン時のみ使用
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afIsExistChubunrui_SelectedKigyo = False
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " SELECT 1 WHERE EXISTS (SELECT * FROM [M_中分類] WITH(NOLOCK) WHERE [企業CD] = ?)"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    
    Select Case cfIsExistData_Param(xSql, xParameterList, "afIsExistChubunrui_SelectedKigyo(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
    Case SQL_DATA_NONE
        rblnKigyo_ChubunruiFlg = False
        afIsExistChubunrui_SelectedKigyo = True    
    Case SQL_SUCCESS
        rblnKigyo_ChubunruiFlg = True
        afIsExistChubunrui_SelectedKigyo = True
    End Select
    
    Set xParameterList = Nothing

End Function

Sub asGetInitialTanaoroshiDate(ByVal vstrKitenday, ByRef rstrPrevDate, ByRef rstrThisDate, ByRef rstrPrevMonth)
'************************************************************************
'*  関数名      : Function asGetInitialTanaoroshiDate()
'*  機能概要    : 棚卸日の初期値を取得する
'*  引数        : ByVal vstrKitenday: 基点日
'*              : ByRef rstrPrevDate: 前回棚卸日
'*              : ByRef rstrThisDate: 今回棚卸日
'*              : ByRef rstrPrevMonth: 前月度
'*  備考        : 今回棚卸日は前月度末、前回棚卸日は前々月度末を初期値とする
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    Dim xTempKitenDay     '前月度開始日
    Dim xTempEndDay       '前月度終了日
    
    '今回棚卸日の取得（前月度末）
    rstrThisDate = cfFormatDateYMD(DateAdd("d",-1,vstrKitenday))
    
    '前月度開始日の取得
    Call csGetGetudo(rstrThisDate, apintKessanDay, apintGetudoFlg, rstrPrevMonth)
    Call csGetGetudoDate(rstrPrevMonth, apintKessanDay, apintGetudoFlg, xTempKitenDay, xTempEndDay)
    
    '前回棚卸日の取得（前々月度末）
    rstrPrevDate = cfFormatDateYMD(DateAdd("d",-1,xTempKitenDay))

End Sub
%>
