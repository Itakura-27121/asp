<!-- function_tourokucopy_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : function_tourokucopy_vbs.asp
'*  機能概要    : 複写登録で使用する関数
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************

Function afCheck_TempSaveData_CopyTouroku(ByVal vTable, ByRef rFlg, ByVal vTime)
'************************************************************************
'*  関数名      : Function afCheck_TempSaveData_CopyTouroku()
'*  機能概要    : 設定レイヤー・一時保存テーブルの存在チェック
'*  引数        : ByVal vTable （IN）  検索対象テーブルの指定  
'*  　　        : ByRef rFlg （OUT）  0:データ無し    1:データ有り
'*  　　        : ByVal vTime （IN）  WK作成時刻
'*  戻り値　　	: 無し
'*  備考        : 表示するしないに関わらず一時保存のデータがあるかどうかを判断する
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'*              : Rev 14.6.6 WM_部門発注分類選択_一時保存の追加 by 原田
'************************************************************************
    Dim xTable
    
    Dim xSql
    Dim xParameterList
    
    afCheck_TempSaveData_CopyTouroku = False
    
    Select Case vTable
    Case P_CON_SETTEI_LAYER_DISP_SHIIRE
        xTable = "WM_発注分類選択_一時保存"
    Case P_CON_SETTEI_LAYER_OBCTRL_SHIIRE
        xTable = "WM_発注分類制御_仕入先_一時保存"
    Case P_CON_SETTEI_LAYER_DISP_BUMON
        xTable = "WM_部門発注分類選択_一時保存"
    End Select
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & xTable & ".企業CD "
    xSql = xSql & " FROM "
    xSql = xSql & xTable
    xSql = xSql & " WHERE "
    xSql = xSql & xTable & ".SESSIONID = ? "
        Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
    xSql = xSql & " AND "
    xSql = xSql & xTable & ".作成日時 = ? "
        Call xParameterList.AddVarchar(vTime,19)	    '作成日時…Varchar(19) 
    xSql = xSql & " AND "
    xSql = xSql & xTable & ".企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
    
    Select Case cfIsExistData_Param( xSql, xParameterList, "afCheck_TempSaveData_CopyTouroku(touroku_copy_vbs.asp)", apstrLogName, apblnConst_DebugMode) 
    Case SQL_NG
        Exit Function
    Case SQL_DATA_NONE
        rFlg = 0
    Case SQL_SUCCESS
        rFlg = 1
    End Select
    
    
    Set xParameterList = Nothing
    afCheck_TempSaveData_CopyTouroku = True

End Function

Function afCreateSubQuery_HacchuBunruiSelect(ByVal vTempSaveFlg, ByVal vintTourokuMode, ByVal vintHacchuBunruiTanni, ByVal vintKeyCd, ByVal vintHacchuBunruiCd, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSubQuery_HacchuBunruiSelect()
'*  機能概要    : M_発注分類選択のサブクエリを生成
'*  引数        : ByVal vTempSaveFlg          : 一時保存データの有無 (IN)
'*              : ByVal vintTourokuMode       : 登録モード(IN)（Wk_選択店舗のjoinの判断用）
'*              : ByVal vintHacchuBunruiTanni : 発注分類設定単位(IN)
'*              : ByVal vintKeyCd             : 店舗CD or 業態CD(IN)
'*              : ByVal vintHacchuBunruiCd    : 発注分類CD(IN)
'*              : ByRef rParameterList        : ﾊﾟﾗｰﾒｰﾀリスト(OUT)
'*  戻り値　　	: SQL文
'*  備考        : OBメンテナンス権限仕入先設定レイヤー検索時の絞り込みに使用
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xIdx
    Dim xVal
    
    
    xSql = " SELECT "
    If vTempSaveFlg = P_CON_WK_DATA_EXIST Then
        xSql = xSql & " WM_発注分類選択_一時保存.企業CD "
        xSql = xSql & " , WM_発注分類選択_一時保存.仕入先CD  "
        xSql = xSql & " FROM "
        xSql = xSql & "   WM_発注分類選択_一時保存  "
        xSql = xSql & " WHERE "
        xSql = xSql & "   WM_発注分類選択_一時保存.SESSIONID = ? "
            Call rParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
        xSql = xSql & "   AND WM_発注分類選択_一時保存.作成日時 = ? "
            Call rParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19) 
        xSql = xSql & "   AND WM_発注分類選択_一時保存.表示ﾌﾗｸﾞ = 1  "
        
        xSql = xSql & " UNION (  "
        xSql = xSql & " SELECT "
    End If
    
    xSql = xSql & "   M_発注分類選択.企業CD "
    xSql = xSql & "   , M_発注分類選択.仕入先CD  "
    xSql = xSql & " FROM "
    xSql = xSql & "   M_発注分類選択  "
    If vintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xSql = xSql & " INNER JOIN M_店舗 "
        xSql = xSql & " ON M_発注分類選択.企業CD = M_店舗.企業CD "
        xSql = xSql & " AND M_発注分類選択.店舗CD = M_店舗.店舗CD "
        xSql = xSql & " AND M_店舗.業態CD = ? "
            Call rParameterList.AddNumeric(vintKeyCd,4,0)	    '業態CD…Numeric(4,0)
    ElseIf vintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI And apstrwkComType = CON_HONBU Then
        xSql = xSql & " INNER JOIN("
	    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", "0", vintKeyCd, rParameterList)
        xSql = xSql & " ) WK_選択店舗 "
        xSql = xSql & "ON "
        xSql = xSql & " M_発注分類選択.企業CD = WK_選択店舗.企業CD AND M_発注分類選択.店舗CD = WK_選択店舗.店舗CD "
    End If
    xSql = xSql & " WHERE "
    xSql = xSql & "   M_発注分類選択.企業CD = ? "
        Call rParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    If apstrwkComType = CON_TENPO Or (vintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN And vintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO) Then
        xSql = xSql & "   AND M_発注分類選択.店舗CD = ? "
            Call rParameterList.AddNumeric(vintKeyCd,4,0)	        '店舗CD…Numeric(4,0)
    End If
    xSql = xSql & "   AND M_発注分類選択.発注分類CD = ? "
        Call rParameterList.AddNumeric(vintHacchuBunruiCd,4,0)	    '発注分類CD…Numeric(4,0)
    xSql = xSql & "   AND M_発注分類選択.業店判断ﾌﾗｸﾞ = ? "
        Call rParameterList.AddNumeric(vintHacchuBunruiTanni,1,0)	'業店判断ﾌﾗｸﾞ…Numeric(1,0)
    If vTempSaveFlg = P_CON_WK_DATA_EXIST Then
        xSql = xSql & "   AND NOT EXISTS(  "
        xSql = xSql & "     SELECT "
        xSql = xSql & "       *  "
        xSql = xSql & "     FROM "
        xSql = xSql & "       WM_発注分類選択_一時保存  "
        xSql = xSql & "     WHERE "
        xSql = xSql & "       WM_発注分類選択_一時保存.SESSIONID = ? "
            Call rParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)    
        xSql = xSql & "       AND WM_発注分類選択_一時保存.作成日時 = ? "
            Call rParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19) 
        xSql = xSql & "       AND M_発注分類選択.企業CD = WM_発注分類選択_一時保存.企業CD  "
        xSql = xSql & "       AND M_発注分類選択.店舗CD = WM_発注分類選択_一時保存.店舗CD  "
        xSql = xSql & "       AND M_発注分類選択.仕入先CD = WM_発注分類選択_一時保存.仕入先CD  "
        xSql = xSql & "       AND M_発注分類選択.発注分類CD = WM_発注分類選択_一時保存.発注分類CD  "
        xSql = xSql & "       AND M_発注分類選択.業店判断ﾌﾗｸﾞ = WM_発注分類選択_一時保存.業店判断ﾌﾗｸﾞ "
        xSql = xSql & "   ) "
        xSql = xSql & " ) "
    End If
    
    afCreateSubQuery_HacchuBunruiSelect = xSql
    
End Function

Function afCreateSubQuery_HacchuBunruiCtrl_Shiiresaki(ByVal vTempSaveFlg, ByVal vintTourokuMode, ByVal vintHacchuBunruiTanni, ByVal vintKeyCd, ByVal vintHacchuBunruiCd, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSubQuery_HacchuBunruiCtrl_Shiiresaki()
'*  機能概要    : M_発注分類制御_仕入先のサブクエリを生成
'*  引数        : ByVal vTempSaveFlg          : 一時保存データの有無 (IN)
'*              : ByVal vintTourokuMode       : 登録モード(IN)（Wk_選択店舗のjoinの判断用）
'*              : ByVal vintHacchuBunruiTanni : 発注分類設定単位(IN)
'*              : ByVal vintKeyCd             : 店舗CD or 業態CD(IN)
'*              : ByVal vintHacchuBunruiCd    : 発注分類CD(IN)
'*              : ByRef rParameterList        : ﾊﾟﾗｰﾒｰﾀリスト(OUT)
'*  戻り値　　	: SQL文
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xIdx
    Dim xVal
    
    xSql = " SELECT "
    If vTempSaveFlg = P_CON_WK_DATA_EXIST Then
        xSql = xSql & "   WM_発注分類制御_仕入先_一時保存.企業CD "
        xSql = xSql & "   , WM_発注分類制御_仕入先_一時保存.仕入先CD "
        xSql = xSql & "   , WM_発注分類制御_仕入先_一時保存.Key区分 "
        xSql = xSql & "   , WM_発注分類制御_仕入先_一時保存.KeyCD "
        xSql = xSql & "   , WM_発注分類制御_仕入先_一時保存.発注分類CD "
        xSql = xSql & "   , WM_発注分類制御_仕入先_一時保存.OB制御区分 "
        xSql = xSql & "   , WM_発注分類制御_仕入先_一時保存.優先順位権限区分  "
        xSql = xSql & " FROM "
        xSql = xSql & "   WM_発注分類制御_仕入先_一時保存  "
        xSql = xSql & " WHERE "
        xSql = xSql & "   WM_発注分類制御_仕入先_一時保存.SESSIONID = ? "
            Call rParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
        xSql = xSql & "   AND WM_発注分類制御_仕入先_一時保存.作成日時 = ? "
            Call rParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19) 
        xSql = xSql & "   AND WM_発注分類制御_仕入先_一時保存.企業CD = ? "
            Call rParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
        
        xSql = xSql & " UNION (  "
        xSql = xSql & "   SELECT "
    End If
    xSql = xSql & "     M_発注分類制御_仕入先.企業CD "
    xSql = xSql & "     , M_発注分類制御_仕入先.仕入先CD "
    xSql = xSql & "     , M_発注分類制御_仕入先.Key区分 "
    xSql = xSql & "     , M_発注分類制御_仕入先.KeyCD "
    xSql = xSql & "     , M_発注分類制御_仕入先.発注分類CD "
    xSql = xSql & "     , M_発注分類制御_仕入先.OB制御区分 "
    xSql = xSql & "     , M_発注分類制御_仕入先.優先順位権限区分  "
    xSql = xSql & "   FROM "
    xSql = xSql & "     M_発注分類制御_仕入先  "
    If apstrwkComType = CON_HONBU Then   
        If vintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO And vintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI Then    
            xSql = xSql & " INNER JOIN("
	        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", "0", vintKeyCd, rParameterList)
            xSql = xSql & " ) WK_選択店舗 "
            xSql = xSql & "ON "
            xSql = xSql & " M_発注分類制御_仕入先.企業CD = WK_選択店舗.企業CD"
            xSql = xSql & " AND M_発注分類制御_仕入先.KeyCD = WK_選択店舗.店舗CD "
        End If
    End If
    xSql = xSql & "   WHERE "
    xSql = xSql & "     M_発注分類制御_仕入先.企業CD = ? "
        Call rParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	    '企業CD…Numeric(8,0)
    xSql = xSql & "     AND M_発注分類制御_仕入先.発注分類CD = ? "
        Call rParameterList.AddNumeric(vintHacchuBunruiCd,4,0)	    '発注分類CD…Numeric(4,0)
    xSql = xSql & "     AND M_発注分類制御_仕入先.Key区分 = ? "
        Call rParameterList.AddNumeric(vintHacchuBunruiTanni,1,0)	'Key区分…Numeric(1,0)
    If apstrwkComType = CON_TENPO Or vintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN Or vintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xSql = xSql & "     AND M_発注分類制御_仕入先.KeyCD = ? "
            If apstrwkComType = CON_HONBU Then
            '--*本部ログイン時
                Call rParameterList.AddNumeric(vintKeyCd,4,0)	'KeyCD…Numeric(4,0)
            Else
            '--*店舗ログイン時
                Call rParameterList.AddNumeric(apintLogonTenpoCd,4,0)	'KeyCD…Numeric(4,0)
            End If
    End If
    If vTempSaveFlg = P_CON_WK_DATA_EXIST Then
        xSql = xSql & "     AND NOT EXISTS(  "
        xSql = xSql & "       SELECT "
        xSql = xSql & "         *  "
        xSql = xSql & "       FROM "
        xSql = xSql & "         WM_発注分類制御_仕入先_一時保存  "
        xSql = xSql & "       WHERE "
        xSql = xSql & "         WM_発注分類制御_仕入先_一時保存.SESSIONID = ? "
            Call rParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
        xSql = xSql & "         AND WM_発注分類制御_仕入先_一時保存.作成日時 = ? "
            Call rParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19) 
        xSql = xSql & "         AND M_発注分類制御_仕入先.企業CD = WM_発注分類制御_仕入先_一時保存.企業CD  "
        xSql = xSql & "         AND M_発注分類制御_仕入先.仕入先CD = WM_発注分類制御_仕入先_一時保存.仕入先CD  "
        xSql = xSql & "         AND M_発注分類制御_仕入先.Key区分 = WM_発注分類制御_仕入先_一時保存.Key区分 "
        xSql = xSql & "         AND M_発注分類制御_仕入先.KeyCD = WM_発注分類制御_仕入先_一時保存.KeyCD  "
        xSql = xSql & "         AND M_発注分類制御_仕入先.発注分類CD = WM_発注分類制御_仕入先_一時保存.発注分類CD  "
        
        xSql = xSql & "     ) "
        xSql = xSql & " ) "
    End If
    
    
    afCreateSubQuery_HacchuBunruiCtrl_Shiiresaki = xSql
    
End Function


%>
