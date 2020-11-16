<!-- BumonSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : BumonSelect.asp
'*  機能概要        : 部門セレクト共通処理
'*  備考            : food\common_t\selectbox_param\bumon を食の安心での利用のため移植
'*  更新履歴        : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************


Function cfIsExistBumonList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistBumonList_Param
'*  機能概要    : 部門リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************
    
    cfIsExistBumonList_Param = cfIsExistBumonList_Param_2(vintMode, _
                                                          vlngLogonKigyoCd, _
                                                          vstrLogonUserId, _
                                                          vintTenpoKubun, _
                                                          vstrKitenDay, _
                                                          vstrKitenDay, _
                                                          vblnLogFlg)
    
End Function

Function cfIsExistBumonList_Param_2(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vstrBumonKitenDate, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistBumonList_Param
'*  機能概要    : 部門リストデータの存在チェック
'*  引数        : ByVal vintMode            : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd    : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId     : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun      : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay        : 基点日(IN)
'*              : ByVal vstrBumonKitenDate  : 部門基点日(IN)
'*              : ByVal vblnLogFlg          : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	cfIsExistBumonList_Param_2 = False
	
	Set xParameterList = New ParameterList
	xSql = cfGetBumonListQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, vstrBumonKitenDate, _
	                                 0, "0", 0, 0, _
	                                 0, G_CON_BUMON_SELECT_VALUE_TYPE_CODE, "0", "9999", "", xParameterList)
	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistBumonList_Param(BumonSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistBumonList_Param_2 = True
	End If
	Set xParameterList = Nothing
	
End Function

Function cfGetBumonListQuery_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vstrBumonKitenDate, _
                                   ByVal vlngSelKigyoCd, ByVal vstrSelTenpo, ByVal vlngKigyoCd, ByVal vlngTenpoCd, _
                                   ByVal vintEnableNoConfig, ByVal vintValueType, ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetBumonListQuery_Param
'*  機能概要    : 部門セレクト・検索レイヤでのSQL取得処理（★内部機能★）
'*  引数        : ByVal vintMode            : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd    : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId     : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun      : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay        : 基点日(IN)
'*              : ByVal vstrBumonKitenDate  : 部門基点日(IN)
'*              : ByVal vlngSelKigyoCd      : 選択企業CD(IN)
'*              : ByVal vstrSelTenpo        : 選択店舗表示順(カンマ区切り)(IN)
'*              : ByVal vlngKigyoCd         : 指定企業CD(IN)
'*              : ByVal vlngTenpoCd         : 指定店舗CD(IN)
'*              : ByVal vintEnableNoConfig  : 未設定有効化フラグ(0:「未設定」を表示しない 1:「未設定」を表示する)(IN)
'*              : ByVal vintValueType       : 値の持ち方(IN)
'*              : ByVal vstrCodeFrom        : 検索条件 - 部門CD From(IN)
'*              : ByVal vstrCodeTo          : 検索条件 - 部門CD To(IN)
'*              : ByVal vstrName            : 検索条件 - 部門名称(IN)
'*              : ByRef rParameterList      : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : 部門セレクト・検索レイヤでのSQL共通化
'*              : ★重要★
'*              : この関数は部門セレクト・検索レイヤ共通部品内専用であり、
'*              : 他の共通部品・各画面で使用してはならない。
'*  更新履歴    : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************
    Dim xSql
    
    xSql = "SELECT DISTINCT"
    xSql = xSql & " [部門CD]"
    xSql = xSql & ",[部門名称]"
    Select Case vintValueType
    Case G_CON_BUMON_SELECT_VALUE_TYPE_CODE
        xSql = xSql & ",[部門CD] AS SELECT_VALUE"
    Case G_CON_BUMON_SELECT_VALUE_TYPE_NAME
        xSql = xSql & ",RIGHT('0000' + CONVERT(VARCHAR, [部門CD]), 4) + [部門名称] AS SELECT_VALUE"
    End Select
    xSql = xSql & " FROM [M_部門]"
    If CInt(vintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO) Then
        xSql = xSql & " WHERE [企業CD] = ?"
        xSql = xSql & " AND [店舗CD] = ?"
        Call rParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0) '企業CD…Numeric(8, 0)
        Call rParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0) '店舗CD…Numeric(4, 0)
    Else
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, vlngSelKigyoCd, vstrSelTenpo, rParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = [M_部門].[企業CD]"
        xSql = xSql & " AND WK_店舗.店舗CD = [M_部門].[店舗CD]"
        If vlngKigyoCd > 0 Then
            xSql = xSql & " AND [M_部門].[企業CD] = ?"
            Call rParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD…Numeric(8, 0)
        End If
        If vlngTenpoCd > 0 Then
            xSql = xSql & " AND [M_部門].[店舗CD] = ?"
            Call rParameterList.AddNumeric(vlngTenpoCd, 4, 0)   '店舗CD…Numeric(4, 0)
        End If
        xSql = xSql & ")"
    End If
    xSql = xSql & " AND [終了日付] >= ?"
    Call rParameterList.AddVarchar(vstrBumonKitenDate, 10)  '終了日付…Varchar(10)
    xSql = xSql & " AND [部門CD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '部門CD…Numeric(4, 0)
    Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '部門CD…Numeric(4, 0)
    If vstrName <> "" Then
        xSql = xSql & " AND [部門名称] LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 32)    '部門名称…Varchar(30)
    End If
    If vintEnableNoConfig = 1 Then
        xSql = xSql & " "
        xSql = xSql & "UNION ALL"
        xSql = xSql & " "
        xSql = xSql & "SELECT"
        xSql = xSql & " -1 AS [部門CD]"
        xSql = xSql & ",'未設定' AS [部門名称]"
        xSql = xSql & ",'-1' AS SELECT_VALUE"
    End If
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [部門CD]"
    xSql = xSql & ",[部門名称]"
    
    cfGetBumonListQuery_Param = xSql
    
End Function
%>
