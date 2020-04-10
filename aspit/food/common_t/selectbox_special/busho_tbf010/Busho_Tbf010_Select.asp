<!-- Busho_Tbf010_Select.asp -->

<%
'************************************************************************
'*  モジュール名    : Busho_Tbf010_Select.asp
'*  機能概要        : 部署セレクト共通処理
'*  備考            : 応援先の部署に使用(店舗ログオンでも、自企業CDを加味しない)
'*  　　            : ※※※※※※※※※※※※※※※※※※※※
'*  　　            : ※検索条件の部署などには使用しないこと※
'*  　　            : ※※※※※※※※※※※※※※※※※※※※
'*  　　            : 「~food\common_t\selectbox_param\busho\BushoSelect.asp」をコピーして作成
'*  　　            : 修正は関数名を変更したのみ
'*  更新履歴        : Rev 20.3.19  No.113  店舗ログオン時応援先店舗に紐付く部署が表示されるようにする改修 by 力久
'************************************************************************


Function cfIsExistBushoList_Tbf010_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistBushoList_Tbf010_Param
'*  機能概要    : 部署リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 20.3.19  No.113  店舗ログオン時応援先店舗に紐付く部署が表示されるようにする改修 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    cfIsExistBushoList_Tbf010_Param = False
    
    Set xParameterList = New ParameterList
    xSql = "SELECT TOP 1"
    xSql = xSql & " *"
    xSql = xSql & " FROM [M_部署]"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM ("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, "0", "0", xParameterList)
    xSql = xSql & ") AS WK_店舗"
    xSql = xSql & " WHERE WK_店舗.企業CD = [M_部署].[企業CD]"
    xSql = xSql & ")"
    'SQL実行
    If cfIsExistData_Param(xSql, xParameterList, "cfIsExistBushoList_Tbf010_Param(Busho_Tbf010_Select.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
        cfIsExistBushoList_Tbf010_Param = True
    End If
    Set xParameterList = Nothing
    
End Function

Function cfIsExistTenpoBushoList_Tbf010_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vlngTenpoCd, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistTenpoBushoList_Tbf010_Param
'*  機能概要    : 店舗部署部署リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vlngTenpoCd            : 選択店舗CD(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 20.3.19  No.113  店舗ログオン時応援先店舗に紐付く部署が表示されるようにする改修 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintFlagManageBusho     'M_勤怠基本.部署管理単位
    
    cfIsExistTenpoBushoList_Tbf010_Param = False
    
    '存在チェックを行うのは店舗起動の場合のみ    
    If Trim(Session("wk_ComType")) <> 4 Then
        cfIsExistTenpoBushoList_Tbf010_Param = True
        Exit Function
    End If

    Set xParameterList = New ParameterList
    xSql = ""
	xSql = "SELECT"
	xSql = xSql & " ISNULL([部署管理単位], 0) AS [部署管理単位]"
	xSql = xSql & " FROM [VM_店舗別勤怠設定]"
	xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)						'企業CD, Numeric(8)
	xSql = xSql & "   AND [店舗CD] = ?"
	Call xParameterList.AddNumeric(vlngTenpoCd, 4, 0)						    '店舗CD, Numeric(4)

    'SQL実行
    If cfGetSearchData_Param(xSql, xParameterList, xintFlagManageBusho, "cfIsExistTenpoBushoList_Tbf010_Param(Busho_Tbf010_Select.asp)", "selectbox_param", vblnLogFlg) = SQL_NG Then
        Set xParameterList = Nothing
        Exit Function
    End If

    '部署管理単位が0(企業単位)の場合、以降のチェックを行わない
    If Clng(xintFlagManageBusho) = 0 Then
        cfIsExistTenpoBushoList_Tbf010_Param = True
        Exit Function
    End If

    xParameterList.Clear()
    xSql = "SELECT TOP 1"
    xSql = xSql & " *"
    xSql = xSql & " FROM [M_店舗部署設定]"
	xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)						'企業CD, Numeric(8)
	xSql = xSql & "   AND [店舗CD] = ?"
	Call xParameterList.AddNumeric(vlngTenpoCd, 4, 0)						    '店舗CD, Numeric(4)
    'SQL実行
    If cfIsExistData_Param(xSql, xParameterList, "cfIsExistTenpoBushoList_Tbf010_Param(Busho_Tbf010_Select.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
        cfIsExistTenpoBushoList_Tbf010_Param = True
    End If
    Set xParameterList = Nothing
    
End Function

Function cfIsOnlyKigyoBusho_Tbf010(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg, ByRef rblnOnlyKigyoBusho)
'************************************************************************
'*  関数名      : Function cfIsOnlyKigyoBusho_Tbf010
'*  機能概要    : 全ての店舗で部署管理単位が企業単位で管理か否かを求める
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*              : ByRef rblnOnlyKigyoBusho     : 全ての店舗で部署管理単位が企業単位で管理の場合にTrue(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : この関数で求めたいのは店舗セレクトの変更時に部署セレクトを連動すべきか否か。
'*              : そのため、企業セレクトを持たないSVRの場合は例外的に常時False
'*  更新履歴    : Rev 20.3.19  No.113  店舗ログオン時応援先店舗に紐付く部署が表示されるようにする改修 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    If vintMode = SYS_PORTAL_ID_LOGIN_KBN_SVR Then
        cfIsOnlyKigyoBusho_Tbf010 = True
        rblnOnlyKigyoBusho = False
        Exit Function
    End If
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT * FROM "
    xSql = xSql & "("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, "0", "0", xParameterList)
    xSql = xSql & ") AS WK_店舗"
    xSql = xSql & " INNER JOIN [M_店舗] WITH (NOLOCK)"
    xSql = xSql & " ON [M_店舗].[企業CD] = WK_店舗.企業CD"
    xSql = xSql & " AND [M_店舗].[店舗CD] = WK_店舗.店舗CD"
    xSql = xSql & " LEFT JOIN [M_企業修正] AS FC判定用企業修正 WITH (NOLOCK)"
    xSql = xSql & " ON FC判定用企業修正.[企業CD] = [M_店舗].[FCｵｰﾅｰ企業CD]"
    xSql = xSql & " AND FC判定用企業修正.[FC店舗設定] = 1"
    xSql = xSql & " LEFT JOIN [M_勤怠基本] WITH (NOLOCK)"
    xSql = xSql & " ON [M_勤怠基本].[企業CD] = ISNULL(FC判定用企業修正.[企業CD], WK_店舗.企業CD)"
    xSql = xSql & " WHERE [M_勤怠基本].[部署管理単位] = 1"
    
    xResultCode = cfIsExistData_Param(xSql, xParameterList, "cfIsOnlyKigyoBusho_Tbf010(Busho_Tbf010_Select.asp)", "selectbox_param", vblnLogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
        cfIsOnlyKigyoBusho_Tbf010 = True
        '部署管理単位＝1である店舗が１つでもあればFalse
        rblnOnlyKigyoBusho = False
    Case SQL_DATA_NONE
        cfIsOnlyKigyoBusho_Tbf010 = True
        '部署管理単位＝1である店舗が１つもなければTrue
        rblnOnlyKigyoBusho = True
    Case Else
        'SQL_NG
        cfIsOnlyKigyoBusho_Tbf010 = False
    End Select
    Set xParameterList = Nothing
    
End Function
%>
