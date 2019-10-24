<!-- BushoSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : BushoSelect.asp
'*  機能概要        : 部署セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 新規作成(common_t/bushoより) by 藤本
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************


Function afIsExistBushoList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function afIsExistBushoList_Param
'*  機能概要    : 部署リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 新規作成(common_t/bushoより) by 藤本
'*              : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afIsExistBushoList_Param = False
    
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
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afIsExistBushoList_Param(BushoSelect.asp)", "selectbox_param", vblnLogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
        afIsExistBushoList_Param = True
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
    End Select

    Set xParameterList = Nothing
    
End Function

Function afIsExistTenpoBushoList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vlngTenpoCd, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function afIsExistTenpoBushoList_Param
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
'*  更新履歴    : Rev 15.8.11  No.15_035 店舗ごと部署作成・60進法表示対応 by 江崎
'*              : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintFlagManageBusho     'M_勤怠基本.部署管理単位
    Dim xResultCode
    
    afIsExistTenpoBushoList_Param = False
    
    '存在チェックを行うのは店舗起動の場合のみ    
    If Trim(Session("wk_ComType")) <> 4 Then
        afIsExistTenpoBushoList_Param = True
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
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xintFlagManageBusho, "afIsExistTenpoBushoList_Param(BushoSelect.asp)", "selectbox_param", vblnLogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select

    '部署管理単位が0(企業単位)の場合、以降のチェックを行わない
    If Clng(xintFlagManageBusho) = 0 Then
        afIsExistTenpoBushoList_Param = True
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
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afIsExistTenpoBushoList_Param(BushoSelect.asp)", "selectbox_param", vblnLogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
        afIsExistTenpoBushoList_Param = True
    Case Else
        'SQL_NG
    End Select

    Set xParameterList = Nothing
    
End Function
%>
