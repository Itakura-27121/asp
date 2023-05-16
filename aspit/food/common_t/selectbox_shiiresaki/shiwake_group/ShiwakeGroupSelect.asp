<!-- ShiwakeGroupSelect.asp -->

<%
'************************************************************************
'*  ファイル名  : ShiwakeGroupSelect.asp
'*  機能概要    : 仕分グループセレクト(仕入先ログイン用)共通処理
'*  備考        : 
'*  更新履歴    : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'************************************************************************


Function cfIsExistShiwakeGroupList_Shiiresaki(ByVal vlngLogonShiiresakiCd, _
                                              ByVal vintLogonEigyoshoCd, _
                                              ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistShiwakeGroupList_Shiiresaki
'*  機能概要    : 仕分グループリストデータの存在チェック
'*  引数        : ByVal vlngLogonShiiresakiCd   : ログオン仕入先CD(IN)
'*              : ByVal vintLogonEigyoshoCd     : ログオン営業所CDまたは9999:全ての営業所(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    cfIsExistShiwakeGroupList_Shiiresaki = False
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " TOP 1 *"
    xSql = xSql & " FROM [M_仕分ｸﾞﾙｰﾌﾟ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [仕入先CD] = ?"
    Call xParameterList.AddNumeric(vlngLogonShiiresakiCd, 8, 0)     '仕入先CD:Numeric(8, 0)
    If CStr(vintLogonEigyoshoCd) <> G_CON_S_ALL_EIGYOSHO Then
        xSql = xSql & " AND [営業所CD] IN (?, 9999)"
        Call xParameterList.AddNumeric(vintLogonEigyoshoCd, 4, 0)   '営業所CD:Numeric(4, 0)
    End If
    'SQL実行
    If cfIsExistData_Param(xSql, xParameterList, "cfIsExistShiwakeGroupList_Shiiresaki(ShiwakeGroupSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
        cfIsExistShiwakeGroupList_Shiiresaki = True
    End If
    Set xParameterList = Nothing
    
End Function
%>
