<!-- Tenpo_tur050_Select.asp -->

<%
'************************************************************************
'*  モジュール名    : Tenpo_tur050_Select.asp
'*  機能概要        : 店舗セレクト(仕入先ログイン用)共通処理
'*  備考            : 
'*  更新履歴        : Rev 16.8.31 No.16_036 売掛元帳機能追加 新規作成 by 佐藤
'*                  : Rev 16.12.7  絞込みボタンをなくすなど、全面修正 by 吉村
'*                  : Rev 23.1.23  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 廣瀬
'************************************************************************


Function cfIsExistTenpo_tur050_List_Shiiresaki(ByVal vintMstReferType, ByVal vblnFlagMaintenanceOnly, ByVal vlngLogonShiiresakiCd, _
										ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistTenpo_tur050_List_Shiiresaki
'*  機能概要    : 店舗リストデータの存在チェック
'*  引数        : ByVal vintMstReferType        : マスタ参照区分(IN)
'*              :                               （0:[M_企業選択]を参照）
'*              :                               （1:[M_企業仕入先]を参照）
'*              :                               （2:[M_仕入先営業所設定]を参照）
'*              :                               （3:[M_店舗仕入先選択]を参照）
'*              :                               （4:[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
'*              : ByVal vblnFlagMaintenanceOnly : メンテナンス企業限定フラグ(IN)
'*              : ByVal vlngLogonShiiresakiCd   : ログオン仕入先CD(IN)
'*              : ByVal vintTenpoKubun          : 表示店舗区分（0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て）(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 No.16_036 売掛元帳機能追加 新規作成 by 佐藤
'************************************************************************
	
	cfIsExistTenpo_tur050_List_Shiiresaki = _
		cfIsExistTenpo_tur050_List_ShiiresakiE( _
			vintMstReferType, _
			vblnFlagMaintenanceOnly, _
			vlngLogonShiiresakiCd, _
			cfTryCInt(Trim(Session("wk_BrcCd")), 0), _
			vintTenpoKubun, _
			vstrKitenDay, _
			vblnLogFlg)
	
End Function

Function cfIsExistTenpo_tur050_List_ShiiresakiE(ByVal vintMstReferType, ByVal vblnFlagMaintenanceOnly, ByVal vlngLogonShiiresakiCd, ByVal vintLogonEigyoshoCd, _
										ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistTenpo_tur050_List_ShiiresakiE
'*  機能概要    : 店舗リストデータの存在チェック
'*  引数        : ByVal vintMstReferType        : マスタ参照区分(IN)
'*              :                               （0:[M_企業選択]を参照）
'*              :                               （1:[M_企業仕入先]を参照）
'*              :                               （2:[M_仕入先営業所設定]を参照）
'*              :                               （3:[M_店舗仕入先選択]を参照）
'*              :                               （4:[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
'*              : ByVal vblnFlagMaintenanceOnly : メンテナンス企業限定フラグ(IN)
'*              : ByVal vlngLogonShiiresakiCd   : ログオン仕入先CD(IN)
'*              : ByVal vintLogonEigyoshoCd     : ログオン営業所CD(IN)
'*              : ByVal vintTenpoKubun          : 表示店舗区分（0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て）(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 No.16_036 売掛元帳機能追加 新規作成 by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	cfIsExistTenpo_tur050_List_ShiiresakiE = False
	
	Set xParameterList = New ParameterList
	xSql = cfGetSelectedTenpoSubQuery_ShiiresakiE(vintMstReferType, vblnFlagMaintenanceOnly, vlngLogonShiiresakiCd, vintLogonEigyoshoCd, vintTenpoKubun, vstrKitenDay, "0", "0", xParameterList)
	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistTenpo_tur050_List_ShiiresakiE(TenpoSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistTenpo_tur050_List_ShiiresakiE = True
	End If
	Set xParameterList = Nothing
	
End Function

Function cfIsExistTenpo_tur050_List_Choai(ByVal vlngLogonShiiresakiCd, ByVal vintTenpoKbn, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistTenpo_tur050_List_Choai
'*  機能概要    : 帳合に入る企業店舗の存在チェック
'*              : ByVal vlngLogonShiiresakiCd   : ログオン仕入先CD(IN)
'*              : ByVal vintTenpoKbn            : 表示店舗区分（0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て）(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 24.2.19  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263）新規作成 by 廣瀬
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	cfIsExistTenpo_tur050_List_Choai = False
	
	Set xParameterList = New ParameterList
	xSql = cfGetSelectedTenpoSubQuery_Choai(vlngLogonShiiresakiCd, vintTenpoKbn, vstrKitenDay, xParameterList, 0)
	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistTenpo_tur050_List_Choai(Tenpo_tur050_Select.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistTenpo_tur050_List_Choai = True
	End If
	Set xParameterList = Nothing
	
End Function

'************************************************************************
'*  関数名      : csCreateSql_Tenpo_tur050
'*  機能概要    : SQL生成
'*  引数        : ByRef rSql                    : 生成結果SQL
'*              : ByRef rParameterList          : 生成結果パラメーターリスト
'*  引数        : ByVal vintMstReferType        : マスタ参照区分(IN)
'*              :                               （0:[M_企業選択]を参照）
'*              :                               （1:[M_企業仕入先]を参照）
'*              :                               （2:[M_仕入先営業所設定]を参照）
'*              :                               （3:[M_店舗仕入先選択]を参照）
'*              :                               （4:[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
'*              : ByVal vblnFlagMaintenanceOnly : メンテナンス企業限定フラグ(IN)
'*              : ByVal vlngLogonShiiresakiCd   : ログオン仕入先CD(IN)
'*              : ByVal vintLogonEigyoshoCd     : ログオン営業所CD(IN)
'*              : ByVal vintTenpoKubun          : 表示店舗区分（0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て）(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vlngEigyoshoCd          : 選択営業所CD(『全ての営業所』時：0、営業所設定なし：-1)(IN)
'*              : ByVal vstrKigyoCd             : 選択企業CD(『全ての企業』時0)(IN)
'*              : ByVal vstrCodeFrom            : 検索条件 - 店舗CD From(IN)
'*              : ByVal vstrCodeTo              : 検索条件 - 店舗CD To(IN)
'*              : ByVal vstrName                : 検索条件 - 店舗店舗名称(IN)
'*  備考        : ★重要★
'*              : この関数は店舗セレクト(仕入先ログイン用)共通部品内専用であり、
'*              : 他の共通部品・各画面で使用してはならない。
'*  更新履歴    : Rev 16.12.7  新規作成 by 吉村
'*             : Rev 23.1.23  発注グループ対応 by 廣瀬
'************************************************************************
Sub csCreateSql_Tenpo_tur050(ByRef rSql, ByRef rParameterList, _
                             ByVal vintMstReferType, ByVal vblnFlagMaintenanceOnly, ByVal vlngLogonShiiresakiCd, ByVal vintLogonEigyoshoCd, ByVal vintTenpoKubun, ByVal vstrKitenDay, _
                             ByVal vlngEigyoshoCd, ByVal vstrKigyoCd, ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName)
    rParameterList.Clear()
    rSql = ""
    rSql = rSql & "SELECT"
    rSql = rSql & " RIGHT('00000000' + CONVERT(VARCHAR, [M_店舗].[企業CD]), 8) + RIGHT('0000' + CONVERT(VARCHAR, [M_店舗].[店舗CD]), 4) AS VALUE用"
    rSql = rSql & ",[M_店舗].[店舗名称] AS TEXT用"
    rSql = rSql & ",'' AS selected用"
    rSql = rSql & ",[M_店舗].[企業CD]"
    rSql = rSql & ",[M_店舗].[店舗CD]"
    rSql = rSql & " FROM [M_店舗] WITH(NOLOCK)"
    rSql = rSql & " WHERE EXISTS "
    rSql = rSql & "(SELECT * FROM ("
    rSql = rSql & cfGetSelectedTenpoSubQuery_ShiiresakiE(vintMstReferType, vblnFlagMaintenanceOnly, vlngLogonShiiresakiCd, vintLogonEigyoshoCd, vintTenpoKubun, vstrKitenDay, vstrKigyoCd, "0", rParameterList)
    rSql = rSql & ") AS WK_店舗"
    rSql = rSql & " WHERE WK_店舗.[企業CD] = [M_店舗].[企業CD]"
    rSql = rSql & " AND WK_店舗.[店舗CD] = [M_店舗].[店舗CD]"
    rSql = rSql & ")"
    If vlngEigyoshoCd = 0 Then
        '『全ての営業所』
    Else
        If vlngEigyoshoCd = -1 Then
            '営業所設定なし
            rSql = rSql & " AND (NOT EXISTS "
        Else
            rSql = rSql & " AND (EXISTS "
        End If
        rSql = rSql & "(SELECT * FROM [M_仕入先営業所設定] WITH(NOLOCK)"
        rSql = rSql & " WHERE [M_仕入先営業所設定].[企業CD] = [M_店舗].[企業CD]"
        rSql = rSql & " AND [M_仕入先営業所設定].[店舗CD] = [M_店舗].[店舗CD]"
        rSql = rSql & " AND [M_仕入先営業所設定].[仕入先CD] = ?"
        Call rParameterList.AddNumeric(vlngLogonShiiresakiCd, 8, 0)     '仕入先CD…Numeric(8, 0)
        If vlngEigyoshoCd > 0 Then
            rSql = rSql & " AND [M_仕入先営業所設定].[営業所CD] = ?"
            Call rParameterList.AddNumeric(vlngEigyoshoCd, 3, 0)        '営業所CD…Numeric(3, 0)
        End If
        rSql = rSql & " ) OR EXISTS ( SELECT * FROM [M_企業仕入先] WITH(NOLOCK)"
        rSql = rSql & " WHERE [M_企業仕入先].[企業CD] = [M_店舗].[企業CD]"
        rSql = rSql & " AND [M_企業仕入先].[仕入先CD] = ?"
        rSql = rSql & " AND [M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1"
        rSql = rSql & " )"
        Call rParameterList.AddNumeric(vlngLogonShiiresakiCd, 8, 0)     '仕入先CD…Numeric(8, 0)
        If vlngEigyoshoCd = -1 Then
            rSql = rSql & " OR EXISTS ( SELECT * FROM [M_仕入先] WITH(NOLOCK)"
            rSql = rSql & " WHERE [M_仕入先].[仕入先CD] = ?"
            rSql = rSql & " AND [M_仕入先].[営業所無しユーザ全営業所操作フラグ] = 1"
            rSql = rSql & " )"
            Call rParameterList.AddNumeric(vlngLogonShiiresakiCd, 8, 0)     '仕入先CD…Numeric(8, 0)
        End If
        rSql = rSql & ")"
    End If
    If vstrCodeFrom <> "" And vstrCodeTo <> "" Then
        rSql = rSql & " AND [M_店舗].[店舗CD] BETWEEN ? AND ?"
        Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '店舗CD…Numeric(4, 0)
        Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '店舗CD…Numeric(4, 0)
    ElseIf vstrCodeFrom <> "" Then
        rSql = rSql & " AND [M_店舗].[店舗CD] >= ?"
        Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '店舗CD…Numeric(4, 0)
    ElseIf vstrCodeTo <> "" Then
        rSql = rSql & " AND [M_店舗].[店舗CD] <= ?"
        Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '店舗CD…Numeric(4, 0)
    End If
    If vstrName <> "" Then
        xSql = xSql & " AND [M_店舗].[店舗名称] LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 32)    '店舗名称…Varchar(30)
    End If
    rSql = rSql & " ORDER BY"
    rSql = rSql & " [M_店舗].[企業CD]"
    rSql = rSql & ",[M_店舗].[店舗CD]"
    
End Sub

'************************************************************************
'*  関数名      : csCreateSql_Tenpo_tur050_choai
'*  機能概要    : SQL生成（帳合先用）
'*  引数        : ByRef rSql                    : 生成結果SQL
'*              : ByRef rParameterList          : 生成結果パラメーターリスト
'*              : ByVal vlngLogonShiiresakiCd   : ログオン仕入先CD(IN)
'*              : ByVal vstrKigyoCd             : 選択企業CD(『全ての企業』時0)(IN)
'*              : ByVal vstrCodeFrom            : 検索条件 - 店舗CD From(IN)
'*              : ByVal vstrCodeTo              : 検索条件 - 店舗CD To(IN)
'*              : ByVal vstrName                : 検索条件 - 店舗店舗名称(IN)
'*  備考        : ★重要★
'*              : この関数は店舗セレクト(仕入先ログイン用)共通部品内専用であり、
'*              : 他の共通部品・各画面で使用してはならない。
'*  更新履歴    : Rev 23.1.23  新規作成 by 廣瀬
'************************************************************************
Sub csCreateSql_Tenpo_tur050_choai(ByRef rSql, ByRef rParameterList, _
                             ByVal vlngLogonShiiresakiCd, ByVal vstrKigyoCd, ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName)
    rParameterList.Clear()
    rSql = ""
    rSql = rSql & "SELECT"
    rSql = rSql & " RIGHT('00000000' + CONVERT(VARCHAR, [M_店舗].[企業CD]), 8) + RIGHT('0000' + CONVERT(VARCHAR, [M_店舗].[店舗CD]), 4) AS VALUE用"
    rSql = rSql & ",[M_店舗].[店舗名称] AS TEXT用"
    rSql = rSql & ",'' AS selected用"
    rSql = rSql & ",[M_店舗].[企業CD]"
    rSql = rSql & ",[M_店舗].[店舗CD]"
    rSql = rSql & " FROM [M_店舗] WITH(NOLOCK)"
    rSql = rSql & " WHERE [M_店舗].[企業CD] = ?"
    Call rParameterList.AddNumeric(vstrKigyoCd, 8, 0)     '企業CD…Numeric(8, 0)
    rSql = rSql & " AND EXISTS "
    rSql = rSql & "(SELECT [帳合仕入先CD], [企業CD], [店舗CD] FROM [M_ﾄｰﾎｰ取引帳合先店舗関連]"
    rSql = rSql & " WHERE [M_ﾄｰﾎｰ取引帳合先店舗関連].[帳合仕入先CD] = ?"
    rSql = rSql & " AND [M_ﾄｰﾎｰ取引帳合先店舗関連].[企業CD] = [M_店舗].[企業CD]"
    rSql = rSql & " AND [M_ﾄｰﾎｰ取引帳合先店舗関連].[店舗CD] = [M_店舗].[店舗CD]"
    Call rParameterList.AddNumeric(vlngLogonShiiresakiCd, 8, 0)     '仕入先CD…Numeric(8, 0)
    rSql = rSql & ")"
    If vstrCodeFrom <> "" And vstrCodeTo <> "" Then
        rSql = rSql & " AND [M_店舗].[店舗CD] BETWEEN ? AND ?"
        Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '店舗CD…Numeric(4, 0)
        Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '店舗CD…Numeric(4, 0)
    ElseIf vstrCodeFrom <> "" Then
        rSql = rSql & " AND [M_店舗].[店舗CD] >= ?"
        Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '店舗CD…Numeric(4, 0)
    ElseIf vstrCodeTo <> "" Then
        rSql = rSql & " AND [M_店舗].[店舗CD] <= ?"
        Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '店舗CD…Numeric(4, 0)
    End If
    If vstrName <> "" Then
        rSql = rSql & " AND [M_店舗].[店舗名称] LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 32)    '店舗名称…Varchar(30)
    End If
    rSql = rSql & " ORDER BY"
    rSql = rSql & " [M_店舗].[企業CD]"
    rSql = rSql & ",[M_店舗].[店舗CD]"
    
End Sub
%>
