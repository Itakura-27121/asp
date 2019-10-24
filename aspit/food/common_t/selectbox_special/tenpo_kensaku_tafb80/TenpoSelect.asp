<!-- TenpoSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : TenpoSelect.asp
'*  機能概要        : 店舗セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 16.11.15   新規作成 by 力久
'************************************************************************


Function cfIsExistTenpoKensakuList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistTenpoKensakuList_Param
'*  機能概要    : 店舗リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 16.11.15   新規作成 by 力久
'************************************************************************
    
    cfIsExistTenpoKensakuList_Param = cfIsExistTenpoKensakuList_Param_2(vintMode, _
                                                          vlngLogonKigyoCd, _
                                                          vstrLogonUserId, _
                                                          vintTenpoKubun, _
                                                          vstrKitenDay, _
                                                          G_CON_TENPO_SELECT_FILTER_TANKA_KUBUN_ALL, _
                                                          0, _
                                                          G_CON_KIGYO_DATA_FILTER_NONE, _
                                                          vblnLogFlg)
    
End Function

Function cfIsExistTenpoKensakuList_Param_2(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, _
                                    ByVal vintFilterTankaKubun, ByVal vintRequireHacchuBunrui, ByVal vintKigyoDataFilterKubun, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistTenpoKensakuList_Param_2
'*  機能概要    : 店舗リストデータの存在チェック
'*  引数        : ByVal vintMode                : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd        : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId         : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vintFilterTankaKubun    : 絞込用店舗単価適用区分(0:店舗単価適用しない店舗のみ 1:店舗単価適用する店舗のみ 9:全て)(IN)
'*              : ByVal vintRequireHacchuBunrui : 発注分類必須フラグ(0:なし 1:発注分類必須)(IN)
'*              : ByVal vintKigyoDataFilterKubun: 企業データ絞込区分（0:絞込なし、1:[M_在庫ｺﾝﾄﾛｰﾙ]の存在する企業のみに絞り込み、2:[M_在庫コントロール].[データ移行済フラグ]=1の企業のみに絞り込み）(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 16.11.15   新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    cfIsExistTenpoKensakuList_Param_2 = False
    
    Set xParameterList = New ParameterList
    xSql = cfGetTenpoKensakuListQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, _
                                     0, "0", "0", vintFilterTankaKubun, vintRequireHacchuBunrui, vintKigyoDataFilterKubun, _
                                     G_CON_TENPO_SELECT_VALUE_TYPE_INDEX, "0", "9999", "", xParameterList)
    'SQL実行
    If cfIsExistData_Param(xSql, xParameterList, "cfIsExistTenpoKensakuList_Param_2(KigyoSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
        cfIsExistTenpoKensakuList_Param_2 = True
    End If
    Set xParameterList = Nothing
    
End Function


Function cfGetTenpoKensakuListQuery_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, _
                                   ByVal vlngSelKigyoCd, ByVal vstrSelGyotaiCd, ByVal vstrBunsekiGroup, ByVal vintFilterTankaKubun, ByVal vintRequireHacchuBunrui, ByVal vintKigyoDataFilterKubun, _
                                   ByVal vintValueType, ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetTenpoKensakuListQuery_Param
'*  機能概要    : 店舗セレクト・検索レイヤでのSQL取得処理（★内部機能★）
'*  引数        : ByVal vintMode                : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd        : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId         : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vlngSelKigyoCd          : 選択企業CD(IN)
'*              : ByVal vstrSelGyotaiCd         : 選択業態CD(IN)
'*              : ByVal vstrBunsekiGroup        : 分析グループ(選択無し時"0")(IN)
'*              : ByVal vintFilterTankaKubun    : 絞込用店舗単価適用区分(0:店舗単価適用しない店舗のみ 1:店舗単価適用する店舗のみ 9:全て)(IN)
'*              : ByVal vintRequireHacchuBunrui : 発注分類必須フラグ(0:なし 1:発注分類必須)(IN)
'*              : ByVal vintKigyoDataFilterKubun: 企業データ絞込区分（0:絞込なし、1:[M_在庫ｺﾝﾄﾛｰﾙ]の存在する企業のみに絞り込み、2:[M_在庫コントロール].[データ移行済フラグ]=1の企業のみに絞り込み）(IN)
'*              : ByVal vintValueType           : 値の持ち方(IN)
'*              : ByVal vstrCodeFrom            : 検索条件 - コード(From)(IN)
'*              : ByVal vstrCodeTo              : 検索条件 - コード(To)(IN)
'*              : ByVal vstrName                : 検索条件 - 名称(IN)
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : 店舗セレクト・検索レイヤでのSQL共通化
'*              : ★重要★
'*              : この関数は店舗セレクト・検索レイヤ共通部品内専用であり、
'*              : 他の共通部品・各画面で使用してはならない。
'*              : ★メモ★ 分析グループはオプションとしては現在使用されていない
'*  更新履歴    : Rev 16.11.15   新規作成 by 力久
'************************************************************************
    Dim xSql

	xSql = ""
	xSql = xSql & "SELECT DISTINCT M_店舗.店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , M_店舗.店舗CD"
	xSql = xSql & "     , M_店舗.企業CD"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " INNER JOIN L_POS再取込指示F "
	xSql = xSql & "    ON M_店舗.企業CD = L_POS再取込指示F.取込企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = L_POS再取込指示F.取込店舗CD"
	xSql = xSql & "  LEFT JOIN M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,60,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END) >= ? "
    Call rParameterList.AddVarchar(Format(Now(), "yyyy/mm/dd"), 10)    'システム日付…Varchar(10)
    
	If vlngSelKigyoCd <> "0" Then
		xSql = xSql & "   AND M_店舗.企業CD = ? "
        Call rParameterList.AddNumeric(vlngSelKigyoCd, 8, 0)  '企業CD…Numeric(8, 0)
	End If
    xSql = xSql & " AND [M_店舗].[店舗CD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '店舗CD…Numeric(4, 0)
    Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '店舗CD…Numeric(4, 0)
    '検索条件 - 名称
    If vstrName <> "" Then
        xSql = xSql & " AND [M_店舗].[店舗名称] LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 32)    '店舗名称…Varchar(30)
    End If

	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_店舗.企業CD,M_店舗.店舗CD"
    
    cfGetTenpoKensakuListQuery_Param = xSql
    
End Function
%>
