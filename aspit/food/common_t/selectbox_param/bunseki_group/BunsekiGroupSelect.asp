<!-- BunsekiGroupSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : BunsekiGroupSelect.asp
'*  機能概要        : 分析ｸﾞﾙｰﾌﾟｾﾚｸﾄ共通処理
'*  備考            : 
'*  更新履歴		: Rev 16.8.18  新規作成(No.16_021 売上データダウンロードの汎用項目追加（#218)) by 藤本
'************************************************************************


Function cfIsExistBunsekiGroupList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay,  ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistBunsekiGroupList_Param
'*  機能概要    : 分析グループリストデータの存在チェック
'*  引数        : ByVal vintMode                : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd        : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId         : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴	: Rev 16.8.18  新規作成(No.16_021 売上データダウンロードの汎用項目追加（#218)) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    cfIsExistBunsekiGroupList_Param = False
    
    Set xParameterList = New ParameterList
    xSql = cfGetBunsekiGroupListQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, _
                                                 "0", G_CON_BUNSEKI_GROUP_SELECT_VALUE_TYPE_CODE, "0", "9999", "", xParameterList)
    'SQL実行
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "cfIsExistBunsekiGroupList_Param(KigyoSelect.asp)", "selectbox_param", vblnLogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
        cfIsExistBunsekiGroupList_Param = True
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
    End Select

    Set xParameterList = Nothing
    
End Function


Function cfGetBunsekiGroupListQuery_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, _
                                   ByVal vlngSelKigyoCd,  ByVal vintValueType, ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetBunsekiGroupListQuery_Param
'*  機能概要    : 分析グループセレクト・検索レイヤでのSQL取得処理（★内部機能★）
'*  引数        : ByVal vintMode                : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd        : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId         : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vlngSelKigyoCd          : 選択企業CD(IN)
'*              : ByVal vintValueType           : 値の持ち方(IN)
'*              : ByVal vstrCodeFrom            : 検索条件 - コード(From)(IN)
'*              : ByVal vstrCodeTo              : 検索条件 - コード(To)(IN)
'*              : ByVal vstrName                : 検索条件 - 名称(IN)
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : 分析グループセレクト・検索レイヤでのSQL共通化
'*              : ★重要★
'*              : この関数は分析グループセレクト・検索レイヤ共通部品内専用であり、
'*              : 他の共通部品・各画面で使用してはならない。
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
    Dim xSql
    
    xSql = ""
    xSql = xSql & "SELECT"
	xSql = xSql & " [MT_分析ｸﾞﾙｰﾌﾟ].[企業CD]"
	xSql = xSql & ",[MT_分析ｸﾞﾙｰﾌﾟ].[分析ｸﾞﾙｰﾌﾟCD]"
	xSql = xSql & ",[MT_分析ｸﾞﾙｰﾌﾟ].[分析ｸﾞﾙｰﾌﾟ名称]"
    xSql = xSql & " FROM [MT_分析ｸﾞﾙｰﾌﾟ]"

	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, vlngSelKigyoCd, "0", rParameterList)
	xSql = xSql & " ) AS WK_店舗"
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "   (SELECT * FROM [MT_分析ｸﾞﾙｰﾌﾟ設定]"
    xSql = xSql & "    WHERE [MT_分析ｸﾞﾙｰﾌﾟ設定].[企業CD] = [WK_店舗].[企業CD] "
    xSql = xSql & "      AND [MT_分析ｸﾞﾙｰﾌﾟ設定].[店舗CD] = [WK_店舗].[店舗CD] "
    xSql = xSql & "      AND [MT_分析ｸﾞﾙｰﾌﾟ設定].[企業CD]       = [MT_分析ｸﾞﾙｰﾌﾟ].[企業CD]"
    xSql = xSql & "      AND [MT_分析ｸﾞﾙｰﾌﾟ設定].[分析ｸﾞﾙｰﾌﾟCD] = [MT_分析ｸﾞﾙｰﾌﾟ].[分析ｸﾞﾙｰﾌﾟCD]"
	xSql = xSql & "   )"
	xSql = xSql & ")"
	
    '検索条件 - コード
    xSql = xSql & " AND [MT_分析ｸﾞﾙｰﾌﾟ].[分析ｸﾞﾙｰﾌﾟCD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '分析ｸﾞﾙｰﾌﾟCD…Numeric(4, 0)
    Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '分析ｸﾞﾙｰﾌﾟCD…Numeric(4, 0)
    '検索条件 - 名称
    If vstrName <> "" Then
        xSql = xSql & " AND [MT_分析ｸﾞﾙｰﾌﾟ].[分析ｸﾞﾙｰﾌﾟ名称] LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 52)    '分析ｸﾞﾙｰﾌﾟ名称…Varchar(50)
    End If

	xSql = xSql & " ORDER BY"
	xSql = xSql & " [MT_分析ｸﾞﾙｰﾌﾟ].[企業CD]"
	xSql = xSql & ",[MT_分析ｸﾞﾙｰﾌﾟ].[分析ｸﾞﾙｰﾌﾟCD]"
    
    cfGetBunsekiGroupListQuery_Param = xSql
    
End Function
%>
