<!-- KigyoSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : KigyoSelect.asp
'*  機能概要        : 企業セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 16.11.15   新規作成 by 力久
'************************************************************************


Function cfIsExistKigyoKensakuList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistKigyoList_Param
'*  機能概要    : 企業リストデータの存在チェック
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
    
    cfIsExistKigyoKensakuList_Param = cfIsExistKigyoKensakuList_Param_2(vintMode, _
                                                          vlngLogonKigyoCd, _
                                                          vstrLogonUserId, _
                                                          vintTenpoKubun, _
                                                          vstrKitenDay, _
                                                          0, _
                                                          vblnLogFlg)
    
End Function

Function cfIsExistKigyoKensakuList_Param_2(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vintDataFilterKubun, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistKigyoList_Param_2
'*  機能概要    : 企業リストデータの存在チェック
'*  引数        : ByVal vintMode                : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd        : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId         : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vintDataFilterKubun     : データ絞込区分（0:絞込なし、1:[M_在庫ｺﾝﾄﾛｰﾙ]の存在する企業のみに絞り込み、2:[M_在庫コントロール].[データ移行済フラグ]=1の企業のみに絞り込み）(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 16.11.15   新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    cfIsExistKigyoKensakuList_Param_2 = False
    
    Set xParameterList = New ParameterList
    xSql = cfGetKigyoKensakuListQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, vintDataFilterKubun, _
                                     G_CON_KIGYO_SELECT_VALUE_TYPE_CODE, "0", "99999999", "", xParameterList)
    'SQL実行
    If cfIsExistData_Param(xSql, xParameterList, "cfIsExistKigyoKensakuList_Param_2(KigyoSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
        cfIsExistKigyoKensakuList_Param_2 = True
    End If
    Set xParameterList = Nothing
    
End Function

Function cfGetKigyoKensakuListQuery_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vintDataFilterKubun, _
                                   ByVal vintValueType, ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetKigyoKensakuListQuery_Param
'*  機能概要    : 企業セレクト・検索レイヤでのSQL取得処理（★内部機能★）
'*  引数        : ByVal vintMode                : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd        : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId         : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vintDataFilterKubun     : データ絞込区分（0:絞込なし、1:[M_在庫ｺﾝﾄﾛｰﾙ]の存在する企業のみに絞り込み、2:[M_在庫コントロール].[データ移行済フラグ]=1の企業のみに絞り込み）(IN)
'*              : ByVal vintValueType           : 値の持ち方(IN)
'*              : ByVal vstrCodeFrom            : 検索条件 - コード(From)(IN)
'*              : ByVal vstrCodeTo              : 検索条件 - コード(To)(IN)
'*              : ByVal vstrName                : 検索条件 - 名称(IN)
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : 企業セレクト・検索レイヤでのSQL共通化
'*              : ★重要★
'*              : この関数は企業セレクト・検索レイヤ共通部品内専用であり、
'*              : 他の共通部品・各画面で使用してはならない。
'*  更新履歴    : Rev 16.11.15   新規作成 by 力久
'************************************************************************
    Dim xSql
    
	xSql = xSql & " SELECT M_企業.企業CD AS コード "
	xSql = xSql & "       ,M_企業.企業略称 AS 名称 "
	xSql = xSql & "       ,M_企業.企業CD AS 表示順 "
	xSql = xSql & "   FROM M_企業 "
	xSql = xSql & " INNER JOIN (SELECT 取込企業CD FROM L_POS再取込指示F GROUP BY 取込企業CD) AS EXISTSTABLE "
	xSql = xSql & "  ON M_企業.企業CD=EXISTSTABLE.取込企業CD "
    xSql = xSql & " WHERE [M_企業].[企業CD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrCodeFrom, 8, 0)  '企業CD…Numeric(8, 0)
    Call rParameterList.AddNumeric(vstrCodeTo, 8, 0)    '企業CD…Numeric(8, 0)
    If vstrName <> "" Then
        xSql = xSql & " AND ([M_企業].[企業名称] LIKE ? OR [M_企業].[企業略称] LIKE ?)"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 32)    '企業名称…Varchar(50)
        Call rParameterList.AddVarchar("%" & vstrName & "%", 32)    '企業略称…Varchar(30)
    End If
    
    cfGetKigyoKensakuListQuery_Param = xSql
    
End Function
%>
