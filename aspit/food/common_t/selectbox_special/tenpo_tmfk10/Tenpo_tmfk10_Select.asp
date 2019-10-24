<!-- TenpoSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : Tenpo_tmfk10_Select.asp
'*  機能概要        : 店舗セレクト共通処理
'*  備考            : selectbox/tenpoより流用
'*  更新履歴        : Rev 15.10.21 新規作成 by 八太
'************************************************************************


Function cfIsExistTenpo_tmfk10_List_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vintSearchType, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistTenpo_tmfk10_List_Param
'*  機能概要    : 店舗リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : selectbox/tenpoより流用
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    
    cfIsExistTenpo_tmfk10_List_Param = cfIsExistTenpo_tmfk10_List_Param_2(vintMode, _
                                                          vlngLogonKigyoCd, _
                                                          vstrLogonUserId, _
                                                          vintTenpoKubun, _
                                                          vstrKitenDay, _
                                                          vintSearchType, _
                                                          vblnLogFlg)
    
End Function

Function cfIsExistTenpo_tmfk10_List_Param_2(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, _
                                    ByVal vintSearchType, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistTenpo_tmfk10_List_Param_2
'*  機能概要    : 店舗リストデータの存在チェック
'*  引数        : ByVal vintMode                : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd        : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId         : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : selectbox/tenpoより流用
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    cfIsExistTenpo_tmfk10_List_Param_2 = False
    
    Set xParameterList = New ParameterList
    xSql = cfGetTenpo_tmfk10_ListQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, _
                                     0, "0", _
                                     G_CON_TENPO_SELECT_VALUE_TYPE_INDEX, "0", "9999", "", vintSearchType, xParameterList)
    'SQL実行
    If cfIsExistData_Param(xSql, xParameterList, "cfIsExistTenpo_tmfk10_List_Param_2(KigyoSelect.asp)", "selectbox_special", vblnLogFlg) = SQL_SUCCESS Then
        cfIsExistTenpo_tmfk10_List_Param_2 = True
    End If
    Set xParameterList = Nothing
    
End Function


Function cfGetTenpo_tmfk10_ListQuery_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, _
                                   ByVal vlngSelKigyoCd, ByVal vstrSelGyotaiCd, _
                                   ByVal vintValueType, ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName, ByVal vintSearchType, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetTenpo_tmfk10_ListQuery_Param
'*  機能概要    : 店舗セレクト・検索レイヤでのSQL取得処理（★内部機能★）
'*  引数        : ByVal vintMode                : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd        : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId         : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vlngSelKigyoCd          : 選択企業CD(IN)
'*              : ByVal vstrSelGyotaiCd         : 選択業態CD(IN)
'*              : ByVal vintValueType           : 値の持ち方(IN)
'*              : ByVal vstrCodeFrom            : 検索条件 - コード(From)(IN)
'*              : ByVal vstrCodeTo              : 検索条件 - コード(To)(IN)
'*              : ByVal vstrName                : 検索条件 - 名称(IN)
'*              : ByVal vintSearchType          : 検索条件 - 検索タイプ（0：全検索、1：新規登録可のみ検索、2：登録済みのみ検索）
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : 店舗セレクト・検索レイヤでのSQL共通化
'*              : ★重要★
'*              : この関数は店舗セレクト・検索レイヤ共通部品内専用であり、
'*              : 他の共通部品・各画面で使用してはならない。
'*              : ★メモ★ 分析グループはオプションとしては現在使用されていない
'*              : selectbox/tenpoより流用
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & " 店舗CD AS コード "
    xSql = xSql & " , 名称 "
    xSql = xSql & " , 表示順 "
    xSql = xSql & "FROM "
    xSql = xSql & "("
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_店舗].[企業CD] "
    xSql = xSql & ",[M_店舗].[店舗CD] "
    xSql = xSql & ",WK_店舗.店舗名称 AS 名称"
    Select Case vintValueType
    Case G_CON_TENPO_SELECT_VALUE_TYPE_INDEX
        xSql = xSql & ",WK_店舗.表示順 AS 表示順"
    End Select
    xSql = xSql & " FROM [M_店舗]"
    xSql = xSql & " INNER JOIN "
    xSql = xSql & "("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param_ByAdmin(vintMode, vintTenpoKubun, vstrKitenDay, vlngSelKigyoCd, "0", rParameterList)
    xSql = xSql & ") AS WK_店舗"
    xSql = xSql & " ON WK_店舗.企業CD = [M_店舗].[企業CD]"
    xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
    '検索条件 - コード
    xSql = xSql & " WHERE [M_店舗].[店舗CD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '店舗CD…Numeric(4, 0)
    Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '店舗CD…Numeric(4, 0)
    '検索条件 - 名称
    If vstrName <> "" Then
        xSql = xSql & " AND [M_店舗].[店舗名称] LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 32)    '店舗名称…Varchar(30)
    End If
    '選択業態CD
    If vstrSelGyotaiCd <> "0" Then
        xSql = xSql & " AND [M_店舗].[業態CD] = ?"
        Call rParameterList.AddNumeric(vstrSelGyotaiCd, 4, 0) '業態CD…Numeric(4, 0)
    End If

    '全店設定の追加
    xSql = xSql & " UNION ALL SELECT ? AS 企業CD, 0 AS コード, '全店設定' AS 名称, 0 AS 表示順 "
    Call rParameterList.AddNumeric(Left(vlngSelKigyoCd, 8), 8, 0)     '企業CD…Numeric(8, 0)
    xSql = xSql & ") AS TBL_UNION "

    Dim xSqlWhere
    Dim xstrNot
    If (vintSearchType = 0) Then
        '絞込み無し
        xSqlWhere = ""
    Else
        If (vintSearchType = 1 And vlngSelKigyoCd = 0) Then
            '「新規登録可のみ」で「企業＝０」→企業が選択されていないので登録対象データ無し
            xSqlWhere = " WHERE 1 = 0 "
        Else
            If (vintSearchType = 1) Then
                '登録済みを除外→登録可のみを表示
                xstrNot = " NOT "
            Else
                '登録済みを対象
                xstrNot = ""
            End If
            xSqlWhere = xSqlWhere & " WHERE "
            xSqlWhere = xSqlWhere & xstrNot & " EXISTS (  "
            xSqlWhere = xSqlWhere & "    SELECT  * "
            xSqlWhere = xSqlWhere & "    FROM " & cfCreateSql_FourTablesUnionAll() & " TBL_管理 "
            xSqlWhere = xSqlWhere & "    WHERE TBL_管理.企業CD = TBL_UNION.企業CD "
            xSqlWhere = xSqlWhere & "      AND TBL_管理.店舗CD = TBL_UNION.店舗CD "
            xSqlWhere = xSqlWhere & "      AND TBL_管理.店舗CD <> 0 "                   '全店設定は必ず表示する
            xSqlWhere = xSqlWhere & "  ) "
            xSqlWhere = xSqlWhere & " AND " & xstrNot & " EXISTS (  "
            xSqlWhere = xSqlWhere & "    SELECT  * "
            xSqlWhere = xSqlWhere & "    FROM M_売上ﾃﾞｰﾀ取込管理_付加情報 TBL_付加 WITH(NOLOCK) "
            xSqlWhere = xSqlWhere & "    WHERE TBL_付加.企業CD = TBL_UNION.企業CD "
            xSqlWhere = xSqlWhere & "      AND TBL_付加.店舗CD = TBL_UNION.店舗CD "
            xSqlWhere = xSqlWhere & "      AND TBL_付加.店舗CD <> 0 "                   '全店設定は必ず表示する
            xSqlWhere = xSqlWhere & "  ) "
        End If
    End If
    xSql = xSql & xSqlWhere
    xSql = xSql & " ORDER BY"
    xSql = xSql & " 表示順"
    
    cfGetTenpo_tmfk10_ListQuery_Param = xSql
    
End Function
%>
<%
Function cfGetSelectedTenpoSubQuery_Param_ByAdmin(ByVal vintMode, _
										  ByVal vintTenpoKbn, ByVal vstrKitenDay, ByVal vlngSelectedKigyoCd, ByVal vstrSelectedTenpoIndex, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetSelectedTenpoSubQuery_Param_ByAdmin()
'*  機能概要    : 表示対象店舗セレクトのサブクエリを生成(通常)
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vintTenpoKbn           : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vlngSelectedKigyoCd    : 選択企業CD(IN)
'*              : ByVal vstrSelectedTenpoIndex : 選択店舗表示順(カンマ区切り)(IN)
'*              : ByRef rParameterList         : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL文字列（パラメータ化クエリ対応版）
'*  備考        : ByRef rParameterListには引数に応じてパラメータが追加される。
'*              : 呼出例：
'*              :   Dim xParameterList
'*              :   Set xParameterList = New ParameterList
'*              :   cfGetSelectedTenpoSubQuery_Param(apintFcMode, Session("wk_ComCd"), Session("LogonId"), 9, apstrKitenDay, "0", "1,2,4,5", xParameterList)
'*              : selectbox/tenpoより流用
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
	Dim xSql
	Dim xArray
	Dim xIdx
	
	xSql = ""

    xSql = xSql & "SELECT "
    xSql = xSql & "  M_店舗.企業CD "
    xSql = xSql & "  , M_店舗.店舗CD "
    xSql = xSql & "  , M_店舗.店舗CD AS 表示順 "
    xSql = xSql & "  , M_店舗.店舗名称 "
    xSql = xSql & "  , M_店舗.店舗区分 "
    xSql = xSql & "FROM "
    xSql = xSql & "  M_店舗 WITH(NOLOCK) "
    xSql = xSql & "  INNER JOIN M_店舗詳細 WITH(NOLOCK) "
    xSql = xSql & "    ON  M_店舗.企業CD = M_店舗詳細.企業CD "
    xSql = xSql & "    AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
    xSql = xSql & "  INNER JOIN M_企業修正 WITH(NOLOCK) "
    xSql = xSql & "    ON  M_店舗.企業CD = M_企業修正.企業CD "
    xSql = xSql & "WHERE 0 = 0 "

	If CStr(vlngSelectedKigyoCd) <> "0" Then
		xSql = xSql & " AND M_店舗.企業CD  = ? "
		Call rParameterList.AddNumeric(vlngSelectedKigyoCd, 8, 0)	'表示企業CD…Numeric(8, 0)
	End If
	If InStr("," & Trim(CStr(vstrSelectedTenpoIndex)) & ",", ",0,") = 0 Then
		xArray = Split(vstrSelectedTenpoIndex, ",")
		xSql = xSql & " AND M_店舗.店舗CD IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & "?"
			Else
				xSql = xSql & ", ?"
			End If
			Call rParameterList.AddNumeric(xArray(xIdx), 4, 0)		'店舗CD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
	End If
	If CStr(vstrKitenDay) <> "" Then
        '店舗有効前（開始前）に設定をすることが十分に考えられるため、開始日は考慮せず終了日のみを見る
        '終了日は「M_企業修正.終了店舗表示期間」も含めて考慮する
		xSql = xSql & " AND (CASE WHEN M_店舗詳細.ASPITﾃﾞｰﾀ終了日付 <> '9999/99/99' "
		xSql = xSql & "           THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.ASPITﾃﾞｰﾀ終了日付),111) "
		xSql = xSql & "           ELSE '9999/99/99' "
		xSql = xSql & "      END) > ? "
		Call rParameterList.AddVarchar(vstrKitenDay, 10)		'ASPITﾃﾞｰﾀ終了日付…Varchar(10)
	End If

	
	'生成SQLを返却
	cfGetSelectedTenpoSubQuery_Param_ByAdmin = xSql
	
End Function
 %>


<%
Function cfGetSqlKanriByPosType(byval vPosType)
'************************************************************************
'*  関数名      : cfGetSqlKanriByPosType()
'*  機能概要    : POS種別ごとの「M_売上ﾃﾞｰﾀ取込管理」に相当するSQL部分を取得
'*  引数        : vPosType：POS種別
'*  戻り値      : SQL文
'*  備考        : 戻り値は「カッコつきのSELECT文」の形式で返すため、
'*                SELECTのFROM句で使うとき等、別名を定義して使うこと。
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Const P_CON_POSTYPE_CXD         = 3     'CXDネクスト（ｼｽﾃﾑ連携企業変換使用）
    Const P_CON_POSTYPE_SHARP       = 5     'SHARP（端末番号企業店舗変換使用）
    Const P_CON_POSTYPE_FOODADDRESS = 6     'フードアドレス（旧コムネット）（端末番号企業店舗変換使用）
    Const P_CON_POSTYPE_NECF1OLD    = 71    '旧NECF1（NECI使用）
    xSql = ""
    cfGetSqlKanriByPosType = ""

    Select Case vPosType

       'M_ｼｽﾃﾑ連携企業変換
        Case P_CON_POSTYPE_CXD
            xSql = xSql & " SELECT "
            xSql = xSql & "  ASPIT企業CD AS 企業CD "
            xSql = xSql & "  , ASPIT店舗CD AS 店舗CD "
            xSql = xSql & "  , POS区分 AS POS種別 "
            xSql = xSql & "  , CONVERT(VARCHAR, 店舗CD) AS 端末番号 "
            xSql = xSql & "  , 企業CD AS POS企業CD "
            xSql = xSql & "  , 0 AS 値引区分ﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 売上区分ﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層ﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ﾒﾆｭｰ別税ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 時間別税抜ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 時間別単品値引ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 時間別席料ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 時間別値引ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層別税ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層別単品値引ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層別席料ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層別値引ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ﾁｹｯﾄ税抜ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 個別取込ﾌﾗｸﾞ "
            xSql = xSql & "  , '' AS 個別企業受信ﾊﾟｽ "
            xSql = xSql & "  , 0 AS ﾃﾝﾎﾟｽﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS NECACT部門使用区分 "
            xSql = xSql & "  , 0 AS 時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS INOUT取込ﾌﾗｸﾞ "
            xSql = xSql & "  , '' AS ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD "
            xSql = xSql & "  , '' AS ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD "
            xSql = xSql & "  , '' AS ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称 "
            xSql = xSql & "  , 0 AS 営業日合算ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 店舗ﾒﾆｭｰ取込方法 "
            xSql = xSql & "  , '' AS 個別結果送信ﾒｰﾙｱﾄﾞﾚｽ "
            xSql = xSql & "  , 0 AS 上書ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS NEC合計値引401取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 時間別取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ﾒﾆｭｰ別取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層別取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 券売機設置台数 "
            xSql = xSql & "  , '' AS 営業開始時刻 "
            xSql = xSql & "  , 0 AS 営業時刻区分 "
            xSql = xSql & "  , 0 AS ｻｰﾊﾞ優先ﾌﾗｸﾞ "
            xSql = xSql & "  , '' AS 項目説明 "
            xSql = xSql & "  , 0 AS 時間別客層取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 0 AS 支払明細取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 0 AS 値引明細取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 0 AS ﾁｹｯﾄ売上取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 0 AS ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 0 AS 取消明細取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 0 AS 消費税端数処理 "
            xSql = xSql & "  , '' AS ﾕｰｻﾞID "
            xSql = xSql & "  , '' AS 更新日付  "
            xSql = xSql & "FROM M_ｼｽﾃﾑ連携企業変換 WITH(NOLOCK) "

        'M_端末番号企業店舗変換
        Case P_CON_POSTYPE_SHARP, P_CON_POSTYPE_FOODADDRESS
            xSql = xSql & " SELECT "
            xSql = xSql & "  ASPIT企業CD AS 企業CD "
            xSql = xSql & "  , ASPIT店舗CD AS 店舗CD "
            xSql = xSql & "  , POS種別 "
            xSql = xSql & "  , 端末番号 "
            xSql = xSql & "  , 0 AS POS企業CD "
            xSql = xSql & "  , 0 AS 値引区分ﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 売上区分ﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層ﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , ﾒﾆｭｰ税抜区分 AS ﾒﾆｭｰ別税ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ "
            xSql = xSql & "  , 時間別税抜区分 AS 時間別税抜ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 時間別単品値引ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 時間別席料ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 時間別値引ﾌﾗｸﾞ "
            xSql = xSql & "  , 客層別税抜区分 AS 客層別税ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層別単品値引ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層別席料ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層別値引ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ﾁｹｯﾄ税抜ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 個別取込ﾌﾗｸﾞ "
            xSql = xSql & "  , '' AS 個別企業受信ﾊﾟｽ "
            xSql = xSql & "  , 0 AS ﾃﾝﾎﾟｽﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS NECACT部門使用区分 "
            xSql = xSql & "  , 0 AS 時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS INOUT取込ﾌﾗｸﾞ "
            xSql = xSql & "  , '' AS ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD "
            xSql = xSql & "  , '' AS ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD "
            xSql = xSql & "  , '' AS ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称 "
            xSql = xSql & "  , 0 AS 営業日合算ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 店舗ﾒﾆｭｰ取込方法 "
            xSql = xSql & "  , '' AS 個別結果送信ﾒｰﾙｱﾄﾞﾚｽ "
            xSql = xSql & "  , 0 AS 上書ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS NEC合計値引401取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 時間別取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS ﾒﾆｭｰ別取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 客層別取込ﾌﾗｸﾞ "
            xSql = xSql & "  , 0 AS 券売機設置台数 "
            xSql = xSql & "  , '' AS 営業開始時刻 "
            xSql = xSql & "  , 0 AS 営業時刻区分 "
            xSql = xSql & "  , 0 AS ｻｰﾊﾞ優先ﾌﾗｸﾞ "
            xSql = xSql & "  , '' AS 項目説明 "
            xSql = xSql & "  , 0 AS 時間別客層取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 0 AS 支払明細取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 0 AS 値引明細取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 0 AS ﾁｹｯﾄ売上取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 0 AS ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 0 AS 取消明細取込ﾌﾗｸﾞ"
            xSql = xSql & "  , 消費税端数処理 "
            xSql = xSql & "  , ﾕｰｻﾞID "
            xSql = xSql & "  , 更新日付  "
            xSql = xSql & "FROM M_端末番号企業店舗変換 WITH(NOLOCK) "

        'M_NECIﾃﾞｰﾀ取込管理
        Case P_CON_POSTYPE_NECF1OLD
            xSql = xSql & " SELECT"
            xSql = xSql & "   企業CD"
            xSql = xSql & "   , 店舗CD"
            xSql = xSql & "   , " & P_CON_POSTYPE_NECF1OLD & " AS POS種別"
            xSql = xSql & "   , '' AS 端末番号"
            xSql = xSql & "   , 0 AS POS企業CD"
            xSql = xSql & "   , 値引区分ﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 売上区分ﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS 客層ﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾒﾆｭｰ別税ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ"
            xSql = xSql & "   , 時間別税ﾌﾗｸﾞ AS 時間別税抜ﾌﾗｸﾞ"
            xSql = xSql & "   , 時間別単品値引ﾌﾗｸﾞ"
            xSql = xSql & "   , 時間別席料ﾌﾗｸﾞ"
            xSql = xSql & "   , 時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ"
            xSql = xSql & "   , 時間別値引ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層別税ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層別単品値引ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層別席料ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層別値引ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS ﾁｹｯﾄ税抜ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS 個別取込ﾌﾗｸﾞ"
            xSql = xSql & "   , '' AS 個別企業受信ﾊﾟｽ"
            xSql = xSql & "   , 0 AS ﾃﾝﾎﾟｽﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS NECACT部門使用区分"
            xSql = xSql & "   , 0 AS 時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS INOUT取込ﾌﾗｸﾞ"
            xSql = xSql & "   , '' AS ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD"
            xSql = xSql & "   , '' AS ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD"
            xSql = xSql & "   , '' AS ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称"
            xSql = xSql & "   , 0 AS 営業日合算ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS 店舗ﾒﾆｭｰ取込方法"
            xSql = xSql & "   , '' AS 個別結果送信ﾒｰﾙｱﾄﾞﾚｽ"
            xSql = xSql & "   , 0 AS 上書ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS NEC合計値引401取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS 時間別取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS ﾒﾆｭｰ別取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS 客層別取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS 券売機設置台数"
            xSql = xSql & "   , '' AS 営業開始時刻"
            xSql = xSql & "   , 0 AS 営業時刻区分"
            xSql = xSql & "   , 0 AS ｻｰﾊﾞ優先ﾌﾗｸﾞ"
            xSql = xSql & "   , '' AS 項目説明"
            xSql = xSql & "   , 0 AS 時間別客層取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS 支払明細取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS 値引明細取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS ﾁｹｯﾄ売上取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS 取消明細取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS 消費税端数処理"
            xSql = xSql & "   , ﾕｰｻﾞID"
            xSql = xSql & "   , 更新日付 "
            xSql = xSql & " FROM M_NECIﾃﾞｰﾀ取込管理 WITH(NOLOCK) "
        
        'M_売上ﾃﾞｰﾀ取込管理
        Case Else
            xSql = xSql & " SELECT"
            xSql = xSql & "   企業CD"
            xSql = xSql & "   , 店舗CD"
            xSql = xSql & "   , POS種別"
            xSql = xSql & "   , 端末番号"
            xSql = xSql & "   , POS企業CD"
            xSql = xSql & "   , 値引区分ﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 売上区分ﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層ﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾒﾆｭｰ別税ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ"
            xSql = xSql & "   , 時間別税抜ﾌﾗｸﾞ"
            xSql = xSql & "   , 時間別単品値引ﾌﾗｸﾞ"
            xSql = xSql & "   , 時間別席料ﾌﾗｸﾞ"
            xSql = xSql & "   , 時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ"
            xSql = xSql & "   , 時間別値引ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層別税ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層別単品値引ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層別席料ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層別値引ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾁｹｯﾄ税抜ﾌﾗｸﾞ"
            xSql = xSql & "   , 個別取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 個別企業受信ﾊﾟｽ"
            xSql = xSql & "   , ﾃﾝﾎﾟｽﾌﾗｸﾞ"
            xSql = xSql & "   , NECACT部門使用区分"
            xSql = xSql & "   , 時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ"
            xSql = xSql & "   , INOUT取込ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD"
            xSql = xSql & "   , ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD"
            xSql = xSql & "   , ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称"
            xSql = xSql & "   , 営業日合算ﾌﾗｸﾞ"
            xSql = xSql & "   , 店舗ﾒﾆｭｰ取込方法"
            xSql = xSql & "   , 個別結果送信ﾒｰﾙｱﾄﾞﾚｽ"
            xSql = xSql & "   , 上書ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ"
            xSql = xSql & "   , NEC合計値引401取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 時間別取込ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾒﾆｭｰ別取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 客層別取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 券売機設置台数"
            xSql = xSql & "   , 営業開始時刻"
            xSql = xSql & "   , 営業時刻区分"
            xSql = xSql & "   , ｻｰﾊﾞ優先ﾌﾗｸﾞ"
            xSql = xSql & "   , 項目説明"
            xSql = xSql & "   , 時間別客層取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 支払明細取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 値引明細取込ﾌﾗｸﾞ"
            xSql = xSql & "   , ﾁｹｯﾄ売上取込ﾌﾗｸﾞ"
            xSql = xSql & "   , ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 取消明細取込ﾌﾗｸﾞ"
            xSql = xSql & "   , 0 AS 消費税端数処理"
            xSql = xSql & "   , ﾕｰｻﾞID"
            xSql = xSql & "   , 更新日付 "
            xSql = xSql & " FROM M_売上ﾃﾞｰﾀ取込管理 WITH(NOLOCK) "

    End Select

    cfGetSqlKanriByPosType = xSql

End Function
        
%>

<%
Function cfCreateSql_FourTablesUnionAll()
'************************************************************************
'*  関数名      : cfCreateSql_FourTablesUnionAll()
'*  機能概要    : M_ｼｽﾃﾑ連携企業変換、M_端末番号企業店舗変換、M_NECIﾃﾞｰﾀ取込管理、M_売上ﾃﾞｰﾀ取込管理のUNION
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    cfCreateSql_FourTablesUnionAll = ""

    Const P_CON_POSTYPE_CXD         = 3     'CXDネクスト（ｼｽﾃﾑ連携企業変換使用）
    Const P_CON_POSTYPE_SHARP       = 5     'SHARP（端末番号企業店舗変換使用）
    Const P_CON_POSTYPE_FOODADDRESS = 6     'フードアドレス（旧コムネット）（端末番号企業店舗変換使用）
    Const P_CON_POSTYPE_NECF1OLD    = 71    '旧NECF1（NECI使用）

    Dim xSql
    Dim xSqlCxd
    Dim xSqlTanmatsu
    Dim xSqlNeci
    Dim xSqlUriage

    xSqlCxd      = cfGetSqlKanriByPosType(P_CON_POSTYPE_CXD)
    xSqlTanmatsu = cfGetSqlKanriByPosType(P_CON_POSTYPE_SHARP)
    xSqlNeci     = cfGetSqlKanriByPosType(P_CON_POSTYPE_NECF1OLD)
    xSqlUriage   = cfGetSqlKanriByPosType(0)

    xSql = ""
    xSql = xSql & " ("
    xSql = xSql & xSqlCxd
    xSql = xSql & " UNION ALL "
    xSql = xSql & xSqlTanmatsu
    xSql = xSql & " UNION ALL "
    xSql = xSql & xSqlNeci
    xSql = xSql & " UNION ALL "
    xSql = xSql & xSqlUriage
    xSql = xSql & " ) " 

    cfCreateSql_FourTablesUnionAll = xSql
End Function
%>