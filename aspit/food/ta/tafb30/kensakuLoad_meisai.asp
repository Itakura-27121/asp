<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tafb30/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'*              : Rev 23.3.9  V2A9-419 iOS16・Android12対応(s-1161)ランクAB_No.28  by 川上
'************************************************************************

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If

    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apdateUriageDate            = apRequestDataMap.GetStr("dateUriageDate")
    apintTenpoIndex             = apRequestDataMap.GetInt("intTenpo",0)
    apintTenpoCd                = apRequestDataMap.GetInt("intTenpoCD",0)
    apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrCommentCreateDate		= apRequestDataMap.GetStrNullToDefault("strCommentCheckDate", cfSetDatetime())
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apintFcMode                 = apRequestDataMap.GetInt("idSelect_Common_Mode",G_CON_FC_MODE_NORMAL)
    apintTenpoKbn               = apRequestDataMap.GetInt("idSelect_Common_TenpoKubun",G_CON_TENPO_KBN_ALL)
    apstrKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apintGatsudoFlg             = apRequestDataMap.GetInt("intGatsudoFlg",0)
    apintKessanDay              = apRequestDataMap.GetStr("intKessanDay")
    apblnTenpoSelectDispFlg     = apRequestDataMap.GetInt("blnTenpoSelectDispFlg", 0)
    apblnMoveTo_UriageNipo      = apRequestDataMap.GetBool("hidblnMoveTo_UriageNipo")
    apblnHeitenTenpoFlg         = apRequestDataMap.GetBool("hidblnHeitenTenpoFlg")
    '▼コメント情報部関係
    apintCommentInfo_Hoko         = apRequestDataMap.GetInt("intCommentInfo_Hoko",0)
	aplngCommentInfo_NipoKigyoCD  = apRequestDataMap.GetLng("lngCommentInfo_NipoKigyoCD",0)
	apstrCommentInfo_NipoUserId   = apRequestDataMap.GetStr("strCommentInfo_NipoUserId")
	aplngCommentInfo_KaitoKigyoCD = apRequestDataMap.GetLng("lngCommentInfo_KaitoKigyoCD",0)
	apstrCommentInfo_KaitoUserId  = apRequestDataMap.GetStr("strCommentInfo_KaitoUserId")
	apstrCommentInfo_TourokuDate  = apRequestDataMap.GetStr("strCommentInfo_TourokuDate")	
	apintJotaiShiborikomi         = apRequestDataMap.GetInt("intJotaiShiborikomi",P_CON_JOTAI_SHIBORIKOMI_ALL)
	
	'--------------------------------------------------------
    ' 初期値設定
    '--------------------------------------------------------
    apintResultCode              = G_CON_RESULT_CODE_SUCCESSFUL
    apblnCategoryDataFlg         = False
    apblnUriateCommentExistsFlg  = False
    apblnUriageInfoInputKengen   = False
    apblnCommentInfoInputKengen  = False
    apintUpdate_UriageMeisaiFlg  = False

    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    If Not asMain_MeisaiSearch() Then
        If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
    End If
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing

Function asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Function asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
	asMain_MeisaiSearch = False
	Dim xIdx
    
    Call csMonitorLog("KensakuLoad_meisai.asp", "asMain_MeisaiSearch:BEGIN")
    
    '--------------------------------------------------------
    ' 企業CD、店舗CD、店舗名称取得 
    '--------------------------------------------------------    
    If Not afGetKigyoTenpoCD() Then
        Exit Function
    End If
    
    Select Case apstrSourceId
    Case ""
    '検索実行時
        '--------------------------------------------------------
        ' ユーザの売上情報入力権限判断
        '--------------------------------------------------------
        If Not afCheckUriageInfoInput_UserKengen() Then
            Exit Function
        End If
        
        '--------------------------------------------------------
        ' 売上情報部　記入者名取得
        '--------------------------------------------------------
        If Not afGetKinyusyaName() Then
            Exit Function
        End If
        
        '--------------------------------------------------------
        '週(開始日・終了日)、月(開始日・終了日)取得
        '--------------------------------------------------------
        If Not afGetWeekStart() Then
            Exit Function
        End If
        
        '--------------------------------------------------------
        ' 未来日チェック
        '--------------------------------------------------------
        If apdateUriageDate <= Left(cfSetDatetime(),10) Then
        
    	    '--------------------------------------------------------
            ' カテゴリの表示判断
            '--------------------------------------------------------
            If Not afGetDisplayCategory() Then
                Exit Function
            End If
            
            '--------------------------------------------------------
            ' 売上情報部　実績項目列数取得 (列数：apintJissekiKomoku_ColNum)
            '--------------------------------------------------------
            If Not afGetCategoryInfo_JissekiKomoku_ColNum() Then
                Exit Function
            End If
            
            '--------------------------------------------------------
            ' ワークテーブルの削除
            '--------------------------------------------------------
            If Not afDeleteWk() Then
                Exit Function
            End If
            
            For xIdx = 0 To aparrDispCategoryCnt - 1
                Select Case Cint(aparrDispCategory(0,xIdx))
                Case 0
                    '--------------------------------------------------------
        	        ' 売上情報部　カテゴリ情報(売上明細)取得
        	        '--------------------------------------------------------
        	        Call csMonitorLog("KensakuLoad_meisai.asp", "afGetCategoryInfo_UriageMeisai")
        	        If Not afGetCategoryInfo_UriageMeisai() Then
        	            Exit Function
        	        End If
        	        apintUpdate_UriageMeisaiFlg = True
                Case Else
                    '--------------------------------------------------------
        	        ' 売上情報部　カテゴリ情報(実績項目)取得
        	        '--------------------------------------------------------
        	        Call csMonitorLog("KensakuLoad_meisai.asp", "afGetCategoryInfo_JissekiKomoku")
        	        If Not afGetCategoryInfo_JissekiKomoku(Cint(aparrDispCategory(0,xIdx))) Then
        	            Exit Function
        	        End If
                End Select
            Next
        End If
        
        If apstrWkComType <> CON_TENPO Then
            '--------------------------------------------------------
            ' 売上情報部　ポータルコメント編集可否判断
            '--------------------------------------------------------
            If Not afGetPortalHonbuComment_HenshuFlg() Then
                Exit Function
            End If
        End If
        
        '--------------------------------------------------------
        ' 売上情報部　ポータルコメント取得
        '--------------------------------------------------------
        Call csMonitorLog("KensakuLoad_meisai.asp", "afGetPortalComment")
        If Not afGetPortalComment() Then
            Exit Function
        End If
        
        '--------------------------------------------------------
        ' 売上情報部　売上コメント取得
        '--------------------------------------------------------
        Call csMonitorLog("KensakuLoad_meisai.asp", "afGetUriageComment")
        If Not afGetUriageComment() Then
            Exit Function
        End If

        '--------------------------------------------------------
        ' コメント情報部　明細取得取得
        ' ※取得件数：apintCommentInfoInsertCnt、格納配列：apintCommentInfoInsert
        '--------------------------------------------------------
        Call csMonitorLog("KensakuLoad_meisai.asp", "afGetCommentInfo_Meisai")
        If Not afGetCommentInfo_Meisai(True) Then
            Exit Function
        End If
        
        '--------------------------------------------------------
        ' コメント情報部　回答者権限取得
        ' ※取得件数：aparrCommentInfoCnt、格納配列：aparrCommentInfo
        '--------------------------------------------------------
        If Not afGetCommentInfo_Kengen("", "") Then
            Exit Function
        End If
    
    End Select
    
    Call csMonitorLog("KensakuLoad_meisai.asp", "asMain_MeisaiSearch:END" & vbCrLf)

    asMain_MeisaiSearch = True
    
End Function

Function afCheckUriageInfoInput_UserKengen()
'************************************************************************
'*  関数名      : Function afCheckUriageInfoInput_UserKengen
'*  機能概要    : ユーザの売上情報入力権限判断
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
   Dim xblnTenpoFlg    '自店舗判断ﾌﾗｸﾞ(True:自店舗、False:他店舗)
   Dim xarrKengenTbl() '権限格納配列
   Dim xintKengenCnt   '権限取得件数
   Dim xIdx

    '--------------------------------------------------------
    ' 自店舗かどうか、チェック
    '--------------------------------------------------------
    If apintLogonTenpoCd = apintTenpoCd Then
        '自店舗
        xblnTenpoFlg = True
    Else
        xblnTenpoFlg = False
    End If

    '--------------------------------------------------------
    ' 売上情報入力権限の検索
    '--------------------------------------------------------
    If Not afSearchUserKengen(xarrKengenTbl, xintKengenCnt) Then
        Exit Function
    End If

    If xintKengenCnt = 0 Then
        '--------------------------------------------------------
        ' 未設定
        '--------------------------------------------------------
        If apstrWkComType = CON_HONBU Or apstrWkComType = CON_SV Then
        '本部・SVR
        '・売上情報入力権限あり・回答既読入力権限なし
            apblnUriageInfoInputKengen = True
            apblnCommentInfoInputKengen = False
        ElseIf xblnTenpoFlg Then
        '自店舗
        '・売上情報入力権限あり・回答既読入力権限なし
            apblnUriageInfoInputKengen = True
            apblnCommentInfoInputKengen = False
        Else
        '他店舗
        '・売上情報入力権限なし・回答既読入力権限なし
            apblnUriageInfoInputKengen = False
            apblnCommentInfoInputKengen = False
        End If
    Else
    'SQL_SUCCESS
        '--------------------------------------------------------
        ' 設定
        '--------------------------------------------------------
        For xIdx = 0 To Ubound(xarrKengenTbl,2)
            If CInt(xarrKengenTbl(0,xIdx)) = 1 Then
            '売上情報部入力権限
                apblnUriageInfoInputKengen = True
            Else
            '回答ｺﾒﾝﾄ入力権限
                apblnCommentInfoInputKengen = True
            End If
        Next
    End If

    afCheckUriageInfoInput_UserKengen = True
    
End Function

Function afSearchUserKengen(ByRef rarrKengenTbl, ByRef rintKengenCnt)
'************************************************************************
'*  関数名      : Function afSearchUserKengen
'*  機能概要    : ユーザごとの権限の検索
'*  引数        : rarrKengenTbl: 権限格納配列
'*              : rintKengenCnt: 権限取得件数
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afSearchUserKengen = False
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "   M_ﾌﾟﾛｸﾞﾗﾑ権限.権限項目設定明細区分"
	xSql = xSql & " FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 WITH (NOLOCK) "
	xSql = xSql & "   LEFT JOIN M_閲覧可能店舗 WITH (NOLOCK) "
	xSql = xSql & "     ON M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD = M_閲覧可能店舗.企業CD "
	xSql = xSql & "     AND M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID = M_閲覧可能店舗.ﾕｰｻﾞID "
	xSql = xSql & "   INNER JOIN M_ﾕｰｻﾞ "
	xSql = xSql & "     ON M_ﾕｰｻﾞ.企業CD = M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD "
	xSql = xSql & "    AND M_ﾕｰｻﾞ.ﾕｰｻﾞID = M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID "
	xSql = xSql & "   INNER JOIN M_店舗 "
	xSql = xSql & "     ON M_店舗.企業CD = M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD "
	xSql = xSql & " WHERE M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾌﾟﾛｸﾞﾗﾑID = 'tafb30' "
	xSql = xSql & "   AND M_ﾌﾟﾛｸﾞﾗﾑ権限.権限項目設定区分 = ? "
	xSql = xSql & "   AND M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD = ? "
	xSql = xSql & "   AND M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID = ? "
	Call xParameterList.AddNumeric(P_CON_KENGENSET_NIPO, 1, 0)	'権限項目設定区分…Numeric(1, 0)
	Call xParameterList.AddNumeric(aplngAllLogonKigyoCd, 8, 0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)			'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
	xSql = xSql & "   AND CASE WHEN M_ﾌﾟﾛｸﾞﾗﾑ権限.参照店舗区分 = 0 THEN M_ﾕｰｻﾞ.企業CD  "
	xSql = xSql & "         WHEN M_ﾌﾟﾛｸﾞﾗﾑ権限.参照店舗区分 = 1 THEN M_閲覧可能店舗.権限対象企業CD "
	xSql = xSql & "         WHEN M_ﾌﾟﾛｸﾞﾗﾑ権限.参照店舗区分 = 2 THEN M_店舗.企業CD "
	xSql = xSql & "         WHEN M_ﾌﾟﾛｸﾞﾗﾑ権限.参照店舗区分 = 9 THEN M_ﾌﾟﾛｸﾞﾗﾑ権限.権限対象企業CD   "
	xSql = xSql & "         END = ? "
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
	xSql = xSql & "   AND CASE WHEN M_ﾌﾟﾛｸﾞﾗﾑ権限.参照店舗区分 = 0 THEN M_ﾕｰｻﾞ.店舗CD "
	xSql = xSql & "         WHEN M_ﾌﾟﾛｸﾞﾗﾑ権限.参照店舗区分 = 1 THEN M_閲覧可能店舗.権限対象店舗CD "
	xSql = xSql & "         WHEN M_ﾌﾟﾛｸﾞﾗﾑ権限.参照店舗区分 = 2 THEN M_店舗.店舗CD  "
	xSql = xSql & "         WHEN M_ﾌﾟﾛｸﾞﾗﾑ権限.参照店舗区分 = 9 THEN M_ﾌﾟﾛｸﾞﾗﾑ権限.権限対象店舗CD "
	xSql = xSql & "         END = ? "
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)

	xSql = xSql & " UNION "
	xSql = xSql & " SELECT "
	xSql = xSql & "     M_ﾌﾟﾛｸﾞﾗﾑ権限.権限項目設定明細区分"
	xSql = xSql & "  FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 WITH (NOLOCK) "
	xSql = xSql & " INNER JOIN M_権限ｸﾞﾙｰﾌﾟ関連付け WITH(NOLOCK) "
	xSql = xSql & "    ON M_ﾌﾟﾛｸﾞﾗﾑ権限.権限対象企業CD = M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD "
	xSql = xSql & "   AND M_ﾌﾟﾛｸﾞﾗﾑ権限.権限ｸﾞﾙｰﾌﾟCD = M_権限ｸﾞﾙｰﾌﾟ関連付け.権限ｸﾞﾙｰﾌﾟCD_ﾌﾟﾛｸﾞﾗﾑ制御 "
	xSql = xSql & "  LEFT JOIN M_閲覧可能店舗 WITH (NOLOCK) "
	xSql = xSql & "    ON M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD = M_閲覧可能店舗.企業CD "
	xSql = xSql & "   AND M_権限ｸﾞﾙｰﾌﾟ関連付け.権限ｸﾞﾙｰﾌﾟCD_ﾌﾟﾛｸﾞﾗﾑ制御 = M_閲覧可能店舗.権限ｸﾞﾙｰﾌﾟCD "
	xSql = xSql & " INNER JOIN M_ﾕｰｻﾞ "
	xSql = xSql & "    ON M_ﾕｰｻﾞ.企業CD = M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD "
	xSql = xSql & "   AND M_ﾕｰｻﾞ.ﾕｰｻﾞID = M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞID "
	xSql = xSql & " INNER JOIN M_店舗 "
	xSql = xSql & "    ON M_店舗.企業CD = M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD "
	xSql = xSql & " WHERE M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾌﾟﾛｸﾞﾗﾑID = 'tafb30' "
	xSql = xSql & "   AND M_ﾌﾟﾛｸﾞﾗﾑ権限.権限項目設定区分 = ? "
	xSql = xSql & "   AND M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD = ? "
	xSql = xSql & "   AND M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞID = ?"
	Call xParameterList.AddNumeric(P_CON_KENGENSET_NIPO, 1, 0)	'権限項目設定区分…Numeric(1, 0)
	Call xParameterList.AddNumeric(aplngAllLogonKigyoCd, 8, 0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)			'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
	xSql = xSql & "   AND CASE WHEN M_ﾌﾟﾛｸﾞﾗﾑ権限.参照店舗区分 = 0 THEN M_ﾕｰｻﾞ.企業CD "
	xSql = xSql & "         WHEN M_ﾌﾟﾛｸﾞﾗﾑ権限.参照店舗区分 = 1 THEN M_閲覧可能店舗.権限対象企業CD "
	xSql = xSql & "         WHEN M_ﾌﾟﾛｸﾞﾗﾑ権限.参照店舗区分 = 2 THEN M_店舗.企業CD "
	xSql = xSql & "         WHEN M_ﾌﾟﾛｸﾞﾗﾑ権限.参照店舗区分 = 9 THEN M_ﾌﾟﾛｸﾞﾗﾑ権限.権限対象企業CD "
	xSql = xSql & "         END = ? "
	xSql = xSql & "   AND CASE WHEN M_ﾌﾟﾛｸﾞﾗﾑ権限.参照店舗区分 = 0 THEN M_ﾕｰｻﾞ.店舗CD "
	xSql = xSql & "         WHEN M_ﾌﾟﾛｸﾞﾗﾑ権限.参照店舗区分 = 1 THEN M_閲覧可能店舗.権限対象店舗CD "
	xSql = xSql & "         WHEN M_ﾌﾟﾛｸﾞﾗﾑ権限.参照店舗区分 = 2 THEN M_店舗.店舗CD "
	xSql = xSql & "         WHEN M_ﾌﾟﾛｸﾞﾗﾑ権限.参照店舗区分 = 9 THEN M_ﾌﾟﾛｸﾞﾗﾑ権限.権限対象店舗CD "
	xSql = xSql & "         END = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)
	xSql = xSql & "   AND NOT EXISTS( "
	xSql = xSql & "           SELECT"
	xSql = xSql & "             M_ﾌﾟﾛｸﾞﾗﾑ権限.権限項目設定区分"
	xSql = xSql & "           FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 WITH (NOLOCK) "
	xSql = xSql & "             LEFT JOIN M_閲覧可能店舗 WITH (NOLOCK) "
	xSql = xSql & "               ON M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD = M_閲覧可能店舗.企業CD "
	xSql = xSql & "               AND M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID = M_閲覧可能店舗.ﾕｰｻﾞID "
	xSql = xSql & "           WHERE M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾌﾟﾛｸﾞﾗﾑID = 'tafb30' "
	xSql = xSql & "             AND M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD = ? "
	xSql = xSql & "             AND M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID = ? "
	xSql = xSql & "             AND EXISTS ("
	xSql = xSql & "                 SELECT * "
	xSql = xSql & "                   FROM M_ﾕｰｻﾞ WITH(NOLOCK) "
	xSql = xSql & "                  WHERE M_ﾕｰｻﾞ.企業CD = M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD "
	xSql = xSql & "                    AND M_ﾕｰｻﾞ.ﾕｰｻﾞID = M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID ) "
	xSql = xSql & "             AND EXISTS ("
	xSql = xSql & "                 SELECT * "
	xSql = xSql & "                   FROM M_店舗 WITH(NOLOCK) "
	xSql = xSql & "                  WHERE M_店舗.企業CD = M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD  ) "
	Call xParameterList.AddNumeric(aplngAllLogonKigyoCd, 8, 0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)			'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
	xSql = xSql & "         ) "

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, rintKengenCnt, rarrKengenTbl, "afSearchUserKengen(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
        Case SQL_NG
            Set xParameterList = Nothing
            Exit Function
        Case SQL_DATA_NONE
            rintKengenCnt = 0
    End Select
    
    Set xParameterList = Nothing
    afSearchUserKengen = True
    
End Function

Function afGetKinyusyaName()
'************************************************************************
'*  関数名      : Function afGetKinyusyaName
'*  機能概要    : 売上情報部　記入者名取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    
    afGetKinyusyaName = False 
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "    記入者名.ﾕｰｻﾞ名 "
    xSql = xSql & "    ,記入者名.企業CD "
    xSql = xSql & "    ,記入者名.ﾕｰｻﾞID "
    xSql = xSql & "    ,記入者名.優先順位 "
    xSql = xSql & "    ,記入者名.更新日付 "
    xSql = xSql & " FROM ( "
    xSql = xSql & "     SELECT "
    xSql = xSql & "          CASE WHEN ISNULL(M_ﾕｰｻﾞ.ﾕｰｻﾞ名, '') = '' "
    xSql = xSql & "          THEN M_ﾕｰｻﾞ.企業名称 + '　' + M_ﾕｰｻﾞ.店舗名称 "
    xSql = xSql & "          ELSE M_ﾕｰｻﾞ.ﾕｰｻﾞ名 "
    xSql = xSql & "          END ﾕｰｻﾞ名 "
    xSql = xSql & "       , A_営業日報_ﾍｯﾀﾞｰF.記入者企業CD 企業CD "
    xSql = xSql & "       , A_営業日報_ﾍｯﾀﾞｰF.記入者ﾕｰｻﾞID ﾕｰｻﾞID "
    xSql = xSql & "       , 1 AS 優先順位 "
    xSql = xSql & "       , A_営業日報_ﾍｯﾀﾞｰF.更新日付 "
    xSql = xSql & "     FROM A_営業日報_ﾍｯﾀﾞｰF WITH(NOLOCK) "
    xSql = xSql & "     INNER JOIN M_ﾕｰｻﾞ WITH(NOLOCK) "
    xSql = xSql & "         ON A_営業日報_ﾍｯﾀﾞｰF.記入者ﾕｰｻﾞID = M_ﾕｰｻﾞ.ﾕｰｻﾞID "
    xSql = xSql & "        AND A_営業日報_ﾍｯﾀﾞｰF.記入者企業CD = M_ﾕｰｻﾞ.企業CD "
    xSql = xSql & "     WHERE A_営業日報_ﾍｯﾀﾞｰF.企業CD = ? "
    xSql = xSql & "       AND A_営業日報_ﾍｯﾀﾞｰF.店舗CD = ? "
    xSql = xSql & "       AND A_営業日報_ﾍｯﾀﾞｰF.売上日 = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
    xSql = xSql & "   UNION ALL "
    xSql = xSql & "     SELECT "
    xSql = xSql & "          CASE WHEN ISNULL(M_利用停止ﾕｰｻﾞ.ﾕｰｻﾞ名, '') = '' "
    xSql = xSql & "          THEN M_利用停止ﾕｰｻﾞ.企業名称 + '　' + M_利用停止ﾕｰｻﾞ.店舗名称 "
    xSql = xSql & "          ELSE M_利用停止ﾕｰｻﾞ.ﾕｰｻﾞ名 "
    xSql = xSql & "          END ﾕｰｻﾞ名 "
    xSql = xSql & "       , A_営業日報_ﾍｯﾀﾞｰF.記入者企業CD 企業CD "
    xSql = xSql & "       , A_営業日報_ﾍｯﾀﾞｰF.記入者ﾕｰｻﾞID ﾕｰｻﾞID "
    xSql = xSql & "       , 2 AS 優先順位 "
    xSql = xSql & "       , A_営業日報_ﾍｯﾀﾞｰF.更新日付 "
    xSql = xSql & "     FROM A_営業日報_ﾍｯﾀﾞｰF WITH(NOLOCK) "
    xSql = xSql & "     INNER JOIN M_利用停止ﾕｰｻﾞ WITH(NOLOCK) "
    xSql = xSql & "         ON A_営業日報_ﾍｯﾀﾞｰF.記入者ﾕｰｻﾞID = M_利用停止ﾕｰｻﾞ.ﾕｰｻﾞID "
    xSql = xSql & "        AND A_営業日報_ﾍｯﾀﾞｰF.記入者企業CD = M_利用停止ﾕｰｻﾞ.企業CD "
    xSql = xSql & "     WHERE A_営業日報_ﾍｯﾀﾞｰF.企業CD = ? "
    xSql = xSql & "       AND A_営業日報_ﾍｯﾀﾞｰF.店舗CD = ? "
    xSql = xSql & "       AND A_営業日報_ﾍｯﾀﾞｰF.売上日 = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
    xSql = xSql & "   UNION ALL "
    xSql = xSql & "     SELECT "
    xSql = xSql & "          CASE WHEN ISNULL(M_ﾕｰｻﾞ.ﾕｰｻﾞ名, '') = '' "
    xSql = xSql & "          THEN M_ﾕｰｻﾞ.企業名称 + '　' + M_ﾕｰｻﾞ.店舗名称 "
    xSql = xSql & "          ELSE M_ﾕｰｻﾞ.ﾕｰｻﾞ名 "
    xSql = xSql & "          END ﾕｰｻﾞ名 "
    xSql = xSql & "       , M_ﾕｰｻﾞ.企業CD "
    xSql = xSql & "       , M_ﾕｰｻﾞ.ﾕｰｻﾞID "
    xSql = xSql & "       , 3 AS 優先順位 "
    xSql = xSql & "       , '' AS 更新日付 "
    xSql = xSql & "     FROM M_ﾕｰｻﾞ WITH(NOLOCK) "
    xSql = xSql & "     WHERE M_ﾕｰｻﾞ.ﾕｰｻﾞID = ? "
    xSql = xSql & "       AND 企業CD = ? "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)       'ﾕｰｻﾞID, Numeric(8,0)
    Call xParameterList.AddNumeric(aplngAllLogonKigyoCd, 8, 0)   '企業CD, Numeric(8,0)
    xSql = xSql & "   ) 記入者名 "
    xSql = xSql & " ORDER BY "
    xSql = xSql & "   優先順位 "
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKinyusyaName(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG, SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
        apstrKinyusyaName             = xTempTbl(0,0)
        apstrUpdateDate               = xTempTbl(4,0)
        If xTempTbl(3,0) = "1" Or  xTempTbl(3,0) = "2" THen
            apblnNipoInputFlg = True
        Else
            apblnNipoInputFlg = False
        End If
    End Select
    
    Set xParameterList = Nothing
    afGetKinyusyaName = True
    
End Function

Function afGetPortalHonbuComment_HenshuFlg()
'************************************************************************
'*  関数名      : Function afGetPortalHonbuComment_HenshuFlg
'*  機能概要    : 売上情報部　ポータルコメント編集可否判断
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    
    afGetPortalHonbuComment_HenshuFlg = False 
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT コメント入力 "
    xSql = xSql & "   FROM M_売上基本 WITH(NOLOCK) "
    xSql = xSql & "  WHERE 企業CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			            '企業CD, Numeric(8,0)

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetPortalHonbuComment_HenshuFlg(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        apintResultCode = P_CON_RESULT_CODE_NO_DATA_URIAGE
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
        Select Case Cint(xTempTbl(0,0))
            Case 0
                If apintFcMode = G_CON_FC_MODE_SVR Then
                    apblnHonbuCommentFlg = False
                Else
                    apblnHonbuCommentFlg = True
                End If
            Case 1
            	If apintFcMode = G_CON_FC_MODE_SVR Then
                    apblnHonbuCommentFlg = True
                Else
                    apblnHonbuCommentFlg = False
                End If
            Case Else
            	apblnHonbuCommentFlg = False
        End Select
    End Select
    
    Set xParameterList = Nothing
    afGetPortalHonbuComment_HenshuFlg = True
    
End Function

Function afGetPortalComment()
'************************************************************************
'*  関数名      : Function afGetPortalComment
'*  機能概要    : 売上情報部　ポータルコメント取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    
    afGetPortalComment = False 
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT IsNull(本部ｺﾒﾝﾄ,'') "
    xSql = xSql & "       ,IsNull(店舗ｺﾒﾝﾄ,'') "
    xSql = xSql & "   FROM A_日別ｺﾒﾝﾄF WITH(NOLOCK) "
	xSql = xSql & "  WHERE A_日別ｺﾒﾝﾄF.売上日 = ? "
	xSql = xSql & "    AND A_日別ｺﾒﾝﾄF.企業CD = ? "
	xSql = xSql & "    AND A_日別ｺﾒﾝﾄF.店舗CD = ? "
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, aparrPortalComment, "afGetPortalComment(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
    	ReDim aparrPortalComment(1,0)
        aparrPortalComment(0,0) = "" '本部ｺﾒﾝﾄ
        aparrPortalComment(1,0) = "" '店舗ｺﾒﾝﾄ
    End Select
    
    Set xParameterList = Nothing
    afGetPortalComment = True
    
End Function

Function afGetUriageComment()
'************************************************************************
'*  関数名      : Function afGetUriageComment
'*  機能概要    : 売上情報部　売上コメント取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xIdx
    
    afGetUriageComment = False     
    
    '--------------------------------------------------------
    ' 売上情報部　売上コメントのコメント設定(ヘッダー)取得
    '--------------------------------------------------------
    If Not afGetUriageCommentHeadder() Then
        Exit Function
    End If
    
    If apblnUriateCommentExistsFlg Then
        For xIdx = 1 To 3
            '--------------------------------------------------------
            ' 売上情報部　売上コメント(コメント内容)取得
            '--------------------------------------------------------
            If Not afInsertWK_UriageCommentTable(xIdx) Then
                Exit Function
            End If
        Next

        '--------------------------------------------------------
        ' 売上情報部　売上コメント(コメント内容)取得
        '--------------------------------------------------------
        If Not afGetUriageCommentTable() Then
            Exit Function
        End If
    End If

    afGetUriageComment = True
    
End Function

Function afGetUriageCommentHeadder()
'************************************************************************
'*  関数名      : Function afGetUriageCommentHeadder
'*  機能概要    : 売上情報部　売上コメント(ヘッダー)取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    
    afGetUriageCommentHeadder = False
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "   行区分"
    xSql = xSql & "  ,ｺﾒﾝﾄﾀｲﾄﾙ "
    xSql = xSql & "  ,表示順  "
    xSql = xSql & "  FROM M_営業日報_ｺﾒﾝﾄ設定 WITH(NOLOCK) "
    xSql = xSql & " WHERE 企業CD = CASE WHEN EXISTS ( "
    xSql = xSql & "                     SELECT 企業CD "
    xSql = xSql & "                       FROM M_営業日報_ｺﾒﾝﾄ設定 "
    xSql = xSql & "                      WHERE 企業CD = ?) "
    xSql = xSql & "                THEN ? ELSE 0 END "
    xSql = xSql & "   AND 列区分 = 0 "
    xSql = xSql & "   AND 表示制御ﾌﾗｸﾞ = 1 "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    xSql = xSql & " ORDER BY 表示順 "
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, aparrUriateComment_RowName, "afGetUriageCommentHeadder(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase aparrUriateComment_RowName
    Case Else
        'SQL_SUCCESS
        apblnUriateCommentExistsFlg = True
    End Select
    
    Set xParameterList = Nothing
    afGetUriageCommentHeadder = True
    
End Function





Function afInsertWK_UriageCommentTable(ByVal vColKbn)
'************************************************************************
'*  関数名      : Function afInsertWK_UriageCommentTable
'*  機能概要    : 売上コメント情報をワークに登録
'*  引数        : vColKbn : 列区分
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    
    afInsertWK_UriageCommentTable = False     
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = xSql & ""
    Select Case CInt(vColKbn)
        Case P_CON_COLKBN_DAY
            xSql = xSql & " INSERT INTO WTA_営業日報_ｺﾒﾝﾄ_日F "
        Case P_CON_COLKBN_WEEK
            xSql = xSql & " INSERT INTO WTA_営業日報_ｺﾒﾝﾄ_週F "
        Case P_CON_COLKBN_MONTH
            xSql = xSql & " INSERT INTO WTA_営業日報_ｺﾒﾝﾄ_月F "
    End Select
    xSql = xSql & "        ( "
    xSql = xSql & "       SESSIONID"
    xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , ｻｰﾊﾞｰ名"
    xSql = xSql & "     , 企業CD"
    xSql = xSql & "     , 店舗CD"
    Select Case CInt(vColKbn)
        Case P_CON_COLKBN_DAY
            xSql = xSql & "     , 売上日"
        Case P_CON_COLKBN_WEEK
            xSql = xSql & "     , 週開始日"
            xSql = xSql & "     , 週終了日"
        Case P_CON_COLKBN_MONTH
            xSql = xSql & "     , 月開始日"
            xSql = xSql & "     , 月終了日"
    End Select
    xSql = xSql & "     , ｺﾒﾝﾄ1"
    xSql = xSql & "     , ｺﾒﾝﾄ2"
    xSql = xSql & "     , ｺﾒﾝﾄ3"
    xSql = xSql & "     , ｺﾒﾝﾄ4"
    xSql = xSql & "     , ｺﾒﾝﾄ5"
    xSql = xSql & "     , ｺﾒﾝﾄ6"
    xSql = xSql & "        ) "
    xSql = xSql & " SELECT"
    xSql = xSql & "     ?"
    xSql = xSql & "   , ?"
    xSql = xSql & "   , ?"
    xSql = xSql & "   , ?"
    xSql = xSql & "   , ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバ名, varchar(19)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD, Numeric(4,0)
    Select Case CInt(vColKbn)
        Case P_CON_COLKBN_DAY
            xSql = xSql & "   , ?"
            Call xParameterList.AddVarchar(apdateUriageDate, 10)     '売上日, varchar(10)
        Case P_CON_COLKBN_WEEK
            xSql = xSql & "   , ?"
            xSql = xSql & "   , ?"
            Call xParameterList.AddVarchar(apstrStartDay_Week, 10)   '週開始日, varchar(10)
            Call xParameterList.AddVarchar(apstrEndDay_Week, 10)     '週終了日, varchar(10)
        Case P_CON_COLKBN_MONTH
            xSql = xSql & "   , ?"
            xSql = xSql & "   , ?"
            Call xParameterList.AddVarchar(apstrStartDay_Month, 10)  '月開始日, varchar(10)
            Call xParameterList.AddVarchar(apstrEndDay_Month, 10)    '月終了日, varchar(10)
    End Select
    xSql = xSql & "   , IsNull(ｺﾒﾝﾄF.ｺﾒﾝﾄ1, '')"
    xSql = xSql & "   , IsNull(ｺﾒﾝﾄF.ｺﾒﾝﾄ2, '')"
    xSql = xSql & "   , IsNull(ｺﾒﾝﾄF.ｺﾒﾝﾄ3, '')"
    xSql = xSql & "   , IsNull(ｺﾒﾝﾄF.ｺﾒﾝﾄ4, '')"
    xSql = xSql & "   , IsNull(ｺﾒﾝﾄF.ｺﾒﾝﾄ5, '')"
    xSql = xSql & "   , IsNull(ｺﾒﾝﾄF.ｺﾒﾝﾄ6, '')"
    xSql = xSql & " FROM M_営業日報_ｺﾒﾝﾄ設定 ｺﾒﾝﾄ設定 WITH(NOLOCK) "
    Select Case CInt(vColKbn)
        Case P_CON_COLKBN_DAY
            xSql = xSql & "   LEFT JOIN A_営業日報_ｺﾒﾝﾄ_日F ｺﾒﾝﾄF WITH(NOLOCK) "
            xSql = xSql & "     ON ｺﾒﾝﾄF.企業CD = ? "
            xSql = xSql & "    AND ｺﾒﾝﾄF.店舗CD = ? "
            xSql = xSql & "    AND ｺﾒﾝﾄF.売上日 = ? "
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
            Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)
            Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
        Case P_CON_COLKBN_WEEK
            xSql = xSql & "   LEFT JOIN A_営業日報_ｺﾒﾝﾄ_週F ｺﾒﾝﾄF WITH(NOLOCK) "
            xSql = xSql & "     ON ｺﾒﾝﾄF.企業Cd = ? "
            xSql = xSql & "    AND ｺﾒﾝﾄF.店舗CD = ? "
            xSql = xSql & "    AND ｺﾒﾝﾄF.週開始日 = ? "
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
            Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)
            Call xParameterList.AddVarchar(apstrStartDay_Week, 10)  '週開始日, varchar(10)
        Case P_CON_COLKBN_MONTH
            xSql = xSql & "   LEFT JOIN A_営業日報_ｺﾒﾝﾄ_月F ｺﾒﾝﾄF WITH(NOLOCK) "
            xSql = xSql & "     ON ｺﾒﾝﾄF.企業Cd = ? "
            xSql = xSql & "    AND ｺﾒﾝﾄF.店舗CD = ? "
            xSql = xSql & "    AND ｺﾒﾝﾄF.月開始日 = ? "
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
            Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)
            Call xParameterList.AddVarchar(apstrStartDay_Month, 10) '月開始日, varchar(10)
    End Select
    xSql = xSql & " WHERE ｺﾒﾝﾄ設定.企業CD = CASE WHEN EXISTS ( "
    xSql = xSql & "                     SELECT 企業CD "
    xSql = xSql & "                       FROM M_営業日報_ｺﾒﾝﾄ設定 "
    xSql = xSql & "                      WHERE 企業CD = ?) "
    xSql = xSql & "                THEN ? ELSE 0 END "
    xSql = xSql & "   AND ｺﾒﾝﾄ設定.列区分 = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(vColKbn, 1, 0)           '列区分, Numeric(1,0)
    xSql = xSql & " ORDER BY 表示順 "
    
     If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afInsertWK_UriageCommentTable(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    afInsertWK_UriageCommentTable = True
    
End Function

Function afGetUriageCommentTable()
'************************************************************************
'*  関数名      : Function afGetUriageCommentTable
'*  機能概要    : 売上情報部取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    
    afGetUriageCommentTable = False     
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = xSql & ""
    xSql = xSql & " SELECT"
    xSql = xSql & "     ｺﾒﾝﾄ設定.列区分"
    xSql = xSql & "   , ｺﾒﾝﾄ設定.行区分"
    xSql = xSql & "   , ｺﾒﾝﾄ設定.表示順"
    xSql = xSql & "   , ｺﾒﾝﾄ設定.ｺﾒﾝﾄﾀｲﾄﾙ"
    xSql = xSql & "   , 日F.ｺﾒﾝﾄ1"
    xSql = xSql & "   , 日F.ｺﾒﾝﾄ2"
    xSql = xSql & "   , 日F.ｺﾒﾝﾄ3"
    xSql = xSql & "   , 日F.ｺﾒﾝﾄ4"
    xSql = xSql & "   , 日F.ｺﾒﾝﾄ5"
    xSql = xSql & "   , 日F.ｺﾒﾝﾄ6"
    xSql = xSql & " FROM M_営業日報_ｺﾒﾝﾄ設定 ｺﾒﾝﾄ設定 WITH(NOLOCK) "
    xSql = xSql & "   LEFT JOIN WTA_営業日報_ｺﾒﾝﾄ_日F 日F WITH(NOLOCK) "
    xSql = xSql & "     ON 日F.SESSIONID  = ? "
    xSql = xSql & "    AND 日F.作成日時   = ? "
    xSql = xSql & "    AND 日F.ｻｰﾊﾞｰ名    = ? "
    xSql = xSql & "    AND 日F.企業CD = ? "
    xSql = xSql & "    AND 日F.店舗CD = ? "
    xSql = xSql & "    AND 日F.売上日 = ? "
    xSql = xSql & " WHERE ｺﾒﾝﾄ設定.企業CD = CASE WHEN EXISTS ( "
    xSql = xSql & "                     SELECT 企業CD "
    xSql = xSql & "                       FROM M_営業日報_ｺﾒﾝﾄ設定 "
    xSql = xSql & "                      WHERE 企業CD = ?) "
    xSql = xSql & "                THEN ? ELSE 0 END "
    xSql = xSql & "   AND ｺﾒﾝﾄ設定.表示制御ﾌﾗｸﾞ = 1 "
    xSql = xSql & "   AND ｺﾒﾝﾄ設定.列区分 = 1 "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)   'サーバ名, varchar(19)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)
    Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    xSql = xSql & " UNION "
    xSql = xSql & " SELECT"
    xSql = xSql & "     ｺﾒﾝﾄ設定.列区分"
    xSql = xSql & "   , ｺﾒﾝﾄ設定.行区分"
    xSql = xSql & "   , ｺﾒﾝﾄ設定.表示順"
    xSql = xSql & "   , ｺﾒﾝﾄ設定.ｺﾒﾝﾄﾀｲﾄﾙ"
    xSql = xSql & "   , 週F.ｺﾒﾝﾄ1"
    xSql = xSql & "   , 週F.ｺﾒﾝﾄ2"
    xSql = xSql & "   , 週F.ｺﾒﾝﾄ3"
    xSql = xSql & "   , 週F.ｺﾒﾝﾄ4"
    xSql = xSql & "   , 週F.ｺﾒﾝﾄ5"
    xSql = xSql & "   , 週F.ｺﾒﾝﾄ6"
    xSql = xSql & " FROM M_営業日報_ｺﾒﾝﾄ設定 ｺﾒﾝﾄ設定 WITH(NOLOCK) "
    xSql = xSql & "   LEFT JOIN WTA_営業日報_ｺﾒﾝﾄ_週F 週F WITH(NOLOCK) "
    xSql = xSql & "     ON 週F.SESSIONID  = ? "
    xSql = xSql & "    AND 週F.作成日時   = ? "
    xSql = xSql & "    AND 週F.ｻｰﾊﾞｰ名    = ? "
    xSql = xSql & "    AND 週F.企業Cd = ? "
    xSql = xSql & "    AND 週F.店舗CD = ? "
    xSql = xSql & "    AND 週F.週開始日 = ? "
    xSql = xSql & " WHERE ｺﾒﾝﾄ設定.企業CD = CASE WHEN EXISTS ( "
    xSql = xSql & "                     SELECT 企業CD "
    xSql = xSql & "                       FROM M_営業日報_ｺﾒﾝﾄ設定 "
    xSql = xSql & "                      WHERE 企業CD = ?) "
    xSql = xSql & "                THEN ? ELSE 0 END "
    xSql = xSql & "   AND ｺﾒﾝﾄ設定.表示制御ﾌﾗｸﾞ = 1 "
    xSql = xSql & "   AND ｺﾒﾝﾄ設定.列区分 = 2 "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)   'サーバ名, varchar(19)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)
    Call xParameterList.AddVarchar(apstrStartDay_Week, 10)  '週開始日, varchar(10)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    xSql = xSql & " UNION "
    xSql = xSql & " SELECT"
    xSql = xSql & "     ｺﾒﾝﾄ設定.列区分"
    xSql = xSql & "   , ｺﾒﾝﾄ設定.行区分"
    xSql = xSql & "   , ｺﾒﾝﾄ設定.表示順"
    xSql = xSql & "   , ｺﾒﾝﾄ設定.ｺﾒﾝﾄﾀｲﾄﾙ"
    xSql = xSql & "   , 月F.ｺﾒﾝﾄ1"
    xSql = xSql & "   , 月F.ｺﾒﾝﾄ2"
    xSql = xSql & "   , 月F.ｺﾒﾝﾄ3"
    xSql = xSql & "   , 月F.ｺﾒﾝﾄ4"
    xSql = xSql & "   , 月F.ｺﾒﾝﾄ5"
    xSql = xSql & "   , 月F.ｺﾒﾝﾄ6"
    xSql = xSql & " FROM M_営業日報_ｺﾒﾝﾄ設定 ｺﾒﾝﾄ設定 WITH(NOLOCK) "
    xSql = xSql & "   LEFT JOIN WTA_営業日報_ｺﾒﾝﾄ_月F 月F WITH(NOLOCK) "
    xSql = xSql & "     ON 月F.SESSIONID  = ? "
    xSql = xSql & "    AND 月F.作成日時   = ? "
    xSql = xSql & "    AND 月F.ｻｰﾊﾞｰ名    = ? "
    xSql = xSql & "    AND 月F.企業Cd = ? "
    xSql = xSql & "    AND 月F.店舗CD = ? "
    xSql = xSql & "    AND 月F.月開始日 = ? "
    xSql = xSql & " WHERE ｺﾒﾝﾄ設定.企業CD = CASE WHEN EXISTS ( "
    xSql = xSql & "                     SELECT 企業CD "
    xSql = xSql & "                       FROM M_営業日報_ｺﾒﾝﾄ設定 "
    xSql = xSql & "                      WHERE 企業CD = ?) "
    xSql = xSql & "                THEN ? ELSE 0 END "
    xSql = xSql & "   AND ｺﾒﾝﾄ設定.表示制御ﾌﾗｸﾞ = 1 "
    xSql = xSql & "   AND ｺﾒﾝﾄ設定.列区分 = 3 "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)   'サーバ名, varchar(19)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)
    Call xParameterList.AddVarchar(apstrStartDay_Month, 10) '月開始日, varchar(10)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    xSql = xSql & " ORDER BY 表示順 "

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, aparrUriageComment, "afGetUriageCommentTable(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase aparrUriageComment
        apblnUriateCommentExistsFlg = False
    End Select
    
    Set xParameterList = Nothing
    afGetUriageCommentTable = True
    
End Function

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
<div class="clearfix">
    <div class="divKensakuJyoken left" style="margin-top:15px;">
       <%'[検索条件部]%>
       <% Call asCreateHtml_KensakuJokenInfo_MeisaiSearch() %>
    </div>
</div>

<div id="divResult_MeisaiSearch" style="width:1000px;">
    <div id="UriageInfoBlock"  class="clearfix">
       <%'[売上情報部]%>
       <% Call asCreateHtml_UriageInfo_MeisaiSearch_Result() %>
   </div>
   
   <div id="CommentInfoLoadBlock" style="width:1000px;">
       <%If apintCommentInfoInsertCnt <> 0 And apblnNipoInputFlg Then
           '[コメント情報部]
           Call asCreateHtml_CommentInfo()
       End If%>
   </div>
</div>
    <input type="hidden" id="hidMeisaiSearchResult" value="0" />
    <input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
    <input type="hidden" id="strSourceId" />
    <input type="hidden" id="hiddateUriageDate"      value="<%= apdateUriageDate%>" />
    <input type="hidden" id="hiddateStartDay_Week"   value="<%= apstrStartDay_Week%>" />
    <input type="hidden" id="hiddateEndDay_Week"     value="<%= apstrEndDay_Week%>" />
    <input type="hidden" id="hiddateStartDay_Month"  value="<%= apstrStartDay_Month%>" />
    <input type="hidden" id="hiddateEndDay_Month"    value="<%= apstrEndDay_Month%>" />
    <input type="hidden" id="hidintTenpoCd"          value="<%= apintTenpoCd%>" />
    <input type="hidden" id="hidintGyotaiCd"         value="<%= apintGyotaiCd%>" />
    <input type="hidden" id="hidintTenpoIndex"       value="<%= apintTenpoIndex%>" />
    <input type="hidden" id="hidlngKigyoCd"          value="<%= aplngKigyoCd%>" />
    <input type="hidden" id="hidstrLastUpdateDate"   value="<%= apstrUpdateDate%>" />
    <input type="hidden" id="hidblnNipoInputFlg"     value="<%= cfIIf(apblnNipoInputFlg,1,0)%>" />
    <input type="hidden" id="hidintCommentInfoInsertCnt" value="<%= apintCommentInfoInsertCnt%>" />
    <input type="hidden" id="hidintCommentKengenNumCnt"  value="<%= aparrCommentInfoCnt%>" />
    <input type="hidden" id="hidUriageInfoInputKengen" value="<%= cfIIf(apblnUriageInfoInputKengen,1,0)%>" />
    <input type="hidden" id="hidCommentInfoInputKengen" value="<%= cfIIf(apblnCommentInfoInputKengen,1,0)%>" />
    <input type="hidden" id="hidintUpdate_UriageComment_DayFlg"     value="0" />
    <input type="hidden" id="hidintUpdate_UriageComment_WeekFlg"    value="0" />
    <input type="hidden" id="hidintUpdate_UriageComment_MonthFlg"   value="0" />
    <input type="hidden" id="hidintUpdate_UriageMeisaiFlg"          value="<%= cfIIf(apintUpdate_UriageMeisaiFlg, 1, 0)%>" />
<%
End Sub


Sub asCreateHtml_KensakuJokenInfo_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KensakuJokenInfo_MeisaiSearch()
'*  機能概要    : 検索処理条件HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    '表示用項目フォーマット
    Dim xstrUriageDateText
    Dim xstrKikan_MonthText
    Dim xstrKikan_WeekText
    
    '売上日
    xstrUriageDateText = cfYear(apdateUriageDate) & "年" & cfMonth(apdateUriageDate) & "月" & cfDay(apdateUriageDate) & "日"
    xstrUriageDateText = xstrUriageDateText & "(" & Left(WeekdayName(Weekday(apdateUriageDate)),1) & ")"
    
    '月次
    xstrKikan_MonthText = cfYear(apstrStartDay_Month) & "年" & cfMonth(apstrStartDay_Month) & "月" & cfDay(apstrStartDay_Month) & "日"
    xstrKikan_MonthText = xstrKikan_MonthText & "(" & Left(WeekdayName(Weekday(apstrStartDay_Month)),1) & ")"
    xstrKikan_MonthText = xstrKikan_MonthText & " ～ "
    xstrKikan_MonthText = xstrKikan_MonthText & cfYear(apstrEndDay_Month) & "年" & cfMonth(apstrEndDay_Month) & "月" & cfDay(apstrEndDay_Month) & "日"
    xstrKikan_MonthText = xstrKikan_MonthText & "(" & Left(WeekdayName(Weekday(apstrEndDay_Month)),1) & ")"
    
    '週次
    xstrKikan_WeekText = cfYear(apstrStartDay_Week) & "年" & cfMonth(apstrStartDay_Week) & "月" & cfDay(apstrStartDay_Week) & "日"
    xstrKikan_WeekText = xstrKikan_WeekText & "(" & Left(WeekdayName(Weekday(apstrStartDay_Week)),1) & ")"
    xstrKikan_WeekText = xstrKikan_WeekText & " ～ "
    xstrKikan_WeekText = xstrKikan_WeekText & cfYear(apstrEndDay_Week) & "年" & cfMonth(apstrEndDay_Week) & "月" & cfDay(apstrEndDay_Week) & "日"
    xstrKikan_WeekText = xstrKikan_WeekText & "(" & Left(WeekdayName(Weekday(apstrEndDay_Week)),1) & ")"
%>
     <table>
    <colgroup>
        <col width="50px">
        <col width="10px">
        <col width="300px">
        <col width="50px">
        <col width="10px">
        <col width="280px">
    </colgroup>
    <tr>
        <td>売上日</td>
        <td>：</td>
        <td><%cwStr(xstrUriageDateText)%></td>
        <td>店舗名</td>
        <td>：</td>
        <td><%cwStr(apstrTenpoName)%></td>
    </tr>
    <tr>
        <td>週次</td>
        <td>：</td>
        <td><%cwStr(xstrKikan_WeekText)%></td>
        <td>月次</td>
        <td>：</td>
        <td><%cwStr(xstrKikan_MonthText)%></td>
    </tr>
    </table>
<%
End Sub

Sub asCreateHtml_UriageInfo_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_UriageInfo_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(売上情報部)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
%>
    <div class="UriageInfoArea_Header">
         <img src="<%=G_CON_IMG_BTN_MINIMIZE%>" name="btnMiniMaxmize" id="btnMinimize_UtiageInfo" 
              value="UtiageInfoArea"
              class="img_right img_button" style="vertical-align:middle;" alt="閉じる" title="閉じる"/>
           売上情報部
    </div>
    
    <div id="UtiageInfoArea">
        <table style="width:98%">
        <colgroup>
            <col width="510px"><%'記入者名%>
            <col width="120px"><%'最新実績反映%>
            <col width="150px"><%'売上日報入力画面起動%>
            <col width="*"><%'コメント情報部へ%>
        </colgroup>
        <tr>
            <td>
                <table class="tbl_radius tbl_shadow tbl_border">
                <tr>
                    <td class="cell_header" style="width:100px;">記入者名</td>
                    <td class="cell_field"  style="width:410px;"><%cwStr(apstrKinyusyaName)%></td>
                </tr>
                </table>
            </td>
            <td>
              <%If aparrDispCategoryCnt > 0 Then%>
                  <img src="<%=P_CON_IMG_BTN_COPY_FROM_NEWEST%>" name="btnNewestJisekiHanei" id="btnNewestJisekiHanei" class="img_right img_button"
                       alt="最新実績反映" title="最新実績反映"/>
              <%End If%>
            </td>
            <td>
              <%If Not(apintLogonTenpoCd <> apintTenpoCd And apblnIsTenpo) And apblnMoveTo_UriageNipo And  Not apblnHeitenTenpoFlg Then%>
              <span id="idLinkTAF110" class="forLinkText right">売上日報入力画面起動</span>
              <%End If%>
            
            </td>
            <td>
              <%If apintCommentInfoInsertCnt <> 0 And cfEqDeviceType(G_CON_DEVICE_PC) And apblnNipoInputFlg Then%>
                  <span id="idLinkCommentInfo" class="forLinkText right">コメント情報部へ</span>
              <%End If%>
            </td>
        </tr>
        </table>
        <br>
        <%'売上実績・売上明細
        Call asCreateHtml_UriageInfo_UriageMeisaiJisseki()
        %>
        
        <%
        If Not(apintLogonTenpoCd <> apintTenpoCd And apblnIsTenpo) Then
            'ポータルコメント
            Call asCreateHtml_UriageInfo_PortalComment()
        End If
       
        If apblnUriateCommentExistsFlg Then
            '売上コメント
            Call asCreateHtml_UriageInfo_UriageComment()
        End If
        %>
    </div>
<%
End Sub

Sub asCreateHtml_UriageInfo_PortalComment()
'************************************************************************
'*  関数名      : Sub asCreateHtml_UriageInfo_PortalComment()
'*  機能概要    : 売上情報部：ポータルコメントHTMLを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'*              : Rev 19.1.9  No.18_057  Be BLOOM様開発案件(s-900) by 松尾み
'************************************************************************
    Dim xstrHonbuCommentLbl
    Dim xstrTenpoCommentLbl

    '店舗ｺﾒﾝﾄ改行変換
    xstrTenpoCommentLbl = afConvertCRLFToBR(aparrPortalComment(1,0))

    '本部ｺﾒﾝﾄ改行変換
    xstrHonbuCommentLbl = afConvertCRLFToBR(aparrPortalComment(0,0))
%>
    <table class="tbl_radius tbl_shadow tbl_border" style="width:600px;">
    <tr>
        <td class="cell_Areaheader">コメント</td>
    </tr>
    </table>
    
    <br>
    
    <div id="idCommonMessageBlock_PortalComment" style="display:none; margin-top:20px; margin-bottom:20px;">
	    <div class="forMessage" id="spanJyokenMessage_PortalComment" style="width:500px; text-align:center;"></div>
    </div>
	
    <div style="font-weight: bold;margin:5px;width:150px;">
        <%If apstrWkComType = CON_TENPO Then%>
            <img src="<%=P_CON_IMG_ICON_COMMENT_EDIT%>" name="btnChange_PortalTenpoComment" id="btnChange_PortalTenpoComment" 
                 class="img_right img_button" style="vertical-align:middle;" alt="ポータル店舗コメント編集" title="ポータル店舗コメント編集"/>
        <%End If%>
        ○店舗からのコメント
    </div>
    <table>
        <tr>
            <td class="cell_field cell_left"  style="width:500px;vertical-align:top;padding:5px;" nowrap>
                <div id="strPortalCommentText_Tenpo"><%= xstrTenpoCommentLbl%></div>
                <textarea type="text" id="strPortalComment_Tenpo" class="txtName nodisp" maxlength="200"
                          value="<%cwStr(aparrPortalComment(1,0))%>"
                          style="height:70px;width:100%;"><%cwStr(aparrPortalComment(1,0))%></textarea>
            </td>
            <td style="width:100px">
                <img src="<%=P_CON_IMG_BTN_SUB_UPDATE_COMMENT%>" name="btnPortalComment_Tenpo" id="btnPortalComment_Tenpo" class="img_right img_button nodisp"
                     alt="コメント更新" title="コメント更新"/>
            </td>
        </tr>
    </table>
    <br>
    <div style="font-weight: bold;margin:5px;width:150px;">
        <%If apstrWkComType <> CON_TENPO And apblnHonbuCommentFlg Then%>
            <img src="<%=P_CON_IMG_ICON_COMMENT_EDIT%>" name="btnChange_PortalHonbuComment" id="btnChange_PortalHonbuComment"
                  class="img_right img_button <%If apstrWkComType = CON_HONBU and xstrHonbuCommentLbl = "" Then%>nodisp<%End If%>" style="vertical-align:middle;" alt="ポータル本部コメント編集" title="ポータル本部コメント編集"/>
        <%End If%>
        ○本部からのコメント
    </div>
    <table>
        <tr>
            <td class="cell_field cell_left" style="width:500px;vertical-align:top;padding:5px;" nowrap>
                <div id="strPortalCommentText_Honbu" class="<%If apstrWkComType = CON_HONBU and xstrHonbuCommentLbl = "" Then%>nodisp<%End If%>" value = "<%=xstrHonbuCommentLbl%>"><%=xstrHonbuCommentLbl%></div>
                <textarea type="text" id="strPortalComment_Honbu" class="txtName <%If apstrWkComType <> CON_HONBU or xstrHonbuCommentLbl <> "" Then%>nodisp<%End If%>" maxlength="200"
    	                  value="<%cwStr(aparrPortalComment(0,0))%>"
    	                  style="height:70px;width:100%;"><%cwStr(aparrPortalComment(0,0))%></textarea>
            </td>
            <td style="width:100px">
                <img src="<%=P_CON_IMG_BTN_SUB_UPDATE_COMMENT%>" name="btnPortalComment_Honbu" id="btnPortalComment_Honbu" class="img_right img_button <%If apstrWkComType <> CON_HONBU or xstrHonbuCommentLbl <> "" Then%>nodisp<%End If%>"
                     alt="コメント更新" title="コメント更新"/>
            </td>
        </tr>
    </table>
    <br>
<%
End Sub

Sub asCreateHtml_UriageInfo_UriageComment()
'************************************************************************
'*  関数名      : Sub asCreateHtml_UriageInfo_UriageComment()
'*  機能概要    : 売上情報部：売上コメントHTMLを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xLinNum        '列数
    Dim xRowNum        '行数
    Dim xIdx_Col
    Dim xIdx_Row
    Dim xCellHeight
    Dim xIdx
    Dim xCommentRow    '行区分(ｺﾒﾝﾄ1～ｺﾒﾝﾄ6)
    Dim xCommentCol   '列区分(0:日ｺﾒﾝﾄ、1:週ｺﾒﾝﾄ、2:月ｺﾒﾝﾄ)
    Dim xstrComment
    Dim xarrComment

    xLinNum = Ubound(aparrUriageComment,2)
    xRowNum = Ubound(aparrUriateComment_RowName,2)
    %>
    <div id="divUriageInfo_UriageCommentArea">
    <table>
       <colgroup>
       <%
       For xIdx_Col = 0 To xLinNum + 1
          If xIdx_Col = 0 Then%>
              <col width="140px">
         <%Else%>
              <col width="230px">
         <%End If
       Next%>
       </colgroup>
       
       <tr>
           <td class="cell_header cell_center">
               (各全角500文字以内)
           </td>
           <%
           For xIdx_Col = 0 To xLinNum
               xCommentCol = aparrUriageComment(0,xIdx_Col)%>
                <td class="cell_header cell_center">
                   <%= aparrUriageComment(3,xIdx_Col)%>
                   <input type="hidden" id="UriageComment_ColName_<%= xCommentCol%>" value="<%= aparrUriageComment(3,xIdx_Col)%>">
                </td>
           <%
           Next%>
       </tr>
    <%
    For xIdx_Row = 0 To xRowNum
        xCellHeight = "height:80px;"
        xCommentRow = Cint(aparrUriateComment_RowName(0,xIdx_Row)) %>

        <tr>
            <td class="cell_header cell_center" style="<% = xCellHeight%>">
               <%cwStr(aparrUriateComment_RowName(1,xIdx_Row))%>
               <input type="hidden" id="UriageComment_RowName_<%= xCommentRow%>" value="<%= aparrUriateComment_RowName(1,xIdx_Row)%>">
            </td>
            <%
            For xIdx_Col = 0 To xLinNum
                xCommentCol = aparrUriageComment(0,xIdx_Col)

                '改行変換
                 xarrComment = split(aparrUriageComment(3 + xCommentRow,xIdx_Col),vbCrLf)
                 xstrComment = ""
                 For xIdx = 0 To UBound(xarrComment)
                     xstrComment = xstrComment & cfHtmlEncode(xarrComment(xIdx))
                     If xIdx < UBound(xarrComment) Then
                         xstrComment = xstrComment & "<br>"
                     End If
                 Next
                %>
                <td class="cell_field cell_left" style="<% = xCellHeight%>">
                    <table style="width:100%;height:100%;">
                    <tr><td style="vertical-align:top;padding:5px;">
                        <div id="strUriageCommentText_<%=xCommentCol%><%=xCommentRow%>"  style="word-break: break-all;">
                            <%= xstrComment%>
                        </div>
                        <input type="hidden" id="strUriageComment_<%=xCommentCol%><%=xCommentRow%>" value="<%cwStr(aparrUriageComment(3 + xCommentRow,xIdx_Col))%>">
                        </td><tr>
                        <tr><td class="cell_right" style="height:10px">
                            <%If apblnUriageInfoInputKengen Then%>
                                <img src="<%=G_CON_IMG_BTN_EDIT_GRAY%>" name="btnChangeComment" id="btnChangeComment_<%=xCommentCol%>_<%=xCommentRow%>"
                                     class="img_left img_button" alt="編集" title="編集"
                                     onclick="asOpenPopupUriageCommentInputLayer(<%=xCommentCol%>, <%=xCommentRow%>)"/>
                            <%End If%>
				        </td></tr>
				    </table>
                </td>
                <%
        	Next  'xIdx_Col
        	%>
        </tr>
    <%
    Next 'xIdx_Row
    %>
    </table>
    <br>
    </div>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(apintResultCode) %>" />
<%  
End Sub
%>
