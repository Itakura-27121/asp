<!-- FoodSet_ajax_search.asp -->

<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_tenposhokuzai.asp"-->
<!--#INCLUDE FILE="const.asp"-->
<!--#INCLUDE FILE="default_vbs.asp"-->
<!--#INCLUDE FILE="default_html.asp"-->
<!--#INCLUDE FILE="FoodSet_ajax_search_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->

<%
'************************************************************************
'*  ファイル名  : FoodSet_ajax_search.asp
'*  機能概要    : 食材検索ajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'*  更新履歴    : Rev 15.2.20  在庫棚卸取扱区分追加 by 酒匂
'*              : Rev 15.2.28  業者食材 食材コード検索不具合修正 by tamura
'*              : Rev 18.10.18 No.18_049 タイムアウト・内部エラー改善(s-894) by 松尾み
'************************************************************************

    '■変数宣言
    Dim agstrSysDate            'システム日付(取引終了判断用)
    Dim aglngKigyoCd            '企業CD
    Dim aglngSelectKigyoCd      '選択企業CD
    Dim agintDaibunruiCd        '大分類コード
    Dim agintMethod             '登録方法
    Dim agstrFoodCd_From        '食材コードFrom
    Dim agstrFoodCd_To          '食材コードTo
    Dim agintFoodCodeRange      '食材コード検索範囲
    Dim agstrFoodName           '食材名称
    Dim agintFoodNameRange      '食材名称検索範囲
    Dim agintFoodUse            '発注仕入取扱区分
    Dim agintFoodUseZaiko       '在庫棚卸取扱区分
    Dim agintUnapproved         '未承認食材
    Dim agstrLastUpdateDate     '最終更新日
    Dim agintStatus             '登録状況
    Dim agintPage               'ページ方向
    Dim agintListCnt_P          '表示件数
    Dim agintRcdNumber_P        '開始レコード位置  
    Dim objBASP
    Dim xChkFoodList
    Dim apblnShowFlg            '登録状況表示ﾌﾗｸﾞ
    '＜検索結果表示用＞
    Dim apintResult             '-- SQL実行結果
    Dim apFoodCount             '-- 食材表示件数
    Dim apFoodTbl()             '-- 食材リスト配列
    
    '■値セット
    agstrSysDate    = cfSetDatetime() 
    aglngKigyoCd    = aplngLogonKigyoCd

    'POSTされた値を取得
    Set objBASP = Server.CreateObject("BASP21")
    apstrLogName        = cfRequestToCStr("strLogName")
    aglngSelectKigyoCd  = cfRequestToCLng("lngSelectKigyoCd", 0)
    agintDaibunruiCd    = cfRequestToCInt("intDaibunruiCd", 0)
    agintMethod         = cfRequestToCInt("intMethod", 0)
    agstrFoodCd_From    = Replace(cfRequestToCStr("strFoodCd_From")," ","")
    agstrFoodCd_To      = Replace(cfRequestToCStr("strFoodCd_To")," ","")
    agintFoodCodeRange  = cfRequestToCInt("intFoodCodeRange", 0)
    agstrFoodName       = cfRequestToCStrWithBASP("strFoodName", objBASP)
    agintFoodNameRange  = cfRequestToCInt("intFoodNameRange", 0)
    agintFoodUse        = cfRequestToCInt("intFoodUse", 0)
    agintFoodUseZaiko   = cfRequestToCInt("intFoodUseZaiko", P_CON_FOOD_ALL)
    agintUnapproved     = cfRequestToCInt("intUnapproved", 0)
    agstrLastUpdateDate = cfRequestToCInt("intLastUpdateYear", 0) & "/" & right("00" & cstr(request("intLastUpdateMonth")),2) & "/" & right("00" & cstr(request("intLastUpdateDay")),2) & " " & "00:00:00"
    agintStatus         = cfRequestToCInt("intStatus", 0)
    agintPage           = cfRequestToCInt("intPage", 0)
    agintListCnt_P      = cfRequestToCInt("intListCnt", 0)
    agintRcdNumber_P    = cfRequestToCInt("intRcdNumber", 0)
    If Request("hidChkFoodCd") <> "" Then
        xChkFoodList     = Split(Trim(CStr(Request("hidChkFoodCd"))),",")
    End If
    apblnShowFlg        = cfRequestToCStr("blnShowFlg")
    Set objBASP = Nothing
        
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If
    
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    
    '--------------------------------------------------
    ' 食材検索SQL
    '--------------------------------------------------
    Call asSearchFood()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    '--------------------------------------------------------
    ' 返却データ作成（HTML作成）
    '--------------------------------------------------------
    Response.Clear()
        
    Select Case apintDefault_ErrCd
    Case P_CON_MEISAI_RESULT_ERROR                      '-- エラー発生
        Call asCreateHtml_CreateMessageHtml(MSG_ERR001)
    Case P_CON_MEISAI_RESULT_DATA_NONE                  '-- データ無し
        Call asCreateHtml_CreateMessageHtml(MSG_INF007)
    Case P_CON_MEISAI_RESULT_SUCCESS                    '-- 処理成功
        Call asCreateHtml_FoodList()
    End Select
    
    
Function asSearchFood()
'************************************************************************
'*  関数名      : Function asSearchFood()
'*  機能概要    : 食材検索SQL実行
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'*  更新履歴    : Rev 15.2.20  在庫棚卸取扱区分追加 by 酒匂
'*              : Rev 15.2.28  業者食材 食材コード検索不具合修正 by tamura
'*              : Rev 18.10.18 No.18_049 タイムアウト・内部エラー改善(s-894) by 松尾み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xstrArrCd
    Dim xstrArrNm
    Dim xResultCode
    Dim xTenpoCd
    Dim xTempCnt
    Dim xTempTbl()

    Set xParameterList = New ParameterList
    
    If Not apstrComType = CON_SIIRE Then
        '#########################################################################################################
        '●ﾛｸﾞｲﾝﾕｰｻﾞｰが「本部」「店舗」の場合
        '#########################################################################################################
        '■発注仕入取扱区分または在庫棚卸取扱区分が「全て」ではない時のみ『TMP_食材_店舗使用食材』を生成
        If agintFoodUse <> P_CON_FOOD_ALL or agintFoodUseZaiko <> P_CON_FOOD_ALL Then
    
            '店舗コード取得
            xSql = ""
            xSql = xSql & " SELECT 店舗選択表示.店舗CD"
            xSql = xSql & " FROM ("
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, LEFT(agstrSysDate,10), "0","0", xParameterList)
            xSql = xSql & " ) AS 店舗選択表示"
            xSql = xSql & " INNER JOIN M_食材中間テーブル生成管理"
            xSql = xSql & "    ON 店舗選択表示.企業CD = M_食材中間テーブル生成管理.企業CD"
            xSql = xSql & "   AND 店舗選択表示.店舗CD = M_食材中間テーブル生成管理.店舗CD"
            xSql = xSql & " WHERE M_食材中間テーブル生成管理.生成ﾌﾗｸﾞ = 1"

            'SQL実行
            xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "asSearchFood(FoodSet_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
		    
            Case SQL_DATA_NONE
            Case Else
                'SQL_NG
                apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
	        	Set xParameterList = Nothing
	        	Exit Function
            End Select

            xParameterList.Clear()
            
            '『TMP_食材_店舗使用食材』を生成
            For xIdx = 0 To xTempCnt - 1
                xTenpoCd = CStr(xTempTbl(0, xIdx))
                call afCreateTmpTenpoShiyoFood(aglngKigyoCd,xTenpoCd)  
            Next
        End If  
        
        xSql = ""
        xSql = xSql & " SELECT DISTINCT"
        xSql = xSql & "   M_企業食材.企業食材CD "
        xSql = xSql & " , M_企業食材.企業食材名称 "
        xSql = xSql & " FROM M_企業食材 WITH(NOLOCK)"
        xSql = xSql & " WHERE M_企業食材.企業CD = ?"
        Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)              '企業CD…Numeric(8, 0)
        
        '■大分類セレクト値で絞込
        If agintDaibunruiCd <> 0 Then
            xSql = xSql & " AND M_企業食材.大分類CD = ? "
            Call xParameterList.AddNumeric(agintDaibunruiCd, 4, 0)      '大分類CD…Numeric(4, 0)
        End If
        
        '■食材コードの指定範囲によって変わる
        Select Case agintFoodCodeRange
        Case P_CON_FOODRANGE_VALUE
            '--値指定
            If agstrFoodCd_From <> "" Then
                xSql = xSql & " AND M_企業食材.企業食材CD = ?"
                Call xParameterList.AddVarchar(agstrFoodCd_From,13) '企業食材CD…Varchar(13)
            End If
        Case P_CON_FOODRANGE_MULTI
            '--複数指定
            If agstrFoodCd_From <> "" Then
                xstrArrCd = Split(agstrFoodCd_From, ",")
                For xIdx = 0 To UBound(xstrArrCd)
                    If xIdx = 0 Then
                        xSql = xSql & " AND (M_企業食材.企業食材CD = ?"
                        Call xParameterList.AddVarchar(xstrArrCd(xIdx),13) '企業食材CD…Varchar(13)
                    Else
                        xSql = xSql & " OR  M_企業食材.企業食材CD = ?"
                        Call xParameterList.AddVarchar(xstrArrCd(xIdx),13) '企業食材CD…Varchar(13)
                    End If
                Next
                xSql = xSql + ")"
            End If
        Case P_CON_FOODRANGE_FRONTMATCH
            '--前方一致
            If agstrFoodCd_From <> "" Then
                xSql = xSql & " AND M_企業食材.企業食材CD Like ?" 
                Call xParameterList.AddVarchar(agstrFoodCd_From & "%",14)   '企業食材CD…Varchar(14)
            End If
        Case P_CON_FOODRANGE_FANGE
            '--範囲指定
            If agstrFoodCd_From <> "" Then
                xSql = xSql & " AND M_企業食材.企業食材CD >= ?"
                Call xParameterList.AddVarchar(agstrFoodCd_From,13)         '企業食材CD…Varchar(13)  
            End If
            
            If agstrFoodCd_To <> "" Then
                xSql = xSql & " AND M_企業食材.企業食材CD <= ?"
                Call xParameterList.AddVarchar(agstrFoodCd_To,13)           '企業食材CD…Varchar(13)  
            End If
        End Select
        
        '■食材名称の指定範囲によって変わる
        If agstrFoodName <> "" Then
            agstrFoodName = Replace (agstrFoodName, " ", ",")
            agstrFoodName = Replace (agstrFoodName, "　", ",")
            xstrArrNm = Split(agstrFoodName, ",")
            
            Select Case agintFoodNameRange
            Case P_CON_FOODNAME_AND
                '--AND
                For xIdx = 0 To UBound(xstrArrNm)
                    If xstrArrNm(xIdx) <> "" Then
                        If xIdx = 0 Then
                            xSql = xSql & " AND (M_企業食材.企業食材名称 Like ?"
                            Call xParameterList.AddVarchar("%" & xstrArrNm(xIdx) & "%",52)    '企業食材名称…Varchar(52)
                        Else
                            xSql = xSql & " AND  M_企業食材.企業食材名称 Like ?"
                            Call xParameterList.AddVarchar("%" & xstrArrNm(xIdx) & "%",52)    '企業食材名称…Varchar(52)
                        End If
                    End If
                Next
                xSql = xSql + ")"
            Case P_CON_FOODNAME_OR
                '--OR
                For xIdx = 0 To UBound(xstrArrNm)
                    If xstrArrNm(xIdx) <> "" Then
                        If xIdx = 0 Then
                            xSql = xSql & " AND (M_企業食材.企業食材名称 Like ?"
                            Call xParameterList.AddVarchar("%" & xstrArrNm(xIdx) & "%",52)    '企業食材名称…Varchar(52)
                        Else
                            xSql = xSql & " OR   M_企業食材.企業食材名称 Like ?"
                            Call xParameterList.AddVarchar("%" & xstrArrNm(xIdx) & "%",52)    '企業食材名称…Varchar(52)
                        End If
                    End If
                Next
                xSql = xSql + ")"
            Case P_CON_FOODNAME_NOT
                '--NOT
                For xIdx = 0 To UBound(xstrArrNm)
                    If xstrArrNm(xIdx) <> "" Then
                        If xIdx = 0 Then
                            xSql = xSql & " AND (M_企業食材.企業食材名称 Not Like ?"
                            Call xParameterList.AddVarchar("%" & xstrArrNm(xIdx) & "%",52)    '企業食材名称…Varchar(52)
                        Else
                            xSql = xSql & " OR  M_企業食材.企業食材名称 Not Like ?"
                            Call xParameterList.AddVarchar("%" & xstrArrNm(xIdx) & "%",52)    '企業食材名称…Varchar(52)
                        End If
                    End If
                Next
                xSql = xSql + ")"
            End Select
        End If
        
        '■発注仕入取扱区分が「全て」の場合は見ない
        If agintFoodUse <> P_CON_FOOD_ALL Then

            Select Case agintFoodUse
            Case P_CON_FOOD_NOW '--取引中
                xSql = xSql & " AND EXISTS ("
            Case P_CON_FOOD_FIN '--取引終了
                xSql = xSql & " AND NOT EXISTS ("
            End Select
            
            xSql = xSql & "  SELECT 'X'"
            xSql = xSql & "  FROM TMP_食材_店舗使用食材 WITH(NOLOCK)"
            xSql = xSql & "  LEFT JOIN M_業者企業食材 WITH(NOLOCK)"
            xSql = xSql & "    ON M_業者企業食材.食材ID = TMP_食材_店舗使用食材.食材ID"
            xSql = xSql & "  LEFT JOIN M_業者企業食材_単価 WITH(NOLOCK)"
            xSql = xSql & "    ON M_業者企業食材_単価.食材ID = TMP_食材_店舗使用食材.食材ID"
            xSql = xSql & "   AND M_業者企業食材_単価.食材ID枝番 = TMP_食材_店舗使用食材.食材ID枝番"
            xSql = xSql & "  LEFT LOOP JOIN M_店舗別食材終了日設定 WITH(NOLOCK)"
            xSql = xSql & "    ON M_店舗別食材終了日設定.企業CD = TMP_食材_店舗使用食材.企業CD"
            xSql = xSql & "   AND M_店舗別食材終了日設定.店舗CD = TMP_食材_店舗使用食材.店舗CD"
            xSql = xSql & "   AND M_店舗別食材終了日設定.企業食材CD = TMP_食材_店舗使用食材.企業食材CD"
            xSql = xSql & "  LEFT LOOP JOIN M_業態別食材終了日設定 WITH(NOLOCK)"
            xSql = xSql & "    ON M_業態別食材終了日設定.企業CD = TMP_食材_店舗使用食材.企業CD"
            xSql = xSql & "   AND M_業態別食材終了日設定.業態CD = TMP_食材_店舗使用食材.業態CD"
            xSql = xSql & "   AND M_業態別食材終了日設定.企業食材CD = TMP_食材_店舗使用食材.企業食材CD"
            xSql = xSql & " INNER JOIN "
	        xSql = xSql & " ("	        
	        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, LEFT(agstrSysDate,10), "0","0", xParameterList)
	        xSql = xSql & "  ) AS WK_店舗"   
	        xSql = xSql & " ON 	WK_店舗.企業CD = TMP_食材_店舗使用食材.[企業CD]"
	        xSql = xSql & " AND WK_店舗.店舗CD = TMP_食材_店舗使用食材.[店舗CD]"
            xSql = xSql & " WHERE TMP_食材_店舗使用食材.企業CD = M_企業食材.企業CD"
            xSql = xSql & "   AND TMP_食材_店舗使用食材.企業食材CD = M_企業食材.企業食材CD"
            xSql = xSql & " AND ( IsNull(TMP_食材_店舗使用食材.取引終了日, '9999/99/99') >= ?"
            Call xParameterList.AddVarchar(LEFT(agstrSysDate,10),10)    '取扱終了日…Varchar(10)
            xSql = xSql & "      AND CASE WHEN M_企業食材.半製品区分 = 1"
            xSql = xSql & "               THEN M_企業食材.半製品取扱終了日"
            xSql = xSql & "          ELSE IsNull(IsNull(M_業者企業食材_単価.取扱終了日, M_業者企業食材.取扱終了日), '9999/99/99')"
            xSql = xSql & "      END  >= ?"
            Call xParameterList.AddVarchar(LEFT(agstrSysDate,10),10)    '取扱終了日…Varchar(10)
            xSql = xSql & "      AND IsNull(M_店舗別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') >= ?"
            xSql = xSql & "      AND IsNull(M_業態別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') >= ?"
            Call xParameterList.AddVarchar(LEFT(agstrSysDate,10),10)    '取扱終了日…Varchar(10)
            Call xParameterList.AddVarchar(LEFT(agstrSysDate,10),10)    '取扱終了日…Varchar(10)
            xSql = xSql & "      )"
            xSql = xSql & " )"

        End If

        '■在庫棚卸取扱区分が「全て」の場合は見ない
        If agintFoodUseZaiko <> P_CON_FOOD_ALL Then
            
            Select Case agintFoodUseZaiko
            Case P_CON_FOOD_NOW '--取引中
                xSql = xSql & " AND EXISTS ("
            Case P_CON_FOOD_FIN '--取引終了
                xSql = xSql & " AND NOT EXISTS ("
            End Select
            
            xSql = xSql & "  SELECT 'X'"
            xSql = xSql & "  FROM TMP_食材_店舗使用食材 WITH(NOLOCK)"
            xSql = xSql & "  LEFT JOIN M_業者企業食材 WITH(NOLOCK)"
            xSql = xSql & "    ON M_業者企業食材.食材ID = TMP_食材_店舗使用食材.食材ID"
            xSql = xSql & "  LEFT JOIN M_業者企業食材_単価 WITH(NOLOCK)"
            xSql = xSql & "    ON M_業者企業食材_単価.食材ID = TMP_食材_店舗使用食材.食材ID"
            xSql = xSql & "   AND M_業者企業食材_単価.食材ID枝番 = TMP_食材_店舗使用食材.食材ID枝番"
            xSql = xSql & "  LEFT LOOP JOIN M_店舗別食材終了日設定 WITH(NOLOCK)"
            xSql = xSql & "    ON M_店舗別食材終了日設定.企業CD = TMP_食材_店舗使用食材.企業CD"
            xSql = xSql & "   AND M_店舗別食材終了日設定.店舗CD = TMP_食材_店舗使用食材.店舗CD"
            xSql = xSql & "   AND M_店舗別食材終了日設定.企業食材CD = TMP_食材_店舗使用食材.企業食材CD"
            xSql = xSql & "  LEFT LOOP JOIN M_業態別食材終了日設定 WITH(NOLOCK)"
            xSql = xSql & "    ON M_業態別食材終了日設定.企業CD = TMP_食材_店舗使用食材.企業CD"
            xSql = xSql & "   AND M_業態別食材終了日設定.業態CD = TMP_食材_店舗使用食材.業態CD"
            xSql = xSql & "   AND M_業態別食材終了日設定.企業食材CD = TMP_食材_店舗使用食材.企業食材CD"
            xSql = xSql & " INNER JOIN "
	        xSql = xSql & " ("	        
	        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, LEFT(agstrSysDate,10), "0","0", xParameterList)
	        xSql = xSql & "  ) AS WK_店舗"   
	        xSql = xSql & " ON 	WK_店舗.企業CD = TMP_食材_店舗使用食材.[企業CD]"
	        xSql = xSql & " AND WK_店舗.店舗CD = TMP_食材_店舗使用食材.[店舗CD]"
            xSql = xSql & " WHERE TMP_食材_店舗使用食材.企業CD = M_企業食材.企業CD"
            xSql = xSql & "   AND TMP_食材_店舗使用食材.企業食材CD = M_企業食材.企業食材CD"
            xSql = xSql & " AND (    IsNull(M_店舗別食材終了日設定.取扱終了日_在庫, '9999/99/99') >= ?"
            xSql = xSql & "      AND IsNull(M_業態別食材終了日設定.取扱終了日_在庫, '9999/99/99') >= ?"
            Call xParameterList.AddVarchar(LEFT(agstrSysDate,10),10)    '取扱終了日…Varchar(10)
            Call xParameterList.AddVarchar(LEFT(agstrSysDate,10),10)    '取扱終了日…Varchar(10)
            xSql = xSql & "         )"
            xSql = xSql & " )"

        End If
                
        If Left(agstrLastUpdateDate,1) <> "0" Then
            '■最終更新日入力時
            xSql = xSql & " AND M_企業食材.更新日付 >= ?"
            Call xParameterList.AddVarchar(agstrLastUpdateDate,19)  '更新日付…Varchar(19)
        End If
        
        '■ｵｰﾀﾞｰﾌﾞｯｸ：全て以外選択時
        If Not agintStatus = P_CON_STATUS_ALL Then
            '■ｵｰﾀﾞｰﾌﾞｯｸ：設定済み選択時
            If agintStatus = P_CON_STATUS_CONFIGURED Then
                xSql = xSql & " AND EXISTS ( "
            Else
            '■ｵｰﾀﾞｰﾌﾞｯｸ：発注未設定 or 在庫未設定選択時
                xSql = xSql & " AND NOT EXISTS ( "
            End If
            
            xSql = xSql & " SELECT 'X' "
            xSql = xSql & " FROM ( "
            xSql = xSql & "     SELECT M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
            xSql = xSql & "     FROM M_ｵｰﾀﾞﾌﾞｯｸ "
            xSql = xSql & "     LEFT JOIN M_発注分類"
            xSql = xSql & "         ON  M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_発注分類.企業CD "
            xSql = xSql & "         AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = M_発注分類.店舗CD "
            xSql = xSql & "         AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_発注分類.発注分類CD "
            xSql = xSql & "     WHERE M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = ?"
            Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
            xSql = xSql & "     AND M_ｵｰﾀﾞﾌﾞｯｸ.食材CD = M_企業食材.企業食材CD "
            If agintStatus = P_CON_STATUS_ORDER_NO Then
                '■ｵｰﾀﾞｰﾌﾞｯｸ：発注未設定選択時
                xSql = xSql & " AND ( M_発注分類.使用区分 = 0 OR M_発注分類.使用区分 = 1 ) "
            ElseIf agintStatus = P_CON_STATUS_STOCK_NO Then
                '■ｵｰﾀﾞｰﾌﾞｯｸ：在庫未設定選択時
                xSql = xSql & " AND ( M_発注分類.使用区分 = 0 OR M_発注分類.使用区分 = 2 ) "
            End If
            
            If apblnShowFlg = "False" AND agintStatus = P_CON_STATUS_CONFIGURED Then
                xSql = xSql & " AND ( M_発注分類.使用区分 = 0 OR M_発注分類.使用区分 = 1 ) "
            End If
            
            xSql = xSql & "     UNION ALL "
            xSql = xSql & "     SELECT M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD " 
            xSql = xSql & "     FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
            xSql = xSql & "     LEFT JOIN M_業態発注分類 "
            xSql = xSql & "         ON  M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_業態発注分類.企業CD "
            xSql = xSql & "         AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_業態発注分類.業態CD "
            xSql = xSql & "         AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_業態発注分類.発注分類CD "
            xSql = xSql & "     WHERE M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = ?"
            Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
            xSql = xSql & "     AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = M_企業食材.企業食材CD "
            If agintStatus = P_CON_STATUS_ORDER_NO Then
                '■ｵｰﾀﾞｰﾌﾞｯｸ：発注未設定選択時
                xSql = xSql & " AND ( M_業態発注分類.使用区分 = 0 OR M_業態発注分類.使用区分 = 1 ) "
            ElseIf agintStatus = P_CON_STATUS_STOCK_NO Then
                '■ｵｰﾀﾞｰﾌﾞｯｸ：在庫未設定選択時
                xSql = xSql & " AND ( M_業態発注分類.使用区分 = 0 OR M_業態発注分類.使用区分 = 2 ) "
            End If
            
            If apblnShowFlg = "False" AND agintStatus = P_CON_STATUS_CONFIGURED Then
                xSql = xSql & " AND ( M_業態発注分類.使用区分 = 0 OR M_業態発注分類.使用区分 = 1 ) "
            End If
            
            xSql = xSql & "     ) AS A "
            xSql = xSql & " ) "
        End If                
        
        xSql = xSql & " ORDER BY M_企業食材.企業食材CD"
    
    Else
        '#########################################################################################################
        '●ﾛｸﾞｲﾝﾕｰｻﾞｰが「仕入先」の場合
        '#########################################################################################################
        xSql = ""
        xSql = xSql & " SELECT DISTINCT "
        xSql = xSql & "   企業食材CD "
        xSql = xSql & " , 企業食材名称 "        
        xSql = xSql & " FROM M_業者企業食材 "        
        xSql = xSql & " WHERE M_業者企業食材.業者CD = ?" 
        Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)                  '企業CD…Numeric(8, 0)
        
        '■大分類セレクト値で絞込
        If agintDaibunruiCd <> 0 Then
            xSql = xSql & " AND M_業者企業食材.大分類CD = ? "
            Call xParameterList.AddNumeric(agintDaibunruiCd, 4, 0)          '大分類CD…Numeric(4, 0)
        End If
        
        '■食材コードの指定範囲によって変わる
        Select Case agintFoodCodeRange
        Case P_CON_FOODRANGE_VALUE
            '--値指定
		    If agstrFoodCd_From <> "" Then
	            xSql = xSql & " AND M_業者企業食材.企業食材CD = ?"
	            Call xParameterList.AddVarchar(agstrFoodCd_From,13)     '企業食材CD…Varchar(13)
		    End If
        Case P_CON_FOODRANGE_MULTI
            '--複数指定
            If agstrFoodCd_From <> "" Then
                xstrArrCd = Split(agstrFoodCd_From, ",")
                For xIdx = 0 To UBound(xstrArrCd)
                    If xIdx = 0 Then
                        xSql = xSql & " AND (M_業者企業食材.企業食材CD =?"
                        Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)       '企業食材CD…Varchar(13)
                    Else
                        xSql = xSql & " OR  M_業者企業食材.企業食材CD =?"
                        Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)       '企業食材CD…Varchar(13)
                    End If
                Next
                xSql = xSql + ")"
            End If
        Case P_CON_FOODRANGE_FRONTMATCH
            '--前方一致
            If agstrFoodCd_From <> "" Then
	            xSql = xSql & " AND M_業者企業食材.企業食材CD Like ?" 
	            Call xParameterList.AddVarchar(agstrFoodCd_From & "%",14)   '企業食材CD…Varchar(14)
		    End If
        Case P_CON_FOODRANGE_FANGE
            '--範囲指定
            If agstrFoodCd_From <> "" Then
	            xSql = xSql & " AND M_業者企業食材.企業食材CD >= ?"
	            Call xParameterList.AddVarchar(agstrFoodCd_From,13)         '企業食材CD…Varchar(13) 
		    End If
            If agstrFoodCd_To <> "" Then
	            xSql = xSql & " AND M_業者企業食材.企業食材CD <= ?"
	            Call xParameterList.AddVarchar(agstrFoodCd_To,13)           '企業食材CD…Varchar(13) 
		    End If
        End Select
        
        xSql = xSql & " AND M_業者企業食材.企業CD = ?" 
        Call xParameterList.AddNumeric(aglngSelectKigyoCd, 8, 0)            '企業CD…Numeric(8, 0)
        
        '■食材名称の指定範囲によって変わる
        agstrFoodName = LTrim(agstrFoodName)
        If agstrFoodName <> "" Then
            
            agstrFoodName = Replace (agstrFoodName, " ", ",")
            agstrFoodName = Replace (agstrFoodName, "　", ",")
            xstrArrNm = Split(agstrFoodName, ",")
            
            Select Case agintFoodNameRange
            Case P_CON_FOODNAME_AND
                '--AND
                For xIdx = 0 To UBound(xstrArrNm)
                    If xstrArrNm(xIdx) <> "" Then
                        If xIdx = 0 Then
                            xSql = xSql & " AND ((M_業者企業食材.業者食材名称 Like ?"
                            Call xParameterList.AddVarchar("%" & xstrArrNm(xIdx) & "%",52)    '業者食材名称…Varchar(52)
                            xSql = xSql & "     OR M_業者企業食材.企業食材名称 Like ?)"
                            Call xParameterList.AddVarchar("%" & xstrArrNm(xIdx) & "%",52)    '企業食材名称…Varchar(52)
                        Else
                            xSql = xSql & " AND  (M_業者企業食材.業者食材名称 Like ?"
                            Call xParameterList.AddVarchar("%" & xstrArrNm(xIdx) & "%",52)    '業者食材名称…Varchar(52)
                            xSql = xSql & "     OR M_業者企業食材.企業食材名称 Like ?)"
                            Call xParameterList.AddVarchar("%" & xstrArrNm(xIdx) & "%",52)    '企業食材名称…Varchar(52)
                        End If
                    End If
                Next
                xSql = xSql + ")"
            Case P_CON_FOODNAME_OR
                '--OR
                For xIdx = 0 To UBound(xstrArrNm)
                    If xstrArrNm(xIdx) <> "" Then
                        If xIdx = 0 Then
                            xSql = xSql & " AND ((M_業者企業食材.業者食材名称 Like ?"
                            Call xParameterList.AddVarchar("%" & xstrArrNm(xIdx) & "%",52)    '業者食材名称…Varchar(52)
                            xSql = xSql & "     OR M_業者企業食材.企業食材名称 Like ?)"
                            Call xParameterList.AddVarchar("%" & xstrArrNm(xIdx) & "%",52)    '企業食材名称…Varchar(52)
                        Else
                            xSql = xSql & " OR  (M_業者企業食材.業者食材名称 Like ?"
                            Call xParameterList.AddVarchar("%" & xstrArrNm(xIdx) & "%",52)    '業者食材名称…Varchar(52)
                            xSql = xSql & "     OR M_業者企業食材.企業食材名称 Like ?)"
                            Call xParameterList.AddVarchar("%" & xstrArrNm(xIdx) & "%",52)    '企業食材名称…Varchar(52)
                        End If
                    End If
                Next
                xSql = xSql + ")"
            Case P_CON_FOODNAME_NOT
                '--NOT
                For xIdx = 0 To UBound(xstrArrNm)
                    If xstrArrNm(xIdx) <> "" Then
                        If xIdx = 0 Then
                            xSql = xSql & " AND ((M_業者企業食材.業者食材名称 Not Like ?"
                            Call xParameterList.AddVarchar("%" & xstrArrNm(xIdx) & "%",52)    '業者食材名称…Varchar(52)
                            xSql = xSql & "     OR M_業者企業食材.企業食材名称 Not Like ?)"
                            Call xParameterList.AddVarchar("%" & xstrArrNm(xIdx) & "%",52)    '企業食材名称…Varchar(52)
                        Else
                            xSql = xSql & " OR  (M_業者企業食材.業者食材名称 Not Like ?"
                            Call xParameterList.AddVarchar("%" & xstrArrNm(xIdx) & "%",52)    '業者食材名称…Varchar(52)
                            xSql = xSql & "     OR M_業者企業食材.企業食材名称 Not Like ?)"
                            Call xParameterList.AddVarchar("%" & xstrArrNm(xIdx) & "%",52)    '企業食材名称…Varchar(52)
                        End If
                    End If
                Next
                xSql = xSql + ")"
            End Select
        End If
            
        '■取扱食材の指定によって変わる
        Select Case agintFoodUse
        Case P_CON_FOOD_NOW
            '--取引中
            xSql = xSql & " AND M_業者企業食材.取扱終了日 >= ?"
            Call xParameterList.AddVarchar(LEFT(agstrSysDate,10),10)    '作成日時…Varchar(10)
        Case P_CON_FOOD_FIN
            '--取引終了
            xSql = xSql & " AND M_業者企業食材.取扱終了日 < ?"
            Call xParameterList.AddVarchar(LEFT(agstrSysDate,10),10)    '作成日時…Varchar(10)
        End Select
        
        xSql = xSql & " AND M_業者企業食材.企業食材CD <> '' "
        
        If agintUnapproved = P_CON_UNAPPROVED_INCLUDE_NOT Then
            '■企業未承認【0:含まない】選択時のみ条件追加
            xSql = xSql & " AND EXISTS ( "
            xSql = xSql & " SELECT 'X' "
            xSql = xSql & " FROM  M_企業食材 WITH (NOLOCK) "
            xSql = xSql & " WHERE M_企業食材.企業CD = M_業者企業食材.企業CD "
            xSql = xSql & " AND   M_企業食材.企業食材CD = M_業者企業食材.企業食材CD "
            xSql = xSql & " ) "
        End If
        
        If Left(agstrLastUpdateDate,1) <> "0" Then
            '■最終更新日入力時
            xSql = xSql & " AND ISNULL( M_業者企業食材.修正日付, M_業者企業食材.登録日付) >= ?"
            Call xParameterList.AddVarchar(agstrLastUpdateDate,19)              '登録日付…Varchar(19)
        End If
        
        If Not agintStatus = P_CON_STATUS_ALL Then
            '■ｵｰﾀﾞｰﾌﾞｯｸ：全て以外選択時
            If agintStatus = P_CON_STATUS_CONFIGURED Then
                '■ｵｰﾀﾞｰﾌﾞｯｸ：設定済み選択時
                xSql = xSql & " AND EXISTS ( "
            Else
                '■ｵｰﾀﾞｰﾌﾞｯｸ：発注未設定 or 在庫未設定選択時
                xSql = xSql & " AND NOT EXISTS ( "
            End If
            
            xSql = xSql & " SELECT 'X' "
            
            xSql = xSql & " FROM ( "
            
            xSql = xSql & " SELECT M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
            xSql = xSql & " FROM M_ｵｰﾀﾞﾌﾞｯｸ "
            
            xSql = xSql & " LEFT JOIN M_発注分類"
            xSql = xSql & " ON  M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_発注分類.企業CD "
            xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = M_発注分類.店舗CD "
            xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_発注分類.発注分類CD "
            
            xSql = xSql & " WHERE "
            xSql = xSql & "     M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = ?"
            
            '〓仕入か否か〓
            If apstrComType = CON_SIIRE Then 
                Call xParameterList.AddNumeric(aglngSelectKigyoCd, 8, 0)    '選択企業CD…Numeric(8, 0)
            Else
                Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
            End If
            
            xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.食材CD = M_業者企業食材.企業食材CD "
            If agintStatus = P_CON_STATUS_ORDER_NO Then
                '■ｵｰﾀﾞｰﾌﾞｯｸ：発注未設定選択時
                xSql = xSql & " AND ( M_発注分類.使用区分 = 0 OR M_発注分類.使用区分 = 1 ) "
            ElseIf agintStatus = P_CON_STATUS_STOCK_NO Then
                '■ｵｰﾀﾞｰﾌﾞｯｸ：在庫未設定選択時
                xSql = xSql & " AND ( M_発注分類.使用区分 = 0 OR M_発注分類.使用区分 = 2 ) "
            End If
            
            If apblnShowFlg = "False" AND agintStatus = P_CON_STATUS_CONFIGURED Then
                xSql = xSql & " AND ( M_発注分類.使用区分 = 0 OR M_発注分類.使用区分 = 1 ) "
            End If
            
            xSql = xSql & " UNION ALL "
            xSql = xSql & " SELECT M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
            
            xSql = xSql & " FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
            xSql = xSql & " LEFT JOIN M_業態発注分類 "
            xSql = xSql & " ON  M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_業態発注分類.企業CD "
            xSql = xSql & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_業態発注分類.業態CD "
            xSql = xSql & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_業態発注分類.発注分類CD "
            
            xSql = xSql & " WHERE "
            xSql = xSql & "     M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = ?"
            
            '〓仕入か否か〓
            If apstrComType = CON_SIIRE Then 
                Call xParameterList.AddNumeric(aglngSelectKigyoCd, 8, 0)    '選択企業CD…Numeric(8, 0)
            Else
                Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
            End If
            
            xSql = xSql & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = M_業者企業食材.企業食材CD "
            If agintStatus = P_CON_STATUS_ORDER_NO Then
                '■ｵｰﾀﾞｰﾌﾞｯｸ：発注未設定選択時
                xSql = xSql & " AND ( M_業態発注分類.使用区分 = 0 OR M_業態発注分類.使用区分 = 1 ) "
            ElseIf agintStatus = P_CON_STATUS_STOCK_NO Then
                '■ｵｰﾀﾞｰﾌﾞｯｸ：在庫未設定選択時
                xSql = xSql & " AND ( M_業態発注分類.使用区分 = 0 OR M_業態発注分類.使用区分 = 2 ) "
            End If
            
            If apblnShowFlg = "False" AND agintStatus = P_CON_STATUS_CONFIGURED Then
                xSql = xSql & " AND ( M_業態発注分類.使用区分 = 0 OR M_業態発注分類.使用区分 = 1 ) "
            End If
            
            xSql = xSql & " ) AS A "
            xSql = xSql & " ) "
        End If
        xSql = xSql & " ORDER BY M_業者企業食材.企業食材CD"
    End If
        
    'SQL実行
    apintResult = cfMkSearchTbl_Param(xSql, xParameterList, agintPage, agintListCnt_P, agintRcdNumber_P, apFoodCount, apFoodTbl, _
                                      "afCreateSQL(FoodSet_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case apintResult
    Case SQL_NG
        apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
    Case SQL_DATA_NONE, SQL_DATA_DEL
        apintDefault_ErrCd = P_CON_MEISAI_RESULT_DATA_NONE
    Case Else
        'SQL_SUCCESS
        apintDefault_ErrCd = P_CON_MEISAI_RESULT_SUCCESS
    End Select
    
    Set xParameterList = Nothing
    
End Function
%>

