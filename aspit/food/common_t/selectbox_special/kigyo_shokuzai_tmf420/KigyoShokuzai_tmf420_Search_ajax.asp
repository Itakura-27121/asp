<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<%
'************************************************************************
'*  モジュール名    : KigyoShokuzai_tmf420_Search_ajax.asp
'*  機能概要        : 食材情報検索レイヤーの検索処理を行う
'*  備考            : 
'*  更新履歴        : Rev 15.1.28   新規作成 by 内田
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrShokuzaiCodeId      '企業食材CDのID
	Dim xstrShokuzaiNameId      '企業食材名称のID
	Dim xstrKikakuId            '規格のID
	Dim xstrDaiBunruiSelectId   '大分類セレクトボックスのID
	Dim xintDaiBunruiValueType	'大分類セレクトボックスの値の持ち方(0:大分類CD、1:企業CD8桁+大分類CD4桁)
	Dim xstrChuBunruiSelectId	'中分類セレクトボックスのID
	Dim xintChuBunruiValueType	'中分類セレクトボックスの値の持ち方(0:中分類CD、1:大分類CD4桁+中分類CD4桁)
	Dim xstrKigyoShokuzaiCdPrefixTxt	'企業食材名称の頭文字の表示内容
	Dim xintMode				'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
	Dim xlngLogonKigyoCd		'ログオン企業CD
	Dim xstrLogonUserId			'ログオンユーザID
	Dim xintTenpoKubun			'表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay			'基点日
	Dim xintDispMaxCnt			'1ページ最大表示件数
	Dim xintSearchMethod        '検索方法(0:企業食材コード検索、1:最終コード検索、2:空きコード検索、3:企業食材名称検索)
	Dim xintTourokuzumi         '登録済み食材コードも表示する(0:表示しない、1:表示する)
	Dim xintCodeShite           '企業食材コード指定(1:値指定、2:複数指定、3:前方一致、4:範囲指定)
	Dim xstrCodeFrom	        '企業食材CDFrom
	Dim xstrCodeTo		        '企業食材CDTo
	Dim xstrCodeMulti	        '企業食材CD複数指定
	Dim xintDataType	        '企業食材CDデータ型(0:食材コードを数値として扱う、1:食材コードを文字列として扱う)
	Dim xstrName		        '企業食材名称
	Dim xstrKikaku		        '規格
	Dim xintPageHoukou			'初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
	Dim xlngRcdNumber			'検索開始レコード位置
    Dim xintStartUpFlg          '起動元判定ﾌﾗｸﾞ(0:明細の「登録状況を確認する」から起動、1:空番・重複確認コマンドボタンから起動)
	Dim xstrSecond				'二番目のレイヤの場合"Second"
	Dim xblnDebugMode			'デバッグモードフラグ

	Const P_CON_COL_KIGYO_CD			= 0	    '企業CD
	Const P_CON_COL_KIGYO_NM			= 1	    '企業略称
	Const P_CON_COL_KIGYOSHOKUZAI_CD	= 2	    '企業食材CD
	Const P_CON_COL_KIGYOSHOKUZAI_NM	= 3	    '企業食材名称
	Const P_CON_COL_KIKAKU				= 4	    '規格
	Const P_CON_COL_DAIBUNRUI_CD		= 5	    '大分類CD
	Const P_CON_COL_DAIBUNRUI_NM		= 6	    '大分類名称
	Const P_CON_COL_CHUBUNRUI_CD		= 7	    '中分類CD
	Const P_CON_COL_CHUBUNRUI_NM		= 8	    '中分類名称
	Const P_CON_COL_DAIBUNRUI_BG_COLOR  = 9	    '大分類背景色
	Const P_CON_COL_CHUBUNRUI_BG_COLOR	= 10	'中分類背景色
	Const P_CON_COL_KIGYOSHOKUZAI_CD_NUMERIC    = 11	'企業食材CD(数値型)

    Const P_CON_BLANK_SHOKUZAI_NM       = "（空いている食材コードです）"

	'・その他
	Dim objBASP
	Dim xDataListCnt
	Dim xDataListTbl()
    Dim xKanrenKigyoCnt     '関連企業件数
    Dim xKanrenKigyoList()  '関連企業リスト

	Dim xResult
	Dim xSql
	Dim xParameterList
	
	Call asMain()
	
Sub asMain()
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t_Select_Param()) Then
		Call csOutputLogTxt(err.number, "cfSessionCheck_t_Select_Param(KigyoShokuzai_tmf420_Search_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
		Exit Sub
	End If
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	Set objBASP = Server.CreateObject("BASP21")
    xstrShokuzaiCodeId          = cfRequestToCStr("strShokuzaiCodeId")
    xstrShokuzaiNameId          = cfRequestToCStr("strShokuzaiNameId")
    xstrKikakuId                = cfRequestToCStr("strKikakuId")
    xstrDaiBunruiSelectId       = cfRequestToCStr("strDaiBunruiSelectId")
    xintDaiBunruiValueType      = cfRequestToCInt("intDaiBunruiValueType", G_CON_S_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE)
    xstrChuBunruiSelectId       = cfRequestToCStr("strChuBunruiSelectId")
    xintChuBunruiValueType      = cfRequestToCInt("intChuBunruiValueType", G_CON_S_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE)
    xstrKigyoShokuzaiCdPrefixTxt = cfRequestToCStr("strKigyoShokuzaiCdPrefixTxt")
    xintMode				    = cfRequestToCInt("intMode", 0)
    xlngLogonKigyoCd		    = cfRequestToCLng("lngLogonKigyoCd", 0)
    xstrLogonUserId			    = cfRequestToCStr("strLogonUserId")
    xintTenpoKubun			    = cfRequestToCInt("intTenpoKubun", G_CON_TENPO_KBN_ALL)
    xstrKitenDay			    = cfRequestToCStr("strKitenDay")
    xintDispMaxCnt			    = cfRequestToCInt("intDispMaxCnt", 10)
    xintSearchMethod            = cfRequestToCInt("intSearchMethod", G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_CODE)
    xintTourokuzumi             = cfRequestToCInt("intTourokuzumi", 0)
    xintCodeShite               = cfRequestToCInt("intCodeShite", G_CON_SHITEI_METHOD_VALUE)
    xstrCodeFrom	            = cfRequestToCStrWithBASP("strCodeFrom", objBASP)
    xstrCodeTo		            = cfRequestToCStrWithBASP("strCodeTo", objBASP)
    xstrCodeMulti	            = cfRequestToCStrWithBASP("strCodeMulti", objBASP)
    xintDataType	            = cfRequestToCInt("intDataType", G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_NUMBER)
    xstrName		            = cfRequestToCStrWithBASP("strName", objBASP)
    xstrKikaku		            = cfRequestToCStrWithBASP("strKikaku", objBASP)
    xintPageHoukou	            = cfRequestToCInt("intPageHoukou", 0)
    xlngRcdNumber	            = cfRequestToCLng("lngRcdNumber", 0)
    xintStartUpFlg              = cfRequestToCInt("intStartUpFlg", 0)
    xstrSecond		            = cfRequestToCStr("strSecond")
    xblnDebugMode	            = (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    
	Set objBASP = Nothing
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(KigyoShokuzai_tmf420_Search_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If

	'--------------------------------------------------------
	' 関連企業リスト取得
	'--------------------------------------------------------
	If Not(cfKigyoShokuzai_tmf420_Search_GetKanrenKigyo()) Then
		csKigyoShokuzai_tmf420_Search_CreateMessageHtml()
		Exit Sub
	End If

	'--------------------------------------------------------
	' 明細データ取得
	'--------------------------------------------------------
	If Not(cfKigyoShokuzai_tmf420_Search_GetMeisaiData()) Then
		csKigyoShokuzai_tmf420_Search_CreateMessageHtml()
		Exit Sub
	End If

	'DB接続解除
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

	'明細HTMLを出力
	Call csKigyoShokuzai_tmf420_Search_CreateMeisaiHtml(xResult, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, xstrSecond)
	
End Sub

Function cfKigyoShokuzai_tmf420_Search_GetMeisaiData()
'************************************************************************
'*  関数名      : Sub cfKigyoShokuzai_tmf420_Search_GetMeisaiData
'*  機能概要    : 明細データを取得
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.1.28   新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xIdx
    Dim xWkarrSyokuzai
    Dim xBlankCodeFor
    
    cfKigyoShokuzai_tmf420_Search_GetMeisaiData = False
    
	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & "SELECT DISTINCT "
    If xintSearchMethod = G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_BLANK_CODE and xintTourokuzumi = 0 Then
	    '空きコード検索 and 登録済み食材コードを表示しない場合は、表示件数分しか出力しない
        xSql = xSql & " TOP(" & xintDispMaxCnt & ") "
    End If
	xSql = xSql & "  WK_食材情報.企業CD "
	xSql = xSql & " ,[M_企業].企業略称 "
    If xintSearchMethod = G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_BLANK_CODE Then
	    '空きコード検索
	    xSql = xSql & " ,ISNULL(WK_食材情報.企業食材CD, WK_空きｺｰﾄﾞ.企業食材CD) AS 企業食材CD "
	    xSql = xSql & " ,ISNULL(WK_食材情報.企業食材名称, WK_空きｺｰﾄﾞ.企業食材名称) AS 企業食材名称 "
    Else
	    xSql = xSql & " ,WK_食材情報.企業食材CD "
	    xSql = xSql & " ,WK_食材情報.企業食材名称 "
    End If
	xSql = xSql & " ,WK_食材情報.規格 "
	xSql = xSql & " ,[M_大分類].[大分類CD] "
	xSql = xSql & " ,[M_大分類].[大分類名称] "
	xSql = xSql & " ,[M_中分類].[中分類CD] "
	xSql = xSql & " ,[M_中分類].[中分類名称] "
	xSql = xSql & " ,CASE WHEN [M_大分類].[大分類名称] = WK_大分類.大分類名称 OR [M_大分類].[大分類CD] IS NULL "
	xSql = xSql & "     THEN '0' "
	xSql = xSql & "     ELSE '1' "
	xSql = xSql & "     END AS 大分類背景色 "
	xSql = xSql & " ,CASE WHEN [M_中分類].[中分類名称] = WK_中分類.中分類名称 OR [M_中分類].[中分類CD] IS NULL "
	xSql = xSql & "     THEN '0' "
	xSql = xSql & "     ELSE '1' "
	xSql = xSql & "     END AS 中分類背景色 "
    If xintSearchMethod <> G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_NAME and _
       xintDataType = G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_NUMBER Then
    	'食材コードを数値型として扱う場合
    	If xintSearchMethod = G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_BLANK_CODE Then
            '空きコード検索
        	xSql = xSql & " ,CONVERT(numeric, ISNULL(WK_食材情報.企業食材CD, WK_空きｺｰﾄﾞ.企業食材CD)) AS 数値型企業食材CD "
        Else
        	xSql = xSql & " ,CONVERT(numeric, WK_食材情報.企業食材CD) AS 数値型企業食材CD "
        End If
    End If
	xSql = xSql & "FROM ( "
	'食材情報
	xSql = xSql & "     SELECT "
	xSql = xSql & "          [M_業者企業食材].[企業CD] "
	xSql = xSql & "         ,[M_業者企業食材].[企業食材CD] "
	xSql = xSql & "         ,ISNULL([M_企業食材].[企業食材名称], [M_業者企業食材].[企業食材名称]) AS 企業食材名称 "
	xSql = xSql & "         ,ISNULL([M_業者企業食材].[規格], '') AS 規格 "
	xSql = xSql & "         ,CASE WHEN [M_企業食材].企業CD IS NOT NULL "
	xSql = xSql & "             THEN [M_企業食材].[大分類CD] "
	xSql = xSql & "             ELSE [M_業者企業食材].[大分類CD] "
	xSql = xSql & "             END AS 大分類CD "
	xSql = xSql & "         ,CASE WHEN [M_企業食材].企業CD IS NOT NULL "
	xSql = xSql & "             THEN [M_企業食材].[中分類CD] "
	xSql = xSql & "             ELSE [M_業者企業食材].[中分類CD] "
	xSql = xSql & "             END AS 中分類CD "
	xSql = xSql & "     FROM [M_業者企業食材] WITH(NOLOCK) "
	xSql = xSql & "     INNER JOIN [M_企業仕入先] WITH(NOLOCK) "
	xSql = xSql & "         ON [M_業者企業食材].[企業CD] = [M_企業仕入先].[企業CD] "
	xSql = xSql & "        AND [M_業者企業食材].[業者CD] = [M_企業仕入先].[仕入先CD] "
	xSql = xSql & "     LEFT JOIN [M_企業食材] WITH(NOLOCK) "
	xSql = xSql & "         ON [M_業者企業食材].[企業CD] = [M_企業食材].[企業CD] "
	xSql = xSql & "        AND [M_業者企業食材].[企業食材CD] = [M_企業食材].[企業食材CD] "
	xSql = xSql & "        AND [M_企業食材].[半製品区分] = 0 "
	If xKanrenKigyoCnt = 0 Then
	    '関連企業がない場合
	    xSql = xSql & "         WHERE [M_業者企業食材].[企業CD] = ?"
        Call xParameterList.AddNumeric(xlngLogonKigyoCd,8,0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8,0)
    Else
	    '関連企業がある場合
	    xSql = xSql & "         WHERE [M_業者企業食材].[企業CD] IN (?"
        Call xParameterList.AddNumeric(xlngLogonKigyoCd,8,0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8,0)
        For xIdx = 0 To UBound(xKanrenKigyoList, 2)
	        xSql = xSql & ", ?"
            Call xParameterList.AddNumeric(xKanrenKigyoList(0, xIdx),8,0)	'企業CD…Numeric(8,0)
        Next
	    xSql = xSql & ") "
    End If
    If xintSearchMethod = G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_NAME Then
        '企業食材名称
        If Trim(xstrName) <> "" Then
	        xSql = xSql & "   AND ([M_業者企業食材].[企業食材名称] Like ? "
	        xSql = xSql & "        OR [M_業者企業食材].[企業食材ｶﾅ名称] Like ? )"
            Call xParameterList.AddVarchar("%" & xstrName & "%", 52)	    '企業食材名称…Varchar(50)
            Call xParameterList.AddVarchar("%" & xstrName & "%", 52)	    '企業食材ｶﾅ名称…Varchar(50)
        End If
        '規格
        If Trim(xstrKikaku) <> "" Then
	        xSql = xSql & "   AND ([M_業者企業食材].[規格] Like ? "
	        xSql = xSql & "        OR [M_業者企業食材].[規格ｶﾅ名称] Like ? )"
            Call xParameterList.AddVarchar("%" & xstrKikaku & "%", 22)	    '規格…Varchar(20)
            Call xParameterList.AddVarchar("%" & xstrKikaku & "%", 52)	    '規格ｶﾅ名称…Varchar(50)
        End If
    Else
        '企業食材CD
        Select Case xintCodeShite
        Case G_CON_SHITEI_METHOD_VALUE
            '値指定
            If Trim(xstrCodeFrom) <> "" Then
    	        xSql = xSql & "   AND [M_業者企業食材].[企業食材CD] = ? "
                Call xParameterList.AddVarchar(xstrCodeFrom, 13)	    '企業食材CD…Varchar(13)
    	    End If
        Case G_CON_SHITEI_METHOD_MULTIPLE
            '複数指定
            If Trim(xstrCodeMulti) <> "" Then
                xWkarrSyokuzai = Split(xstrCodeMulti, ",")
                xSql = xSql & "   AND [M_業者企業食材].[企業食材CD] IN ("
                For xIdx = 0 To UBound(xWkarrSyokuzai)
                    If xIdx = 0 Then
                        xSql = xSql & "?"
                    Else
                        xSql = xSql & ", ?"
                    End If
                    Call xParameterList.AddVarchar(Trim(xWkarrSyokuzai(xIdx)), 13)	'企業食材CD…Varchar(13)
                Next
                xSql = xSql & ") "
            End If
        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
            '前方一致
            If Trim(xstrCodeFrom) <> "" Then
    	        xSql = xSql & "   AND [M_業者企業食材].[企業食材CD] Like ? "
                Call xParameterList.AddVarchar(xstrCodeFrom & "%", 14)	'企業食材CD…Varchar(13)
    	    End If
        Case G_CON_SHITEI_METHOD_RANGE
            '範囲指定
            If xintDataType = G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_STRING Then
                '食材コードを文字列として扱う場合
                If Trim(xstrCodeFrom) <> "" Then
    	            xSql = xSql & "   AND [M_業者企業食材].[企業食材CD] >= ? "
                    Call xParameterList.AddVarchar(xstrCodeFrom, 13)	    '企業食材CD…Varchar(13)
    	        End If
                If Trim(xstrCodeTo) <> "" Then
    	            xSql = xSql & "   AND [M_業者企業食材].[企業食材CD] <= ? "
                    Call xParameterList.AddVarchar(xstrCodeTo, 13)	        '企業食材CD…Varchar(13)
    	        End If
            Else
                '食材コードを数値として扱う場合
                If Trim(xstrCodeFrom) <> "" Then
    	            xSql = xSql & "   AND "
    	            xSql = xSql & "     CASE WHEN ISNUMERIC([M_業者企業食材].[企業食材CD]) = 1 AND [M_業者企業食材].[企業食材CD] IS NOT NULL AND [M_業者企業食材].[企業食材CD] <> '' "
    	            xSql = xSql & "         THEN CONVERT(NUMERIC, [M_業者企業食材].[企業食材CD]) "
    	            xSql = xSql & "         ELSE 0 "    '文字列が含まれている場合は検索範囲外の0にして検索対象から外す
    	            xSql = xSql & "         END >= ? "
                    Call xParameterList.AddNumeric(xstrCodeFrom, 13, 0)	    '企業食材CD…Numeric(13, 0)
    	        End If
                If Trim(xstrCodeTo) <> "" Then
    	            xSql = xSql & "   AND "
    	            xSql = xSql & "     CASE WHEN ISNUMERIC([M_業者企業食材].[企業食材CD]) = 1 AND [M_業者企業食材].[企業食材CD] IS NOT NULL AND [M_業者企業食材].[企業食材CD] <> '' "
    	            xSql = xSql & "         THEN CONVERT(NUMERIC, [M_業者企業食材].[企業食材CD]) "
    	            xSql = xSql & "         ELSE 0 "    '文字列が含まれている場合は検索範囲外の0にして検索対象から外す
    	            xSql = xSql & "         END <= ? "
                    Call xParameterList.AddNumeric(xstrCodeTo, 13, 0)	    '企業食材CD…Numeric(13, 0)
    	        End If
    	    End If
        End Select
        '食材CDの型
        If xintDataType = G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_NUMBER Then
            '食材コードを数値として扱う場合
	        xSql = xSql & "   AND ISNUMERIC([M_業者企業食材].[企業食材CD]) = 1 "
        End If
    End If
    xSql = xSql & "   AND ([M_業者企業食材].[企業食材CD] <> '' AND [M_業者企業食材].[企業食材CD] IS NOT NULL) "
    '半製品情報
	xSql = xSql & "     UNION "
	xSql = xSql & "     SELECT "
	xSql = xSql & "          [M_企業食材].[企業CD] "
	xSql = xSql & "         ,[M_企業食材].[企業食材CD] "
	xSql = xSql & "         ,[M_企業食材].[企業食材名称] "
	xSql = xSql & "         ,'' AS 規格 "
	xSql = xSql & "         ,[M_企業食材].[大分類CD] "
	xSql = xSql & "         ,[M_企業食材].[中分類CD] "
	xSql = xSql & "     FROM [M_企業食材] WITH(NOLOCK) "
	If xKanrenKigyoCnt = 0 Then
	    '関連企業がない場合
	    xSql = xSql & "         WHERE [M_企業食材].[企業CD] = ?"
        Call xParameterList.AddNumeric(xlngLogonKigyoCd,8,0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8,0)
    Else
	    '関連企業がある場合
	    xSql = xSql & "         WHERE [M_企業食材].[企業CD] IN (?"
        Call xParameterList.AddNumeric(xlngLogonKigyoCd,8,0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8,0)
        For xIdx = 0 To UBound(xKanrenKigyoList, 2)
	        xSql = xSql & ", ?"
            Call xParameterList.AddNumeric(xKanrenKigyoList(0, xIdx),8,0)	'企業CD…Numeric(8,0)
        Next
	    xSql = xSql & ") "
    End If
    If xintSearchMethod = G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_NAME Then
        '企業食材名称
        If Trim(xstrName) <> "" Then
	        xSql = xSql & "   AND ([M_企業食材].[企業食材名称] Like ? "
	        xSql = xSql & "        OR [M_企業食材].[企業食材ｶﾅ名称] Like ? )"
            Call xParameterList.AddVarchar("%" & xstrName & "%", 52)	    '企業食材名称…Varchar(50)
            Call xParameterList.AddVarchar("%" & xstrName & "%", 52)	    '企業食材ｶﾅ名称…Varchar(50)
        End If
    Else
        '企業食材CD
        Select Case xintCodeShite
        Case G_CON_SHITEI_METHOD_VALUE
            '値指定
            If Trim(xstrCodeFrom) <> "" Then
    	        xSql = xSql & "   AND [M_企業食材].[企業食材CD] = ? "
                Call xParameterList.AddVarchar(xstrCodeFrom, 13)	    '企業食材CD…Varchar(13)
    	    End If
        Case G_CON_SHITEI_METHOD_MULTIPLE
            '複数指定
            If Trim(xstrCodeMulti) <> "" Then
                xWkarrSyokuzai = Split(xstrCodeMulti, ",")
                xSql = xSql & "   AND [M_企業食材].[企業食材CD] IN ("
                For xIdx = 0 To UBound(xWkarrSyokuzai)
                    If xIdx = 0 Then
                        xSql = xSql & "?"
                    Else
                        xSql = xSql & ", ?"
                    End If
                    Call xParameterList.AddVarchar(Trim(xWkarrSyokuzai(xIdx)), 13)	'企業食材CD…Varchar(13)
                Next
                xSql = xSql & ") "
            End If
        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
            '前方一致
            If Trim(xstrCodeFrom) <> "" Then
    	        xSql = xSql & "   AND [M_企業食材].[企業食材CD] Like ? "
                Call xParameterList.AddVarchar(xstrCodeFrom & "%", 14)	'企業食材CD…Varchar(13)
    	    End If
        Case G_CON_SHITEI_METHOD_RANGE
            '範囲指定
            If xintDataType = G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_STRING Then
                '食材コードを文字列として扱う場合
                If Trim(xstrCodeFrom) <> "" Then
	                xSql = xSql & "   AND [M_企業食材].[企業食材CD] >= ? "
                    Call xParameterList.AddVarchar(xstrCodeFrom, 13)	    '企業食材CD…Varchar(13)
	            End If
                If Trim(xstrCodeTo) <> "" Then
	                xSql = xSql & "   AND [M_企業食材].[企業食材CD] <= ? "
                    Call xParameterList.AddVarchar(xstrCodeTo, 13)	        '企業食材CD…Varchar(13)
	            End If
            Else
                '食材コードを数値として扱う場合
                If Trim(xstrCodeFrom) <> "" Then
    	            xSql = xSql & "   AND "
    	            xSql = xSql & "     CASE WHEN ISNUMERIC([M_企業食材].[企業食材CD]) = 1 AND [M_企業食材].[企業食材CD] IS NOT NULL AND [M_企業食材].[企業食材CD] <> '' "
    	            xSql = xSql & "         THEN CONVERT(NUMERIC, [M_企業食材].[企業食材CD]) "
    	            xSql = xSql & "         ELSE 0 "    '文字列が含まれている場合は検索範囲外の0にして検索対象から外す
    	            xSql = xSql & "         END >= ? "
                    Call xParameterList.AddNumeric(xstrCodeFrom, 13, 0)	    '企業食材CD…Numeric(13, 0)
    	        End If
                If Trim(xstrCodeTo) <> "" Then
    	            xSql = xSql & "   AND "
    	            xSql = xSql & "     CASE WHEN ISNUMERIC([M_企業食材].[企業食材CD]) = 1 AND [M_企業食材].[企業食材CD] IS NOT NULL AND [M_企業食材].[企業食材CD] <> '' "
    	            xSql = xSql & "         THEN CONVERT(NUMERIC, [M_企業食材].[企業食材CD]) "
    	            xSql = xSql & "         ELSE 0 "    '文字列が含まれている場合は検索範囲外の0にして検索対象から外す
    	            xSql = xSql & "         END <= ? "
                    Call xParameterList.AddNumeric(xstrCodeTo, 13, 0)	    '企業食材CD…Numeric(13, 0)
    	        End If
            End If
        End Select
        '食材CDの型
        If xintDataType = G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_NUMBER Then
            '食材コードを数値として扱う場合
	        xSql = xSql & "   AND ISNUMERIC([M_企業食材].[企業食材CD]) = 1 "
        End If
    End If
	xSql = xSql & "     AND [M_企業食材].[半製品区分] = 1 "
	xSql = xSql & ") AS WK_食材情報 "
	xSql = xSql & "LEFT JOIN M_企業 WITH(NOLOCK) "
	xSql = xSql & "  ON WK_食材情報.企業CD = [M_企業].[企業CD] "
	xSql = xSql & "LEFT JOIN M_大分類 WITH(NOLOCK) "
	xSql = xSql & "  ON WK_食材情報.企業CD = [M_大分類].[企業CD] "
	xSql = xSql & " AND WK_食材情報.大分類CD = [M_大分類].[大分類CD] "
	xSql = xSql & "LEFT JOIN M_中分類 WITH(NOLOCK) "
	xSql = xSql & "  ON WK_食材情報.企業CD = [M_中分類].[企業CD] "
	xSql = xSql & " AND WK_食材情報.大分類CD = [M_中分類].[大分類CD] "
	xSql = xSql & " AND WK_食材情報.中分類CD = [M_中分類].[中分類CD] "
	xSql = xSql & "LEFT JOIN M_大分類 AS WK_大分類 WITH(NOLOCK) "
	xSql = xSql & "  ON WK_大分類.企業CD = ? "
	xSql = xSql & " AND WK_食材情報.大分類CD = WK_大分類.大分類CD "
    Call xParameterList.AddNumeric(xlngLogonKigyoCd,8,0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8,0)
	xSql = xSql & "LEFT JOIN M_中分類 AS WK_中分類 WITH(NOLOCK) "
	xSql = xSql & "  ON WK_中分類.企業CD = ? "
	xSql = xSql & " AND WK_食材情報.大分類CD = WK_中分類.大分類CD "
	xSql = xSql & " AND WK_食材情報.中分類CD = WK_中分類.中分類CD "
    Call xParameterList.AddNumeric(xlngLogonKigyoCd,8,0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8,0)

    If xintSearchMethod = G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_LAST_CODE Then
        '最終コード検索時、企業毎の最大企業食材CDを取得してJOIN
    	xSql = xSql & "INNER JOIN ("
	    xSql = xSql & " SELECT 企業CD "
        If xintDataType = G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_STRING Then
            '食材コードを文字列として扱う場合
    	    xSql = xSql & "     , MAX([企業食材CD]) AS [企業食材CD] "
    	Else
            '食材コードを数値として扱う場合
    	    xSql = xSql & "     , CONVERT(NUMERIC, MAX([企業食材CD])) AS [企業食材CD] "
    	End If
	    xSql = xSql & " FROM ( "
	    xSql = xSql & "     SELECT "
	    xSql = xSql & "          [M_業者企業食材].[企業CD] "
	    xSql = xSql & "         ,[M_業者企業食材].[企業食材CD] "
	    xSql = xSql & "     FROM [M_業者企業食材] WITH(NOLOCK) "
	    xSql = xSql & "     INNER JOIN [M_企業仕入先] WITH(NOLOCK) "
	    xSql = xSql & "         ON [M_業者企業食材].[企業CD] = [M_企業仕入先].[企業CD] "
	    xSql = xSql & "        AND [M_業者企業食材].[業者CD] = [M_企業仕入先].[仕入先CD] "
	    xSql = xSql & "     LEFT JOIN [M_企業食材] WITH(NOLOCK) "
	    xSql = xSql & "         ON [M_業者企業食材].[企業CD] = [M_企業食材].[企業CD] "
	    xSql = xSql & "        AND [M_業者企業食材].[企業食材CD] = [M_企業食材].[企業食材CD] "
	    xSql = xSql & "        AND [M_企業食材].[半製品区分] = 0 "
	    If xKanrenKigyoCnt = 0 Then
	        '関連企業がない場合
	        xSql = xSql & "         WHERE [M_業者企業食材].[企業CD] = ?"
            Call xParameterList.AddNumeric(xlngLogonKigyoCd,8,0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8,0)
        Else
	        '関連企業がある場合
	        xSql = xSql & "         WHERE [M_業者企業食材].[企業CD] IN (?"
            Call xParameterList.AddNumeric(xlngLogonKigyoCd,8,0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8,0)
            For xIdx = 0 To UBound(xKanrenKigyoList, 2)
	            xSql = xSql & ", ?"
                Call xParameterList.AddNumeric(xKanrenKigyoList(0, xIdx),8,0)	'企業CD…Numeric(8,0)
            Next
	        xSql = xSql & ") "
        End If
        If xintSearchMethod = G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_NAME Then
            '企業食材名称
            If Trim(xstrName) <> "" Then
	            xSql = xSql & "   AND ([M_業者企業食材].[企業食材名称] Like ? "
	            xSql = xSql & "        OR [M_業者企業食材].[企業食材ｶﾅ名称] Like ? )"
                Call xParameterList.AddVarchar("%" & xstrName & "%", 52)	    '企業食材名称…Varchar(50)
                Call xParameterList.AddVarchar("%" & xstrName & "%", 52)	    '企業食材ｶﾅ名称…Varchar(50)
            End If
            '規格
            If Trim(xstrKikaku) <> "" Then
	            xSql = xSql & "   AND ([M_業者企業食材].[規格] Like ? "
	            xSql = xSql & "        OR [M_業者企業食材].[規格ｶﾅ名称] Like ? )"
                Call xParameterList.AddVarchar("%" & xstrKikaku & "%", 22)	    '規格…Varchar(20)
                Call xParameterList.AddVarchar("%" & xstrKikaku & "%", 52)	    '規格ｶﾅ名称…Varchar(50)
            End If
        Else
            '企業食材CD
            Select Case xintCodeShite
            Case G_CON_SHITEI_METHOD_VALUE
                '値指定
                If Trim(xstrCodeFrom) <> "" Then
    	            xSql = xSql & "   AND [M_業者企業食材].[企業食材CD] = ? "
                    Call xParameterList.AddVarchar(xstrCodeFrom, 13)	    '企業食材CD…Varchar(13)
    	        End If
            Case G_CON_SHITEI_METHOD_MULTIPLE
                '複数指定
                If Trim(xstrCodeMulti) <> "" Then
                    xWkarrSyokuzai = Split(xstrCodeMulti, ",")
                    xSql = xSql & "   AND [M_業者企業食材].[企業食材CD] IN ("
                    For xIdx = 0 To UBound(xWkarrSyokuzai)
                        If xIdx = 0 Then
                            xSql = xSql & "?"
                        Else
                            xSql = xSql & ", ?"
                        End If
                        Call xParameterList.AddVarchar(Trim(xWkarrSyokuzai(xIdx)), 13)	'企業食材CD…Varchar(13)
                    Next
                    xSql = xSql & ") "
                End If
            Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
                '前方一致
                If Trim(xstrCodeFrom) <> "" Then
    	            xSql = xSql & "   AND [M_業者企業食材].[企業食材CD] Like ? "
                    Call xParameterList.AddVarchar(xstrCodeFrom & "%", 14)	'企業食材CD…Varchar(13)
    	        End If
            Case G_CON_SHITEI_METHOD_RANGE
                '範囲指定
                If xintDataType = G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_STRING Then
                    '食材コードを文字列として扱う場合
                    If Trim(xstrCodeFrom) <> "" Then
    	                xSql = xSql & "   AND [M_業者企業食材].[企業食材CD] >= ? "
                        Call xParameterList.AddVarchar(xstrCodeFrom, 13)	    '企業食材CD…Varchar(13)
    	            End If
                    If Trim(xstrCodeTo) <> "" Then
    	                xSql = xSql & "   AND [M_業者企業食材].[企業食材CD] <= ? "
                        Call xParameterList.AddVarchar(xstrCodeTo, 13)	        '企業食材CD…Varchar(13)
    	            End If
                Else
                    '食材コードを数値として扱う場合
                    If Trim(xstrCodeFrom) <> "" Then
    	                xSql = xSql & "   AND "
    	                xSql = xSql & "     CASE WHEN ISNUMERIC([M_業者企業食材].[企業食材CD]) = 1 AND [M_業者企業食材].[企業食材CD] IS NOT NULL AND [M_業者企業食材].[企業食材CD] <> '' "
    	                xSql = xSql & "         THEN CONVERT(NUMERIC, [M_業者企業食材].[企業食材CD]) "
    	                xSql = xSql & "         ELSE 0 "    '文字列が含まれている場合は検索範囲外の0にして検索対象から外す
    	                xSql = xSql & "         END >= ? "
                        Call xParameterList.AddNumeric(xstrCodeFrom, 13, 0)	    '企業食材CD…Numeric(13, 0)
    	            End If
                    If Trim(xstrCodeTo) <> "" Then
        	            xSql = xSql & "   AND "
    	                xSql = xSql & "     CASE WHEN ISNUMERIC([M_業者企業食材].[企業食材CD]) = 1 AND [M_業者企業食材].[企業食材CD] IS NOT NULL AND [M_業者企業食材].[企業食材CD] <> '' "
    	                xSql = xSql & "         THEN CONVERT(NUMERIC, [M_業者企業食材].[企業食材CD]) "
    	                xSql = xSql & "         ELSE 0 "    '文字列が含まれている場合は検索範囲外の0にして検索対象から外す
    	                xSql = xSql & "         END <= ? "
                        Call xParameterList.AddNumeric(xstrCodeTo, 13, 0)	    '企業食材CD…Numeric(13, 0)
    	            End If
    	        End If
            End Select
            '食材CDの型
            If xintDataType = G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_NUMBER Then
                '食材コードを数値として扱う場合
	            xSql = xSql & "   AND ISNUMERIC([M_業者企業食材].[企業食材CD]) = 1 "
            End If
        End If
        '半製品情報
	    xSql = xSql & "     UNION "
	    xSql = xSql & "     SELECT "
	    xSql = xSql & "          [M_企業食材].[企業CD] "
	    xSql = xSql & "         ,[M_企業食材].[企業食材CD] "
	    xSql = xSql & "     FROM [M_企業食材] WITH(NOLOCK) "
	    If xKanrenKigyoCnt = 0 Then
	        '関連企業がない場合
	        xSql = xSql & "         WHERE [M_企業食材].[企業CD] = ?"
            Call xParameterList.AddNumeric(xlngLogonKigyoCd,8,0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8,0)
        Else
	        '関連企業がある場合
	        xSql = xSql & "         WHERE [M_企業食材].[企業CD] IN (?"
            Call xParameterList.AddNumeric(xlngLogonKigyoCd,8,0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8,0)
            For xIdx = 0 To UBound(xKanrenKigyoList, 2)
	            xSql = xSql & ", ?"
                Call xParameterList.AddNumeric(xKanrenKigyoList(0, xIdx),8,0)	'企業CD…Numeric(8,0)
            Next
	        xSql = xSql & ") "
        End If
        If xintSearchMethod = G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_NAME Then
            '企業食材名称
            If Trim(xstrName) <> "" Then
	            xSql = xSql & "   AND ([M_企業食材].[企業食材名称] Like ? "
	            xSql = xSql & "        OR [M_企業食材].[企業食材ｶﾅ名称] Like ? )"
                Call xParameterList.AddVarchar("%" & xstrName & "%", 52)	    '企業食材名称…Varchar(50)
                Call xParameterList.AddVarchar("%" & xstrName & "%", 52)	    '企業食材ｶﾅ名称…Varchar(50)
            End If
        Else
            '企業食材CD
            Select Case xintCodeShite
            Case G_CON_SHITEI_METHOD_VALUE
                '値指定
                If Trim(xstrCodeFrom) <> "" Then
    	            xSql = xSql & "   AND [M_企業食材].[企業食材CD] = ? "
                    Call xParameterList.AddVarchar(xstrCodeFrom, 13)	    '企業食材CD…Varchar(13)
    	        End If
            Case G_CON_SHITEI_METHOD_MULTIPLE
                '複数指定
                If Trim(xstrCodeMulti) <> "" Then
                    xWkarrSyokuzai = Split(xstrCodeMulti, ",")
                    xSql = xSql & "   AND [M_企業食材].[企業食材CD] IN ("
                    For xIdx = 0 To UBound(xWkarrSyokuzai)
                        If xIdx = 0 Then
                            xSql = xSql & "?"
                        Else
                            xSql = xSql & ", ?"
                        End If
                        Call xParameterList.AddVarchar(Trim(xWkarrSyokuzai(xIdx)), 13)	'企業食材CD…Varchar(13)
                    Next
                    xSql = xSql & ") "
                End If
            Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
                '前方一致
                If Trim(xstrCodeFrom) <> "" Then
    	            xSql = xSql & "   AND [M_企業食材].[企業食材CD] Like ? "
                    Call xParameterList.AddVarchar(xstrCodeFrom & "%", 14)	'企業食材CD…Varchar(13)
    	        End If
            Case G_CON_SHITEI_METHOD_RANGE
                '範囲指定
                If xintDataType = G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_STRING Then
                    '食材コードを文字列として扱う場合
                    If Trim(xstrCodeFrom) <> "" Then
    	                xSql = xSql & "   AND [M_企業食材].[企業食材CD] >= ? "
                        Call xParameterList.AddVarchar(xstrCodeFrom, 13)	    '企業食材CD…Varchar(13)
    	            End If
                    If Trim(xstrCodeTo) <> "" Then
    	                xSql = xSql & "   AND [M_企業食材].[企業食材CD] <= ? "
                        Call xParameterList.AddVarchar(xstrCodeTo, 13)	        '企業食材CD…Varchar(13)
    	            End If
                Else
                    '食材コードを数値として扱う場合
                    If Trim(xstrCodeFrom) <> "" Then
    	                xSql = xSql & "   AND "
    	                xSql = xSql & "     CASE WHEN ISNUMERIC([M_企業食材].[企業食材CD]) = 1 AND [M_企業食材].[企業食材CD] IS NOT NULL AND [M_企業食材].[企業食材CD] <> '' "
    	                xSql = xSql & "         THEN CONVERT(NUMERIC, [M_企業食材].[企業食材CD]) "
    	                xSql = xSql & "         ELSE 0 "    '文字列が含まれている場合は検索範囲外の0にして検索対象から外す
    	                xSql = xSql & "         END >= ? "
                        Call xParameterList.AddNumeric(xstrCodeFrom, 13, 0)	    '企業食材CD…Numeric(13, 0)
    	            End If
                    If Trim(xstrCodeTo) <> "" Then
        	            xSql = xSql & "   AND "
    	                xSql = xSql & "     CASE WHEN ISNUMERIC([M_企業食材].[企業食材CD]) = 1 AND [M_企業食材].[企業食材CD] IS NOT NULL AND [M_企業食材].[企業食材CD] <> '' "
    	                xSql = xSql & "         THEN CONVERT(NUMERIC, [M_企業食材].[企業食材CD]) "
    	                xSql = xSql & "         ELSE 0 "    '文字列が含まれている場合は検索範囲外の0にして検索対象から外す
    	                xSql = xSql & "         END <= ? "
                        Call xParameterList.AddNumeric(xstrCodeTo, 13, 0)	    '企業食材CD…Numeric(13, 0)
    	            End If
	            End If
            End Select
            '食材CDの型
            If xintDataType = G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_NUMBER Then
                '食材コードを数値として扱う場合
	            xSql = xSql & "   AND ISNUMERIC([M_企業食材].[企業食材CD]) = 1 "
            End If
    	    xSql = xSql & "     AND [M_企業食材].[半製品区分] = 1 "
        End If
    
    	xSql = xSql & " ) AS WK_最大企業食材CD情報 "
    	xSql = xSql & " GROUP BY 企業CD "
    	xSql = xSql & ") AS MAX_企業食材CD "
    	xSql = xSql & "  ON WK_食材情報.企業CD = MAX_企業食材CD.企業CD "
    	xSql = xSql & " AND WK_食材情報.企業食材CD = MAX_企業食材CD.企業食材CD "
    End If

    If xintSearchMethod = G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_BLANK_CODE Then
        '空きコード検索時
        xBlankCodeFor = CCur(xstrCodeTo) - (CCur(xstrCodeFrom) - 1)
        
        '[Z_連番]使用した連番に存在する企業食材CDのみを抽出したいのでRIGHT JOINを使用
    	xSql = xSql & "RIGHT JOIN ("
	    xSql = xSql & " SELECT "
	    xSql = xSql & "      [連番] + ? AS 企業食材CD "
	    xSql = xSql & "     ,'" & P_CON_BLANK_SHOKUZAI_NM & "' AS 企業食材名称 "
        Call xParameterList.AddNumeric(CCur(xstrCodeFrom) - 1, 13, 0)	    '企業食材CD-From…Numeric(13,0)
	    xSql = xSql & " FROM [Z_連番] WITH(NOLOCK) "
	    xSql = xSql & " WHERE [連番] <= ? "
        Call xParameterList.AddNumeric(xBlankCodeFor, 13, 0)	'企業食材CD-FromTo差分…Numeric(13,0)
	    xSql = xSql & ") AS WK_空きｺｰﾄﾞ "
	    xSql = xSql & "  ON WK_食材情報.[企業食材CD] = WK_空きｺｰﾄﾞ.[企業食材CD] "

        If xintTourokuzumi = 0 Then
            '登録済み食材コードを表示しない場合、WM_食材情報検索空きｺｰﾄﾞに存在するレコードのみ
	        xSql = xSql & "WHERE WK_食材情報.企業食材CD IS NULL "
        End If
    End If

    'ORDER BY
    If xintSearchMethod <> G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_NAME and _
       xintDataType = G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_NUMBER Then
    	'企業食材名称検索以外で食材コードを数値として扱う場合は数値型でソート
    	If xintSearchMethod = G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_BLANK_CODE Then
            '空きコード検索
        	xSql = xSql & "ORDER BY CONVERT(numeric, ISNULL(WK_食材情報.企業食材CD, WK_空きｺｰﾄﾞ.企業食材CD)) "
        Else
        	xSql = xSql & "ORDER BY CONVERT(numeric, WK_食材情報.企業食材CD) "
        End If
    Else
        '上記以外はそのまま文字列型でソート
    	xSql = xSql & "ORDER BY WK_食材情報.企業食材CD "
    End If
	xSql = xSql & ", WK_食材情報.企業CD "

	'SQL実行
	xResult = cfMkSearchTbl_Param(xSql, xParameterList, xintPageHoukou, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, "cfKigyoShokuzai_tmf420_Search_GetMeisaiData(KigyoShokuzai_tmf420_Search_ajax.asp)", "selectbox_param", xblnDebugMode) 
	Select Case xResult
	Case SQL_NG, SQL_DATA_NONE, SQL_DATA_DEL
    	Set xParameterList = Nothing
        Exit Function
    End Select
	
    cfKigyoShokuzai_tmf420_Search_GetMeisaiData = True

	Set xParameterList = Nothing

End Function


Function cfKigyoShokuzai_tmf420_Search_GetKanrenKigyo()
'************************************************************************
'*  関数名      : Sub cfKigyoShokuzai_tmf420_Search_GetKanrenKigyo
'*  機能概要    : 関連企業リストを取得する
'*  引数        : なし
'*  戻り値      : True:データ無し、正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.1.28   新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList

    cfKigyoShokuzai_tmf420_Search_GetKanrenKigyo = False
    
	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & "SELECT [関連企業CD] "
	xSql = xSql & "  FROM [MNT_関連企業登録設定] WITH(NOLOCK) "
	xSql = xSql & " WHERE [企業CD] = ? "
    Call xParameterList.AddNumeric(xlngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)

	'SQL実行
	xResult = cfMkArraySearchData_Param(xSql, xParameterList, xKanrenKigyoCnt, xKanrenKigyoList, "cfKigyoShokuzai_tmf420_SearchExistKanrenKigyo(KigyoShokuzai_tmf420_Search_ajax.asp)", "selectbox_param", xblnDebugMode)
	Select Case xResult
	Case SQL_DATA_NONE, SQL_SUCCESS
        cfKigyoShokuzai_tmf420_Search_GetKanrenKigyo = True
    End Select
	
	Set xParameterList = Nothing

End Function

Sub csKigyoShokuzai_tmf420_Search_CreateMessageHtml()
'************************************************************************
'*  関数名      : Sub csShiiresakiSearch_CreateMessageHtml
'*  機能概要    : エラーメッセージ表示HTMLを出力
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 15.1.28   新規作成 by 内田
'************************************************************************
 Dim xStrMessage

	Select Case xResult
	Case SQL_DATA_NONE
		'検索データはありませんでした。
		xStrMessage = MSG_INF007
	Case SQL_DATA_DEL
		'ユーザによりデータが削除されています。<br>検索をやり直してください。
		xStrMessage = MSG_ERR002
	Case SQL_NG
		'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		xStrMessage = MSG_ERR001
	End Select

	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

%>
<table align="center" width="100%">
<tr>
	<td class="forMessage" align="center"><%= xStrMessage %>
	    <input type="hidden" id="hidKigyoShokuzai_tmf420_Search<% = xstrSecond %>_ReturnVal" value="<%=xResult %>"
	</td>
	
</tr>
</table>
<%
End Sub

Sub csKigyoShokuzai_tmf420_Search_CreateMeisaiHtml(ByVal vResult, ByVal vintDispMaxCnt, ByVal vlngRcdNumber, ByVal vDataListCnt, ByVal vDataListTbl(), ByVal vSecond)
'************************************************************************
'*  関数名      : Sub csKigyoShokuzai_tmf420_Search_CreateMeisaiHtml
'*  機能概要    : 明細HTMLを出力
'*  引数        : ByVal vResult         : 検索結果(IN)
'*              : ByVal vintDispMaxCnt  : 1ページ最大表示件数(IN)
'*              : ByVal vlngRcdNumber   : 検索開始レコード位置(IN)
'*              : ByVal vDataListCnt    : データ件数(IN)
'*              : ByVal vDataListTbl    : データリスト(IN)
'*  備考        : 
'*  更新履歴    : Rev 15.1.28   新規作成 by 内田
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
	Dim xCurrentPage	    '現在ページ
    Dim xIdx
	Dim xKikakuText
	
	Dim xKigyoDisplay       '企業項目列の表示/非表示
	Dim xHaneiDisplay       '反映列の表示/非表示
	Dim xHaneiBtnDisplay    '反映ボタンの表示/非表示
	Dim xMeisaiBgColor      '明細背景色
	Dim xDaibunruiBgColor   '大分類の背景色
	Dim xChubunruiBgColor   '中分類の背景色
	Dim xFooterMsgKbn       '下部メッセージ表示区分(0:表示なし、1:"大分類／中分類マスタが～"、2:"企業食材コードの空き番号～")
	
	Dim xHaneiKigyoCd
	Dim xHaneiKigyoShokuzaiNm
	Dim xHaneiKikaku
	Dim xHaneiDaibunruiCd
	Dim xHaneiChubunruiCd

    xMaxPage = (vDataListCnt + vintDispMaxCnt - 1) \ vintDispMaxCnt
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
	xCurrentPage = CLng(vlngRcdNumber) / CLng(vintDispMaxCnt) + 1

    If xCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If vDataListCnt > 0 And xCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If

    If xKanrenKigyoCnt > 0 Then
        '関連企業に登録がある場合のみ企業CD・企業名称を表示
        xKigyoDisplay = "inline"
    Else
        xKigyoDisplay = "none"
    End If

    Select Case xintSearchMethod
    Case G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_CODE, G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_NAME
        '企業食材コード検索 or 企業食材名称検索
        If xintStartUpFlg = 0 and xKanrenKigyoCnt > 0 and Trim(xstrKigyoShokuzaiCdPrefixTxt) = "" Then
            '関連企業に登録がある場合かつ食材登録ルールで頭文字の設定がない場合、反映を表示
            xHaneiDisplay = "inline"
            xFooterMsgKbn = 1
        Else
            xHaneiDisplay = "none"
            xFooterMsgKbn = 0
        End If
    Case G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_LAST_CODE
        '最終コード検索
        xHaneiDisplay = "none"
        xFooterMsgKbn = 0
    Case G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_BLANK_CODE
        '空きコード検索
        If xintStartUpFlg = 0 and Trim(xstrKigyoShokuzaiCdPrefixTxt) = "" Then
            '明細から起動の場合
            xHaneiDisplay = "inline"
            xFooterMsgKbn = 2
        Else
            xHaneiDisplay = "none"
            xFooterMsgKbn = 0
        End If
    End Select
    
%>

<%'次へ、前へボタン%>
<table align="center">
<tr>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
         onclick="cfExecuteKigyoShokuzai_tmf420_Search<% = vSecond %>(1, (<% cwStr(vintDispMaxCnt) %> * (-1)));" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="cfExecuteKigyoShokuzai_tmf420_Search<% = vSecond %>(2, <% cwStr(vlngRcdNumber) %>);" />
    </td>
    <td width="140px" class="cell_right">
        <select class="selNum4" onfocus="this.prevValue=this.value;" 
         onchange="cfExecuteKigyoShokuzai_tmf420_Search<% = vSecond %>(1, (<% cwStr(vintDispMaxCnt) %> * (this.value - 2)));">
        <% If vDataListCnt > 0 Then %>
        <%  For xIdx = 1 To xMaxPage %>
            <option value="<% cwStr(xIdx) %>" <% = cfCompareToSelected(xIdx, xCurrentPage) %>><% cwStr(xIdx) %></option>
        <%  Next %>
        <% Else %>
            <option value="0" selected>0</option>
        <% End If %>
        </select>
        /<% = xMaxPage %>ページ
    </td>
    <td width="60px" class="cell_left">
        （<% = vDataListCnt %>件）
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
         onclick="cfExecuteKigyoShokuzai_tmf420_Search<% = vSecond %>(1, <% = vlngRcdNumber %>);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
         onclick="cfExecuteKigyoShokuzai_tmf420_Search<% = vSecond %>(1, (<% = vintDispMaxCnt %> * (<% = xMaxPage %> - 2)));" />
    </td>
</tr>
</table>


<%'明細部%>
<div style="width:100%; text-align:left;">
<%If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
    <table style="width:960px;">
<%Else %>
    <table style="width:930px;">
<%End If %>
<tr>
	<td class="common_search_cell_header cell_center" style="width:12%;">企業食材コード</td>
	<td class="common_search_cell_header cell_center" style="width:auto;">企業食材名称【規格】</td>
	<td class="common_search_cell_header cell_center" style="width:10%;display:<% cwStr(xKigyoDisplay)%>;">企業コード</td>
	<td class="common_search_cell_header cell_center" style="width:18%;display:<% cwStr(xKigyoDisplay)%>;">企業名称</td>
	<td class="common_search_cell_header cell_center" style="width:11%;">大分類</td>
	<td class="common_search_cell_header cell_center" style="width:11%;">中分類</td>
	<td class="common_search_cell_header cell_center" style="width:8%;display:<% cwStr(xHaneiDisplay)%>;">反映</td>
</tr>
</table>
</div>
<%If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
<div style="height:450px; width:977px; overflow-y:auto; text-align:left;">
<table style="width:960px;margin-bottom:10px;">
<%Else %>
<div style="height:450px; width:100%; overflow-y:auto; text-align:left;">
<table style="width:930px;margin-bottom:10px;">
<%End If %>
<% For xIdx = 0 To UBound(vDataListTbl, 2)
    '規格に設定がある場合のみ規格を表示
    If IsNull(vDataListTbl(P_CON_COL_KIKAKU, xIdx)) = True or Trim(vDataListTbl(P_CON_COL_KIKAKU, xIdx)) = "" Then
        xKikakuText = ""
    Else
        xKikakuText = "【" & vDataListTbl(P_CON_COL_KIKAKU, xIdx) & "】"
    End If
    
    xDaibunruiBgColor = ""
    xChubunruiBgColor = ""

    '大分類の背景色を設定
    If CInt(vDataListTbl(P_CON_COL_DAIBUNRUI_BG_COLOR, xIdx)) = 1 Then
        xDaibunruiBgColor = "cell_field_gray"
    End If

    '中分類の背景色を設定
    If CInt(vDataListTbl(P_CON_COL_DAIBUNRUI_BG_COLOR, xIdx)) = 1 or CInt(vDataListTbl(P_CON_COL_CHUBUNRUI_BG_COLOR, xIdx)) = 1 Then
        xChubunruiBgColor = "cell_field_gray"
    End If
    
    '反映ボタンの表示設定
    xHaneiBtnDisplay = "none"

    xMeisaiBgColor = "common_search_cell_field"
    Select Case xintSearchMethod
    Case G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_CODE, G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_NAME
        '企業食材コード検索 or 企業食材名称検索
        If CLng(vDataListTbl(P_CON_COL_KIGYO_CD, xIdx)) <> xlngLogonKigyoCd Then
            'ログイン企業の食材ではない場合、反映ボタンを表示する
            xHaneiBtnDisplay = "inline"
        End If
    Case G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_BLANK_CODE
        '空きコード検索
        If IsNull(vDataListTbl(P_CON_COL_KIGYO_CD, xIdx)) Then
            '空きコードのみ表示
            xHaneiBtnDisplay = "inline"
            xMeisaiBgColor = "cell_field"
        End If
    End Select
%>
<tr>
    <%'企業食材CD %>
	<td class="<%cwStr(xMeisaiBgColor)%> cell_right" style="width:12%;">
		<% cwStr(vDataListTbl(P_CON_COL_KIGYOSHOKUZAI_CD, xIdx)) %>
	</td>
    <%'企業食材名称【規格】 %>
	<td class="<%cwStr(xMeisaiBgColor)%> cell_left" style="width:auto;">
		<% cwStr(vDataListTbl(P_CON_COL_KIGYOSHOKUZAI_NM, xIdx)) %><% cwStr(xKikakuText) %>
	</td>
    <%'企業CD %>
	<td class="<%cwStr(xMeisaiBgColor)%> cell_right" style="width:10%;display:<% cwStr(xKigyoDisplay)%>;">
		<% cwStr(vDataListTbl(P_CON_COL_KIGYO_CD, xIdx)) %>
	</td>
    <%'企業名称 %>
	<td class="<%cwStr(xMeisaiBgColor)%> cell_left" style="width:18%;display:<% cwStr(xKigyoDisplay)%>;">
		<% cwStr(vDataListTbl(P_CON_COL_KIGYO_NM, xIdx)) %>
	</td>
    <%'大分類 %>
	<td class="<%cwStr(xMeisaiBgColor)%> cell_center <% cwStr(xDaibunruiBgColor) %>" style="width:11%;">
		<% cwStr(vDataListTbl(P_CON_COL_DAIBUNRUI_NM, xIdx)) %>
	</td>
    <%'中分類 %>
	<td class="<%cwStr(xMeisaiBgColor)%> cell_center <% cwStr(xChubunruiBgColor) %>" style="width:11%;">
		<% cwStr(vDataListTbl(P_CON_COL_CHUBUNRUI_NM, xIdx)) %>
	</td>
    <%'反映 %>
	<td class="<%cwStr(xMeisaiBgColor)%> cell_center" style="width:8%;display:<%=xHaneiDisplay%>;">
		<img src="<% cwStr(G_CON_IMG_BTN_SUB_MEISAI_HANEI) %>" class="img_button img_right" alt="反映" title="反映" style="display:<% cwStr(xHaneiBtnDisplay)%>;"
		 onclick="cfOnClickHanei_KigyoShokuzai_tmf420_Search<% = vSecond %>(<% = xIdx %>);">
	</td>

    <%'反映項目の値 %>
<%  xHaneiKigyoCd = cfTryCLng(vDataListTbl(P_CON_COL_KIGYO_CD, xIdx), 0)
    xHaneiKigyoShokuzaiNm = cfTryCStr(vDataListTbl(P_CON_COL_KIGYOSHOKUZAI_NM, xIdx))
    If xintSearchMethod = G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_BLANK_CODE and xHaneiKigyoShokuzaiNm = P_CON_BLANK_SHOKUZAI_NM Then
        '空きコード検索で"（空いている食材コードです）"は反映しないので空白に変換
        xHaneiKigyoShokuzaiNm = ""
    End If
    xHaneiKikaku = cfTryCStr(vDataListTbl(P_CON_COL_KIKAKU, xIdx))
	
	'中分類CD設定
    If CInt(vDataListTbl(P_CON_COL_DAIBUNRUI_BG_COLOR, xIdx)) = 1 or _
        CInt(vDataListTbl(P_CON_COL_CHUBUNRUI_BG_COLOR, xIdx)) = 1 or _
        cfTryCInt(vDataListTbl(P_CON_COL_CHUBUNRUI_CD, xIdx), 0) = 0 Then
    	'大分類or中分類が反映不可の場合、0固定
    	xHaneiChubunruiCd = 0
    Else
	    xHaneiChubunruiCd = cfTryCInt(vDataListTbl(P_CON_COL_CHUBUNRUI_CD, xIdx), 0)
        If xintChuBunruiValueType = G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_DAI_CHU_BUNRUI Then
            '大分類CD(4桁) + 中分類CD(4桁)
            xHaneiChubunruiCd = Right("0000" & CStr(vDataListTbl(P_CON_COL_DAIBUNRUI_CD, xIdx)), 4) & Right("0000" & CStr(xHaneiChubunruiCd), 4)
        End If
    End If
    
	'大分類CD設定
    If CInt(vDataListTbl(P_CON_COL_DAIBUNRUI_BG_COLOR, xIdx)) = 1 or cfTryCInt(vDataListTbl(P_CON_COL_DAIBUNRUI_CD, xIdx), 0) = 0 Then
    	'大分類が反映不可の場合、0固定
    	xHaneiDaibunruiCd = 0
    Else
    	xHaneiDaibunruiCd = cfTryCInt(vDataListTbl(P_CON_COL_DAIBUNRUI_CD, xIdx), 0)
        If xintDaiBunruiValueType = G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_KIGYO_DAI_BUNRUI Then
            '企業CD(8桁) + 大分類CD(4桁)
            xHaneiDaibunruiCd = Right("00000000" & CStr(xHaneiKigyoCd), 8) & Right("0000" & CStr(xHaneiDaibunruiCd), 4)
        End If
    End If

%>    
	<input type ="hidden" id="hidKigyoShokuzai_tmf420_Search<% = vSecond %>_KigyoShokuzaiCd<%=xIdx %>"  value= "<% cwStr(vDataListTbl(P_CON_COL_KIGYOSHOKUZAI_CD, xIdx))%>" />
	<input type ="hidden" id="hidKigyoShokuzai_tmf420_Search<% = vSecond %>_KigyoShokuzaiNm<%=xIdx %>"  value= "<% cwStr(xHaneiKigyoShokuzaiNm)%>" />
	<input type ="hidden" id="hidKigyoShokuzai_tmf420_Search<% = vSecond %>_Kikaku<%=xIdx %>"           value= "<% cwStr(xHaneiKikaku)%>" />
	<input type ="hidden" id="hidKigyoShokuzai_tmf420_Search<% = vSecond %>_Daibunrui<%=xIdx %>"        value= "<% cwStr(xHaneiDaibunruiCd)%>" />
	<input type ="hidden" id="hidKigyoShokuzai_tmf420_Search<% = vSecond %>_Chubunrui<%=xIdx %>"        value= "<% cwStr(xHaneiChubunruiCd)%>" />

</tr>
<% Next %>
</div>
</table>
<%If xFooterMsgKbn <> 0 Then %>
    <div class="forMessage" style="width:100%; text-align:left;">
    <%If xFooterMsgKbn = 1 Then %>
       ※
       <label class="cell_field cell_field_gray">&nbsp&nbsp&nbsp&nbsp</label>
       の項目は、大分類／中分類マスタがログイン企業のマスタ上に存在していないため、反映されない項目となります。
    <%Else %>
       ※
       <label class="cell_field">&nbsp&nbsp&nbsp&nbsp</label>
       の項目は、企業食材コードの空き番号となります。「反映」ﾎﾞﾀﾝ押下で、企業食材コードを元の画面に反映します。
    <%End If %>
    </div>
<%End If %>
<%
End Sub
%>
