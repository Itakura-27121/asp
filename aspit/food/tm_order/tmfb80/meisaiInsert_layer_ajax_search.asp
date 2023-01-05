<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfb80/const.asp"-->
<!--#INCLUDE FILE="../tmfb80/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmfb80/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'*              : Rev 14.12.25 include変更、レイヤーの上部に更新ボタンを追加 by 森川
'*  　　　　    : Rev 22.12.19 No.339 配送締時間設定へのアラート機能追加 by 村山
'************************************************************************
	'■変数宣言
	Dim xSeniKbn        '999以外→新規登録レイヤの検索実行から遷移
	Dim xSenimoto       '0→新規登録レイヤの検索実行から遷移、1→明細の設定ボタンからの遷移(戻るボタン表示用)
	Dim xintIdx         '-1→WKテーブル更新処理
	
	Dim apintSettei
	Dim apShiteibi
	
	Dim apIntHaisoBumonIdx_Layer
	Dim apIntHaisoBumonCD_Layer
	Dim apStrHaisoBumonName_Layer

	Dim apstrChikuCD_Layer
	Dim apStrChikuName_Layer
	
	Dim apstrTenpoIdx_Layer
	Dim apstrTenpoCD_Layer
	Dim apStrTenpoName_Layer

	Dim apIntHaisoPatternCD_Layer
	Dim apStrHaisoPatternName_Layer

    Dim apintHyojiKbn
    	
	Dim xstrArrChiku_Layer
	Dim xstrOtherChiku_Layer
	Dim xstrArrTenpo_Layer
	Dim xstrOtherTenpo_Layer
	
	Dim xstrALLTenpoCD  'セレクトボックス内全店舗CD(閉店店舗対応)
	
	Dim xArrUpdTaisho
    'xArrUpdTaisho(0)   地区CD
    'xArrUpdTaisho(1)   店舗CD
    'xArrUpdTaisho(2)   配送ﾊﾟﾀｰﾝCD
    'xArrUpdTaisho(3)   配送部門CD
    'xArrUpdTaisho(4)   地区店舗区分(0:全地区 1:地区 2:店舗)
    'xArrUpdTaisho(5)   休日区分(0:休日設定 1:追加配送 9:締時間)
    'xArrUpdTaisho(6)   設定区分(0:設定解除処理 1:設定処理)
	
	Const P_CON_CHIKU_CD        = 0
	Const P_CON_TENPO_CD        = 1
	Const P_CON_HAISO_PT_CD     = 2
	Const P_CON_HAISO_BUMON_CD  = 3
	Const P_CON_CHIKU_TENPO_KBN = 4
	Const P_CON_KYUJITU_KBN     = 5
	Const P_CON_SETTEI_KBN      = 6
	
	Dim xSetteiHacchubi
	Dim xSetteiHacchuShimejikan
	Dim xSetteiShimejikan
	Dim xSetteiKyujituKikan
	
	Dim apstrSessionID
	
    Dim apSettingKubun              '0:休日 1:配送 9:締時間
    
    Dim xInsCnt
	Dim apListCntLayer              '配送設定データ件数
	Dim apListTblLayer()            '配送設定データリスト

	Dim apListKihonChikuCnt         '基本設定ある地区データ件数
	Dim apListKihonChiku()          '基本設定ある地区データリスト

	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim aplngDataCount				'データ件数
	Dim aplngRecordCnt				'表示レコード件数
	Dim aparrRecordTbl()			'表示レコード配列
	Dim apintCurrentPage			'現在ページ
	Dim apstrSourceId				'イベント起動元ID
	Dim apRequestDataMap

    '締時間超過チェック用(22.12.19)
    Dim xShimejikanCheckList()
    Dim xLeadTimeCheckList()
    Dim xIdx
	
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

    apintDefault_ErrCd          = G_CON_RESULT_CODE_NG
	apstrSessionID		        = Session.SessionID
    apstrSysDate                = Format(cfSetDatetime(), "YYYY/MM/DD")
	
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrKitenDay               = apRequestDataMap.GetStr("hidKitenDay")

	xSeniKbn			        = apRequestDataMap.GetStrNullToDefault("dateTaishoKikanIns", "999")
	
	If xSeniKbn <> "999" Then
	    '新規登録レイヤの検索実行から遷移
	    xSenimoto                   = 0
	    xintIdx                     = 0
	    apShiteibi		            = apRequestDataMap.GetStr("dateTaishoKikanIns")

        If apstrWkComType = CON_TENPO Then
            '店舗（配送部門）ログイン時はログイン店舗コード・名称を設定
            apIntHaisoBumonCD_Layer       = aplngTenpoCd
            apStrHaisoBumonName_Layer   = Trim(Session("wk_BrcName"))
        Else
            '上記以外は選択配送部門CD(INDEX)を設定
            apIntHaisoBumonIdx_Layer    = apRequestDataMap.GetInt("idHaisoBumonSelectorLayer", 0)
        End If

	    apintSettei	                    = apRequestDataMap.GetInt("rdoSettei", P_CON_SETTEI_HAISO)

        apstrChikuCD_Layer              = apRequestDataMap.GetStr("idChikuSelectorLayer")
        apStrChikuName_Layer            = apRequestDataMap.GetStr("idChikuNameLayer")

        apstrTenpoIdx_Layer             = apRequestDataMap.GetStr("idTenpoSelectorLayer")
        apStrTenpoName_Layer            = apRequestDataMap.GetStr("idTenpoNameLayer")
        
        apIntHaisoPatternCD_Layer       = apRequestDataMap.GetLng("idHaisoSelectorLayer", 0)
        apStrHaisoPatternName_Layer     = apRequestDataMap.GetStr("idHaisoPatternNameLayer")
        
	    apintHyojiKbn	                = apRequestDataMap.GetInt("rdoHyojiKbn", P_CON_HYOJI_ALL)
        
	    xstrArrChiku_Layer = Split(apStrChikuName_Layer, ",")
	    xstrOtherChiku_Layer = ""
	    If UBound(xstrArrChiku_Layer) > 0 and Trim(xstrArrChiku_Layer(0)) <> "選択無し"Then
	        '地区が複数選択 and 選択無しを含まない
    	    xstrOtherChiku_Layer = "　その他" & UBound(xstrArrChiku_Layer) & "地区"
        End If
	    If Trim(xstrArrChiku_Layer(0)) = "選択無し"Then
	        '選択無しを含む複数選択の場合は"選択無し"
            apstrChikuCD_Layer    = "0"
            apStrChikuName_Layer  = "選択無し"
        End If
        
	    xstrArrTenpo_Layer = Split(apStrTenpoName_Layer, ",")
	    xstrOtherTenpo_Layer = ""
	    If UBound(xstrArrTenpo_Layer) > 0 and Trim(xstrArrTenpo_Layer(0)) <> "選択無し"Then
	        '店舗が複数選択 and 選択無しを含まない
    	    xstrOtherTenpo_Layer = "　その他" & UBound(xstrArrTenpo_Layer) & "店舗"
        End If
	    If Trim(xstrArrTenpo_Layer(0)) = "選択無し"Then
	        '選択無しを含む複数選択の場合は"選択無し"
            apstrTenpoIdx_Layer   = "0"
            apstrTenpoCD_Layer    = "0"
            apStrTenpoName_Layer  = "選択無し"
        End If
    Else
	    xintIdx                             = apRequestDataMap.GetLng("hidIdx", -1)
	    
	    If xintIdx <> -1 Then
    	    '明細の設定のボタン押下から遷移
    	    xSenimoto                       = 1
	        apShiteibi		                = apRequestDataMap.GetStr("hidNohinbi_" & xintIdx)

            apIntHaisoBumonCD_Layer         = apRequestDataMap.GetInt("hidHaisoBumonCD", 0)
            apStrHaisoBumonName_Layer       = apRequestDataMap.GetStr("hidHaisoBumonName")

	        apintSettei	                    = apRequestDataMap.GetInt("hidSetteiKbn_" & xintIdx, P_CON_SETTEI_HAISO)

            apstrChikuCD_Layer              = apRequestDataMap.GetStr("hidChikuCD_" & xintIdx)
            apStrChikuName_Layer            = apRequestDataMap.GetStr("hidChikuNM_" & xintIdx)

            apstrTenpoCD_Layer              = apRequestDataMap.GetStr("hidTenpoCD_" & xintIdx)
            apStrTenpoName_Layer            = apRequestDataMap.GetStr("hidTenpoNM_" & xintIdx)
            
            apIntHaisoPatternCD_Layer       = apRequestDataMap.GetLng("hidPatternCD_" & xintIdx, 0)
            apStrHaisoPatternName_Layer     = apRequestDataMap.GetStr("hidPatternNM_" & xintIdx)
            
	        apintHyojiKbn	                = apRequestDataMap.GetInt("hidHyojiKbn_" & xintIdx, P_CON_HYOJI_ALL)
        Else
	        '休日・追加配送・締時間ボタン押下時
    	    xSenimoto                       = apRequestDataMap.GetInt("hidSenimotoflg", 0)
	        apShiteibi		                = apRequestDataMap.GetStr("hidLayerShiteibi")

            apIntHaisoBumonCD_Layer         = apRequestDataMap.GetInt("hidLayerHaisoBumonCD", 0)
            apStrHaisoBumonName_Layer       = apRequestDataMap.GetStr("hidLayerHaisoBumonNm")

	        apintSettei	                    = apRequestDataMap.GetInt("hidLayerSettei", P_CON_SETTEI_HAISO)

            apstrChikuCD_Layer              = apRequestDataMap.GetStr("hidLayerChikuCD")
            apStrChikuName_Layer            = apRequestDataMap.GetStr("hidLayerChikuNm")

            apstrTenpoCD_Layer              = apRequestDataMap.GetStr("hidLayerTenpoCD")
            apStrTenpoName_Layer            = apRequestDataMap.GetStr("hidLayerTenpoNm")
            
            apIntHaisoPatternCD_Layer       = apRequestDataMap.GetLng("hidLayerHaisoPatternCD", 0)
            apStrHaisoPatternName_Layer     = apRequestDataMap.GetStr("hidLayerHaisoPatternNm")
            
	        apintHyojiKbn	                = apRequestDataMap.GetInt("hidLayerHyojiKbn", P_CON_HYOJI_ALL)
	        
	        xArrUpdTaisho                   = Split(apRequestDataMap.GetStr("hidTaishoBtnID"), "_")

    	    xSetteiHacchubi		            = apRequestDataMap.GetStr("hidSelKensakuHacchubi")
    	    xSetteiHacchuShimejikan         = apRequestDataMap.GetStr("idKensakuHacchuShimejikan")
    	    xSetteiShimejikan               = apRequestDataMap.GetStr("idKensakuShimeTime")
    	    xSetteiKyujituKikan             = apRequestDataMap.GetStr("idKensakuKyujitsu-Kikan")

        End If
    End If
	apblnIsError				= apRequestDataMap.GetBool("blnIsError")
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apintCurrentPage			= apRequestDataMap.GetInt("intCurrentPage", 1)
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_MeisaiSearchLayer()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
    If xintIdx <> -1 Then
        '検索実行時
	    If xSenimoto = 0 Then
	        '新規登録レイヤの検索実行から遷移
            Call asCreateHtml_Meisai_HeaderLayer()
        End If

	    If apintDefault_ErrCd = G_CON_RESULT_CODE_SUCCESSFUL Then
		    Call asCreateHtml_Meisai_SearchLayer()
		    Call asCreateHtml_Meisai_SearchLayerFrame()
	    Else
		    Call asCreateHtml_Meisai_Search_ErrorLayer()
	    End If
    Else
        '休日・追加配送・締時間ボタン押下時(明細部分のみ再描画)
	    If apintDefault_ErrCd = G_CON_RESULT_CODE_SUCCESSFUL Then
		    Call asCreateHtml_Meisai_SearchLayerFrame()
	    Else
		    Call asCreateHtml_Meisai_Search_ErrorLayer()
	    End If
    End If
    
	Set apRequestDataMap = Nothing
	
Sub asMain_MeisaiSearchLayer()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
	
	If apblnIsError Then
		'エラー動作の確認
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
		Exit Sub
	End If
	
	If xSeniKbn <> "999" Then
	    '新規登録レイヤの検索実行から遷移
        '----------------------------------------------
        '　配送部門CD取得
        '----------------------------------------------
        If apstrwkComType <> CON_TENPO Then
            If Not(afGetTenpo(apIntHaisoBumonCD_Layer, apIntHaisoBumonIdx_Layer, G_CON_TENPO_KBN_HAISOU)) Then 
	            Exit Sub
            End If
        End If

        '----------------------------------------------
        '　店舗CD取得
        '----------------------------------------------
        If apstrTenpoCD_Layer <> "0" Then
            If Not(afGetTenpo(apstrTenpoCD_Layer, apstrTenpoIdx_Layer, G_CON_TENPO_KBN_ALL)) Then 
                Exit Sub
            End If
        Else
            '店舗選択なしの場合はセレクトボックス内の全店舗CD取得
            If Not(afGetAllTenpoCD(xstrALLTenpoCD, 0)) Then 
                Exit Sub
            End If
        End If
    End If

    If xintIdx <> -1 Then
	    '--------------------------------------------------------
	    ' 明細表示用データを取得
	    '--------------------------------------------------------
	    If Not afGetInsertDateCreate() Then
		    Exit Sub
	    End If
    Else
	    '--------------------------------------------------------
	    ' 明細表示用データを取得(WM_配送ｶﾚﾝﾀﾞ更新)
	    '--------------------------------------------------------
	    If Not afUpdateWk() Then
		    Exit Sub
	    End If
    End If

    '--------------------------------------------------------
    ' 基本設定がある地区CDを取得
    '--------------------------------------------------------
    If Not afGetKihonChikuCD() Then
	    Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 締時間が24:00～28:00であるかのチェック
    '--------------------------------------------------------
    Redim Preserve xShimejikanCheckList(UBound(apListTblLayer, 2)) 'チェックの結果を入れるための配列  

    For xIdx = 0 To UBound(apListTblLayer, 2)
        If CStr(apListTblLayer(P_CON_COL_L_TENPO_CD, xIdx)) <> 0 Then
            xShimejikanCheckList(xIdx) = afExistShimeTimeCheck(CStr(apListTblLayer(P_CON_COL_L_TENPO_CD, xIdx)), CStr(apListTblLayer(P_CON_COL_L_CHIKU_CD, xIdx)), CStr(apListTblLayer(P_CON_COL_L_HAISO_PATTERN_CD, xIdx)), CStr(apIntHaisoBumonCD_Layer), WeekDayName(WeekDay(apShiteibi), true))
        End If
    Next

    '--------------------------------------------------------
    ' リードタイムが当日であるかのチェック
    '--------------------------------------------------------
    Redim Preserve xLeadTimeCheckList(UBound(apListTblLayer, 2)) 'チェックの結果を入れるための配列  

    For xIdx = 0 To UBound(apListTblLayer, 2)
        If CStr(apListTblLayer(P_CON_COL_L_TENPO_CD, xIdx)) <> 0 Then
            xLeadTimeCheckList(xIdx) = afTouJitsuDataCheck(CStr(apListTblLayer(P_CON_COL_L_TENPO_CD, xIdx)), CStr(apListTblLayer(P_CON_COL_L_CHIKU_CD, xIdx)), CStr(apListTblLayer(P_CON_COL_L_HAISO_PATTERN_CD, xIdx)), CStr(apIntHaisoBumonCD_Layer), WeekDayName(WeekDay(apShiteibi), true))
        End If  
    Next
	
    apintDefault_ErrCd = G_CON_RESULT_CODE_SUCCESSFUL
    
End Sub


Function afGetTenpo(ByRef rSelectCd, ByVal vSelectIdx, ByVal vTenpoKbn)
'************************************************************************
'*  関数名      : Function afGetTenpo
'*  機能概要    : 店舗(配送部門)CDを取得
'*  引数        : ByRef rTenpoCd    : 選択店舗CD(OUT)
'*		        : ByVal vSelectIdx  : 選択店舗INDEX(IN)
'*		        : ByVal vTenpoKbn   : 店舗区分(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
	afGetTenpo = False
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
	xSql = xSql & "  [店舗CD]"
	xSql = xSql & " ,[店舗名称]"
	xSql = xSql & " FROM [M_店舗] WITH (NOLOCK)"	
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, vTenpoKbn, apstrKitenDay, "0", vSelectIdx, xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	xSql = xSql & ")"
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpo(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
	Case Else
		'SQL_SUCCESS
		For xIdx = 0 To UBound(xTempTbl, 2)
		    If xIdx = 0 Then
    		    rSelectCd = xTempTbl(0, 0)
		    Else
    		    rSelectCd = rSelectCd & "," & xTempTbl(0, xIdx)
		    End If
		Next

		'配送部門の場合、配送部門名取得
		If vTenpoKbn = G_CON_TENPO_KBN_HAISOU Then
    	    apStrHaisoBumonName_Layer = xTempTbl(1, 0)
		End If

		afGetTenpo = True
	End Select
	
	Set xParameterList = Nothing
	
End Function

Function afGetAllTenpoCD(ByRef rSelectCd, ByVal vSelectIdx)
'************************************************************************
'*  関数名      : Function afGetAllTenpoCD
'*  機能概要    : 全店舗CDを取得
'*  引数        : ByRef rTenpoCd    : 選択店舗CD(OUT)
'*		        : ByVal vSelectIdx  : 選択店舗INDEX(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
	afGetAllTenpoCD = False
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
	xSql = xSql & "  [店舗CD]"
	xSql = xSql & " ,[店舗名称]"
	xSql = xSql & " FROM [M_店舗] WITH (NOLOCK)"	
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, "0", vSelectIdx, xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	xSql = xSql & ")"
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetAllTenpoCD(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
	Case Else
		'SQL_SUCCESS
		rSelectCd = 0
		For xIdx = 0 To UBound(xTempTbl, 2)
		    rSelectCd = rSelectCd & "," & xTempTbl(0, xIdx)
		Next

		afGetAllTenpoCD = True
	End Select
	
	Set xParameterList = Nothing
	
End Function

'************************************************************************
'*	関数名      : afGetInsertDateCreate
'*	機能概要    : データ取得
'*	引数        : 無し
'*	備考        : true:取得OK、false:取得NG
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
Function afGetInsertDateCreate()

    Dim xSql
    Dim xParameterList
    Dim xstrArrTemp
    Dim xIdx
    Dim xstrWhere

    afGetInsertDateCreate = False    '初期値でFalse

	Set xParameterList = New ParameterList

    'データをWKテーブルに格納
	xSql = ""
	xSql = xSql & "INSERT INTO WM_配送ｶﾚﾝﾀﾞ "
	xSql = xSql & " (SESSIONID "
	xSql = xSql & " ,作成日時 "
	xSql = xSql & " ,企業CD "
	xSql = xSql & " ,地区CD "
	xSql = xSql & " ,地区名称 "
	xSql = xSql & " ,店舗CD "
	xSql = xSql & " ,店舗名称 "
	xSql = xSql & " ,納品日 "
	xSql = xSql & " ,配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & " ,配送部門CD "
	xSql = xSql & " ,全地区_休日区分 "
	xSql = xSql & " ,全地区_発注日 "
	xSql = xSql & " ,全地区_締時間 "
	xSql = xSql & " ,全地区_休日期間 "
	xSql = xSql & " ,地区_休日区分 "
	xSql = xSql & " ,地区_発注日 "
	xSql = xSql & " ,地区_締時間 "
	xSql = xSql & " ,地区_休日期間 "
	xSql = xSql & " ,店舗_休日区分 "
	xSql = xSql & " ,店舗_発注日 "
	xSql = xSql & " ,店舗_締時間 "
	xSql = xSql & " ,店舗_休日期間 "
	xSql = xSql & " ,明細ﾌﾗｸﾞ "
	xSql = xSql & " ,全地区_更新ﾌﾗｸﾞ "
	xSql = xSql & " ,地区_更新ﾌﾗｸﾞ "
	xSql = xSql & " ,店舗_更新ﾌﾗｸﾞ "
	xSql = xSql & " ) "
	xSql = xSql & "SELECT "
	xSql = xSql & "  ? "    'SESSIONID
	xSql = xSql & " ,? "    'システム日時
	Call xParameterList.AddVarchar(apstrSessionID, 20)          'SessionID
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     'ワーク作成日時
	xSql = xSql & " ,地区店舗.企業CD "
	xSql = xSql & " ,地区店舗.地区CD "
	xSql = xSql & " ,地区店舗.地区名称 "
	xSql = xSql & " ,地区店舗.店舗CD "
	xSql = xSql & " ,地区店舗.店舗名称 "
	xSql = xSql & " ,? "    '納品日
	xSql = xSql & " ,? "    '配送ﾊﾟﾀｰﾝCD
	xSql = xSql & " ,? "    '配送部門CD
	Call xParameterList.AddVarchar(apShiteibi, 10)                  '指定日
    Call xParameterList.AddNumeric(apIntHaisoPatternCD_Layer, 8, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric8, 0)
    Call xParameterList.AddNumeric(apIntHaisoBumonCD_Layer, 8, 0)	'配送部門CD:Numeric(8, 0)
	If apintSettei = P_CON_SETTEI_HAISO Then
	    '配送の場合
	    '**全地区
	    xSql = xSql & " ,CASE "
	    xSql = xSql & "     WHEN 全地区.発注日 = '' THEN 0 "
	    xSql = xSql & "     WHEN 全地区.発注日 IS NOT NULL THEN 1 "
	    xSql = xSql & "     ELSE 9 "
	    xSql = xSql & "     END AS 全地区_休日区分 "
	    xSql = xSql & " ,全地区.発注日 AS 全地区_発注日 "
	    xSql = xSql & " ,締時間全地区.発注締時間 AS 全地区_締時間 "
	    xSql = xSql & " ,0 AS 全地区_休日期間 "
	    '**地区
	    xSql = xSql & " ,CASE "
	    xSql = xSql & "     WHEN 配送地区.発注日 = '' THEN 0 "
	    xSql = xSql & "     WHEN 配送地区.発注日 IS NOT NULL THEN 1 "
	    xSql = xSql & "     ELSE 9 "
	    xSql = xSql & "     END AS 地区_休日区分 "
	    xSql = xSql & " ,配送地区.発注日 AS 地区_発注日 "
	    xSql = xSql & " ,締時間地区.発注締時間 AS 地区_締時間 "
	    xSql = xSql & " ,0 AS 地区_休日期間 "
	    '**店舗
        If apintHyojiKbn = P_CON_HYOJI_ALL Then
            '表示区分「全て」
            xSql = xSql & " ,CASE "
            xSql = xSql & "     WHEN 配送店舗.発注日 = '' THEN 0 "
            xSql = xSql & "     WHEN 配送店舗.発注日 IS NOT NULL THEN 1 "
            xSql = xSql & "     ELSE 9 "
            xSql = xSql & "     END AS 店舗_休日区分 "
            xSql = xSql & " ,配送店舗.発注日 AS 店舗_発注日 "
            xSql = xSql & " ,締時間店舗.発注締時間 AS 店舗_締時間 "
            xSql = xSql & " ,0 AS 店舗_休日期間 "
            xSql = xSql & " ,CASE WHEN 配送店舗.発注日 IS NOT NULL "
            xSql = xSql & "     THEN 2 "
            xSql = xSql & "     ELSE "
            xSql = xSql & "         CASE WHEN 配送地区.発注日 IS NOT NULL "
            xSql = xSql & "             THEN 1 "
            xSql = xSql & "             ELSE 0 "
            xSql = xSql & "             END "
            xSql = xSql & "     END AS 明細ﾌﾗｸﾞ "
        Else
            '表示区分「店舗非表示」
            xSql = xSql & " ,NULL AS 店舗_休日区分 "
            xSql = xSql & " ,NULL AS 店舗_発注日 "
            xSql = xSql & " ,NULL AS 店舗_締時間 "
            xSql = xSql & " ,NULL AS 店舗_休日期間 "
            xSql = xSql & " ,CASE WHEN 配送地区.発注日 IS NOT NULL "
            xSql = xSql & "     THEN 1 "
            xSql = xSql & "     ELSE 0 "
            xSql = xSql & "     END AS 明細ﾌﾗｸﾞ "
        End If
    Else
        '締時間の場合
	    '**全地区
	    xSql = xSql & " ,NULL AS 全地区_休日区分 "
	    xSql = xSql & " ,NULL AS 全地区_発注日 "
	    xSql = xSql & " ,締時間全地区.発注締時間 AS 全地区_締時間 "
	    xSql = xSql & " ,NULL AS 全地区_休日期間 "
	    '**地区
	    xSql = xSql & " ,NULL AS 地区_休日区分 "
	    xSql = xSql & " ,NULL AS 地区_発注日 "
	    xSql = xSql & " ,締時間地区.発注締時間 AS 地区_締時間 "
	    xSql = xSql & " ,NULL AS 地区_休日期間 "
	    '**店舗
        If apintHyojiKbn = P_CON_HYOJI_ALL Then
            '表示区分「全て」
            xSql = xSql & " ,NULL AS 店舗_休日区分 "
            xSql = xSql & " ,NULL AS 店舗_発注日 "
            xSql = xSql & " ,締時間店舗.発注締時間 AS 店舗_締時間 "
            xSql = xSql & " ,NULL AS 店舗_休日期間 "
            xSql = xSql & " ,CASE WHEN 締時間店舗.発注締時間 IS NOT NULL "
            xSql = xSql & "     THEN 2 "
            xSql = xSql & "     ELSE "
            xSql = xSql & "         CASE WHEN 締時間地区.発注締時間 IS NOT NULL "
            xSql = xSql & "             THEN 1 "
            xSql = xSql & "             ELSE 0 "
            xSql = xSql & "             END "
            xSql = xSql & "     END AS 明細ﾌﾗｸﾞ "
        Else
            '表示区分「店舗非表示」
            xSql = xSql & " ,NULL AS 店舗_休日区分 "
            xSql = xSql & " ,NULL AS 店舗_発注日 "
            xSql = xSql & " ,NULL AS 店舗_締時間 "
            xSql = xSql & " ,NULL AS 店舗_休日期間 "
            xSql = xSql & " ,CASE WHEN 締時間地区.発注締時間 IS NOT NULL "
            xSql = xSql & "     THEN 1 "
            xSql = xSql & "     ELSE 0 "
            xSql = xSql & "     END AS 明細ﾌﾗｸﾞ "
        End If
    End If
	xSql = xSql & " ,0 AS 全地区_更新ﾌﾗｸﾞ "
	xSql = xSql & " ,0 AS 地区_更新ﾌﾗｸﾞ "
	xSql = xSql & " ,0 AS 店舗_更新ﾌﾗｸﾞ "
'地区店舗
	xSql = xSql & "FROM ( "
	If xSeniKbn <> "999" Then
	    '新規登録レイヤの検索実行から遷移(基本設定がある先のみ)
        '--全地区・全店舗
        xSql = xSql & "     SELECT "
        xSql = xSql & "          M_配送部門用配送基本2014.企業CD AS 企業CD "
        xSql = xSql & "         ,0 AS 地区CD "
        xSql = xSql & "         ,'全地区' AS 地区名称 "
        xSql = xSql & "         ,0 AS 店舗CD "
        xSql = xSql & "         ,'全店舗' AS 店舗名称 "
        xSql = xSql & "     FROM M_配送部門用配送基本2014 "
        xSql = xSql & "     WHERE M_配送部門用配送基本2014.企業CD = ? "
        xSql = xSql & "       AND M_配送部門用配送基本2014.地区CD = 0 "
        xSql = xSql & "       AND M_配送部門用配送基本2014.店舗CD = 0 "
        xSql = xSql & "       AND M_配送部門用配送基本2014.配送部門CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apIntHaisoBumonCD_Layer, 4, 0)	'配送部門CD:Numeric(4, 0)
        If apIntHaisoPatternCD_Layer <> 99999 Then
            '全配送以外の時は配送ﾊﾟﾀｰﾝを条件に追加
            xSql = xSql & "       AND M_配送部門用配送基本2014.配送ﾊﾟﾀｰﾝCD = ? "
            Call xParameterList.AddNumeric(apIntHaisoPatternCD_Layer, 4, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
        End If
        '--全店舗
        xSql = xSql & "     UNION "
        xSql = xSql & "     SELECT "
        xSql = xSql & "          M_地区.企業CD "
        xSql = xSql & "         ,M_店舗.地区CD "
        xSql = xSql & "         ,M_地区.地区名称 "
        xSql = xSql & "         ,M_店舗.店舗CD "
        xSql = xSql & "         ,M_店舗.店舗名称 "
        xSql = xSql & "     FROM M_地区 "
        xSql = xSql & "     INNER JOIN M_店舗 "
        xSql = xSql & "         ON M_地区.地区CD = M_店舗.地区CD "
        xSql = xSql & "        AND M_地区.企業CD = M_店舗.企業CD "
        xSql = xSql & "     INNER JOIN M_配送部門用配送基本2014 "
        xSql = xSql & "         ON M_地区.企業CD = M_配送部門用配送基本2014.企業CD "
        xSql = xSql & "     WHERE M_地区.企業CD = ? "
        xSql = xSql & "       AND M_配送部門用配送基本2014.地区CD = 0 "
        xSql = xSql & "       AND M_配送部門用配送基本2014.店舗CD = 0 "
        xSql = xSql & "       AND M_配送部門用配送基本2014.配送部門CD = ? "
        xSql = xSql & "       AND M_店舗.店舗CD <> ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apIntHaisoBumonCD_Layer, 4, 0)	'配送部門CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(apIntHaisoBumonCD_Layer, 4, 0)	'配送部門CD:Numeric(4, 0)
        If apIntHaisoPatternCD_Layer <> 99999 Then
            '全配送以外の時は配送ﾊﾟﾀｰﾝを条件に追加
            Call xParameterList.AddNumeric(apIntHaisoPatternCD_Layer, 4, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
            xSql = xSql & "       AND M_配送部門用配送基本2014.配送ﾊﾟﾀｰﾝCD = ? "
        End If
        '--地区
        xSql = xSql & "     UNION "
        xSql = xSql & "     SELECT "
        xSql = xSql & "          M_地区.企業CD "
        xSql = xSql & "         ,M_店舗.地区CD "
        xSql = xSql & "         ,M_地区.地区名称 "
        xSql = xSql & "         ,M_店舗.店舗CD "
        xSql = xSql & "         ,M_店舗.店舗名称 "
        xSql = xSql & "     FROM M_地区 "
        xSql = xSql & "     INNER JOIN M_店舗 "
        xSql = xSql & "         ON M_地区.地区CD = M_店舗.地区CD "
        xSql = xSql & "        AND M_地区.企業CD = M_店舗.企業CD "
        xSql = xSql & "     INNER JOIN M_配送部門用配送基本2014 "
        xSql = xSql & "         ON M_地区.企業CD = M_配送部門用配送基本2014.企業CD "
        xSql = xSql & "        AND M_地区.地区CD = M_配送部門用配送基本2014.地区CD "
        xSql = xSql & "     WHERE M_地区.企業CD = ? "
        xSql = xSql & "       AND M_配送部門用配送基本2014.地区CD <> 0 "
        xSql = xSql & "       AND M_配送部門用配送基本2014.店舗CD = 0 "
        xSql = xSql & "       AND M_配送部門用配送基本2014.配送部門CD = ? "
        xSql = xSql & "       AND M_店舗.店舗CD <> ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apIntHaisoBumonCD_Layer, 4, 0)	'配送部門CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(apIntHaisoBumonCD_Layer, 4, 0)	'配送部門CD:Numeric(4, 0)
        If apIntHaisoPatternCD_Layer <> 99999 Then
            '全配送以外の時は配送ﾊﾟﾀｰﾝを条件に追加
            xSql = xSql & "       AND M_配送部門用配送基本2014.配送ﾊﾟﾀｰﾝCD = ? "
            Call xParameterList.AddNumeric(apIntHaisoPatternCD_Layer, 4, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
        End If
        '--店舗
        xSql = xSql & "     UNION "
        xSql = xSql & "     SELECT "
        xSql = xSql & "          M_地区.企業CD "
        xSql = xSql & "         ,M_店舗.地区CD "
        xSql = xSql & "         ,M_地区.地区名称 "
        xSql = xSql & "         ,M_店舗.店舗CD "
        xSql = xSql & "         ,M_店舗.店舗名称 "
        xSql = xSql & "     FROM M_地区 "
        xSql = xSql & "     INNER JOIN M_店舗 "
        xSql = xSql & "         ON M_地区.地区CD = M_店舗.地区CD "
        xSql = xSql & "        AND M_地区.企業CD = M_店舗.企業CD "
        xSql = xSql & "     INNER JOIN M_配送部門用配送基本2014 "
        xSql = xSql & "         ON M_店舗.企業CD = M_配送部門用配送基本2014.企業CD "
        xSql = xSql & "        AND M_店舗.店舗CD = M_配送部門用配送基本2014.店舗CD "
        xSql = xSql & "     WHERE M_地区.企業CD = ? "
        xSql = xSql & "       AND M_配送部門用配送基本2014.地区CD = 0 "
        xSql = xSql & "       AND M_配送部門用配送基本2014.店舗CD <> 0 "
        xSql = xSql & "       AND M_配送部門用配送基本2014.配送部門CD = ? "
        xSql = xSql & "       AND M_店舗.店舗CD <> ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apIntHaisoBumonCD_Layer, 4, 0)	'配送部門CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(apIntHaisoBumonCD_Layer, 4, 0)	'配送部門CD:Numeric(4, 0)
        If apIntHaisoPatternCD_Layer <> 99999 Then
            '全配送以外の時は配送ﾊﾟﾀｰﾝを条件に追加
            xSql = xSql & "       AND M_配送部門用配送基本2014.配送ﾊﾟﾀｰﾝCD = ? "
            Call xParameterList.AddNumeric(apIntHaisoPatternCD_Layer, 4, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
        End If
    Else
	    '新規登録レイヤ以外から遷移
	    '--全地区・全店舗
	    xSql = xSql & "     SELECT "
	    xSql = xSql & "          企業CD "
	    xSql = xSql & "         ,0 AS 地区CD "
	    xSql = xSql & "         ,'全地区' AS 地区名称 "
	    xSql = xSql & "         ,0 AS 店舗CD "
	    xSql = xSql & "         ,'全店舗' AS 店舗名称 "
	    xSql = xSql & "     FROM M_企業 "
	    xSql = xSql & "     WHERE 企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	    '--地区・店舗
	    xSql = xSql & "     UNION "
	    xSql = xSql & "     SELECT "
	    xSql = xSql & "          M_地区.企業CD "
	    xSql = xSql & "         ,M_店舗.地区CD "
	    xSql = xSql & "         ,M_地区.地区名称 "
	    xSql = xSql & "         ,M_店舗.店舗CD "
	    xSql = xSql & "         ,M_店舗.店舗名称 "
	    xSql = xSql & "     FROM M_地区 "
	    xSql = xSql & "     INNER JOIN M_店舗 "
	    xSql = xSql & "         ON M_地区.地区CD = M_店舗.地区CD "
	    xSql = xSql & "        AND M_地区.企業CD = M_店舗.企業CD "
	    xSql = xSql & "     WHERE M_地区.企業CD = ? "
	    xSql = xSql & "       AND M_店舗.店舗CD <> ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apIntHaisoBumonCD_Layer, 4, 0)	'配送部門CD:Numeric(4, 0)
    End If
	xSql = xSql & "     ) AS 地区店舗 "
	If apintSettei = P_CON_SETTEI_HAISO Then
	    '配送の場合
        '配送データ(全地区用)
	    xSql = xSql & "LEFT JOIN ( "
	    xSql = xSql & "     SELECT "
	    xSql = xSql & "          企業CD "
	    xSql = xSql & "         ,地区CD "
	    xSql = xSql & "         ,店舗CD "
	    xSql = xSql & "         ,発注日 "
	    xSql = xSql & "     FROM M_配送ｶﾚﾝﾀﾞ "
	    xSql = xSql & "     WHERE 企業CD = ? "
	    xSql = xSql & "       AND 配送部門CD = ? "
	    xSql = xSql & "       AND 配送ﾊﾟﾀｰﾝCD = ? "
	    xSql = xSql & "       AND 納品日 = ? "
	    xSql = xSql & "       AND 地区CD = 0 "
	    xSql = xSql & "       AND 店舗CD = 0 "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apIntHaisoBumonCD_Layer, 8, 0)	'配送部門CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apIntHaisoPatternCD_Layer, 8, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
	    Call xParameterList.AddVarchar(apShiteibi, 10)                  '指定日
	    xSql = xSql & "     ) AS 全地区 "
	    xSql = xSql & "      ON 地区店舗.企業CD = 全地区.企業CD "
        '締時間データ(全地区用)
	    xSql = xSql & "LEFT JOIN ( "
	    xSql = xSql & "     SELECT "
	    xSql = xSql & "          企業CD "
	    xSql = xSql & "         ,地区CD "
	    xSql = xSql & "         ,店舗CD "
	    xSql = xSql & "         ,発注締時間 "
	    xSql = xSql & "         ,発注日 "
	    xSql = xSql & "     FROM M_発注締時間配送 "
	    xSql = xSql & "     WHERE 企業CD = ? "
	    xSql = xSql & "       AND 配送部門CD = ? "
	    xSql = xSql & "       AND 配送ﾊﾟﾀｰﾝCD = ? "
	    xSql = xSql & "       AND 地区CD = 0 "
	    xSql = xSql & "       AND 店舗CD = 0 "
	    xSql = xSql & "       AND 発注曜日 = 0 "
	    xSql = xSql & "       AND 当日納品区分 = 0 "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apIntHaisoBumonCD_Layer, 4, 0)	'配送部門CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(apIntHaisoPatternCD_Layer, 5, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(5, 0)
	    xSql = xSql & "     ) AS 締時間全地区 "
	    xSql = xSql & "      ON 地区店舗.企業CD = 締時間全地区.企業CD "
	    xSql = xSql & "     AND 全地区.発注日 = 締時間全地区.発注日 "
 
         '配送データ(地区用)
	    xSql = xSql & "LEFT JOIN ( "
	    xSql = xSql & "     SELECT "
	    xSql = xSql & "          地区CD "
	    xSql = xSql & "         ,店舗CD "
	    xSql = xSql & "         ,発注日 "
	    xSql = xSql & "     FROM M_配送ｶﾚﾝﾀﾞ "
	    xSql = xSql & "     WHERE 企業CD = ? "
	    xSql = xSql & "       AND 配送部門CD = ? "
	    xSql = xSql & "       AND 配送ﾊﾟﾀｰﾝCD = ? "
	    xSql = xSql & "       AND 納品日 = ? "
	    xSql = xSql & "       AND 地区CD <> 0 "
	    xSql = xSql & "       AND 店舗CD = 0 "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apIntHaisoBumonCD_Layer, 8, 0)	'配送部門CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apIntHaisoPatternCD_Layer, 8, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
	    Call xParameterList.AddVarchar(apShiteibi, 10)                  '指定日
	    xSql = xSql & "     ) AS 配送地区 "
	    xSql = xSql & "      ON 地区店舗.地区CD = 配送地区.地区CD "
       '締時間データ(地区用)
	    xSql = xSql & "LEFT JOIN ( "
	    xSql = xSql & "     SELECT "
	    xSql = xSql & "          地区CD "
	    xSql = xSql & "         ,店舗CD "
	    xSql = xSql & "         ,発注締時間 "
	    xSql = xSql & "         ,発注日 "
	    xSql = xSql & "     FROM M_発注締時間配送 "
	    xSql = xSql & "     WHERE 企業CD = ? "
	    xSql = xSql & "       AND 配送部門CD = ? "
	    xSql = xSql & "       AND 配送ﾊﾟﾀｰﾝCD = ? "
	    xSql = xSql & "       AND 地区CD <> 0 "
	    xSql = xSql & "       AND 店舗CD = 0 "
	    xSql = xSql & "       AND 発注曜日 = 0 "
	    xSql = xSql & "       AND 当日納品区分 = 0 "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apIntHaisoBumonCD_Layer, 4, 0)	'配送部門CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(apIntHaisoPatternCD_Layer, 5, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(5, 0)
	    xSql = xSql & "     ) AS 締時間地区 "
	    xSql = xSql & "      ON 地区店舗.地区CD = 締時間地区.地区CD "
	    xSql = xSql & "     AND 配送地区.発注日 = 締時間地区.発注日 "

        If apintHyojiKbn = P_CON_HYOJI_ALL Then
            '配送データ(店舗用)：表示区分が「全て」の場合のみ
	        xSql = xSql & "LEFT JOIN ( "
	        xSql = xSql & "     SELECT "
	        xSql = xSql & "          店舗CD "
	        xSql = xSql & "         ,発注日 "
	        xSql = xSql & "     FROM M_配送ｶﾚﾝﾀﾞ "
	        xSql = xSql & "     WHERE 企業CD = ? "
	        xSql = xSql & "       AND 配送部門CD = ? "
	        xSql = xSql & "       AND 配送ﾊﾟﾀｰﾝCD = ? "
	        xSql = xSql & "       AND 納品日 = ? "
	        xSql = xSql & "       AND 地区CD = 0 "
	        xSql = xSql & "       AND 店舗CD <> 0 "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(apIntHaisoBumonCD_Layer, 8, 0)	'配送部門CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(apIntHaisoPatternCD_Layer, 8, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
	        Call xParameterList.AddVarchar(apShiteibi, 10)                  '指定日
	        xSql = xSql & "     ) AS 配送店舗 "
	        xSql = xSql & "      ON 地区店舗.店舗CD = 配送店舗.店舗CD "
            '締時間データ(店舗用)：表示区分が「全て」の場合のみ
	        xSql = xSql & "LEFT JOIN ( "
	        xSql = xSql & "     SELECT "
	        xSql = xSql & "          店舗CD "
	        xSql = xSql & "         ,発注締時間 "
	        xSql = xSql & "         ,発注日 "
	        xSql = xSql & "     FROM M_発注締時間配送 "
	        xSql = xSql & "     WHERE 企業CD = ? "
	        xSql = xSql & "       AND 配送部門CD = ? "
	        xSql = xSql & "       AND 配送ﾊﾟﾀｰﾝCD = ? "
	        xSql = xSql & "       AND 地区CD = 0 "
	        xSql = xSql & "       AND 店舗CD <> 0 "
	        xSql = xSql & "       AND 発注曜日 = 0 "
	        xSql = xSql & "       AND 当日納品区分 = 0 "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(apIntHaisoBumonCD_Layer, 4, 0)	'配送部門CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apIntHaisoPatternCD_Layer, 5, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(5, 0)
	        xSql = xSql & "     ) AS 締時間店舗 "
	        xSql = xSql & "      ON 地区店舗.店舗CD = 締時間店舗.店舗CD "
	        xSql = xSql & "     AND 配送店舗.発注日 = 締時間店舗.発注日 "
	    End If
    Else
	    '締時間の場合
        '締時間データ(全地区用)
	    xSql = xSql & "LEFT JOIN ( "
	    xSql = xSql & "     SELECT "
	    xSql = xSql & "          企業CD "
	    xSql = xSql & "         ,地区CD "
	    xSql = xSql & "         ,店舗CD "
	    xSql = xSql & "         ,発注締時間 "
	    xSql = xSql & "     FROM M_発注締時間配送 "
	    xSql = xSql & "     WHERE 企業CD = ? "
	    xSql = xSql & "       AND 配送部門CD = ? "
	    xSql = xSql & "       AND 配送ﾊﾟﾀｰﾝCD = ? "
	    xSql = xSql & "       AND 発注日 = ? "
	    xSql = xSql & "       AND 地区CD = 0 "
	    xSql = xSql & "       AND 店舗CD = 0 "
	    xSql = xSql & "       AND 発注曜日 = 0 "
	    xSql = xSql & "       AND 当日納品区分 = 0 "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apIntHaisoBumonCD_Layer, 4, 0)	'配送部門CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(apIntHaisoPatternCD_Layer, 5, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(5, 0)
	    Call xParameterList.AddVarchar(apShiteibi, 10)                  '指定日
	    xSql = xSql & "     ) AS 締時間全地区 "
	    xSql = xSql & "      ON 地区店舗.企業CD = 締時間全地区.企業CD "
        '締時間データ(地区用)
	    xSql = xSql & "LEFT JOIN ( "
	    xSql = xSql & "     SELECT "
	    xSql = xSql & "          地区CD "
	    xSql = xSql & "         ,店舗CD "
	    xSql = xSql & "         ,発注締時間 "
	    xSql = xSql & "     FROM M_発注締時間配送 "
	    xSql = xSql & "     WHERE 企業CD = ? "
	    xSql = xSql & "       AND 配送部門CD = ? "
	    xSql = xSql & "       AND 配送ﾊﾟﾀｰﾝCD = ? "
	    xSql = xSql & "       AND 発注日 = ? "
	    xSql = xSql & "       AND 地区CD <> 0 "
	    xSql = xSql & "       AND 店舗CD = 0 "
	    xSql = xSql & "       AND 発注曜日 = 0 "
	    xSql = xSql & "       AND 当日納品区分 = 0 "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apIntHaisoBumonCD_Layer, 4, 0)	'配送部門CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(apIntHaisoPatternCD_Layer, 5, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(5, 0)
	    Call xParameterList.AddVarchar(apShiteibi, 10)                  '指定日
	    xSql = xSql & "     ) AS 締時間地区 "
	    xSql = xSql & "      ON 地区店舗.地区CD = 締時間地区.地区CD "
        If apintHyojiKbn = P_CON_HYOJI_ALL Then
            '締時間データ(店舗用)：表示区分が「全て」の場合のみ
	        xSql = xSql & "LEFT JOIN ( "
	        xSql = xSql & "     SELECT "
	        xSql = xSql & "          店舗CD "
	        xSql = xSql & "         ,発注締時間 "
	        xSql = xSql & "     FROM M_発注締時間配送 "
	        xSql = xSql & "     WHERE 企業CD = ? "
	        xSql = xSql & "       AND 配送部門CD = ? "
	        xSql = xSql & "       AND 配送ﾊﾟﾀｰﾝCD = ? "
	        xSql = xSql & "       AND 発注日 = ? "
	        xSql = xSql & "       AND 地区CD = 0 "
	        xSql = xSql & "       AND 店舗CD <> 0 "
	        xSql = xSql & "       AND 発注曜日 = 0 "
	        xSql = xSql & "       AND 当日納品区分 = 0 "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(apIntHaisoBumonCD_Layer, 4, 0)	'配送部門CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apIntHaisoPatternCD_Layer, 5, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(5, 0)
	        Call xParameterList.AddVarchar(apShiteibi, 10)                  '指定日
	        xSql = xSql & "     ) AS 締時間店舗 "
	        xSql = xSql & "      ON 地区店舗.店舗CD = 締時間店舗.店舗CD "
	    End If
    End If
    
    If xSeniKbn <> "999" Then
        '新規登録レイヤの検索実行から遷移
        'Where句
        If apstrTenpoCD_Layer <> "0" Then
            '選択店舗CD
            xstrArrTemp = Split(apstrTenpoCD_Layer, ",")
        Else
            '店舗選択無しの場合、セレクトボックス内全店舗CD
            xstrArrTemp = Split(xstrALLTenpoCD, ",")
        End If
        xSql = xSql & "WHERE 地区店舗.店舗CD IN ("
        For xIdx = 0 To UBound(xstrArrTemp)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 4, 0)		'店舗CD:Numeric(4, 0)
        Next
        xSql = xSql & ") "

        '選択地区CDが選択無しの場合は条件なし
        If apstrChikuCD_Layer <> "0" Then
            xSql = xSql & "  AND 地区店舗.地区CD IN ("
            xstrArrTemp = Split(apstrChikuCD_Layer, ",")
            For xIdx = 0 To UBound(xstrArrTemp)
                If xIdx = 0 Then
                    xSql = xSql & "?"
                Else
                    xSql = xSql & ", ?"
                End If
                Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 4, 0)		'地区CD:Numeric(4, 0)
            Next
            xSql = xSql & ") "
        End If
    Else
        '明細の設定のボタン押下から遷移
        'WHERE句
        xstrWhere = "WHERE"
        If apstrChikuCD_Layer <> "0" and apstrTenpoCD_Layer = "0" Then
            '地区データの場合は店舗CDの条件なし
        Else
            'Where句
            xSql = xSql & "WHERE 地区店舗.店舗CD = ? "
            Call xParameterList.AddNumeric(apstrTenpoCD_Layer, 4, 0)		'地区CD:Numeric(4, 0)
            xstrWhere = "  AND"
        End If
        '地区CD
        xSql = xSql & xstrWhere & " 地区店舗.地区CD = ? "
        Call xParameterList.AddNumeric(apstrChikuCD_Layer, 4, 0)		'地区CD:Numeric(4, 0)
    End If

    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xInsCnt, "afGetInsertDateCreate(meisaiInsert_layer_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
    	Set xParameterList = Nothing
        Exit Function
    Else
        afGetInsertDateCreate = True
    End If

	Set xParameterList = Nothing

End Function

'************************************************************************
'*	関数名      : afUpdateWk
'*	機能概要    : データ更新
'*	引数        : 無し
'*	備考        : true:取得OK、false:取得NG
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
Function afUpdateWk()

    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xUpdCnt

    afUpdateWk = False    '初期値でFalse

	Set xParameterList = New ParameterList

	xSql = "UPDATE WM_配送ｶﾚﾝﾀﾞ "
	xSql = xSql & " SET "
	If xArrUpdTaisho(P_CON_SETTEI_KBN) = 1 Then
        '設定処理
        If xArrUpdTaisho(P_CON_KYUJITU_KBN) <> "9" Then
            '休日、配送設定の場合
            Select Case xArrUpdTaisho(P_CON_CHIKU_TENPO_KBN)
            Case 0  '全地区
                If xArrUpdTaisho(P_CON_KYUJITU_KBN) = "0" Then
	                '休日設定
	                xSql = xSql & "      全地区_休日区分 = 0 "
	                xSql = xSql & "     ,全地区_発注日 = '' "
	                xSql = xSql & "     ,全地区_締時間 = NULL "
	                xSql = xSql & "     ,全地区_休日期間 = ? "
                    Call xParameterList.AddNumeric(xSetteiKyujituKikan, 4, 0)	    '休日設定期間
	            Else
	                '追加配送設定
	                xSql = xSql & "      全地区_休日区分 = 1 "
	                xSql = xSql & "     ,全地区_発注日 = ? "
                	Call xParameterList.AddVarchar(xSetteiHacchubi, 10)
                	If xSetteiHacchuShimejikan <> "" Then
    	                xSql = xSql & "     ,全地区_締時間 = ? "
                    	Call xParameterList.AddVarchar(xSetteiHacchuShimejikan, 5)
    	            End If
	                xSql = xSql & "     ,全地区_休日期間 = 0 "
	            End If
                xSql = xSql & "     ,全地区_更新ﾌﾗｸﾞ = 1 "
            Case 1  '地区
                If xArrUpdTaisho(P_CON_KYUJITU_KBN) = "0" Then
	                '休日設定
                    xSql = xSql & "      地区_休日区分 = 0 "
                    xSql = xSql & "     ,地区_発注日 = '' "
                    xSql = xSql & "     ,地区_締時間 = NULL "
                    xSql = xSql & "     ,地区_休日期間 = ? "
                    Call xParameterList.AddNumeric(xSetteiKyujituKikan, 4, 0)	    '休日設定期間
	            Else
	                '追加配送設定
                    xSql = xSql & "      地区_休日区分 = 1 "
                    xSql = xSql & "     ,地区_発注日 = ? "
                	Call xParameterList.AddVarchar(xSetteiHacchubi, 10)
                	If xSetteiHacchuShimejikan <> "" Then
                        xSql = xSql & "     ,地区_締時間 = ? "
                    	Call xParameterList.AddVarchar(xSetteiHacchuShimejikan, 5)
                    End If
                    xSql = xSql & "     ,地区_休日期間 = 0 "
                End If
	            xSql = xSql & "     ,明細ﾌﾗｸﾞ = ( "     '明細ﾌﾗｸﾞが0(全地区)のレコードのみ1(地区)に更新
	            xSql = xSql & "             SELECT "
	            xSql = xSql & "                 CASE WHEN 明細ﾌﾗｸﾞ = 0 "
	            xSql = xSql & "                     THEN 1 "
	            xSql = xSql & "                     ELSE 明細ﾌﾗｸﾞ "
	            xSql = xSql & "                     END AS 明細ﾌﾗｸﾞ "
	            xSql = xSql & "             FROM WM_配送ｶﾚﾝﾀﾞ AS WK "
	            xSql = xSql & "             WHERE WM_配送ｶﾚﾝﾀﾞ.SESSIONID = WK.SESSIONID "
	            xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.作成日時 = WK.作成日時 "
	            xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.地区CD = WK.地区CD "
	            xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.店舗CD = WK.店舗CD) "
                xSql = xSql & "     ,地区_更新ﾌﾗｸﾞ = 1 "
            Case 2  '店舗
                If xArrUpdTaisho(P_CON_KYUJITU_KBN) = "0" Then
	                '休日設定
	                xSql = xSql & "      店舗_休日区分 = 0 "
	                xSql = xSql & "     ,店舗_発注日 = '' "
	                xSql = xSql & "     ,店舗_締時間 = NULL "
	                xSql = xSql & "     ,店舗_休日期間 = ? "
                    Call xParameterList.AddNumeric(xSetteiKyujituKikan, 4, 0)	    '休日設定期間
	            Else
	                '追加配送設定
	                xSql = xSql & "      店舗_休日区分 = 1 "
	                xSql = xSql & "     ,店舗_発注日 = ? "
                	Call xParameterList.AddVarchar(xSetteiHacchubi, 10)
                	If xSetteiHacchuShimejikan <> "" Then
    	                xSql = xSql & "     ,店舗_締時間 = ? "
                    	Call xParameterList.AddVarchar(xSetteiHacchuShimejikan, 5)
    	            End If
	                xSql = xSql & "     ,店舗_休日期間 = 0 "
	            End If
                xSql = xSql & "     ,明細ﾌﾗｸﾞ = 2 "
                xSql = xSql & "     ,店舗_更新ﾌﾗｸﾞ = 1 "
	        End Select
	    Else
            '締時間設定の場合
            Select Case xArrUpdTaisho(P_CON_CHIKU_TENPO_KBN)
            Case 0  '全地区
	            xSql = xSql & "      全地区_休日区分 = NULL "
	            xSql = xSql & "     ,全地区_発注日 = NULL "
	            xSql = xSql & "     ,全地区_締時間 = ? "
            	Call xParameterList.AddVarchar(xSetteiShimejikan, 5)
	            xSql = xSql & "     ,全地区_休日期間 = NULL "
                xSql = xSql & "     ,全地区_更新ﾌﾗｸﾞ = 1 "
            Case 1  '地区
	            xSql = xSql & "      地区_休日区分 = NULL "
	            xSql = xSql & "     ,地区_発注日 = NULL "
	            xSql = xSql & "     ,地区_締時間 = ? "
            	Call xParameterList.AddVarchar(xSetteiShimejikan, 5)
	            xSql = xSql & "     ,地区_休日期間 = NULL "
	            xSql = xSql & "     ,明細ﾌﾗｸﾞ = ( "     '明細ﾌﾗｸﾞが0(全地区)のレコードのみ1(地区)に更新
	            xSql = xSql & "             SELECT "
	            xSql = xSql & "                 CASE WHEN 明細ﾌﾗｸﾞ = 0 "
	            xSql = xSql & "                     THEN 1 "
	            xSql = xSql & "                     ELSE 明細ﾌﾗｸﾞ "
	            xSql = xSql & "                     END AS 明細ﾌﾗｸﾞ "
	            xSql = xSql & "             FROM WM_配送ｶﾚﾝﾀﾞ AS WK "
	            xSql = xSql & "             WHERE WM_配送ｶﾚﾝﾀﾞ.SESSIONID = WK.SESSIONID "
	            xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.作成日時 = WK.作成日時 "
	            xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.地区CD = WK.地区CD "
	            xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.店舗CD = WK.店舗CD) "
                xSql = xSql & "     ,地区_更新ﾌﾗｸﾞ = 1 "
            Case 2  '店舗
	            xSql = xSql & "      店舗_休日区分 = NULL "
	            xSql = xSql & "     ,店舗_発注日 = NULL "
	            xSql = xSql & "     ,店舗_締時間 = ? "
            	Call xParameterList.AddVarchar(xSetteiShimejikan, 5)
	            xSql = xSql & "     ,店舗_休日期間 = NULL "
	            xSql = xSql & "     ,明細ﾌﾗｸﾞ = 2 "
                xSql = xSql & "     ,店舗_更新ﾌﾗｸﾞ = 1 "
	        End Select
	    End If
	Else
        '設定解除処理
        If xArrUpdTaisho(P_CON_KYUJITU_KBN) <> "9" Then
            '休日、配送設定の場合
            Select Case xArrUpdTaisho(P_CON_CHIKU_TENPO_KBN)
            Case 0  '全地区
	            xSql = xSql & "      全地区_休日区分 = 9 "
	            xSql = xSql & "     ,全地区_発注日 = NULL "
	            xSql = xSql & "     ,全地区_締時間 = NULL "
	            xSql = xSql & "     ,全地区_休日期間 = 0 "
                xSql = xSql & "     ,全地区_更新ﾌﾗｸﾞ = 1 "
            Case 1  '地区
	            xSql = xSql & "      地区_休日区分 = 9 "
	            xSql = xSql & "     ,地区_発注日 = NULL "
	            xSql = xSql & "     ,地区_締時間 = NULL "
	            xSql = xSql & "     ,地区_休日期間 = 0 "
	            xSql = xSql & "     ,明細ﾌﾗｸﾞ = ( "     '明細ﾌﾗｸﾞが1(地区)のレコードのみ0(全地区)に更新
	            xSql = xSql & "             SELECT "
	            xSql = xSql & "                 CASE WHEN 明細ﾌﾗｸﾞ = 1 "
	            xSql = xSql & "                     THEN 0 "
	            xSql = xSql & "                     ELSE 明細ﾌﾗｸﾞ "
	            xSql = xSql & "                     END AS 明細ﾌﾗｸﾞ "
	            xSql = xSql & "             FROM WM_配送ｶﾚﾝﾀﾞ AS WK "
	            xSql = xSql & "             WHERE WM_配送ｶﾚﾝﾀﾞ.SESSIONID = WK.SESSIONID "
	            xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.作成日時 = WK.作成日時 "
	            xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.地区CD = WK.地区CD "
	            xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.店舗CD = WK.店舗CD) "
                xSql = xSql & "     ,地区_更新ﾌﾗｸﾞ = 1 "
            Case 2  '店舗
	            xSql = xSql & "      店舗_休日区分 = 9 "
	            xSql = xSql & "     ,店舗_発注日 = NULL "
	            xSql = xSql & "     ,店舗_締時間 = NULL "
	            xSql = xSql & "     ,店舗_休日期間 = 0 "
	            xSql = xSql & "     ,明細ﾌﾗｸﾞ = ( "     '地区に設定がない場合は0(全地区)、設定があれば1(地区)に更新
	            xSql = xSql & "             SELECT "
	            xSql = xSql & "                 CASE WHEN 地区_休日区分 = 9 THEN 0 "
	            xSql = xSql & "                     WHEN 地区_休日区分 <> 9 THEN 1 "
	            xSql = xSql & "                     ELSE 明細ﾌﾗｸﾞ "
	            xSql = xSql & "                     END AS 明細ﾌﾗｸﾞ "
	            xSql = xSql & "             FROM WM_配送ｶﾚﾝﾀﾞ AS WK "
	            xSql = xSql & "             WHERE WM_配送ｶﾚﾝﾀﾞ.SESSIONID = WK.SESSIONID "
	            xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.作成日時 = WK.作成日時 "
	            xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.地区CD = WK.地区CD "
	            xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.店舗CD = WK.店舗CD) "
                xSql = xSql & "     ,店舗_更新ﾌﾗｸﾞ = 1 "
	        End Select
	    Else
            '締時間設定の場合
            Select Case xArrUpdTaisho(P_CON_CHIKU_TENPO_KBN)
            Case 0  '全地区
	            xSql = xSql & "      全地区_休日区分 = NULL "
	            xSql = xSql & "     ,全地区_発注日 = NULL "
	            xSql = xSql & "     ,全地区_締時間 = NULL "
	            xSql = xSql & "     ,全地区_休日期間 = NULL "
                xSql = xSql & "     ,全地区_更新ﾌﾗｸﾞ = 1 "
            Case 1  '地区
	            xSql = xSql & "      地区_休日区分 = NULL "
	            xSql = xSql & "     ,地区_発注日 = NULL "
	            xSql = xSql & "     ,地区_締時間 = NULL "
	            xSql = xSql & "     ,地区_休日期間 = NULL "
	            xSql = xSql & "     ,明細ﾌﾗｸﾞ = ( "     '明細ﾌﾗｸﾞが1(地区)のレコードのみ0(全地区)に更新
	            xSql = xSql & "             SELECT "
	            xSql = xSql & "                 CASE WHEN 明細ﾌﾗｸﾞ = 1 "
	            xSql = xSql & "                     THEN 0 "
	            xSql = xSql & "                     ELSE 明細ﾌﾗｸﾞ "
	            xSql = xSql & "                     END AS 明細ﾌﾗｸﾞ "
	            xSql = xSql & "             FROM WM_配送ｶﾚﾝﾀﾞ AS WK "
	            xSql = xSql & "             WHERE WM_配送ｶﾚﾝﾀﾞ.SESSIONID = WK.SESSIONID "
	            xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.作成日時 = WK.作成日時 "
	            xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.地区CD = WK.地区CD "
	            xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.店舗CD = WK.店舗CD) "
                xSql = xSql & "     ,地区_更新ﾌﾗｸﾞ = 1 "
            Case 2  '店舗
	            xSql = xSql & "      店舗_休日区分 = NULL "
	            xSql = xSql & "     ,店舗_発注日 = NULL "
	            xSql = xSql & "     ,店舗_締時間 = NULL "
	            xSql = xSql & "     ,店舗_休日期間 = NULL "
	            xSql = xSql & "     ,明細ﾌﾗｸﾞ = ( "     '地区の締時間に設定がない場合は0(全地区)、設定があれば1(地区)に更新
	            xSql = xSql & "             SELECT "
	            xSql = xSql & "                 CASE WHEN 地区_締時間 IS NULL THEN 0 "
	            xSql = xSql & "                     WHEN 地区_締時間 IS NOT NULL THEN 1 "
	            xSql = xSql & "                     ELSE 明細ﾌﾗｸﾞ "
	            xSql = xSql & "                     END AS 明細ﾌﾗｸﾞ "
	            xSql = xSql & "             FROM WM_配送ｶﾚﾝﾀﾞ AS WK "
	            xSql = xSql & "             WHERE WM_配送ｶﾚﾝﾀﾞ.SESSIONID = WK.SESSIONID "
	            xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.作成日時 = WK.作成日時 "
	            xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.地区CD = WK.地区CD "
	            xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.店舗CD = WK.店舗CD) "
                xSql = xSql & "     ,店舗_更新ﾌﾗｸﾞ = 1 "
	        End Select
	    End If
	End If
	xSql = xSql & " WHERE SESSIONID = ? "
	xSql = xSql & "   AND 作成日時 = ? "
	Call xParameterList.AddVarchar(apstrSessionID, 20)          'SessionID
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     'ワーク作成日時
	If xArrUpdTaisho(P_CON_CHIKU_TENPO_KBN) = "1" Then
        '地区設定の場合
	    xSql = xSql & "   AND 地区CD = ? "
        Call xParameterList.AddNumeric(xArrUpdTaisho(P_CON_CHIKU_CD), 4, 0)	'地区CD:Numeric(4, 0)
	ElseIf xArrUpdTaisho(P_CON_CHIKU_TENPO_KBN) = "2" Then
        '店舗設定の場合
	    xSql = xSql & "   AND 地区CD = ? "
	    xSql = xSql & "   AND 店舗CD = ? "
        Call xParameterList.AddNumeric(xArrUpdTaisho(P_CON_CHIKU_CD), 4, 0)	'地区CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xArrUpdTaisho(P_CON_TENPO_CD), 4, 0)	'店舗CD:Numeric(4, 0)
    End If
    
    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xUpdCnt, "afUpdateWk(meisaiInsert_layer_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
	    Set xParameterList = Nothing
        Exit Function
    Else
        afUpdateWk = True
    End If

	Set xParameterList = Nothing

End Function

Function afGetKihonChikuCD()
'************************************************************************
'*  関数名      : Function afGetKihonChikuCD
'*  機能概要    : 基本設定がある地区CDを取得
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xIdx
	Dim xDelUpdCnt
	
	afGetKihonChikuCD = False
	
	Set xParameterList = New ParameterList
	
	xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  M_配送部門用配送基本2014.企業CD "
    xSql = xSql & " ,0 AS 地区CD "
    xSql = xSql & " ,0 AS 店舗CD "
    xSql = xSql & "FROM M_配送部門用配送基本2014 "
    xSql = xSql & "WHERE M_配送部門用配送基本2014.企業CD = ? "
    xSql = xSql & "  AND M_配送部門用配送基本2014.地区CD = 0 "
    xSql = xSql & "  AND M_配送部門用配送基本2014.店舗CD = 0 "
    xSql = xSql & "  AND M_配送部門用配送基本2014.配送部門CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apIntHaisoBumonCD_Layer, 4, 0)	'配送部門CD:Numeric(4, 0)
    If apIntHaisoPatternCD_Layer <> 99999 Then
        '全配送以外の時は配送ﾊﾟﾀｰﾝを条件に追加
        xSql = xSql & "  AND M_配送部門用配送基本2014.配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(apIntHaisoPatternCD_Layer, 4, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
    End If
    xSql = xSql & "UNION "
    xSql = xSql & "SELECT "
    xSql = xSql & "  M_地区.企業CD "
    xSql = xSql & " ,M_店舗.地区CD "
    xSql = xSql & " ,0 AS 店舗CD "
    xSql = xSql & "FROM M_地区 "
    xSql = xSql & "INNER JOIN M_店舗 "
    xSql = xSql & "      ON M_地区.地区CD = M_店舗.地区CD "
    xSql = xSql & "     AND M_地区.企業CD = M_店舗.企業CD "
    xSql = xSql & "INNER JOIN M_配送部門用配送基本2014 "
    xSql = xSql & "      ON M_地区.企業CD = M_配送部門用配送基本2014.企業CD "
    xSql = xSql & "     AND M_地区.地区CD = M_配送部門用配送基本2014.地区CD "
    xSql = xSql & "WHERE M_地区.企業CD = ? "
    xSql = xSql & "  AND M_配送部門用配送基本2014.地区CD <> 0 "
    xSql = xSql & "  AND M_配送部門用配送基本2014.店舗CD = 0 "
    xSql = xSql & "  AND M_配送部門用配送基本2014.配送部門CD = ? "
    xSql = xSql & "  AND M_店舗.店舗CD <> ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apIntHaisoBumonCD_Layer, 4, 0)	'配送部門CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(apIntHaisoBumonCD_Layer, 4, 0)	'配送部門CD:Numeric(4, 0)
    If apIntHaisoPatternCD_Layer <> 99999 Then
        '全配送以外の時は配送ﾊﾟﾀｰﾝを条件に追加
        xSql = xSql & "  AND M_配送部門用配送基本2014.配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(apIntHaisoPatternCD_Layer, 4, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
    End If
	If xSeniKbn = "999" Then
	    '新規登録レイヤ以外から遷移
        xSql = xSql & "UNION "
        xSql = xSql & "SELECT "
        xSql = xSql & "  M_地区.企業CD "
        xSql = xSql & " ,0 AS 地区CD "
        xSql = xSql & " ,M_店舗.店舗CD "
        xSql = xSql & "FROM M_地区 "
        xSql = xSql & "INNER JOIN M_店舗 "
        xSql = xSql & "      ON M_地区.地区CD = M_店舗.地区CD "
        xSql = xSql & "     AND M_地区.企業CD = M_店舗.企業CD "
        xSql = xSql & "INNER JOIN M_配送部門用配送基本2014 "
        xSql = xSql & "      ON M_店舗.企業CD = M_配送部門用配送基本2014.企業CD "
        xSql = xSql & "     AND M_店舗.店舗CD = M_配送部門用配送基本2014.店舗CD "
        xSql = xSql & "WHERE M_地区.企業CD = ? "
        xSql = xSql & "  AND M_配送部門用配送基本2014.地区CD = 0 "
        xSql = xSql & "  AND M_配送部門用配送基本2014.店舗CD <> 0 "
        xSql = xSql & "  AND M_配送部門用配送基本2014.配送部門CD = ? "
        xSql = xSql & "  AND M_店舗.店舗CD <> ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apIntHaisoBumonCD_Layer, 4, 0)	'配送部門CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(apIntHaisoBumonCD_Layer, 4, 0)	'配送部門CD:Numeric(4, 0)
        If apIntHaisoPatternCD_Layer <> 99999 Then
            '全配送以外の時は配送ﾊﾟﾀｰﾝを条件に追加
            xSql = xSql & "  AND M_配送部門用配送基本2014.配送ﾊﾟﾀｰﾝCD = ? "
            Call xParameterList.AddNumeric(apIntHaisoPatternCD_Layer, 4, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
        End If
    End If
    xSql = xSql & "ORDER BY 地区CD, 店舗CD"
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListKihonChikuCnt, apListKihonChiku, "afGetKihonChikuCD(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
    	Set xParameterList = Nothing
	    Exit Function
	    
	Case Else
		'SQL_SUCCESS
		xParameterList.Clear()
	End Select
	
	If xSeniKbn <> "999" Then
	    '新規登録レイヤの検索実行から遷移(基本設定がある先のみ)
        If apintHyojiKbn = P_CON_HYOJI_ALL Then
            '全て表示の場合は、基本配送がない地区のレコード編集
            If apListKihonChikuCnt > 0 Then
                If Not(CStr(apListKihonChiku(1, 0)) = "0" and CStr(apListKihonChiku(2, 0)) = "0") Then
                    '基本設定がない場合のみ編集を行う
                    xSql = ""
                    xSql = xSql & "UPDATE WM_配送ｶﾚﾝﾀﾞ "
                    xSql = xSql & "SET "
                    xSql = xSql & "      地区_休日区分 = 9 "
                    xSql = xSql & "     ,地区_発注日 = NULL "
                    xSql = xSql & "     ,地区_締時間 = NULL "
                    xSql = xSql & "     ,地区_休日期間 = 0 "
                    xSql = xSql & "     ,明細ﾌﾗｸﾞ = ( "     '明細ﾌﾗｸﾞが1(地区)のレコードのみ0(全地区)に更新
                    xSql = xSql & "             SELECT "
                    xSql = xSql & "                 CASE WHEN 明細ﾌﾗｸﾞ = 1 "
                    xSql = xSql & "                     THEN 0 "
                    xSql = xSql & "                     ELSE 明細ﾌﾗｸﾞ "
                    xSql = xSql & "                     END AS 明細ﾌﾗｸﾞ "
                    xSql = xSql & "             FROM WM_配送ｶﾚﾝﾀﾞ AS WK "
                    xSql = xSql & "             WHERE WM_配送ｶﾚﾝﾀﾞ.SESSIONID = WK.SESSIONID "
                    xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.作成日時 = WK.作成日時 "
                    xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.地区CD = WK.地区CD "
                    xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.店舗CD = WK.店舗CD) "
                    xSql = xSql & "WHERE SESSIONID = ? "
                    xSql = xSql & "  AND 作成日時 = ? "
                    Call xParameterList.AddVarchar(apstrSessionID, 20)          'SessionID
                    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     'ワーク作成日時
                    xSql = xSql & "  AND 地区CD NOT IN ("
                    For xIdx = 0 To UBound(apListKihonChiku, 2)
                        If xIdx = 0 Then
                            xSql = xSql & "?"
                        Else
                            xSql = xSql & ", ?"
                        End If
                        Call xParameterList.AddNumeric(Trim(apListKihonChiku(1, xIdx)), 4, 0)		'地区CD:Numeric(4, 0)
                    Next
                    xSql = xSql & ") "

                    'UPDATE実行
                    If Not cfExecSql_Param(xSql, xParameterList, xDelUpdCnt, "afGetKihonChikuCD(meisaiInsert_layer_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
	                    apintDefault_ErrCd = G_CON_RESULT_CODE_NG
                        Set xParameterList = Nothing
                        Exit Function
                    Else
                        xParameterList.Clear()
                    End If

                    xSql = ""
                    xSql = xSql & "UPDATE WM_配送ｶﾚﾝﾀﾞ "
                    xSql = xSql & "SET "
                    xSql = xSql & "      全地区_休日区分 = 9 "
                    xSql = xSql & "     ,全地区_発注日 = NULL "
                    xSql = xSql & "     ,全地区_締時間 = NULL "
                    xSql = xSql & "     ,全地区_休日期間 = 0 "
                    xSql = xSql & "WHERE SESSIONID = ? "
                    xSql = xSql & "  AND 作成日時 = ? "
                    Call xParameterList.AddVarchar(apstrSessionID, 20)          'SessionID
                    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     'ワーク作成日時

                    'UPDATE実行
                    If Not cfExecSql_Param(xSql, xParameterList, xDelUpdCnt, "afGetKihonChikuCD(meisaiInsert_layer_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
	                    apintDefault_ErrCd = G_CON_RESULT_CODE_NG
                        Set xParameterList = Nothing
                        Exit Function
                    Else
                        xParameterList.Clear()
                    End If
                End If
            Else
                xSql = ""
                xSql = xSql & "UPDATE WM_配送ｶﾚﾝﾀﾞ "
                xSql = xSql & "SET "
                xSql = xSql & "      全地区_休日区分 = 9 "
                xSql = xSql & "     ,全地区_発注日 = NULL "
                xSql = xSql & "     ,全地区_締時間 = NULL "
                xSql = xSql & "     ,全地区_休日期間 = 0 "
                xSql = xSql & "     ,地区_休日区分 = 9 "
                xSql = xSql & "     ,地区_発注日 = NULL "
                xSql = xSql & "     ,地区_締時間 = NULL "
                xSql = xSql & "     ,地区_休日期間 = 0 "
                xSql = xSql & "     ,明細ﾌﾗｸﾞ = ( "     '明細ﾌﾗｸﾞが1(地区)のレコードのみ0(全地区)に更新
                xSql = xSql & "             SELECT "
                xSql = xSql & "                 CASE WHEN 明細ﾌﾗｸﾞ = 1 "
                xSql = xSql & "                     THEN 0 "
                xSql = xSql & "                     ELSE 明細ﾌﾗｸﾞ "
                xSql = xSql & "                     END AS 明細ﾌﾗｸﾞ "
                xSql = xSql & "             FROM WM_配送ｶﾚﾝﾀﾞ AS WK "
                xSql = xSql & "             WHERE WM_配送ｶﾚﾝﾀﾞ.SESSIONID = WK.SESSIONID "
                xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.作成日時 = WK.作成日時 "
                xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.地区CD = WK.地区CD "
                xSql = xSql & "               AND WM_配送ｶﾚﾝﾀﾞ.店舗CD = WK.店舗CD) "
                xSql = xSql & "WHERE SESSIONID = ? "
                xSql = xSql & "  AND 作成日時 = ? "
                Call xParameterList.AddVarchar(apstrSessionID, 20)          'SessionID
                Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     'ワーク作成日時

                'UPDATE実行
                If Not cfExecSql_Param(xSql, xParameterList, xDelUpdCnt, "afGetKihonChikuCD(meisaiInsert_layer_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
                    apintDefault_ErrCd = G_CON_RESULT_CODE_NG
                    Set xParameterList = Nothing
                    Exit Function
                Else
                    xParameterList.Clear()
                End If
            End If
        Else
            '店舗非表示の場合、基本配送がない地区のレコードは削除
            If apListKihonChikuCnt = 0 Then
                '基本配送が１件もない場合は全て削除
                xSql = ""
                xSql = xSql & "DELETE FROM WM_配送ｶﾚﾝﾀﾞ "
                xSql = xSql & "WHERE SESSIONID = ? "
                xSql = xSql & "  AND 作成日時 = ? "
                Call xParameterList.AddVarchar(apstrSessionID, 20)          'SessionID
                Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     'ワーク作成日時
                
                'DELETE実行
                If Not cfExecSql_Param(xSql, xParameterList, xDelUpdCnt, "afGetKihonChikuCD(meisaiInsert_layer_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
	                apintDefault_ErrCd = G_CON_RESULT_CODE_NG
                    Set xParameterList = Nothing
                    Exit Function
                Else
                    xParameterList.Clear()
                End If
            Else
                '基本配送が１件以上ある場合
                If Not(CStr(apListKihonChiku(1, 0)) = "0" and CStr(apListKihonChiku(2, 0)) = "0") Then
                    '基本設定がない場合のみ削除を行う
                    xSql = ""
                    xSql = xSql & "DELETE FROM WM_配送ｶﾚﾝﾀﾞ "
                    xSql = xSql & "WHERE SESSIONID = ? "
                    xSql = xSql & "  AND 作成日時 = ? "
                    Call xParameterList.AddVarchar(apstrSessionID, 20)          'SessionID
                    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     'ワーク作成日時
                    xSql = xSql & "  AND 地区CD NOT IN ("
                    For xIdx = 0 To UBound(apListKihonChiku, 2)
                        If xIdx = 0 Then
                            xSql = xSql & "?"
                        Else
                            xSql = xSql & ", ?"
                        End If
                        Call xParameterList.AddNumeric(Trim(apListKihonChiku(1, xIdx)), 4, 0)		'地区CD:Numeric(4, 0)
                    Next
                    xSql = xSql & ") "
                    
                    'DELETE実行
                    If Not cfExecSql_Param(xSql, xParameterList, xDelUpdCnt, "afGetKihonChikuCD(meisaiInsert_layer_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
	                    apintDefault_ErrCd = G_CON_RESULT_CODE_NG
                        Set xParameterList = Nothing
                        Exit Function
                    Else
                        xParameterList.Clear()
                    End If
                End If

                If Not(CStr(apListKihonChiku(1, 0)) = "0" and CStr(apListKihonChiku(2, 0)) = "0") Then
                    '基本設定がない場合のみ編集を行う
                    xSql = ""
                    xSql = xSql & "UPDATE WM_配送ｶﾚﾝﾀﾞ "
                    xSql = xSql & "SET "
                    xSql = xSql & "      全地区_休日区分 = 9 "
                    xSql = xSql & "     ,全地区_発注日 = NULL "
                    xSql = xSql & "     ,全地区_締時間 = NULL "
                    xSql = xSql & "     ,全地区_休日期間 = 0 "
                    xSql = xSql & "WHERE SESSIONID = ? "
                    xSql = xSql & "  AND 作成日時 = ? "
                    Call xParameterList.AddVarchar(apstrSessionID, 20)          'SessionID
                    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     'ワーク作成日時

                    'UPDATE実行
                    If Not cfExecSql_Param(xSql, xParameterList, xDelUpdCnt, "afGetKihonChikuCD(meisaiInsert_layer_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
	                    apintDefault_ErrCd = G_CON_RESULT_CODE_NG
                        Set xParameterList = Nothing
                        Exit Function
                    Else
                        xParameterList.Clear()
                    End If
                End If
            End If
        End If
    End If

    'WKテーブルからデータ取得
	xSql = "SELECT * "
	xSql = xSql & "FROM WM_配送ｶﾚﾝﾀﾞ "
	xSql = xSql & "WHERE SESSIONID = ? "
	xSql = xSql & "  AND 作成日時 = ? "
	Call xParameterList.AddVarchar(apstrSessionID, 20)          'SessionID
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     'ワーク作成日時
	xSql = xSql & "ORDER BY 地区CD, 店舗CD "
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListCntLayer, apListTblLayer, "afGetKihonChikuCD(meisaiInsert_layer_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
		
	Case SQL_DATA_NONE
		apintDefault_ErrCd = G_CON_RESULT_CODE_NO_DATA

	Case Else
		'SQL_SUCCESS
	    afGetKihonChikuCD = True
	End Select
	
	Set xParameterList = Nothing
	
End Function

'************************************************************************
'*  関数名      : afExistShimeTimeCheck
'*  機能概要    : 締時間基本設定が24:00?28:00のデータ存在チェック処理
'*  引数        : ByVal vTenpoCD            : 店舗CD
'*              : ByVal vChikuCD            : 地区CD
'*              : ByVal vHaisoPatternCD     : 配送ﾊﾟﾀｰﾝCD
'*              : ByVal vHaisoBumonCD       : 配送部門CD
'*              : ByVal vYoubi              : 発注曜日
'*	備考        : True:存在する False:存在しない
'*  更新履歴    : Rev 22.12.19  No.339 配送締時間設定へのアラート機能追加 新規作成 by 村山
'************************************************************************

Function afExistShimeTimeCheck(vTenpoCD, vChikuCD, vHaisoPatternCD, vHaisoBumonCD, vYoubi)

    Dim xYoubi
    Dim xSql
    Dim xParameterList
    Dim xResultCode

    afExistShimeTimeCheck = False

    xYoubi = "X" '仮の数字

    Set xParameterList = New ParameterList

    Select Case vYoubi       
    Case "日"
        xYoubi = "1"  	
    Case "月"
    	xYoubi = "2" 
    Case "火"
    	xYoubi = "3"  	
    Case "水"
    	xYoubi = "4"
    Case "木"
    	xYoubi = "5"
    Case "金"
    	xYoubi = "6"
    Case "土"
    	xYoubi = "7"	
    Case Else
    	xYoubi = "X"
    End Select

    xSql = xSql & " SELECT * "
    xSql = xSql & " FROM "
    xSql = xSql & "     ( "
    xSql = xSql & "         SELECT "
    xSql = xSql & "             CASE "
    xSql = xSql & "                 WHEN [店舗設定].[企業CD] IS NOT NULL "
    xSql = xSql & "                     THEN [店舗設定].[発注締時間] "
    xSql = xSql & "                 ELSE CASE "
    xSql = xSql & "                     WHEN [地区設定].[企業CD] IS NOT NULL "
    xSql = xSql & "                         THEN [地区設定].[発注締時間] "
    xSql = xSql & "                     ELSE [基本設定].[発注締時間] "
    xSql = xSql & "                     END "
    xSql = xSql & "                 END AS [発注締時間] "
    xSql = xSql & "         FROM "
    xSql = xSql & "             [M_企業] "
    xSql = xSql & "             LEFT JOIN ( "
    xSql = xSql & "                 SELECT "
    xSql = xSql & "                     [発注締時間] "
    xSql = xSql & "                     , [企業CD] "
    xSql = xSql & "                 FROM "
    xSql = xSql & "                     [M_発注締時間配送] WITH (NOLOCK) "
    xSql = xSql & "                 WHERE "
    xSql = xSql & "                     [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
    xSql = xSql & "                     AND [地区CD] = 0 "
    xSql = xSql & "                     AND [店舗CD] = ? "
    Call xParameterList.AddNumeric(vTenpoCD, 8, 0)		        '店舗CD:Numeric(8, 0)
    xSql = xSql & "                     AND [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(vHaisoPatternCD, 8, 0)		'配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
    xSql = xSql & "                     AND [配送部門CD] = ? "
    Call xParameterList.AddNumeric(vHaisoBumonCD, 8, 0)		    '配送部門CD:Numeric(8, 0)
    xSql = xSql & "                     AND [発注曜日] = ? "
    Call xParameterList.AddNumeric(xYoubi, 1, 0)                '発注曜日
    xSql = xSql & "             ) AS [店舗設定] "
    xSql = xSql & "                 ON [M_企業].[企業CD] = [店舗設定].[企業CD] "
    xSql = xSql & "             LEFT JOIN ( "
    xSql = xSql & "                 SELECT "
    xSql = xSql & "                     [発注締時間] "
    xSql = xSql & "                     , [企業CD] "
    xSql = xSql & "                 FROM "
    xSql = xSql & "                     [M_発注締時間配送] WITH (NOLOCK) "
    xSql = xSql & "                 WHERE "
    xSql = xSql & "                     [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
    xSql = xSql & "                     AND [地区CD] = ? "
    Call xParameterList.AddNumeric(vChikuCD, 8, 0)		        '地区CD:Numeric(8, 0)
    xSql = xSql & "                     AND [店舗CD] = 0 "
    xSql = xSql & "                     AND [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(vHaisoPatternCD, 8, 0)		'配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
    xSql = xSql & "                     AND [配送部門CD] = ? "
    Call xParameterList.AddNumeric(vHaisoBumonCD, 8, 0)		    '配送部門CD:Numeric(8, 0)
    xSql = xSql & "                     AND [発注曜日] = ? "
    Call xParameterList.AddNumeric(xYoubi, 1, 0)                '発注曜日
    xSql = xSql & "             ) AS [地区設定] "
    xSql = xSql & "                 ON [M_企業].[企業CD] = [地区設定].[企業CD] "
    xSql = xSql & "             LEFT JOIN ( "
    xSql = xSql & "                 SELECT "
    xSql = xSql & "                     [発注締時間] "
    xSql = xSql & "                     , [企業CD] "
    xSql = xSql & "                 FROM "
    xSql = xSql & "                     [M_発注締時間配送] WITH (NOLOCK) "
    xSql = xSql & "                 WHERE "
    xSql = xSql & "                     [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
    xSql = xSql & "                     AND [地区CD] = 0 "
    xSql = xSql & "                     AND [店舗CD] = 0 "
    xSql = xSql & "                     AND [発注曜日] = ? "
    Call xParameterList.AddNumeric(xYoubi, 1, 0)                '発注曜日
    xSql = xSql & "                     AND [配送部門CD] = ? "
    Call xParameterList.AddNumeric(vHaisoBumonCD, 8, 0)		    '配送部門CD:Numeric(8, 0)
    xSql = xSql & "                     AND [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(vHaisoPatternCD, 8, 0)		'配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
    xSql = xSql & "             ) AS [基本設定] "
    xSql = xSql & "                 ON [M_企業].[企業CD] = [基本設定].[企業CD] "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             [M_企業].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
    xSql = xSql & "     ) AS [締時間設定] "
    
    xSql = xSql & " WHERE "
    xSql = xSql & "     [締時間設定].[発注締時間] BETWEEN '00:00' AND '04:00' "


    xResultCode = cfIsExistData_CPT(xSql,xParameterList,"afExistShimeTimeCheck(meisaiInsert_layer_ajax_search.asp)",apstrLogName,apblnConst_DebugMode)

    Select Case xResultCode
    Case SQL_SUCCESS
        afExistShimeTimeCheck = True
    Case SQL_DATA_NONE
        afExistShimeTimeCheck = False
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing 
    
End Function

'************************************************************************
'*  関数名      : afTouJitsuDataCheck
'*  機能概要    : 締時間基本設定が24:00?28:00のデータ存在チェック処理
'*  引数        : ByVal vTenpoCD            : 店舗CD
'*              : ByVal vChikuCD            : 地区CD
'*              : ByVal vHaisoPatternCD     : 配送ﾊﾟﾀｰﾝCD
'*              : ByVal vHaisoBumonCD       : 配送部門CD
'*              : ByVal vYoubi              : 発注曜日
'*	備考        : True:存在する False:存在しない
'*  更新履歴    : Rev 22.12.19  No.339 配送締時間設定へのアラート機能追加 新規作成 by 村山
'************************************************************************

Function afTouJitsuDataCheck(vTenpoCD, vChikuCD, vHaisoPatternCD, vHaisoBumonCD, vYoubi)

    Dim xYoubi
    Dim xSql
    Dim xParameterList
    Dim xResultCode

    afTouJitsuDataCheck = False

    xYoubi = "X" '仮の数字

    Set xParameterList = New ParameterList

    Select Case vYoubi       
    Case "日"
        xYoubi = "1"  	
    Case "月"
    	xYoubi = "2" 
    Case "火"
    	xYoubi = "3"  	
    Case "水"
    	xYoubi = "4"
    Case "木"
    	xYoubi = "5"
    Case "金"
    	xYoubi = "6"
    Case "土"
    	xYoubi = "7"	
    Case Else
    	xYoubi = "X"
    End Select

    xSql = xSql & " SELECT * "
    xSql = xSql & " FROM "
    xSql = xSql & "     ( "
    xSql = xSql & "         SELECT "
    xSql = xSql & "             CASE "
    xSql = xSql & "                 WHEN [店舗設定].[企業CD] IS NOT NULL "
    xSql = xSql & "                     THEN [店舗設定].[発注日] "
    xSql = xSql & "                 ELSE CASE "
    xSql = xSql & "                     WHEN [地区設定].[企業CD] IS NOT NULL "
    xSql = xSql & "                         THEN [地区設定].[発注日] "
    xSql = xSql & "                     ELSE [基本設定].[発注日] "
    xSql = xSql & "                     END "
    xSql = xSql & "                 END AS [発注日] "
    xSql = xSql & "         FROM "
    xSql = xSql & "             [M_企業] "
    xSql = xSql & "             LEFT JOIN ( "
    xSql = xSql & "                 SELECT "
    xSql = xSql & "                     [企業CD] "
    xSql = xSql & "                     , [納品日" & xYoubi & "] AS [発注日] "
    xSql = xSql & "                 FROM "
    xSql = xSql & "                     [M_配送部門用配送基本2014] WITH (NOLOCK) "
    xSql = xSql & "                 WHERE "
    xSql = xSql & "                     [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
    xSql = xSql & "                     AND [配送部門CD] = ? "
    Call xParameterList.AddNumeric(vHaisoBumonCD, 8, 0)		    '配送部門CD:Numeric(8, 0)
    xSql = xSql & "                     AND [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(vHaisoPatternCD, 8, 0)		'配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
    xSql = xSql & "                     AND [地区CD] = 0 "
    xSql = xSql & "                     AND [店舗CD] = ? "
    Call xParameterList.AddNumeric(vTenpoCD, 8, 0)		        '店舗CD:Numeric(8, 0)
    xSql = xSql & "             ) AS [店舗設定] "
    xSql = xSql & "                 ON [M_企業].[企業CD] = [店舗設定].[企業CD] "
    xSql = xSql & "             LEFT JOIN ( "
    xSql = xSql & "                 SELECT "
    xSql = xSql & "                     [企業CD] "
    xSql = xSql & "                     , [納品日" & xYoubi & "] AS [発注日] "
    xSql = xSql & "                 FROM "
    xSql = xSql & "                     [M_配送部門用配送基本2014] WITH (NOLOCK) "
    xSql = xSql & "                 WHERE "
    xSql = xSql & "                     [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
    xSql = xSql & "                     AND [配送部門CD] = ? "
    Call xParameterList.AddNumeric(vHaisoBumonCD, 8, 0)		    '配送部門CD:Numeric(8, 0)
    xSql = xSql & "                     AND [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(vHaisoPatternCD, 8, 0)		'配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
    xSql = xSql & "                     AND [地区CD] = ? "
    Call xParameterList.AddNumeric(vChikuCD, 8, 0)		        '地区CD:Numeric(8, 0)
    xSql = xSql & "                     AND [店舗CD] = 0 "
    xSql = xSql & "             ) AS [地区設定] "
    xSql = xSql & "                 ON [M_企業].[企業CD] = [地区設定].[企業CD] "
    xSql = xSql & "             LEFT JOIN ( "
    xSql = xSql & "                 SELECT "
    xSql = xSql & "                     [企業CD] "
    xSql = xSql & "                     , [納品日" & xYoubi & "] AS [発注日] "
    xSql = xSql & "                 FROM "
    xSql = xSql & "                     [M_配送部門用配送基本2014] WITH (NOLOCK) "
    xSql = xSql & "                 WHERE "
    xSql = xSql & "                     [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
    xSql = xSql & "                     AND [配送部門CD] = ? "
    Call xParameterList.AddNumeric(vHaisoBumonCD, 8, 0)		    '配送部門CD:Numeric(8, 0)
    xSql = xSql & "                     AND [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(vHaisoPatternCD, 8, 0)		'配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
    xSql = xSql & "                     AND [地区CD] = 0 "
    xSql = xSql & "                     AND [店舗CD] = 0 "
    xSql = xSql & "             ) AS [基本設定] "
    xSql = xSql & "                 ON [M_企業].[企業CD] = [基本設定].[企業CD] "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             [M_企業].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
    xSql = xSql & "     ) AS [配送設定] "
    xSql = xSql & " WHERE "
    xSql = xSql & "     [配送設定].[発注日] = 0 "

    xResultCode = cfIsExistData_CPT(xSql,xParameterList,"afTouJitsuDataCheck(meisaiInsert_layer_ajax_search.asp)",apstrLogName,apblnConst_DebugMode)

    Select Case xResultCode
    Case SQL_SUCCESS
        afTouJitsuDataCheck = True
    Case SQL_DATA_NONE
        afTouJitsuDataCheck = False
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing 
    
End Function


'************************************************************************
'*  関数名      : afGetKeta
'*  機能概要    : 桁数分を0埋めする (例)afGetKeta(2,3)→002
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
Function afGetKeta(Byval value, ByVal length)

    afGetKeta = Replace(Space(length - Len(value)) & value, Space(1), 0)

End Function

Sub asCreateHtml_Meisai_HeaderLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_HeaderLayer()
'*  機能概要    : 検索処理結果ヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
%>
    <table style="width:100%;" id="idSettingDispTable">
	    <tr>
	    <td class="cell_header_tm">
	        <table style="width:100%;"><tr>
		        <td class="cell_right cell_header" style="width:55%; border:none;">設定範囲指定</td>
		        <td class="cell_right" style="width:45%;">
		            <img name="img_Return" class="img_button" alt="戻る" title="戻る" src="<%=G_CON_IMG_BTN_SUB_RETURN%>" onclick="afDisplaySearchDiv();">
		        </td>
		    </tr></table>
		</td>
		</tr>
    </table>
    <br />
<%
End Sub
%>

<%
Sub asCreateHtml_Meisai_SearchLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_SearchLayer()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'*              : Rev 14.12.25 レイヤーの上部に更新ボタンを追加 by 森川
'************************************************************************
	Dim xIdx
    Dim xShiteibi
    Dim xShiteibiLbl
    Dim xDispHyojiKbn
    Dim xDispChikuName
    Dim xDispTenpoName
    
    xShiteibi = Left(apShiteibi, 4) & "年" & Mid(apShiteibi, 6, 2) & "月" & Right(apShiteibi, 2) & "日(" & WeekDayName(WeekDay(apShiteibi), true) & ")"
	
	If xSeniKbn <> "999" Then
        '新規登録レイヤの検索実行から遷移
        xDispChikuName = xstrArrChiku_Layer(0) & xstrOtherChiku_Layer
        xDispTenpoName = xstrArrTenpo_Layer(0) & xstrOtherTenpo_Layer
	Else
	    '明細の設定のボタン押下から遷移
        xDispChikuName = apStrChikuName_Layer
        xDispTenpoName = apStrTenpoName_Layer
	End If
	
	If apintHyojiKbn = P_CON_HYOJI_ALL Then
    	xDispHyojiKbn = "全て"
    Else
    	xDispHyojiKbn = "店舗非表示"
    End If
    
    If apintSettei = P_CON_SETTEI_HAISO Then
        xShiteibiLbl = "納品日"
    Else
        xShiteibiLbl = "発注日"
	End If
	
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>

    <div id="divInfoLayer" name="divInfoLayer" style="height:auto; width:800px;">

        <table width="100%">
        <colgroup>
			<col width="10%" />
			<col width="45%" />
			<col width="12%" />
			<col width="33%" />
        </colgroup>
        <tr>
	        <td class="cell_header_tm2 cell_left">地区名</td>
	        <td class="cell_field_tm cell_left"><%=xDispChikuName %></td>
	        <td class="cell_header_tm2 cell_left">配送部門名</td>
	        <td class="cell_field_tm cell_left"><%=apStrHaisoBumonName_Layer %></td>
        </tr>
        <tr>
	        <td class="cell_header_tm2 cell_left">店舗名</td>
	        <td class="cell_field_tm cell_left"><%=xDispTenpoName %></td>
	        <td class="cell_header_tm2 cell_left">配送パターン</td>
	        <td class="cell_field_tm cell_left"><%=apStrHaisoPatternName_Layer %></td>
        </tr>
        <tr>
            <%If xSenimoto = 0 Then 
                '新規登録レイヤの検索実行から遷移%>
	            <td class="cell_header_tm2 cell_left"><%=xShiteibiLbl %></td>
	            <td class="cell_field_tm cell_left"><%=xShiteibi %></td>
	            <td class="cell_header_tm2 cell_left"id="idHyojiKbnDisp">表示区分</td>
	            <td class="cell_field_tm cell_left"><%=xDispHyojiKbn %></td>
	        <%Else %>
	            <td class="cell_header_tm2 cell_left"><%=xShiteibiLbl %></td>
	            <td class="cell_field_tm cell_left" colspan="3"><%=xShiteibi %></td>
	        <%End If %>
        </tr>
        </table>
        
        <!--更新用hidden-->
        <input type="hidden" id="hidLayerShiteibi"          value="<%=apShiteibi %>" />
        <input type="hidden" id="hidLayerShiteibiLbl"       value="<%=xShiteibi %>" />
        <input type="hidden" id="hidLayerHaisoBumonCD"      value="<%=apIntHaisoBumonCD_Layer %>" />
        <input type="hidden" id="hidLayerHaisoBumonNm"      value="<%=apStrHaisoBumonName_Layer %>" />
        <input type="hidden" id="hidLayerSettei"            value="<%=apintSettei %>" />
        <input type="hidden" id="hidLayerChikuCD"           value="<%=apstrChikuCD_Layer %>" />
        <input type="hidden" id="hidLayerChikuNm"           value="<%=apStrChikuName_Layer %>" />
        <input type="hidden" id="hidLayerTenpoCD"           value="<%=apstrTenpoCD_Layer %>" />
        <input type="hidden" id="hidLayerTenpoNm"           value="<%=apStrTenpoName_Layer %>" />
        <input type="hidden" id="hidLayerHaisoPatternCD"    value="<%=apIntHaisoPatternCD_Layer %>" />
        <input type="hidden" id="hidLayerHaisoPatternNm"    value="<%=apStrHaisoPatternName_Layer %>" />
        <input type="hidden" id="hidLayerHyojiKbn"          value="<%=apintHyojiKbn %>" />
        <input type="hidden" id="hidSenimotoflg"            value="<%=xSenimoto %>" />
        <input type="hidden" id="strWorkCreateDate"         value="<%=apstrWorkCreateDate %>" />

        <%'色設定紹介画面 %>
        <table style="width:1000px;">
        <tr>
            <td>
	            <table style="margin-top:10px; margin-bottom:5px;">
                    <tr>
	                    <td align="center" style="width:70px;">【背景色】</td> 
	                    <td style="outline-color:Black; height:15px;width:15px;" class="cell_field_zen_chiku">&nbsp;</td>
	                    <td align="right" style="width:15px;">：</td>
	                    <td style="width:115px;">全地区の設定対象</td>
	                    <td style="outline-color:Black; height:15px;width:15px;" class="cell_field_chiku">&nbsp;</td>
	                    <td align="right" style="width:15px;">：</td>
	                    <td style="width:110px;">地区の設定対象</td>
	                    <td style="outline-color:Black; height:15px;width:15px;" class="cell_field_Light_Yellow">&nbsp;</td>
	                    <td align="right" style="width:15px;">：</td>
	                    <td style="width:110px;">店舗の設定対象</td>
	                </tr>
                </table>
	            <table style="margin-top:10px; margin-bottom:5px;">
                    <tr>
	                    <td align="center" style="width:70px;">【ボタン】</td> 
	                    <td style="border: 1px #000000 solid; width:15px; height:15px; background-color:#f0f0f0;">&nbsp;</td>
	                    <td align="right" style="width:15px;">：</td>
	                    <td style="width:110px;">対象が未設定</td>
	                    <td style="width:80px;height:15px;" class="">その他の色</td>
	                    <td align="right" style="width:15px;">：</td>
	                    <td style="width:180px;">対象が各ボタンの設定あり</td>
	                </tr>
                </table>
            </td>
            <td class="cell_right">
        	    <img name="imgUpdate" class="img_button" alt="更新" title="更新" src="<%=G_CON_IMG_BTN_SUB_UPDATE%>" onclick="afKensakuUpdate()" />
            </td>
        </tr>
        </table>
        
	    <table style="width:980px;">
	    <%If apintSettei = P_CON_SETTEI_HAISO Then
	        '配送%>
            <colgroup>
                <col width="305px" />
                <col width="390px" />
                <col width="75px" />
                <col width="135px" />
                <col width="75px" />
            </colgroup>
                <tr>
                    <%If apintHyojiKbn = P_CON_HYOJI_ALL Then
                        '表示区分「全て」 %>
                        <td class="cell_header_tm cell_center">地区名</td>
                        <td class="cell_header_tm cell_center">店舗名</td>
                    <%Else
                        '表示区分「店舗非表示」 %>
                        <td class="cell_header_tm cell_center" colspan="2">地区名</td>
                    <%End If %>
                    <td class="cell_header_tm cell_center">設定区分</td>
                    <td class="cell_header_tm cell_center">発注日</td>
                    <td class="cell_header_tm cell_center">締時間</td>
                </tr>
        <%Else
            '締時間 %>
            <colgroup>
                <col width="425px" />
                <col width="425px" />
                <col width="130px" />
            </colgroup>
                <tr>
                    <%If apintHyojiKbn = P_CON_HYOJI_ALL Then
                        '表示区分「全て」 %>
                        <td class="cell_header_tm cell_center">地区名</td>
                        <td class="cell_header_tm cell_center">店舗名</td>
                    <%Else
                        '表示区分「店舗非表示」 %>
                        <td class="cell_header_tm cell_center" colspan="2">地区名</td>
                    <%End If %>
                    <td class="cell_header_tm cell_center">締時間</td>
                </tr>
        <%End If %>
        </table>
    </div>
<%
End Sub
%>

<%
Sub asCreateHtml_Meisai_SearchLayerFrame()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_SearchLayerFrame()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
	Dim xIdx
	Dim xIdxChiku
    Dim xDispKyujituKbn
    Dim xDispHacchubi
    Dim xDispShimejikan
    
    Dim xImgSrcZenChikuKyujitu
    Dim xImgSrcZenChikuHaiso
    Dim xImgSrcZenChikuShimejikan
    Dim xImgSrcChikuKyujitu
    Dim xImgSrcChikuHaiso
    Dim xImgSrcChikuShimejikan
    Dim xImgSrcTenpoKyujitu
    Dim xImgSrcTenpoHaiso
    Dim xImgSrcTenpoShimejikan
    
    Dim xZenChikuBGColor
    Dim xChikuBGColor
    Dim xTenpoBGColor
    Dim xMeisaiBGColor
    
    Dim xBtnDisp
    Dim xBtnDisp_Wk
    Dim xBtnDisp_Tenpo
    
    Dim xZenChikuBtnNameKyujitu
    Dim xZenChikuBtnNameHaiso
    Dim xZenChikuBtnNameShimejikan
    Dim xChikuBtnNameKyujitu
    Dim xChikuBtnNameHaiso
    Dim xChikuBtnNameShimejikan
    Dim xTenpoBtnNameKyujitu
    Dim xTenpoBtnNameHaiso
    Dim xTenpoBtnNameShimejikan
    
    Dim xBtnId
    
    Dim xOldChikuCD
    Dim xOldTenpoCD
    
    xOldChikuCD = ""
    xOldTenpoCD = ""
    
	If apstrTenpoCD_Layer <> "0" Then
        '店舗選択時は地区の設定ボタンは非表示
    	xBtnDisp_Wk = "none;"
    Else
    	xBtnDisp_Wk = "inline;"
    End If
    xBtnDisp_Tenpo = "inline;"
	
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"

%>
    <div id="divMeisaiHeader" name="divMeisaiHeader" style="height:auto; width:1000px;">

	    <div id="divMeisaiFrame" style="overflow:auto; height:300px;width: 1000px;">
	    <table class="tbl_radius tbl_shadow tbl_border" style="width: 980px;">
	    <%If apintSettei = P_CON_SETTEI_HAISO Then%>
<!--配送の場合-->
            <colgroup>
                <col width="305px" />
                <col width="390px" />
                <col width="75px" />
                <col width="135px" />
                <col width="75px" />
            </colgroup>
            
            <%For xIdx = 0 To UBound(apListTblLayer, 2) 
                xBtnDisp = xBtnDisp_Wk
                xBtnDisp_Tenpo = "inline;"
                
                If apintHyojiKbn = P_CON_HYOJI_NOTENPO and _
                   xOldChikuCD = CStr(apListTblLayer(P_CON_COL_L_CHIKU_CD, xIdx)) Then
                   '表示区分が「店舗非表示」かつ、前レコードと地区CDが同一の場合表示しない
                Else
                    '基本設定の有無による地区の休日・追加配送ボタン表示判定
                    If xBtnDisp_Wk <> "none;" Then
                        '店舗が選択無しの場合のみ
                        If apListKihonChikuCnt > 0 Then
                            '基本設定のある地区が存在する場合
                            If CStr(apListKihonChiku(1, 0)) = "0" and CStr(apListKihonChiku(2, 0)) = "0" Then
                                '全地区・全店舗に基本設定がある場合、全て表示
                                xBtnDisp = "inline;"
                            Else
                                '全地区・全店舗に基本設定がない場合
                                xBtnDisp = "none;"
                                For xIdxChiku = 0 To UBound(apListKihonChiku, 2)
                                    If CStr(apListTblLayer(P_CON_COL_L_CHIKU_CD, xIdx)) = CStr(apListKihonChiku(1, xIdxChiku)) and CStr(apListKihonChiku(2, xIdxChiku)) = "0" and CStr(apListTblLayer(P_CON_COL_L_TENPO_CD, xIdx)) <> "0" Then
                                        '現レコードの地区CDの基本設定がある場合ボタン表示
                                        xBtnDisp = "inline;"
                                        Exit For
                                    End If
                                Next
                            End If
                        Else
                            '基本設定のある地区が存在しない場合、ボタン表示しない
                            xBtnDisp = "none;"
                        End If
                    End If
            
                    '基本設定の有無による店舗の休日・追加配送ボタン表示判定
	                If xSeniKbn = "999" Then
	                    '新規登録レイヤ以外から遷移
                        If apListKihonChikuCnt > 0 Then
                            '基本設定のある地区・店舗が存在する場合
                            If CStr(apListKihonChiku(1, 0)) = "0" and CStr(apListKihonChiku(2, 0)) = "0" Then
                                '全地区・全店舗に基本設定がある場合、全て表示
                                xBtnDisp_Tenpo = "inline;"
                            Else
                                '全地区・全店舗に基本設定がない場合
                                xBtnDisp_Tenpo = "none;"
                                For xIdxChiku = 0 To UBound(apListKihonChiku, 2)
                                    If CStr(apListTblLayer(P_CON_COL_L_CHIKU_CD, xIdx)) = CStr(apListKihonChiku(1, xIdxChiku)) and CStr(apListKihonChiku(2, xIdxChiku)) = "0" Then
                                        '現レコードの地区CDの基本設定がある場合ボタン表示
                                        xBtnDisp_Tenpo = "inline;"
                                        Exit For
                                    Else
                                        If CStr(apListTblLayer(P_CON_COL_L_TENPO_CD, xIdx)) = CStr(apListKihonChiku(2, xIdxChiku)) and CStr(apListKihonChiku(1, xIdxChiku)) = "0" Then
                                            '現レコードの店舗CDの基本設定がある場合ボタン表示
                                            xBtnDisp_Tenpo = "inline;"
                                            Exit For
                                        End If
                                    End If
                                Next
                            End If
                        Else
                            '基本設定のある地区・店舗が存在しない場合、ボタン表示しない
                            xBtnDisp_Tenpo = "none;"
                        End If
                    End If


                    'どの区分のデータを参照するか判定
                    Select Case Cstr(apListTblLayer(P_CON_COL_L_MEISAI_FLG, xIdx))
                    Case 0    '全地区・全店舗
                        xDispKyujituKbn = apListTblLayer(P_CON_COL_L_ZEN_KYUJITU_KBN, xIdx)
                        xDispHacchubi   = apListTblLayer(P_CON_COL_L_ZEN_HACCHUBI, xIdx)
                        xDispShimejikan = apListTblLayer(P_CON_COL_L_ZEN_SHIMEJIKAN, xIdx)
                        xMeisaiBGColor  = "cell_field_zen_chiku"
                    
                    Case 1    '地区
                        xDispKyujituKbn = apListTblLayer(P_CON_COL_L_CHIKU_KYUJITU_KBN, xIdx)
                        xDispHacchubi   = apListTblLayer(P_CON_COL_L_CHIKU_HACCHUBI, xIdx)
                        xDispShimejikan = apListTblLayer(P_CON_COL_L_CHIKU_SHIMEJIKAN, xIdx)
                        xMeisaiBGColor  = "cell_field_chiku"
                        
                    Case 2    '店舗
                        xDispKyujituKbn = apListTblLayer(P_CON_COL_L_TENPO_KYUJITU_KBN, xIdx)
                        xDispHacchubi   = apListTblLayer(P_CON_COL_L_TENPO_HACCHUBI, xIdx)
                        xDispShimejikan = apListTblLayer(P_CON_COL_L_TENPO_SHIMEJIKAN, xIdx)
                        xMeisaiBGColor  = "cell_field_Light_Yellow"
                    End Select
                
                    '休日区分を文字列に変換
                    If ISNULL(xDispKyujituKbn) = False Then
                        If CStr(xDispKyujituKbn) = "0" Then
                            xDispKyujituKbn = "休日"
                        ElseIf CStr(xDispKyujituKbn) = "1" Then
                            xDispKyujituKbn = "追加配送"
                        Else
                            xDispKyujituKbn = ""
                            xMeisaiBGColor = ""
                        End If
                    Else
                        xDispKyujituKbn = ""
                        xMeisaiBGColor = ""
                    End If
                
                    '発注日に曜日を付加
                    If ISNULL(xDispHacchubi) = False and xDispHacchubi <> "" Then
                        xDispHacchubi = xDispHacchubi & "(" & WeekDayName(WeekDay(xDispHacchubi), true) & ")"
                    Else
                        xDispHacchubi = ""
                    End If
                    
                    '締時間を24時間表記にする
                    If ISNULL(xDispShimejikan) = False and xDispShimejikan <> "" Then
                        xDispShimejikan = afGetShimeTimeFormat(xDispShimejikan)
                    Else
                        xDispShimejikan = ""
                    End If
                
                    'ボタン画像・背景色を設定
                    xImgSrcZenChikuKyujitu  = G_CON_IMG_ICON_TMF_KYUJITSU_GRAY
                    xImgSrcZenChikuHaiso    = G_CON_IMG_ICON_TMF_TUIKAHAISO_GRAY
                    xImgSrcChikuKyujitu     = G_CON_IMG_ICON_TMF_KYUJITSU_GRAY
                    xImgSrcChikuHaiso       = G_CON_IMG_ICON_TMF_TUIKAHAISO_GRAY
                    xImgSrcTenpoKyujitu     = G_CON_IMG_ICON_TMF_KYUJITSU_GRAY
                    xImgSrcTenpoHaiso       = G_CON_IMG_ICON_TMF_TUIKAHAISO_GRAY
                    
                    xZenChikuBtnNameKyujitu = "Kyujitu_Off"
                    xZenChikuBtnNameHaiso   = "Haiso_Off"
                    xChikuBtnNameKyujitu    = "Kyujitu_Off"
                    xChikuBtnNameHaiso      = "Haiso_Off"
                    xTenpoBtnNameKyujitu    = "Kyujitu_Off"
                    xTenpoBtnNameHaiso      = "Haiso_Off"
                    
                    xZenChikuBGColor        = ""
                    xChikuBGColor           = ""
                    xTenpoBGColor           = ""
                    
                    '全地区・全店舗
                    If ISNULL(apListTblLayer(P_CON_COL_L_ZEN_KYUJITU_KBN, xIdx)) = False Then
                        Select Case CStr(apListTblLayer(P_CON_COL_L_ZEN_KYUJITU_KBN, xIdx))
                        Case "0"
                            xImgSrcZenChikuKyujitu  = G_CON_IMG_ICON_TMF_KYUJITSU
                            xZenChikuBtnNameKyujitu = "Kyujitu_On"
                            xZenChikuBGColor = "cell_field_zen_chiku"
                        Case "1"
                            xImgSrcZenChikuHaiso  = G_CON_IMG_ICON_TMF_TUIKAHAISO
                            xZenChikuBtnNameHaiso = "Haiso_On"
                            xZenChikuBGColor = "cell_field_zen_chiku"
                        End Select
                    End If
                    
                    '地区
                    If ISNULL(apListTblLayer(P_CON_COL_L_CHIKU_KYUJITU_KBN, xIdx)) = False Then
                        Select Case CStr(apListTblLayer(P_CON_COL_L_CHIKU_KYUJITU_KBN, xIdx))
                        Case "0"
                            xImgSrcChikuKyujitu  = G_CON_IMG_ICON_TMF_KYUJITSU
                            xChikuBtnNameKyujitu = "Kyujitu_On"
                            xChikuBGColor = "cell_field_chiku"
                        Case "1"
                            xImgSrcChikuHaiso  = G_CON_IMG_ICON_TMF_TUIKAHAISO
                            xChikuBtnNameHaiso = "Haiso_On"
                            xChikuBGColor = "cell_field_chiku"
                        End Select
                    End If

                    '店舗
                    If ISNULL(apListTblLayer(P_CON_COL_L_TENPO_KYUJITU_KBN, xIdx)) = False Then
                        Select Case CStr(apListTblLayer(P_CON_COL_L_TENPO_KYUJITU_KBN, xIdx))
                        Case "0"
                            xImgSrcTenpoKyujitu  = G_CON_IMG_ICON_TMF_KYUJITSU
                            xTenpoBtnNameKyujitu = "Kyujitu_On"
                            xTenpoBGColor = "cell_field_Light_Yellow"
                        Case "1"
                            xImgSrcTenpoHaiso  = G_CON_IMG_ICON_TMF_TUIKAHAISO
                            xTenpoBtnNameHaiso = "Haiso_On"
                            xTenpoBGColor = "cell_field_Light_Yellow"
                        End Select
                    End If
                    
                    'ボタンのID設定(地区CD_店舗CD_配送ﾊﾟﾀｰﾝCD_配送部門CD)←に地区店舗区分_休日区分を付加
                    xBtnId = CStr(apListTblLayer(P_CON_COL_L_CHIKU_CD, xIdx)) & "_" & CStr(apListTblLayer(P_CON_COL_L_TENPO_CD, xIdx)) & "_" & CStr(apListTblLayer(P_CON_COL_L_HAISO_PATTERN_CD, xIdx)) & "_" & CStr(apIntHaisoBumonCD_Layer)
                %>
<!--全地区・全店舗データ-->
<!--全地区・全店舗のデータがある場合、出力-->
<%If CStr(apListTblLayer(P_CON_COL_L_CHIKU_CD, xIdx)) = "0" and CStr(apListTblLayer(P_CON_COL_L_TENPO_CD, xIdx)) = "0" Then%>
                <tr style="height:28px;">
                    <td class="cell_field_no_color <%=xZenChikuBGColor %>" colspan="<%=apintHyojiKbn %>"><img src="<%=xImgSrcZenChikuKyujitu%>" id="<%=xBtnId %>_0_0" alt="休日" title="休日" name="<%=xZenChikuBtnNameKyujitu %>" style="cursor:pointer; vertical-align: middle; display:<%=xBtnDisp%>" onclick="asSetLayerDisplay(this);" /> <img src="<%=xImgSrcZenChikuHaiso%>" id="<%=xBtnId %>_0_1" alt="追加配送" title="追加配送" name="<%=xZenChikuBtnNameHaiso %>" style="cursor:pointer; vertical-align: middle; display:<%=xBtnDisp%>" onclick="asSetLayerDisplay(this);" />&nbsp;&nbsp;<%=apListTblLayer(P_CON_COL_L_CHIKU_NM, xIdx) %></td>
<!--表示区分が「全て」の場合のみ店舗データ表示-->
<%If apintHyojiKbn = P_CON_HYOJI_ALL Then %>
                    <td class="cell_field_no_color <%=xMeisaiBGColor %>">&nbsp;&nbsp;<%=apListTblLayer(P_CON_COL_L_TENPO_NM, xIdx) %></td>
<%End If %>
                    <td class="cell_field_no_color cell_center <%=xMeisaiBGColor %>"><%=xDispKyujituKbn %></td>
                    <td class="cell_field_no_color cell_center <%=xMeisaiBGColor %>"><%=xDispHacchubi %></td>
                    <td class="cell_field_no_color cell_center <%=xMeisaiBGColor %>"><%=xDispShimejikan %></td>
                </tr>
<%Else %>
<!--地区・店舗データ-->
                <tr style="height:28px;">
<!--前レコードと地区CDが同一の場合、地区名は空白-->
<%If xOldChikuCD = CStr(apListTblLayer(P_CON_COL_L_CHIKU_CD, xIdx)) Then%>
                        <td class="cell_field_no_color <%=xChikuBGColor %>" colspan="<%=apintHyojiKbn %>">&nbsp;</td>
<%Else %>
                        <td class="cell_field_no_color <%=xChikuBGColor %>" colspan="<%=apintHyojiKbn %>"><img src="<%=xImgSrcChikuKyujitu%>" id="<%=xBtnId %>_1_0" alt="休日" title="休日" name="<%=xChikuBtnNameKyujitu %>" style="cursor:pointer; vertical-align: middle; display:<%=xBtnDisp%>" onclick="asSetLayerDisplay(this);" /> <img src="<%=xImgSrcChikuHaiso%>" id="<%=xBtnId %>_1_1" alt="追加配送" title="追加配送" name="<%=xChikuBtnNameHaiso %>" style="cursor:pointer; vertical-align: middle; display:<%=xBtnDisp%>" onclick="asSetLayerDisplay(this);" />&nbsp;&nbsp<%=apListTblLayer(P_CON_COL_L_CHIKU_NM, xIdx) %></td>
<%End If %>
<!--表示区分が「全て」の場合のみ店舗データ表示-->
<%If apintHyojiKbn = P_CON_HYOJI_ALL Then %>
                        <td class="cell_field_no_color <%=xTenpoBGColor%> TENPO_NAME "><img src="<%=xImgSrcTenpoKyujitu%>" id="<%=xBtnId %>_2_0" alt="休日" title="休日" name="<%=xTenpoBtnNameKyujitu %>" style="display:<%=xBtnDisp_Tenpo%> cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);" /> <img src="<%=xImgSrcTenpoHaiso%>" id="<%=xBtnId %>_2_1" alt="追加配送" title="追加配送" name="<%=xTenpoBtnNameHaiso %>" style="display:<%=xBtnDisp_Tenpo%> cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);" />&nbsp;&nbsp;<%=apListTblLayer(P_CON_COL_L_TENPO_NM, xIdx) %></td>
<%End If %>
                    <td class="cell_field_no_color cell_center <%=xMeisaiBGColor %>"><%=xDispKyujituKbn %></td>
                    <td class="cell_field_no_color cell_center <%=xMeisaiBGColor%> HACCHU_DATE "><%=xDispHacchubi %></td>
                    <td class="cell_field_no_color cell_center <%=xMeisaiBGColor%> SHIME_TIME <%If xShimejikanCheckList(xIdx) = True Then%> SHIMETIME_OVER <%End If%>"><%=xDispShimejikan %></td>
                </tr>
<%End If %>
                <%End If %>
                <%'現レコード情報を退避
                xOldChikuCD = CStr(apListTblLayer(P_CON_COL_L_CHIKU_CD, xIdx))%>
            <%Next %>
	    <%Else%>
<!--締時間の場合-->
            <colgroup>
                <col width="425px" />
                <col width="425px" />
                <col width="130px" />
            </colgroup>
            
            <%For xIdx = 0 To UBound(apListTblLayer, 2) 
                xBtnDisp = xBtnDisp_Wk
                xBtnDisp_Tenpo = "inline;"
                
                If apintHyojiKbn = P_CON_HYOJI_NOTENPO and _
                   xOldChikuCD = CStr(apListTblLayer(P_CON_COL_L_CHIKU_CD, xIdx)) Then
                   '表示区分が「店舗非表示」かつ、前レコードと地区CDが同一の場合表示しない
                Else

                    '基本設定の有無による地区の締時間ボタン表示判定
                    If xBtnDisp_Wk <> "none;" Then
                        '店舗が選択無しの場合のみ
                        If apListKihonChikuCnt > 0 Then
                            '基本設定のある地区が存在する場合
                            If CStr(apListKihonChiku(1, 0)) = "0" and CStr(apListKihonChiku(2, 0)) = "0" Then
                                '全地区・全店舗に基本設定がある場合、全て表示
                                xBtnDisp = "inline;"
                            Else
                                '全地区・全店舗に基本設定がない場合
                                xBtnDisp = "none;"
                                For xIdxChiku = 0 To UBound(apListKihonChiku, 2)
                                    If CStr(apListTblLayer(P_CON_COL_L_CHIKU_CD, xIdx)) = CStr(apListKihonChiku(1, xIdxChiku)) and CStr(apListKihonChiku(2, xIdxChiku)) = "0" and CStr(apListTblLayer(P_CON_COL_L_TENPO_CD, xIdx)) <> "0" Then
                                        '現レコードの地区CDの基本設定がある場合ボタン表示
                                        xBtnDisp = "inline;"
                                        Exit For
                                    End If
                                Next
                            End If
                        Else
                            '基本設定のある地区が存在しない場合、ボタン表示しない
                            xBtnDisp = "none;"
                        End If
                    End If

                    '基本設定の有無による店舗の休日・追加配送ボタン表示判定
	                If xSeniKbn = "999" Then
	                    '新規登録レイヤ以外から遷移
                        If apListKihonChikuCnt > 0 Then
                            '基本設定のある地区・店舗が存在する場合
                            If CStr(apListKihonChiku(1, 0)) = "0" and CStr(apListKihonChiku(2, 0)) = "0" Then
                                '全地区・全店舗に基本設定がある場合、全て表示
                                xBtnDisp_Tenpo = "inline;"
                            Else
                                '全地区・全店舗に基本設定がない場合
                                xBtnDisp_Tenpo = "none;"
                                For xIdxChiku = 0 To UBound(apListKihonChiku, 2)
                                    If CStr(apListTblLayer(P_CON_COL_L_CHIKU_CD, xIdx)) = CStr(apListKihonChiku(1, xIdxChiku)) and CStr(apListKihonChiku(2, xIdxChiku)) = "0" Then
                                        '現レコードの地区CDの基本設定がある場合ボタン表示
                                        xBtnDisp_Tenpo = "inline;"
                                        Exit For
                                    Else
                                        If CStr(apListTblLayer(P_CON_COL_L_TENPO_CD, xIdx)) = CStr(apListKihonChiku(2, xIdxChiku)) and CStr(apListKihonChiku(1, xIdxChiku)) = "0" Then
                                            '現レコードの店舗CDの基本設定がある場合ボタン表示
                                            xBtnDisp_Tenpo = "inline;"
                                            Exit For
                                        End If
                                    End If
                                Next
                            End If
                        Else
                            '基本設定のある地区・店舗が存在しない場合、ボタン表示しない
                            xBtnDisp_Tenpo = "none;"
                        End If
                    End If

                    'どの区分のデータを参照するか判定
                    Select Case Cstr(apListTblLayer(P_CON_COL_L_MEISAI_FLG, xIdx))
                    Case 0    '全地区・全店舗
                        xDispShimejikan = apListTblLayer(P_CON_COL_L_ZEN_SHIMEJIKAN, xIdx)
                        '明細ﾌﾗｸﾞ = 0は「全地区」または「設定なし」なので締時間に設定がある場合のみ、全地区のデータ表示
                        If ISNULL(apListTblLayer(P_CON_COL_L_ZEN_SHIMEJIKAN, xIdx)) = False Then
                            xMeisaiBGColor  = "cell_field_zen_chiku"
                        Else
                            xMeisaiBGColor  = ""
                        End If
        
                    Case 1    '地区
                        xDispShimejikan = apListTblLayer(P_CON_COL_L_CHIKU_SHIMEJIKAN, xIdx)
                        xMeisaiBGColor  = "cell_field_chiku"
                
                    Case 2    '店舗
                        xDispShimejikan = apListTblLayer(P_CON_COL_L_TENPO_SHIMEJIKAN, xIdx)
                        xMeisaiBGColor  = "cell_field_Light_Yellow"
                    End Select
        
                    '締時間を24時間表記にする
                    If ISNULL(xDispShimejikan) = False and xDispShimejikan <> "" Then
                        xDispShimejikan = afGetShimeTimeFormat(xDispShimejikan)
                    Else
                        xDispShimejikan = ""
                    End If
        
                    'ボタン画像・背景色を設定
                    xImgSrcZenChikuShimejikan   = G_CON_IMG_ICON_TMF_SHIMETIME_GRAY
                    xImgSrcChikuShimejikan      = G_CON_IMG_ICON_TMF_SHIMETIME_GRAY
                    xImgSrcTenpoShimejikan      = G_CON_IMG_ICON_TMF_SHIMETIME_GRAY
                    
                    xZenChikuBtnNameShimejikan  = "Shimejikan_Off"
                    xChikuBtnNameShimejikan     = "Shimejikan_Off"
                    xTenpoBtnNameShimejikan     = "Shimejikan_Off"
                    
                    xZenChikuBGColor        = ""
                    xChikuBGColor           = ""
                    xTenpoBGColor           = ""
        
                    '全地区・全店舗
                    If ISNULL(apListTblLayer(P_CON_COL_L_ZEN_SHIMEJIKAN, xIdx)) = False Then
                        xImgSrcZenChikuShimejikan = G_CON_IMG_ICON_TMF_SHIMETIME
                        xZenChikuBtnNameShimejikan = "Shimejikan_On"
                        xZenChikuBGColor = "cell_field_zen_chiku"
                    End If
        
                    '地区
                    If ISNULL(apListTblLayer(P_CON_COL_L_CHIKU_SHIMEJIKAN, xIdx)) = False Then
                        xImgSrcChikuShimejikan = G_CON_IMG_ICON_TMF_SHIMETIME
                        xChikuBtnNameShimejikan = "Shimejikan_On"
                        xChikuBGColor = "cell_field_chiku"
                    End If
        
                    '店舗
                    If ISNULL(apListTblLayer(P_CON_COL_L_TENPO_SHIMEJIKAN, xIdx)) = False Then
                        xImgSrcTenpoShimejikan = G_CON_IMG_ICON_TMF_SHIMETIME
                        xTenpoBtnNameShimejikan = "Shimejikan_On"
                        xTenpoBGColor = "cell_field_Light_Yellow"
                    End If
                    
                    'ボタンのID設定(地区CD_店舗CD_配送ﾊﾟﾀｰﾝCD_配送部門CD)←に地区店舗区分_休日区分を付加
                    xBtnId = CStr(apListTblLayer(P_CON_COL_L_CHIKU_CD, xIdx)) & "_" & CStr(apListTblLayer(P_CON_COL_L_TENPO_CD, xIdx)) & "_" & CStr(apListTblLayer(P_CON_COL_L_HAISO_PATTERN_CD, xIdx)) & "_" & CStr(apIntHaisoBumonCD_Layer)
            %>
<!--全地区・全店舗データ-->
<!--全地区・全店舗のデータがある場合、出力-->
<%If CStr(apListTblLayer(P_CON_COL_L_CHIKU_CD, xIdx)) = "0" and CStr(apListTblLayer(P_CON_COL_L_TENPO_CD, xIdx)) = "0" Then%>
                    <tr style="height:28px;">
                        <td class="cell_field_no_color <%=xZenChikuBGColor %>" colspan="<%=apintHyojiKbn %>"> <img src="<%=xImgSrcZenChikuShimejikan%>" id="<%=xBtnId %>_0_9" alt="締時間" title="締時間" name="<%=xZenChikuBtnNameShimejikan %>" style="cursor:pointer; vertical-align: middle; display:<%=xBtnDisp%>" onclick="asSetLayerDisplay(this);" />&nbsp;&nbsp;<%=apListTblLayer(P_CON_COL_L_CHIKU_NM, xIdx) %></td>
<!--表示区分が「全て」の場合のみ店舗データ表示-->
<%If apintHyojiKbn = P_CON_HYOJI_ALL Then %>
                        <td class="cell_field_no_color <%=xMeisaiBGColor %>">&nbsp;&nbsp;<%=apListTblLayer(P_CON_COL_L_TENPO_NM, xIdx) %></td>
<%End If %>
                        <td class="cell_field_no_color cell_center <%=xMeisaiBGColor %>"><%=xDispShimejikan %></td>
                    </tr>
<%Else %>
<!--地区・店舗データ-->
                    <tr style="height:28px;">
<!--前レコードと地区CDが同一の場合、地区名は空白-->
<%If xOldChikuCD = CStr(apListTblLayer(P_CON_COL_L_CHIKU_CD, xIdx)) Then%>
                            <td class="cell_field_no_color <%=xChikuBGColor %>" colspan="<%=apintHyojiKbn %>">&nbsp;</td>
<%Else %>
                            <td class="cell_field_no_color <%=xChikuBGColor %>" colspan="<%=apintHyojiKbn %>"> <img src="<%=xImgSrcChikuShimejikan%>" id="<%=xBtnId %>_1_9" alt="締時間" title="締時間" name="<%=xChikuBtnNameShimejikan %>" style="cursor:pointer; vertical-align: middle; display:<%=xBtnDisp%>" onclick="asSetLayerDisplay(this);" />&nbsp;&nbsp;<%=apListTblLayer(P_CON_COL_L_CHIKU_NM, xIdx) %></td>
<%End If %>
<!--表示区分が「全て」の場合のみ店舗データ表示-->
<%If apintHyojiKbn = P_CON_HYOJI_ALL Then %>
                            <td class="cell_field_no_color <%=xTenpoBGColor%> TENPO_NAME "> <img src="<%=xImgSrcTenpoShimejikan%>" id="<%=xBtnId %>_2_9" alt="締時間" title="締時間" name="<%=xTenpoBtnNameShimejikan %>" style="display:<%=xBtnDisp_Tenpo%> cursor:pointer; vertical-align: middle;" onclick="asSetLayerDisplay(this);" />&nbsp;&nbsp;<%=apListTblLayer(P_CON_COL_L_TENPO_NM, xIdx) %></td>
<%End If %>
                        <td class="cell_field_no_color cell_center <%=xMeisaiBGColor%> SHIME_TIME <%If xLeadTimeCheckList(xIdx) = True Then%> SHIME_TOUJITSU <%End If%>"><%=xDispShimejikan %></td>
                    </tr>
<%End If %>
            <%End If %>
                <%'現レコード情報を退避
                xOldChikuCD = CStr(apListTblLayer(P_CON_COL_L_CHIKU_CD, xIdx))%>
            <%Next %>
        <%End If %>
        </table>
        </div>
    <table style="width:1000px;">
    <tr>
        <td class="cell_right">
        	<img name="imgUpdate" class="img_button" alt="更新" title="更新" src="<%=G_CON_IMG_BTN_SUB_UPDATE%>" onclick="afKensakuUpdate()" />
        </td>
    </tr>
    </table>

    <input type="hidden" id="hidTaishoBtnID" value="" />
    <input type="hidden" id="hidLayerSearchResult" value="<% = apintDefault_ErrCd %>" />
    </div>

<%
End Sub

Sub asCreateHtml_Meisai_Search_ErrorLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_ErrorLayer()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************

Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
    <div id="idLayerMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	    <div class="forMessage" id="spanJyokenMessageLayer" style="width:900px; text-align:center;"></div>
    </div>

    <input type="hidden" id="hidLayerSearchResult" value="<% = apintDefault_ErrCd %>" />
<%	
End Sub


'************************************************************************
'*	関数名      : afGetShimeTimeFormat
'*	機能概要    : 24時間表記にして返す
'*	引数        : 締時間
'*	備考        : 24時間表記にして返す
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
Function afGetShimeTimeFormat(Byval xShimeTime)

    Select Case xShimeTime
        Case "00:00"
            xShimeTime = "24:00（00:00）"
        Case "00:30"
            xShimeTime = "24:30（00:30）"
        Case "01:00"
            xShimeTime = "25:00（01:00）"
        Case "01:30"
            xShimeTime = "25:30（01:30）"
        Case "02:00"
            xShimeTime = "26:00（02:00）"
        Case "02:30"
            xShimeTime = "26:30（02:30）"
        Case "03:00"
            xShimeTime = "27:00（03:00）"
        Case "03:30"
            xShimeTime = "27:30（03:30）"
        Case "04:00"
            xShimeTime = "28:00（04:00）"
        Case Else
            xShimeTime = xShimeTime
    End Select
    
    afGetShimeTimeFormat = xShimeTime

End Function

%>
