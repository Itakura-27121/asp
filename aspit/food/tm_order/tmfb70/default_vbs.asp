<!-- default_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'エラーコード
	Dim apintDefault_ErrCd
	apintDefault_ErrCd = 0
	'　⇒マスタ不備やDB接続不可等、処理を継続できないようなエラーの場合に利用
	'　　（登録処理エラー等の場合は各画面にて）
	
	'処理モード
	Dim apintDefault_ShoriMode
	'　⇒実行処理、画面表示の制御に利用
	
	
	'■変数宣言(セレクト・レイヤ向け)
	' ⇒企業ログイン時の共通セレクトボックスで使用する変数
	' ⇒不要な場合は削除してください
	Dim apstrKitenDay				'基点日
	Dim apintKessanDay				'決算日
	Dim apintGatsudoFlg				'月度ﾌﾗｸﾞ
	Dim apstrGatsudo				'月度
	Dim apstrEndDay					'月度終了日
	
    Dim apstrSessionID			    'SESSIONID
    Dim apintResult				    '処理結果
	
	Dim apstrSysDate                'システム日付
	Dim apstrSysDateTime            'システム日時
	
	Dim apintPickingExistKbn        'ピッキング設定存在区分(0:ピッキング日の設定がない 1:ピッキング日の設定がある 2:配送データ無し)
	
	Dim P_CON_KIRIKAE_TIME          '発注日切替時間（定数的に使用）
	
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'************************************************************************
	
	
	'--------------------------------------------------
	' セッション処理
	'--------------------------------------------------
	'セッションの値設定
	Call cfSessionSet
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'--------------------------------------------------
	' デバッグモード向け共通処理呼出
	'--------------------------------------------------
	Call csCollectDebugInformation(apblnConst_DebugMode, apDebugInformation)
	
	
	'--------------------------------------------------
	' 処理モード設定
	'--------------------------------------------------
	apintDefault_ShoriMode    = P_CON_SHORI_MODE_MEISAI
	'前画面からの引継値が存在する場合は取得
	If Trim(CStr(Request("hidShoriMode"))) <> "" Then
		apintDefault_ShoriMode = CInt(Trim(CStr(Request("hidShoriMode"))))
	End If
	
	apstrSysDate = Format(cfSetDatetime(), "YYYY/MM/DD")
	apstrSysDateTime = cfSetDatetime()
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
        '表示タイトル設定
        Select Case apintDefault_ShoriMode
	        Case P_CON_SHORI_MODE_MEISAI
		        apstrTitle_Title = "配送部門用配送・締時間設定(基本)"
	        Case P_CON_SHORI_MODE_COPY
		        apstrTitle_Title = "配送部門用配送・締時間設定(複写登録)"
        End Select
		apstrTitle_SubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)

		'処理モードによって行う処理を制御
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI
				'明細検索・表示画面の表示前処理を実行
				asInitialize_Meisai()
			Case P_CON_SHORI_MODE_COPY
				'複写登録画面の表示前処理を実行
				asInitialize_Copy()
			
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
		End Select
		
		'DB接続解除
		Call cfCloseDatabase
		
	Else
		'DB接続エラー
		apintDefault_ErrCd = 99
	End If
	
	
	'--------------------------------------------------
	' HTML生成処理実行
	'--------------------------------------------------
	Call asCreateHtml_Default()
	
End Sub

Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetKessanDayGatsudoFlg = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_企業].[決算日]"
	xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [M_企業]"
	xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(search_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    apintDefault_ErrCd = 4
	Case SQL_DATA_NONE
	    apintDefault_ErrCd = 1
		Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
	Case Else
		'SQL_SUCCESS
		rintKessanDay     = CInt(xTempTbl(0,0))
		rintGatsudoFlg    = CInt(xTempTbl(1,0))
		afGetKessanDayGatsudoFlg = True
	End Select
	Set xParameterList = Nothing
	
End Function

'****
'　確認処理時使用関数
'****
Function afGetKirikaeTime()
'************************************************************************
'*	関数名		: Function afGetKirikaeTime()
'*	機能概要	: 発注日切替時間の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川 
'************************************************************************
    Dim xSql
    Dim xTmp
    
    afGetKirikaeTime = False
    
    xSql = "SELECT [発注日切替時間] FROM [M_ｺﾝﾄﾛｰﾙ] WHERE [ID] = 1"
    
    Select Case cfGetSearchData_Param(xSql, Nothing, xTmp, "afGetKirikaeTime(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG,SQL_DATA_NONE
        Exit Function
    Case SQL_SUCCESS
        '発注日切替時間に設定
        P_CON_KIRIKAE_TIME = cfTryCstr(xTmp)
    End Select

    afGetKirikaeTime = True

End Function

Function afGetPickingSettei(ByVal vintTuikaHaisoKbn, ByVal vintTenpoKbn, ByVal vintHaisoBumonCD, ByVal vintChikuCD, ByVal vintTenpoCD, _
                             ByVal vintHaisoPatternCD, ByRef rPickingKbn)
'************************************************************************
'*	関数名		: Function afGetPickingSettei()
'*	機能概要	: 比較対象のテーブルにピッキング日の設定があるかを取得
'*  引数        : ByVal vintTuikaHaisoKbn   : 追加配送区分(IN)
'*              : ByVal vintTenpoKbn        : 店舗区分(IN)[1:基本 2:地区 3:店舗]
'*              : ByVal vintHaisoBumonCD    : 配送部門CD(IN)
'*              : ByVal vintChikuCD         : 地区CD(IN)
'*              : ByVal vintTenpoCD         : 店舗CD(IN)
'*              : ByVal vintHaisoPatternCD  : 配送ﾊﾟﾀｰﾝCD(IN)
'*              : ByRef rPickingKbn         : ピッキング設定存在フラグ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTmpTbl()
	Dim xTmp
	Dim xTmpChikuCD
	Dim xTmpTenpoCD
	

	afGetPickingSettei = False
    
    '店舗区分によって地区CDと店舗CDを設定
    Select case CInt(vintTenpoKbn)
    case P_CON_KBN_KIHON
        '基本
        xTmpChikuCD  = 0
        xTmpTenpoCD  = 0
	case P_CON_KBN_CHIKU
        '地区
        xTmpChikuCD  = vintChikuCD
        xTmpTenpoCD  = 0
    case P_CON_KBN_TENPO
        '店舗
        xTmpChikuCD  = 0
        xTmpTenpoCD  = vintTenpoCD
    End Select
    
    '----------------------------------------------
    '　配送データ取得
    '----------------------------------------------
    Select Case afGetHaisoSetteiSQL(vintTuikaHaisoKbn, P_CON_KBN_CD_SHITEI, vintHaisoBumonCD, xTmpChikuCD, xTmpTenpoCD, vintHaisoPatternCD, xTmpTbl)
	Case SQL_NG
		Exit Function
    Case SQL_DATA_NONE
        rPickingKbn = P_CON_PICKING_DATA_NONE
	    afGetPickingSettei	= True
	    Exit Function
	Case Else
	End Select
    
	Set xParameterList = New ParameterList
	
    '----------------------------------------------
    '　ピッキング日データ取得
    '----------------------------------------------
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " [ﾋﾟｯｷﾝｸﾞ日]"    
    If vintTuikaHaisoKbn = P_CON_TUJYO_HAISO Then
    '--*通常配送
        xSql = xSql & " FROM [M_配送ﾋﾟｯｷﾝｸﾞ日] WITH(NOLOCK) "
    Else
    '--*追加配送
        xSql = xSql & " FROM [M_配送ﾋﾟｯｷﾝｸﾞ日_追加] WITH(NOLOCK) "
    End If
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [配送部門CD] = ?"
    xSql = xSql & " AND [地区CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " AND [配送ﾊﾟﾀｰﾝCD] = ?"
    
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(vintHaisoBumonCD, 4, 0)		    '配送部門CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(xTmpChikuCD, 4, 0)		        '営業所CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(xTmpTenpoCD, 4, 0)		        '店舗CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(vintHaisoPatternCD, 4, 0)		'配送パターンCD:Numeric(4, 0)
    
    Select Case cfGetSearchData_Param(xSql, xParameterList, xTmp, "afGetPickingSettei(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        rPickingKbn = P_CON_PICKING_SETTEI_NONE
    Case SQL_SUCCESS
        rPickingKbn = P_CON_PICKING_SETTEI_EXIST
    End Select

    Set xParameterList = Nothing    

	afGetPickingSettei = True

End Function

Function afCompareNormal_Additional(ByVal vNormalHaisoList(), ByVal vNormalShimeList(), ByVal vAdditionalHaisoList(), ByVal vAdditionalShimeList(), _
                                     ByVal vTuikaHaisoKbn, ByVal vintHaisoShimeKbn, ByRef rErrYoubiKbn, ByRef rErrLeadTime, ByRef rErrShime)
'************************************************************************
'*	関数名		: Function afCompareNormal_Additional()
'*	機能概要	: 通常設定と追加設定の比較
'*  引数        : ByVal vNormalHaisoList     : 通常配送設定リスト(IN)
'*              : ByVal vNormalShimeList     : 通常締時間設定リスト(IN)
'*              : ByVal vAdditionalHaisoList : 追加配送設定リスト(IN)
'*              : ByVal vAdditionalShimeList : 追加締時間設定リスト(IN)
'*              : ByVal vTuikaHaisoKbn       : 追加配送区分(IN)（変更対象）
'*              : ByVal vintHaisoShimeKbn    : 配送締区分(IN)（変更対象）[1:配送設定　2:締時間設定]
'*              : ByRef rErrYoubiKbn         : エラー曜日区分(OUT)
'*              : ByRef rErrLeadTime         : エラー配送設定(OUT)
'*              : ByRef rErrShime            : エラー締時間(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川 
'************************************************************************
    Dim xIdx
    Dim xYoubiIdx   '配送設定日を考慮した締時間設定のインデックス
    
    afCompareNormal_Additional = False
    
    For xIdx = 0 To 6
    
        If CInt(vNormalHaisoList(xIdx,0)) < CInt(vAdditionalHaisoList(xIdx,0)) Then
            '●[通常・配送設定] < [追加・配送設定]　→　NG
            
            'エラー情報のセット
            rErrYoubiKbn = xIdx + 1
            '(通常配送が休日設定の場合はrErrLeadTime = -1に設定)
            If CInt(vNormalHaisoList(xIdx,0))=-1 Then
                rErrLeadTime = -1
            Else
                rErrLeadTime = cfIIf(vTuikaHaisoKbn = P_CON_TUJYO_HAISO, CInt(vAdditionalHaisoList(xIdx,0)), CInt(vNormalHaisoList(xIdx,0)))	        
            End If
            rErrShime = ""
            
            Exit Function
            
        ElseIf CInt(vNormalHaisoList(xIdx,0)) = CInt(vAdditionalHaisoList(xIdx,0)) Then
            '●[通常・配送設定] = [追加・配送設定]　→　締時間を比較
            
            If CInt(vNormalHaisoList(xIdx,0)) <> -1 Then
            '休日設定の時はOK
            
                '比較する曜日を取得
                xYoubiIdx = afSelected_YobiGet(xIdx, vNormalHaisoList(xIdx,0))
                
                If CStr(vNormalShimeList(0,xYoubiIdx)) < CStr(vAdditionalShimeList(0,xYoubiIdx)) Then
                    '*[通常・締時間設定] < [追加・締時間設定] →　OK
                Else
                    '*[通常・締時間設定] >= [追加・締時間設定] →　NG
                    
                    'エラー情報のセット
                    If vintHaisoShimeKbn = P_CON_HAISOSHIME_KBN_HAISO Then
                        rErrYoubiKbn = xIdx + 1
                        rErrLeadTime = cfIIf(vTuikaHaisoKbn = P_CON_TUJYO_HAISO, CInt(vAdditionalHaisoList(xIdx,0)), CInt(vNormalHaisoList(xIdx,0)))     
                    Else
                        rErrYoubiKbn = xYoubiIdx + 1
                        rErrShime = cfIIf(vTuikaHaisoKbn = P_CON_TUJYO_HAISO, CStr(vAdditionalShimeList(0,xYoubiIdx)), CStr(vNormalShimeList(0,xYoubiIdx)))
                    End If
                    
                    
                    Exit Function
                    
                End If
                    
            
            End If
            
        Else
            '●[通常・配送設定] > [追加・配送設定]　→　OK
        End If
    
    
    Next
    
    afCompareNormal_Additional = True

End Function

Function afGetHaisoSetteiSQL(ByVal vintTuikaHaisoKbn, ByVal vintTenpoKbn, ByVal vintHaisoBumonCD, ByVal vintChikuCD, ByVal vintTenpoCD, _
                             ByVal vintHaisoPatternCD, ByRef rResultTbl())
'************************************************************************
'*	関数名		: Function afGetHaisoSetteiSQL()
'*	機能概要	: 配送設定データ取得
'*  引数        : ByVal vintTuikaHaisoKbn   : 追加配送区分(IN)
'*              : ByVal vintTenpoKbn        : 店舗区分(IN)[1:企業 2:地区 3:店舗]
'*              : ByVal vintHaisoBumonCD    : 配送部門CD(IN)
'*              : ByVal vintChikuCD         : 地区CD(IN)
'*              : ByVal vintTenpoCD         : 店舗CD(IN)
'*              : ByVal vintHaisoPatternCD  : 配送ﾊﾟﾀｰﾝCD(IN)
'*              : ByRef rResultTbl          : 結果格納配列(OUT)
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE ﾃﾞｰﾀ無し
'*              : SQL_SUCCESS   成功
'*  備考        : データは横方向に格納 
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川 
'************************************************************************
Dim xSql
Dim xParameterList
Dim xTmpCnt
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT TOP 1 "
    xSql = xSql & "  IsNull([納品日1], -1) AS 納品日1"
    xSql = xSql & " ,IsNull([納品日2], -1) AS 納品日2"
    xSql = xSql & " ,IsNull([納品日3], -1) AS 納品日3"
    xSql = xSql & " ,IsNull([納品日4], -1) AS 納品日4"
    xSql = xSql & " ,IsNull([納品日5], -1) AS 納品日5"
    xSql = xSql & " ,IsNull([納品日6], -1) AS 納品日6"
    xSql = xSql & " ,IsNull([納品日7], -1) AS 納品日7"
    If vintTuikaHaisoKbn = P_CON_TUJYO_HAISO Then
        xSql = xSql & " FROM [M_配送部門用配送基本2014] WITH(NOLOCK)"
    Else
        xSql = xSql & " FROM [M_配送部門用配送基本2014_追加] WITH(NOLOCK)"
    End If
    xSql = xSql & " WHERE [企業CD] = ? "
    xSql = xSql & " AND   [配送部門CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(vintHaisoBumonCD, 4, 0)	            '配送部門CD:Numeric(4, 0)
    Select Case vintTenpoKbn
    Case P_CON_KBN_KIHON
        xSql = xSql & "AND   [地区CD] = 0 "
        xSql = xSql & "AND   [店舗CD] = 0 "
    Case P_CON_KBN_CHIKU
        xSql = xSql & "AND   (   (    [地区CD] = 0 "
        xSql = xSql & "           AND [店舗CD] = 0) "
        xSql = xSql & "       OR (    [地区CD] = ? "
        xSql = xSql & "           AND [地区CD] <> 0 "
        xSql = xSql & "           AND [店舗CD] = 0)) "
        Call xParameterList.AddNumeric(vintChikuCD, 4, 0)		        '地区CD:Numeric(4, 0)
    Case P_CON_KBN_TENPO
        xSql = xSql & " AND   [店舗CD] in(0, ?) "
        Call xParameterList.AddNumeric(vintTenpoCD, 4, 0)		        '店舗CD:Numeric(4, 0)
        If vintChikuCD <> 0 Then
            xSql = xSql & " AND   [地区CD] in(0, ?) "
            Call xParameterList.AddNumeric(vintChikuCD, 4, 0)		        '地区CD:Numeric(4, 0)
        Else
            '店舗CDから上位地区CDを取得
            xSql = xSql & "AND ( "
            xSql = xSql & "    [地区CD] = 0 "
            xSql = xSql & "    OR [地区CD] in ( "
            xSql = xSql & "      SELECT"
            xSql = xSql & "        [地区CD] "
            xSql = xSql & "      FROM"
            xSql = xSql & "        [M_店舗] "
            xSql = xSql & "      WHERE [企業CD] = ? "
            xSql = xSql & "        AND [店舗CD] = ? "
            xSql = xSql & "    )"
            xSql = xSql & "  ) "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(vintTenpoCD, 4, 0)		        '店舗CD:Numeric(4, 0)
        End If
    Case Else
        'P_CON_KBN_CD_SHITEI(指定階層の設定取得用)
        xSql = xSql & "AND   [地区CD] = ? "
        xSql = xSql & "AND   [店舗CD] = ? "
        Call xParameterList.AddNumeric(vintChikuCD, 4, 0)		        '地区CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(vintTenpoCD, 4, 0)		        '店舗CD:Numeric(4, 0)
    End Select
    
    xSql = xSql & " AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(vintHaisoPatternCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
    
    xSql = xSql & "ORDER BY [店舗CD] DESC, [地区CD] DESC "
        

	afGetHaisoSetteiSQL = cfMkArraySearchData_Param(xSql, xParameterList, xTmpCnt, rResultTbl, "afGetHaisoSetteiSQL:" & cfIIf(vintTuikaHaisoKbn = P_CON_TUJYO_HAISO,"通常配送","追加配送")  & "(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    
    Set xParameterList = Nothing

End Function

Function afGetShimejikanSetteiSQL(ByVal vintTuikaHaisoKbn, ByVal vintTenpoKbn, ByVal vintHaisoBumonCD, ByVal vintChikuCD, _
                                  ByVal vintTenpoCD, ByVal vintHaisoPatternCD, ByRef rResultTbl())
'************************************************************************
'*	関数名		: Function afGetShimejikanSetteiSQL()
'*	機能概要	: 締時間設定データ取得
'*  引数        : ByVal vintTuikaHaisoKbn   : 追加配送区分(IN)
'*              : ByVal vintTenpoKbn        : 店舗区分(IN)[1:企業 2:地区 3:店舗]
'*              : ByVal vintHaisoBumonCD    : 配送部門CD(IN)
'*              : ByVal vintChikuCD         : 地区CD(IN)
'*              : ByVal vintTenpoCD         : 店舗CD(IN)
'*              : ByVal vintHaisoPatternCD  : 配送ﾊﾟﾀｰﾝCD(IN)
'*              : ByRef rResultTbl          : 結果格納配列(OUT)
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE ﾃﾞｰﾀ無し
'*              : SQL_SUCCESS   成功
'*  備考        : [M_ｺﾝﾄﾛｰﾙ].[発注日切替時間]より前のデータは24時間足したものを返す
'*              : データは縦方向に格納
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川 
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTmpCnt
    
    Set xParameterList = New ParameterList
    
    xSql = ""
	xSql = " SELECT TOP 7"
	xSql = xSql & " CASE WHEN TBL_締時間.[発注締時間] > [M_ｺﾝﾄﾛｰﾙ].[発注日切替時間]"
	xSql = xSql & "      THEN TBL_締時間.[発注締時間] "
	xSql = xSql & "      ELSE CONVERT(VARCHAR,DATEPART(HH, TBL_締時間.[発注締時間]) + 24) + CONVERT(VARCHAR, RIGHT(TBL_締時間.[発注締時間],3)) "
	xSql = xSql & " END AS [発注締時間]"
	If vintTuikaHaisoKbn = P_CON_TUJYO_HAISO Then
	    xSql = xSql & " FROM [M_発注締時間配送] AS TBL_締時間 WITH(NOLOCK)"
	Else
	    xSql = xSql & " FROM [M_発注締時間配送_追加] AS TBL_締時間 WITH(NOLOCK)"
	End If
	xSql = xSql & " LEFT JOIN [M_ｺﾝﾄﾛｰﾙ] "
	xSql = xSql & " ON [M_ｺﾝﾄﾛｰﾙ].[ID] = 1"
    xSql = xSql & " WHERE [企業CD] = ? "
    xSql = xSql & " AND   [配送部門CD] = ? "
    xSql = xSql & " AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(vintHaisoBumonCD, 4, 0)		    '配送部門CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(vintHaisoPatternCD, 4, 0)		'配送パターンCD:Numeric(4, 0)
    xSql = xSql & " AND   [発注日] = '9999/99/99' "
    xSql = xSql & " AND   [当日納品区分] = 0 "
    
    Select Case vintTenpoKbn
    Case P_CON_KBN_KIHON
        xSql = xSql & "AND   [地区CD] = 0 "
        xSql = xSql & "AND   [店舗CD] = 0 "
    Case P_CON_KBN_CHIKU
        xSql = xSql & "AND   (   (    [地区CD] = 0 "
        xSql = xSql & "           AND [店舗CD] = 0) "
        xSql = xSql & "       OR (    [地区CD] = ? "
        xSql = xSql & "           AND [地区CD] <> 0 "
        xSql = xSql & "           AND [店舗CD] = 0)) "
        Call xParameterList.AddNumeric(vintChikuCD, 4, 0)		    '地区CD:Numeric(4, 0)
    Case P_CON_KBN_TENPO
        xSql = xSql & " AND   [店舗CD] in(0, ?) "
        Call xParameterList.AddNumeric(vintTenpoCD, 4, 0)		        '店舗CD:Numeric(4, 0)
        If vintChikuCD <> 0 Then
            xSql = xSql & " AND   [地区CD] in(0, ?) "
            Call xParameterList.AddNumeric(vintChikuCD, 4, 0)		        '地区CD:Numeric(4, 0)
        Else
            '店舗CDから上位地区CDを取得
            xSql = xSql & "AND ( "
            xSql = xSql & "    [地区CD] = 0 "
            xSql = xSql & "    OR [地区CD] in ( "
            xSql = xSql & "      SELECT"
            xSql = xSql & "        [地区CD] "
            xSql = xSql & "      FROM"
            xSql = xSql & "        [M_店舗] "
            xSql = xSql & "      WHERE [企業CD] = ? "
            xSql = xSql & "        AND [店舗CD] = ? "
            xSql = xSql & "    )"
            xSql = xSql & "  ) "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(vintTenpoCD, 4, 0)		        '店舗CD:Numeric(4, 0)
        End If
    Case Else
        'P_CON_KBN_CD_SHITEI(指定階層の設定取得用)
        xSql = xSql & "AND   [地区CD] = ? "
        xSql = xSql & "AND   [店舗CD] = ? "
        Call xParameterList.AddNumeric(vintChikuCD, 4, 0)		        '地区CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(vintTenpoCD, 4, 0)		        '店舗CD:Numeric(4, 0)
    End Select
    
    
    
    xSql = xSql & "ORDER BY [店舗CD] DESC, [地区CD] DESC, [発注曜日] "
	
	afGetShimejikanSetteiSQL = cfMkArraySearchData_Param(xSql, xParameterList, xTmpCnt, rResultTbl, "afGetShimejikanSetteiSQL:" & cfIIf(vintTuikaHaisoKbn = P_CON_TUJYO_HAISO,"通常配送","追加配送") & "(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)

    Set xParameterList = Nothing

End Function

%>
