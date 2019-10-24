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
	
	'【クッキー保存値】
	Dim apintMaxCount				'表示件数
	Dim apintDefaultStatus			'ステータス
	Dim apintDefaultSearchKbn		'企業食材コード・指定区分
	Dim apintDefaultSort			'表示順
	Dim apintDefaultUpdateToriEndDateOnly   '未承認時取扱終了日更新のみ
    Dim apintDefaultUpdateToriEndDateExcept '未承認時取扱終了日更新を除く
	
	
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'************************************************************************
	Dim xProcID     'ﾕｰｻﾞの使用権限確認用
	
    Call csCollectOperationLog("初期表示")
	
	'--------------------------------------------------
	' 起動区分の取得
	'--------------------------------------------------
	If Trim(CStr(Request("hidKakunin"))) = "1" Then
		xProcID = "tmf420/default.asp?hidKakunin=1"
	Else
	    xProcID = "tmf420/default.asp?hidKakunin=0"
	End If
	
	
	'--------------------------------------------------
	' セッション処理
	'--------------------------------------------------
	'セッションの値設定
	Call cfSessionSet
	'セッションチェック
	If Not cfValidateSessionConnection() Then
		Response.End()
	End If
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(xProcID)
	
	'--------------------------------------------------
	' デバッグモード向け共通処理呼出
	'--------------------------------------------------
	Call csCollectDebugInformation(apblnConst_DebugMode, apDebugInformation)
	
	
	'--------------------------------------------------
	' 処理モード設定
	'--------------------------------------------------
	apintDefault_ShoriMode    = P_CON_SHORI_MODE_SYONIN
	'前画面からの引継値が存在する場合は取得
	If Trim(CStr(Request("hidShoriMode"))) <> "" Then
		apintDefault_ShoriMode = CLng(Trim(CStr(Request("hidShoriMode"))))
	End If
	
	If Trim(CStr(Request("hidKakunin"))) = "1" Then
		apintDefault_ShoriMode = P_CON_SHORI_MODE_KAKUNIN
	End If
	
	
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
		'表示タイトル設定
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_SYONIN
				apstrTitle = "食材承認一覧"
			Case P_CON_SHORI_MODE_KAKUNIN
				apstrTitle = "食材承認一覧（確認）"
			Case P_CON_SHORI_MODE_RIREKI
				apstrTitle = "食材承認履歴"
		End Select
		apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)
		
		'処理モードによって行う処理を制御
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_SYONIN, P_CON_SHORI_MODE_KAKUNIN
				'明細検索・表示画面の表示前処理を実行
				asInitialize_Meisai()
'			Case P_CON_SHORI_MODE_RIREKI
'				'共通部品使用サンプル画面の表示前処理を実行
'				asInitialize_Sample()
			
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
		End Select
		
		'DB接続解除
		Call cfCloseDatabase
		
	Else
		'DB接続エラー
		apintDefault_ErrCd = P_CON_ERR_CODE_ERROR_ELSE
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
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 15.9.14  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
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
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(search_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rintKessanDay     = CLng(xTempTbl(0,0))
        rintGatsudoFlg    = CLng(xTempTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
        apintDefault_ErrCd = P_CON_ERR_CODE_KIGYO_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = P_CON_ERR_CODE_ERROR_ELSE
        End If
    End Select
	Set xParameterList = Nothing
	
End Function

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 藤本
'************************************************************************
    Dim xMessage

	Select Case vErrorCode
        Case G_CON_RESULT_CODE_SUCCESSFUL
            xMessage = ""
		Case P_CON_ERR_CODE_KIGYO_NONE
			xMessage = Replace(MSG_INF005, "{0}", "企業")
		Case P_CON_ERR_CODE_SHIIRE_NONE
			xMessage = Replace(MSG_INF005, "{0}", "企業仕入先")
		Case P_CON_ERR_CODE_DAIBUNRUI_NONE
			xMessage = Replace(MSG_INF005, "{0}", "大分類")
		Case P_CON_ERR_CODE_TENPO_NONE
			xMessage = Replace(MSG_INF005, "{0}", "店舗")
		Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
			xMessage = MSG_ERR001
		Case Else
			xMessage = MSG_ERR057
	End Select
    
    afGetMessage = xMessage
    
End Function


Function afUpdateWorkData_Input(vlngDataCnt)
'************************************************************************
'*  関数名      : Function afUpdateWorkData_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : vlngDataCnt : 画面表示件数
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'************************************************************************
    Dim xIdx
    
    afUpdateWorkData_Input = False
    
    Call csOutputLogDebug("afUpdateWorkData_Input(meisai_ajax_search.asp)", err.Description, agblnDebugMode)
    If vlngDataCnt > 0 Then
        For xIdx = 0 To vlngDataCnt - 1
            If Not afUpdateWorkData_Input_Sub(xIdx) Then
                Exit Function
            End If
        Next
    End If
    
    afUpdateWorkData_Input = True
    
End Function

Function afUpdateWorkData_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWorkData_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'************************************************************************
    Dim xstrShokuzaiId
    Dim xlngShoriTaishoFlg
    Dim xstrKigyoShokuzaiCode
    Dim xlngDaiBunruiCode
    DIm xlngChuBunruiCode
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWorkData_Input_Sub = False
    
    xstrShokuzaiId          = apRequestDataMap.GetStr("hidSyokuzaiID" & vIdx)
    xlngShoriTaishoFlg      = apRequestDataMap.GetLng("chkSentaku" & vIdx, 0)
    xstrKigyoShokuzaiCode   = apRequestDataMap.GetStrNullToDefault("txtSyokuzaiCD_Meisai" & vIdx,"")
    xlngDaiBunruiCode       = apRequestDataMap.GetLng("idDaibunruiSelector_Meisai" & vIdx, 0)
    xlngChuBunruiCode       = RIGHT(apRequestDataMap.GetLng("idChubunruiSelector_Meisai" & vIdx, 0),4)

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WTM_業者企業食材_承認一覧] SET"
    xSql = xSql & " [処理対象ﾌﾗｸﾞ] = ?"
    Call xParameterList.AddNumeric(xlngShoriTaishoFlg, 1, 0)    '処理対象ﾌﾗｸﾞ, numeric(1, 0)
    If xlngShoriTaishoFlg = 1 Then
        xSql = xSql & ",[入力企業食材CD] = ?"
        Call xParameterList.AddVarchar(xstrKigyoShokuzaiCode,13)    '入力企業食材CD, varchar(13)
        xSql = xSql & ",[選択大分類CD] = ?"
        Call xParameterList.AddNumeric(xlngDaiBunruiCode, 4, 0)     '選択大分類CD, numeric(4, 0)
        xSql = xSql & ",[選択中分類CD] = ?"
        Call xParameterList.AddNumeric(xlngChuBunruiCode, 4, 0)     '選択中分類CD, numeric(4, 0)
    Else
        '処理対象ﾌﾗｸﾞが選択されていなかった場合は各セレクトボックス用の設定値を初期化する
        xSql = xSql & ",[入力企業食材CD] = '' "
        xSql = xSql & ",[選択大分類CD] = 0 "
        xSql = xSql & ",[選択中分類CD] = 0 "
    End If
    xSql = xSql & " WHERE [SESSIONID] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    xSql = xSql & " AND [作成日時] = ?"
    Call xParameterList.AddVarchar(apstrSearchTime, 19)     '作成日時, varchar(19)
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " AND [食材ID] = ? "
    Call xParameterList.AddNumeric(xstrShokuzaiId, 12, 0)         '食材ID, numeric(12, 0)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWorkData_Input_Sub(meisai_ajax_search.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWorkData_Input_Sub = True
    Case Else
        'SQL_NG
        afUpdateWorkData_Input_Sub = False
        Set xParameterList = Nothing
        If cfSystemRetryPossible(apintSearchResult) Then
            apintKensaku = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
        End If
        Exit Function
    End Select
    Set xParameterList = Nothing
    
End Function

%>