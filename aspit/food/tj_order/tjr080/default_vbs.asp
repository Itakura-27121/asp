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
	
	Dim apstrSessionID          	'セッションID
	Dim apstrWkCreateTime          	'ワーク作成日時
    Dim apstrServerName             'サーバー名
	
	Dim aplngDenpyoNumber           '伝票番号（売上伝票からの遷移時に使用）
	Dim apstrBackUrl                '戻り先URL（tjf040:未出荷一覧 tjf050:出荷確定一覧）
	
	
	'■変数宣言(セレクト・レイヤ向け)
	' ⇒共通セレクトボックスで使用する変数
	' ⇒不要な場合は削除してください
	Dim apstrKitenDay				'基点日
	Dim apintKessanDay				'決算日
	Dim apintGatsudoFlg				'月度ﾌﾗｸﾞ
	Dim apstrGatsudo				'月度
	Dim apstrEndDay					'月度終了日
	
	'■変数宣言(クッキー保存値)
	Dim apintMaxCount                    '表示件数
	Dim apintOutputForm                  '出力形式
    Dim apintDenpyoFilter                '伝票
	Dim apintOutputKubun                 '出力区分
	Dim apintOutputOrder                 '出力順
	Dim apintDispKamokuSum               '科目計出力
	Dim apintDispAllSum                  '総計出力
	Dim apintOutputNohinMain             '納品明細書（出力対象）
	Dim apintOutputNohinSub              '納品明細書（控）（出力対象）
	Dim apintOutputInfoGyosha            '業者情報（出力情報）
	Dim apintDenpyoPublishKubun          '伝票発行
	Dim apintOutputHaisouPattern         '配送ﾊﾟﾀｰﾝ出力
	Dim apintKaiPageHaisouPattern        '配送ﾊﾟﾀｰﾝで改ページ
    Dim aparrHaisouRouteGroupDBResult    '配送ルートグループリスト DBResult
    Dim aparrHaisouRouteDBResult         '配送ルートリスト DBResult
    Dim aplngDispOrder                   '表示順
    Dim apstrDispOrderLabel              '表示順ラベル
	
	'■変数宣言(その他)
	Dim apstrUriagebi               '売上日ラベル
	Dim apstrReducedTaxStartDate    '軽減税率開始日
	
	
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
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
	
	'画面遷移時は戻り先URLを取得
	apstrBackUrl = Trim(CStr(Request("hidBackUrl")))
	
	
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
		'表示タイトル設定
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI
				apstrTitle = "納品明細書"

		End Select
		apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)
		
		'処理モードによって行う処理を制御
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI
				'明細検索・表示画面の表示前処理を実行
				asInitialize_Meisai()
			
			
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

Function afGetSpecialLbl(ByVal vintLabelType, ByRef rstrSpecialLbl)
'************************************************************************
'*  関数名      : Function afGetSpecialLbl()
'*  機能概要    : ラベルの特別置換データを取得する
'*  引数        : ByVal vintLabelType  : ラベル種別(IN)
'*  引数        : ByRef rstrSpecialLbl : 置換ラベル(OUT)
'*  備考        :
'*  更新履歴    : Rev 14.2.17 新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Dim xstrLblName
	
	afGetSpecialLbl = False
	
	If vintLabelType = P_CON_LABEL_TYPE_URIAGEBI Then
	    xstrLblName = "売上日"
	Else
	    xstrLblName = "納品日"
	End If
	
	Set xParameterList = New ParameterList
	
		xSql = "SELECT"
	xSql = xSql & " [置換ﾗﾍﾞﾙ]"
	xSql = xSql & " FROM [MNT_特別ﾗﾍﾞﾙ置換] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業区分] = 2"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [元ﾗﾍﾞﾙ] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(xstrLblName, 20)			                    '元ﾗﾍﾞﾙ:Numeric(8, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, rstrSpecialLbl, "afGetSpecialLbl(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		rstrSpecialLbl  = xstrLblName
		afGetSpecialLbl = True
	Case Else
		'SQL_SUCCESS
		afGetSpecialLbl = True
	End Select
	Set xParameterList = Nothing

End Function

Function selectExistAllEigyoshoControlFlg()
    '************************************************************************
    '*  関数名      : Function afselectExistAll()
    '*  機能概要    : ログイン営業所CD = 0 かつ M_仕入先.営業所無しユーザ全営業所操作フラグ = True であるかどうか判定
    '*  引数        : なし
	'*  戻り値      : True/False
    '*  備考        : TJR240からコピー
	'*  更新履歴    : Rev 23.4.28 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
    '************************************************************************
	Dim xSql
	Dim xParameterList
    Dim rListTbl()
    Dim rListCnt
    selectExistAllEigyoshoControlFlg = False
	Set xParameterList = New ParameterList
	
	xSql = "SELECT"
	xSql = xSql & " [M_仕入先].[営業所無しユーザ全営業所操作フラグ]"
	xSql = xSql & " FROM [M_仕入先] WITH(NOLOCK)" 
	xSql = xSql & " WHERE [M_仕入先].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'仕入先CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "selectExistAllEigyoshoControlFlg(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_SUCCESS
		'SQL_SUCCESS
        If apintLogonEigyoshoCd = 0 Then
	        apEigyoshoResultFlg = rListTbl(0, 0)
        End If
		selectExistAllEigyoshoControlFlg = True
	Case Else
	End Select
	Set xParameterList = Nothing

End Function

Function selectExistHacchuGroupFlg()
    '************************************************************************
    '*  関数名      : Function selectExistHacchuGroupFlg()
    '*  機能概要    : 発注グループを利用するかどうか判定
    '*  引数        : なし
	'*  戻り値      : True/False
    '*  備考        : 
	'*  更新履歴    : Rev 24.1.11  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 森口
    '************************************************************************
	Dim xSql
	Dim xParameterList
    Dim rListTbl()
    Dim rListCnt
    selectExistHacchuGroupFlg = False
	Set xParameterList = New ParameterList
	
	xSql = "SELECT *"
	xSql = xSql & " FROM [M_企業仕入先] WITH(NOLOCK)" 
	xSql = xSql & " WHERE [M_企業仕入先].[仕入先CD] = ?"
    xSql = xSql & "   AND [M_企業仕入先].[ﾄｰﾎｰ発注グループ利用ﾌﾗｸﾞ] = 1"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'仕入先CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "selectExistHacchuGroupControlFlg(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_SUCCESS
        apEigyoshoResultFlg = True
    	selectExistHacchuGroupFlg = True
    Case SQL_DATA_NONE
	    selectExistHacchuGroupFlg = True
	Case Else
	End Select
	Set xParameterList = Nothing

End Function

Function selectExistDenshiChoboFlg()
    '************************************************************************
    '*  関数名      : Function selectExistDenshiChoboFlg()
    '*  機能概要    : 電子帳簿保存利用仕入先であるかどうか判定
    '*  引数        : なし
	'*  戻り値      : True/False
    '*  備考        : なし
	'*  更新履歴    : Rev 24.11.14 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
    '************************************************************************
	Dim xSql
	Dim xParameterList
    Dim rListTbl()
    Dim rListCnt
    selectExistDenshiChoboFlg = False
	Set xParameterList = New ParameterList
	
	xSql = "SELECT"
	xSql = xSql & " [M_仕入先].[電子帳簿利用区分_納品明細書]"
	xSql = xSql & " FROM [M_仕入先] WITH(NOLOCK)" 
	xSql = xSql & " WHERE [M_仕入先].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'仕入先CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "selectExistDenshiChoboFlg(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_SUCCESS
		'SQL_SUCCESS
	    apDenshiChoboFlg = rListTbl(0, 0)
		selectExistDenshiChoboFlg = True
	Case Else
	End Select
	Set xParameterList = Nothing

End Function
%>
