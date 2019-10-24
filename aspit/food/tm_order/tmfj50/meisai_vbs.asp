<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apstrPrototypeCodeFrom		'コード(From)
	Dim apstrPrototypeCodeTo		'コード(To)
	Dim apstrPrototypeCode			'コード(複数)
	Dim apintPrototypeCodeMethod	'コード(指定条件)
	Dim apstrPrototypeName			'名称
	Dim aplngPrototypeAmount		'数量
	Dim apdateUpdateDateFrom		'更新日付(From)
	Dim apdateUpdateDateTo			'更新日付(To)
	Dim apintDisplayCount			'表示件数
	Dim apblnIsError				'エラー区分
	Dim apstrKigyoCd				'企業CD(複数可)
	'■変数宣言(ajax処理用)
	Dim apintResultCode				'結果コード
	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim apstrUpdateDate				'更新日付
	Dim aplngDataCount				'データ件数
	Dim aplngRecordCnt				'表示レコード件数
	Dim aparrRecordTbl()			'表示レコード配列
	Dim apintCurrentPage			'現在ページ
	Dim apstrSourceId				'イベント起動元ID
	Dim apRequestDataMap
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	
	'--------------------------------------------------
	'【prototype】変数初期化処理
	'--------------------------------------------------
	apstrPrototypeCodeFrom		= ""
	apstrPrototypeCodeTo		= ""
	apstrPrototypeCode			= ""
	apintPrototypeCodeMethod	= G_CON_SHITEI_METHOD_VALUE
	apstrPrototypeName			= ""
	aplngPrototypeAmount		= 0
	apdateUpdateDateFrom		= ""
	apdateUpdateDateTo			= cfSetDatetime()
	apintDisplayCount			= P_CON_MAX_COUNT_DEFAULT
	apblnIsError				= False
	apstrKigyoCd				= ""
	
	
	'--------------------------------------------------
	'【prototype】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'起点日を取得
	If Not(cfGetKitenDay_Shiiresaki(aplngLogonShiiresakiCd, cfSetDatetime, apstrKitenDay, apblnConst_DebugMode)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
	'企業リストの存在チェック
	'If Not cfIsExistKigyoList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
	'	apintDefault_ErrCd = 2
	'	Exit sub
	'End If
	
End Sub
%>
