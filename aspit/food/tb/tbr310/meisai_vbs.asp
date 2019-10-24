<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apintDisplayCount			'表示件数
	Dim apintSysDate				'ｼｽﾃﾑ日付(従業員検索でも使用するため)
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
	'=====================
	Dim apstrTenpoCD     			'店舗CD
	Dim apstrTenpoName				'選択された先頭店舗名
	Dim apintTenpoNum				'選択された店舗数-1
	Dim aplngJugyoinCD				'従業員CD
	Dim apintKigyoCD				'企業CD
	Dim apFinishDateFrom			'研修完了日(満了日)From
	Dim apFinishDateTo				'研修完了日(満了日)To
	Dim apDateHyojiKbn				'表示区分(1:研修完了日絞り込みなし、2:研修完了日絞り込みあり)
	Dim apLinkGatudo_Y              '明細ヘッダー部月度(月)
	Dim apLinkGatudo_M              '明細ヘッダー部月度(日)
	
	
	'■変数宣言(セレクト・レイヤ向け)
	' ⇒企業ログイン時の共通セレクトボックスで使用する変数
	' ⇒不要な場合は削除してください
	Dim apstrKitenDay				'基点日
	Dim apintKessanDay				'決算日
	Dim apintGatsudoFlg				'月度ﾌﾗｸﾞ
	Dim apstrGatsudo				'月度
	Dim apstrEndDay					'月度終了日
	
	Dim apblnOnlyKigyoBusho			'全ての店舗で部署管理単位が企業単位で管理の場合にTrue

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.9.4   新規作成 by安田
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'************************************************************************
	
	'--------------------------------------------------
	'【tbr310】変数初期化処理
	'--------------------------------------------------
	apintDisplayCount			= P_CON_MAX_COUNT_DEFAULT	
	apintSysDate				= cfSetDatetime()
	
	'--------------------------------------------------
	'【tbr310】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(apintSysDate, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'企業リストの存在チェック
	'If Not cfIsExistKigyoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
	'	apintDefault_ErrCd = 1
	'	Exit sub
	'End If
	
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'全ての店舗で部署管理単位が企業単位で管理か否かを求める
	If Not cfIsOnlyKigyoBusho(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode, apblnOnlyKigyoBusho) Then
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
		Exit Sub
	End If
	
End Sub
%>
