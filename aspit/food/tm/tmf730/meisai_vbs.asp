<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim aplngKigyoCd				'企業CD(From)
	Dim apstrShiiresakiCodeFrom		'仕入先コード(From)
	Dim apstrShiiresakiCodeTo		'仕入先コード(To)
	Dim apstrShiiresakiCode			'仕入先コード(複数)
	Dim apintShiiresakiCodeMethod	'仕入先コード(指定条件)
	Dim apstrShiiresakiName			'仕入先名
	Dim apstrLastUpdateDate			'最終更新日
	Dim apintToriatsukaiKubun		'取扱食材
	Dim apstrShokuzaiCodeFrom		'食材コード(From)
	Dim apstrShokuzaiCodeTo			'食材コード(To)
	Dim apstrShokuzaiCode			'食材コード(複数)
	Dim apintShokuzaiCodeMethod		'食材コード(指定条件)
	Dim apstrShokuzaiName			'食材名
	Dim apstrKikaku					'規格
	Dim apintDaiBunrui				'大分類
	Dim apintChuBunrui				'中分類
	Dim apintShoBunrui				'小分類
	Dim apintRegistStatus			'登録状況
	Dim apintDisplayCount			'表示件数
	Dim apintDisplayPattern			'表示パターン
	Dim apintDisplayCodeType		'表示食材コード
	Dim apintOutputUnit				'出力単位
	Dim apstrKijunDate				'基準日
	'セレクトボックス要素用配列
	Dim aparrDisplayPatternTbl()	'表示パターンリスト
	Dim apintDisplayPatternCnt		'表示パターン件数
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	
	'--------------------------------------------------
	'【tmf730】変数初期化処理
	'--------------------------------------------------
	aplngKigyoCd				= 0
	apstrShiiresakiCodeFrom		= ""
	apstrShiiresakiCodeFrom		= ""
	apstrShiiresakiCodeTo		= ""
	apstrShiiresakiCode			= ""
	apintShiiresakiCodeMethod	= P_CON_SHITEI_METHOD_VALUE
	apstrShiiresakiName			= ""
	apstrLastUpdateDate			= "9999/99/99"
	apintToriatsukaiKubun		= P_CON_TORIATSUKAI_KUBUN_CURRENT
	apstrShokuzaiCodeFrom		= ""
	apstrShokuzaiCodeTo			= ""
	apstrShokuzaiCode			= ""
	apintShokuzaiCodeMethod		= P_CON_SHITEI_METHOD_VALUE
	apstrShokuzaiName			= ""
	apstrKikaku					= ""
	apintDaiBunrui				= 0
	apintChuBunrui				= 0
	apintShoBunrui				= 0
	apintRegistStatus			= P_CON_REGIST_STATUS_ALL
	apintDisplayCount			= P_CON_MAX_COUNT_DEFAULT
	apintDisplayPattern			= P_CON_DISPLAY_PATTERN_HEAD_0_LF_0
	apintDisplayCodeType		= P_CON_DISPLAY_CODE_TYPE_JISHA_CODE
	apintOutputUnit				= P_CON_OUTPUT_UNIT_KIGYO
	apstrKijunDate				= cfSetDatetime()
	
	apintDisplayPatternCnt = 4
	ReDim aparrDisplayPatternTbl(1, 3)
	aparrDisplayPatternTbl(0, 0) = P_CON_DISPLAY_PATTERN_HEAD_0_LF_0
	aparrDisplayPatternTbl(0, 1) = P_CON_DISPLAY_PATTERN_HEAD_0_LF_1
	aparrDisplayPatternTbl(0, 2) = P_CON_DISPLAY_PATTERN_HEAD_1_LF_0
	aparrDisplayPatternTbl(0, 3) = P_CON_DISPLAY_PATTERN_HEAD_1_LF_1
	aparrDisplayPatternTbl(1, 0) = "仕入先ヘッダ表示無し、改ページ条件無し"
	aparrDisplayPatternTbl(1, 1) = "仕入先ヘッダ表示無し、仕入先毎に改ページ"
	aparrDisplayPatternTbl(1, 2) = "仕入先ヘッダ表示、改ページ条件無し"
	aparrDisplayPatternTbl(1, 3) = "仕入先ヘッダ表示、仕入先毎に改ページ"
	
End Sub
%>
