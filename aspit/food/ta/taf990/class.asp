<!-- class.asp -->
<%
'************************************************************************
'*  ファイル名: class.asp
'*  機能概要　: 共通処理
'*  備考　　　:
'*  更新履歴　: Rev.13.3.25 新規作成 by 田坂
'************************************************************************
'************************************************************************
' クラス定義
'************************************************************************
'日報情報
Class NippouJouhou
    Public UriageKingaku    '売上金額
    Public Kyakusu          '客数
    Public RoudouJikan      '労働時間
End Class
Dim apObjNippouJouhou

'記入者名リスト
Class Kinyushamei
    Public ShainCode    '社員CD
    Public Simei        '氏名
End Class
Dim apObjKinyushamei()

'A_営業日報入力HF
Class A_EigyouNippouNyuryokuHF
    Public	KigyouCD		  '企業CD
    Public	TenpoCD			  '店舗CD
    Public	Uriagebi		  '売上日
    Public	KinyushaCD		  '記入者CD
    Public	Kinyushamei		  '記入者名
    Public	HaikiKingaku	  '廃棄金額
    Public	KeikakuTRjikan	  '計画TR時間
    Public	TRjikan			  'TR時間
    Public	DenkiMeter		  '電気メーター
    Public	DenkiSiyouryou	  '電気使用量
    Public	DenkiTanka		  '電気単価
    Public	DenkiKingaku	  '電気金額
    Public	GasMeter		  'ガスメーター
    Public	GasSiyouryou	  'ガス使用量
    Public	GasTanka		  'ガス単価
    Public	GasKingaku		  'ガス金額
    Public	SuidouMeter		  '水道メーター
    Public	SuidouSiyouryou	  '水道使用量
    Public	SuidouTanka		  '水道単価
    Public	SuidouKingaku	  '水道金額
    Public	TokushGyouji	  '特殊行事
    Public	QSC				  'QSC
    Public	Operation		  'オペレーション
    Public	OkyakusamanoKoe	  'お客様の声
    Public	Training		  'トレーニング
    Public	Kiduitakoto		  '気付いたこと
    Public	UserID			  'ﾕｰｻﾞID
    Public	KousinHiduke	  '更新日付
    Public	DenkiMeter_Zenkai '電気メーター_前回
    Public	GasMeter_Zenkai	  'ガスメーター_前回
    Public	SuidouMeter_Zenkai'水道メーター_前回
    Public	DenkiMeter_Max    '電気メーター_最大値
    Public	GasMeter_Max	  'ガスメーター_最大値
    Public	SuidouMeter_Max   '水道メーター_最大値
End Class
Dim apObjA_EigyouNippouNyuryokuHF

'A_営業日報入力MF
Class A_EigyouNippouNyuryokuMF
    Public	KigyouCD		'企業CD
    Public	TenpoCD			'店舗CD
    Public	Uriagebi		'売上日
    Public	ShouhinKubun	'商品区分
    Public	GyouBangou		'行番号
    Public	Shouhinmei		'商品名
    Public	ZeinukiBaika	'税抜売価
    Public	Shussu			'出数
    Public	UriageKingaku	'売上金額
    Public	Genka			'原価
    Public	UserID			'ﾕｰｻﾞID
    Public	KousinHiduke	'更新日付
End Class
Const P_CON_MEISAI_ROWS  = 10 '明細行行数
Dim apObjA_EigyouNippouNyuryokuMF_Fear()
Dim apObjA_EigyouNippouNyuryokuMF()
%>