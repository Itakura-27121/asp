<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="htmlcommon.asp"-->
<!--#INCLUDE FILE="crwcommon.asp"-->
<%
'************************************************************************
'*  ファイル名  : touroku.asp
'*  機能概要    : 登録処理
'*  備考        : 
'*  更新履歴    : 2010/06/29 Rev 10.6.29 食の安心改善対応（meisai⇒tourokuへ一部移行） by M.Iiduka
'*              : 2010/08/23 Rev 10.8.23 食の安心改善対応（食材マスタ遷移機能追加他） by M.Iiduka
'*              : Rev 22.1.13  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.6.3   No.278 食の安心情報サービス　アレルゲン項目追加対応（s-1128） by 鈴木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>
<!--#INCLUDE FILE="javascript.asp"-->
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>

<%
	Dim agstrHyojiFlg		'表示ﾌﾗｸﾞ
	Dim agstrGyosyaCD		'業者ｺｰﾄﾞ
	Dim agstrMakerCD		'ﾒｰｶｰｺｰﾄﾞ
	Dim agstrMakerPrvCD		'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
	Dim agstrCmGoodsCD		'共通商品ｺｰﾄﾞ
	Dim agstrMakerCDkbn		'ﾒｰｶｰｺｰﾄﾞ区分
	Dim agstrMakerNM			'ﾒｰｶｰ名称
	Dim agstrMakerNMKana		'ﾒｰｶｰｶﾅ名称
	Dim agstrMakerNMRyaku		'ﾒｰｶｰ略称
	Dim agstrMakerNMRyakuKana	'ﾒｰｶｰ略称ｶﾅ名称
	Dim agAspitMakerCD			'ASPITﾒｰｶｰCD
	
	Dim agintMeisaiFlg		'0:新規画面表示  1:ﾜｰｸﾃﾞｰﾀ画面表示
	Dim agstrWorkData()		'未完了ﾃﾞｰﾀ
	Dim agstrHissData()		'必須項目
	Dim agstrTitle()		'ｶﾃｺﾞﾘｰﾃﾞｰﾀ
	Dim agstrCtgryData()	'ｶﾃｺﾞﾘ別ﾃﾞｰﾀ
	Dim agstrCtgryID		'ｶﾃｺﾞﾘｰ区分
	Dim agstrWkTime			'作成日時
	Dim agstrPhase			'処理ﾌｪｰｽﾞ
	Dim agstrWkTble			'登録ﾃｰﾌﾞﾙ名
	Dim agstrInputData()	'登録中ﾃﾞｰﾀ
	Dim agstrMessage		'ﾒｯｾｰｼﾞ
	Dim agTableName(16)
	Dim agMsgFlg			'更新完了後のﾒｯｾｰｼﾞﾎﾞｯｸｽ表示ﾌﾗｸﾞ
	Dim agstrErrMstKbn(100)	'ｴﾗｰﾏｽﾀ区分
	Dim agstrErrKomoku(100)	'ｴﾗｰ項目名
	Dim agstrErrNaiyo(100)		'ｴﾗｰ内容
	Dim agstrErrPopup
	Dim agstrCategoryName
	Dim agstrCtgry0Cnt
	Dim agJishaKubun		'自社登録商品区分
	Dim agHissuKoumoku()	'必須設定項目
	Dim agHissDataCnt		'必須項目配列数
	Dim agRirekiTableName(16)	'履歴ﾃｰﾌﾞﾙ名
    Dim agstrColumunNameDetail(17)      '品質詳細テーブルの項目名
    Dim agstrColumunNameITF(96)         'ITFテーブルの項目名
    Dim agstrColumunNameUchiwake(11)    '内訳テーブルの項目名
    Dim agstrColumunNameGazou(33)       '画像テーブルの項目名
	Dim agMastCtgryId		'ﾏｽﾀ識別CD
	Dim agKosin
	Dim agSinkiFlg
	Dim agKanrenUserID		'仕入先ﾛｸﾞｲﾝ時の関連ﾕｰｻﾞID
	Dim agstrITF()			'企業で登録時のITFコード
	Dim agstrSelectITF		'企業で登録時に選択したITFコード
	Dim agblTblFlg			'ﾃｰﾌﾞﾙ判定ﾌﾗｸﾞ　0：既存ﾏｽﾀ　1：_企業ﾏｽﾀ
	Dim agintRirekiMax		'履歴保持件数
	Dim agstrITFcode        '登録されているITFコード
	
	Dim agstrTransferMakerName 'ﾏｽﾀ遷移用HIDDENﾒｰｶｰ名
	Dim agstrTransferItemName  'ﾏｽﾀ遷移用HIDDEN商品名・長
	Dim agstrTransferMakerItemKana 'ﾏｽﾀ遷移用HIDDENﾒｰｶｰ正式商品名(ｶﾅ)

	Const CON_FLG_RESIST = 1 '商品情報登録用フラグ
	Dim agstrWarnPopup
	Dim agintErrFlg          '入力チェック異常終了判定用
	agintErrFlg = 0
	agstrWarnPopup = 0

	agKosin = Request("Kosin")
	agSinkiFlg = Request("SinkiFlg")

	agTableName(0) = "M_FDB商品情報_商品基本他"
	agTableName(1) = "M_FDB商品情報_ｱﾚﾙｹﾞﾝ他"
	agTableName(2) = "M_FDB商品情報_価格他"
	agTableName(3) = "M_FDB商品情報_計算用栄養成分"
	agTableName(4) = "M_FDB商品情報_表示1"
	agTableName(5) = "M_FDB商品情報_表示2"
	agTableName(6) = "M_FDB商品情報_表示用栄養成分"
	agTableName(7) = "M_FDB商品情報_品質一般"
	agTableName(8) = "M_FDB商品情報_品質詳細"
	agTableName(9) = "M_FDB商品情報_品質詳細2"
	agTableName(10) = "M_FDBITF情報"
	agTableName(11) = "M_FDB内訳情報"
	agTableName(12) = "M_FDB画像情報"
	agTableName(13) = "M_FDBASPIT使用期間"
	agTableName(14) = "M_FDBﾒｰｶｰ登録商品_IN"
	agTableName(15) = "M_FDB公開商品設定"
	agTableName(16) = "M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用"

	agRirekiTableName(0) = "M_履歴_FDB商品情報_商品基本他"
	agRirekiTableName(1) = "M_履歴_FDB商品情報_ｱﾚﾙｹﾞﾝ他"
	agRirekiTableName(2) = "M_履歴_FDB商品情報_価格他"
	agRirekiTableName(3) = "M_履歴_FDB商品情報_計算用栄養成分"
	agRirekiTableName(4) = "M_履歴_FDB商品情報_表示1"
	agRirekiTableName(5) = "M_履歴_FDB商品情報_表示2"
	agRirekiTableName(6) = "M_履歴_FDB商品情報_表示用栄養成分"
	agRirekiTableName(7) = "M_履歴_FDB商品情報_品質一般"
	agRirekiTableName(8) = "M_履歴_FDB商品情報_品質詳細"
	agRirekiTableName(9) = "M_履歴_FDB商品情報_品質詳細2"
	agRirekiTableName(10) = "M_履歴_FDBITF情報"
	agRirekiTableName(11) = "M_履歴_FDB内訳情報"
	agRirekiTableName(12) = "M_履歴_FDB画像情報"
	agRirekiTableName(13) = "M_履歴_FDBASPIT使用期間"
	agRirekiTableName(14) = "M_履歴_FDBﾒｰｶｰ登録商品"
	agRirekiTableName(15) = "M_履歴_FDB公開商品設定"
	agRirekiTableName(16) = "M_履歴_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用"

    '品質詳細の項目名
    agstrColumunNameDetail(0) = "[企業CD]"
    agstrColumunNameDetail(1) = "[業者CD]"
    agstrColumunNameDetail(2) = "[メーカーコード]"
    agstrColumunNameDetail(3) = "[メーカープライベートコード]"
    agstrColumunNameDetail(4) = "[共通商品コード]"
    agstrColumunNameDetail(5) = "[製造者のＰＬ保険加入内容]"
    agstrColumunNameDetail(6) = "[製造工場のアレルゲンコンタミ注意喚起]"
    agstrColumunNameDetail(7) = "[販売者のＰＬ保険加入内容]"
    agstrColumunNameDetail(8) = "[品質系・栄養情報の更新日]"
    agstrColumunNameDetail(9) = "[原材料（個別）]"
    agstrColumunNameDetail(10) = "[原材料（個別）の配合比率]"
    agstrColumunNameDetail(11) = "[製造工程図]"
    agstrColumunNameDetail(12) = "[製造工程図_拡張子]"
    agstrColumunNameDetail(13) = "[自社検査室の有無]"
    agstrColumunNameDetail(14) = "[品質規格と管理基準]"
    agstrColumunNameDetail(15) = "[品質規格と管理基準_拡張子]"
    agstrColumunNameDetail(16) = "[ﾕｰｻﾞID]"
    agstrColumunNameDetail(17) = "[更新日付]"

    'ITFの項目名（履歴に保存する対象レコード判定に使用）
    agstrColumunNameITF(0) = "[企業CD]"
    agstrColumunNameITF(1) = "[業者CD]"
    agstrColumunNameITF(2) = "[ITFコード]"
    agstrColumunNameITF(3) = "[メーカーコード区分]"
    agstrColumunNameITF(4) = "[メーカーコード]"
    agstrColumunNameITF(5) = "[メーカープライベートコード]"
    agstrColumunNameITF(6) = "[共通商品コード]"
    agstrColumunNameITF(7) = "[ＳＤＰコード]"
    agstrColumunNameITF(8) = "[ＪＡＮ＋荷姿]"
    agstrColumunNameITF(9) = "[ＩＴＦコード識別区分]"
    agstrColumunNameITF(10) = "[ソースマーキングの有無]"
    agstrColumunNameITF(11) = "[酒類識別区分]"
    agstrColumunNameITF(12) = "[メーカー正式商品名（カナ）]"
    agstrColumunNameITF(13) = "[商品名・長]"
    agstrColumunNameITF(14) = "[商品カナ名・長]"
    agstrColumunNameITF(15) = "[商品名・短]"
    agstrColumunNameITF(16) = "[メーカー希望小売価格]"
    agstrColumunNameITF(17) = "[新価格]"
    agstrColumunNameITF(18) = "[希望小売価格切替日付]"
    agstrColumunNameITF(19) = "[新価格適用日]"
    agstrColumunNameITF(20) = "[空容器保証金単価]"
    agstrColumunNameITF(21) = "[空瓶保証金単価]"
    agstrColumunNameITF(22) = "[空容器保証金単価切替日]"
    agstrColumunNameITF(23) = "[請求書表示入数]"
    agstrColumunNameITF(24) = "[パック（中装）ＧＴＩＮ]"
    agstrColumunNameITF(25) = "[パック（中装）次下位層ＧＴＩＮ]"
    agstrColumunNameITF(26) = "[パック（中装）単品入数]"
    agstrColumunNameITF(27) = "[パック（中装）サイズ（縦）]"
    agstrColumunNameITF(28) = "[パック（中装）サイズ（横）]"
    agstrColumunNameITF(29) = "[パック（中装）サイズ（高さ）]"
    agstrColumunNameITF(30) = "[パック（中装）包装区分]"
    agstrColumunNameITF(31) = "[パック（中装）重量]"
    agstrColumunNameITF(32) = "[パック（中装）容積]"
    agstrColumunNameITF(33) = "[パック（中装）プライベートコード]"
    agstrColumunNameITF(34) = "[パック（中装）共通商品コード]"
    agstrColumunNameITF(35) = "[パック（中装）旧ＧＴＩＮ]"
    agstrColumunNameITF(36) = "[パック（中装）旧共通商品コード]"
    agstrColumunNameITF(37) = "[パック（中装）メーカー出荷単位]"
    agstrColumunNameITF(38) = "[パック（中装）印字フラグ]"
    agstrColumunNameITF(39) = "[ケース（外装）ＧＴＩＮ]"
    agstrColumunNameITF(40) = "[ケース（外装）次下位層ＧＴＩＮ]"
    agstrColumunNameITF(41) = "[ケース（外装）単品入数]"
    agstrColumunNameITF(42) = "[ケース（外装）サイズ（縦）]"
    agstrColumunNameITF(43) = "[ケース（外装）サイズ（横）]"
    agstrColumunNameITF(44) = "[ケース（外装）サイズ（高さ）]"
    agstrColumunNameITF(45) = "[ケース（外装）重量]"
    agstrColumunNameITF(46) = "[ケース（外装）容積]"
    agstrColumunNameITF(47) = "[ケース（外装）プライベートコード]"
    agstrColumunNameITF(48) = "[ケース（外装）共通商品コード]"
    agstrColumunNameITF(49) = "[ケース（外装）旧ＧＴＩＮ]"
    agstrColumunNameITF(50) = "[ケース（外装）旧共通商品コード]"
    agstrColumunNameITF(51) = "[ケース（外装）メーカー出荷単位]"
    agstrColumunNameITF(52) = "[ケース（外装）印字フラグ]"
    agstrColumunNameITF(53) = "[梱（バンド掛・半裁品）ＧＴＩＮ]"
    agstrColumunNameITF(54) = "[梱（バンド掛・半裁品）次下位層ＧＴＩＮ]"
    agstrColumunNameITF(55) = "[梱（バンド掛・半裁品）単品入数]"
    agstrColumunNameITF(56) = "[梱（バンド掛・半裁品）サイズ（縦）]"
    agstrColumunNameITF(57) = "[梱（バンド掛・半裁品）サイズ（横）]"
    agstrColumunNameITF(58) = "[梱（バンド掛・半裁品）サイズ（高さ）]"
    agstrColumunNameITF(59) = "[梱（バンド掛・半裁品）重量]"
    agstrColumunNameITF(60) = "[梱（バンド掛・半裁品）容積]"
    agstrColumunNameITF(61) = "[梱（バンド掛・半裁品）プライベートコード]"
    agstrColumunNameITF(62) = "[梱（バンド掛・半裁品）共通商品コード]"
    agstrColumunNameITF(63) = "[梱（バンド掛・半裁品）旧ＧＴＩＮ]"
    agstrColumunNameITF(64) = "[梱（バンド掛・半裁品）旧共通商品コード]"
    agstrColumunNameITF(65) = "[梱（バンド掛・半裁品）メーカー出荷単位]"
    agstrColumunNameITF(66) = "[梱（バンド掛・半裁品）印字フラグ]"
    agstrColumunNameITF(67) = "[バンド掛・半裁品区分]"
    agstrColumunNameITF(68) = "[パレットＧＴＩＮ]"
    agstrColumunNameITF(69) = "[パレット次下位層ＧＴＩＮ]"
    agstrColumunNameITF(70) = "[パレット単品入数]"
    agstrColumunNameITF(71) = "[パレットサイズ（縦）]"
    agstrColumunNameITF(72) = "[パレットサイズ（横）]"
    agstrColumunNameITF(73) = "[パレットサイズ（高さ）]"
    agstrColumunNameITF(74) = "[パレット重量]"
    agstrColumunNameITF(75) = "[パレット容積]"
    agstrColumunNameITF(76) = "[パレットプライベートコード]"
    agstrColumunNameITF(77) = "[パレット旧ＧＴＩＮ]"
    agstrColumunNameITF(78) = "[使用パレットサイズ－縦]"
    agstrColumunNameITF(79) = "[使用パレットサイズ－横]"
    agstrColumunNameITF(80) = "[使用パレット種類]"
    agstrColumunNameITF(81) = "[パレット段数]"
    agstrColumunNameITF(82) = "[ハイ組み]"
    agstrColumunNameITF(83) = "[メーカーパレット才数]"
    agstrColumunNameITF(84) = "[パレット当たり積載数量]"
    agstrColumunNameITF(85) = "[パレットメーカー出荷単位]"
    agstrColumunNameITF(86) = "[パレット印字フラグ]"
    agstrColumunNameITF(87) = "[新規登録日付]"
    agstrColumunNameITF(88) = "[最新変更日付]"
    agstrColumunNameITF(89) = "[削除日付]"
    agstrColumunNameITF(90) = "[情報公開可能年月日]"
    agstrColumunNameITF(91) = "[単品（個装）プライベートコード]"
    agstrColumunNameITF(92) = "[単品（個装）共通商品コード]"
    agstrColumunNameITF(93) = "[レコード連番]"
    agstrColumunNameITF(94) = "[登録・更新・削除区分]"
    agstrColumunNameITF(95) = "[ﾕｰｻﾞID]"
    agstrColumunNameITF(96) = "[更新日付]"

    '内訳の項目名（履歴に保存する対象レコード判定に使用）
    agstrColumunNameUchiwake(0) = "[企業CD]"
    agstrColumunNameUchiwake(1) = "[業者CD]"
    agstrColumunNameUchiwake(2) = "[メーカーコード区分]"
    agstrColumunNameUchiwake(3) = "[メーカーコード]"
    agstrColumunNameUchiwake(4) = "[メーカープライベートコード]"
    agstrColumunNameUchiwake(5) = "[共通商品コード]"
    agstrColumunNameUchiwake(6) = "[内訳商品のメーカープライベートコード]"
    agstrColumunNameUchiwake(7) = "[内訳商品の共通商品コード]"
    agstrColumunNameUchiwake(8) = "[個入数]"
    agstrColumunNameUchiwake(9) = "[登録・更新・削除区分]"
    agstrColumunNameUchiwake(10) = "[ﾕｰｻﾞID]"
    agstrColumunNameUchiwake(11) = "[更新日付]"

    '画像の項目名（履歴へINSERT時の対象項目および履歴に保存する対象レコード判定に使用）
    agstrColumunNameGazou(0) = "[企業CD]"
    agstrColumunNameGazou(1) = "[業者CD]"
    agstrColumunNameGazou(2) = "[メーカーコード区分]"
    agstrColumunNameGazou(3) = "[メーカーコード]"
    agstrColumunNameGazou(4) = "[メーカープライベートコード]"
    agstrColumunNameGazou(5) = "[共通商品コード]"
    agstrColumunNameGazou(6) = "[画像区分]"
    agstrColumunNameGazou(7) = "[棚割サイズ＜幅＞]"
    agstrColumunNameGazou(8) = "[棚割サイズ＜高さ＞]"
    agstrColumunNameGazou(9) = "[棚割サイズ＜奥行＞]"
    agstrColumunNameGazou(10) = "[フック穴位置X]"
    agstrColumunNameGazou(11) = "[フック穴位置Y]"
    agstrColumunNameGazou(12) = "[フック穴サイズ]"
    agstrColumunNameGazou(13) = "[フック穴サイズ単位]"
    agstrColumunNameGazou(14) = "[圧縮率＜幅＞]"
    agstrColumunNameGazou(15) = "[圧縮率＜高さ＞]"
    agstrColumunNameGazou(16) = "[圧縮率＜奥行＞]"
    agstrColumunNameGazou(17) = "[上商品重なりサイズ]"
    agstrColumunNameGazou(18) = "[下商品重なりサイズ]"
    agstrColumunNameGazou(19) = "[重なり形式]"
    agstrColumunNameGazou(20) = "[重なり＜幅＞]"
    agstrColumunNameGazou(21) = "[重なり＜高さ＞]"
    agstrColumunNameGazou(22) = "[重なり＜奥行＞]"
    agstrColumunNameGazou(23) = "[重なり単位]"
    agstrColumunNameGazou(24) = "[商品説明]"
    agstrColumunNameGazou(25) = "[商品画像取込URL]"
    agstrColumunNameGazou(26) = "[高精細画像情報]"
    agstrColumunNameGazou(27) = "[画像使用上の注意]"
    agstrColumunNameGazou(28) = "[画像登録更新日]"
    agstrColumunNameGazou(29) = "[画像ファイル]"
    agstrColumunNameGazou(30) = "[拡張子]"
    agstrColumunNameGazou(31) = "[登録・更新・削除区分]"
    agstrColumunNameGazou(32) = "[ﾕｰｻﾞID]"
    agstrColumunNameGazou(33) = "[更新日付]"

	Redim agHissuKoumoku(-1)
	
	if cstr(SESSION("wk_ComType")) = CON_MAKERKBN then
		agstrGyosyaCD = 0
		agAspitMakerCD = SESSION("wk_ComCd")
	else
		agstrGyosyaCD = SESSION("wk_ComCd")
		agAspitMakerCD = 0
	end if
	
	if Request("hyojiFlg")="0" or isnull(Request("hyojiFlg")) or agSinkiFlg="1" then
		agstrHyojiFlg = 0		'表示ﾌﾗｸﾞ
		agstrMakerCDKbn = Request("wkMakerCdKbn")		'ﾒｰｶｰｺｰﾄﾞ区分		
		agstrMakerCD = Request("wkMakerCd")				'ﾒｰｶｰｺｰﾄﾞ
		agstrMakerPrvCD	=Request("wkMakerPrvCd")		'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
		agstrCmGoodsCD = Request("wkCmGoodsCd")			'共通商品ｺｰﾄﾞ
	else
		agstrHyojiFlg = Request("hyojiFlg")		'表示ﾌﾗｸﾞ
		agstrGyosyaCD = Request("gyosyaCd")		'業者ｺｰﾄﾞ
		agstrMakerCD = Request("makerCd")		'ﾒｰｶｰｺｰﾄﾞ
		agstrMakerPrvCD	=Request("makerPrvCd")	'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
		agstrCmGoodsCD = Request("cmGoodsCd")	'共通商品ｺｰﾄﾞ
	end if
	
	if agstrMakerCD="" or agstrMakerPrvCD="" or agstrCmGoodsCD="" then
		agstrHyojiFlg = 0	
	end if
	
	'ﾏｽﾀ識別CD
	if Request("hidMastCtgryId")<>"" then
		agMastCtgryId = Request("hidMastCtgryId")
	else
		agMastCtgryId = Request("SelectID")
	end if
		
	'選択ｶﾃｺﾞﾘｰCD
	if Request("hidCtgryId")="" then
		agstrCtgryID = 0
	else
		agstrCtgryID = cint(Request("hidCtgryId"))
	end if
	
	'作成日時
	if Request("hidWkTime")="" then
		agstrWkTime=Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	else
		agstrWkTime=Request("hidWkTime")
	end if
	
	'登録先ﾃｰﾌﾞﾙ名
	if Request("hidWkTbl")="" then
		agstrWkTble = "M_FDB商品情報_商品基本他"
	else
		agstrWkTble = Request("hidWkTbl")
	end if
	
	if Request("hyojiFlg") <> "2" then
		agstrWkTble = "W" & agstrWkTble
	end if
	
	'メッセージの初期化
	agstrMessage = ""
	
	agMsgFlg = 0
	agstrErrPopup = 0
	agstrCategoryName=""
		
	call Main()

	'データベース切断
	call cfCloseDatabase

%>

<%	
'■■■Main■■■■■■■■■■■■■■■■■■■
sub Main()

Dim xIdx

	'セッションチェック
	if not cfSessionChk then exit sub
	
	if cfConnectDatabase = false then	'DB接続
		call asDisplayMsg(99)
		exit sub
	end if

	agintMeisaiFlg = 0
	
	'【メーカーログイン】メーカー情報取得
	if cstr(SESSION("wk_ComType")) = CON_MAKERKBN then
		if Not(asGetMakerCode()) then exit sub
	end if
	
	'【仕入先ログイン】関連ﾕｰｻﾞIDの存在ﾁｪｯｸ
	if cstr(SESSION("wk_ComType")) = CON_SIIRE then
		if Not(asGetKanrenUserId()) then exit sub
	end if
	
	'【メーカーログイン】関連ユーザ有り
	if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or agKanrenUserID<>"" then
		agstrGyosyaCD = 0
	end if
	
	'必須項目の取得（各企業で設定したもの）
	if Not(asSetHissuKoumoku()) then exit sub
	
	'自社登録商品の判定
	'"FMF025"⇒[照会からの遷移]企業登録かつ本部ログイン時 or [企業食材からの遷移]
	if SESSION("PROCID") = "FMF025" then
		agJishaKubun = 1
		agblTblFlg = 1
		agstrGyosyaCD = SESSION("Wk_ComCD")
	elseif Request("JisyaSyohin")="1" then
		agJishaKubun = 1
		agblTblFlg= 1
		agstrGyosyaCD = SESSION("Wk_ComCD")
	else 
		agJishaKubun = 0
		If IsEmpty(agstrGyosyaCD) then
			agblTblFlg = 0
		else
			call asGetKigyoMaster() '[M_FDB商品情報_商品基本他_企業]の取得
		end if
	end if 
	
	'企業での商品登録時のIFTｺｰﾄﾞ選択値
	if Request("hidITFSelect")<>"" then
		agstrSelectITF = Request("hidITFSelect")
	end if
		
	'更新ﾓｰﾄﾞの場合、ﾒｰｶｰｺｰﾄﾞ区分を取得
	if Request("hyojiFlg") = "1" then
		call afGetMakerCdKbn()
	end if
	
	'明細ヘッダ項目数を取得
	if Request("hidMastCtgryId")="" then	
		if Not(afGetHeadColumnCount(Request("selectID"))) then
			exit sub
		end if
	else	
		if Not(afGetHeadColumnCount(Request("hidMastCtgryId"))) then
			exit sub
		end if
	end if
	
	select case Request("hidHyojiFlg")
	case "execute"	    '◆登録実行
	
		'ｷｰ項目の重複ﾁｪｯｸ
		select case afRepeatChk()
		case 0	'重複ﾃﾞｰﾀ無し
			if Not(afUpdate(agstrCtgryID)) then
				exit sub
			end if
		case 1	'重複ﾃﾞｰﾀ有り
			agstrCtgryID = 0
			agMastCtgryId=0
			if Not(afUpdate(agstrCtgryID)) then
				exit sub
			end if
			'ﾜｰｸからﾃﾞｰﾀ取得
			if Not(afGetWKDataNow()) then
				exit sub
			end if	
			call asEditHTML
			%>
			<script language="JavaScript">
			<!--
				parent.fraList.document.frmList.hidSelectID.value = 0;
				parent.fraList.document.frmList.submit();
			//-->
			</script>
			<%
			exit sub
		case 99	'ｴﾗｰ
			exit sub
		end select

		'DB入力ﾁｪｯｸを行う
		if (afDBInputChk()) then
			'------入力チェックOK----------------------------------
			if agblTblFlg=1 then
				if afGetWK_ITF() then
					if CStr(Request("GSyokuzaiCd")) <> "" then
						call asKanrenITFSentakuHTML
						exit sub
					end if
				end if
			end if

 			if cstr(SESSION("wk_ComType")) <> CON_MAKERKBN and agKanrenUserID="" then
				'ﾜｰｸからﾏｽﾀﾃｰﾌﾞﾙへの登録
				if Not(afInsUpdWorkTtoMasterT()) then
					call asDisplayMsg(11)
					exit sub
				end if
				agMsgFlg = 1
				agstrHyojiFlg = 0
				call asDisplayMsg(10)
				exit sub
			else
				call asGyosyaSentakuHTML	'業者使用設定画面表示
				exit sub
			end if
		else
			'------入力チェック異常終了時---------------------------
			if agintErrFlg = 1 then
				exit sub
			end if		
			
			if Not(afGetWKDataNow()) then
				exit sub
			end if

			if agMastCtgryId<>3 then
				call asEditHTML
			else	'画像の場合
				call asGazoEditHTML
			end if
			exit sub
		end if
	
	case "execute2"	'◆登録実行(ITF選択or公開設定から登録した場合)
		'"FMF025"⇒[照会からの遷移]企業登録かつ本部ログイン時 or [企業食材からの遷移]登録or更新ﾓｰﾄﾞ
		if SESSION("PROCID") <> "FMF025" then
			'ﾒｰｶｰ登録商品情報をﾜｰｸﾃｰﾌﾞﾙへ更新
			if Not(afUpdateMaker()) then
				exit sub
			end if
		end if
		'ﾜｰｸからﾏｽﾀﾃｰﾌﾞﾙへの登録
		if Not(afInsUpdWorkTtoMasterT()) then
			call asDisplayMsg(11)
			exit sub
		end if
		agMsgFlg = 1
		agstrHyojiFlg = 0
		call asDisplayMsg(10)
		exit sub
	case "koukaiEtsuran"
		call asGyosyaSentakuHTML	'業者使用設定画面表示
	end select
	
end Sub
%>

<% 
function afDBInputChk()
'************************************************************************
'*  関数名　　: afDBInputChk() 
'*  版数　　　: 001
'*  機能概要　: DB入力チェック
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/11/20 Rev 8.11.20 新規作成  by 土井
'************************************************************************
'ASP側での入力チェック -> DLLでの入力チェックに変更
'入力チェックをDLL呼び出しにより行うよう、変更
	Dim objDLL
	Dim Buffer
	Dim xSql
	Dim xTemp
	Dim xResult
	Dim xData()

	'DLLの呼出し -> 入力チェック、ｴﾗｰﾃｰﾌﾞﾙInsert
	Set objDLL = Server.CreateObject(CON_DATACHK_COM & ".fdb")
	Buffer = objDLL.afDBInputChk(Session.SessionID, agstrWkTime, agstrGyosyaCd, agstrMakerCD,agstrMakerPrvCD,agstrCmGoodsCD, _
								 SESSION("LogonID"), SESSION("Wk_ComCD"), _
								 SESSION("WK_ComType"),agblTblFlg,CON_FLG_RESIST,CInt(ASPIT_TYPE))
	'戻り値で判定
	if not Buffer then
		agintErrFlg = 1
		call csOutputLogTxt(err.number, "afDBInputChk(touroku.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	end if
	
	Response.Buffer = TRUE

	'ｴﾗｰﾃｰﾌﾞﾙに登録された件数をカウントする
	xSql = "SELECT COUNT(*) FROM WM_FDB商品情報登録ｴﾗｰ "
	xSql = xSql & "WHERE "
	xSql = xSql & "SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND "
	xSql = xSql & "作成日時 = '" & agstrWkTime & "'"
	xSql = xSql & " AND "
	xSql = xSql & "警告ﾌﾗｸﾞ=0"
	
	'SQL実行
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
		case SQL_NG			'異常終了
			agintErrFlg = 1
			call csOutputLogTxt(err.number, "afDBInputChk(touroku.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			exit function
		case SQL_SUCCESS
			agstrErrPopup = xData(0,0)
		case SQL_DATA_NONE
			agstrErrPopup = 0
	end select
		
	'警告ﾒｯｾｰｼﾞ件数をｶｳﾝﾄ
	xSql = "SELECT COUNT(*) FROM WM_FDB商品情報登録ｴﾗｰ "
	xSql = xSql & "WHERE "
	xSql = xSql & "SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND "
	xSql = xSql & "作成日時 = '" & agstrWkTime & "'"
	xSql = xSql & " AND "
	xSql = xSql & "警告ﾌﾗｸﾞ=1"
	
	'SQL実行
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
		case SQL_NG			'異常終了
			agintErrFlg = 1
			call csOutputLogTxt(err.number, "afDBInputChk(touroku.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			exit function
		case SQL_SUCCESS
			agstrWarnPopup = xData(0,0)
		case SQL_DATA_NONE
			agstrWarnPopup = 0
	end select	
		
	if agstrErrPopup = 0 then
		afDBInputChk = true
	end if
	
end function
%>

<%
Sub asGyosyaSentakuHTML()
'************************************************************************
'*  関数名      : asGyosyaSentakuHTML() 
'*  機能概要    : 業者使用設定画面表示
'*  引数        : なし
'*  備考        :
'*  更新履歴    : 2009/04/09 Rev 9.4.9 新規作成  by 土井
'*              : 2010/06/29 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'*              : Rev 22.1.13  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim xIdx		'ｶｳﾝﾀ
Dim xIdx2		'ｶｳﾝﾀ
Dim xSql
Dim xMakerGyosya()
Dim xMakerGyosyaCnt
Dim xMakerItem()
Dim xMakerItemCnt
Dim xCnt
Dim xChecked
Dim xDisabled

Dim xLoginChecked
Dim xLoginDisabled

Dim xOpenItem()
Dim xOpenItemCnt
Dim xGyoushaFlg

	'ﾒｰｶｰ関連仕入先
	xSql = ""
	xSql = xSql & "SELECT 0 AS ｺｰﾄﾞ, '全企業',0 AS 業者ﾌﾗｸﾞ,9 AS ﾛｸﾞｲﾝﾕｰｻﾞﾌﾗｸﾞ FROM M_ﾒｰｶｰ仕入先 "
	if cstr(SESSION("wk_ComType")) = CON_SIIRE then
		xSql = xSql & "UNION "
		xSql = xSql & "SELECT M_企業選択.企業CD AS ｺｰﾄﾞ, M_企業.企業略称,0 AS 業者ﾌﾗｸﾞ,9 AS ﾛｸﾞｲﾝﾕｰｻﾞﾌﾗｸﾞ FROM M_企業選択 "
		xSql = xSql & "INNER JOIN M_企業 ON M_企業選択.企業CD = M_企業.企業CD "
		xSql = xSql & "WHERE M_企業選択.仕入先CD = " & SESSION("wk_ComCd") & " "
	end if
	xSql = xSql & "UNION "
	xSql = xSql & "SELECT 0 AS ｺｰﾄﾞ, '全業者',1 AS 業者ﾌﾗｸﾞ,9 AS ﾛｸﾞｲﾝﾕｰｻﾞﾌﾗｸﾞ FROM M_ﾒｰｶｰ仕入先 "
	xSql = xSql & "UNION "
	xSql = xSql & "SELECT 仕入先CD AS ｺｰﾄﾞ,仕入先名称,1 AS 業者ﾌﾗｸﾞ,9 AS ﾛｸﾞｲﾝﾕｰｻﾞﾌﾗｸﾞ "
	xSql = xSql & "FROM M_仕入先 WHERE FDB使用区分 = 1 "
	if cstr(SESSION("wk_ComType")) = CON_SIIRE then
		xSql = xSql & "AND 仕入先CD<>" & SESSION("wk_ComCd")
		'自分自身（業者）
		xSql = xSql & "UNION "
		xSql = xSql & "SELECT 仕入先CD AS ｺｰﾄﾞ,仕入先名称,1 AS 業者ﾌﾗｸﾞ,1 AS ﾛｸﾞｲﾝﾕｰｻﾞﾌﾗｸﾞ "
		xSql = xSql & "FROM M_仕入先 WHERE 仕入先CD = " & SESSION("wk_ComCd")
	end if
	xSql = xSql & "ORDER BY 業者ﾌﾗｸﾞ,ﾛｸﾞｲﾝﾕｰｻﾞﾌﾗｸﾞ,ｺｰﾄﾞ "
	
	select case cfMkArraySearchData(xSql,xMakerGyosyaCnt,xMakerGyosya,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "asGyosyaSentakuHTML(touroku.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
	end select
	
	'ﾒｰｶｰ登録商品情報
	xSql = "SELECT 指定業者CD FROM "
	if Request("hyojiFlg") <> "2" then
		xSql = xSql & "WM_FDBﾒｰｶｰ登録商品_IN "
		xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "' AND 作成日時='" & agstrWkTime & "'"
	else
		xSql = xSql & "M_FDBﾒｰｶｰ登録商品_IN "
		if agKanrenUserID<>"" then
			xSql = xSql & " WHERE ASPITﾒｰｶｰCD = "
			xSql = xSql & " ( SELECT 企業CD FROM M_ユーザ"
			xSql = xSql & " WHERE ﾕｰｻﾞID = '" & agKanrenUserID & "'"
			xSql = xSql & " AND 利用者区分 = " & CON_MAKERKBN & ")" & " AND メーカーコード='" & agstrMakerCD & "' "
		else
			xSql = xSql & "WHERE ASPITﾒｰｶｰCD=" & agAspitMakerCD & " AND メーカーコード='" & agstrMakerCD & "' "
		end if
		xSql = xSql & "AND メーカープライベートコード='" & agstrMakerPrvCD & "' AND 共通商品コード='" & agstrCmGoodsCD & "'"
	end if
	select case cfMkArraySearchData(xSql,xMakerItemCnt,xMakerItem,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "asGyosyaSentakuHTML(touroku.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")	
	end select
	
	'ﾒｰｶｰ公開商品の登録有無をチェック(画面にﾁｪｯｸをつけるか否か)
	xSql = "SELECT 企業CD FROM "
	if Request("hyojiFlg") <> "2" then
		xSql = xSql & "WM_FDB公開商品設定 "
		xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "' AND 作成日時='" & agstrWkTime & "' "
	else
		xSql = xSql & "M_FDB公開商品設定 "
		if cstr(SESSION("wk_ComType")) = CON_MAKERKBN then
			xSql = xSql & " WHERE 業者CD=0 AND 企業CD=0 " 'メーカーのときは企業全体設定のみ取得
		else
			xSql = xSql & " WHERE 業者CD=0 " '業者のときは企業設定を全部取得
		end if
	end if
	xSql = xSql & "AND メーカーコード='" & agstrMakerCD & "' "
	xSql = xSql & "AND メーカープライベートコード='" & agstrMakerPrvCD & "' AND 共通商品コード='" & agstrCmGoodsCD & "'"
	
	'SQL実行
	select case cfMkArraySearchData(xSql,xOpenItemCnt,xOpenItem,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "asGyosyaSentakuHTML(touroku.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
	end select
	
	'選択解除ボタン制御
	if Request("hyojiFlg") = "2" then
		xDisabled = " disabled "
	else
		xDisabled = ""
	end if
%>
<script language="JavaScript">
<!--

//全行チェック
function afChecked(apFlg,pCnt)
{
	var apIdx = 0;
	while (apIdx <= pCnt-1){
		document.frmMeisai.elements["chkSentaku" + apIdx].checked = apFlg;
		document.frmMeisai.elements["chkSentaku" + apIdx].onclick();
		apIdx++;
	}

	return true;
}

//-->
</script>

<body onload="afModoruRecimgDisabled();afShinkiimg2(<%=Request("hyojiFlg")%>,'<%=agKanrenUserID%>');" onunload="asUnload();">
<form name="frmMeisai" action="touroku.asp" method="post" target="fraMeisai">

<% if Request("hidHyojiFlg") = "koukaiEtsuran" then %>
	<div style="position:absolute; width:600px;top:95px;left:85px">
<% else%>
	<div style="position:absolute; width:600px;top:20px;left:85px">
	<% if Request("hyojiFlg") <> "2" then %>
		<table width="500px" align="center" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<td width="50%" height="30px" align="right" valign="top">
				<input type="button" value="更新" id="btnKosin" name="btnKosin" style="width:110px;height:23px;background-color:darkorange;color:white;" onclick="asExecute2(<%=Request("hyojiFlg")%>);">
			</td>
			<td width="50%" height="30px" align="right" valign="top">
				<input type="reset" value="入力リセット" id="btnClear" name="btnClear" style="width:110px;height:23px;background-color:darkorange;color:white;">
			</td>
		</tr>
	</table>
	<hr style="width:500px;" align="center">
<% end if %>
<!-- 商品登録画面に戻る -->
<table width="500px" align="center" border="0" cellspacing="0" cellpadding="0"><tr>
<td width="100%" height="30px" align="right" valign="top">
<input type="button" value="商品情報の修正へ戻る" id="btnPrev" name="btnPrev" onclick="asEditBtnClk();" style="width:160px;height:23px;background-color:tomato;color:white;font-size:10pt;">
</td></tr>
</table>

<% end if%>
<% if xCnt = 1 then %>
<br><br>
<table width="500px" align="center" border="0" cellspacing="0" cellpadding="0">
<tr><td>
<font color="red"><strong>関連付けられている業者が存在しません。ASPITに連絡してください。</strong></font>
</td></tr>
</table>
<% else %>
<table width="500px" style="top:70px" align="left" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
	<tr>
		<td class="tdHead" width="360px"><font class="font01">&nbsp;公開設定</font></td>	
		<td class="tdHead" width="70px"><input type="button" name="btnAll" value=" 全選択 " <%=xDisabled%> onclick="afChecked(true,<%=xMakerGyosyaCnt%>);"></td>
		<td class="tdHead" width="70px"><input type="button" name="btnKaijo" value="選択解除" <%=xDisabled%> onclick="afChecked(false,<%=xMakerGyosyaCnt%>);"></td>
	</tr>
</table>
</div>

<div style="overflow-y:auto; position:absolute; width:517px;top:125px;height:calc(100% - 230px);left:85px">
<table width="500px" align="left" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
<% xGyoushaFlg = "0"
	for xIdx = 0 to xMakerGyosyaCnt - 1 %>
	<% xChecked = "" 
		'業者選択データ
		if CStr(xMakerGyosya(2,xIdx)) = "1" then 
			for xIdx2 = 0 to xMakerItemCnt - 1
				if clng(xMakerGyosya(0,xIdx)) = clng(xMakerItem(0,xIdx2)) then				
					xChecked = "checked"
					exit for
				end if
			next
		'企業選択データ
		else
			for xIdx2 = 0 to xOpenItemCnt - 1
				if clng(xMakerGyosya(0,xIdx)) = clng(xOpenItem(0,xIdx2)) then				
					xChecked = "checked"
					exit for
				end if
			next
		end if
		
		'ﾛｸﾞｲﾝﾕｰｻﾞならﾁｪｯｸしてかつ使用不可
		if xMakerGyosya(3,xIdx) = "1" then
			xLoginChecked = " checked"
			xLoginDisabled = " disabled"
		else
			xLoginChecked = ""
			xLoginDisabled = ""
		end if
	%>
	<%if xIdx = 0 then%>
		<tr>
			<td class="tdSub" width="360px" colspan=2><font class="font01">&nbsp;企業選択</font></td>	
		</tr>
	<%else%>
		<%if CStr(xMakerGyosya(2,xIdx)) = "1" and xGyoushaFlg = 0 then '企業⇒業者になったとき%>
		<tr>
			<td class="tdSub" width="360px" colspan=2><font class="font01">&nbsp;業者選択</font></td>	
		</tr>
		<%end if%>
	<%end if%>
	<tr>
	<td class="tdData" width="20px">
	<input type="checkbox" name="chkSentaku<%=xIdx%>" value="<%=xMakerGyosya(0,xIdx)%>" <%=xChecked%> <%=xDisabled%>  <%=xLoginChecked%> <%=xLoginDisabled%> 
		   onclick="if (this.checked) {frmMeisai.hidGSentaku[<%=xIdx%>].value='<%=xMakerGyosya(0,xIdx)%>'} else {frmMeisai.hidGSentaku[<%=xIdx%>].value=''}
					if (this.checked) {frmMeisai.hidGSentakuNm[<%=xIdx%>].value='<%=xMakerGyosya(1,xIdx)%>'} else {frmMeisai.hidGSentakuNm[<%=xIdx%>].value=''}">
	
	</td>
	<td class="tdData">&nbsp;<%=xMakerGyosya(1,xIdx)%></td>
	<% if xChecked <>"" or xMakerGyosya(3,xIdx) = "1" then %>
		<input type="hidden" name="chkSentakuFlg" value="<%=xMakerGyosya(0,xIdx)%>">
		<input type="hidden" name="hidGSentaku" value="<%=xMakerGyosya(0,xIdx)%>">
		<input type="hidden" name="hidGSentakuNm" value="<%=xMakerGyosya(1,xIdx)%>">
	<% else %>
		<input type="hidden" name="chkSentakuFlg" value>	
		<input type="hidden" name="hidGSentaku">
		<input type="hidden" name="hidGSentakuNm">
	<% end if %>
	<input type="hidden" name="hidGyoushaFlg" value="<%=xMakerGyosya(2,xIdx)%>">
	</tr>
	
<% xGyoushaFlg = xMakerGyosya(2,xIdx)
next %>
</table>
</div>
<br>
<div style="width:600px;bottom:0px;left:50px; position:absolute;">
<table width="520px" align="center" border="0" cellspacing="1" cellpadding="1">
	<tr><td>
	<font color="red"><strong>
	”全企業”を選択すると、『食の安心情報サービス』に加入している全ての外食企業様、<br>
	”全業者”を選択すると、『食の安心情報サービス』に加入している全ての卸企業様に<br>
	商品情報を公開できます。
	<br><br>
	ＰＢ商品、留め型商品など、特定の相手先以外に情報を公開したくない商品は、<br>
	”全企業”にチェックを付けず情報公開する卸企業様だけにチェックを付けてください。
	</strong></font>
	</tr></td>
</table>
</div>

<% end if %>

	<input type="hidden" name="hidCtgryId" value="<%=Request("hidCtgryId")%>">
	<input type="hidden" name="hidCtgryData" value="<%=agstrMakerCDKbn%>,<%=agstrMakerCD%>,<%=agstrMakerPrvCD%>,<%=agstrCmGoodsCD%>">
	<input type="hidden" name="hidWkTbl" value="M_FDBﾒｰｶｰ登録商品_IN">
	<input type="hidden" name="hidBtnClick">
	<input type="hidden" name="hidRecCnt" value="0">
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidHyojiFlg" value="<%=Request("hidHyojiFlg")%>">
	<input type="hidden" name="hidWkTime" value="<%=agstrWkTime%>">
	<input type="hidden" name="hidSelectID" value="<%=Request("selectID")%>">
	<input type="hidden" name="hidLinkNo" value>
	<input type="hidden" name="hidWork" value>
	<input type="hidden" name="hidMastCtgryId" value="<%=agMastCtgryID%>">
	<input type="hidden" name="gyosyaCd" value="<%=Request("gyosyaCd")%>">
	<input type="hidden" name="makerCd" value="<%=Request("makerCd")%>">
	<input type="hidden" name="makerPrvCd" value="<%=Request("makerPrvCd")%>">
	<input type="hidden" name="cmGoodsCd" value="<%=Request("cmGoodsCd")%>">
	<input type="hidden" name="wkMakerCdKbn" value="<%=agstrMakerCDKbn%>">
	<input type="hidden" name="wkMakerCd" value="<%=Request("wkMakerCd")%>">
	<input type="hidden" name="wkMakerPrvCd" value="<%=Request("wkMakerPrvCd")%>">
	<input type="hidden" name="wkCmGoodsCd" value="<%=Request("wkCmGoodsCd")%>">
	<input type="hidden" name="hyojiFlg" value="<%=agstrHyojiFlg%>">
	<input type="hidden" name="Kosin" value="<%=agKosin%>">
	<input type="hidden" name="GCd" value="<%=Request("GCd")%>">
	<input type="hidden" name="GSyokuzaiCd" value="<%=Request("GSyokuzaiCd")%>">
	<input type="hidden" name="JisyaSyohin" value="<%=agJishaKubun%>">
	<input type="hidden" name="hidflgSecretHin" value="<%=Request("hidflgSecretHin")%>">
	<input type="hidden" name="hidflgSecretKak" value="<%=Request("hidflgSecretKak")%>">
	<input type="hidden" name="hidTransferFlg" value=<%=Request("hidTransferFlg")%>>
	<input type="hidden" name="hidFdbFlg" value=<%=Request("hidFdbFlg")%>>
	<input type="hidden" name="hidTransferMakerName" value=<%=Request("hidTransferMakerName")%>>
	<input type="hidden" name="hidTransferItemName" value=<%=Request("hidTransferItemName")%>>
	<input type="hidden" name="hidTransferMakerItemKana" value=<%=Request("hidTransferMakerItemKana")%>>
	<% for xIdx = 0 to 6 %>
		<input type="hidden" name="hidSentaku">
	<% next %>
	<input type="hidden" name="hidTmpReadFlg" value="<%=Request("hidTmpReadFlg")%>">
	
	<%'複写時、複写元ﾜｰｸｷｰ情報%>
	<input type="hidden" name="hidOldWkTime" value="<%=agstrWkTime%>">
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asKanrenITFSentakuHTML()
'************************************************************************
'*  関数名　　: asKanrenITFSentakuHTML() 
'*  版数　　　: 001
'*  機能概要　: 関連付けITF選択画面表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/04 Rev 9.11.4 新規作成  by 橋本
'************************************************************************
Dim xIdx		'ｶｳﾝﾀ
Dim xIdx2		'ｶｳﾝﾀ
Dim xSql
Dim xTemp
Dim xData()
Dim xMakerItem()
Dim xCnt
Dim xCnt2
Dim xChecked
Dim xChecked2
Dim xChecked3
Dim xDisabled
Dim xSelect


%>

<body onload="afModoruRecimgDisabled();afShinkiimg2(<%=Request("hyojiFlg")%>,'<%=agKanrenUserID%>');" onunload="asUnload();parent.fraTitle.asUnload();">
<form name="frmMeisai" action="touroku.asp" method="post" target="fraMeisai">
<div style="position:absolute; width:600px;top:20px;">
<% if Request("hyojiFlg") <> "2" then %>
<table width="500px" align="center" border="0" cellspacing="0" cellpadding="0">
	<tr>
		<td width="50%" height="30px" align="right" valign="top">
			<input type="button" value="更新" id="btnKosin" name="btnKosin" style="width:110px;height:23px;background-color:darkorange;color:white;" onclick="asExecute2(<%=Request("hyojiFlg")%>);">
		</td>
		<td width="50%" height="30px" align="right" valign="top">
			<input type="reset" value="入力リセット" id="btnClear" name="btnClear" style="width:110px;height:23px;background-color:darkorange;color:white;">
		</td>
	</tr>
</table>
<hr style="width:500px;" align="center">
<% end if %>
<!-- 商品登録画面に戻る -->
<table width="500px" align="center" border="0" cellspacing="0" cellpadding="0">
<td width="100%" height="30px" align="right" valign="top">
<input type="button" value="商品情報の修正へ戻る" id="btnPrev" name="btnPrev" onclick="asEditBtnClk();" style="width:160px;height:23px;background-color:tomato;color:white;font-size:10pt;">
</td></tr>
</table>
<table width="500px" style="top:70px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
	<tr>
		<td class="tdHead" width="300px"><font class="font01">&nbsp;ITF選択</font></td>
	</tr>
</table>
</div>
<div style="overflow-y:auto; position:absolute; width:600px;top:119px;height:500px;">
<table width="500px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
	<tr>
	<td class="tdData" width="500px">
	<select onchange="asSetData(this[this.selectedIndex].value,<%=agstrMakerCDKbn%>,<%=agstrMakerCD%>,<%=agstrMakerPrvCD%>,<%=agstrCmGoodsCD%>);" name="master" style="width:490px;">
		<% xSelect = ""%>
		<% for xIdx=0 to ubound(agstrITF)%>
			<% if CStr(agstrITFcode)="" and xIdx = 0 then%>
				<%xSelect = xSelect & "<option value="& xIdx &" selected>"& agstrITF(xIdx) &"</option>"%>
			<% else %>
				<% if CStr(agstrITF(xIdx))=CStr(agstrITFcode) then%>
					<%xSelect = xSelect & "<option value="& xIdx &" selected>"& agstrITF(xIdx) &"</option>"%>
				<% else %>
					<%xSelect = xSelect & "<option value="& xIdx &" >"& agstrITF(xIdx) &"</option>"%>
				<%end if%>
			<%end if%>
		<%next%>
		<%=xSelect%>
		<% if CStr(agstrITFcode)="" then%>
			<input type="hidden" name="hidITFSelect" value="<%=agstrITF(0)%>">
		<% else %>
			<input type="hidden" name="hidITFSelect" value="<%=agstrITFcode%>">
		<%end if%>
		</select>
	</td>
</table>
</div>
	<input type="hidden" name="hidCtgryId" value="<%=Request("hidCtgryId")%>">
	<input type="hidden" name="hidCtgryData" value="<%=Request("hidCtgryData")%>">
	<input type="hidden" name="hidCtgryName" value="<%=Request("hidCtgryName")%>">
	<input type="hidden" name="hidWkTbl" value="M_FDBITF情報">
	<input type="hidden" name="hidRecCnt" value="<%=xIdx%>">
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidHyojiFlg" value="<%=Request("hidHyojiFlg")%>">
	<input type="hidden" name="hidWkTime" value="<%=agstrWkTime%>">
	<input type="hidden" name="hidSelectID" value="<%=Request("selectID")%>">
	<input type="hidden" name="hidLinkNo" value>
	<input type="hidden" name="hidWork" value>

	<input type="hidden" name="hidMastCtgryId" value="<%=agMastCtgryID%>">
	<input type="hidden" name="gyosyaCd" value="<%=Request("gyosyaCd")%>">
	<input type="hidden" name="makerCd" value="<%=Request("makerCd")%>">
	<input type="hidden" name="makerPrvCd" value="<%=Request("makerPrvCd")%>">
	<input type="hidden" name="cmGoodsCd" value="<%=Request("cmGoodsCd")%>">
	<input type="hidden" name="wkMakerCdKbn" value="<%=agstrMakerCDKbn%>">
	<input type="hidden" name="wkMakerCd" value="<%=Request("wkMakerCd")%>">
	<input type="hidden" name="wkMakerPrvCd" value="<%=Request("wkMakerPrvCd")%>">
	<input type="hidden" name="wkCmGoodsCd" value="<%=Request("wkCmGoodsCd")%>">
	<input type="hidden" name="hyojiFlg" value="<%=agstrHyojiFlg%>">
	<input type="hidden" name="Kosin" value="<%=agKosin%>">
	<input type="hidden" name="hidCtgryName" value="<%=Request("hidCtgryName")%>">
	<input type="hidden" name="GCd" value="<%=Request("GCd")%>">
	<input type="hidden" name="GSyokuzaiCd" value="<%=Request("GSyokuzaiCd")%>">
	<input type="hidden" name="JisyaSyohin" value="<%=agJishaKubun%>">
	<input type="hidden" name="hidflgSecretHin" value="<%=Request("hidflgSecretHin")%>">
	<input type="hidden" name="hidflgSecretKak" value="<%=Request("hidflgSecretKak")%>">
	<input type="hidden" name="hidTransferFlg" value=<%=Request("hidTransferFlg")%>>
	<input type="hidden" name="hidFdbFlg" value=<%=Request("hidFdbFlg")%>>
	<input type="hidden" name="hidTransferMakerName" value=<%=Request("hidTransferMakerName")%>>
	<input type="hidden" name="hidTransferItemName" value=<%=Request("hidTransferItemName")%>>
	<input type="hidden" name="hidTransferMakerItemKana" value=<%=Request("hidTransferMakerItemKana")%>>
	<% for xIdx = 0 to 6 %>
		<input type="hidden" name="hidSentaku">
	<% next %>
	
	<%'複写時、複写元ﾜｰｸｷｰ情報%>
	<input type="hidden" name="hidOldWkTime" value="<%=agstrWkTime%>">
</form>
</body>
</html>
<%
End Sub
%>

<%
function afGetWK_ITF()
'************************************************************************
'*  関数名　　: afGetWK_ITF() 
'*  版数　　　: 001
'*  機能概要　: WK_FDBITF情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/04  新規作成  by 橋本
'************************************************************************
Dim xSql
Dim xCount
DIm xData()
Dim xIdx

	'WM_FDBITF情報
	xSql = "SELECT ITFコード FROM WM_FDBITF情報 "
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrWkTime & "'"
	xSql = xSql & " ORDER BY ITFコード"
	select case cfMkArraySearchData(xSql,xCount,xData,false)
	case SQL_DATA_NONE
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetWK_ITF(touroku.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	case SQL_SUCCESS
		if xCount>1 then
			Redim agstrITF(ubound(xData,2))
			for xIdx=0 to ubound(xData,2)
				agstrITF(xIdx) = xData(0,xIdx)
			next
			afGetWK_ITF=true
		else
			afGetWK_ITF=false
		end if
	end select
	
	if CStr(Request("GCd")) = "" then
		agstrITFcode = ""
	else
		xSql = "SELECT ITFコード FROM M_FDB商品関連_企業"
		xSql = xSql & " WHERE 業者CD = " & Request("GCd")
		xSql = xSql & " AND 企業CD = " & SESSION("Wk_ComCd")
		xSql = xSql & " AND 業者食材CD = '" & Request("GSyokuzaiCd") & "'"
	
		select case cfMkArraySearchData(xSql,xCount,xData,false)
		case SQL_DATA_NONE
			agstrITFcode = ""
		case SQL_NG
			call csOutputLogTxt(err.number, "afGetWK_ITF(touroku.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			exit function
		case SQL_SUCCESS
			agstrITFcode = xData(0,0)
		end select
	end if
	
end Function
%>


