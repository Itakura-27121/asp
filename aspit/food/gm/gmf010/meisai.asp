<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="bankSelect_js.asp"-->
<!--#INCLUDE FILE="bankBranchSelect_js.asp"-->

<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_const.asp"-->			
<!--#INCLUDE FILE="../../common_t/vbs_message.asp"-->		
<%
'************************************************************************
'*  ファイル名      : meisai.asp
'*  機能概要        : 明細画面を表示
'*  備考            :
'*  更新履歴        : 2001/01/23 Ver 001 版数を001とする by 田中
'*                  : 2001/03/09 Ver 002 デフォルト表示の変更 by 山村
'*                  : 2001/08/10 Ver 003 項目追加（年度・月度）による修正 by 大谷
'*                  : 2001/09/04 Ver 004 項目追加による修正 by 志藤
'*                  : 2004/01/28 Ver 4.1.28 項目追加による修正 by 山村
'*                  : 2006/06/26 Ver 6.6.26 仕入データ(FTP)作成区分のラベル変更
'*                                          FTP詳細設定機能追加
'*                                          FTP用ディレクトリ作成機能追加 by T.Yoshimura
'*                  : 2007/07/31 Rev 7.7.31 仕入データ抽出機能改善 by 田村
'*                  : 2008/06/04 Rev 8.6.4  FTPﾌｫﾙﾀﾞ作成部バグ修正 by 大庭
'*                  : 2009/10/22 Rev 9.10.22 項目[食の安心情報サービス使用区分][FDB加入区分]追加 by Seike
'*                  : 2010/05/20 Rev 10.5.20 2003サーバ移行対応 by M.Iiduka
'*                  : 2010/12/01 Rev 10.12.1 請求マスタを更新しないように変更 by Yamamura
'*                  : 2011/05/16 Rev 11.05.16 申請項目追加 by T.Yamamura
'*                  : 2011/08/25 Rev 11.8.25 申請項目に" "(スペース)がある場合に反映されないバグ対応 by M.Iiduka
'*                  : Rev 12.7.12 FTP食材マスタのCSVフォーマット対応 by tamura
'*                  : Rev 15.4.14 "企業名称"と"企業略称"における禁則文字種の追加 by 藤本
'*                  : Rev 16.3.2 業態取扱終了設定項目追加 by 末永
'*                  : Rev 16.4.4  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'*                  : Rev 17.1.18  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理）WITH(NOLOCK)追加 by 酒匂
'*                  : Rev 17.3.30 No.17_008 会員様個人情報の名称(企業・店舗・仕入先・営業所・メーカー)自動変更機能（s-54） by チュン
'*                  : Rev 17.12.12 No.17_002 電子帳簿保存(s-559) by 矢俣
'*                  : Rev 18.10.29 No.18_041 食材マスタ関連機能改修 by松尾み
'*                  : Rev 19.3.13 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号追加 by田原
'*                  : Rev 22.6.13 V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'*                  : Rev 23.2.7 V2A9-458 請求システムID発行・紐付け機能（s-1203）by メーダーヴィ
'*                  : Rev 23.2.17 V2A9-104 食材マスタ自動削除プログラム構築(s-859) by 川上
'*                  : Rev 23.4.12 V2A9-488 管理パターン（トーホー新）の追加 by 徳永
'************************************************************************
%>
<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<%
	'--------------------------------------------------
	' 全機能共通JS
	'--------------------------------------------------
	Call csIncludeCommonJavascriptHtmlHeader()
%>
<script type="text/javascript">
<!--
    history.forward();

    $(function(){
        // Ajaxエンコーディング用Javascriptの読み込み
        var script_tag     = document.createElement("script");
        script_tag.type    = "text/javascript";
        script_tag.src     = "../../../food/common_t/js_ajax_escape.js";
        $("body").append(script_tag);

        if(document.getElementsByName("frmKakunin").length != 0){
            //初期表示時
            if ( frmKakunin.hidFlagShinki.value == "1"){
                frmKakunin.txtKigyoCd.focus();
            } else {
                frmKakunin.txtKigyoNm.focus();
            }
            afAllChgKingaku(
                document.frmKakunin.idShihon
                ,document.frmKakunin.idNensyo
                ,document.frmKakunin.txtShihon.value
                ,document.frmKakunin.txtNensyo.value);
            asChgFtpkanrikbn(frmKakunin.selShiireKbn.selectedIndex);
        }
    });
    // -->
</script>

<%
Const NAME_MAXLENGTH = "50"
Const INITIALS_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO = "T"

	Dim agstrGinkoData()		'銀行検索結果データ
	Dim aglngTotalData			'銀行検索データ総数
	Dim agstrShitenData()		'銀行支店検索データ
	Dim agintShitenCnt			'銀行支店検索総数
	Dim agintResultFlg			'検索結果フラグ
	Dim aglngGinkoTotal			'銀行検索データトータル件数
	
	Dim aglngKigyoCd			'企業CD
	Dim agstrKigyoCdSin         '企業CD(申)
	Dim agstrKigyoNmSin			'企業名称(申)
	Dim agstrKigyoNm			'企業名称
	Dim agstrKigyoRyakuSin		'企業略称(申)
	Dim agstrKigyoRyaku			'企業略称
	Dim agstrKigyoKanaSin		'企業カナ名称(申)
	Dim agstrKigyoKana			'企業カナ名称
	Dim agstrDaihyoNm			'代表者名
	Dim agstrPostNo				'所在地郵便番号
	Dim agstrAddress1Nm			'所在地１
	Dim agstrAddress2Nm			'所在地２
	Dim agstrTelNo				'電話番号
	Dim agstrFaxNo				'FAX番号
	Dim aglngShihon				'資本金
	Dim aglngNensyo				'年商
	Dim aglngJyugyoin			'従業員数
	Dim agstrAspTantou			'ASP担当窓口
	Dim agstrAspRenrakusaki		'ASP担当窓口連絡先
	Dim agstrAspMail			'ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ
	Dim agstrAspSubTantou		'ASP副担当窓口
	Dim agstrAspSubRenrakusaki	'ASP副担当窓口連絡先
	Dim agstrAspSubMail			'ASP副担当窓口ﾒｰﾙｱﾄﾞﾚｽ
	Dim aglngGinkoCd			'取引銀行CD
	Dim aglngGinkoshitenCd		'取引銀行支店CD
	Dim aglngselYokinList		'預金種別
	Dim agstrKouzaNo			'口座番号
	Dim agstrKouzaNm			'口座名
	Dim aglngselKessanMList		'決算月
	Dim aglngselKessanDList		'決算日
	Dim agintNendo				'年度
	Dim agintGetudo				'月度
	'Dim agstrHattyu1			'発注締時間１
	'Dim agstrHattyu2			'発注締時間２
	'Dim agstrHattyu3			'発注締時間３
	'Dim agstrHattyu4			'発注締時間４
	Dim aglngShime				'締日
	Dim aglngShiharai			'支払サイト
	Dim aglngShiharaiD			'支払日
	Dim aglngShiharaihou		'支払方法
	Dim aglngHasuuketa			'合計端数桁数
	Dim aglngHasuusyori			'合計端数処理区分
	Dim aglngZeiKbn				'消費税区分
	Dim aglngZeiKeisanKbn		'消費税計算区分
	Dim aglngZeiHasuuketa		'消費税端数桁数
	Dim aglngZeiHasuusyori		'消費税端数処理区分
	Dim aglngShiireKaishiNo		'仕入開始伝票番号
	Dim aglngShiireSyuryoNo		'仕入終了伝票番号
	Dim aglngShiireSaisyuNo		'仕入最終伝票番号
	Dim aglngShiharaiKaishiNo	'支払開始伝票番号
	Dim aglngShiharaiSyuryoNo	'支払終了伝票番号
	Dim aglngShiharaiSaisyuNo	'支払最終伝票番号
	Dim aglngselTankaList		'単価訂正区分
	Dim aglngUrikakeKaishiNo	'売掛開始伝票番号
	Dim aglngUrikakeSyuryoNo	'売掛終了伝票番号
	Dim aglngUrikakeSaisyuNo	'売掛最終伝票番号
	Dim agstrSyuSyonichi		'週初日
	Dim aglngSyuSyoyoubi		'週初曜日
	Dim aglngShiireKbn			'仕入ﾃﾞｰﾀ作成区分
	Dim aglngSyokuzaiKbn		'使用食材設定区分
'2006/06/23 Ver 6.6.26 by T.Yoshimura----BEGIN
	Dim agintKanriPattern		'管理パターン
	Dim agintShiireCstKbn		'仕入抽出区分
	Dim agintShokuzaiKeishiki		'食材抽出形式
	Dim agintShokuzaiCstKbn		'食材抽出区分
	Dim agintShiiresakiYusenKbn	'仕入先優先区分
	Dim agintKintaiCstKbn		'勤怠抽出区分
	Dim agstrFtpOutPath			'FTP出力先パス
	Dim agstrShiireDataCstTime		'仕入データ抽出実行時刻
	Dim agstrShokuzaiDataCstTime	'食材データ抽出実行時刻
	Dim agstrKintaiDataCstTime		'勤怠データ抽出実行時刻
	Dim agstrFtpPath				'FTPパス
	Dim agstrMailAddr				'メールアドレス
	Dim agstrSelKigyo				'FTP設定対象企業
	Dim agintSelKigyoCd				'FTP設定対象企業CD
	Dim agstrSelTenpo				'FTP設定対象店舗
	Dim agintSelTenpoCd				'FTP設定対象店舗CD
	Dim agintSelTenpoFCd			'FTP設定対象FCCD(店舗)
	Dim agintDefFtpOutPath			'FTP出力先パスデフォルト値(M_FTP抽出条件管理用)
	'M_FTP抽出条件個別管理より抽出データ
	Dim agstrSetteiTsyKigyoData()	
	Dim aglngTotalKigyoData
	Dim agintResultKigyo
	Dim agstrSetteiTsyTenpoData()
	Dim aglngTotalTenpoData
	Dim agintResultTenpo
	Dim agintTsyKigyoCd			'FTP設定対象企業CD
	Dim agstrTsyKigyo			'FTP設定対象企業
	Dim agintTsySelKigyoKbn		'FTP設定対象企業選択表示区分
	Dim agstrTsyKigyoFtpPath	'FTP設定対象企業FTP出力先パス
	Dim agintTsyTenpoCd			'FTP設定対象店舗CD
	Dim agintTsyTFcCd			'FTP設定対象FC企業CD
	Dim agstrTsyTenpo			'FTP設定対象店舗
	Dim agintTsySelTenpoKbn		'FTP設定対象店舗選択表示区分
	Dim agstrTsyTenpoFtpPath	'FTP設定対象店舗FTP出力先パス
	'M_FTP出力先デフォルト値
	Dim agintDefKigyoCd			'FTP設定対象企業CD
	Dim agstrDefKigyo			'FTP設定対象企業
	Dim agstrDefKigyoFtpPath	'FTP設定対象企業FTP出力先パス
	Dim agintDefTenpoCd			'FTP設定対象店舗CD
	Dim agintDefTFcCd			'FTP設定対象FC企業CD
	Dim agstrDefTenpo			'FTP設定対象店舗
	Dim agstrDefTenpoFtpPath	'FTP設定対象店舗FTP出力先パス
	
	Dim agchkPathK				'企業(FCｼﾞｰ)単位パス出力チェック(企業) 
	Dim agchkPathTK				'企業(FCｼﾞｰ)単位パス出力チェック(店舗) 
	Dim agchkPathTT				'店舗個別チェック

	Dim agstrDefFtpPath			'FTP出力先パス(企業+店舗)
	
	Dim agblnFolda
	
'2006/06/23 Ver 6.6.26 by T.Yoshimura----END
	
'■Rev9.10.22	add-sta■
	Dim agstrFoodInfo			'食の安心情報サービス使用区分
	Dim agstrFDBJoin			'FDB加入区分
'■by Seike		add-end■
	Dim agstrEndTenpoPeriod	    '終了店舗表示期間
    Dim agstrGyotaiToriatsukai  '業態取扱終了設定 
    Dim agblnGyotaiToriatsukaiflg '業態別食材取扱終了日設定存在フラグ

    Dim agintDensiChoboRiyouSettei   '電子帳簿利用設定
    Dim agintDensiChoboRiyou         '電子帳簿利用設定(帳票)                 
	Dim agstrDensiChoboRiyouNenGetsu '電子帳簿利用開始年月
 	Dim agintKaikakeZandakaKanri     '買掛残高管理
    Dim agstrKaikakejimeYMD          '買掛締年月日

    Dim agstrShokuzaiShoninRouteData()   '食材承認ルート
    Dim aglngShokuzaiShoninRouteCnt
    Dim agintResultShokuzaiShoninRoute
    Dim agstrRouteCd                     '食材承認ルートCD
    Dim agstrRouteDefaltCd               '食材承認ルートCD初期値
    Dim agstrRouteNm                     '食材承認ルート名
    Dim agstrRouteDefaltNm               '食材承認ルート名初期値
    Dim agintShokuzaiShoninRouteSetting  '食材承認ルート設定
    Dim agintShokuzaiShoninCheck         '食材承認確認機能_使用有無
    Dim agintHikiageShonin               '引上げ承認使用有無
    Dim aglngRouteCdCnt                  '2段階承認の食材承認ルートCD数

    Dim agstrSeikyusyoHakkouZigyosyaNo   '適格請求書発行事業者登録番号
    
    Dim agintUnnecessaryShokuzaiDeleteFlag   '食材マスタ自動削除(不要食材削除フラグ)

	Dim agintPhase				'フェイズ
	Dim agintHanei				'反映更新判定
	Dim agstrhaneibtnvis		'反映更新ボタン表示
	Dim agintBackflg    		'戻り判定フラグ
	
	Dim aglngCnt				'カウンタ
	Dim aglngUserCd				'ユーザID
	
	Dim agintHyojiKbn			' FTP抽出条件個別管理有無フラグ(0:個別設定有 1:個別設定無)	
	Dim agstrJyokenFtpOutPath	'FTP出力先パス（M_FTP抽出条件管理）
	
	
	'メイン
	call asMain
	
sub asMain()
'************************************************************************
'*  関数名      : asMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2001/01/23 Ver 001 版数を001とする by 田中
'*				: 2007/07/31 Rev 7.7.31 仕入データ抽出機能改善 by 田村
'*				: 2009/10/22 Rev 9.10.22 項目[食の安心情報サービス使用区分][FDB加入区分]追加 by Seike
'*				: 2011/05/18 Rev 11.5.18 申請項目追加 by T.Yamamura
'*              : Rev 17.12.12 No.17_002 電子帳簿保存(s-559) by 矢俣
'*              : Rev 19.3.13 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号追加 by田原
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾌｨｰﾙﾄﾞ項目セット
	aglngKigyoCd = Request("txtKigyoCd")					'企業CD
	agstrKigyoCdSin = Request("hidKigyoCdSin")		        '企業CD(申)
	agstrKigyoNmSin = Request("hidKigyoNmSin")				'企業名称(申)
	agstrKigyoNm = Request("txtKigyoNm")					'企業名称
	agstrKigyoRyakuSin = Request("hidKigyoRyakuSin")		'企業略称(申)
	agstrKigyoRyaku = Request("txtKigyoRyaku")				'企業略称
	agstrKigyoKanaSin = Request("hidKigyoKanaSin")			'企業カナ名称(申)
	agstrKigyoKana = Request("txtKigyoKana")				'企業カナ名称
	agstrDaihyoNm = Request("txtDaihyoNm")					'代表者名
	agstrPostNo = Request("txtPostNo")						'所在地郵便番号
	agstrAddress1Nm = Request("txtAddress1Nm")				'所在地１
	agstrAddress2Nm = Request("txtAddress2Nm")				'所在地２
	agstrTelNo = Request("txtTelNo")						'電話番号
	agstrFaxNo = Request("txtFaxNo")						'FAX番号
	aglngShihon = Request("txtShihon")						'資本金
	if aglngShihon = "" then aglngShihon = 0
	aglngNensyo = Request("txtNensyo")						'年商
	if aglngNensyo = "" then aglngNensyo = 0
	aglngJyugyoin = Request("txtJyugyoin")					'従業員数
	if aglngJyugyoin = "" then aglngJyugyoin = 0
	agstrAspTantou = Request("txtAspTantou")				'ASP担当窓口
	agstrAspRenrakusaki	= Request("txtAspRenrakusaki")		'ASP担当窓口連絡先
	agstrAspMail = Request("txtAspMail")					'ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ
	agstrAspSubTantou = Request("txtAspSubTantou")			'ASP副担当窓口
	agstrAspSubRenrakusaki = Request("txtAspSubRenrakusaki")'ASP副担当窓口連絡先
	agstrAspSubMail	= Request("txtAspSubMail")				'ASP副担当窓口ﾒｰﾙｱﾄﾞﾚｽ
	aglngGinkoCd = Request("selGinkoCdList")				'取引銀行CD
	aglngGinkoshitenCd = Request("selShitenCdList")			'取引銀行支店CD
	aglngselYokinList = Request("selYokinList")				'預金種別
	agstrKouzaNo = Request("txtKouzaNo")					'口座番号
	agstrKouzaNm = Request("txtKouzaNm")					'口座名
	aglngselKessanMList = Request("selKessanMList")			'決算月
	if aglngselKessanMList = "" then aglngselKessanMList = 3
	agintNendo = Request("radNendo")						'年度
	aglngselKessanDList = Request("selKessanDList")			'決算日
	if aglngselKessanDList = "" then aglngselKessanDList = 99
	agintGetudo = Request("radGetudo")						'月度
	'agstrHattyu1 = Request("txtHattyu1")					'発注締時間１
	'agstrHattyu2 = Request("txtHattyu2")					'発注締時間２
	'agstrHattyu3 = Request("txtHattyu3")					'発注締時間３
	'agstrHattyu4 = Request("txtHattyu4")					'発注締時間４
	aglngShime = Request("selShimeList")					'締日
	if aglngShime = "" then aglngShime = 99
	aglngShiharai = Request("selShiharaiList")				'支払サイト
	if aglngShiharai = "" then aglngShiharai = 1
	aglngShiharaiD = Request("selShiharaiDList")			'支払日
	if aglngShiharaiD = "" then aglngShiharaiD = 99
	aglngShiharaihou = Request("selShiharaihouList")		'支払方法
	aglngHasuuketa = Request("selHasuuketaList")			'合計端数桁数
	aglngHasuusyori	= Request("selHasuusyoriList")			'合計端数処理区分
	aglngZeiKbn = Request("selZeiList")						'消費税区分	
	aglngZeiKeisanKbn	= Request("selZeikeisanList")		'消費税計算区分
	aglngZeiHasuuketa = Request("selZeiketaList")			'消費税端数桁数
	aglngZeiHasuusyori	= Request("selZeisyoriList")		'消費税端数処理区分
	aglngShiireKaishiNo = Request("txtShiireKaishiNo")		'仕入開始伝票番号
	if aglngShiireKaishiNo = "" then aglngShiireKaishiNo = 1
	aglngShiireSyuryoNo = Request("txtShiireSyuryoNo")		'仕入終了伝票番号
	if aglngShiireSyuryoNo = "" then aglngShiireSyuryoNo = 99999999
	aglngShiireSaisyuNo = Request("txtShiireSaisyuNo")		'仕入最終伝票番号
	if aglngShiireSaisyuNo = "" then aglngShiireSaisyuNo = 0
	aglngShiharaiKaishiNo = Request("txtShiharaiKaishiNo")	'支払開始伝票番号
	if aglngShiharaiKaishiNo = "" then aglngShiharaiKaishiNo = 1
	aglngShiharaiSyuryoNo = Request("txtShiharaiSyuryoNo")	'支払終了伝票番号
	if aglngShiharaiSyuryoNo = "" then aglngShiharaiSyuryoNo = 99999999
	aglngShiharaiSaisyuNo = Request("txtShiharaiSaisyuNo")	'支払最終伝票番号
	if aglngShiharaiSaisyuNo = "" then aglngShiharaiSaisyuNo = 0
	aglngselTankaList = Request("selTankaList")				'単価訂正区分
	aglngUrikakeKaishiNo = Request("txtUrikakeKaishiNo")	'売掛開始伝票番号
	if aglngUrikakeKaishiNo = "" then aglngUrikakeKaishiNo = 1
	aglngUrikakeSyuryoNo = Request("txtUrikakeSyuryoNo")	'売掛終了伝票番号
	if aglngUrikakeSyuryoNo = "" then aglngUrikakeSyuryoNo = 99999999
	aglngUrikakeSaisyuNo = Request("txtUrikakeSaisyuNo")	'売掛最終伝票番号
	if aglngUrikakeSaisyuNo = "" then aglngUrikakeSaisyuNo = 0
'	agstrSyuSyonichi = Request("selSyusyonichiList")		'週初日
	aglngSyuSyoyoubi = Request("selSyuSyoyoubiList")		'週初曜日
	aglngShiireKbn = Request("selShiireKbn")				'仕入ﾃﾞｰﾀ作成区分（FTP管理区分）
	aglngSyokuzaiKbn = Request("selSyokuzaiKbn")			'使用食材設定区分
'2006/06/23 Ver 6.6.26 by T.Yoshimura----BEGIN
	agintKanriPattern = afRequestToInt("hidKanriPattern", 9)				'管理パターン
	agintShiireCstKbn = afRequestToInt("hidShiireCstKbn", 0)				'仕入抽出区分
	agintShokuzaiKeishiki = afRequestToInt("hidShokuzaiKeishiki", 0)		'食材抽出形式
	agintShokuzaiCstKbn = afRequestToInt("hidShokuzaiCstKbn", 0)			'食材抽出区分
	agintShiiresakiYusenKbn = afRequestToInt("hidShiiresakiYusenKbn", 0)	'仕入先優先区分
	agintKintaiCstKbn = afRequestToInt("hidKintaiCstKbn", 0)				'勤怠抽出区分
	agstrFtpOutPath = Request("hidFtpOutPath")								'FTP出力先パス
	agstrShiireDataCstTime = Request("hidShiireDataCstTime")				'仕入データ抽出実行時刻
	agstrShokuzaiDataCstTime = Request("hidShokuzaiDataCstTime")			'食材データ抽出実行時刻
	agstrKintaiDataCstTime = Request("hidKintaiDataCstTime")				'勤怠データ抽出実行時刻
	agstrFtpPath = Request("hidFtpPath")									'FTPパス
	agstrMailAddr = Request("hidMailAddr")									'メールアドレス
	agintDefFtpOutPath = "FTP" + right("00000000" + aglngKigyoCd,8)			'FTP出力先パスデフォルト値(FTP+企業CD)
	'M_FTP抽出条件個別管理より抽出データ
	agintTsyKigyoCd = Request("hidTsyKigyoCd")								'企業CD
	agstrTsyKigyo = Request("hidTsyKigyo")									'企業
	agintTsySelKigyoKbn = Request("hidTsySelKigyoKbn")						'選択企業区分
	agstrTsyKigyoFtpPath = Request("hidTsyKigyoFtpPath")					'企業FTP出力先パス
	agintTsyTenpoCd = Request("hidTsyTenpoCd")								'店舗CD
	agintTsyTFcCd = Request("hidTsyTFcCd")									'FCCD(店舗)
	agstrTsyTenpo = Request("hidTsyTenpo")									'店舗
	agintTsySelTenpoKbn = Request("hidTsySelTenpoKbn")						'選択店舗区分
	agstrTsyTenpoFtpPath = Replace(Request("hidTsyTenpoFtpPath"),"\\","\")	'店舗FTP出力先パス
	
	agintDefKigyoCd	= request("hidDefKigyoCd")								'FTP設定対象企業CD
	agstrDefKigyo = request("hidDefKigyo")									'FTP設定対象企業
	agstrDefKigyoFtpPath = request("hidDefKigyoFtpPath")					'FTP設定対象企業FTP出力先パス
	agintDefTenpoCd	= request("hidDefTenpoCd")								'FTP設定対象店舗CD
	agstrDefTenpo = request("hidDefTenpo")									'FTP設定対象店舗
	agstrDefTenpoFtpPath = request("hidDefTenpoFtpPath")					'FTP設定対象店舗FTP出力先パス
	agstrJyokenFtpOutPath=""
'2006/06/23 Ver 6.6.26 by T.Yoshimura----END
'■Rev9.10.22	add-sta■
	agstrFoodInfo = request("selFoodInfo")									'食の安心情報サービス使用区分
	agstrFDBJoin = request("selFDBJoin")									'FDB加入区分
'■by seike		add-end■
	agstrEndTenpoPeriod = request("txtEndTenpoPeriod")						'終了店舗表示期間
    agstrGyotaiToriatsukai          = request("radGyotaiToriatsukai")          '業態取扱終了設定
	agintDensiChoboRiyouSettei      = request("radDensiChoboRiyouSettei")		           '電子帳簿利用設定
	if agintDensiChoboRiyouSettei   = "" then agintDensiChoboRiyouSettei = 0               '電子帳簿利用設定:利用しない場合、値「0」固定
	agintDensiChoboRiyou            = request("radDensiChoboRiyou")		                   '電子帳簿利用設定(帳票)
	if agintDensiChoboRiyouSettei   = 0  then agintDensiChoboRiyou = 0                     '電子帳簿利用設定(帳票):利用しない場合、値「0」固定
	agstrDensiChoboRiyouNenGetsu    = request("hidDensiChoboStartYM")			           '電子帳簿利用開始年月
    if agstrDensiChoboRiyouNenGetsu = "/"  then agstrDensiChoboRiyouNenGetsu = ""          '電子帳簿利用開始年月:利用しない場合、値「""」固定
	agintKaikakeZandakaKanri        = request("radKaikakeZandakaKanri")		               '買掛残高管理
    if agintKaikakeZandakaKanri = "" then
	    Select Case Request("hidPhase")
            Case 2,3,4        
                agintKaikakeZandakaKanri = 0        '買掛残高管理:新規登録の場合、初期値「0」
            Case Else
                agintKaikakeZandakaKanri = 1        '買掛残高管理:利用する場合、値「1」固定
        End Select
    end if
	agstrKaikakejimeYMD             = request("hidKaikakejimeYMD")                         '買掛締年月日
    if agstrKaikakejimeYMD = "" then agstrKaikakejimeYMD = "0000/00/00"                    '買掛締年月日初期値設定

	aglngUserCd = Session("LogonID")		'ユーザID
	agintPhase = Request("hidPhase")		'フェイズ設定
	agintHanei = Request("hidHanei")		'反映更新フラグ
	agintBackflg = Request("hidBackflg")    '戻り判定フラグ
	
	agintHyojiKbn = Request("hidHyojiKbn")		' FTP抽出条件個別管理有無フラグ
	If Trim(CStr(agintHyojiKbn)) = "" Then
		agintHyojiKbn = 1
	End If

    agintShokuzaiShoninRouteSetting = cfRequestToCLng("radShokuzaiShoninRouteSetting",0)   '食材承認ルート設定
    agintShokuzaiShoninCheck        = cfRequestToCLng("radShokuzaiShoninCheck",0)          '食材承認確認機能_使用有無
    agintHikiageShonin              = cfRequestToCLng("radHikiageShonin",0)                '引上げ承認使用有無
    agstrRouteDefaltCd              = Request("selShokuzaiShoninRouteSettingdefault")      '食材承認ルート初期値CD
    agstrRouteDefaltNm              = Request("selShokuzaiShoninRouteSettingdefaultNm")    '食材承認ルート初期値名

    agstrSeikyusyoHakkouZigyosyaNo  = Request("txtSeikyusyoHakkouZigyosyaNo")              '適格請求書発行事業者登録番号
    
    agintUnnecessaryShokuzaiDeleteFlag  = cfRequestToCLng("radUnnecessaryShokuzaiDeleteFlag",1)    '食材マスタ自動削除(不要食材削除フラグ)
	
	select Case agintPhase
	Case 0
	'明細表示
		call asGetMeisai
	Case 1
	'更新キャンセル時表示
		call asMeisaiHTML
	Case 2,3,4
	'新規登録
		call asShinkiHTML
	Case 7
	'データ削除終了
		call asDelHTML
	Case 8
	'データ登録終了
		call asTourokuHTML
	Case 9
	'データ更新終了
		call asKoushinHTML
	End select
End sub
%>


<%
sub asGetMeisai()
'************************************************************************
'*  関数名      : asGetMeisai()
'*  機能概要    : 明細データの取得
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/03/08 Ver 001 版数を001とする  by 山村
'*				: 2007/07/31 Rev 7.7.31 M_FTP抽出条件個別管理追加 by 田村
'*				: 2009/10/22 Rev 9.10.22 項目[食の安心情報サービス使用区分][FDB加入区分]追加 by Seike
'*              : Rev 12.7.12 FTP食材マスタのCSVフォーマット対応 by tamura
'*              : Rev 16.3.2 業態取扱終了設定項目追加 by 末永
'*              : Rev 16.4.4  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'*              : Rev 17.1.18  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理） by 酒匂
'*              : Rev 17.12.12 No.17_002 電子帳簿保存(s-559) by 矢俣
'*              : Rev 19.3.13 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号追加 by田原
'************************************************************************

on error resume next

    Dim xTemp
	Dim xIdex

    'アクセスログの出力
    Call csWriteAccessLog("企業マスタ")

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
                	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_企業、M_企業修正からのデータ取得  ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'SQL文作成
	xStr = "select M_企業.*,M_企業修正.仕入ﾃﾞｰﾀ作成区分,使用食材設定区分,食の安心情報サービス使用区分,FDB加入区分,終了店舗表示期間,業態取扱終了設定使用区分," & _	  
           "M_企業_申請.企業名称 AS 企業名称申,M_企業_申請.企業略称 AS 企業略称申,M_企業_申請.企業カナ名称 AS 企業カナ名称申,M_企業_申請.企業CD AS 企業CD申請 " & _
           ",M_企業修正.電子帳簿利用区分,M_企業修正.電子帳簿利用帳票,M_企業修正.電子帳簿利用開始年月,M_企業修正.買掛残高管理 " & _    	  
           ",Isnull(買掛締.買掛締年月日,'0000/00/00') AS 買掛締年月日 " & _
           ",M_企業修正.食材承認ルート設定使用段階,M_企業修正.食材承認確認機能_使用有無,M_企業修正.引上げ承認使用有無,M_企業修正.適格請求書発行事業者登録番号 " & _ 
           ",M_企業修正.不要食材削除フラグ " & _ 
           " " & _
           "from M_企業 WITH(NOLOCK)  " & _	
           "LEFT JOIN M_企業_申請 ON M_企業.企業CD = M_企業_申請.企業CD " & _
	       "AND M_企業_申請.反映済フラグ = '0' " & _
	       "LEFT JOIN M_企業修正 WITH(NOLOCK)  ON M_企業.企業CD = M_企業修正.企業CD " & _
           "LEFT JOIN (select 企業CD,MIN(買掛締年月日) AS 買掛締年月日 FROM S_買掛電子帳簿_買掛締F WITH(NOLOCK) GROUP BY S_買掛電子帳簿_買掛締F.企業CD) as 買掛締 " & _
           "ON M_企業.企業CD = 買掛締.企業CD " & _
           "where M_企業.企業CD = " & aglngKigyoCd
    
	objRS.Open xStr,objConn
	
	if err<>0 then
		'メッセージ表示
		call csOutputLogTxt(Err.Number, "asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		call asDisplayMsg(99)
		call cfCloseDatabase
		exit sub
	end if
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		'メッセージ表示
		call asDisplayMsg(1)
		call cfCloseDatabase
		exit sub
	else
		aglngKigyoCd = objRS("企業CD")
		agstrKigyoNmSin = objRS("企業名称申")
		agstrKigyoNm = objRS("企業名称")
		agstrKigyoRyakuSin = objRS("企業略称申")
		agstrKigyoRyaku = objRS("企業略称")
		agstrKigyoKanaSin = objRS("企業カナ名称申")
		agstrKigyoKana = objRS("企業カナ名称")
		agstrKigyoCdSin = objRS("企業CD申請")
		agstrDaihyoNm = objRS("代表者名")
		agstrPostNo = objRS("所在地郵便番号")
		agstrAddress1Nm = objRS("所在地１")
		agstrAddress2Nm = objRS("所在地２")
		agstrTelNo = objRS("電話番号")
		agstrFaxNo = objRS("FAX番号")
		aglngShihon = objRS("資本金")
		aglngNensyo = objRS("年商")
		aglngJyugyoin = objRS("従業員数")
		agstrAspTantou = objRS("ASP担当窓口")
		agstrAspRenrakusaki = objRS("ASP担当窓口連絡先")
		agstrAspMail = objRS("ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ")
		agstrAspSubTantou = objRS("ASP担当窓口副窓口")
		agstrAspSubRenrakusaki = objRS("ASP担当窓口副窓口連絡先")
		agstrAspSubMail = objRS("ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ")
		aglngGinkoCd = objRS("取引銀行CD")
		aglngGinkoshitenCd = objRS("取引銀行支店CD")
		aglngselYokinList = objRS("預金種別")
		agstrKouzaNo = objRS("口座番号")
		agstrKouzaNm = objRS("口座名")
		aglngselKessanMList = objRS("決算月")
		aglngselKessanDList = objRS("決算日")
		'agstrHattyu1 = objRS("発注締時間１")
		'agstrHattyu2 = objRS("発注締時間２")
		'agstrHattyu3 = objRS("発注締時間３")
		'agstrHattyu4 = objRS("発注締時間４")
		aglngShime = objRS("締日")
		aglngShiharai = objRS("支払サイト")
		aglngShiharaiD = objRS("支払日")
		aglngShiharaihou = objRS("支払方法")
		aglngHasuuketa = objRS("合計端数桁数")
		aglngHasuusyori	= objRS("合計端数処理区分")
		aglngZeiKbn	= objRS("消費税区分")
		aglngZeiKeisanKbn = objRS("消費税計算区分")
		aglngZeiHasuuketa = objRS("消費税端数桁数")
		aglngZeiHasuusyori	= objRS("消費税端数処理区分")
		aglngShiireKaishiNo = objRS("仕入開始伝票番号")
		aglngShiireSyuryoNo = objRS("仕入終了伝票番号")
		aglngShiireSaisyuNo = objRS("仕入最終伝票番号")
		aglngShiharaiKaishiNo = objRS("支払開始伝票番号")
		aglngShiharaiSyuryoNo = objRS("支払終了伝票番号")
		aglngShiharaiSaisyuNo = objRS("支払最終伝票番号")
		aglngselTankaList = objRS("単価訂正区分")
		aglngUrikakeKaishiNo = objRS("売掛開始伝票番号")
		aglngUrikakeSyuryoNo = objRS("売掛終了伝票番号")
		aglngUrikakeSaisyuNo = objRS("売掛最終伝票番号")
		'agstrSyuSyonichi = objRS("週初日")
		'if isnull(agstrSyuSyonichi) then
		'	agstrSyuSyonichi = ""
		'end if
		aglngSyuSyoyoubi = objRS("週初曜日")
		agintNendo = objRS("年度ﾌﾗｸﾞ")
		agintGetudo = objRS("月度ﾌﾗｸﾞ")
		aglngShiireKbn = objRS("仕入ﾃﾞｰﾀ作成区分")
		if isNull(aglngShiireKbn) or aglngShiireKbn = "" then
			aglngShiireKbn = 0
		end if
		aglngSyokuzaiKbn = objRS("使用食材設定区分")
		if isNull(aglngSyokuzaiKbn) or aglngSyokuzaiKbn = "" then
			aglngSyokuzaiKbn = 0
		end if
		'■Rev9.10.22	add-sta■
		agstrFoodInfo = objRS("食の安心情報サービス使用区分")
		'M_企業修正がない場合
		if isNull(agstrFoodInfo) or agstrFoodInfo = "" then
		agstrFoodInfo = 0
		end if
		agstrFDBJoin = objRS("FDB加入区分")
		'M_企業修正がない場合
		if isNull(agstrFDBJoin) or agstrFDBJoin = "" then
		agstrFDBJoin = 0
		end if
		'■by seike 	add-end■
	    agstrEndTenpoPeriod = objRS("終了店舗表示期間")
        agstrGyotaiToriatsukai = objRS("業態取扱終了設定使用区分")
        agintDensiChoboRiyouSettei   = objRS("電子帳簿利用区分")
        agintDensiChoboRiyou         = objRS("電子帳簿利用帳票")
        agstrDensiChoboRiyouNenGetsu = objRS("電子帳簿利用開始年月") 
        agintKaikakeZandakaKanri     = objRS("買掛残高管理")
        agstrKaikakejimeYMD          = Cstr(objRS("買掛締年月日"))
        agintShokuzaiShoninRouteSetting = objRS("食材承認ルート設定使用段階")
        agintShokuzaiShoninCheck        = objRS("食材承認確認機能_使用有無")
        agintHikiageShonin              = objRS("引上げ承認使用有無")

        agstrSeikyusyoHakkouZigyosyaNo  = Replace(objRS("適格請求書発行事業者登録番号"), INITIALS_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO, "", 1, 1)
        
        agintUnnecessaryShokuzaiDeleteFlag  = objRS("不要食材削除フラグ")
         
	end if
	
	objRS.close
	
'2006/06/23 Ver 6.6.26 by T.Yoshimura----BEGIN
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_FTP抽出条件管理からのデータ取得   ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'SQL文作成
	xStr = "SELECT 仕入抽出区分,食材抽出形式,食材抽出区分,勤怠抽出区分,仕入先優先区分,FTP出力先ﾊﾟｽ"
	xStr = xStr & ",仕入ﾃﾞｰﾀ抽出実行時刻,食材ﾃﾞｰﾀ抽出実行時刻,勤怠ﾃﾞｰﾀ抽出実行時刻 "
	xStr = xStr & " FROM M_FTP抽出条件管理  WITH(NOLOCK) "
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	objRS.Open xStr,objConn
	if err<>0 then
		'メッセージ表示
		call csOutputLogTxt(Err.Number, "asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		call asDisplayMsg(99)
		call cfCloseDatabase
		exit sub
	end if
	if objRS.EOF = False then
		agintKanriPattern = 0
		agintShiireCstKbn = objRS("仕入抽出区分")
		agintShokuzaiKeishiki = objRS("食材抽出形式")
		agintShokuzaiCstKbn = objRS("食材抽出区分")
		agintShiiresakiYusenKbn = objRS("仕入先優先区分")
		agintKintaiCstKbn = objRS("勤怠抽出区分")		
		agstrJyokenFtpOutPath = objRS("FTP出力先ﾊﾟｽ")
		agstrShiireDataCstTime = objRS("仕入ﾃﾞｰﾀ抽出実行時刻")
		agstrShokuzaiDataCstTime = objRS("食材ﾃﾞｰﾀ抽出実行時刻")
		agstrKintaiDataCstTime = objRS("勤怠ﾃﾞｰﾀ抽出実行時刻")		
	end if
	objRS.close
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_FTP企業管理からのデータ取得       ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'SQL文作成
	xStr = "SELECT FTPﾊﾟｽ,ﾒｰﾙｱﾄﾞﾚｽ FROM M_FTP企業管理 WITH(NOLOCK) "
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	objRS.Open xStr,objConn
	if err<>0 then
		'メッセージ表示
		call csOutputLogTxt(Err.Number, "asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		call asDisplayMsg(99)
		call cfCloseDatabase
		exit sub
	end if
	if objRS.EOF = False then
		agintKanriPattern = 1	'M_FTP企業管理にデータがあるとき、優先して1（トーホー）
		agstrFtpPath = objRS("FTPﾊﾟｽ")
		agstrMailAddr = objRS("ﾒｰﾙｱﾄﾞﾚｽ")
	end if
	objRS.close

    '☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_FTP企業管理_新からのデータ取得       ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'SQL文作成
	xStr = "SELECT FTPﾊﾟｽ,ﾒｰﾙｱﾄﾞﾚｽ FROM M_FTP企業管理_新 WITH(NOLOCK) "
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	objRS.Open xStr,objConn
	if err<>0 then
		'メッセージ表示
		call csOutputLogTxt(Err.Number, "asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		call asDisplayMsg(99)
		call cfCloseDatabase
		exit sub
	end if
	if objRS.EOF = False then
		agintKanriPattern = 2	'M_FTP企業管理_新にデータがあるとき、優先して2（トーホー新）
		agstrFtpPath = objRS("FTPﾊﾟｽ")
		agstrMailAddr = objRS("ﾒｰﾙｱﾄﾞﾚｽ")
	end if
	objRS.close


	if aglngGinkoCd<>"0" then
		xStr ="select * from M_銀行 WITH(NOLOCK) where 銀行CD = " & aglngGinkoCd
		objRS.Open xStr,objConn
		
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			call csOutputLogTxt(Err.Number, "asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
			call asDisplayMsg(99)
			call cfCloseDatabase
			exit sub
		end if
		if objRS.EOF then
'2006/06/27 Ver 6.6.26 by T.Yoshimura----BEGIN
'			call asDisplayMsg(2)
'			call cfCloseDatabase
'			exit sub
%>
<script language="JavaScript">
<!--
alert('設定していた取引銀行は、他のユーザによりデータが削除されています\n'
	+ '（銀行コード：<% =aglngGinkoCd %>）\n'
	+ '更新前に再設定してください');
//-->
</script>
<%
			aglngGinkoCd = "0"
			aglngGinkoshitenCd = "0"
'2006/06/27 Ver 6.6.26 by T.Yoshimura----END
		end if
		objRS.close
		
		if aglngGinkoshitenCd<>"0" then
			xStr ="select * from M_銀行支店 WITH(NOLOCK) where 銀行CD = " & aglngGinkoCd & " and 銀行支店CD = " & aglngGinkoshitenCd
			objRS.Open xStr,objConn
			
			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
				call csOutputLogTxt(Err.Number, "asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
				call asDisplayMsg(99)
				call cfCloseDatabase
				exit sub
			end if
			if objRS.EOF then
'2006/06/27 Ver 6.6.26 by T.Yoshimura----BEGIN
'				call asDisplayMsg(3)
'				call cfCloseDatabase
'				exit sub
%>
<script language="JavaScript">
<!--
alert('設定していた取引銀行支店は、他のユーザによりデータが削除されています\n'
	+ '（銀行支店コード：<% =aglngGinkoshitenCd %>）\n'
	+ '更新前に再設定してください');
//-->
</script>
<%
				aglngGinkoshitenCd = "0"
'2006/06/27 Ver 6.6.26 by T.Yoshimura----END
			end if
		end if
	end if
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_FTP抽出個別条件管理からのデータ取得 ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'SQL文

	xStr = " select right('00000000' + convert(varchar,M_企業.企業CD),8)"
	xStr = xStr & ",M_企業.企業略称"
	xStr = xStr & ",case when M_FTP抽出条件個別管理.FC企業CD is null then 0 else 1 end"
	xStr = xStr & ",isnull(FTP出力先パス,0),0 "
	xStr = xStr & " FROM M_企業  WITH(NOLOCK)" 
	xStr = xStr & " left join "
	xStr = xStr & " (select * from M_FTP抽出条件個別管理  WITH(NOLOCK)"
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " AND FC企業CD=0 AND 店舗CD = 0)as M_FTP抽出条件個別管理 "
	xStr = xStr & " on M_企業.企業CD = M_FTP抽出条件個別管理.企業CD "
	xStr = xStr & " where M_企業.企業CD = " & aglngKigyoCd
	xStr = xStr & " union "
	xStr = xStr & " select right('00000000' + convert(varchar,M_企業.企業CD),8)"
	xStr = xStr & ",M_企業.企業略称"
	xStr = xStr & ",case when M_FTP抽出条件個別管理.FC企業CD is null then 0 else 1 end"
	xStr = xStr & ",isnull(M_FTP抽出条件個別管理.FTP出力先パス,0),M_企業.企業CD"
	xStr = xStr & " from M_企業 WITH(NOLOCK) "
	xStr = xStr & " inner join (select 企業CD, FCｵｰﾅｰ企業CD from M_店舗 WITH(NOLOCK) where M_店舗.真FC区分=1 and M_店舗.企業CD="& aglngKigyoCd &") as M_店舗"
	xStr = xStr &	" on M_企業.企業CD = M_店舗.FCｵｰﾅｰ企業CD"
	xStr = xStr & " left join (select * from M_FTP抽出条件個別管理 WITH(NOLOCK) where 企業CD = "& aglngKigyoCd &" and 店舗CD = 0) as M_FTP抽出条件個別管理"
	xStr = xStr & "  on M_店舗.企業CD = M_FTP抽出条件個別管理.企業CD"
	xStr = xStr & "	and M_店舗.FCｵｰﾅｰ企業CD = M_FTP抽出条件個別管理.FC企業CD"
	xStr = xStr & " group by M_企業.企業CD,M_企業.企業略称"
	xStr = xStr & ",M_FTP抽出条件個別管理.FC企業CD"
	xStr = xStr & ",M_FTP抽出条件個別管理.FTP出力先パス"	
	xStr = xStr & " ORDER BY 5"

	
	'検索データの取得
	agintResultKigyo = cfMkArraySearchData(xStr,aglngTotalKigyoData,agstrSetteiTsyKigyoData,True)
		
	select case agintResultKigyo
	case SQL_NG
	'Dbエラー時処理
		 call csOutputLogTxt(Err.Number, "asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		 call asDisplayMsg(99)
		 exit sub
	case else	
		call csMoveArray(agstrSetteiTsyKigyoData,cgintFirst)
	
	end select
	
	'配列をカンマ編集
	'初期値設定
	for xIdex = 0 to UBound(agstrSetteiTsyKigyoData, 2)
		if cstr(agstrSetteiTsyKigyoData(2, xIdex))="1" then
			agintDefKigyoCd = agintDefKigyoCd + "," + agstrSetteiTsyKigyoData(0, xIdex)
			if clng(agstrSetteiTsyKigyoData(0,xIdex))=clng(aglngKigyoCd) then
				agstrDefKigyo = agstrDefKigyo + "," + "自企業"
			else
				agstrDefKigyo = agstrDefKigyo + "," + agstrSetteiTsyKigyoData(1, xIdex)
			end if
			agstrDefKigyoFtpPath = agstrDefKigyoFtpPath + "," + agstrSetteiTsyKigyoData(3, xIdex)
			
			' 個別設定があるので個別設定有無フラグをON
			agintHyojiKbn = 0
		end if
	next
	agintDefKigyoCd=mid(agintDefKigyoCd,2)
	agstrDefKigyo=mid(agstrDefKigyo,2)
	agstrDefKigyoFtpPath=mid(agstrDefKigyoFtpPath,2)
	
	for xIdex = 0 to UBound(agstrSetteiTsyKigyoData, 2)
		if xIdex > 0 then
			agintTsyKigyoCd = agintTsyKigyoCd + ","
			agstrTsyKigyo = agstrTsyKigyo + ","
			agintTsySelKigyoKbn = agintTsySelKigyoKbn + ","
			agstrTsyKigyoFtpPath = agstrTsyKigyoFtpPath + ","
		end if
		agintTsyKigyoCd = agintTsyKigyoCd + agstrSetteiTsyKigyoData(0, xIdex)
		agstrTsyKigyo = agstrTsyKigyo + agstrSetteiTsyKigyoData(1, xIdex)
		agintTsySelKigyoKbn = agintTsySelKigyoKbn + cstr(agstrSetteiTsyKigyoData(2, xIdex))
		agstrTsyKigyoFtpPath = agstrTsyKigyoFtpPath + agstrSetteiTsyKigyoData(3, xIdex)
	next	
	
	
	'店舗検索

	'SQL文
	xStr = "select  right('0000' + convert(varchar,M_店舗.店舗CD),4)"
	xStr = xStr & ",right('00000000' + convert(varchar,M_店舗.FCオーナー企業CD),8)"
	xStr = xStr & ",M_店舗.店舗名称"
	'xStr = xStr & ",M_企業.企業略称"
	xStr = xStr & ",case when M_FTP抽出条件個別管理.店舗CD is null then 0 else 1 end"
	xStr = xStr & ",Isnull(M_FTP抽出条件個別管理.FTP出力先パス,0)"
	'FROM
	xStr = xStr & " from M_店舗  WITH(NOLOCK)" 
	xStr = xStr & " left join M_企業  WITH(NOLOCK) on M_店舗.FCオーナー企業CD =  M_企業.企業CD"
	xStr = xStr & " left join (select * from M_FTP抽出条件個別管理  WITH(NOLOCK)"
	xStr = xStr &		" where 企業CD ="& aglngKigyoCd &"and 店舗CD <> 0) as M_FTP抽出条件個別管理 "
	xStr = xStr & " on M_店舗.店舗CD = M_FTP抽出条件個別管理.店舗CD"
	xStr = xStr & " where M_店舗.企業CD="& aglngKigyoCd 
	xStr = xStr &" order by M_店舗.店舗CD"
	
	'検索データの取得
	agintResultTenpo = cfMkArraySearchData(xStr,aglngTotalTenpoData,agstrSetteiTsyTenpoData,True)
		
	select case agintResultTenpo
	case SQL_NG
	'Dbエラー時処理
		 call csOutputLogTxt(Err.Number, "asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		 call asDisplayMsg(99)
		 exit sub
	case else	
		call csMoveArray(agstrSetteiTsyTenpoData,cgintSecond)
	
	end select

	'配列をカンマ編集	
	Dim cnt
	if aglngTotalTenpoData>0 then
		'初期値設定
		for xIdex = 0 to UBound(agstrSetteiTsyTenpoData, 2)
			if cstr(agstrSetteiTsyTenpoData(3, xIdex))="1" then
				agintDefTenpoCd = agintDefTenpoCd + "," + agstrSetteiTsyTenpoData(0, xIdex)
				agstrDefTenpo = agstrDefTenpo + "," + agstrSetteiTsyTenpoData(2, xIdex)
				agstrDefTenpoFtpPath = agstrDefTenpoFtpPath + "," + agstrSetteiTsyTenpoData(4, xIdex)
				' 店舗の個別設定があるので個別設定有無フラグをON
				agintHyojiKbn = 0
			end if
		next
		agintDefTenpoCd=mid(agintDefTenpoCd,2)
		agstrDefTenpo=mid(agstrDefTenpo,2)
		agstrDefTenpoFtpPath=mid(agstrDefTenpoFtpPath,2)
		
		for xIdex = 0 to UBound(agstrSetteiTsyTenpoData, 2)
			if xIdex > 0 then
				agintTsyTenpoCd = agintTsyTenpoCd + ","
				agintTsyTFcCd = agintTsyTFcCd + ","
				agstrTsyTenpo = agstrTsyTenpo + ","
				agintTsySelTenpoKbn = agintTsySelTenpoKbn + ","
				agstrTsyTenpoFtpPath = agstrTsyTenpoFtpPath + ","
			end if
			agintTsyTenpoCd = agintTsyTenpoCd + agstrSetteiTsyTenpoData(0, xIdex)
			agintTsyTFcCd = agintTsyTFcCd + agstrSetteiTsyTenpoData(1, xIdex)
			agstrTsyTenpo = agstrTsyTenpo + agstrSetteiTsyTenpoData(2, xIdex)
			agintTsySelTenpoKbn = agintTsySelTenpoKbn + cstr(agstrSetteiTsyTenpoData(3, xIdex))
			agstrTsyTenpoFtpPath = agstrTsyTenpoFtpPath + agstrSetteiTsyTenpoData(4, xIdex)
		next		
	end if

    '業態別食材終了日設定の有無を取得
    xStr = " select 企業CD from M_業態別食材終了日設定  WITH(NOLOCK) "
    xStr = xStr & " where 企業CD = " & aglngKigyoCd
	agblnGyotaiToriatsukaiflg = False
    select case cfGetSearchData(xStr, xTemp, True)
    case SQL_SUCCESS
        agblnGyotaiToriatsukaiflg = True
    case SQL_DATA_NONE
        agblnGyotaiToriatsukaiflg = False
 	case SQL_NG
	'Dbエラー時処理
		 call csOutputLogTxt(Err.Number, "asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		 call asDisplayMsg(99)
		 exit sub   
    end select

	'FTPパス初期値設定	
	if (agstrDefKigyoFtpPath="") then
		agstrDefFtpPath=agstrDefTenpoFtpPath
	end if
	if (agstrTsyTenpoFtpPath="") then
		agstrDefFtpPath = agstrDefKigyoFtpPath
	end if
	if ((agstrDefKigyoFtpPath<>"") and (agstrDefTenpoFtpPath<>"")) then
		agstrDefFtpPath = agstrDefKigyoFtpPath + "," + agstrDefTenpoFtpPath
	end if
	
	
	if (agstrTsyKigyoFtpPath="") then
		agstrTsyFtpPath=agstrTsyTenpoFtpPath
	end if
	if (agstrTsyTenpoFtpPath="") then
		agstrTsyFtpPath = agstrTsyKigyoFtpPath
	end if
	if ((agstrTsyKigyoFtpPath<>"") and (agstrTsyTenpoFtpPath<>"")) then
		agstrTsyFtpPath = agstrTsyKigyoFtpPath + "," + agstrTsyTenpoFtpPath
	end if
	
	'個別設定無 かつ FTP抽出条件管理データ有 (前回設定対象企業・店舗選択無→全選択)
	if (agintHyojiKbn=1 and agstrJyokenFtpOutPath<>"") then
		agstrDefFtpPath = agstrJyokenFtpOutPath
	end if
	'FTP抽出条件個別管理、FTP抽出条件管理両方ともデータ無時
	if (agstrDefFtpPath="" and agstrJyokenFtpOutPath="") then
		agintHyojiKbn=0
	end if

	call cfCloseDatabase
	
    'データ取得成功時アクセスログの出力
    Call csWriteAccessLogSuccess("企業マスタ")

	call asMeisaiHTML
	
end sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名      : Sub asMeisaiHTML()
'*  機能概要    : 明細表示時のHTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2001/01/23 Ver 001 版数を001とする  by 田中
'*              : Rev 17.1.18  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理） by 酒匂
'************************************************************************
	Dim apstrEnable
	
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if
	''if (asCreateComboSQL=false) then exit sub
	
	'ヘッダー部呼び出し
	call asHTML_HEADDER
	
	'フォーマット関数呼び出し
	call cfChgNumToStr
	call cfChgStrToNum
	call cfFormatNumber

    'M_食材承認ルートからの取得
    call asGetShokuzaiShoninRoute()
    call asGetShokuzaiShoninRouteSetting()
    
	
%>
<body onunload="asWindowClose();">
	<form action="kakunin.asp" method="post" name="frmKakunin" id="frmKakunin" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase">

        <input type="hidden" id="idSelect_Common_FormId"				value="frmKakunin" />
		<input type="hidden" name="hidFlagShinki"                       value="0">

		<table width="520px" align="center" border="1" CELLSPACING="1" CELLPADDING="1"
		 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
		 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
		 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<colgroup width="180px" bgcolor="<% = MASTER_TABLE_TITLE %>"></colgroup>
		<colgroup bgcolor="<% = MASTER_TABLE_FIELD %>"></colgroup>
		<tr height="27px">
			<td><font color="white">企業コード</font></td>
			<td nowrap>
				&nbsp;<label><% = aglngKigyoCd %></label>
				<input type="hidden" name="txtKigyoCd" value="<% = aglngKigyoCd %>">
			</td>
		</tr>
<%
	call asFiledHTML
%>

	
	<p>
	<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
		<td align="center">
			<input type="button" value="更新" name="btnKoushin" id="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px"
			 onclick="afSendMeisyou();
				afAllChgNumeric(document.frmKakunin.txtShihon.value,document.frmKakunin.txtNensyo.value);
				frmKakunin.hidPhase.value=9;
				if (afChkKoushin()){frmKakunin.submit();}">
		</td>
<%     
    if (agintHanei <> "1") and (agstrKigyoCdSin <> "") then 
        agstrhaneibtnvis = "block"
    else
        agstrhaneibtnvis = "none"    
    end if 
%>
		<td align="center">
			<input type="button" value="反映更新" name="btnHanei" id="btnHanei" style="HEIGHT: 25px; WIDTH: 110px; display :<% = agstrhaneibtnvis %>"
			 onclick="asHaneiFunction();
				frmKakunin.hidHanei.value='1';">
		</td>
		<td align="center">
			<input type="button" value="入力リセット" name="reset1" id="reset1" style="HEIGHT: 25px; WIDTH: 110px"
			 onclick="asResetFunction('<%=aglngGinkoshitenCd%>')">
		</td>
		<td align="center">
			<input type="button" value="削除" name="btnDelete" id="button2" style="HEIGHT: 25px; WIDTH: 110px" <%=apstrEnable%>
			 onclick="afSendMeisyou();
			 	afChkAllKoumokuSql();
				afAllChgNumeric(document.frmKakunin.txtShihon.value,document.frmKakunin.txtNensyo.value);
				frmKakunin.hidPhase.value=7;
				frmKakunin.submit();">
		</td>
		<td align="center">
			<input type="button" value="複写登録" name="btnCopyAdd" id="button2" style="HEIGHT: 25px; WIDTH: 110px"
			 onclick="frmKakunin.action='meisai.asp';
			 	afChkAllKoumokuSql();
				afAllChgNumeric(document.frmKakunin.txtShihon.value,document.frmKakunin.txtNensyo.value);
				frmKakunin.hidPhase.value=4;
				frmKakunin.submit();">
		</td>
	</table>
</body>
<script language="JavaScript">
<!--
function asChgButtonsDisabled(apBool){
	btnKoushin.disabled = apBool;
	reset1.disabled = apBool;
	btnDelete.disabled = apBool;
	btnCopyAdd.disabled = apBool;
}
//-->
</script>
</html>
<%
End sub
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名      : Sub asShinkiHTML()
'*  機能概要    : 新規登録時のHTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2001/01/23 Ver 001 版数を001とする  by 田中
'*              : Rev 17.1.18  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理） by 酒匂
'************************************************************************
	'HTML文作成
	''if (asCreateComboSQL=false) then exit sub
	
	'ヘッダー部呼び出し
	call asHTML_HEADDER
	
	'フォーマット関数呼び出し
	call cfChgNumToStr
	call cfChgStrToNum
	call cfFormatNumber  	
%>
<body onunload="asWindowClose();">
	<form action="kakunin.asp" method="post" name="frmKakunin" id="frmKakunin" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="<% = agintPhase %>">

        <input type="hidden" id="idSelect_Common_FormId"				value="frmKakunin" />
		<input type="hidden" name="hidFlagShinki"                       value="1">

		<table width="520px" align="center" border="1" CELLSPACING="1" CELLPADDING="1"
		 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
		 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
		 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<colgroup width="180px" bgcolor="<% = MASTER_TABLE_TITLE %>"></colgroup>
		<colgroup bgcolor="<% = MASTER_TABLE_FIELD %>"></colgroup>
		<tr height="27px">
			<td><font color="white">企業コード</font></td>
			<td nowrap>
				<input name="txtKigyoCd" id="txtKigyoCd" value="<% = aglngKigyoCd %>"
				 style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="8">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
			</td>
		</tr> 
<%
    '終了店舗表示期間に初期値(13)を設定
    if agstrEndTenpoPeriod = "" then
        agstrEndTenpoPeriod = "13"
    end if

	call asFiledHTML
%>
		</table>
	</form>
	<p>
	<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
		<td nowrap align="center">
			<input type="button" value="登録" name="btnTouroku" id="button1" style="HEIGHT: 25px; WIDTH: 110px"
			 onclick="afSendMeisyou();
				afAllChgNumeric(document.frmKakunin.txtShihon.value,document.frmKakunin.txtNensyo.value);
				frmKakunin.hidPhase.value=8;
				if (afChkShinki()){frmKakunin.submit();}">
		</td>
		<td nowrap align="center">
			<input type="button" value="入力リセット" name="reset1" id="reset1" style="HEIGHT: 25px; WIDTH: 110px"
			 onclick="asResetFunction('<%=aglngGinkoshitenCd%>')">
		</td>
	</table>
</body>
<script language="JavaScript">
<!--
function asChgButtonsDisabled(apBool){
	btnTouroku.disabled = apBool;
	reset1.disabled = apBool;
}
//-->
</script>
</html>
<%
End sub
%>


<%
function asCreateComboSQL()
'************************************************************************
'*  関数名      : asCreateComboSQL
'*  機能概要    : コンボ作成
'*  引数        : 無し
'*  戻り値      : True : 成功  ,  False : 失敗
'*  備考        :
'*  更新履歴    : 2001/01/19 Ver 001 版数を001とする  by 田中
'*  　　　　    : Rev 17.1.18 【廃止】レスポンス対応（銀行・銀行支店セレクトをajaxにて処理） by 酒匂
'************************************************************************
	
	asCreateComboSQL= false
	'M_銀行検索
	
	'SQL文
	xStr = "select 銀行CD,銀行名 from M_銀行 order by 銀行CD"
	
	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrGinkoData,True)
		
	select case agintResultFlg
	'case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	'	 call asDisplayMsg(8)
	'	 exit function
	case SQL_NG
	'Dbエラー時処理
		 call csOutputLogTxt(Err.Number, "asCreateComboSQL(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		 call asDisplayMsg(99)
		 exit function
	case else	
	'M_銀行支店検索
	'SQL文
		xStr = "select 銀行CD,銀行支店CD,支店名 from M_銀行支店 order by 銀行CD,銀行支店CD"  
	'検索データの取得
		agintResultFlg = cfMkArraySearchData(xStr,agintShitenCnt,agstrShitenData,True)
		select case agintResultFlg
		'case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
		'	call asDisplayMsg(9)
		'	exit function
		case SQL_NG
		'Dbエラー時処理
			call csOutputLogTxt(Err.Number, "asCreateComboSQL(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
			call asDisplayMsg(99)
			exit function
		end select
		
		cgstrSecondValueNm	= "valShiten"								'銀行支店リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtShiten"									'銀行支店リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntShiten"								'銀行支店リスト組織上位毎カウント JAVA格納配列名
		call csMoveArray(agstrGinkoData,cgintFirst)						'配列セット(銀行)
		call csMoveArray(agstrShitenData,cgintSecond)					'配列セット(銀行支店)
		call csMakeSecondArray(agintResultFlg,aglngTotalData,0,0,1,2)	'Java配列セット
		call csChgSecondListValue
		
	end select
	asCreateComboSQL=true
End function
%>


<%
Sub asHTML_HEADDER()
'************************************************************************
'*  関数名      : asHTML_HEADDER
'*  機能概要    : HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2001/02/28 Ver 001 版数を001とする by 山村
'*              : 2001/05/02 Ver 002 カンマ編集追加 by 田中
'*              : 2006/06/23 Ver 6.6.26 FTP詳細設定機能追加 by T.Yoshimura
'*				: 2007/07/31 Rev 7.7.31 仕入データ抽出機能改善 by 田村
'*				: 2011/05/18 Rev 11.5.18 終了店舗表示期間のチェック追加 by T.Ymamura
'*				: 2011/05/18 Rev 11.5.18 反映更新処理追加 by T.Ymamura
'*              : Rev 12.7.12 FTP食材マスタのCSVフォーマット対応 by tamura
'*              : Rev 15.4.14 "企業名称"と"企業略称"における禁則文字種の追加 by 藤本
'*              : Rev 17.1.18  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理） by 酒匂
'*              : Rev 17.12.12 No.17_002 電子帳簿利用設定の有効無効設定追加 by 矢俣
'*              : Rev 19.3.13 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号のチェック追加 by田原
'************************************************************************

%>

<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

<%
	call csFuncIsBlank
	call csFuncIsCode
	call csFuncIsNumeric
	call csFuncToHankaku
	call csFuncChkLength
	call csFuncChkSQL
	call csFuncChkSQL_Master
	call csFuncChkZenkaku
%>


//コードチェック
function afChkCode(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apNum)
{
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncToHankaku(apCtlNm)==false){return false};					//全角⇒半角
	if (csFuncIsCode(apCtlNm,apNum)==false){return false};				//コードチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
}

//数値チェック
function afChkNumber(apCtlNm,agstrMsg,aglngKeta,apblnBlk)
{
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	csFuncToHankaku(apCtlNm);											//全角⇒半角
	if (csFuncIsNumeric(apCtlNm)==false){return false};					//数値チェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
}
//文字チェック
function afChkStrBlk(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apblnNum,apblnZen)
{
	if (apblnNum==true){csFuncToHankaku(apCtlNm);};						//全角⇒半角
	csFuncChkSQL(apCtlNm);												//シングルクォーテーション削除
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
	if (apblnZen==true){
		if (csFuncChkZenkaku(apCtlNm)==false){return false};			//全角チェック
	}
}
//文字チェック(禁則文字追加( & , ' " < > ))
function afChkStrBlk_Master(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apblnNum,apblnZen)
{
	if (apblnNum==true){csFuncToHankaku(apCtlNm);};						//全角⇒半角
	csFuncChkSQL_Master(apCtlNm);										//禁則文字( & , ' " < > ) 削除
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
	if (apblnZen==true){
		if (csFuncChkZenkaku(apCtlNm)==false){return false};			//全角チェック
	}
}
//項目データチェック
function afChkKakunin()
{
	if (afChkStrBlk_Master(frmKakunin.txtKigyoNm,'企業名称',50)==false){return false};					//企業名称チェック
	if (afChkStrBlk_Master(frmKakunin.txtKigyoRyaku,'企業略称',30)==false){return false};				//企業略称チェック
	if (afChkStrBlk(frmKakunin.txtKigyoKana,'企業カナ名称',30,true,true,true)==false){return false};			//企業カナ名称チェック
	if (afChkStrBlk(frmKakunin.txtDaihyoNm,'代表者名',20)==false){return false};					//代表者名チェック
	if (afChkStrBlk(frmKakunin.txtPostNo,'所在地郵便番号',8,true,true)==false){return false};	//所在地郵便番号チェック
	if (afChkStrBlk(frmKakunin.txtAddress1Nm,'所在地１',50)==false){return false};				//所在地１チェック
	if (afChkStrBlk(frmKakunin.txtAddress2Nm,'所在地２',50,false)==false){return false};			//所在地２チェック
	if (afChkStrBlk(frmKakunin.txtTelNo,'電話番号',13,true,true)==false){return false};			//電話番号チェック
	if (afChkStrBlk(frmKakunin.txtFaxNo,'FAX番号',13,true,true)==false){return false};			//FAX番号チェック
	if (afChkCode(frmKakunin.txtShihon,'資本金',12,false,0)==false){return false};				//資本金チェック
	if (afChkCode(frmKakunin.txtNensyo,'年商',12,false,0)==false){return false};					//年商チェック
	if (afChkCode(frmKakunin.txtJyugyoin,'従業員数',7,false,0)==false){return false};			//従業員数チェック
	if (afChkStrBlk(frmKakunin.txtAspTantou,'ASP担当窓口',20)==false){return false};				//ASP担当窓口チェック
	if (afChkStrBlk(frmKakunin.txtAspRenrakusaki,'ASP担当窓口連絡先',13,true,true)==false){return false};	//ASP担当窓口連絡先チェック
	if (afChkStrBlk(frmKakunin.txtAspMail,'ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ',50,true,true,true)==false){return false};	//ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽチェック
	//メール入力チェック(ASP担当メールｱﾄﾞﾚｽ)
	moto = frmKakunin.txtAspMail.value
	moto = new String(moto)
	len = moto.length
	if (len > 0) {
	    result = moto.search(/[^0-9a-zA-Z\.~\-_@]/)
	    if (result >= 0) {
		    alert('メールアドレスに使用できない文字が含まれています。')
		    frmKakunin.txtAspMail.focus()
		    return false;
	    }
	    result = moto.search(/([0-9a-zA-Z]|\.|~|-|_)+@([0-9a-zA-Z]|~|-|_)+\.([0-9a-zA-Z]|\.|~|-|_)+/)
	    if (result == 0) {
	    }
	    else {
		    alert('メールアドレスが不正です。\n正しいメールアドレスを入力してください。')
		    frmKakunin.txtAspMail.focus()
		    return false;
	    }
	}
	if (afChkStrBlk(frmKakunin.txtAspSubTantou,'ASP担当窓口副窓口',20,false)==false){return false};	//ASP担当窓口副窓口チェック
	if (afChkStrBlk(frmKakunin.txtAspSubRenrakusaki,'ASP担当窓口副窓口連絡先',13,false,true)==false){return false};	//ASP担当窓口副窓口連絡先チェック
	if (afChkStrBlk(frmKakunin.txtAspSubMail,'ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ',50,false,true,true)==false){return false};	//ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽチェック
	//メール入力チェック(ASP担当副窓口メールｱﾄﾞﾚｽ)
	moto = frmKakunin.txtAspSubMail.value
	moto = new String(moto)
	len = moto.length
	if (len > 0) {
	    result = moto.search(/[^0-9a-zA-Z\.~\-_@]/)
	    if (result >= 0) {
		    alert('メールアドレスに使用できない文字が含まれています。')
		    frmKakunin.txtAspSubMail.focus()
		    return false;
	    }
	    result = moto.search(/([0-9a-zA-Z]|\.|~|-|_)+@([0-9a-zA-Z]|~|-|_)+\.([0-9a-zA-Z]|\.|~|-|_)+/)
	    if (result == 0) {
	    }
	    else {
		    alert('メールアドレスが不正です。\n正しいメールアドレスを入力してください。')
		    frmKakunin.txtAspSubMail.focus()
		    return false;
	    }
	}
	//if (afChkStrBlk(frmKakunin.txtHattyu1,'発注締時間１',5,true,true)==false){return false};		//発注締時間１チェック
	//if (afChkStrBlk(frmKakunin.txtHattyu2,'発注締時間２',5,false,true)==false){return false};	//発注締時間２チェック
	//if (afChkStrBlk(frmKakunin.txtHattyu3,'発注締時間３',5,false,true)==false){return false};	//発注締時間３チェック
	//if (afChkStrBlk(frmKakunin.txtHattyu4,'発注締時間４',5,false,true)==false){return false};	//発注締時間４チェック
	if (frmKakunin.selGinkoCdList.value!="NOSELECT" || frmKakunin.selShitenCdList.value!="NOSELECT" || frmKakunin.selYokinList.value!="9" || frmKakunin.txtKouzaNo.value!="" || frmKakunin.txtKouzaNm.value!=""){
		if (frmKakunin.selGinkoCdList.value=="NOSELECT"){alert("銀行を選択してください");frmKakunin.selGinkoCdList.focus();return false;};
		if (frmKakunin.selShitenCdList.value=="NOSELECT"){alert("銀行支店を選択してください");frmKakunin.selShitenCdList.focus();return false;};
		if (frmKakunin.selYokinList.value=="9"){alert("預金種別を選択してください");frmKakunin.selYokinList.focus();return false;};
		if (afChkStrBlk(frmKakunin.txtKouzaNo,'口座番号',7,true,true)==false){return false};						//口座番号チェック
		if (afChkStrBlk(frmKakunin.txtKouzaNm,'口座名',50,true)==false){return false};					//口座名チェック
	}
	if (afChkCode(frmKakunin.txtShiireKaishiNo,'仕入開始伝票番号',8,true,1)==false){return false};		//仕入開始伝票番号チェック
	if (afChkCode(frmKakunin.txtShiireSyuryoNo,'仕入終了伝票番号',8,true,1)==false){return false};		//仕入終了伝票番号チェック
	if (Number(frmKakunin.txtShiireKaishiNo.value)>=Number(frmKakunin.txtShiireSyuryoNo.value)){
		alert("仕入開始伝票番号と仕入終了伝票番号の大小関係が不正です");
		frmKakunin.txtShiireKaishiNo.focus();
		return false;
	}
	if (afChkCode(frmKakunin.txtShiireSaisyuNo,'仕入最終伝票番号',8,true,0)==false){return false};		//仕入最終伝票番号チェック
	if (Number(frmKakunin.txtShiireKaishiNo.value)-1>Number(frmKakunin.txtShiireSaisyuNo.value) || Number(frmKakunin.txtShiireSyuryoNo.value)<Number(frmKakunin.txtShiireSaisyuNo.value)){
		if (frmKakunin.hidPhase.value==9){
			alert("仕入終了伝票番号の設定が誤っています");
			frmKakunin.txtShiireSyuryoNo.focus();
			return false;
		}else{
			alert("仕入最終伝票番号の設定が誤っています");
			if (frmKakunin.hidPhase.value==8){
				frmKakunin.txtShiireSaisyuNo.focus();
			}else{
				frmKakunin.txtShiireKaishiNo.focus();
			}
			return false;
		}
	}
	if (afChkCode(frmKakunin.txtShiharaiKaishiNo,'支払開始伝票番号',8,true,1)==false){return false};		//支払開始伝票番号チェック
	if (afChkCode(frmKakunin.txtShiharaiSyuryoNo,'支払終了伝票番号',8,true,1)==false){return false};		//支払終了伝票番号チェック
	if (Number(frmKakunin.txtShiharaiKaishiNo.value)>=Number(frmKakunin.txtShiharaiSyuryoNo.value)){
		alert("支払開始伝票番号と支払終了伝票番号の大小関係が不正です");
		frmKakunin.txtShiharaiKaishiNo.focus();
		return false;
	}
	if (afChkCode(frmKakunin.txtShiharaiSaisyuNo,'支払最終伝票番号',8,true,0)==false){return false};		//支払最終伝票番号チェック
	if (Number(frmKakunin.txtShiharaiKaishiNo.value)-1>Number(frmKakunin.txtShiharaiSaisyuNo.value) || Number(frmKakunin.txtShiharaiSyuryoNo.value)<Number(frmKakunin.txtShiharaiSaisyuNo.value)){
		if (frmKakunin.hidPhase.value==9){
			alert("支払終了伝票番号の設定が誤っています");
			frmKakunin.txtShiharaiSyuryoNo.focus();
			return false;
		}else{
			alert("支払最終伝票番号の設定が誤っています");
			if (frmKakunin.hidPhase.value==8){
				frmKakunin.txtShiharaiSaisyuNo.focus();
			}else{
				frmKakunin.txtShiharaiKaishiNo.focus();
			}
			return false;
		}
	}
	if (afChkCode(frmKakunin.txtUrikakeKaishiNo,'売掛開始伝票番号',8,true,1)==false){return false};		//売掛開始伝票番号チェック
	if (afChkCode(frmKakunin.txtUrikakeSyuryoNo,'売掛終了伝票番号',8,true,1)==false){return false};		//売掛終了伝票番号チェック
	if (Number(frmKakunin.txtUrikakeKaishiNo.value)>=Number(frmKakunin.txtUrikakeSyuryoNo.value)){
		alert("売掛開始伝票番号と売掛終了伝票番号の大小関係が不正です");
		frmKakunin.txtUrikakeKaishiNo.focus();
		return false;
	}
	if (afChkCode(frmKakunin.txtUrikakeSaisyuNo,'売掛最終伝票番号',8,true,0)==false){return false};		//売掛最終伝票番号チェック
	if (Number(frmKakunin.txtUrikakeKaishiNo.value)-1>Number(frmKakunin.txtUrikakeSaisyuNo.value) || Number(frmKakunin.txtUrikakeSyuryoNo.value)<Number(frmKakunin.txtUrikakeSaisyuNo.value)){
		if (frmKakunin.hidPhase.value==9){
			alert("売掛終了伝票番号設定が誤っています");
			frmKakunin.txtUrikakeSyuryoNo.focus();
			return false;
		}else{
			alert("売掛最終伝票番号の設定が誤っています");
			if (frmKakunin.hidPhase.value==8){
				frmKakunin.txtUrikakeSaisyuNo.focus();
			}else{
				frmKakunin.txtUrikakeKaishiNo.focus();
			}
			return false;
		}
	}
	if (afChkNumber(frmKakunin.txtEndTenpoPeriod,'終了店舗表示期間',3,true,1)==false){return false};		//終了店舗表示期間

	if (frmKakunin.hidGyotaiToriatsukaiflg.value == "True" && frmKakunin.radGyotaiToriatsukai1.checked == true) {
	    alert("業態別食材終了設定が存在する状態で、業態での食材取扱終了設定を「使用しない」に設定できません。");
	    return false;
	}
    //電子帳簿利用開始年月入力チェック
    if (frmKakunin.radDensiChoboRiyouSettei1.checked == true && frmKakunin.txtDensiChoboStartY.disabled == false && frmKakunin.selDensiChoboStartM.disabled == false){
        if (frmKakunin.txtDensiChoboStartY.value == "" || frmKakunin.selDensiChoboStartM.value == ""){
            alert("電子帳簿利用開始年月を入力して下さい。");
            if (frmKakunin.txtDensiChoboStartY.value == ""){
                frmKakunin.txtDensiChoboStartY.focus();
            }else{
                frmKakunin.selDensiChoboStartM.focus();
            }
            return false;
        }
    }
    //電子帳簿利用開始年月範囲チェック
    if (frmKakunin.txtDensiChoboStartY.disabled == false){
        if (csFuncIsNumeric(frmKakunin.txtDensiChoboStartY)==false){return false};		//数値チェック
	    if (csFuncChkLength(frmKakunin.txtDensiChoboStartY,4)==false){return false};	//桁数チェック
        if (Number(frmKakunin.txtDensiChoboStartY.value) < 1999 || Number(frmKakunin.txtDensiChoboStartY.value) > 2999){
            alert("年は1999年～2999年の範囲で入力して下さい。");                        //1999～2999の範囲チェック 
            frmKakunin.txtDensiChoboStartY.focus();
            return false;
        }  
    }
    //食材承認ルート設定初期値選択チェック

    if($("input[name=radShokuzaiShoninRouteSetting]:checked").val() == 1 && document.frmKakunin.selShokuzaiShoninRouteSettingdefault[document.frmKakunin.selShokuzaiShoninRouteSettingdefault.selectedIndex].text == ""
         || $("input[name=radShokuzaiShoninRouteSetting]:checked").val() == 2 && document.frmKakunin.selShokuzaiShoninRouteSettingdefault[document.frmKakunin.selShokuzaiShoninRouteSettingdefault.selectedIndex].text == ""){
        alert("食材承認ルート設定初期値を選択してください。");
        $("#selShokuzaiShoninRouteSettingdefault").focus();
        return false;
    }
    // 適格請求書発行事業者登録番号チェック
    if (frmKakunin.txtSeikyusyoHakkouZigyosyaNo.disabled == false){
        // 数字チェック        
        frmKakunin.txtSeikyusyoHakkouZigyosyaNo.value = frmKakunin.txtSeikyusyoHakkouZigyosyaNo.value.trim();
        if(frmKakunin.txtSeikyusyoHakkouZigyosyaNo.value.trim() !== "" && frmKakunin.txtSeikyusyoHakkouZigyosyaNo.value.trim().match(/^\d+$/) == null){
            alert("正しい数値を入力してください。");
            frmKakunin.txtSeikyusyoHakkouZigyosyaNo.focus();
            return false;
        }
        if (csFuncChkLength(frmKakunin.txtSeikyusyoHakkouZigyosyaNo,13)==false){return false};	//桁数チェック
        if (csFuncChkZenkaku(frmKakunin.txtSeikyusyoHakkouZigyosyaNo)==false){return false};	//全角チェック
    }

    return true;
}

//項目データチェック(SQLチェックのみ)
function afChkAllKoumokuSql()
{
	csFuncChkSQL_Master(frmKakunin.txtKigyoNm);		//企業名称チェック
	csFuncChkSQL_Master(frmKakunin.txtKigyoRyaku);	//企業略称チェック
	csFuncChkSQL(frmKakunin.txtKigyoKana);			//企業カナ名称チェック
	csFuncChkSQL(frmKakunin.txtDaihyoNm);			//代表者名チェック
	csFuncChkSQL(frmKakunin.txtPostNo);				//所在地郵便番号チェック
	csFuncChkSQL(frmKakunin.txtAddress1Nm);			//所在地１チェック
	csFuncChkSQL(frmKakunin.txtAddress2Nm);			//所在地２チェック
	csFuncChkSQL(frmKakunin.txtTelNo);				//電話番号チェック
	csFuncChkSQL(frmKakunin.txtFaxNo);				//FAX番号チェック
	csFuncChkSQL(frmKakunin.txtAspTantou);			//ASP担当窓口チェック
	csFuncChkSQL(frmKakunin.txtAspRenrakusaki);		//ASP担当窓口連絡先チェック
	csFuncChkSQL(frmKakunin.txtAspMail);			//ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽチェック
	csFuncChkSQL(frmKakunin.txtAspSubTantou);		//ASP担当窓口副窓口チェック
	csFuncChkSQL(frmKakunin.txtAspSubRenrakusaki);	//ASP担当窓口副窓口連絡先チェック
	csFuncChkSQL(frmKakunin.txtAspSubMail);			//ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽチェック
	csFuncChkSQL(frmKakunin.txtKouzaNo);			//口座番号チェック
	csFuncChkSQL(frmKakunin.txtKouzaNm);			//口座名チェック
}

//更新データチェック
function afChkKoushin()
{
	//項目データチェック
	if (afChkKakunin()==false){
		afAllChgKingaku(
			document.frmKakunin.idShihon
			,document.frmKakunin.idNensyo
			,document.frmKakunin.txtShihon.value
			,document.frmKakunin.txtNensyo.value);
		return false;
	}
	return true;
}
	
//新規登録＆複写登録データチェック
function afChkShinki()
{
	//企業CDチェック
	if (afChkCode(frmKakunin.txtKigyoCd,'企業コード',8,true,1)==false){
		afAllChgKingaku(
			document.frmKakunin.idShihon
			,document.frmKakunin.idNensyo
			,document.frmKakunin.txtShihon.value
			,document.frmKakunin.txtNensyo.value);
		return false;
	}
	//その他項目データチェック
	if (afChkKakunin()==false){
		afAllChgKingaku(
			document.frmKakunin.idShihon
			,document.frmKakunin.idNensyo
			,document.frmKakunin.txtShihon.value
			,document.frmKakunin.txtNensyo.value);
		return false;
	}
	return true;
}

function afSetEtc()
{
	if(frmKakunin.selGinkoCdList.value=='NOSELECT'){
		frmKakunin.selYokinList.selectedIndex=2;
		idKouza.innerHTML="<input name='txtKouzaNo' value='" + frmKakunin.txtKouzaNo.value
			+ "' style='HEIGHT: 22px; WIDTH: 80px' maxlength='7'>";
		idKouzaNm.innerHTML="<input name='txtKouzaNm' value='" + frmKakunin.txtKouzaNm.value
			+ "' style='HEIGHT: 22px; WIDTH: 270px' maxlength='50'>";
	} else {
		idKouza.innerHTML="<input name='txtKouzaNo' value='" + frmKakunin.txtKouzaNo.value
			+ "' style='HEIGHT: 22px; WIDTH: 80px' maxlength='7'>"
			+ "<img src='../../common/images/necessary.gif'>";
		idKouzaNm.innerHTML="<input name='txtKouzaNm' value='" + frmKakunin.txtKouzaNm.value
			+ "' style='HEIGHT: 22px; WIDTH: 270px' maxlength='50'>"
			+ "<img src='../../common/images/necessary.gif'>"}
}

//銀行名・銀行支店名・預金種別名・単価訂正区分名の取得
function afSendMeisyou()
{
	//銀行名の取得
	document.frmKakunin.hidGinkoNm.value = document.frmKakunin.selGinkoCdList[document.frmKakunin.selGinkoCdList.selectedIndex].text;
	//銀行支店名の取得
	document.frmKakunin.hidShitenNm.value = document.frmKakunin.selShitenCdList[document.frmKakunin.selShitenCdList.selectedIndex].text;
	//預金種別名の取得
	document.frmKakunin.hidYokinNm.value = document.frmKakunin.selYokinList[document.frmKakunin.selYokinList.selectedIndex].text;
	//単価訂正区分名の取得
	document.frmKakunin.hidTankaNm.value = document.frmKakunin.selTankaList[document.frmKakunin.selTankaList.selectedIndex].text;
	//締日の取得
	document.frmKakunin.hidShimeNm.value = document.frmKakunin.selShimeList[document.frmKakunin.selShimeList.selectedIndex].text;
	//支払サイトの取得
	document.frmKakunin.hidShiharaiNm.value = document.frmKakunin.selShiharaiList[document.frmKakunin.selShiharaiList.selectedIndex].text;
	//支払日の取得
	document.frmKakunin.hidShiharaiDNm.value = document.frmKakunin.selShiharaiDList[document.frmKakunin.selShiharaiDList.selectedIndex].text;
	//支払方法の取得
	document.frmKakunin.hidShiharaihouNm.value= document.frmKakunin.selShiharaihouList[document.frmKakunin.selShiharaihouList.selectedIndex].text;
	//決算日の取得
	document.frmKakunin.hidKessanDNm.value= document.frmKakunin.selKessanDList[document.frmKakunin.selKessanDList.selectedIndex].text;
	//合計端数桁の取得
	document.frmKakunin.hidHasuuketaNm.value = document.frmKakunin.selHasuuketaList[document.frmKakunin.selHasuuketaList.selectedIndex].text;
	//合計端数処理の取得
	document.frmKakunin.hidHasuusyoriNm.value = document.frmKakunin.selHasuusyoriList[document.frmKakunin.selHasuusyoriList.selectedIndex].text;
	//消費税区分の取得
	document.frmKakunin.hidZeiNm.value = document.frmKakunin.selZeiList[document.frmKakunin.selZeiList.selectedIndex].text;
	//消費税計算区分の取得
	document.frmKakunin.hidZeikeisanNm.value = document.frmKakunin.selZeikeisanList[document.frmKakunin.selZeikeisanList.selectedIndex].text;
	//消費税端数桁の取得
	document.frmKakunin.hidZeiketaNm.value = document.frmKakunin.selZeiketaList[document.frmKakunin.selZeiketaList.selectedIndex].text;
	//消費税端数桁処理の取得
	document.frmKakunin.hidZeisyoriNm.value = document.frmKakunin.selZeisyoriList[document.frmKakunin.selZeisyoriList.selectedIndex].text;
	//週初日の取得
	//document.frmKakunin.selSyusyonichiList.value = document.frmKakunin.selSyusyonichiList_Month.value + '/' + document.frmKakunin.selSyusyonichiList_Day.value;
	//週初曜日の取得
	document.frmKakunin.hidSyuSyoyoubiList_Nm.value=document.frmKakunin.selSyuSyoyoubiList.options[document.frmKakunin.selSyuSyoyoubiList.selectedIndex].text;
	//仕入ﾃﾞｰﾀ作成区分の取得
	document.frmKakunin.hidShiireKbnNm.value = document.frmKakunin.selShiireKbn[document.frmKakunin.selShiireKbn.selectedIndex].text;
	//使用食材設定区分の取得
	document.frmKakunin.hidSyokuzaiKbnNm.value = document.frmKakunin.selSyokuzaiKbn[document.frmKakunin.selSyokuzaiKbn.selectedIndex].text;
	//■Rev9.10.22	add-sta■
	//食の情報安心サービス使用区分取得
	document.frmKakunin.hidFoodInfoNm.value = document.frmKakunin.selFoodInfo[document.frmKakunin.selFoodInfo.selectedIndex].text;
	//FDB加入区分の取得
	document.frmKakunin.hidFDBJoinNm.value = document.frmKakunin.selFDBJoin[document.frmKakunin.selFDBJoin.selectedIndex].text;
    //■by Seike	add-end■


    //利用中・・・登録用に2000/01の形に整形
	var xstartM = document.frmKakunin.selDensiChoboStartM.value
	if (document.frmKakunin.selDensiChoboStartM.value.length == 1){
	    xstartM = String("0" + document.frmKakunin.selDensiChoboStartM.value);
	}
	document.frmKakunin.hidDensiChoboStartYM.value = String(document.frmKakunin.txtDensiChoboStartY.value + '/' + xstartM);
}

//全角⇒半角変換(資本金・年商フォーカス喪失時)
function afChgHankaku(apCtlNm)
{
	if (csFuncToHankaku(apCtlNm)==false){return false};
}

//カンマ編集(資本金・年商フォーカス喪失時)
function afChgKingaku(apCtlNm,apidNm,apKingaku)
{
	//数値チェック & カンマ編集
	if (cfFormatNumber(apCtlNm,12,0,1,true)==true){
		if (apCtlNm.value=="NaN"){
			apidNm.innerText=0;					//入力値がブランクの場合、「0」をセット
		}else{
			apidNm.innerText=apCtlNm.value;
		}
	}
	else{
	    apCtlNm.value=0;
	}
}

//Allカンマ編集(onload時、入力リセットボタン押下時)
function afAllChgKingaku(apidNm1,apidNm2,apKingaku1,apKingaku2)
{
	apidNm1.innerText=cfChgNumToStr(apKingaku1,1);
	apidNm2.innerText=cfChgNumToStr(apKingaku2,1);
}

//Allカンマ削除(更新ボタン・削除ボタン・登録ボタン・複写登録ボタン押下時)
function afAllChgNumeric(apstrKingaku1,apstrKingaku2)
{
	document.frmKakunin.txtShihon.value=cfChgStrToNum(apstrKingaku1);
	document.frmKakunin.txtNensyo.value=cfChgStrToNum(apstrKingaku2);
}
<% '2006/06/23 Ver 6.6.26 by T.Yoshimura----BEGIN %>
function asResetFunction(apGinkoshitenCd) {
    
    //反映更新初期化処理
	//反映更新ボタンが押下されていた場合のみ実施
    if ((frmKakunin.hidHanei.value == "1") && (frmKakunin.hidBackflg.value != "1")
         && (frmKakunin.hidPhase.value != "2") && (frmKakunin.hidPhase.value != "3")
         && (frmKakunin.hidPhase.value != "4")) {
        btnHanei.style.display = "block";        
    }

	frmKakunin.reset();
    //csChgSecondListValue(
    //	frmKakunin.selShitenCdList
    //	,apGinkoshitenCd
    //	,true
    //	,true
    //	,valShiten
    //	,txtShiten
    //	,cntShiten);
    
	afAllChgKingaku(
		document.frmKakunin.idShihon
		,document.frmKakunin.idNensyo
		,document.frmKakunin.txtShihon.value
		,document.frmKakunin.txtNensyo.value);
	asChgFtpkanrikbn(frmKakunin.selShiireKbn.selectedIndex);
    if ((document.frmKakunin.hidHanei.value == "1") && (document.frmKakunin.hidBackflg.value != "1")) {
        document.frmKakunin.hidHanei.value = "0"; 
    }
    asChgDensiChoboRiyouSettei("<%=agstrKaikakejimeYMD%>");
    asChgKaikakeZandakaKanri();	
    asjOnchangeShokuzaiShoninRouteSetting();
}

// FTP管理詳細設定ボタンの有効無効切替
function asChgFtpkanrikbn(apIdxFtpkanrikbn)
{
	if (frmKakunin.selShiireKbn.options[apIdxFtpkanrikbn].value==1){
		frmKakunin.btnFtpKanri.disabled = false
	} else {
		frmKakunin.btnFtpKanri.disabled = true
	}
}
// FTP管理詳細設定画面の開閉
var subWin
function asOpenFtpSubWin(apintFtpPhase
	,aplngKigyoCd
	,apintKanriPattern
	,apintShiireCstKbn
	,apintShokuzaiKeishiki
	,apintShokuzaiCstKbn
	,apintShiiresakiYusenKbn
	,apintKintaiCstKbn
	,apstrFtpOutPath
	,apstrShiireDataCstTime
	,apstrShokuzaiDataCstTime
	,apstrKintaiDataCstTime
	,apstrFtpPath
	,apstrMailAddr
	,apintTsyKigyoCd
	,apstrTsyKigyo
	,apintTsySelKigyoKbn
	,apstrTsyKigyoFtpPath
	,apintTsyTenpoCd
	,apintTsyTFcCd
	,apstrTsyTenpo
	,apintTsySelTenpoKbn
	,apstrTsyTenpoFtpPath
	,apinthidHyojiKbn) {
	var url;
	var option;

<% 	
'   url = 'pop.asp?hidFtpPhase=' + apintFtpPhase;
'	url = url + '&hidKigyoCd=' + aplngKigyoCd;
'	url = url + '&rdoKanriPattern=' + apintKanriPattern;
'	url = url + '&rdoShiireCstKbn=' + apintShiireCstKbn;
'	url = url + '&rdoShokuzaiKeishiki=' + apintShokuzaiKeishiki;
'	url = url + '&rdoShokuzaiCstKbn=' + apintShokuzaiCstKbn;
'	url = url + '&rdoShiiresakiYusenKbn=' + apintShiiresakiYusenKbn;
'	url = url + '&rdoKintaiCstKbn=' + apintKintaiCstKbn;
'	url = url + '&txtFtpOutPath=' + apstrFtpOutPath;
'	url = url + '&txtShiireDataCstTime=' + apstrShiireDataCstTime;
'	url = url + '&txtShokuzaiDataCstTime=' + apstrShokuzaiDataCstTime;
'	url = url + '&txtKintaiDataCstTime=' + apstrKintaiDataCstTime;
'	url = url + '&txtFtpPath=' + apstrFtpPath;
'	url = url + '&txtMailAddr=' + apstrMailAddr;
'	url = url + '&hidTsyKigyoCd=' + apintTsyKigyoCd;
'	url = url + '&hidTsyKigyo=' + apstrTsyKigyo;
'	url = url + '&hidTsySelKigyoKbn=' + apintTsySelKigyoKbn;
'	url = url + '&hidTsyKigyoFtpPath=' + apstrTsyKigyoFtpPath;
'	url = url + '&hidTsyTenpoCd=' + apintTsyTenpoCd;
'	url = url + '&hidTsyTFcCd=' + apintTsyTFcCd;
'	url = url + '&hidTsyTenpo=' + apstrTsyTenpo;
'	url = url + '&hidTsySelTenpoKbn=' + apintTsySelTenpoKbn;
'	url = url + '&hidTsyTenpoFtpPath=' + apstrTsyTenpoFtpPath;
'	url = url + '&hidHyojiKbn=' + apinthidHyojiKbn;
%>	
	frmFtpSubwin.hidFtpPhase.value = apintFtpPhase;
	frmFtpSubwin.hidKigyoCd.value = aplngKigyoCd;
	frmFtpSubwin.rdoKanriPattern.value = apintKanriPattern;
	frmFtpSubwin.rdoShiireCstKbn.value = apintShiireCstKbn;
	frmFtpSubwin.rdoShokuzaiKeishiki.value = apintShokuzaiKeishiki;
	frmFtpSubwin.rdoShokuzaiCstKbn.value = apintShokuzaiCstKbn;
	frmFtpSubwin.rdoShiiresakiYusenKbn.value = apintShiiresakiYusenKbn;
	frmFtpSubwin.rdoKintaiCstKbn.value = apintKintaiCstKbn;
	frmFtpSubwin.txtFtpOutPath.value = apstrFtpOutPath;
	frmFtpSubwin.txtShiireDataCstTime.value = apstrShiireDataCstTime;
	frmFtpSubwin.txtShokuzaiDataCstTime.value = apstrShokuzaiDataCstTime;
	frmFtpSubwin.txtKintaiDataCstTime.value = apstrKintaiDataCstTime;
	frmFtpSubwin.txtFtpPath.value = apstrFtpPath;
	frmFtpSubwin.txtMailAddr.value = apstrMailAddr;
	frmFtpSubwin.hidTsyKigyoCd.value = apintTsyKigyoCd;
	frmFtpSubwin.hidTsyKigyo.value = apstrTsyKigyo;
	frmFtpSubwin.hidTsySelKigyoKbn.value = apintTsySelKigyoKbn;
	frmFtpSubwin.hidTsyKigyoFtpPath.value = apstrTsyKigyoFtpPath;
	frmFtpSubwin.hidTsyTenpoCd.value = apintTsyTenpoCd;
	frmFtpSubwin.hidTsyTFcCd.value = apintTsyTFcCd;
	frmFtpSubwin.hidTsyTenpo.value = apstrTsyTenpo;
	frmFtpSubwin.hidTsySelTenpoKbn.value = apintTsySelTenpoKbn;
	frmFtpSubwin.hidTsyTenpoFtpPath.value = apstrTsyTenpoFtpPath;
	frmFtpSubwin.hidHyojiKbn.value = apinthidHyojiKbn;
	
	option = 'width=580,height=620,scrollbars=yes';
	option = option + ',toolbar=no,menubar=no';
	option = option + ',status=no,location=no,resizable=yes';
	
	subWin = window.open("",'subWindow',option);
	frmFtpSubwin.submit();
	
}
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}
<% '2006/06/23 Ver 6.6.26 by T.Yoshimura----END %>
function asHaneiFunction(apGinkoshitenCd) {
    if (confirm("反映更新処理を行いますか？")) {
        document.frmKakunin.txtKigyoNm.value = document.frmKakunin.hidKigyoNmSin.value;
        document.frmKakunin.txtKigyoRyaku.value = document.frmKakunin.hidKigyoRyakuSin.value;
        document.frmKakunin.txtKigyoKana.value = document.frmKakunin.hidKigyoKanaSin.value;
        document.frmKakunin.hidHanei.value = "1";
        document.frmKakunin.hidBackflg.value = "0";
        btnHanei.style.display = "none";
    } else {
        return false
    }
}
// 電子帳簿利用設定の有効無効設定
function asChgDensiChoboRiyouSettei(vKaikakeVal)
{
    if (frmKakunin.radDensiChoboRiyouSettei1.checked == true){  //電子帳簿利用設定：利用する
        frmKakunin.radDensiChoboRiyou1.disabled = false
        frmKakunin.radDensiChoboRiyou2.disabled = false
        if (vKaikakeVal != '0000/00/00'){                                  //買掛締年月日：データ有
            frmKakunin.txtDensiChoboStartY.disabled = true
            frmKakunin.selDensiChoboStartM.disabled = true
        } else {
            frmKakunin.txtDensiChoboStartY.disabled = false
            frmKakunin.selDensiChoboStartM.disabled = false
        }
    } else {
        frmKakunin.radDensiChoboRiyou1.disabled = true
        frmKakunin.radDensiChoboRiyou2.disabled = true
        frmKakunin.txtDensiChoboStartY.disabled = true
        frmKakunin.selDensiChoboStartM.disabled = true
    }
}

function asChgKaikakeZandakaKanri()
{
    if ((frmKakunin.radDensiChoboRiyouSettei1.checked == true) && (frmKakunin.radDensiChoboRiyou1.checked == true)){
        frmKakunin.radKaikakeZandakaKanri0.disabled = true
        frmKakunin.radKaikakeZandakaKanri1.disabled = true
        frmKakunin.radKaikakeZandakaKanri1.checked  = true
    } else {
        frmKakunin.radKaikakeZandakaKanri0.disabled = false
        frmKakunin.radKaikakeZandakaKanri1.disabled = false
    }
}

//食材承認ルート設定変更時処理
function asjOnchangeShokuzaiShoninRouteSetting(){
    if ($("input[name=radShokuzaiShoninRouteSetting]:checked").val() == 0) {
        //使用しない
        document.frmKakunin.selShokuzaiShoninRouteSettingdefault.selectedIndex = 0
        frmKakunin.hidShokuzaiShoninRouteSettingdefault.value= "" ;
        $("#selShokuzaiShoninRouteSettingdefault").attr("disabled",true);
    }else{
        //使用する
        $("#selShokuzaiShoninRouteSettingdefault").attr("disabled",false);
        if($("input[name=radShokuzaiShoninRouteSetting]:checked").val() == 1 && frmKakunin.hidShokuzaiShoninRouteSettingCnt.value > 0){
            //1段階承認のみ使用するを選択かつ2段階まで設定された承認ルートが存在する
            alert("食材承認ルートマスタに２段階まで設定されたルートが存在するため変更できません。");
            if($("input[name=hidShokuzaiShoninRouteSettingVal]").val() != 1){
                //変更前の値にチェックを戻す
                $("#radShokuzaiShoninRouteSetting" + $("input[name=hidShokuzaiShoninRouteSettingVal]").val()).attr("checked",true);
                //変更前の値で再度クリックイベント発火
                $("input[name=radShokuzaiShoninRouteSetting]:checked").click();
            }
        }
    }
    //引上げ承認の制御
    if($("input[name=radShokuzaiShoninRouteSetting]:checked").val() == 2){
        //2段階承認まで使用する
        $(".radHikiageShonin").attr("disabled",false);
    }else{
        $(".radHikiageShonin").val(["0"]);
        $(".radHikiageShonin").attr("disabled",true);
    }
    $("input[name=hidShokuzaiShoninRouteSettingVal]").val($("input[name=radShokuzaiShoninRouteSetting]:checked").val());
}

//食材承認関連部品非活性処理
function asjDisabledShokuzaiShonin(){
    //食材承認ルート設定
    $(".radShokuzaiShoninRouteSetting").val(["0"]);
    $(".radShokuzaiShoninRouteSetting").attr("disabled",true);
    //食材承認ルート設定初期値
    document.frmKakunin.selShokuzaiShoninRouteSettingdefault.selectedIndex = 0
    frmKakunin.hidShokuzaiShoninRouteSettingdefault.value= "" ;
    $("#selShokuzaiShoninRouteSettingdefault").attr("disabled",true);
    //引上げ承認機能
    $(".radHikiageShonin").val(["0"]);
    $(".radHikiageShonin").attr("disabled",true);
    //食材承認確認機能
    $(".radShokuzaiShoninCheck").val(["0"]);
    $(".radShokuzaiShoninCheck").attr("disabled",true);
    
}

//-->
</script>
<%
    '銀行セレクトボックスを利用
    Call asIncludeBankSelectHeader("GinkoCdList", false)
    '銀行支店セレクトボックスを利用
    Call asIncludeBankBranchSelectHeader("ShitenCdList", false)
end sub
%>

<%
sub asFiledHTML()
'************************************************************************
'*  関数名      : asFiledHTML
'*  機能概要    : ﾌｨｰﾙﾄﾞ部HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2001/03/16 Ver 001 版数を001とする by 山村
'*              : 2006/06/23 Ver 6.6.26 仕入データ(FTP)作成区分のラベル変更
'*                                      FTP詳細設定機能追加 by T.Yoshimura
'*				: 2007/07/31 Rev 7.7.31 仕入データ抽出機能改善 by 田村
'*				: 2009/10/22 Rev 9.10.22 項目[食の安心情報サービス使用区分][FDB加入区分]追加 by Seike
'*				: 2011/05/16 Rev 11.5.16 申請項目追加対応 by T.Yamamura
'*              : 2011/08/25 Rev 11.8.25 申請項目に" "(スペース)がある場合に反映されないバグ対応 by M.Iiduka
'*              : Rev 12.7.12 FTP食材マスタのCSVフォーマット対応 by tamura
'*              : Rev 17.1.18  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理） by 酒匂
'*              : Rev 17.12.12 No.17_002 [電子帳簿利用設定]・[電子帳簿利用開始年月]・[買掛残高管理]追加 by 矢俣
'*              : Rev 18.10.29 No.18_041  食材マスタ関連機能改修 by松尾み
'*              : Rev 19.3.13 No.18_015 軽減税率対応 項目[適格請求書発行事業者登録番号]追加 by田原
'************************************************************************
	'HTML作成
Dim apstrSelected(31)	'選択用配列
Dim i
Dim KigyoNmSinClor
Dim KigyoRyakuSinClor
Dim KigyoKanaSinClor
Dim xIdx

'申請項目文字色判定
    '企業名称(申)
    if (StrComp(agstrKigyoNmSin,agstrKigyoNm) <> 0) then
		KigyoNmSinClor = "#ff0000"
	else
		KigyoNmSinClor = "#000000"
	end if
	
    '企業略称(申)
    if (StrComp(agstrKigyoRyakuSin,agstrKigyoRyaku) <> 0) then
		KigyoRyakuSinClor = "#ff0000"
	else
		KigyoRyakuSinClor = "#000000"
	end if

    '企業カナ名称(申)
    if (StrComp(agstrKigyoKanaSin,agstrKigyoKana) <> 0) then
		KigyoKanaSinClor = "#ff0000"
	else
		KigyoKanaSinClor = "#000000"
	end if
    
%>
    <% if (agstrKigyoCdSin <> "" and (agintPhase <> 2 and agintPhase <> 3 and agintPhase <> 4)) then %>
		<tr height="27px">
			<td nowrap bgcolor="FFCD35"><font color="red">企業名称(申)</font></td>
			<td nowrap>
				&nbsp;<label><font color="<% = KigyoNmSinClor %>"><% = agstrKigyoNmSin %></font></label>
				<input type="hidden" name="hidKigyoNmSin" value="<% = agstrKigyoNmSin %>">
				</td></tr>
    <% end if %>
		<tr height="27px">
			<td nowrap><font color="white">企業名称</font></td>
			<td nowrap>
				<input name="txtKigyoNm" value="<% = agstrKigyoNm %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
    <% if (agstrKigyoCdSin <> "" and (agintPhase <> 2 and agintPhase <> 3 and agintPhase <> 4)) then %>
		<tr height="27px">
			<td nowrap bgcolor="FFCD35"><font color="red">企業略称(申)</font></td>
			<td nowrap>
				&nbsp;<label><font color="<% = KigyoRyakuSinClor %>"><% = agstrKigyoRyakuSin %></font></label>
				<input type="hidden" name="hidKigyoRyakuSin" value="<% = agstrKigyoRyakuSin %>">
				</td></tr>
    <% end if %>
		<tr height="27px">
			<td nowrap><font color="white">企業略称</font></td>
			<td nowrap>
				<input name="txtKigyoRyaku" value="<% = agstrKigyoRyaku %>" style="HEIGHT: 22px; WIDTH: 170px" maxlength="30">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
    <% if (agstrKigyoCdSin <> "" and (agintPhase <> 2 and agintPhase <> 3 and agintPhase <> 4)) then %>
		<tr height="27px">
			<td nowrap bgcolor="FFCD35"><font color="red">企業カナ名称(申)</font></td>
			<td nowrap> 
				&nbsp;<label><font color="<% = KigyoKanaSinClor %>"><% = agstrKigyoKanaSin %></font></label>
				<input type="hidden" name="hidKigyoKanaSin" value="<% = agstrKigyoKanaSin %>">
				</td></tr>
    <% end if %>
		<tr height="27px">
			<td nowrap><font color="white">企業カナ名称</font></td>
			<td nowrap> 
				<input name="txtKigyoKana" value="<% = agstrKigyoKana %>" style="HEIGHT: 22px; WIDTH: 170px" maxlength="30">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">代表者名</font></td>
			<td nowrap>
				<input name="txtDaihyoNm" value="<% = agstrDaihyoNm %>" style="HEIGHT: 22px; WIDTH: 130px" maxlength="20">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">所在地郵便番号</font></td>
			<td nowrap>
				<input name="txtPostNo" value="<% = agstrPostNo %>" style="HEIGHT: 22px; WIDTH: 80px" maxlength="8">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(例) 999-9999</td></tr>
		<tr height="27px">
			<td nowrap><font color="white">所在地１</font></td>
			<td nowrap>
				<input name="txtAddress1Nm" value="<% = agstrAddress1Nm %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">所在地２</font></td>
			<td nowrap>
				<input name="txtAddress2Nm" value="<% = agstrAddress2Nm %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50"></td></tr>       
		<tr height="27px">
			<td nowrap><font color="white">電話番号</font></td>
			<td nowrap>
				<input name="txtTelNo" value="<% = agstrTelNo %>" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(例) 999-999-9999</td></tr>
		<tr height="27px">
			<td nowrap><font color="white">FAX番号</font></td>
			<td nowrap>
				<input name="txtFaxNo" value="<% = agstrFaxNo %>" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(例) 999-999-9999</td></tr>
		<tr height="27px">
			<td nowrap><font color="white">資本金</font></td>
			<td nowrap>
				<input id="idShihon" name="txtShihon" value="<% = aglngShihon %>" style="text-align:right;HEIGHT: 22px; WIDTH: 120px" maxlength="15"
				onblur="afChgHankaku(document.frmKakunin.txtShihon);
				afChgKingaku(document.frmKakunin.txtShihon,idShihon,document.frmKakunin.txtShihon.value);">(円)</td></tr>
		<tr height="27px">
			<td nowrap><font color="white">年商</font></td>
			<td nowrap>
				<input id="idNensyo" name="txtNensyo" value="<% = aglngNensyo %>" style="text-align:right;HEIGHT: 22px; WIDTH: 120px" maxlength="15"
				onblur="afChgHankaku(document.frmKakunin.txtNensyo);
				afChgKingaku(document.frmKakunin.txtNensyo,idNensyo,document.frmKakunin.txtNensyo.value);">(円)</td></tr>
		<tr height="27px">
			<td nowrap><font color="white">従業員数</font></td>
			<td nowrap>
				<input name="txtJyugyoin" value="<% = aglngJyugyoin %>" style="text-align:right" style="HEIGHT: 22px; WIDTH: 80px" maxlength="7"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">ASP担当窓口</font></td>
			<td nowrap>
				<input name="txtAspTantou" value="<% = agstrAspTantou %>" style="HEIGHT: 22px; WIDTH: 130px" maxlength="20">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(氏名)</td></tr>
		<tr height="27px">
			<td nowrap><font color="white">ASP担当窓口連絡先</font></td>
			<td nowrap>
				<input name="txtAspRenrakusaki" value="<% = agstrAspRenrakusaki %>" style="HEIGHT: 22px; WIDTH: 100px" maxlength="13">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(例) 999-999-9999</td></tr>
		<tr height="27px">
			<td nowrap><font color="white">ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
			<td nowrap>
				<input name="txtAspMail" value="<% = agstrAspMail %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">ASP担当窓口副窓口</font></td>
			<td nowrap>
				<input name="txtAspSubTantou" value="<% = agstrAspSubTantou %>" style="HEIGHT: 22px; WIDTH: 130px" maxlength="20">(氏名)</td></tr>
		<tr height="27px">
			<td nowrap><font color="white">ASP担当窓口副窓口連絡先</font></td>
			<td nowrap>
				<input name="txtAspSubRenrakusaki" value="<% = agstrAspSubRenrakusaki %>" style="HEIGHT: 22px; WIDTH: 100px" maxlength="13">(例) 999-999-9999</td></tr>
		<tr height="27px">
			<td nowrap><font color="white">ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
			<td nowrap>
				<input name="txtAspSubMail" value="<% = agstrAspSubMail %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">取引銀行</font></td>
			<td nowrap>
				<select size="1" id="GinkoCdList" name="selGinkoCdList" style="HEIGHT: 22px; WIDTH: 270px" onchange="afSetEtc();">
				<input type="hidden" id="GinkoCdList_InitValue"          value="<% = aglngGinkoCd %>">
<%
	'call csMakeList(agstrGinkoData,0,1,aglngGinkoCd,true,aglngTotalData)
%>
				</select>
				<input type="hidden" name="hidGinkoNm"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">取引銀行支店</font></td>
			<td nowrap>
				<select size="1" id="ShitenCdList" name="selShitenCdList" style="HEIGHT: 22px; WIDTH: 270px"></select>
				<input type="hidden" id="ShitenCdList_InitValue"          value="<% = aglngGinkoshitenCd %>">
				<input type="hidden" id="ShitenCdList_FlagNoSelect"       value="2">
				<input type="hidden" id="ShitenCdList_idGinkoSelect"      value="GinkoCdList">
                <input type="hidden" name="hidShitenNm"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">預金種別</font></td>
			<td nowrap>
				<select size="1" name="selYokinList" style="HEIGHT: 22px; WIDTH: 80px">
<%
	erase apstrSelected '配列削除
	apstrSelected(aglngselYokinList)="selected"
%>					<option value="0" <%=apstrSelected(0)%>>普通</option>
					<option value="1" <%=apstrSelected(1)%>>当座</option>
					<option value="9" <%=apstrSelected(9)%>>選択なし</option>
				</select>
				<input type="hidden" name="hidYokinNm"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">口座番号</font></td>
			<td nowrap>
				<div id="idKouza">
				<input name="txtKouzaNo" value="<% = agstrKouzaNo %>" style="HEIGHT: 22px; WIDTH: 80px" maxlength="7"></div></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">口座名</font></td>
			<td nowrap>
				<div id="idKouzaNm">
				<input name="txtKouzaNm" value="<% = agstrKouzaNm %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50"></div></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">決算月</font></td>
			<td nowrap>
				<select size="1" name="selKessanMList" style="HEIGHT: 22px; WIDTH: 55px">
					<%
	for aglngCnt=1 to 12
		if aglngCnt = cint(aglngselKessanMList) then
			%><option value="<%=aglngCnt%>" selected><%=aglngCnt%></option><%
		else
			%><option value="<%=aglngCnt%>"><%=aglngCnt%></option><%
		end if
	next
%>
				</select>&nbsp;&nbsp;
<%	if (cint(agintNendo) <> 1) then				
%>				<label for="radNendo1">
					<input type="radio" name="radNendo" id="radNendo1" value="0" checked>開始年
				</label>
				<label for="radNendo2">
					<input type="radio" name="radNendo" id="radNendo2" value="1">終了年
				</label>
<%	else
%>				<label for="radNendo1">
					<input type="radio" name="radNendo" id="radNendo1" value="0">開始年
				</label>
				<label for="radNendo2">
					<input type="radio" name="radNendo" id="radNendo2" value="1" checked>終了年
				</label>
<%	end if
%>				
			</td>
		</tr>
		<tr height="27px">
			<td nowrap><font color="white">決算日</font></td>
			<td nowrap>
				<select size="1" name="selKessanDList" style="HEIGHT: 22px; WIDTH: 55px">
					<%
	if 99 = cint(aglngselKessanDList) then
		for aglngCnt=1 to 27
			%><option value="<%=aglngCnt%>"><%=aglngCnt%></option><%
		next
		%><option value="99" selected>月末</option><%
	else
		for aglngCnt=1 to 27
			if aglngCnt = cint(aglngselKessanDList) then
				%><option value="<%=aglngCnt%>" selected><%=aglngCnt%></option><%
			else
				%><option value="<%=aglngCnt%>"><%=aglngCnt%></option><%
			end if
		next
		%><option value="99">月末</option><%
	end if
%>
				</select>&nbsp;&nbsp;
<% if (cint(agintGetudo) <> 1) then
%>				<label for="radGetudo1">
					<input type="radio" name="radGetudo" id="radGetudo1" value="0" checked>開始月
				</label>
				<label for="radGetudo2">
					<input type="radio" name="radGetudo" id="radGetudo2" value="1">終了月
				</label>
<% else
%>				<label for="radGetudo1">
					<input type="radio" name="radGetudo" id="radGetudo1" value="0">開始月
				</label>
				<label for="radGetudo2">
					<input type="radio" name="radGetudo" id="radGetudo2" value="1" checked>終了月
				</label>
<% end if
%>				<input type="hidden" name="hidKessanDNm">
			</td>
		</tr>
		
<%'		<!--<tr height="27px"> 
		'	<td bgcolor="<% = MASTER_TABLE_TITLE %><%'"><font color="white">発注締時間１</font></td>
		'	<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %><%'">
		'		<input name="txtHattyu1" value="<% = agstrHattyu1 %><%'" style="HEIGHT: 22px; WIDTH: 80px" maxlength="5">
		'		<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(例) 00:00</td></tr>
		'<tr height="27px">
		'	<td bgcolor="<% = MASTER_TABLE_TITLE %><%'"><font color="white">発注締時間２</font></td>
		'	<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %><%'">
		'		<input name="txtHattyu2" value="<% = agstrHattyu2 %><%'" style="HEIGHT: 22px; WIDTH: 80px" maxlength="5">
		'		(例) 08:00</td></tr>
		'<tr height="27px">
		'	<td bgcolor="<% = MASTER_TABLE_TITLE %><%'"><font color="white">発注締時間３</font></td>
		'	<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %><%'">
		'		<input name="txtHattyu3" value="<% = agstrHattyu3 %><%'" style="HEIGHT: 22px; WIDTH: 80px" maxlength="5">
		'		(例) 12:00</td></tr>
		'<tr height="27px">
		'	<td bgcolor="<% = MASTER_TABLE_TITLE %><%'"><font color="white">発注締時間４</font></td>
		'	<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %><%'">
		'		<input name="txtHattyu4" value="<% = agstrHattyu4 %><%'" style="HEIGHT: 22px; WIDTH: 80px" maxlength="5">
		'		(例) 18:00</td></tr>-->
%>		<tr height="27px">
			<td nowrap><font color="white">締日</font></td>
			<td nowrap>
				<select size="1" name="selShimeList" style="HEIGHT: 22px; WIDTH: 55px">
					<%
	if 99 = cint(aglngShime) then
		for aglngCnt=1 to 27
			%><option value="<%=aglngCnt%>"><%=aglngCnt%></option><%
		next
		%><option value="99" selected>月末</option><%
	else
		for aglngCnt=1 to 27
			if aglngCnt = cint(aglngShime) then
				%><option value="<%=aglngCnt%>" selected><%=aglngCnt%></option><%
			else
				%><option value="<%=aglngCnt%>"><%=aglngCnt%></option><%
			end if
		next
		%><option value="99">月末</option><%
	end if
%>
				</select>
				<input type="hidden" name="hidShimeNm"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">支払サイト</font></td>
			<td nowrap>
				<select size="1" name="selShiharaiList" style="HEIGHT: 22px; WIDTH: 80px">
<%
	erase apstrSelected '配列削除
	apstrSelected(aglngShiharai)="selected"
%>					<option value="0" <%=apstrSelected(0)%>>当月</option>
					<option value="1" <%=apstrSelected(1)%>>翌月</option>
					<option value="2" <%=apstrSelected(2)%>>翌々月</option>
					<option value="3" <%=apstrSelected(3)%>>3ヶ月後</option>
					<option value="4" <%=apstrSelected(4)%>>4ヶ月後</option>
					<option value="5" <%=apstrSelected(5)%>>5ヶ月後</option>
					<option value="6" <%=apstrSelected(6)%>>6ヶ月後</option>
					<option value="7" <%=apstrSelected(7)%>>7ヶ月後</option>
					<option value="8" <%=apstrSelected(8)%>>8ヶ月後</option>
					<option value="9" <%=apstrSelected(9)%>>9ヶ月後</option>
				</select>
				<input type="hidden" name="hidShiharaiNm"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">支払日</font></td>
			<td nowrap>
				<select size="1" name="selShiharaiDList" style="HEIGHT: 22px; WIDTH: 55px">
					<%
	if 99 = cint(aglngShiharaiD) then
		for aglngCnt=1 to 27
			%><option value="<%=aglngCnt%>"><%=aglngCnt%></option><%
		next
		%><option value="99" selected>月末</option><%
	else
		for aglngCnt=1 to 27
			if aglngCnt = cint(aglngShiharaiD) then
			%><option value="<%=aglngCnt%>" selected><%=aglngCnt%></option><%
			else
			%><option value="<%=aglngCnt%>"><%=aglngCnt%></option><%
			end if
		next
		%><option value="99">月末</option><%
	end if
%>
				</select>
				<input type="hidden" name="hidShiharaiDNm"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">支払方法</font></td>
			<td nowrap>
				<select size="1" name="selShiharaihouList" style="HEIGHT: 22px; WIDTH: 80px">
<%
	erase apstrSelected '配列削除
	apstrSelected(aglngShiharaihou)="selected"
%>					<option value="0" <%=apstrSelected(0)%>>振込</option>
					<option value="1" <%=apstrSelected(1)%>>現金</option>
					<option value="2" <%=apstrSelected(2)%>>小切手</option>
					<option value="3" <%=apstrSelected(3)%>>手形</option>
					<option value="4" <%=apstrSelected(4)%>>相殺</option>
				</select>
				<input type="hidden" name="hidShiharaihouNm"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">合計端数桁数(伝票明細)</font></td>
			<td nowrap>
				<select size="1" name="selHasuuketaList" style="HEIGHT: 22px; WIDTH: 80px">
<%
	erase apstrSelected '配列削除
	apstrSelected(aglngHasuuketa)="selected"
%>					<option value="1" <%=apstrSelected(1)%>>1円</option>
					<option value="2" <%=apstrSelected(2)%>>10円</option>
					<option value="3" <%=apstrSelected(3)%>>100円</option>
				</select>
				<input type="hidden" name="hidHasuuketaNm"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">合計端数処理区分(伝票明細)</font></td>
			<td nowrap>
				<select size="1" name="selHasuusyoriList" style="HEIGHT: 22px; WIDTH: 80px">
<%
	erase apstrSelected '配列削除
	apstrSelected(aglngHasuusyori)="selected"
%>					<option value="0" <%=apstrSelected(0)%>>切捨て</option>
					<option value="1" <%=apstrSelected(1)%>>四捨五入</option>
					<option value="2" <%=apstrSelected(2)%>>切上げ</option>
				</select>
				<input type="hidden" name="hidHasuusyoriNm"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">消費税区分(伝票金額)</font></td>
			<td nowrap>
				<select size="1" name="selZeiList" style="HEIGHT: 22px; WIDTH: 80px">
<%
erase apstrSelected '配列削除
apstrSelected(aglngZeiKbn)="selected"
%>					<option value="0" <%=apstrSelected(0)%>>外税</option>
					<option value="1" <%=apstrSelected(1)%>>内税</option>
					<option value="2" <%=apstrSelected(2)%>>非課税</option>
				</select>
				<input type="hidden" name="hidZeiNm"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">消費税計算区分(伝票金額)</font></td>
			<td nowrap>
				<select size="1" name="selZeikeisanList" style="HEIGHT: 22px; WIDTH: 80px">
<%
erase apstrSelected '配列削除
apstrSelected(aglngZeiKeisanKbn)="selected"
%>					<option value="0" <%=apstrSelected(0)%>>請求</option>
					<option value="1" <%=apstrSelected(1)%>>伝票</option>
				</select>
				<input type="hidden" name="hidZeikeisanNm"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">消費税端数桁数(伝票金額)</font></td>
			<td nowrap>
				<select size="1" name="selZeiketaList" style="HEIGHT: 22px; WIDTH: 80px">
<%
erase apstrSelected '配列削除
apstrSelected(aglngZeiHasuuketa)="selected"
%>					<option value="1" <%=apstrSelected(1)%>>1円</option>
					<option value="2" <%=apstrSelected(2)%>>10円</option>
					<option value="3" <%=apstrSelected(3)%>>100円</option>
				</select>
				<input type="hidden" name="hidZeiketaNm"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">消費税端数処理区分(伝票金額)</font></td>
			<td nowrap>
				<select size="1" name="selZeisyoriList" style="HEIGHT: 22px; WIDTH: 80px">
<%
erase apstrSelected '配列削除
apstrSelected(aglngZeiHasuusyori)="selected"
%>					<option value="0" <%=apstrSelected(0)%>>切捨て</option>
					<option value="1" <%=apstrSelected(1)%>>四捨五入</option>
					<option value="2" <%=apstrSelected(2)%>>切上げ</option>
				</select>
				<input type="hidden" name="hidZeisyoriNm"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">仕入開始伝票番号</font></td>
			<td nowrap>
				<input name="txtShiireKaishiNo" value="<% = aglngShiireKaishiNo %>"
				 style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="8">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">仕入終了伝票番号</font></td>
			<td nowrap>
				<input name="txtShiireSyuryoNo" value="<% = aglngShiireSyuryoNo %>"
				 style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="8">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">仕入最終伝票番号</font></td>
<%	if agintPhase=0 or agintPhase=1 or agintPhase=7 then
%>			<td nowrap width="80px" align="right" style="padding-right: 320px;">
				<% = aglngShiireSaisyuNo %>
				<input type="hidden" name="txtShiireSaisyuNo" value="<% = aglngShiireSaisyuNo %>">
			</td></tr>
<%	else
%>			<td nowrap>
				<input name="txtShiireSaisyuNo" value="<% = aglngShiireSaisyuNo %>"
				 style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="8">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
<%	end if
%>		<tr height="27px">
			<td nowrap><font color="white">支払開始伝票番号</font></td>
			<td nowrap>
				<input name="txtShiharaiKaishiNo" value="<% = aglngShiharaiKaishiNo %>"
				 style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="8">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">支払終了伝票番号</font></td>
			<td nowrap>
				<input name="txtShiharaiSyuryoNo" value="<% = aglngShiharaiSyuryoNo %>"
				 style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="8">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">支払最終伝票番号</font></td>
<%	if agintPhase=0 or agintPhase=1 or agintPhase=7 then
%>			<td nowrap width="80px" align="right" style="padding-right: 320px;">
				<% = aglngShiharaiSaisyuNo %>
				<input type="hidden" name="txtShiharaiSaisyuNo" value="<% = aglngShiharaiSaisyuNo %>">
			</td></tr>
<%	else
%>			<td nowrap>
				<input name="txtShiharaiSaisyuNo" value="<% = aglngShiharaiSaisyuNo %>"
				 style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="8">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
<%	end if
%>		<tr height="27px">
			<td nowrap><font color="white">単価訂正区分</font></td>
			<td nowrap>
				<select size="1" name="selTankaList" style="HEIGHT: 22px;">
<%
	erase apstrSelected '配列削除
	apstrSelected(aglngselTankaList)="selected"
%>					<option value="0" <%=apstrSelected(0)%>>店舗修正可</option>
					<option value="1" <%=apstrSelected(1)%>>店舗修正不可</option>
				</select>
				<input type="hidden" name="hidTankaNm"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">売掛開始伝票番号</font></td>
			<td nowrap>
				<input name="txtUrikakeKaishiNo" value="<% = aglngUrikakeKaishiNo %>"
				 style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="8">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">売掛終了伝票番号</font></td>
			<td nowrap>
				<input name="txtUrikakeSyuryoNo" value="<% = aglngUrikakeSyuryoNo %>"
				 style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="8">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">売掛最終伝票番号</font></td>
<%	if agintPhase=0 or agintPhase=1 or agintPhase=7 then
%>			<td nowrap width="80px" align="right" style="padding-right: 320px;">
				<% = aglngUrikakeSaisyuNo %>
				<input type="hidden" name="txtUrikakeSaisyuNo" value="<% = aglngUrikakeSaisyuNo %>">
			</td></tr>
<%	else
%>			<td nowrap>
				<input name="txtUrikakeSaisyuNo" value="<% = aglngUrikakeSaisyuNo %>"
				 style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="8">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
<%	end if
'		<!--<tr height="27px">
			'<td bgcolor="<% = MASTER_TABLE_TITLE %><%'"><font color="white">週初日</font></td>
			'<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %><%'">
			'	<select size="1" name="selSyusyonichiList_Month" style="HEIGHT: 22px;"
			'	onchange="selSyusyonichiList.value = selSyusyonichiList_Month.value + '/' + selSyusyonichiList_Day.value">
			'	<%
			'	erase apstrSelected '配列削除
			'	if cstr(agstrSyuSyonichi) = "" then
			'		apstrSelected(1)="selected"
			'	else
			'		apstrSelected(cint(left(agstrSyuSyonichi,2)))="selected"
			'	end if
			'	for i=1 to 12
			'	%><%'
			'		<option value="<%=right("0" & i,2)%><%'" <%=apstrSelected(i)%><%'><%=right("0" & i,2)%><%'</option>
			'	<%next%><%'
			'	</select>月
			'	<select size="1" name="selSyusyonichiList_Day" style="HEIGHT: 22px;"
			'	onchange="selSyusyonichiList.value = selSyusyonichiList_Month.value + '/' + selSyusyonichiList_Day.value">
			'	<%
			'	erase apstrSelected '配列削除
			'	if cstr(agstrSyuSyonichi) = "" then
			'		apstrSelected(1)="selected"
			'	else
			'		apstrSelected(cint(right(agstrSyuSyonichi,2)))="selected"
			'	end if
			'	for i=1 to 31
			'	%><%'
			'		<option value="<%=right("0" & i,2)%><%'" <%=apstrSelected(i)%><%'><%=right("0" & i,2)%><%'</option>
			'	<%next%><%'
			'	</select>日<input type="hidden" name="selSyusyonichiList"></td></tr>-->
%>		<tr height="27px">
			<td nowrap><font color="white">週初曜日</font></td>
			<td nowrap>
				<select size="1" name="selSyuSyoyoubiList" style="HEIGHT: 22px; WIDTH: 60px;"
				 onchange="hidSyuSyoyoubiList_Nm.value=selSyuSyoyoubiList.options[selSyuSyoyoubiList.selectedIndex].text;">
<%
	erase apstrSelected '配列削除
	if aglngSyuSyoyoubi = "" then
		apstrSelected(1)="selected"
	else
		apstrSelected(aglngSyuSyoyoubi)="selected"
	end if
%>					<option value="1" <%=apstrSelected(1)%>>日曜</option>
					<option value="2" <%=apstrSelected(2)%>>月曜</option>
					<option value="3" <%=apstrSelected(3)%>>火曜</option>
					<option value="4" <%=apstrSelected(4)%>>水曜</option>
					<option value="5" <%=apstrSelected(5)%>>木曜</option>
					<option value="6" <%=apstrSelected(6)%>>金曜</option>
					<option value="7" <%=apstrSelected(7)%>>土曜</option>
				</select>
				<input type="hidden" name="hidSyuSyoyoubiList_Nm"></td></tr>
		<tr height="27px">
<% '2006/06/20 Ver 6.6.26 by T.Yoshimura----MODIFY
' 仕入ﾃﾞｰﾀ(FTP)作成区分 => FTP管理区分
' 不要 => しない
' 作成 => する
%>			<td nowrap><font color="white">FTP管理区分</font></td>
			<td nowrap>
				<table width="100%" style="border-collapse: collapse;">
				<tr>
					<td width="80%">
						<select size="1" name="selShiireKbn" style="HEIGHT: 22px; WIDTH: 60px;"
						 onchange="asChgFtpkanrikbn(selShiireKbn.selectedIndex);">
<%
	erase apstrSelected '配列削除
	apstrSelected(aglngShiireKbn)="selected"
%>							<option value="0" <%=apstrSelected(0)%>>しない</option>
							<option value="1" <%=apstrSelected(1)%>>する</option>
						</select>
					</td>
					<td>
<% '2006/06/23 Ver 6.6.26 by T.Yoshimura----BEGIN
	Dim apintFtpPhase
	if agintPhase=2 or agintPhase=3 or agintPhase=4 then
		' 新規登録時
		apintFtpPhase = 0
	else
		' 更新時
		apintFtpPhase = 1
	end if
%>						<input type="button" name="btnFtpKanri" align="right" style="HEIGHT: 20px;WIDTH: 80px;"
						 value="詳細設定" onclick="asOpenFtpSubWin(<% =apintFtpPhase %>
							,txtKigyoCd.value
							,hidKanriPattern.value
							,hidShiireCstKbn.value
							,hidShokuzaiKeishiki.value
							,hidShokuzaiCstKbn.value
							,hidShiiresakiYusenKbn.value
							,hidKintaiCstKbn.value
							,hidDefFtpPath.value
							,hidShiireDataCstTime.value
							,hidShokuzaiDataCstTime.value
							,hidKintaiDataCstTime.value
							,hidFtpPath.value
							,hidMailAddr.value
							,hidTsyKigyoCd.value
							,hidTsyKigyo.value
							,hidTsySelKigyoKbn.value
							,hidTsyKigyoFtpPath.value
							,hidTsyTenpoCd.value
							,hidTsyTFcCd.value
							,hidTsyTenpo.value
							,hidTsySelTenpoKbn.value
							,hidTsyTenpoFtpPath.value
							,hidHyojiKbn.value);" disabled>
<% '2006/06/23 Ver 6.6.26 by T.Yoshimura----END
%>					</td>
				</tr>
				</table>
				<input type="hidden" name="hidShiireKbnNm">
<% '2006/06/23 Ver 6.6.26 by T.Yoshimura----BEGIN
				
%>	
				<input type="hidden" name="hidKanriPattern" value="<% =agintKanriPattern %>">
				<input type="hidden" name="hidShiireCstKbn" value="<% =agintShiireCstKbn %>">
				<input type="hidden" name="hidShokuzaiKeishiki" value="<% =agintShokuzaiKeishiki %>">
				<input type="hidden" name="hidShokuzaiCstKbn" value="<% =agintShokuzaiCstKbn %>">
				<input type="hidden" name="hidShiiresakiYusenKbn" value="<% =agintShiiresakiYusenKbn %>">
				<input type="hidden" name="hidKintaiCstKbn" value="<% =agintKintaiCstKbn %>">
				<input type="hidden" name="hidFtpOutPath" value="<% =replace(request("hidFtpOutPath"),"\\","\")%>">
				<input type="hidden" name="hidShiireDataCstTime" value="<% =agstrShiireDataCstTime %>">
				<input type="hidden" name="hidShokuzaiDataCstTime" value="<% =agstrShokuzaiDataCstTime %>">
				<input type="hidden" name="hidKintaiDataCstTime" value="<% =agstrKintaiDataCstTime %>">
				<input type="hidden" name="hidFtpPath" value="<% =agstrFtpPath %>">
				<input type="hidden" name="hidMailAddr" value="<% =agstrMailAddr %>">
				<input type="hidden" name="hidSelKigyo" value="<% =request("hidSelKigyo") %>">
				<input type="hidden" name="hidSelKigyoCd" value="<% =request("hidSelKigyoCd") %>">
				<input type="hidden" name="hidSelTenpo" value="<% =request("hidSelTenpo") %>">
				<input type="hidden" name="hidSelTenpoCd" value="<% =request("hidSelTenpoCd") %>">
				<input type="hidden" name="hidSelTenpoFCd" value="<% =request("hidSelTenpoFCd") %>">
				<input type="hidden" name="hidTsyKigyoCd" value="<% =agintTsyKigyoCd%>">
				<input type="hidden" name="hidTsyKigyo" value="<% =agstrTsyKigyo%>">
				<input type="hidden" name="hidTsySelKigyoKbn" value="<% =agintTsySelKigyoKbn%>">
				<input type="hidden" name="hidTsyKigyoFtpPath" value="<% =agstrTsyKigyoFtpPath%>">
				<input type="hidden" name="hidTsyTenpoCd" value="<% =agintTsyTenpoCd%>">
				<input type="hidden" name="hidTsyTFcCd" value="<% =agintTsyTFcCd%>">
				<input type="hidden" name="hidTsyTenpo" value="<% =agstrTsyTenpo%>">
				<input type="hidden" name="hidTsySelTenpoKbn" value="<% =agintTsySelTenpoKbn%>">
				<input type="hidden" name="hidTsyTenpoFtpPath" value="<% =Replace(agstrTsyTenpoFtpPath,"\","\\")%>">
				<input type="hidden" name="hidDefKigyoCd" value="<% =agintDefKigyoCd%>">
				<input type="hidden" name="hidDefKigyo" value="<% =agstrDefKigyo%>">
				<input type="hidden" name="hidDefKigyoFtpPath" value="<% =agstrDefKigyoFtpPath%>">
				<input type="hidden" name="hidDefTenpoCd" value="<% =agintDefTenpoCd%>">
				<input type="hidden" name="hidDefTenpo" value="<% =agstrDefTenpo%>">
				<input type="hidden" name="hidDefTenpoFtpPath" value="<% =agstrDefTenpoFtpPath%>">
				<input type="hidden" name="hidDefFtpPath" value="<% =afRequestToStr("hidDefFtpPath",agstrDefFtpPath)%>">
				<input type="hidden" name="hidchkPathK" value="<% =Request("hidchkPathK")%>">
				<input type="hidden" name="hidchkPathTK" value="<% =Request("hidchkPathTK")%>">
				<input type="hidden" name="hidchkPathTT" value="<% =Request("hidchkPathTT")%>">
				<input type="hidden" name="hidHyojiKbn" value="<%=agintHyojiKbn%>">
				<input type="hidden" name="hidDensiChoboRiyouSettei" value="<% = agintDensiChoboRiyouSettei %>">
				<input type="hidden" name="hidDensiChoboRiyou" value="<% = agintDensiChoboRiyou %>">
				<input type="hidden" name="hidKaikakeZandakaKanri" value="<% = agintKaikakeZandakaKanri %>">
				<input type="hidden" name="hidDensiChoboRiyouNenGetsu" value="<% = agstrDensiChoboRiyouNenGetsu %>">
				<input type="hidden" name="hidHanei" value="<% = agintHanei %>">
				<input type="hidden" name="hidKigyoCdSin" value="<% = agstrKigyoCdSin %>">
				<input type="hidden" name="hidBackflg" value="<% = agintBackflg %>">
				
<% '2006/06/23 Ver 6.6.26 by T.Yoshimura----END
                
%>					</td>
			</td>
		</tr>
		<tr height="27px">
			<td nowrap><font color="white">使用食材設定区分</font></td>
			<td nowrap>
				<select size="1" name="selSyokuzaiKbn" style="HEIGHT: 22px; WIDTH: 60px;">
<%
	erase apstrSelected '配列削除
	apstrSelected(aglngSyokuzaiKbn)="selected"
%>					<option value="0" <%=apstrSelected(0)%>>業態</option>
					<option value="1" <%=apstrSelected(1)%>>店舗</option>
					<option value="9" <%=apstrSelected(9)%>>複合</option>
				</select>
				<input type="hidden" name="hidSyokuzaiKbnNm">
			</td>
		</tr>
<%'■Rev9.10.22	add-sta■%>
		<tr height="27px">
			<td nowrap>
				<font color="white">食の安心情報サービス使用区分</font>
			</td>
			<td nowrap>
				<select size="1" name="selFoodInfo" style="HEIGHT: 22px; WIDTH: 80px">
<%
	erase apstrSelected '配列削除
	apstrSelected(agstrFoodInfo)="selected"
%>					<option value="0" <%=apstrSelected(0)%>>不使用</option>
					<option value="1" <%=apstrSelected(1)%>>使用</option>
				</select>
				<input type="hidden" name="hidFoodInfoNm">
			</td>
		</tr>
		<tr height="27px">
			<td nowrap>
				<font color="white">FDB加入区分</font>
			</td>
			<td nowrap>
				<select size="1" name="selFDBJoin" style="HEIGHT: 22px; WIDTH: 80px">
<%
	erase apstrSelected '配列削除
	apstrSelected(agstrFDBJoin)="selected"
%>					<option value="0" <%=apstrSelected(0)%>>未加入</option>
					<option value="1" <%=apstrSelected(1)%>>加入</option>
				</select>
				<input type="hidden" name="hidFDBJoinNm">
			</td>
		</tr>
<%'■by Seike	add-end■%>
		<tr height="27px">
			<td nowrap><font color="white">終了店舗表示期間</font></td>
			<td nowrap>
				<input name="txtEndTenpoPeriod" value="<% = agstrEndTenpoPeriod %>"
				 style="HEIGHT: 22px; WIDTH: 30px;text-align:right" maxlength="3">
				 ヶ月
			</td>
		</tr>
		<tr height="27px">
			<td nowrap><font color="white">業態での食材取扱終了設定</font></td>
			<td nowrap>
<%          If (cint(agstrGyotaiToriatsukai) = 0) then %>
				<label for="radGyotaiToriatsukai1">
					<input type="radio" name="radGyotaiToriatsukai" id="radGyotaiToriatsukai1" value="0" checked>使用しない
				</label>
				<label for="radGyotaiToriatsukai2">
					<input type="radio" name="radGyotaiToriatsukai" id="radGyotaiToriatsukai2" value="1">使用する
				</label>
<%          Else %>
				<label for="radGyotaiToriatsukai1">
					<input type="radio" name="radGyotaiToriatsukai" id="radGyotaiToriatsukai1" value="0">使用しない
				</label>
				<label for="radGyotaiToriatsukai2">
					<input type="radio" name="radGyotaiToriatsukai" id="radGyotaiToriatsukai2" value="1" checked>使用する
				</label>
<%          End If %>
                <input type="hidden" name="hidGyotaiToriatsukaiflg" value="<% = agblnGyotaiToriatsukaiflg %>" />
			</td>
		</tr>
<!--電子帳簿利用設定・電子帳簿利用開始年月・買掛残高管理　追加-->
		<tr height="27px">
			<td nowrap><font color="white">電子帳簿利用設定</font></td>
			<td nowrap>
<%          If Cint(agintDensiChoboRiyouSettei) = 0 then %>
				<label for="radDensiChoboRiyouSettei0" >
					<input type="radio" name="radDensiChoboRiyouSettei" id="radDensiChoboRiyouSettei0" value="0" onclick="asChgDensiChoboRiyouSettei('<%= agstrKaikakejimeYMD%>');asChgKaikakeZandakaKanri();" checked>利用しない
				</label>
				<label for="radDensiChoboRiyouSettei1" >
					<input type="radio" name="radDensiChoboRiyouSettei" id="radDensiChoboRiyouSettei1" value="1" onclick="asChgDensiChoboRiyouSettei('<%= agstrKaikakejimeYMD%>');asChgKaikakeZandakaKanri();">利用する
				</label>
<%          Else%>
				<label for="radDensiChoboRiyouSettei0" >
					<input type="radio" name="radDensiChoboRiyouSettei" id="radDensiChoboRiyouSettei0" value="0" onclick="asChgDensiChoboRiyouSettei('<%= agstrKaikakejimeYMD%>');asChgKaikakeZandakaKanri();" >利用しない
				</label>
				<label for="radDensiChoboRiyouSettei1" >
					<input type="radio" name="radDensiChoboRiyouSettei" id="radDensiChoboRiyouSettei1" value="1" onclick="asChgDensiChoboRiyouSettei('<%= agstrKaikakejimeYMD%>');asChgKaikakeZandakaKanri();"checked>利用する
				</label>
<%          End If %>
                (
<%          If Cint(agintDensiChoboRiyou) = 1 then %>
				<label for="radDensiChoboRiyou1"  >
					<input type="radio" name="radDensiChoboRiyou" id="radDensiChoboRiyou1" value="1" onclick="asChgKaikakeZandakaKanri();" checked>買掛元帳・仕入帳
				</label>
				<label for="radDensiChoboRiyou2">
					<input type="radio" name="radDensiChoboRiyou" id="radDensiChoboRiyou2" value="2" onclick="asChgKaikakeZandakaKanri();">仕入帳のみ
				</label>
<%          ElseIf Cint(agintDensiChoboRiyou) = 2 then %>
				<label for="radDensiChoboRiyou1"  >
					<input type="radio" name="radDensiChoboRiyou" id="radDensiChoboRiyou1" value="1" onclick="asChgKaikakeZandakaKanri();" >買掛元帳・仕入帳
				</label>
				<label for="radDensiChoboRiyou2">
					<input type="radio" name="radDensiChoboRiyou" id="radDensiChoboRiyou2" value="2" onclick="asChgKaikakeZandakaKanri();" checked>仕入帳のみ
				</label>
<%          Else%>
				<label for="radDensiChoboRiyou1"  >
					<input type="radio" name="radDensiChoboRiyou" id="radDensiChoboRiyou1" value="1" onclick="asChgKaikakeZandakaKanri();" checked>買掛元帳・仕入帳
				</label>
				<label for="radDensiChoboRiyou2">
					<input type="radio" name="radDensiChoboRiyou" id="radDensiChoboRiyou2" value="2" onclick="asChgKaikakeZandakaKanri();" >仕入帳のみ
				</label>
<%          End If %>
                )
			</td>
		</tr>
		<tr height="27px">
			<td nowrap><font color="white">電子帳簿利用開始年月</font></td>
			<td nowrap>
                <input type ="text" name="txtDensiChoboStartY" style="width: 37px; height: 22px; text-align: right;" maxlength="4" value="<%= Left(agstrDensiChoboRiyouNenGetsu,4)%>">
                年
				<select size="1" name="selDensiChoboStartM" style="width: 40px; height: 22px;  text-align: right;" >
<%              aglngCnt = ""%>
                    <option value="" ><%=aglngCnt%></option>
<%                  if agstrDensiChoboRiyouNenGetsu <> "" then
                        for aglngCnt=1 to 12
                        	if aglngCnt = cint(right(agstrDensiChoboRiyouNenGetsu,2)) then
		                        %><option value="<%=aglngCnt%>" selected><%=aglngCnt%></option><%
		                    else
		                        %><option value="<%=aglngCnt%>"><%=aglngCnt%></option><%
		                    end if
                        next
                    else%>
<%                      for aglngCnt=1 to 12
		                        %><option value="<%=aglngCnt%>"><%=aglngCnt%></option><%
                        next
                    end if
%>              <input type="hidden" name="hidDensiChoboStartYM" value="<%= agstrDensiChoboRiyouNenGetsu%>">
				</select>
                月
			</td>
		</tr>
		<tr height="27px">
			<td nowrap>
				<font color="white">買掛残高管理</font>
			</td>
			<td nowrap>
<%          If Cint(agintKaikakeZandakaKanri) <> 0 then 
               If Cint(agintDensiChoboRiyouSettei) = 1 and Cint(agintDensiChoboRiyou) = 1 then %>
				<label for="radKaikakeZandakaKanri0" >
					<input type="radio" name="radKaikakeZandakaKanri" id="radKaikakeZandakaKanri0" value="0" disabled>管理しない
				</label>
				<label for="radKaikakeZandakaKanri1" >
					<input type="radio" name="radKaikakeZandakaKanri" id="radKaikakeZandakaKanri1" value="1" checked disabled>管理する
				</label>
<%             Else %>
                <label for="radKaikakeZandakaKanri0" >
					<input type="radio" name="radKaikakeZandakaKanri" id="radKaikakeZandakaKanri0" value="0">管理しない
				</label>
				<label for="radKaikakeZandakaKanri1" >
					<input type="radio" name="radKaikakeZandakaKanri" id="radKaikakeZandakaKanri1" value="1" checked>管理する
				</label>
<%             End If
            Else%>
				<label for="radKaikakeZandakaKanri0" >
					<input type="radio" name="radKaikakeZandakaKanri" id="radKaikakeZandakaKanri0" value="0" checked>管理しない
				</label>
				<label for="radKaikakeZandakaKanri1" >
					<input type="radio" name="radKaikakeZandakaKanri" id="radKaikakeZandakaKanri1" value="1" >管理する
				</label>
<%          End If %>
			</td>
		</tr>
			<input type="hidden" name="hidKaikakejimeYMD" value="<%=agstrKaikakejimeYMD%>">
        <tr height="27px">
			<td nowrap><font color="white">食材承認ルート設定</font></td>
			<td nowrap>
<%          
            erase apstrSelected '配列削除
	        apstrSelected(agintShokuzaiShoninRouteSetting)="checked"
%>
				<label for="radShokuzaiShoninRouteSetting0">
					<input type="radio" name="radShokuzaiShoninRouteSetting" class="radShokuzaiShoninRouteSetting" id="radShokuzaiShoninRouteSetting0" value="0" onclick="asjOnchangeShokuzaiShoninRouteSetting();" <%=apstrSelected(0)%>>使用しない
				</label>
				<label for="radShokuzaiShoninRouteSetting1">
					<input type="radio" name="radShokuzaiShoninRouteSetting" class="radShokuzaiShoninRouteSetting" id="radShokuzaiShoninRouteSetting1" value="1" onclick="asjOnchangeShokuzaiShoninRouteSetting();" <%=apstrSelected(1)%>>1段階承認のみ使用する
				</label>
                <label for="radShokuzaiShoninRouteSetting2">
					<input type="radio" name="radShokuzaiShoninRouteSetting" class="radShokuzaiShoninRouteSetting" id="radShokuzaiShoninRouteSetting2" value="2" onclick="asjOnchangeShokuzaiShoninRouteSetting();" <%=apstrSelected(2)%>>2段階承認まで使用する
				</label>
                <input type="hidden" name="hidShokuzaiShoninRouteSettingVal" value="<% cwStr(agintShokuzaiShoninRouteSetting) %>" >
                <input type="hidden" name="hidShokuzaiShoninRouteSettingflg" value="" >
                <input type="hidden" name="hidShokuzaiShoninRouteSettingCnt" value="<% cwStr(aglngRouteCdCnt) %>" >
			</td>
		</tr>
        <tr height="27px">
			<td nowrap>
				<font color="white">食材承認ルート設定初期値</font>
			</td>
			<td nowrap>
				<select size="1" name="selShokuzaiShoninRouteSettingdefault" id="selShokuzaiShoninRouteSettingdefault" style="HEIGHT: 22px; WIDTH: 270px"
                    onchange="hidShokuzaiShoninRouteSettingdefault.value=selShokuzaiShoninRouteSettingdefault.options[selShokuzaiShoninRouteSettingdefault.selectedIndex].text;
                              hidShokuzaiShoninRouteSettingdefaultCd.value=selShokuzaiShoninRouteSettingdefault.options[selShokuzaiShoninRouteSettingdefault.selectedIndex].value;  ">
                    <% 
                        agstrRouteNm  = ""
                    %>
                    <option><% cwStr(agstrRouteNm) %></option>
                    <% 'DB取得項目から<option>を作成
                        If aglngShokuzaiShoninRouteCnt > 0 Then
                            For xIdx = 0 To aglngShokuzaiShoninRouteCnt - 1
                                agstrRouteNm  = agstrShokuzaiShoninRouteData(1, xIdx)
                                agstrRouteCd  = agstrShokuzaiShoninRouteData(0, xIdx)
                                
                                'キャンセル画面の場合
                                If agstrRouteDefaltCd <> "" Then
                    %>
                                    <option value="<% cwStr(agstrRouteCd) %>" <% cwStr(cfIIf(agstrRouteDefaltCd = CStr(agstrRouteCd),"selected","")) %>><% cwStr(agstrRouteNm) %></option>
                    <%
                                'それ以外
                                Else
                                    If agstrShokuzaiShoninRouteData(2, xIdx) = "1" Then
                                        agstrRouteDefaltNm = agstrRouteNm
                                        agstrRouteDefaltCd = CStr(agstrRouteCd)
                                    End If
                    %>
                                    <option value="<% cwStr(agstrRouteCd) %>" <% cwStr(cfIIf(agstrShokuzaiShoninRouteData(2, xIdx) = "1","selected","")) %>><% cwStr(agstrRouteNm) %></option>
                    <%
                                End If
                            Next
                        End If
                    %>
				</select>
				<input type="hidden" name="hidShokuzaiShoninRouteSettingdefault" value="<% cwStr(agstrRouteDefaltNm) %>">
                <input type="hidden" name="hidShokuzaiShoninRouteSettingdefaultCd" value="<% cwStr(agstrRouteDefaltCd) %>">
			</td>
		</tr>
        <tr height="27px">
			<td nowrap><font color="white">引上げ承認機能</font></td>
			<td nowrap>
<%          
            erase apstrSelected '配列削除
	        apstrSelected(agintHikiageShonin)="checked"
%>
				<label>
					<input type="radio" name="radHikiageShonin" class="radHikiageShonin" id="radHikiageShonin0" value="0" <%=apstrSelected(0)%>>利用しない
				</label>
				<label>
					<input type="radio" name="radHikiageShonin" class="radHikiageShonin" id="radHikiageShonin1" value="1" <%=apstrSelected(1)%>>利用する
				</label>
			</td>
		</tr>
        <tr height="27px">
			<td nowrap><font color="white">食材承認確認機能</font></td>
			<td nowrap>
<%          
            erase apstrSelected '配列削除
	        apstrSelected(agintShokuzaiShoninCheck)="checked"
%>
				<label>
					<input type="radio" name="radShokuzaiShoninCheck" class="radShokuzaiShoninCheck"　id="radShokuzaiShoninCheck1" value="0" <%=apstrSelected(0)%>>使用しない
				</label>
				<label>
					<input type="radio" name="radShokuzaiShoninCheck" class="radShokuzaiShoninCheck"　id="radShokuzaiShoninCheck2" value="1" <%=apstrSelected(1)%>>使用する
				</label>
			</td>
		</tr>
        <tr height="27px">
			<td nowrap><font color="white">適格請求書発行事業者登録番号</font></td>
			<td nowrap>
                &nbsp;<font color="black"><%=INITIALS_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO%></font>
                <input name="txtSeikyusyoHakkouZigyosyaNo" value="<% = agstrSeikyusyoHakkouZigyosyaNo %>"
				 style="HEIGHT: 22px; WIDTH: 115px" maxlength="13">
			</td>
        </tr>
        <tr height="27px">
            <td nowrap><font color="white">食材マスタ自動削除</font></td>
            <td nowrap>
<%          
            erase apstrSelected '配列削除
            apstrSelected(agintUnnecessaryShokuzaiDeleteFlag)="checked"
%>
                <label>
                    <input type="radio" name="radUnnecessaryShokuzaiDeleteFlag" class="radUnnecessaryShokuzaiDeleteFlag" id="radUnnecessaryShokuzaiDeleteFlag1" value="0" <%=apstrSelected(0)%>>使用しない
                </label>
                <label>
                    <input type="radio" name="radUnnecessaryShokuzaiDeleteFlag" class="radUnnecessaryShokuzaiDeleteFlag" id="radUnnecessaryShokuzaiDeleteFlag2" value="1" <%=apstrSelected(1)%>>使用する
                </label>
            </td>
        </tr>
        </table>
	</form>
<script language="JavaScript">
    asChgDensiChoboRiyouSettei('<%=agstrKaikakejimeYMD%>')
    asChgKaikakeZandakaKanri()
    asjOnchangeShokuzaiShoninRouteSetting()
    if(frmKakunin.hidPhase.value == "2" || frmKakunin.hidPhase.value == "3"){
        asjDisabledShokuzaiShonin()
    }

</script>
	
	<%'FTP詳細設定 POPUP用フォーム%>
	<form action="pop.asp" method="post" name="frmFtpSubwin" target="subWindow" onsubmit="return false">
		<input type="hidden" name="hidFtpPhase">
		<input type="hidden" name="hidKigyoCd">
		<input type="hidden" name="rdoKanriPattern">
		<input type="hidden" name="rdoShiireCstKbn">
		<input type="hidden" name="rdoShokuzaiKeishiki">
		<input type="hidden" name="rdoShokuzaiCstKbn">
		<input type="hidden" name="rdoShiiresakiYusenKbn">
		<input type="hidden" name="rdoKintaiCstKbn">
		<input type="hidden" name="txtFtpOutPath">
		<input type="hidden" name="txtShiireDataCstTime">
		<input type="hidden" name="txtShokuzaiDataCstTime">		
		<input type="hidden" name="txtKintaiDataCstTime">
		<input type="hidden" name="txtFtpPath">
		<input type="hidden" name="txtMailAddr">
		<input type="hidden" name="hidTsyKigyoCd">
		<input type="hidden" name="hidTsyKigyo">
		<input type="hidden" name="hidTsySelKigyoKbn">
		<input type="hidden" name="hidTsyKigyoFtpPath">
		<input type="hidden" name="hidTsyTenpoCd">
		<input type="hidden" name="hidTsyTFcCd">
		<input type="hidden" name="hidTsyTenpo">
		<input type="hidden" name="hidTsySelTenpoKbn">
		<input type="hidden" name="hidTsyTenpoFtpPath">
		<input type="hidden" name="hidHyojiKbn">
	</form>		
<%
end sub
%>


<%
Sub asDelHTML()
'************************************************************************
'*  関数名      : Sub asDelHTML()
'*  機能概要    : データ削除時のHTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2001/01/23 Ver 001 版数を001とする  by 田中
'*              : 2006/06/22 Ver 6.6.26 FTP詳細設定機能追加 by T.Yoshimura
'*				: 2007/07/31 Rev 7.7.31 M_FTP抽出条件個別管理追加 by 田村
'*				: 2011/05/17 Rev 11.5.17 M_企業申請 by T.Yamamura
'************************************************************************
Dim agstrTemp	'検索結果格納変数
Dim apintRecCont	'更新レコード件数

on error resume next
	
	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
	objConn.BeginTrans
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_企業からの削除              ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'SQL文作成
	xStr ="delete from M_企業 where 企業CD = " & aglngKigyoCd
	
	'データ削除
	objConn.execute xStr,apintRecCont
	
	if err<>0 then
		call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
		objConn.RollbackTrans
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
'2006/06/22 Ver 6.6.26 by T.Yoshimura----BEGIN
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  D_請求からの削除              ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xStr ="delete from D_請求 where 企業区分=3 AND 企業CD = " & aglngKigyoCd
	objConn.execute xStr,apintRecCont
	if err<>0 then
		call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
		objConn.RollbackTrans
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  D_請求個別からの削除          ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xStr ="delete from D_請求個別 where 企業区分=3 AND 企業CD = " & aglngKigyoCd
	objConn.execute xStr,apintRecCont
	if err<>0 then
		call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
		objConn.RollbackTrans
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_企業修正からの削除          ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xStr ="delete from M_企業修正 where 企業CD = " & aglngKigyoCd
	objConn.execute xStr,apintRecCont
	if err<>0 then
		call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
		objConn.RollbackTrans
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_FTP抽出条件管理からの削除   ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xStr ="delete from M_FTP抽出条件管理 where 企業CD = " & aglngKigyoCd
	objConn.execute xStr,apintRecCont
	if err<>0 then
		call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
		objConn.RollbackTrans
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_FTP企業管理からの削除       ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xStr ="delete from M_FTP企業管理 where 企業CD = " & aglngKigyoCd
	objConn.execute xStr,apintRecCont
	if err<>0 then
		call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
		objConn.RollbackTrans
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_FTP抽出企業管理からの削除   ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xStr ="delete from M_FTP抽出企業管理 where 企業CD = " & aglngKigyoCd
	objConn.execute xStr,apintRecCont
	if err<>0 then
		call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
		objConn.RollbackTrans
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

    '☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_FTP企業管理_新からの削除    ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xStr ="delete from M_FTP企業管理_新 where 企業CD = " & aglngKigyoCd
	objConn.execute xStr,apintRecCont
	if err<>0 then
		call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
		objConn.RollbackTrans
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
		
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_FTP抽出条件個別管理からの削除 ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xStr ="delete from M_FTP抽出条件個別管理 where 企業CD = " & aglngKigyoCd
	objConn.execute xStr,apintRecCont
	if err<>0 then
		call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans
	
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_企業_申請からの削除          ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xStr ="delete from M_企業_申請 where 企業CD = " & aglngKigyoCd
	objConn.execute xStr,apintRecCont
	if err<>0 then
		call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
		
	'削除終了メッセージ表示
	call asDisplayMsg(5)
'2006/06/22 Ver 6.6.26 by T.Yoshimura----END
	
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
    objConn.CommitTrans
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
	
	'データベース接続解除
	call cfCloseDatabase

End sub
%>


<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名      : Sub asTourokuHTML()
'*  機能概要    : データ登録時のHTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2001/01/23 Ver 001 版数を001とする  by 田中
'*              : 2001/06/07 Ver 002 D_請求登録追加   by 林田
'*              : 2006/06/26 Ver 6.6.26 FTP詳細設定機能追加 by T.Yoshimura
'*				: 2007/07/31 Rev 7.7.31 M_FTP抽出条件個別管理追加 by 田村
'*              : Rev 12.7.12 FTP食材マスタのCSVフォーマット対応 by tamura
'*              : Rev 17.12.12 No.17_002 電子帳簿保存(s-559) by 矢俣
'*              : Rev 19.3.13 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号追加 by田原
'************************************************************************
Dim agstrTemp	'検索結果格納変数
Dim apintRecCont	'更新レコード件数
Dim apstrSysDate	'更新日付用
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
Dim apstrJusinSVPath		'受信サーバパス
Dim apstrSousinSVPath		'送信サーバパス
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
Dim xIdx

on error resume next

	if aglngselKessanDList = 99 then	'週初日を計算	2001/11/15	miyagi
		if aglngselKessanMList = 12 then
			agstrSyuSyonichi = "01/01"
		else
			agstrSyuSyonichi = right("00" & cstr(cint(aglngselKessanMList) +1),2) & "/01"
		end if
	else
		agstrSyuSyonichi = right("00" & cstr(aglngselKessanMList),2) & "/" & right("00" & cstr(cint(aglngselKessanDList)+1),2)
	end if
	
	'更新日付取得
	apstrSysDate=cfSetDatetime()
	
	if aglngGinkoCd<>"NOSELECT" then
		'M_銀行存在チェック
		xStr ="select 銀行CD from M_銀行 "
		xStr = xStr & "where 銀行CD = " & aglngGinkoCd
		if cfGetSearchData(xStr,agstrTemp,true) <> SQL_SUCCESS then
			Response.Redirect ("../../common/errorselect.asp?errorCd=2")
			exit sub
		end if
	end if
	
	if aglngGinkoshitenCd<>"NOSELECT" then
		'M_銀行支店存在チェック
		xStr ="select 銀行支店CD from M_銀行支店 "
		xStr = xStr & "where 銀行支店CD = " & aglngGinkoshitenCd
		if cfGetSearchData(xStr,agstrTemp,true) <> SQL_SUCCESS then
			Response.Redirect ("../../common/errorselect.asp?errorCd=2")
			exit sub
		end if
	end if
	
	'データベース接続
	if not(cfConnectDatabase) then
		call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		call asDisplayMsg(99)
		exit sub
	end if
	
	'データ重複チェック
	xStr ="select 企業CD from M_企業 where 企業CD = " & aglngKigyoCd
	objRS.Open xStr,objConn
	
	if err<>0 then
		'メッセージ表示
		call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		call asDisplayMsg(99)
		exit sub
	end if
	
	if objRS.EOF = false then
		'メッセージ表示
		call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		call asDisplayMsg(7)
		call cfCloseDatabase
		exit sub
	end if
	
	objRS.Close
	
'2006/06/23 Ver 6.6.26 by T.Yoshimura----BEGIN
	if CInt(aglngShiireKbn) = 1 then
		if CInt(agintKanriPattern) = 0 or CInt(agintKanriPattern) = 1 then
			'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
			'☆  M_ｺﾝﾄﾛｰﾙからﾃﾞｰﾀ受信ﾌｧｲﾙﾊﾟｽ,ﾃﾞｰﾀ送信ﾌｧｲﾙﾊﾟｽを取得   ☆
			'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
			apstrJusinSVPath=""
			apstrSousinSVPath=""
			xStr = "SELECT ﾃﾞｰﾀ受信ﾌｧｲﾙﾊﾟｽ,ﾃﾞｰﾀ送信ﾌｧｲﾙﾊﾟｽ FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
			objRS.Open xStr,objConn
			if not(objRS.EOF) then
				apstrJusinSVPath = objRS("ﾃﾞｰﾀ受信ﾌｧｲﾙﾊﾟｽ")
				apstrSousinSVPath = objRS("ﾃﾞｰﾀ送信ﾌｧｲﾙﾊﾟｽ")
				objRS.Close
			end if
			if apstrJusinSVPath="" or apstrSousinSVPath="" then
				call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
				call asDisplayMsg(13)
				call cfCloseDatabase
				exit sub
			end if
		end if
	end if
'2006/06/23 Ver 6.6.26 by T.Yoshimura----END
	
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
	objConn.BeginTrans
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_企業への登録                ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xStr = "INSERT INTO M_企業 ("
	xStr = xStr & "企業CD,企業名称,企業略称,企業カナ名称,代表者名,所在地郵便番号,所在地１,所在地２,"
	xStr = xStr & "電話番号,FAX番号,資本金,年商,従業員数,ASP担当窓口,ASP担当窓口連絡先,ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ,"
    xStr = xStr & "ASP担当窓口副窓口,ASP担当窓口副窓口連絡先,ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ,取引銀行CD,取引銀行支店CD,"
	xStr = xStr & "預金種別,口座番号,口座名,決算月,決算日,"
	'xStr = xStr & "発注締時間１,発注締時間２,発注締時間３,発注締時間４,"
	xStr = xStr & "締日,支払サイト,支払日,支払方法,合計端数桁数,合計端数処理区分,消費税区分,消費税計算区分,"
	xStr = xStr & "消費税端数桁数,消費税端数処理区分,仕入開始伝票番号,仕入終了伝票番号,仕入最終伝票番号,"
	xStr = xStr & "支払開始伝票番号,支払終了伝票番号,支払最終伝票番号,単価訂正区分,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,ユーザID,更新日付,"
	xStr = xStr & "売掛開始伝票番号,売掛終了伝票番号,売掛最終伝票番号,週初日,週初曜日"
	xStr = xStr & ") VALUES ("
	xStr = xStr & aglngKigyoCd & "," 
	xStr = xStr & "'" & agstrKigyoNm & "',"
	xStr = xStr & "'" & agstrKigyoRyaku & "',"
	xStr = xStr & "'" & agstrKigyoKana & "',"
	xStr = xStr & "'" & agstrDaihyoNm & "',"
	xStr = xStr & "'" & agstrPostNo & "',"
	xStr = xStr & "'" & agstrAddress1Nm & "',"
	xStr = xStr & "'" & agstrAddress2Nm & "',"
	xStr = xStr & "'" & agstrTelNo & "',"
	xStr = xStr & "'" & agstrFaxNo & "',"
	xStr = xStr & aglngShihon & ","
	xStr = xStr & aglngNensyo & ","
	xStr = xStr & aglngJyugyoin & ","
	xStr = xStr & "'" & agstrAspTantou & "',"
	xStr = xStr & "'" & agstrAspRenrakusaki & "',"
	xStr = xStr & "'" & agstrAspMail & "',"
	xStr = xStr & "'" & agstrAspSubTantou & "',"
	xStr = xStr & "'" & agstrAspSubRenrakusaki & "',"
	xStr = xStr & "'" & agstrAspSubMail & "',"
	if aglngGinkoCd = "NOSELECT" then aglngGinkoCd=0
	xStr = xStr & aglngGinkoCd & ","
	if aglngGinkoshitenCd = "NOSELECT" then aglngGinkoshitenCd=0
	xStr = xStr & aglngGinkoshitenCd & ","
	xStr = xStr & aglngselYokinList & ","
	xStr = xStr & "'" & agstrKouzaNo & "',"
	xStr = xStr & "'" & agstrKouzaNm & "',"
	xStr = xStr & aglngselKessanMList & ","
	xStr = xStr & aglngselKessanDList & ","
	'xStr = xStr & "'" & agstrHattyu1 & "',"
	'xStr = xStr & "'" & agstrHattyu2 & "',"
	'xStr = xStr & "'" & agstrHattyu3 & "',"
	'xStr = xStr & "'" & agstrHattyu4 & "',"
	xStr = xStr & aglngShime & "," 
	xStr = xStr & aglngShiharai & ","
	xStr = xStr & aglngShiharaiD & ","
	xStr = xStr & aglngShiharaihou & ","
	xStr = xStr & aglngHasuuketa & ","
	xStr = xStr & aglngHasuusyori & ","
	xStr = xStr & aglngZeiKbn & ","
	xStr = xStr & aglngZeiKeisanKbn & ","
	xStr = xStr & aglngZeiHasuuketa & ","
	xStr = xStr & aglngZeiHasuusyori & ","
	xStr = xStr & aglngShiireKaishiNo & ","
	xStr = xStr & aglngShiireSyuryoNo & ","
	xStr = xStr & aglngShiireSaisyuNo & ","
	xStr = xStr & aglngShiharaiKaishiNo & ","
	xStr = xStr & aglngShiharaiSyuryoNo & ","
	xStr = xStr & aglngShiharaiSaisyuNo & ","
	xStr = xStr & aglngselTankaList & ","
	xStr = xStr & agintNendo & ","
	xStr = xStr & agintGetudo & ","
	xStr = xStr & "'" & aglngUserCd & "',"
	xStr = xStr & "'" & apstrSysDate & "',"
	xStr = xStr & aglngUrikakeKaishiNo & ","
	xStr = xStr & aglngUrikakeSyuryoNo & ","
	xStr = xStr & aglngUrikakeSaisyuNo & ","
	xStr = xStr & "'" & agstrSyuSyonichi & "',"
	xStr = xStr & aglngSyuSyoyoubi & ")"
	objConn.EXECUTE xStr,apintRecCont
	
	if err<>0 then
		'メッセージ表示
		call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
		objConn.RollbackTrans
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  D_請求への登録                ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xStr = "INSERT INTO D_請求 ("
	xStr = xStr & "企業区分,企業CD,郵便番号,住所1,住所2,更新日付"
	xStr = xStr & ") VALUES ("
	xStr = xStr & "3," 
	xStr = xStr & aglngKigyoCd & "," 
	xStr = xStr & "'" & agstrPostNo & "',"
	xStr = xStr & "'" & agstrAddress1Nm & "',"
	xStr = xStr & "'" & agstrAddress2Nm & "',"
	xStr = xStr & "'" & apstrSysDate & "')"
	
	objConn.EXECUTE xStr,apintRecCont
	
	if err<>0 then
		'メッセージ表示
		call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
		objConn.RollbackTrans
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_企業修正への登録            ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	if (afUpdateKigyoS <> true) then
		call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		call asDisplayMsg(99)
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
		objConn.RollbackTrans
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
		call cfCloseDatabase
		exit sub
	end if
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
	if CInt(aglngShiireKbn) = 1 and CInt(agintKanriPattern) = 0 then
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		'☆  M_FTP抽出条件管理への登録     ☆
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		xStr = "INSERT INTO M_FTP抽出条件管理 (企業CD,仕入抽出区分,食材抽出形式,食材抽出区分,仕入先優先区分,勤怠抽出区分,FTP出力先ﾊﾟｽ"
		xStr = xStr & ",仕入ﾃﾞｰﾀ抽出実行時刻,食材ﾃﾞｰﾀ抽出実行時刻,勤怠ﾃﾞｰﾀ抽出実行時刻,ユーザID,更新日付"
		xStr = xStr & ") VALUES ("
		xStr = xStr & aglngKigyoCd
		xStr = xStr & "," & agintShiireCstKbn		
		xStr = xStr & "," & agintShokuzaiKeishiki
		xStr = xStr & "," & agintShokuzaiCstKbn
		xStr = xStr & "," & agintShiiresakiYusenKbn
		xStr = xStr & "," & agintKintaiCstKbn		
		xStr = xStr & ",'" & agstrFtpOutPath & "'"
		xStr = xStr & ",'" & agstrShiireDataCstTime & "'"
		xStr = xStr & ",'" & agstrShokuzaiDataCstTime & "'"
		xStr = xStr & ",'" & agstrKintaiDataCstTime & "'"		
		xStr = xStr & ",'" & aglngUserCd & "'"
		xStr = xStr & ",'" & apstrSysDate & "')"
		
		objConn.EXECUTE xStr,apintRecCont
		if err<>0 then
			'メッセージ表示
			call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if

		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		'☆  M_FTP抽出条件個別管理への登録 ☆
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		
	'	xStr = "INSERT INTO M_FTP抽出条件個別管理(企業CD,FC企業CD,店舗CD,FTP出力先パス,ユーザID,更新日付"
	'	xStr = xStr & ") VALUES ("
	'	xStr = xStr & aglngKigyoCd
	'	xStr = xStr & ",0"
	'	xStr = xStr & ",0"
	'	xStr = xStr & ",'" & agstrFtpOutPath & "'"
	'	xStr = xStr & ",'" & aglngUserCd & "'" 
	'	xStr = xStr & ",'" & apstrSysDate & "')"
		
	'	objConn.EXECUTE xStr,apintRecCont
	
	'	if err<>0 then
		'メッセージ表示
			call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
	'		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	'		call asDisplayMsg(99)
	'		objConn.RollbackTrans
	'		call cfCloseDatabase
	'		exit sub
	'	else
	'		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	'	end if
	

		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		'☆  ディレクトリ作成（送信のみ）  ☆
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		if not(asDriveChk("", apstrSousinSVPath, agstrFtpOutPath)) then 
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		end if
	end if
	
    '管理パターン：トーホー
	if CInt(aglngShiireKbn) = 1 and CInt(agintKanriPattern) = 1 then
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		'☆  M_FTP企業管理への登録         ☆
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		xStr = "INSERT INTO M_FTP企業管理 (企業CD,FTPﾊﾟｽ,ﾒｰﾙｱﾄﾞﾚｽ,ユーザID,更新日付"
		xStr = xStr & ") VALUES ("
		xStr = xStr & aglngKigyoCd
		xStr = xStr & ",'" & agstrFtpPath & "'"
		xStr = xStr & ",'" & agstrMailAddr & "'"
		xStr = xStr & ",'" & aglngUserCd & "'"
		xStr = xStr & ",'" & apstrSysDate & "')"
		
		objConn.EXECUTE xStr,apintRecCont
		if err<>0 then
			'メッセージ表示
			call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
		
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		'☆  M_FTP抽出企業管理への登録     ☆
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		xStr = "INSERT INTO M_FTP抽出企業管理 (企業CD,未承認FTPﾊﾟｽ,ｱﾝﾏｯﾁFTPﾊﾟｽ,出荷FTPﾊﾟｽ,ユーザID,更新日付"
		xStr = xStr & ") VALUES ("
		xStr = xStr & aglngKigyoCd
		xStr = xStr & ",'" & agstrFtpPath & "'"
		xStr = xStr & ",'" & agstrFtpPath & "'"
		xStr = xStr & ",'" & agstrFtpPath & "'"
		xStr = xStr & ",'" & aglngUserCd & "'"
		xStr = xStr & ",'" & apstrSysDate & "')"
		
		objConn.EXECUTE xStr,apintRecCont
		if err<>0 then
			'メッセージ表示
			call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if



		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		'☆  ディレクトリ作成（受信＆送信）☆
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		if not(asDriveChk(apstrJusinSVPath, apstrSousinSVPath, agstrFtpPath)) then 
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		end if
	end if

    '管理パターン：トーホー新
    if CInt(aglngShiireKbn) = 1 and CInt(agintKanriPattern) = 2 then
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		'☆  M_FTP企業管理_新への登録         ☆
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		xStr = "INSERT INTO M_FTP企業管理_新 (企業CD,FTPﾊﾟｽ,ﾒｰﾙｱﾄﾞﾚｽ,ユーザID,更新日付"
		xStr = xStr & ") VALUES ("
		xStr = xStr & aglngKigyoCd
		xStr = xStr & ",'" & agstrFtpPath & "'"
		xStr = xStr & ",'" & agstrMailAddr & "'"
		xStr = xStr & ",'" & aglngUserCd & "'"
		xStr = xStr & ",'" & apstrSysDate & "')"
		
		objConn.EXECUTE xStr,apintRecCont
		if err<>0 then
			'メッセージ表示
			call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
		
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		'☆  M_FTP抽出企業管理への登録     ☆
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		xStr = "INSERT INTO M_FTP抽出企業管理 (企業CD,未承認FTPﾊﾟｽ,ｱﾝﾏｯﾁFTPﾊﾟｽ,出荷FTPﾊﾟｽ,ユーザID,更新日付"
		xStr = xStr & ") VALUES ("
		xStr = xStr & aglngKigyoCd
		xStr = xStr & ",'" & agstrFtpPath & "'"
		xStr = xStr & ",'" & agstrFtpPath & "'"
		xStr = xStr & ",'" & agstrFtpPath & "'"
		xStr = xStr & ",'" & aglngUserCd & "'"
		xStr = xStr & ",'" & apstrSysDate & "')"
		
		objConn.EXECUTE xStr,apintRecCont
		if err<>0 then
			'メッセージ表示
			call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if



		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		'☆  ディレクトリ作成（受信＆送信）☆
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		if not(asDriveChk(apstrJusinSVPath, apstrSousinSVPath, agstrFtpPath)) then 
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		end if
	end if
	
	'登録終了メッセージ表示
	if agblnFolda=true then
		call asDisplayMsg(24)
	else
		if CInt(aglngShiireKbn) = 1 and CInt(agintKanriPattern) = 9 then
			call asDisplayMsg(34)
		else
			call asDisplayMsg(4)
		end if
	end if
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
	
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
    objConn.CommitTrans
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
	
	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>


<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名      : Sub asKoushinHTML()
'*  機能概要    : データ更新時のHTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2001/01/23 Ver 001 版数を001とする  by 田中
'*              : 2006/06/26 Ver 6.6.26 FTP詳細設定機能追加 by T.Yoshimura
'*				: 2007/07/31 Rev 7.7.31 M_FTP抽出条件個別管理追加 by 田村
'*              : Rev 12.7.12 FTP食材マスタのCSVフォーマット対応 by tamura
'*              : Rev 17.3.30 No.17_008 会員様個人情報の名称(企業・店舗・仕入先・営業所・メーカー)自動変更機能（s-54） by チュン
'************************************************************************
Dim agstrTemp	'検索結果格納変数
Dim apintRecCont	'更新レコード件数
Dim apstrSysDate	'更新日付用
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
Dim apstrJusinSVPath		'受信サーバパス
Dim apstrSousinSVPath		'送信サーバパス
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
Dim xIdx
Dim xstrKigyomeishou


on error resume next

	if aglngselKessanDList = 99 then	'週初日を計算	2001/11/15	miyagi
		if aglngselKessanMList = 12 then
			agstrSyuSyonichi = "01/01"
		else
			agstrSyuSyonichi = right("00" & cstr(cint(aglngselKessanMList) +1),2) & "/01"
		end if
	else
		agstrSyuSyonichi = right("00" & cstr(aglngselKessanMList),2) & "/" & right("00" & cstr(cint(aglngselKessanDList)+1),2)
	end if
	
	'更新日付取得
	apstrSysDate=cfSetDatetime()
	
	if aglngGinkoCd<>"NOSELECT" then
		'M_銀行存在チェック
		xStr ="select 銀行CD from M_銀行 "
		xStr = xStr & "where 銀行CD = " & aglngGinkoCd
		if cfGetSearchData(xStr,agstrTemp,true) <> SQL_SUCCESS then
			Response.Redirect ("../../common/errorselect.asp?errorCd=2")
			exit sub
		end if
	end if
	
	if aglngGinkoshitenCd<>"NOSELECT" then
		'M_銀行支店存在チェック
		xStr ="select 銀行支店CD from M_銀行支店 "
		xStr = xStr & "where 銀行支店CD = " & aglngGinkoshitenCd & " and 銀行CD = " & aglngGinkoCd
		if cfGetSearchData(xStr,agstrTemp,true) <> SQL_SUCCESS then
			Response.Redirect ("../../common/errorselect.asp?errorCd=2")
			exit sub
		end if
	end if
	
	'データベース接続
	if not(cfConnectDatabase) then
		call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		call asDisplayMsg(99)
		exit sub
	end if
	'SQL文作成
	xStr ="select * from M_企業 where 企業CD = " & aglngKigyoCd 
	
	objRS.Open xStr,objConn,3,3
	if err<>0 then
		'ﾒｯｾｰｼﾞ表示
		call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		call asDisplayMsg(99)
		call cfCloseDatabase
		exit sub
	end if
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		call asDisplayMsg(1)
		call cfCloseDatabase
		exit sub
    else
        xstrKigyomeishou = objRS("企業名称")   
	end if
	
	objRS.Close
	
'2006/06/23 Ver 6.6.26 by T.Yoshimura----BEGIN
	if CInt(aglngShiireKbn) = 1 then
		if CInt(agintKanriPattern) = 0 or CInt(agintKanriPattern) = 1 then
			'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
			'☆  M_ｺﾝﾄﾛｰﾙからﾃﾞｰﾀ受信ﾌｧｲﾙﾊﾟｽ,ﾃﾞｰﾀ送信ﾌｧｲﾙﾊﾟｽを取得   ☆
			'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
			apstrJusinSVPath=""
			apstrSousinSVPath=""
			xStr = "SELECT ﾃﾞｰﾀ受信ﾌｧｲﾙﾊﾟｽ,ﾃﾞｰﾀ送信ﾌｧｲﾙﾊﾟｽ FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
			objRS.Open xStr,objConn
			if not(objRS.EOF) then
				apstrJusinSVPath = objRS("ﾃﾞｰﾀ受信ﾌｧｲﾙﾊﾟｽ")
				apstrSousinSVPath = objRS("ﾃﾞｰﾀ送信ﾌｧｲﾙﾊﾟｽ")
				objRS.Close
			end if
			if apstrJusinSVPath="" or apstrSousinSVPath="" then
				call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
				call asDisplayMsg(13)
				call cfCloseDatabase
				exit sub
			end if
		end if
	end if
'2006/06/23 Ver 6.6.26 by T.Yoshimura----END
	
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
	objConn.BeginTrans
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_企業の更新                  ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xStr = "UPDATE M_企業 SET "
	xStr = xStr & "企業名称 = '" & agstrKigyoNm & "',"
	xStr = xStr & "企業略称 = '" & agstrKigyoRyaku & "',"
	xStr = xStr & "企業カナ名称 = '" & agstrKigyoKana & "',"
	xStr = xStr & "代表者名 = '" & agstrDaihyoNm & "',"
	xStr = xStr & "所在地郵便番号 = '" & agstrPostNo & "',"
	xStr = xStr & "所在地１ = '" & agstrAddress1Nm & "',"
	xStr = xStr & "所在地２ = '" & agstrAddress2Nm & "',"
	xStr = xStr & "電話番号 = '" & agstrTelNo & "',"
	xStr = xStr & "FAX番号 = '" & agstrFaxNo & "',"
	xStr = xStr & "資本金 = " & aglngShihon & ","
	xStr = xStr & "年商 = " & aglngNensyo & ","
	xStr = xStr & "従業員数 = " & aglngJyugyoin & ","
	xStr = xStr & "ASP担当窓口 = '" & agstrAspTantou & "',"
	xStr = xStr & "ASP担当窓口連絡先 = '" & agstrAspRenrakusaki & "',"
	xStr = xStr & "ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ = '" & agstrAspMail & "',"
	xStr = xStr & "ASP担当窓口副窓口 = '" & agstrAspSubTantou & "',"
	xStr = xStr & "ASP担当窓口副窓口連絡先 = '" & agstrAspSubRenrakusaki & "',"
	xStr = xStr & "ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ = '" & agstrAspSubMail & "',"
	if aglngGinkoCd = "NOSELECT" then aglngGinkoCd=0
	xStr = xStr & "取引銀行CD = " & aglngGinkoCd & ","
	if aglngGinkoshitenCd = "NOSELECT" then aglngGinkoshitenCd=0
	xStr = xStr & "取引銀行支店CD = " & aglngGinkoshitenCd & ","
	xStr = xStr & "預金種別 = " & aglngselYokinList & ","
	xStr = xStr & "口座番号 = '" & agstrKouzaNo & "',"
	xStr = xStr & "口座名 = '" & agstrKouzaNm & "',"
	xStr = xStr & "決算月 = " & aglngselKessanMList & ","
	xStr = xStr & "決算日 = " & aglngselKessanDList & ","
	'xStr = xStr & "発注締時間１ = '" & agstrHattyu1 & "',"
	'xStr = xStr & "発注締時間２ = '" & agstrHattyu2 & "',"
	'xStr = xStr & "発注締時間３ = '" & agstrHattyu3 & "',"
	'xStr = xStr & "発注締時間４ = '" & agstrHattyu4 & "',"
	xStr = xStr & "締日 = " & aglngShime & ","
	xStr = xStr & "支払サイト = " & aglngShiharai & ","
	xStr = xStr & "支払日 = " & aglngShiharaiD & ","
	xStr = xStr & "支払方法 = " & aglngShiharaihou & ","
	xStr = xStr & "合計端数桁数 = " & aglngHasuuketa & ","
	xStr = xStr & "合計端数処理区分 = " & aglngHasuusyori & ","
	xStr = xStr & "消費税区分 = " & aglngZeiKbn & ","
	xStr = xStr & "消費税計算区分 = " & aglngZeiKeisanKbn & ","
	xStr = xStr & "消費税端数桁数 = " & aglngZeiHasuuketa & ","
	xStr = xStr & "消費税端数処理区分 = " & aglngZeiHasuusyori & ","
	xStr = xStr & "仕入開始伝票番号 = " & aglngShiireKaishiNo & ","
	xStr = xStr & "仕入終了伝票番号 = " & aglngShiireSyuryoNo & ","
	'xStr = xStr & "仕入最終伝票番号 = " & aglngShiireSaisyuNo & ","
	xStr = xStr & "支払開始伝票番号 = " & aglngShiharaiKaishiNo & "," 
	xStr = xStr & "支払終了伝票番号 = " & aglngShiharaiSyuryoNo & "," 
	'xStr = xStr & "支払最終伝票番号 = " & aglngShiharaiSaisyuNo & ","
	xStr = xStr & "単価訂正区分 = " & aglngselTankaList & ","
	xStr = xStr & "売掛開始伝票番号 = " & aglngUrikakeKaishiNo & "," 
	xStr = xStr & "売掛終了伝票番号 = " & aglngUrikakeSyuryoNo & "," 
	'xStr = xStr & "売掛最終伝票番号 = " & aglngUrikakeSaisyuNo & ","
	xStr = xStr & "週初日 = '" & agstrSyuSyonichi & "',"
	xStr = xStr & "週初曜日 = " & aglngSyuSyoyoubi & ","
	xStr = xStr & "年度ﾌﾗｸﾞ = " & agintNendo & ","
	xStr = xStr & "月度ﾌﾗｸﾞ = " & agintGetudo & ","
	xStr = xStr & "ユーザID = '" & aglngUserCd & "',"
	xStr = xStr & "更新日付 = '" & apstrSysDate & "'"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	
	objConn.EXECUTE xStr,apintRecCont
	
	if err<>0 then
		'メッセージ表示
		call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
		objConn.RollbackTrans
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  D_請求の更新                  ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xStr = "UPDATE D_請求 SET "
	xStr = xStr & "郵便番号 = '" & agstrPostNo & "',"
	xStr = xStr & "住所1 = '" & agstrAddress1Nm & "',"
	xStr = xStr & "住所2 = '" & agstrAddress2Nm & "',"
	xStr = xStr & "更新日付 = '" & apstrSysDate & "'"
	xStr = xStr & " WHERE 企業区分=3 AND 企業CD = " & aglngKigyoCd
	'契約日未入力(請求マスタメンテ前)のデータのみ更新対象とするように変更 by yamamura Rev 10.12.1
	xStr = xStr & " AND IsNull(契約開始日,'')=''"
	
	objConn.EXECUTE xStr,apintRecCont
	if err<>0 then
		'メッセージ表示
		call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
		objConn.RollbackTrans
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_企業修正の更新              ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	if (afUpdateKigyoS <> true) then
		call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		call asDisplayMsg(99)
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
		objConn.RollbackTrans
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
		call cfCloseDatabase
		exit sub
	end if
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
	if CInt(aglngShiireKbn) = 1 and CInt(agintKanriPattern) = 0 then
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		'☆  M_FTP抽出条件管理の更新       ☆
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		xStr = "UPDATE M_FTP抽出条件管理 SET"
		xStr = xStr & " 仕入抽出区分 = " & agintShiireCstKbn
		xStr = xStr & ",食材抽出形式 = " & agintShokuzaiKeishiki
		xStr = xStr & ",食材抽出区分 = " & agintShokuzaiCstKbn
		xStr = xStr & ",仕入先優先区分 = " & agintShiiresakiYusenKbn
		xStr = xStr & ",勤怠抽出区分 = " & agintKintaiCstKbn
		if agintHyojiKbn=1 then
			xStr = xStr & ",FTP出力先ﾊﾟｽ = '" & agstrFtpOutPath & "'"
		else
			xStr = xStr & ",FTP出力先ﾊﾟｽ = '" & agintDefFtpOutPath & "'"
		end if
		xStr = xStr & ",仕入ﾃﾞｰﾀ抽出実行時刻 = '" & agstrShiireDataCstTime & "'"
		xStr = xStr & ",食材ﾃﾞｰﾀ抽出実行時刻 = '" & agstrShokuzaiDataCstTime & "'"
		xStr = xStr & ",勤怠ﾃﾞｰﾀ抽出実行時刻 = '" & agstrKintaiDataCstTime & "'"
		xStr = xStr & ",ユーザID = '" & aglngUserCd & "'"
		xStr = xStr & ",更新日付 = '" & apstrSysDate & "'"
		xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
		
		objConn.EXECUTE xStr,apintRecCont
		
		if apintRecCont = 0 then
			xStr = "INSERT INTO M_FTP抽出条件管理 (企業CD,仕入抽出区分,食材抽出形式,食材抽出区分,仕入先優先区分,勤怠抽出区分,FTP出力先ﾊﾟｽ"
			xStr = xStr & ",仕入ﾃﾞｰﾀ抽出実行時刻,食材ﾃﾞｰﾀ抽出実行時刻,勤怠ﾃﾞｰﾀ抽出実行時刻,ユーザID,更新日付"
			xStr = xStr & ") VALUES ("
			xStr = xStr & aglngKigyoCd
			xStr = xStr & "," & agintShiireCstKbn
			xStr = xStr & "," & agintShokuzaiKeishiki
			xStr = xStr & "," & agintShokuzaiCstKbn
			xStr = xStr & "," & agintShiiresakiYusenKbn
			xStr = xStr & "," & agintKintaiCstKbn			
			if agintHyojiKbn=1 then
				xStr = xStr & ",FTP出力先ﾊﾟｽ = '" & agstrFtpOutPath & "'"
			else
				xStr = xStr & ",'" & agintDefFtpOutPath & "'"
			end if
			xStr = xStr & ",'" & agstrShiireDataCstTime & "'"
			xStr = xStr & ",'" & agstrShokuzaiDataCstTime & "'"
			xStr = xStr & ",'" & agstrKintaiDataCstTime & "'"			
			xStr = xStr & ",'" & aglngUserCd & "'"
			xStr = xStr & ",'" & apstrSysDate & "')"
			
			objConn.EXECUTE xStr,apintRecCont
		end if
		if err<>0 then
			'メッセージ表示
			call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if

	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_FTP抽出条件個別管理の更新   ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	dim xStr	
		agstrFtpOutPath = Split(Request("hidFtpOutPath"),",")							'FTP出力先パス	
		if agintHyojiKbn=1 then	
		
			xStr ="delete from M_FTP抽出条件個別管理 where 企業CD = " & aglngKigyoCd
			objConn.execute xStr,apintRecCont
			if err<>0 then
				call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(99)
				objConn.RollbackTrans
				call cfCloseDatabase
				exit sub
			else
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if		
		else		
			if (request("hidSelKigyoCd")<>request("hidDefKigyoCd")) or (request("hidSelTenpoCd")<>request("hidDefTenpoCd")) or (request("hidFtpOutPath")<>request("hidDefFtpPath")) then
			'FTP出力設定変更有
				agstrSelKigyo = Split(Request("hidSelKigyo"),",")								'設定対象企業
				agintSelKigyoCd = Split(Request("hidSelKigyoCd"),",")							'設定対象企業CD
				agstrSelTenpo = Split(Request("hidSelTenpo"),",")								'設定対象店舗
				agintSelTenpoCd = Split(Request("hidSelTenpoCd"),",")							'設定対象店舗CD
				agintSelTenpoFCd = Split(Request("hidSelTenpoFCd"),",")							'設定対象FC企業CD(店舗)	
				agchkPathK = afRequestToInt("hidchkPathK",0)									'企業(FCｼﾞｰ)単位パス出力チェック(企業) 
				agchkPathTK = afRequestToInt("hidchkPathTK",0)									'企業(FCｼﾞｰ)単位パス出力チェック(店舗) 
				agchkPathTT = afRequestToInt("hidchkPathTT",0)									'店舗個別チェック	

				xStr ="delete from M_FTP抽出条件個別管理 where 企業CD = " & aglngKigyoCd
				objConn.execute xStr,apintRecCont
				if err<>0 then
					call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
					CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					call asDisplayMsg(99)
					objConn.RollbackTrans
					call cfCloseDatabase
					exit sub
				else
					CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if		

			'設定対象企業部分登録
			'(複数選択企業有)
				if UBound(agintSelKigyoCd)>0 then
					for xIdx=0 to UBound(agintSelKigyoCd)
						xStr = "INSERT INTO M_FTP抽出条件個別管理(企業CD,FC企業CD,店舗CD,FTP出力先パス,ユーザID,更新日付"
						xStr = xStr & ") VALUES ("
						xStr = xStr & aglngKigyoCd
						if clng(agintSelKigyoCd(xIdx)) <> clng(aglngKigyoCd) then
							xStr = xStr & "," & clng(agintSelKigyoCd(xIdx))
						else
							xStr = xStr & ",0"
						end if
						xStr = xStr & ",0"
						if agchkPathK=1 then
							xStr = xStr & ",'" & agstrFtpOutPath(xIdx) & "'"
						else
							xStr = xStr &",'" & agstrFtpOutPath(0) & "'"
						end if
						xStr = xStr & ",'" & aglngUserCd & "'" 
						xStr = xStr & ",'" & apstrSysDate & "')"
						
						objConn.EXECUTE xStr,apintRecCont
						if err<>0 then
						'メッセージ表示
							CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
							Call csOutputLogTxt(Err.Number,"asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
							call asDisplayMsg(99)
							objConn.RollbackTrans
							call cfCloseDatabase
							exit sub
						else
							CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						end if
					next
				else		'(選択企業一つのみ)
					if (Request("hidSelKigyo")<>"") then
						if (Request("hidSelKigyoCd")<>"") then
							xStr = "INSERT INTO M_FTP抽出条件個別管理(企業CD,FC企業CD,店舗CD,FTP出力先パス,ユーザID,更新日付"
							xStr = xStr & ") VALUES ("
							xStr = xStr & aglngKigyoCd
							if ((clng(Request("hidSelKigyoCd")) <> clng(aglngKigyoCd)) and request("hidSelKigyoCd")<>"") then
								xStr = xStr & "," & clng(Request("hidSelKigyoCd"))
							else
								xStr = xStr & ",0"
							end if
							xStr = xStr & ",0"
							if UBound(agstrFtpOutPath)>0 then
								xStr = xStr &",'" & agstrFtpOutPath(0) & "'"
							else
								xStr = xStr &",'" & Request("hidFtpOutPath") & "'"
							end if
							xStr = xStr & ",'" & aglngUserCd & "'" 
							xStr = xStr & ",'" & apstrSysDate & "')"
						
							objConn.EXECUTE xStr,apintRecCont
							if err<>0 then
							'メッセージ表示
								CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
								Call csOutputLogTxt(Err.Number,"asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
								call asDisplayMsg(99)
								objConn.RollbackTrans
								call cfCloseDatabase
								exit sub
							else
								CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
							end if
						else
							xStr = "INSERT INTO M_FTP抽出条件個別管理(企業CD,FC企業CD,店舗CD,FTP出力先パス,ユーザID,更新日付"
							xStr = xStr & ") VALUES ("
							xStr = xStr & aglngKigyoCd
							xStr = xStr & ",0"
							xStr = xStr & ",0"
							xStr = xStr &",'" & Request("hidFtpOutPath") & "'"
							xStr = xStr & ",'" & aglngUserCd & "'" 
							xStr = xStr & ",'" & apstrSysDate & "')"
						
							objConn.EXECUTE xStr,apintRecCont
							if err<>0 then
							'メッセージ表示
								CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
								Call csOutputLogTxt(Err.Number,"asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
								call asDisplayMsg(99)
								objConn.RollbackTrans
								call cfCloseDatabase
								exit sub
							else
								CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
							end if
						end if
					end if
				end if
				
				'設定対象店舗部分登録
						'複数店舗選択時
				if UBound(agintSelTenpoCd)>0 then		
					for xIdx=0 to UBound(agintSelTenpoCd)
						xStr = "INSERT INTO M_FTP抽出条件個別管理(企業CD,FC企業CD,店舗CD,FTP出力先パス,ユーザID,更新日付"
						xStr = xStr & ") VALUES ("
						xStr = xStr & aglngKigyoCd 
						if clng(agintSelTenpoFCd(xIdx)) <> clng(aglngKigyoCd) then
							xStr = xStr & "," & clng(agintSelTenpoFCd(xIdx))
						else
							xStr = xStr & ",0"
						end if 
						xStr = xStr & "," & cint(agintSelTenpoCd(xIdx))
						if (agchkPathTK=0 and agchkPathTT=0) then	'選択対象店舗のﾁｪｯｸﾎﾞｯｸｽ二つ共ﾁｪｯｸ無し
							if agchkPathK=0 then	'選択対象企業のﾁｪｯｸﾎﾞｯｸｽﾁｪｯｸ無し
								if UBound(agstrFtpOutPath)>0 then
									xStr = xStr & ",'" & agstrFtpOutPath(1) & "'"
								else
									xStr = xStr & ",'" & agstrFtpOutPath(0) & "'"
								end if
							else
								xStr = xStr & ",'" & agstrFtpOutPath(UBound(agintSelKigyoCd)+1) & "'"
							end if
						else
							if request("hidSelKigyo")="" then
								xStr = xStr & ",'" & agstrFtpOutPath(xIdx) & "'"
							else
								if agchkPathK=0 then	'選択対象企業のﾁｪｯｸﾎﾞｯｸｽﾁｪｯｸ無し
									xStr = xStr & ",'" & agstrFtpOutPath(xIdx + 1) & "'"
								else
									xStr = xStr & ",'" & agstrFtpOutPath(xIdx + UBound(agintSelKigyoCd)+1) & "'"
								end if
							end if
						end if
						xStr = xStr & ",'" & aglngUserCd & "'" 
						xStr = xStr & ",'" & apstrSysDate & "')"
									
						objConn.EXECUTE xStr,apintRecCont
						if err<>0 then
							'メッセージ表示
							call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
							CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
							call asDisplayMsg(99)
							objConn.RollbackTrans
							call cfCloseDatabase
							exit sub
						else
							CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						end if
					next
				else		'選択店舗一つ
					if Request("hidSelTenpoCd")<>"" then
						if agintSelTenpoCd(0)<>"" then
							xStr = "INSERT INTO M_FTP抽出条件個別管理(企業CD,FC企業CD,店舗CD,FTP出力先パス,ユーザID,更新日付"
							xStr = xStr & ") VALUES ("
							xStr = xStr & aglngKigyoCd 
							if clng(agintSelTenpoFCd(0)) <> clng(aglngKigyoCd) then
								xStr = xStr & "," & clng(agintSelTenpoFCd(0))
							else
								xStr = xStr & ",0"
							end if 
							xStr = xStr & "," & cint(agintSelTenpoCd(0))
							if UBound(agstrFtpOutPath)>0 then
								xStr = xStr & ",'" & agstrFtpOutPath(1) & "'"
							else
								xStr = xStr & ",'" & agstrFtpOutPath(0) & "'"
							end if
							xStr = xStr & ",'" & aglngUserCd & "'" 
							xStr = xStr & ",'" & apstrSysDate & "')"
										
							objConn.EXECUTE xStr,apintRecCont
							if err<>0 then
								'メッセージ表示
								call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
								CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
								call asDisplayMsg(99)
								objConn.RollbackTrans
								call cfCloseDatabase
								exit sub
							else
								CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
							end if
						end if
					end if
				end if
			
				if err<>0 then
					'メッセージ表示
					call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
					CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					call asDisplayMsg(99)
					objConn.RollbackTrans
					call cfCloseDatabase
					exit sub
				else
					CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if
			
			
			
				xStr ="delete from M_FTP企業管理 where 企業CD = " & aglngKigyoCd
				objConn.execute xStr,apintRecCont
				if err<>0 then
					call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
					CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					call asDisplayMsg(99)
					objConn.RollbackTrans
					call cfCloseDatabase
					exit sub
				else
					CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if

                xStr ="delete from M_FTP企業管理_新 where 企業CD = " & aglngKigyoCd
				objConn.execute xStr,apintRecCont
				if err<>0 then
					call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
					CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					call asDisplayMsg(99)
					objConn.RollbackTrans
					call cfCloseDatabase
					exit sub
				else
					CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if
			
				xStr ="delete from M_FTP抽出企業管理 where 企業CD = " & aglngKigyoCd
				objConn.execute xStr,apintRecCont
				if err<>0 then
					call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
					CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					call asDisplayMsg(99)
					objConn.RollbackTrans
					call cfCloseDatabase
					exit sub
				else
					CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if
			end if
			
		end if
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		'☆  ディレクトリ作成（送信のみ）  ☆
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	
		if UBound(agstrFtpOutPath)=0 then
			if agstrFtpOutPath(0)<>"" then
				if not(asDriveChk("", apstrSousinSVPath, agstrFtpOutPath(0))) then 
					objConn.RollbackTrans
					call cfCloseDatabase
					exit sub
				end if	
			end if
		else
			for xIdx=0 to UBound(agstrFtpOutPath)
				if not(asDriveChk("", apstrSousinSVPath, agstrFtpOutPath(xIdx))) then 
					objConn.RollbackTrans
					call cfCloseDatabase
					exit sub
				end if
			next
		end if
		
		
	end if

    'M_FTP企業管理：対象IDのレコード削除
    xStr ="delete from M_FTP企業管理 where 企業CD = " & aglngKigyoCd
    objConn.EXECUTE xStr,apintRecCont

    if err<>0 then
		'メッセージ表示
		call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

    'M_FTP抽出企業管理：対象IDのレコード削除
    xStr ="delete from M_FTP抽出企業管理 where 企業CD = " & aglngKigyoCd
    objConn.EXECUTE xStr,apintRecCont

    if err<>0 then
		'メッセージ表示
		call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

    'M_FTP企業管理_新：対象IDのレコード削除
    xStr ="delete from M_FTP企業管理_新 where 企業CD = " & aglngKigyoCd
	objConn.EXECUTE xStr,apintRecCont

    if err<>0 then
		'メッセージ表示
		call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

    'M_FTP抽出企業管理：対象IDのレコード削除
    xStr ="delete from M_FTP抽出企業管理 where 企業CD = " & aglngKigyoCd
	objConn.EXECUTE xStr,apintRecCont

    if err<>0 then
		'メッセージ表示
		call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

    '管理パターン、トーホーの場合
	if CInt(aglngShiireKbn) = 1 and CInt(agintKanriPattern) = 1 then
        
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		'☆  M_FTP企業管理の挿入           ☆
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		xStr = "INSERT INTO M_FTP企業管理 (企業CD,FTPﾊﾟｽ,ﾒｰﾙｱﾄﾞﾚｽ,ユーザID,更新日付"
		xStr = xStr & ") VALUES ("
		xStr = xStr & aglngKigyoCd
		xStr = xStr & ",'" & agstrFtpPath & "'"
		xStr = xStr & ",'" & agstrMailAddr & "'"
		xStr = xStr & ",'" & aglngUserCd & "'"
		xStr = xStr & ",'" & apstrSysDate & "')"
			
		objConn.EXECUTE xStr,apintRecCont

		if err<>0 then
			'メッセージ表示
			call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
		
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		'☆  M_FTP抽出企業管理の挿入       ☆
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		xStr = "INSERT INTO M_FTP抽出企業管理 (企業CD,未承認FTPﾊﾟｽ,ｱﾝﾏｯﾁFTPﾊﾟｽ,出荷FTPﾊﾟｽ,ユーザID,更新日付"
		xStr = xStr & ") VALUES ("
		xStr = xStr & aglngKigyoCd
		xStr = xStr & ",'" & agstrFtpPath & "'"
		xStr = xStr & ",'" & agstrFtpPath & "'"
		xStr = xStr & ",'" & agstrFtpPath & "'"
		xStr = xStr & ",'" & aglngUserCd & "'"
		xStr = xStr & ",'" & apstrSysDate & "')"
			
		objConn.EXECUTE xStr,apintRecCont

		if err<>0 then
			'メッセージ表示
			call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
		
		xStr ="delete from M_FTP抽出条件管理 where 企業CD = " & aglngKigyoCd
		objConn.execute xStr,apintRecCont
		if err<>0 then
			call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if

		xStr ="delete from M_FTP抽出条件個別管理 where 企業CD = " & aglngKigyoCd
		objConn.execute xStr,apintRecCont
		if err<>0 then
			call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		'☆  ディレクトリ作成（受信＆送信）☆
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		if not(asDriveChk(apstrJusinSVPath, apstrSousinSVPath, agstrFtpPath)) then 
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		end if
	end if

    '管理パターン、トーホー新の場合
	if CInt(aglngShiireKbn) = 1 and CInt(agintKanriPattern) = 2 then
        
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		'☆  M_FTP企業管理_新の挿入        ☆
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		xStr = "INSERT INTO M_FTP企業管理_新 (企業CD,FTPﾊﾟｽ,ﾒｰﾙｱﾄﾞﾚｽ,ユーザID,更新日付"
		xStr = xStr & ") VALUES ("
		xStr = xStr & aglngKigyoCd
		xStr = xStr & ",'" & agstrFtpPath & "'"
		xStr = xStr & ",'" & agstrMailAddr & "'"
		xStr = xStr & ",'" & aglngUserCd & "'"
		xStr = xStr & ",'" & apstrSysDate & "')"
			
		objConn.EXECUTE xStr,apintRecCont

		if err<>0 then
			'メッセージ表示
			call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
		
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		'☆  M_FTP抽出企業管理の挿入    ☆
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆

		xStr = "INSERT INTO M_FTP抽出企業管理 (企業CD,未承認FTPﾊﾟｽ,ｱﾝﾏｯﾁFTPﾊﾟｽ,出荷FTPﾊﾟｽ,ユーザID,更新日付"
		xStr = xStr & ") VALUES ("
		xStr = xStr & aglngKigyoCd
		xStr = xStr & ",'" & agstrFtpPath & "'"
		xStr = xStr & ",'" & agstrFtpPath & "'"
		xStr = xStr & ",'" & agstrFtpPath & "'"
		xStr = xStr & ",'" & aglngUserCd & "'"
		xStr = xStr & ",'" & apstrSysDate & "')"
			
		objConn.EXECUTE xStr,apintRecCont

		if err<>0 then
			'メッセージ表示
			call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if

		xStr ="delete from M_FTP抽出条件管理 where 企業CD = " & aglngKigyoCd
		objConn.execute xStr,apintRecCont
		if err<>0 then
			call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if

		xStr ="delete from M_FTP抽出条件個別管理 where 企業CD = " & aglngKigyoCd
		objConn.execute xStr,apintRecCont
		if err<>0 then
			call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		'☆  ディレクトリ作成（受信＆送信）☆
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		if not(asDriveChk(apstrJusinSVPath, apstrSousinSVPath, agstrFtpPath)) then 
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		end if
	end if
	
	'FTP管理区分→しない
	if request("selShiireKbn")=0 then
		'M_FTP抽出条件管理削除
		xStr ="delete from M_FTP抽出条件管理 where 企業CD = " & aglngKigyoCd
		objConn.execute xStr,apintRecCont
		if err<>0 then
			call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
		'M_FTP抽出条件個別管理削除
		xStr ="delete from M_FTP抽出条件個別管理 where 企業CD = " & aglngKigyoCd
		objConn.execute xStr,apintRecCont
		if err<>0 then
			call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
		' M_FTP企業管理削除
		xStr ="delete from M_FTP企業管理 where 企業CD = " & aglngKigyoCd
		objConn.execute xStr,apintRecCont
		if err<>0 then
			call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
        ' M_FTP企業管理_新 削除
		xStr ="delete from M_FTP企業管理_新 where 企業CD = " & aglngKigyoCd
		objConn.execute xStr,apintRecCont
		if err<>0 then
			call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
		'M_FTP抽出企業管理削除 
		xStr ="delete from M_FTP抽出企業管理 where 企業CD = " & aglngKigyoCd
		objConn.execute xStr,apintRecCont
		if err<>0 then
			call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	end if
    if request("hidHanei")="1" then	
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		'☆  M_企業_申請の更新             ☆
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		xStr = "UPDATE M_企業_申請 SET"
		xStr = xStr & " 反映済ﾌﾗｸﾞ = 1"
		xStr = xStr & ",更新日付 = '" & apstrSysDate & "'"
		xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
		xStr = xStr & " AND 反映済ﾌﾗｸﾞ = 0 "
		
		objConn.EXECUTE xStr,apintRecCont

	    if err<>0 then
		    'メッセージ表示
		    call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		    CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		    call asDisplayMsg(99)
		    objConn.RollbackTrans
		    call cfCloseDatabase
		    exit sub
	    else
		    CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	    end if	
	end if

   '画面.企業名称を変更した場合、ユーザ情報の更新を行う
    '☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
    '☆ M_ユ―ザ更新
    '☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆

    '企業名称修正がある場合
    If  (xstrKigyomeishou  <> agstrKigyoNm ) then
        xStr = "UPDATE  M_ユーザ SET"
	    xStr = xStr & " 企業名称  = '" & agstrKigyoNm & "'"
	    xStr = xStr & ",更新日付 = '" & apstrSysDate & "'"
	    xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	    xStr = xStr & " AND 利用者区分 IN (" & CON_HONBU & "," & CON_TENPO & "," & CON_SV & ")"
		
	    objConn.EXECUTE xStr,apintRecCont
        
        if err<>0 then
		    'メッセージ表示
		    call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		    CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		    call asDisplayMsg(99)
		    objConn.RollbackTrans
		    call cfCloseDatabase
		    exit sub
	    else
		    CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	    end if
    end if

    '☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_食材承認ルートの更新        ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
    '全ての初期値区分を0に更新
	xStr = "UPDATE M_食材承認ルート SET"
	xStr = xStr & " 初期値区分 = 0"
    xStr = xStr & ",ﾕｰｻﾞID = '"   & Session("LogonID") & "'"
    xStr = xStr & ",更新日付 = '" & apstrSysDate & "'"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	
	objConn.EXECUTE xStr,apintRecCont

	if err<>0 then
	    'メッセージ表示
	    call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
	    CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	    call asDisplayMsg(99)
	    objConn.RollbackTrans
	    call cfCloseDatabase
	    exit sub
	else
	    CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if	

    '選択されたCDの初期値区分を1に更新
    if  agstrRouteDefaltCd <> "" Then
	    xStr = "UPDATE M_食材承認ルート SET"
	    xStr = xStr & " 初期値区分 = 1" 
        xStr = xStr & ",ﾕｰｻﾞID = '"   & Session("LogonID") & "'"
        xStr = xStr & ",更新日付 = '" & apstrSysDate & "'"
	    xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
        xStr = xStr & " AND 食材承認ﾙｰﾄCD = " & agstrRouteDefaltCd
	    
	    objConn.EXECUTE xStr,apintRecCont
        
	    if err<>0 then
	        'メッセージ表示
	        call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
	        CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	        call asDisplayMsg(99)
	        objConn.RollbackTrans
	        call cfCloseDatabase
	        exit sub
	    else
	        CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	    end if	
    End If

    objConn.CommitTrans

    'PM_請求システム連携_請求階層1プロシージャ実行
    If Not(afProcedureSeikyuKaiso1()) Then
        call asDisplayMsg(99)
        Exit sub
	End If

	'更新終了メッセージ表示
	if agblnFolda=true then
		call asDisplayMsg(26)
	else
		if CInt(aglngShiireKbn) = 1 and CInt(agintKanriPattern) = 9 then
			call asDisplayMsg(36)
		else
			call asDisplayMsg(6)
		end if
	end if

	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>


<%
function afUpdateKigyoS()
'************************************************************************
'*  関数名      : function afUpdateKigyoS()
'*  機能概要    : データ更新(M_企業修正)
'*  引数        : 無し
'*  戻り値      : True : 成功  ,  False : 失敗
'*  備考        :
'*  更新履歴    : 2001/11/25 Ver 001 版数を001とする  by 山村
'*				: 2009/10/22 Rev 9.10.22 項目[食の安心情報サービス使用区分][FDB加入区分]追加 by Seike
'*				: 2011/5/17 Rev 11.5.17 項目[終了店舗表示期間]追加 by T.yamamura
'*              : Rev 16.3.2 業態取扱終了設定項目追加 by 末永
'*              : Rev 17.12.12 No.17_002 [電子帳簿利用設定]・[電子帳簿利用開始年月]・[買掛残高管理]追加 by 矢俣
'*              : Rev 19.3.13 No.18_015 軽減税率対応 項目[適格請求書発行事業者登録番号]追加 by田原
'************************************************************************
Dim apintRecCont	'更新レコード件数
	
on error resume next

	afUpdateKigyoS=false
	'SQL文作成
	xStr ="select * from M_企業修正 where 企業CD = " & aglngKigyoCd
	objRS.Open xStr,objConn,3,3
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		'Response.Write err.description
		exit function
	end if

    if agintDensiChoboRiyouSettei = 0 then
        agintDensiChoboRiyou = 0
        agstrDensiChoboRiyouNenGetsu = ""
    elseif agintDensiChoboRiyouSettei = 1 and agintDensiChoboRiyou = 1 then 
        agintKaikakeZandakaKanri = 1
    end if
    if objRS.EOF then
        objRS.close
        'データなし
        xStr =          "INSERT INTO M_企業修正 (企業CD,勤怠修正区分,ﾒﾆｭｰ設定区分,仕入ﾃﾞｰﾀ作成区分,使用食材設定区分"
        xStr =  xStr &  ",食の安心情報サービス使用区分,FDB加入区分,終了店舗表示期間,業態取扱終了設定使用区分"
        xStr =  xStr &  ",電子帳簿利用区分,電子帳簿利用帳票,電子帳簿利用開始年月,買掛残高管理"
        xStr =  xStr &  ",食材承認ルート設定使用段階,食材承認確認機能_使用有無,引上げ承認使用有無,適格請求書発行事業者登録番号"
        xStr =  xStr &  ",不要食材削除フラグ"
        xStr =  xStr &  ")"
        xStr =  xStr &  "VALUES (" & aglngKigyoCd & ",0,0," & aglngShiireKbn  & "," & aglngSyokuzaiKbn
        xStr =  xStr &  "," & agstrFoodInfo & "," & agstrFDBJoin & "," & agstrEndTenpoPeriod & "," & agstrGyotaiToriatsukai 
        xStr =  xStr &  "," & agintDensiChoboRiyouSettei & "," & agintDensiChoboRiyou & ",'" & agstrDensiChoboRiyouNenGetsu & "'," & agintKaikakeZandakaKanri
        xStr =  xStr &  "," & agintShokuzaiShoninRouteSetting & "," & agintShokuzaiShoninCheck & "," & agintHikiageShonin
        If agstrSeikyusyoHakkouZigyosyaNo <> "" Then
            xStr =  xStr &  ",'" & INITIALS_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO & agstrSeikyusyoHakkouZigyosyaNo & "'"
        Else
            xStr =  xStr &  ",''"
        End If
        xStr =  xStr &  "," & agintUnnecessaryShokuzaiDeleteFlag
        xStr =  xStr &  ")"
    else
        objRS.close
        'データ更新
        xStr =          "UPDATE M_企業修正 SET "
        xStr =  xStr &  " 仕入ﾃﾞｰﾀ作成区分 = " & aglngShiireKbn
        xStr =  xStr &  ",使用食材設定区分 = " & aglngSyokuzaiKbn
        xStr =  xStr &  ",食の安心情報サービス使用区分 = " & agstrFoodInfo
        xStr =  xStr &  ",FDB加入区分 = " & agstrFDBJoin
        xStr =  xStr &  ",終了店舗表示期間 = " & agstrEndTenpoPeriod
        xStr =  xStr &  ",業態取扱終了設定使用区分 = " & agstrGyotaiToriatsukai
        xStr =  xStr &  ",電子帳簿利用区分 = " & agintDensiChoboRiyouSettei
        If agintDensiChoboRiyouSettei = 1 Then
            xStr =  xStr &  ",電子帳簿利用帳票 = " & agintDensiChoboRiyou
            xStr =  xStr &  ",電子帳簿利用開始年月 = '" & agstrDensiChoboRiyouNenGetsu & "'"
        End If
        xStr =  xStr &  ",買掛残高管理 = " & agintKaikakeZandakaKanri
        xStr =  xStr &  ",食材承認ルート設定使用段階 = " & agintShokuzaiShoninRouteSetting
        xStr =  xStr &  ",食材承認確認機能_使用有無 = " & agintShokuzaiShoninCheck
        xStr =  xStr &  ",引上げ承認使用有無 = " & agintHikiageShonin
        If agstrSeikyusyoHakkouZigyosyaNo <> "" Then
            xStr =  xStr &  ",適格請求書発行事業者登録番号 = '" & INITIALS_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO & agstrSeikyusyoHakkouZigyosyaNo & "'"
        Else
            xStr =  xStr &  ",適格請求書発行事業者登録番号 = ''"
        End If
        xStr =  xStr &  ",不要食材削除フラグ = " & agintUnnecessaryShokuzaiDeleteFlag
        xStr =  xStr &  " WHERE 企業CD = " & aglngKigyoCd
        
    end if
	'■by Seike		add-end■
	objConn.EXECUTE xStr,apintRecCont
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		exit function
	end if
	
	afUpdateKigyoS = true
	
End function
%>

<%
function afProcedureSeikyuKaiso1()
'************************************************************************
'*  関数名      : function afProcedureSeikyuKaiso1()
'*  機能概要    : プロシージャ実行して(aspitdbext2012.aspit_seikyu.dbo.M_請求階層1)データ更新
'*  引数        : 無し
'*  戻り値      : True : 成功  ,  False : 失敗
'*  備考        :
'*  更新履歴    : Rev 23.2.7　V2A9-458 請求システムID発行・紐付け機能（s-1203）by メーダーヴィ
'************************************************************************
	Dim xSql
	Dim apstrDetail
	Dim apstrMessage

    afProcedureSeikyuKaiso1 = false

    On Error Resume Next

    'プロシージャを実行
    xSql = ""
	xSql = xSql & "EXEC [dbo].[PM_請求システム連携_請求階層1] "
	xSql = xSql & " @numUserKbn=3"
	xSql = xSql & ",@numKaisou1Cd=" &aglngKigyoCd 
    xSql = xSql & ",@numInsertFlg=0"

    'クエリ実行
	objConn.execute xSql

    'DBエラー発生時処理
	If err<>0 Then
		apstrMessage = MSG_ERR001
		apstrDetail = "afProcedureSeikyuKaiso1(meisai.asp):" & err.Description & "【SQL】" & xSql
		Call csOutputLogTxt(err.number, apstrDetail, "Error", Session("PROCID"))
        Call csInsErrLog(2, "請求システムマスタ連携_異常終了。[PM_請求システム連携_請求階層1]の再実行が必要です。【SQL】："& xSql)
		apintErrCd = 99
		Exit Function
	End If

    afProcedureSeikyuKaiso1 = true

End function
%>


<%
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
function asDriveChk(apstrJusinSVPath, apstrSousinSVPath, apstrSubFolder)
'************************************************************************
'*  関数名      : asDriveChk()
'*  機能概要    : ドライブ・フォルダチェック
'*  引数        : apstrJusinSVPath 受信サーバパス
'*              : apstrSousinSVPath 送信サーバパス
'*              : apstrSubFolder 作成対象のサブフォルダ
'*  戻り値      : 成否
'*  備考        :
'*  更新履歴    : 2006/06/26 Ver 6.6.26 FTP詳細設定機能追加 by T.Yoshimura
'*              : 2010/05/20 Rev 10.5.20 2003サーバ移行対応 by M.Iiduka
'************************************************************************
Dim WshNetwork				'ネットワークドライブオブジェクト
Dim FS
Dim xResultDrive
Dim xTimeFlg		'ネットワークドライブ作成成功フラグ
Dim xTime			'時間カウント変数
Dim xCnt			'トライ回数カウント変数
Dim xSec			'ネットワークドライブ接続トライ間隔(秒)
Dim xTryCnt			'ネットワークドライブ接続トライ回数
Dim xSql

on error resume next
	asDriveChk = false
	
	'ネットワークドライブ（M：）に接続
	xResultDrive = "M:"
	Set FS = CreateObject("Scripting.FileSystemObject")
	If Not FS.DriveExists(xResultDrive) Then
		Set WshNetwork = CreateObject("WScript.Network")
		WshNetwork.MapNetworkDrive xResultDrive,LOAD_NETWORKPATH,,LOAD_USER,LOAD_PASSWORD
		Set WshNetwork = Nothing
	end if
	Set FS = Nothing
	
	'指定フォルダの存在チェック・なければ作成
	If asDriveChk2(apstrJusinSVPath, apstrSousinSVPath, apstrSubFolder) then
		asDriveChk = true
	else
		asDriveChk = false
	end if
	
end function


function asDriveChk2(apstrJusinSVPath, apstrSousinSVPath, apstrSubFolder)
'************************************************************************
'*  関数名      : asDriveChk2()
'*  版数        : 001
'*  機能概要    : ドライブ・フォルダチェック（サブルーチン）
'*  引数        : apstrJusinSVPath 受信サーバパス
'*              : apstrSousinSVPath 送信サーバパス
'*              : apstrSubFolder 作成対象のサブフォルダ
'*  戻り値      : 成否
'*  備考        :
'*  更新履歴    : 2006/06/26 Ver 6.6.26 FTP詳細設定機能追加 by T.Yoshimura
'************************************************************************
Dim FSO
Dim apstrRecvFtpPath
Dim apstrSendFtpPath

on error resume next
	asDriveChk2 = false
	
	'FileSystemObjectの作成	
	Set FSO = CreateObject("Scripting.FileSystemObject")
	
	if Not(IsNull(apstrJusinSVPath)) and Not(apstrJusinSVPath = "") then
		'指定ドライブ・フォルダの存在チェック(受信)
		' ex) m:\recvdata\
		If Not FSO.DriveExists(left(apstrJusinSVPath,1)) Then
			call csOutputLogTxt(Err.Number, "asDriveChk2(meisai.asp):" & Err.Description , "Error", "gmf010")
			call asDisplayMsg2(10, left(apstrJusinSVPath,1))
			exit function
		End If
		If NOT FSO.FolderExists(apstrJusinSVPath) Then
			FSO.CreateFolder(apstrJusinSVPath)	'ディレクトリの作成
			agblnFolda=true
		End If
		IF ERR.NUMBER <> 0 THEN
		call csOutputLogTxt(Err.Number, "asDriveChk2(meisai.asp):" & Err.Description & "FTPディレクトリパス(送信)：" & apstrSousinSVPath, "Error", "gmf010")
		call asDisplayMsg(19)
			exit function
		END IF
		
		'指定フォルダの存在チェック・なければ作成
		apstrRecvFtpPath = apstrJusinSVPath & apstrSubFolder & "\\"
		'FTPﾊﾟｽ(受信)
		If NOT FSO.FolderExists(apstrRecvFtpPath) Then
			FSO.CreateFolder(apstrRecvFtpPath)	'ディレクトリの作成
			agblnFolda=true
		End If
		IF ERR.NUMBER <> 0 THEN
			call csOutputLogTxt(Err.Number, "asDriveChk2(meisai.asp):" & Err.Description & "FTPディレクトリパス(送信)：" & apstrSousinSVPath, "Error", "gmf010")
			call asDisplayMsg(19)
			exit function
		END IF
	end if
	
	if Not(IsNull(apstrSousinSVPath)) and Not(apstrSousinSVPath = "") then
		'指定ドライブ・フォルダの存在チェック(送信)
		' ex) m:\senddata\
		If Not FSO.DriveExists(left(apstrSousinSVPath,1)) Then
			call csOutputLogTxt(Err.Number, "asDriveChk2(meisai.asp):" & Err.Description , "Error", "gmf010")
			call asDisplayMsg2(11, left(apstrSousinSVPath,1))
			exit function
		End If
		If NOT FSO.FolderExists(apstrSousinSVPath) Then
			FSO.CreateFolder(apstrSousinSVPath)	'ディレクトリの作成
			agblnFolda=true
		End If
		IF ERR.NUMBER <> 0 THEN
			call csOutputLogTxt(Err.Number, "asDriveChk2(meisai.asp):" & Err.Description & "FTPディレクトリパス(送信)：" & apstrSousinSVPath, "Error", "gmf010")
			call asDisplayMsg(19)
			exit function
		END IF
		
		Dim xSubFolder
		Dim xIdx
		'指定フォルダの存在チェック・なければ作成
		xSubFolder = split(apstrSubFolder, "\")
		
		apstrSendFtpPath = apstrSousinSVPath
		for xIdx = 0 to ubound(xSubFolder)
			apstrSendFtpPath = apstrSendFtpPath & xSubFolder(xIdx) & "\"
			'FTPﾊﾟｽ(送信)
			If NOT FSO.FolderExists(apstrSendFtpPath & "\") Then
				FSO.CreateFolder(apstrSendFtpPath & "\")	'ディレクトリの作成
				agblnFolda=true
			End If
			IF ERR.NUMBER <> 0 THEN
				call csOutputLogTxt(Err.Number, "asDriveChk2(meisai.asp):" & Err.Description & "FTPディレクトリパス(送信)：" & apstrSousinSVPath, "Error", "gmf010")
				call asDisplayMsg(19)
				exit function
			END IF
		next
	end if
	
	asDriveChk2 = true

end function
%>

<%
Function GetUnusedDrive(xChoseDrive,xResultDrive)
'************************************************************************
'*  関数名      : Function GetUnusedDrive()
'*  版数        : 001
'*  機能概要    : 空きドライブを取得
'*  引数        : xChoseDrive 初回検索時指定ドライブ("X:")
'*              : xResultDrive 検索結果ドライブ("X:")
'*  戻り値      : True:成功 False:失敗
'*  備考        : xChoseDriveは空文字でも可
'*  更新履歴    : 2006/06/23 Ver 6.6.26 FTP詳細設定機能追加 by T.Yoshimura
'************************************************************************
Dim FS				 'FileSystemObject
Dim i
Dim xDrive(20)

	GetUnusedDrive = False
	xResultDrive = ""
	Set FS = Server.CreateObject("Scripting.FileSystemObject")
	
	If xChoseDrive <> "" And Len(xChoseDrive) = 2 Then
	'指定ドライブを検索
		If Not FS.DriveExists(xChoseDrive) Then
			xResultDrive = xChoseDrive
			Set FS = Nothing
			GetUnusedDrive = True
			Exit Function
		End If
	End If
	
	xDrive(0) = "O:"
	xDrive(1) = "P:"
	xDrive(2) = "Q:"
	xDrive(3) = "R:"
	xDrive(4) = "S:"
	xDrive(5) = "T:"
	xDrive(6) = "U:"
	xDrive(7) = "V:"
	xDrive(8) = "W:"
	xDrive(9) = "X:"
	xDrive(10) = "Y:"
	xDrive(11) = "Z:"
	xDrive(12) = "F:"
	xDrive(13) = "G:"
	xDrive(14) = "H:"
	xDrive(15) = "I:"
	xDrive(16) = "J:"
	xDrive(17) = "K:"
	xDrive(18) = "L:"
	xDrive(19) = "M:"
	xDrive(20) = "N:"
	
	For i = 0 To UBound(xDrive, 1)
		If Not FS.DriveExists(xDrive(i)) Then
			xResultDrive = xDrive(i)
			Set FS = Nothing
			GetUnusedDrive = True
			err.clear
			Exit Function
		End If
	Next
	Set FS = Nothing
End Function
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
%>


<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  備考        :
'*  更新履歴    : 2001/03/13 Ver 001 版数を001とする  by 山村
'*              : 2006/06/26 Ver 6.6.26 FTP詳細設定機能追加 by T.Yoshimura
'************************************************************************
	call asDisplayMsg2(apintMsgCd,"")
End sub

Sub asDisplayMsg2(apintMsgCd,apMsgInfo)
'************************************************************************
'*  関数名      : asDisplayMsg2()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*              : apMsgInfo:追加情報
'*  備考        :
'*  更新履歴    : 2006/06/26 Ver 6.6.26 FTP詳細設定機能追加 by T.Yoshimura
'*				: 2007/07/31 Rev 7.7.31 仕入データ抽出機能改善 by 田村
'*				: 2009/10/22 Rev 9.10.22 項目[食の安心情報サービス使用区分][FDB加入区分]追加 by Seike
'*				: 2011/05/17 Rev 11.5.17 項目[終了店舗表示期間]追加 by T.Yamamura
'*              : Rev 17.12.12 No.17_002 項目[電子帳簿利用設定][電子帳簿利用開始年月][買掛残高管理]追加 by 矢俣
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "企業コード「" & aglngKigyoCd & "」は、他のユーザにより<br>	すでにデータが削除されています"
	case 2
		apstrMsg = "銀行コード「" & aglngGinkoCd & "」は、他のユーザにより<br>	データが削除されています"
	case 3
		apstrMsg = "銀行支店コード「" & aglngGinkoshitenCd & "」は、他のユーザにより<br>	データが削除されています"
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case 7
		apstrMsg = "企業コード「" & aglngKigyoCd & "」はすでに登録済みです"
	case 8
		apstrMsg = "銀行マスタが登録されていません"
	case 9
		apstrMsg = "銀行支店マスタが登録されていません"
'2006/06/26 Ver 6.6.26 by T.Yoshimura----BEGIN
	case 10
		apstrMsg = "サーバーに指定ドライブ『" & apMsgInfo & "』が用意されていません<br>システム管理者にご連絡下さい。"
	case 11
		apstrMsg = "サーバーに指定ドライブ『" & apMsgInfo & "』が用意されていません<br>システム管理者にご連絡下さい。"
	case 12
		apstrMsg = "只今サーバーが込み合っています。しばらくしてからもう一度行ってください。"
	case 13
		apstrMsg = "コントロールマスタが正しく設定されていません。"
	case 19
		apstrMsg = "ファイル操作エラー<br>システム管理者にご連絡下さい。"
	case 24
		apstrMsg = "登録が終了しました<br>FTPパスは別途フォルダ設定が必要です。管理者にご連絡ください"
	case 26
		apstrMsg = "更新が終了しました<br>FTPパスは別途フォルダ設定が必要です。管理者にご連絡ください"
	case 34
		apstrMsg = "登録が終了しました<br>FTP管理の詳細設定が未設定です"
	case 36
		apstrMsg = "更新が終了しました<br>FTP管理の詳細設定が未設定です"
'2006/06/26 Ver 6.6.26 by T.Yoshimura----END
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>
<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>
	
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font>
<%
	if apintMsgCd = 7 then
%>				<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="txtKigyoCd" value="<% = aglngKigyoCd %>">
					<input type="hidden" name="hidKigyoNmSin" value="<% = agstrKigyoNmSin %>">
					<input type="hidden" name="txtKigyoNm" value="<% = agstrKigyoNm %>">
					<input type="hidden" name="hidKigyoRyakuSin" value="<% = agstrKigyoRyakuSin %>">
					<input type="hidden" name="txtKigyoRyaku" value="<% = agstrKigyoRyaku %>">
					<input type="hidden" name="hidKigyoKanaSin" value="<% = agstrKigyoKanaSin %>">
					<input type="hidden" name="txtKigyoKana" value="<% = agstrKigyoKana %>">
					<input type="hidden" name="txtDaihyoNm" value="<% = agstrDaihyoNm %>">
					<input type="hidden" name="txtPostNo" value="<% = agstrPostNo %>">
					<input type="hidden" name="txtAddress1Nm" value="<% = agstrAddress1Nm %>">
					<input type="hidden" name="txtAddress2Nm" value="<% = agstrAddress2Nm %>">
					<input type="hidden" name="txtTelNo" value="<% = agstrTelNo %>">
					<input type="hidden" name="txtFaxNo" value="<% = agstrFaxNo %>">
					<input type="hidden" name="txtShihon" value="<% = aglngShihon %>">
					<input type="hidden" name="txtNensyo" value="<% = aglngNensyo %>">
					<input type="hidden" name="txtJyugyoin" value="<% = aglngJyugyoin %>">
					<input type="hidden" name="txtAspTantou" value="<% = agstrAspTantou %>">
					<input type="hidden" name="txtAspRenrakusaki" value="<% = agstrAspRenrakusaki %>">
					<input type="hidden" name="txtAspMail" value="<% = agstrAspMail %>">
					<input type="hidden" name="txtAspSubTantou" value="<% = agstrAspSubTantou %>">
					<input type="hidden" name="txtAspSubRenrakusaki" value="<% = agstrAspSubRenrakusaki %>">
					<input type="hidden" name="txtAspSubMail" value="<% = agstrAspSubMail %>">
					<input type="hidden" name="selGinkoCdList" value="<% = aglngGinkoCd %>">
					<input type="hidden" name="selShitenCdList" value="<% = aglngGinkoshitenCd %>">
					<input type="hidden" name="selYokinList" value="<% = aglngselYokinList %>">
					<input type="hidden" name="txtKouzaNo" value="<% = agstrKouzaNo %>">
					<input type="hidden" name="txtKouzaNm" value="<% = agstrKouzaNm %>">
					<input type="hidden" name="selKessanMList" value="<% = aglngselKessanMList %>">
					<input type="hidden" name="radNendo" value="<% = agintNendo %>">
					<input type="hidden" name="selKessanDList" value="<% = aglngselKessanDList %>"> 
					<input type="hidden" name="radGetudo" value="<% = agintGetudo %>">
					<input type="hidden" name="selShimeList" value="<% = aglngShime %>">
					<input type="hidden" name="selShiharaiList" value="<% = aglngShiharai %>">
					<input type="hidden" name="selShiharaiDList" value="<% = aglngShiharaiD %>">
					<input type="hidden" name="selShiharaihouList" value="<% = aglngShiharaihou %>">
					<input type="hidden" name="selHasuuketaList" value="<% = aglngHasuuketa %>">
					<input type="hidden" name="selHasuusyoriList" value="<% = aglngHasuusyori %>">
					<input type="hidden" name="selZeiList" value="<% = aglngZeiKbn %>">
					<input type="hidden" name="selZeikeisanList" value="<% = aglngZeiKeisanKbn %>">
					<input type="hidden" name="selZeiketaList" value="<% = aglngZeiHasuuketa %>">
					<input type="hidden" name="selZeisyoriList" value="<% = aglngZeiHasuusyori %>">
					<input type="hidden" name="txtShiireKaishiNo" value="<% = aglngShiireKaishiNo %>">
					<input type="hidden" name="txtShiireSyuryoNo" value="<% = aglngShiireSyuryoNo %>">
					<input type="hidden" name="txtShiireSaisyuNo" value="<% = aglngShiireSaisyuNo %>">
					<input type="hidden" name="txtShiharaiKaishiNo" value="<% = aglngShiharaiKaishiNo %>">
					<input type="hidden" name="txtShiharaiSyuryoNo" value="<% = aglngShiharaiSyuryoNo %>">
					<input type="hidden" name="txtShiharaiSaisyuNo" value="<% = aglngShiharaiSaisyuNo %>">
					<input type="hidden" name="selTankaList" value="<% = aglngselTankaList %>">
					<input type="hidden" name="txtUrikakeKaishiNo" value="<% = aglngUrikakeKaishiNo %>">
					<input type="hidden" name="txtUrikakeSyuryoNo" value="<% = aglngUrikakeSyuryoNo %>">
					<input type="hidden" name="txtUrikakeSaisyuNo" value="<% = aglngUrikakeSaisyuNo %>">
					<input type="hidden" name="selSyusyonichiList" value="<% = agstrSyuSyonichi %>">
					<input type="hidden" name="selSyuSyoyoubiList" value="<% = aglngSyuSyoyoubi %>">
					<input type="hidden" name="selShiireKbn" value="<% = aglngShiireKbn %>">
					<input type="hidden" name="selSyokuzaiKbn" value="<% = aglngSyokuzaiKbn %>">
<% '2006/06/23 Ver 6.6.26 by T.Yoshimura----BEGIN
%>					
					<input type="hidden" name="hidKanriPattern" value="<% =agintKanriPattern %>">
					<input type="hidden" name="hidShiireCstKbn" value="<% =agintShiireCstKbn %>">
					<input type="hidden" name="hidShokuzaiKeishiki" value="<% =agintShokuzaiKeishiki %>">
					<input type="hidden" name="hidShokuzaiCstKbn" value="<% =agintShokuzaiCstKbn %>">
					<input type="hidden" name="hidShiiresakiYusenKbn" value="<% =agintShiiresakiYusenKbn %>">
					<input type="hidden" name="hidKintaiCstKbn" value="<% =agintKintaiCstKbn %>">
					<input type="hidden" name="hidShiireDataCstTime" value="<% =agstrShiireDataCstTime %>">
					<input type="hidden" name="hidShokuzaiDataCstTime" value="<% =agstrShokuzaiDataCstTime %>">
					<input type="hidden" name="hidKintaiDataCstTime" value="<% =agstrKintaiDataCstTime %>"> 
					<input type="hidden" name="hidMailAddr" value="<% =agstrMailAddr %>">
					
					<input type="hidden" name="hidSelKigyo" value="<% =request("hidSelKigyo") %>">
					<input type="hidden" name="hidSelKigyoCd" value="<% =request("hidSelKigyoCd") %>">
					<input type="hidden" name="hidSelTenpo" value="<% =request("hidSelTenpo") %>">
					<input type="hidden" name="hidSelTenpoCd" value="<% =request("hidSelTenpoCd") %>">
					<input type="hidden" name="hidSelTenpoFCd" value="<% =request("hidSelTenpoFCd") %>">
					<input type="hidden" name="hidFtpOutPath" value="<% =request("hidFtpOutPath")%>">			
					<input type="hidden" name="hidTsyKigyoCd" value="<% =request("hidTsyKigyoCd")%>">
					<input type="hidden" name="hidTsyKigyo" value="<% =request("hidTsyKigyo")%>">
					<input type="hidden" name="hidTsySelKigyoKbn" value="<% =request("hidTsySelKigyoKbn")%>">
					<input type="hidden" name="hidTsyKigyoFtpPath" value="<% =request("hidTsyKigyoFtpPath")%>">
					<input type="hidden" name="hidTsyTenpoCd" value="<% =request("hidTsyTenpoCd")%>">
					<input type="hidden" name="hidTsyTFcCd" value="<% =request("hidTsyTFcCd")%>">
					<input type="hidden" name="hidTsyTenpo" value="<% =request("hidTsyTenpo")%>">
					<input type="hidden" name="hidTsySelTenpoKbn" value="<% =request("hidTsySelTenpoKbn")%>">
					<input type="hidden" name="hidTsyTenpoFtpPath" value="<% =request("hidTsyTenpoFtpPath")%>">
					<input type="hidden" name="hidDefKigyoCd" value="<% =request("hidDefKigyoCd")%>">
					<input type="hidden" name="hidDefKigyo" value="<% =request("hidDefKigyo")%>">
					<input type="hidden" name="hidDefKigyoFtpPath" value="<% =request("hidDefKigyoFtpPath")%>">
					<input type="hidden" name="hidDefTenpoCd" value="<% =request("hidDefTenpoCd")%>">
					<input type="hidden" name="hidDefTenpo" value="<% =request("hidDefTenpo")%>">
					<input type="hidden" name="hidDefTenpoFtpPath" value="<% =request("hidDefTenpoFtpPath")%>">
					<input type="hidden" name="hidDefFtpPath" value="<% =request("hidDefFtpPath")%>">
					<input type="hidden" name="hidchkPathK" value="<% =request("hidchkPathK")%>">
					<input type="hidden" name="hidchkPathTK" value="<% =request("hidchkPathTK")%>">
					<input type="hidden" name="hidchkPathTT" value="<% =request("hidchkPathTT")%>">				
					<input type="hidden" name="hidHyojiKbn" value="<%=agintHyojiKbn%>">
					
<% '2006/06/23 Ver 6.6.26 by T.Yoshimura----END
%>			
    				<input type="hidden" name="hidDensiChoboStartYM" value="<% = agstrDensiChoboRiyouNenGetsu %>">
    				<input type="hidden" name="hidKaikakejimeYMD" value="<% = agstrKaikakejimeYMD %>">          		
<%'■Rev9.10.22	add-sta■%>
					<input type="hidden" name="selFoodInfo" value="<% = agstrFoodInfo %>">
					<input type="hidden" name="selFDBJoin" value="<% = agstrFDBJoin %>">
<%'■by Seike■	add-end%>
					<input type="hidden" name="txtEndTenpoPeriod" value="<% = agstrEndTenpoPeriod %>">
    				<input type="hidden" name="radGyotaiToriatsukai" value="<% = agstrGyotaiToriatsukai %>">
    				<input type="hidden" name="radDensiChoboRiyouSettei" value="<% = agintDensiChoboRiyouSettei %>">
    				<input type="hidden" name="radDensiChoboRiyou" value="<% = agintDensiChoboRiyou %>">
    				<input type="hidden" name="txtDensiChoboStartY" value="<% = agstrDensiChoboRiyouNenGetsu %>">
    				<input type="hidden" name="selDensiChoboStartM" value="<% = agstrDensiChoboRiyouNenGetsu %>">
    				<input type="hidden" name="radKaikakeZandakaKanri" value="<% = agintKaikakeZandakaKanri %>">
					<input type="hidden" name="hidHanei" value="<% = agintHanei %>">
				    <input type="hidden" name="hidKigyoCdSin" value="<% = agstrKigyoCdSin %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="subBack">
				</form>
<%
	end if
%>			</center>
		</td>
	</tr>
	</table>
</body>
<!-- Err.Number : <% =Err.Number %> -->
<!-- Err.Description : <% =Err.Description %> -->
</html>
<%
End sub

'2006/06/23 Ver 6.6.26 by T.Yoshimura----BEGIN
Function afRequestToInt(apstrRequest, apintDefault)
'************************************************************************
'*  関数名      : Function afRequestToInt()
'*  機能概要    : リクエストの値を取得し、数値で返却する
'*  引数        : apstrRequest リクエスト文字列
'*              : apintDefault 未指定時返却用の規定値
'*  戻り値      : リクエストの値
'*  備考        :
'*  更新履歴    : 2006/06/23 Ver 6.6.26 新規作成 by T.Yoshimura
'************************************************************************
Dim xTemp
On Error Resume Next
	afRequestToInt = apintDefault
	xTemp = Request(apstrRequest)
	if IsNull(xTemp) or xTemp = "" then
		afRequestToInt = apintDefault
		Exit Function
	else
		afRequestToInt = CInt(xTemp)
	end if
End Function
'2006/06/23 Ver 6.6.26 by T.Yoshimura----END

Function afRequestToStr(apstrRequest, apstrDefault)
'************************************************************************
'*  関数名      : Function afRequestToStr()
'*  機能概要    : リクエストの値を取得し、文字列で返却する
'*  引数        : apstrRequest リクエスト文字列
'*              : apstrDefault 未指定時返却用の規定値
'*  戻り値      : リクエストの値
'*  備考        :
'*  更新履歴    : 2007/07/31 Ver 7.7.31 新規作成 by 田村
'************************************************************************
Dim xTemp
On Error Resume Next
	afRequestToStr = apstrDefault
	xTemp = Request(apstrRequest)
	if IsNull(xTemp) or xTemp = "" then
		afRequestToStr = apstrDefault
		Exit Function
	else
		afRequestToStr = CStr(xTemp)
	end if
End Function

Sub asGetShokuzaiShoninRoute()
'************************************************************************
'*  関数名      : asGetShokuzaiShoninRoute()
'*  機能概要    : M_食材承認ルートからの取得
'*  引数        : 
'*  戻り値      : 食材承認ルートCD,食材承認ルート名
'*  備考        :
'*  更新履歴    : Rev 18.10.29 No.18_041 食材マスタ関連機能改修 by松尾み
'************************************************************************
'M_食材承認ルートからの取得

    'TODO 【Review】5回目(02/20)：SQLパフォーマンス的にはSELECT句でDISTINCTするよりINNER JOINの中に(SELECT ～～～ FROM M_食材承認ルート設定 ～～～) ○○○の形でクエリを組んでその中で先にDISTINCTした方が良い
	xStr = ""
	xStr = xStr & " SELECT DISTINCT M_食材承認ルート.食材承認ルートCD"
	xStr = xStr & "       ,M_食材承認ルート.食材承認ルート名"
    xStr = xStr & "       ,M_食材承認ルート.初期値区分"
	xStr = xStr & " FROM   M_食材承認ルート WITH(NOLOCK)"
    xStr = xStr & " INNER JOIN  M_食材承認ルート設定 WITH(NOLOCK)"
    xStr = xStr & "   ON   M_食材承認ルート設定.企業CD = M_食材承認ルート.企業CD"
    xStr = xStr & "  AND   M_食材承認ルート設定.食材承認ﾙｰﾄCD = M_食材承認ルート.食材承認ﾙｰﾄCD"
    xStr = xStr & " WHERE  M_食材承認ルート.企業CD = " & aglngKigyoCd 
	xStr = xStr & " ORDER BY M_食材承認ルート.食材承認ルートCD"
	
    '検索データの取得
	agintResultShokuzaiShoninRoute = cfMkArraySearchData(xStr,aglngShokuzaiShoninRouteCnt,agstrShokuzaiShoninRouteData,True)
		
	select case agintResultShokuzaiShoninRoute
	case SQL_NG
	'Dbエラー時処理
		 call csOutputLogTxt(Err.Number, "asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		 call asDisplayMsg(99)
		 exit sub
	case else	
	     
	end select
End Sub

Sub asGetShokuzaiShoninRouteSetting()
'************************************************************************
'*  関数名      : asGetShokuzaiShoninRouteSetting()
'*  機能概要    : M_食材承認ルート設定からの取得
'*  引数        : 
'*  戻り値      : 食材承認ルートCD,食材承認ルート名
'*  備考        :
'*  更新履歴    : Rev 18.10.29 No.18_041 食材マスタ関連機能改修 by松尾み
'************************************************************************
'M_食材承認ルートからの取得
    Dim xDataTbl()
    Dim xResult

	xStr = ""
	xStr = xStr & " SELECT COUNT(*)"
	xStr = xStr & " FROM   M_食材承認ルート設定 WITH(NOLOCK)"
    xStr = xStr & " WHERE  企業CD = " & aglngKigyoCd 
	xStr = xStr & "   AND  承認段階 = 2"
	
    '検索データの取得
	xResult = cfGetSearchData(xStr,aglngRouteCdCnt,True)
		
	select case xResult
	case SQL_NG
	'Dbエラー時処理
		 call csOutputLogTxt(Err.Number, "asGetShokuzaiShoninRouteSetting(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf010")
		 call asDisplayMsg(99)
		 exit sub
	case else	
	     
	end select
End Sub

%>
