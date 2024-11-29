<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	

%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/aspitinfo.asp"-->		<% 'ASPITお知らせ自動登録関数呼び出し %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_const.asp"-->

<!--#INCLUDE FILE="bankSelect_js.asp"-->
<!--#INCLUDE FILE="bankBranchSelect_js.asp"-->

<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_message.asp"-->		
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/08 Ver 001 版数を001とする  by 田中
'*				  : 2001/03/07 Ver 002 項目追加 by　山村
'*          　　　: 2006/12/21 Rev 6.12.21 項目『受注ﾒｰﾙ受信設定』追加  by 山村
'*          　    : 2009/01/20 Rev 9.1.20 項目『FDB使用区分』『FDB担当窓口ﾒｰﾙｱﾄﾞﾚｽ』追加 by 大庭
'*  　　　　　    : 2009/05/29 Rev 9.5.29 項目『ファイネット使用区分』追加 by 土井
'*                : 2010/05/20 Rev 10.5.20 2003サーバ移行対応 by M.Iiduka
'*                : 2011/05/18 Rev 11.5.18 ユーザー項目変更申請対応 by 江崎
'*                : 2012/10/11 Rev 12.10.1 掲示板ﾒｰﾙ送信対応 by 井上
'*                : Rev 15.4.14 "仕入先名称"と"仕入先略称"における禁則文字種の追加 by 藤本
'*                : Rev 15.7.14 No.14_037 各種メール受信設定 メール送信設定ボタンの削除 by 福岡
'*                : Rev 16.4.4  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'*                : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'*                : Rev 17.3.2  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理）WITH(NOLOCK)追加 by 酒匂
'*                : Rev 17.3.30 No.17_008 会員様個人情報の名称(企業・店舗・仕入先・営業所・メーカー)自動変更機能（s-54） by チュン
'*                : Rev 19.3.14 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号、代表消費税率区分追加 by田原
'*                : Rev 22.6.14　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'*                : Rev 23.2.7　V2A9-458 請求システムID発行・紐付け機能（s-1203）by メーダーヴィ
'*                : Rev 23.5.31　V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 森口
'*                : Rev 24.1.16　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
'*                : Rev 24.9.30 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 高柳
'************************************************************************
Const CON_DEBUG="Debug"

'Const CON_DEBUG=""
Const NECESSARY_HTML="<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'>"			'必須ﾏｰｸHTML
    
'ﾊﾟｽからリプレイスする文字列
Const P_CON_REPLACE_WORDS_SHIIRESAKICD = "__SHIIRESAKICD__"

'ファイル出力先区分変更時メッセージ
Const P_CON_MSG_COMF_FILE_OUTPUT = "※営業所に異なる『ファイル出力先区分』の設定が存在します。\n『ファイル出力先区分』を変更しますか？"

'MNT_ﾌｧｲﾙ出力先管理
Const P_CON_OUTDATA_RENKEI_KANRI_RECV_PATH      = 0     '受信Path
Const P_CON_OUTDATA_RENKEI_KANRI_SEND_PATH      = 1     '送信Path
Const P_CON_OUTDATA_RENKEI_KANRI_DISPLAY_NAME   = 2     '表示項目名
Const P_CON_OUTDATA_RENKEI_KANRI_OUTPUT_KBN     = 3     'ファイル出力先区分

'MNT_ﾌｧｲﾙ出力先管理.利用区分
Const P_CON_OUTDATA_RENKEI_KANRI_USE_SHIIRESAKI = 1     '仕入先
   
'M_仕入先営業所
Const P_CON_SHIIRESAKI_EIGYO_OUTPUT_KBN  = 0            'ﾌｧｲﾙ出力先区分

'html描画モード
Const P_CON_COMMON_HTML_MODE_INSERT = 1 '登録
Const P_CON_COMMON_HTML_MODE_UPDATE = 2 '更新

Const INITIALS_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO = "T"

Dim WshNetwork		'ネットワークドライブオブジェクト
Dim agstrDriveName
Dim agstrLastFileNm
Dim agblnFolda	
	
Dim agstrCreateDate					'ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ接続日時

Dim agstrGinkoData()				'銀行検索結果データ
Dim aglngTotalData					'銀行検索データ総数
Dim agstrShitenData()				'銀行支店検索データ
Dim agintShitenCnt					'銀行支店検索総数
Dim agintResultFlg					'検索結果フラグ
Dim aglngShiiresakiTotal			'検索データトータル件数
	
Dim aglngShiiresakiCd				'仕入先CD
Dim agstrShiiresakiNm				'仕入先名称
Dim agstrShiiresakiKana				'仕入先カナ名称
Dim agstrShiiresakiRyaku			'仕入先略称
Dim agstrDaihyoNm					'代表者名
Dim agstrPostNo						'所在地郵便番号
Dim agstrAddress1Nm					'所在地１
Dim agstrAddress2Nm					'所在地２
Dim agstrTelNo						'電話番号
Dim agstrFaxNo						'FAX番号
Dim agstrAspTantou					'ASP担当窓口
Dim agstrAspRenrakusaki				'ASP担当窓口連絡先
Dim agstrAspMail					'ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ
Dim agstrAspSubTantou				'ASP副担当窓口
Dim agstrAspSubRenrakusaki			'ASP副担当窓口連絡先
Dim agstrAspSubMail					'ASP副担当窓口ﾒｰﾙｱﾄﾞﾚｽ
Dim aglngGinkoCd					'取引銀行CD
Dim aglngGinkoshitenCd				'取引銀行支店CD
Dim aglngselYokinList				'預金種別
Dim agstrKouzaNo					'口座番号
Dim agstrKouzaNm					'口座名
Dim aglngselShimeList				'締日
Dim aglngselHasuuketaList			'合計端数桁数
Dim aglngselHasuusyoriList			'合計端数処理区分
Dim aglngselZeiList					'消費税区分
Dim aglngselZeikeisanList			'消費税計算区分
Dim aglngselZeiketaList				'消費税端数桁数
Dim aglngselZeisyoriList			'消費税端数処理区分
Dim aglngselHattyuList				'発注区分
Dim aglngJyutyuFileKbn				'TOHO連携受注ファイル形式区分
Dim aglngHattyuFax1					'発注Fax番号1
Dim aglngHattyuFax2					'発注Fax番号2
Dim aglngselMeisaiList				'支払通知書明細区分
Dim aglngKaishiNo					'自社開始伝票番号
Dim aglngSyuryoNo					'自社終了伝票番号
Dim aglngSaisyuNo					'自社最終伝票番号
Dim agstrJyutyusv					'受注データサーバーパス
Dim agstrJyutyulocal				'受注データローカルパス
Dim agstrSyukkosv					'出庫データサーバーパス
Dim agstrSyukkolocal				'出庫データローカルパス
Dim agstrShiharaisv					'支払データサーバーパス
Dim agstrShiharailocal				'支払データローカルパス
Dim agstrSyokuzaisv					'食材データサーバーパス
Dim agstrSyokuzailocal				'食材データローカルパス
Dim agstrJusinSVPath				'受信サーバパス
Dim agstrSousinSVPath				'送信サーバパス
Dim apintPhase						'フェイズ
Dim agstrFileOutputKubun			'ファイル出力先区分
Dim agstrFileOutputKubunNm			'ファイル出力先区分表示項目名

Dim agintFtpErr						'FTPｴﾗｰﾃﾞｰﾀ送信区分
Dim agintFDBKbn						'FDB使用区分　→　食の安心情報サービス　項目名のみ変更 by清家
Dim agstrFDBMail					'FDB担当窓口ﾒｰﾙｱﾄﾞﾚｽ
Dim agintFinetKbn					'Finet使用区分　→　FDB加入 項目名のみ変更 by清家

Dim agintNoEigyoUserAllOperationFlg	'営業所無しユーザ全営業所操作フラグ
Dim agintRiyoKiyakuKubun			'利用規約表示区分

Dim agintKinkyuID					'【緊急】ID
Dim aglngKinkyuFax					'【緊急】FAX
Dim agstrKinkyuTanto				'【緊急】担当窓口
Dim agstrKinkyuTelNo				'【緊急】電話番号
Dim agstrKinkyuMail					'【緊急】ﾒｰﾙｱﾄﾞﾚｽ

Dim agstrSinseiShiiresakiCD			'仕入先CD(申)
Dim agstrSinseiShiiresakiNm			'仕入先名称(申)
Dim agstrSinseiShiiresakiKana		'仕入先ｶﾅ名称(申)
Dim agstrSinseiShiiresakiRyaku		'仕入先略称(申)

Dim agstrSeikyusyoHakkouZigyosyaNo  '適格請求書発行事業者登録番号
Dim agintDaihyoTaxRateKubun         '代表消費税率区分

Dim agintDensiChoboRiyouSetteiNouhin   '電子帳簿利用設定(納品明細書)
Dim agstrDensiChoboRiyouNenGetsuNouhin '電子帳簿利用開始年月(納品明細書)

Dim agintHaneiFlg					'反映更新押下ﾌﾗｸﾞ

Dim agstrOshirase					'Aspitからのお知らせを自動登録する/しない

Dim i						'カウンタ
Dim aglngUserCd				'ユーザID

Dim aglngOutDataRenkeiKubun     'ファイル出力先区分
Dim agstrOutDataRenkeiPath      '[MNT_ﾌｧｲﾙ出力先管理]データ
Dim agstrShiiresakiEigyoMaster  '[M_仕入先営業所]データ

	'メイン
	call asMain
	
sub asMain()

'On error resume Next
    agblnDebugMode = False

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
'	call csOutputLogTxt(err.number, "asMain(meisai.asp):処理開始", CON_DEBUG,"gmf110")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	
	
	agblnFolda=false
	
    agstrLogName = SESSION("PROCID")

	'ﾃﾞｰﾀﾍﾞｰｽ接続
	if Not(cfConnectDatabase) then
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "asMain(meisai.asp):ﾃﾞｰﾀﾍﾞｰｽ接続失敗", "Error","gmf110")
		call asDisplayMsg(99)
		exit sub
	end if
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'仕入先CD
	aglngShiiresakiCd = Request("hidShiiresakiCd")
	'仕入先名称		
	agstrShiiresakiNm = Request("hidShiiresakiNm")
	'仕入先カナ名称		
	agstrShiiresakiKana = Request("hidShiiresakiKana")
	'仕入先略称		
	agstrShiiresakiRyaku = Request("hidShiiresakiRyaku")
	'代表者名	
	agstrDaihyoNm = Request("hidDaihyoNm")
	'所在地郵便番号			
	agstrPostNo = Request("hidPostNo")	
	'所在地１			
	agstrAddress1Nm = Request("hidAddress1Nm")	
	'所在地２		
	agstrAddress2Nm = Request("hidAddress2Nm")
	'電話番号			
	agstrTelNo = Request("hidTelNo")
	'FAX番号				
	agstrFaxNo = Request("hidFaxNo")
	'ASP担当窓口
	agstrAspTantou = Request("hidAspTantou")			
	'ASP担当窓口連絡先
	agstrAspRenrakusaki	= Request("hidAspRenrakusaki")	
	'ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ
	agstrAspMail = Request("hidAspMail")			
	'ASP副担当窓口
	agstrAspSubTantou = Request("hidAspSubTantou")		
	'ASP副担当窓口連絡先
	agstrAspSubRenrakusaki = Request("hidAspSubRenrakusaki")	
	'ASP副担当窓口ﾒｰﾙｱﾄﾞﾚｽ
	agstrAspSubMail	= Request("hidAspSubMail")		
	'取引銀行CD			
	aglngGinkoCd = Request("hidGinkoCd")
	if aglngGinkoCd="NOSELECT" then aglngGinkoCd=0
	'取引銀行支店CD			
	aglngGinkoshitenCd = Request("hidGinkoshitenCd")
	if aglngGinkoshitenCd="NOSELECT" then aglngGinkoshitenCd=0
	'預金種別		
	aglngselYokinList = Request("hidselYokinList")	
	'口座番号	
	agstrKouzaNo = Request("hidKouzaNo")
	'口座名			
	agstrKouzaNm = Request("hidKouzaNm")
	'合計端数桁数
	aglngselHasuuketaList = Request("hidselHasuuketaList")
	'合計端数処理区分	
	aglngselHasuusyoriList = Request("hidselHasuusyoriList")
	'消費税区分	
	aglngselZeiList = Request("hidselZeiList")
	'消費税計算区分			
	aglngselZeikeisanList = Request("hidselZeikeisanList")
	'消費税端数桁数	
	aglngselZeiketaList = Request("hidselZeiketaList")
	'消費税端数処理区分	
	aglngselZeisyoriList = Request("hidselZeisyoriList")
	'発注区分	
	aglngselHattyuList = Request("hidselHattyuList")
	'TOHO連携受注ファイル形式区分	
	aglngJyutyuFileKbn = Request("hidJyutyuFileKbn")
	if aglngJyutyuFileKbn="" then aglngJyutyuFileKbn=1
	'発注Fax番号1				
	aglngHattyuFax1 = Request("hidHattyuFax1")
	'発注Fax番号2			
	aglngHattyuFax2 = Request("hidHattyuFax2")
	'支払通知書明細区分	
	aglngselMeisaiList = Request("hidselMeisaiList")
	'自社開始伝票番号	
	aglngKaishiNo = Request("hidKaishiNo")
	if aglngKaishiNo = "" then aglngKaishiNo = 1
	'自社終了伝票番号	
	aglngSyuryoNo = Request("hidSyuryoNo")
	if aglngSyuryoNo = "" then aglngSyuryoNo = 99999999
	'自社最終伝票番号
	aglngSaisyuNo = Request("hidSaisyuNo")
	if aglngSaisyuNo = "" then aglngSaisyuNo = 0
	'受注データサーバーパス		
	agstrJyutyusv = Request("hidJyutyusv")
	'受注データローカルパス		
	agstrJyutyulocal = Request("hidJyutyulocal")
	'出庫データサーバーパス		
	agstrSyukkosv = Request("hidSyukkosv")
	'出庫データローカルパス			
	agstrSyukkolocal = Request("hidSyukkolocal")
	'支払データサーバーパス		
	agstrShiharaisv = Request("hidShiharaisv")
	'支払データローカルパス		
	agstrShiharailocal = Request("hidShiharailocal")
	'食材データサーバーパス		
	agstrSyokuzaisv = Request("hidSyokuzaisv")
	'食材データローカルパス		
	agstrSyokuzailocal = Request("hidSyokuzailocal")
    'ﾌｧｲﾙ出力先区分
    agstrFileOutputKubun = Request("hidFileOutputKubun_Kakunin")
    agstrFileOutputKubunNm = Request("hidFileOutputKubunNm_Kakunin")
		
	agstrJusinSVPath = Request("hidJusinPath")
	agstrSousinSVPath = Request("hidSousinPath")

	agintFtpErr = Request("hidFtpError")

	if agintFtpErr="" then
		agintFtpErr=0
	end if
	agintFDBKbn = Request("hidFDBKbn")
	if cstr(agintFDBKbn)="" then
		agintFDBKbn=0
	end if
	agstrFDBMail = Request("hidFDBMail")	

	agintFinetKbn = Request("hidFinetKbn")
	if cstr(agintFinetKbn)="" then
		agintFinetKbn=0
	end if

    '営業所無しユーザ全営業所操作ﾌﾗｸﾞ
    agintNoEigyoUserAllOperationFlg = Request("chkNoEigyoUserAllOperationFlg")
    '利用規約ページ表示区分
    agintRiyoKiyakuKubun = Request("radRiyoKiyakuKubun")
		
	'【緊急】ID		
	agintKinkyuID = Request("hidKinkyuID")
	'【緊急】FAX		
	aglngKinkyuFax = Request("hidKinkyuFax")
	'【緊急】担当窓口	
	agstrKinkyuTanto = Request("hidKinkyuTanto")
	'【緊急】電話番号		
	agstrKinkyuTelNo = Request("hidKinkyuTelNo")
	'【緊急】ﾒｰﾙｱﾄﾞﾚｽ		
	agstrKinkyuMail = Request("hidKinkyuMail")
	'反映更新押下ﾌﾗｸﾞ		
	agintHaneiFlg = Request("hidHaneiFlg")
	
	agstrOshirase = Request("chkOshirase")					'お知らせ自動登録フラグ
	
	'仕入先CD(申)
	agstrSinseiShiiresakiCD = Request("hidSinseiShiiresakiCD")
	'仕入先名称(申)
	agstrSinseiShiiresakiNm = Request("hidSinseiShiiresakiNm")
	'仕入先ｶﾅ名称(申)
	agstrSinseiShiiresakiKana = Request("hidSinseiShiiresakiKana")
	'仕入先略称(申)
	agstrSinseiShiiresakiRyaku = Request("hidSinseiShiiresakiRyaku")

    '適格請求書発行事業者登録番号
    agstrSeikyusyoHakkouZigyosyaNo = Request("hidSeikyusyoHakkouZigyosyaNo")
    '代表消費税率区分
    agintDaihyoTaxRateKubun = Request("hidDaihyoTaxRateKubun")

	'ユーザID
	aglngUserCd = Session("LogonID")							
	'フェイズ設定
	apintPhase = cfTryCLng(Request("hidPhase"), 0)						
		
    'MNT_ﾌｧｲﾙ出力先管理から出力先情報を取得
    If Not afGetOutDataRenkeiPath() Then
		Call asDisplayMsg(99)
        Exit Sub
    End If

    'M_仕入先営業所からｻｰﾊﾞｰﾊﾟｽを取得
    If Not afGetShiiresakiEigyoMaster() Then
		Call asDisplayMsg(99)
        Exit Sub
    End If

    '電子帳簿利用設定(納品明細書):利用しない場合、値「0」固定
    agintDensiChoboRiyouSetteiNouhin      = request("radDensiChoboRiyouSetteiNouhin")
	if agintDensiChoboRiyouSetteiNouhin   = "" then agintDensiChoboRiyouSetteiNouhin = 0
    '電子帳簿利用開始年月(納品明細書):利用しない場合、値「""」固定
    agstrDensiChoboRiyouNenGetsuNouhin    = request("hidDensiChoboStartYMNouhin")
    if agstrDensiChoboRiyouNenGetsuNouhin = "/"  then agstrDensiChoboRiyouNenGetsuNouhin = ""

	select Case apintPhase
	Case 0
	'明細表示
		'M_仕入先存在チェック
'		if Not(afNullChk_ShiiresakiM) then exit sub
		'M_銀行存在チェック
'		if Not(afNullChk_GinkoM) then exit sub	
		'M_銀行支店存在チェック
'		if Not(afNullChk_ShitenM) then exit sub

        'アクセスログの出力
        Call csWriteAccessLog("仕入先マスタ")

		'M_仕入先
		if Not(afGetData) then exit sub

        'データ取得成功時アクセスログの出力
        Call csWriteAccessLogSuccess("仕入先マスタ")

		call asMeisaiHTML
	Case 1
	'更新キャンセル時表示
'		call asCancelKoushinHTML
		call asMeisaiHTML
	Case 2,3
	'新規登録,登録キャンセル時表示
		aglngselYokinList=9
		call asShinkiHTML
'	Case 3
	'登録キャンセル時表示
'		call asCancelTourokuHTML	
	Case 4
	'複写登録
		'M_仕入先
		if Not(afGetData) then exit sub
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

	'ﾃﾞｰﾀﾍﾞｰｽ接続解除
	call cfCloseDatabase
	'ﾃﾞﾊﾞｯｸﾞ
	'call csOutputLogTxt(err.number, "asMain(meisai.asp):処理終了" , CON_DEBUG,"gmf110")

End sub
%>

<%
Sub asHTML_HEADDER()
'************************************************************************
'*  関数名　　: asHTML_HEADDER
'*  機能概要　: HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/28 Ver 001 版数を001とする  by 山村
'*            : 2011/05/18 Rev 11.5.18 入力チェック項目追加(緊急)
'*            :                        反映更新ボタン処理追加
'*            :                        入力リセットボタン処理追加 by 江崎
'*            : 2012/10/11 Rev 12.10.1 お知らせﾒｰﾙ送信設定の登録件数移送処理追加
'*            :                        取引銀行、取引銀行支店の検索機能追加
'*            :                        セットフォーカスの修正 by 井上
'*            : Rev 15.4.14 "仕入先名称"と"仕入先略称"における禁則文字種の追加 by 藤本
'*            : Rev 15.7.14 No.14_037 各種メール受信設定 メール送信設定ボタンの削除 by 福岡
'*            : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'*            : Rev 17.3.2  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理）WITH(NOLOCK)追加 by 酒匂
'*            : Rev 19.3.14 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号追加 by田原
'*            : Rev 24.1.16　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
'*            : Rev 24.9.30 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 高柳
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
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

<% ' Ajaxエンコーディング用Javascriptの読み込み'%>
$(function(){
    var script_tag     = document.createElement("script");
    script_tag.type    = "text/javascript";
    script_tag.src     = "../../../food/common_t/js_ajax_escape.js";
    $("body").append(script_tag);

    <% '初期表示時 '%>
    <% If apintPhase < 7 Then %>
        if ( frmKakunin.hidFlagShinki.value == "1"){
            frmKakunin.txtShiiresakiCd.focus();
        } else {
            frmKakunin.txtShiiresakiNm.focus();
        }
        afSetimg();
        asChgDensiChoboRiyouSetteiNouhin();
    <% End If %>
});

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


    var agJusinPathValues = {};
	var agSousinPathValues = {};
	var agFileOutputKubun = {};
	var agFileOutputKubunNm = {};
	<% Dim xIdx
	For xIdx = 0 To UBound(agstrOutDataRenkeiPath.RecordTbl, 2) %>
    //MNT_ﾌｧｲﾙ出力先管理ﾃﾞｰﾀから取得した[ﾃﾞｰﾀ受信ﾌｧｲﾙﾊﾟｽ]と[ﾃﾞｰﾀ送信ﾌｧｲﾙﾊﾟｽ]を全て格納
        agJusinPathValues["<%cwStr(xIdx) %>"] = "<%cwStr(replace(agstrOutDataRenkeiPath.RecordTbl(P_CON_OUTDATA_RENKEI_KANRI_RECV_PATH, xIdx), "\", "\\")) %>";
        agSousinPathValues["<%cwStr(xIdx) %>"] = "<%cwStr(replace(agstrOutDataRenkeiPath.RecordTbl(P_CON_OUTDATA_RENKEI_KANRI_SEND_PATH, xIdx), "\", "\\")) %>";
        agFileOutputKubun["<%cwStr(xIdx) %>"] = "<%cwStr(agstrOutDataRenkeiPath.RecordTbl(P_CON_OUTDATA_RENKEI_KANRI_OUTPUT_KBN, xIdx)) %>";
        agFileOutputKubunNm["<%cwStr(xIdx) %>"] = "<%cwStr(agstrOutDataRenkeiPath.RecordTbl(P_CON_OUTDATA_RENKEI_KANRI_DISPLAY_NAME, xIdx)) %>";
    <% Next %>

    var agShiiresakiEigyoFileOutputKubun = {};
    <% If agstrShiiresakiEigyoMaster.RecordCnt <> 0 Then
            For xIdx = 0 To UBound(agstrShiiresakiEigyoMaster.RecordTbl, 2) %>
                //M_仕入先営業所から取得した[ﾌｧｲﾙ出力先区分]を全て格納
                agShiiresakiEigyoFileOutputKubun["<%cwStr(xIdx) %>"] = "<%cwStr(agstrShiiresakiEigyoMaster.RecordTbl(P_CON_SHIIRESAKI_EIGYO_OUTPUT_KBN, xIdx)) %>";
            <% Next
        End If%>

function asPathSet(){
var apstrZero
	apstrZero = "00000000";
	apstrZero = apstrZero.substr(0,8-frmKakunin.txtShiiresakiCd.value.length) + frmKakunin.txtShiiresakiCd.value;

	idJutyupath.innerText = " " + String(frmKakunin.hidSousinPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_SHIIRESAKICD)%>',apstrZero)  ;
	idSyukkopath.innerText = " " + String(frmKakunin.hidJusinPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_SHIIRESAKICD)%>',apstrZero) ;
	idShiharaipath.innerText = " " + String(frmKakunin.hidSousinPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_SHIIRESAKICD)%>',apstrZero) ;
	idSyokuzaipath.innerText = " " + String(frmKakunin.hidJusinPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_SHIIRESAKICD)%>',apstrZero) ;
	frmKakunin.txtJyutyusv.value = String(frmKakunin.hidSousinPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_SHIIRESAKICD)%>',apstrZero) ;
	frmKakunin.txtSyukkosv.value = String(frmKakunin.hidJusinPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_SHIIRESAKICD)%>',apstrZero) ;
	frmKakunin.txtShiharaisv.value = String(frmKakunin.hidSousinPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_SHIIRESAKICD)%>',apstrZero) ;
	frmKakunin.txtSyokuzaisv.value = String(frmKakunin.hidJusinPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_SHIIRESAKICD)%>',apstrZero) ;
}

function afSetEtc(){
    if(frmKakunin.selGinkoCdList.value=='NOSELECT'){
		frmKakunin.selYokinList.selectedIndex=2;
		idKouza.innerHTML="";
		idKouzaNm.innerHTML="";}
	else{
		idKouza.innerHTML="<%=NECESSARY_HTML%>";
		idKouzaNm.innerHTML="<%=NECESSARY_HTML%>";}
}

function afSetimg(){

	if (frmKakunin.selHattyuList.value==3){
		hattyuFax1.innerHTML =	"<%=NECESSARY_HTML%>";
		hattyuFax2.innerHTML = "<%=NECESSARY_HTML%>";}
	else{
		hattyuFax1.innerHTML="";
		hattyuFax2.innerHTML = "";}

	if (frmKakunin.selHattyuList.value==1){
		frmKakunin.hidFtpError.disabled=false;}
	else{
		frmKakunin.hidFtpError.value=0;
		frmKakunin.hidFtpError.disabled=true;}

	// TOHO連携受注ファイル形式区分の活性制御
	if (frmKakunin.selHattyuList.value==0 || frmKakunin.selHattyuList.value==1){
		frmKakunin.hidJyutyuFileKbn.disabled=false;
	} else {
		frmKakunin.hidJyutyuFileKbn.value=1;
		frmKakunin.hidJyutyuFileKbn.disabled=true;
	}
}

//コードチェック
function afChkCode(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apNum)
{
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncToHankaku(apCtlNm)==false){return false};					//全角⇒半角
	if (csFuncIsCode(apCtlNm,apNum)==false){return false};					//コードチェック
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

//文字チェック(禁則文字追加)
function afChkStrBlk_Master(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apblnNum,apblnZen)
{
	if (apblnNum==true){csFuncToHankaku(apCtlNm);};						//全角⇒半角
		csFuncChkSQL_Master(apCtlNm);									//禁則文字 ( & , ' " < > ) 削除
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
	if (apblnZen==true){
		if (csFuncChkZenkaku(apCtlNm)==false){return false};			//全角チェック
		}
}

//更新データチェック
function afChkKakunin()
{
	if (afChkStrBlk_Master(frmKakunin.txtShiiresakiNm,'仕入先名称',50)==false){return false};								//仕入先名称チェック
	if (afChkStrBlk(frmKakunin.txtShiiresakiKana,'仕入先カナ名称',30,true,false,true)==false){return false};							//仕入先カナ名称チェック
	//if (afChkStrBlk(frmKakunin.txtShiiresakiKana,'仕入先カナ名称',30)==false){return false};							//仕入先カナ名称チェック
	if (afChkStrBlk_Master(frmKakunin.txtShiiresakiRyaku,'仕入先略称',30)==false){return false};							//仕入先略称チェック
	if (afChkStrBlk(frmKakunin.txtDaihyoNm,'代表者名',20)==false){return false};										//代表者名チェック
	if (afChkStrBlk(frmKakunin.txtPostNo,'所在地郵便番号',8,true,true)==false){return false};						//所在地郵便番号チェック
	if (afChkStrBlk(frmKakunin.txtAddress1Nm,'所在地１',50)==false){return false};									//所在地１チェック
	if (afChkStrBlk(frmKakunin.txtAddress2Nm,'所在地２',50,false)==false){return false};								//所在地２チェック
	if (afChkStrBlk(frmKakunin.txtTelNo,'電話番号',13,true,true)==false){return false};								//電話番号チェック
	if (afChkStrBlk(frmKakunin.txtFaxNo,'FAX番号',13,false,true)==false){return false};								//FAX番号チェック
	if (afChkStrBlk(frmKakunin.txtAspTantou,'ASP担当窓口',20)==false){return false};									//ASP担当窓口チェック
	if (afChkStrBlk(frmKakunin.txtAspRenrakusaki,'ASP担当窓口連絡先',13,true,true)==false){return false};			//ASP担当窓口連絡先チェック
	if (afChkStrBlk(frmKakunin.txtAspMail,'ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ',50,false,true,true)==false){return false};					//ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽチェック
	if (afChkStrBlk(frmKakunin.txtAspSubTantou,'ASP担当窓口副窓口',20,false)==false){return false};					//ASP担当窓口副窓口チェック
	if (afChkStrBlk(frmKakunin.txtAspSubRenrakusaki,'ASP担当窓口副窓口連絡先',13,false,true)==false){return false};	//ASP担当窓口副窓口連絡先チェック
	if (afChkStrBlk(frmKakunin.txtAspSubMail,'ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ',50,false,true,true)==false){return false};		//ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽチェック
	if (frmKakunin.selGinkoCdList.value!="NOSELECT" || frmKakunin.selShitenCdList.value!="NOSELECT" || frmKakunin.selYokinList.value!="9" || frmKakunin.txtKouzaNo.value!="" || frmKakunin.txtKouzaNm.value!=""){
		if (frmKakunin.selGinkoCdList.value=="NOSELECT"){alert("銀行を選択してください");frmKakunin.selGinkoCdList.focus();return false;};
		if (frmKakunin.selShitenCdList.value=="NOSELECT"){alert("銀行支店を選択してください");frmKakunin.selShitenCdList.focus();return false;};
		if (frmKakunin.selYokinList.value=="9"){alert("預金種別を選択してください");frmKakunin.selYokinList.focus();return false;};
		if (afChkStrBlk(frmKakunin.txtKouzaNo,'口座番号',7,true,true)==false){return false};						//口座番号チェック
		if (afChkStrBlk(frmKakunin.txtKouzaNm,'口座名',50,true)==false){return false};					//口座名チェック
		}
	if (frmKakunin.selHattyuList.value=="3"){
		if (afChkStrBlk(frmKakunin.txtHattyuFax1,'発注FAX番号1',13,true,true)==false){return false};				//発注FAX番号1チェック
		if (afChkStrBlk(frmKakunin.txtHattyuFax2,'発注FAX番号2',13,true,true)==false){return false};				//発注FAX番号2チェック
		}
	else{	
		if (afChkStrBlk(frmKakunin.txtHattyuFax1,'発注FAX番号1',13,false,true)==false){return false};			//発注FAX番号1チェック
		if (afChkStrBlk(frmKakunin.txtHattyuFax2,'発注FAX番号2',13,false,true)==false){return false};			//発注FAX番号2チェック
	}
	if (afChkCode(frmKakunin.txtKaishiNo,'自社開始伝票番号',8,true,1)==false){return false};								//自社開始伝票番号チェック
	if (afChkCode(frmKakunin.txtSyuryoNo,'自社終了伝票番号',8,true,1)==false){return false};								//自社終了伝票番号チェック
	if (Number(frmKakunin.txtKaishiNo.value)>=Number(frmKakunin.txtSyuryoNo.value)){
		alert("自社開始伝票番号と自社終了伝票番号の大小関係が不正です");
		frmKakunin.txtKaishiNo.focus();
		return false;}
	if (afChkCode(frmKakunin.txtSaisyuNo,'自社最終伝票番号',8,true,0)==false){return false};								//自社最終伝票番号チェック
	if (Number(frmKakunin.txtKaishiNo.value)-1>Number(frmKakunin.txtSaisyuNo.value)){
		alert("自社最終伝票番号の設定が誤っています");
		frmKakunin.txtKaishiNo.focus();
		return false;}
	if (Number(frmKakunin.txtSyuryoNo.value)<Number(frmKakunin.txtSaisyuNo.value)){
		alert("自社最終伝票番号の設定が誤っています");
		frmKakunin.txtSyuryoNo.focus();
		return false;}
	if (afChkStrBlk(frmKakunin.txtJyutyusv,'受注データサーバーパス',50,true,true,true)==false){return false};			//受注データサーバーパスチェック
	if (afChkStrBlk(frmKakunin.txtJyutyulocal,'受注データローカルパス',50,false,true,true)==false){return false};		//受注データローカルパスチェック
	if (afChkStrBlk(frmKakunin.txtSyukkosv,'出庫データサーバーパス',50,true,true,true)==false){return false};			//出庫データサーバーパスチェック
	if (afChkStrBlk(frmKakunin.txtSyukkolocal,'出庫データローカルパス',50,false,true,true)==false){return false};		//出庫データローカルパスチェック
	if (afChkStrBlk(frmKakunin.txtShiharaisv,'支払データサーバーパス',50,true,true,true)==false){return false};		//支払データサーバーパスチェック
	if (afChkStrBlk(frmKakunin.txtShiharailocal,'支払データローカルパス',50,false,true,true)==false){return false};	//支払データローカルパスチェック
	if (afChkStrBlk(frmKakunin.txtSyokuzaisv,'食材データサーバーパス',50,true,true,true)==false){return false};		//食材データサーバーパスチェック
	if (afChkStrBlk(frmKakunin.txtSyokuzailocal,'食材データローカルパス',50,false,true,true)==false){return false};	//食材データローカルパスチェック
	csFuncChkSQL(frmKakunin.txtFDBMail,"FDB担当窓口ﾒｰﾙｱﾄﾞﾚｽ");
	if (csFuncChkLength(frmKakunin.txtFDBMail,50)==false){return false}

    //電子帳簿利用開始年月(納品明細書)入力チェック
	if (frmKakunin.radDensiChoboRiyouSetteiNouhin1.checked == true && frmKakunin.txtDensiChoboStartYNouhin.disabled == false && frmKakunin.selDensiChoboStartMNouhin.disabled == false){
	    if (frmKakunin.txtDensiChoboStartYNouhin.value == "" || frmKakunin.selDensiChoboStartMNouhin.value == ""){
	        alert("電子帳簿利用開始年月(納品明細書)を入力して下さい。");
	        if (frmKakunin.txtDensiChoboStartYNouhin.value == ""){
	            frmKakunin.txtDensiChoboStartYNouhin.focus();
	        }else{
	            frmKakunin.selDensiChoboStartMNouhin.focus();
	        }
	        return false;
	    }
	}
    //電子帳簿利用開始年月(納品明細書)範囲チェック
	if (frmKakunin.txtDensiChoboStartYNouhin.disabled == false){
	    if (csFuncIsNumeric(frmKakunin.txtDensiChoboStartYNouhin)==false){return false};		//数値チェック
	    if (csFuncChkLength(frmKakunin.txtDensiChoboStartYNouhin,4)==false){return false};	//桁数チェック
	    if (Number(frmKakunin.txtDensiChoboStartYNouhin.value) < 1999 || Number(frmKakunin.txtDensiChoboStartYNouhin.value) > 2999){
	        alert("年は1999年～2999年の範囲で入力して下さい。");                        //1999～2999の範囲チェック 
	        frmKakunin.txtDensiChoboStartYNouhin.focus();
	        return false;
	    }  
	}

	//緊急連絡先の入力チェック
	if (afChkStrBlk(frmKakunin.txtKinkyuFax,'【緊急】FAX',13,false,true)==false){return false};								//【緊急】FAXチェック
	if (afChkStrBlk(frmKakunin.txtKinkyuTanto,'【緊急】担当窓口',100,false)==false){return false};									//【緊急】担当窓口チェック
	if (afChkStrBlk(frmKakunin.txtKinkyuTelNo,'【緊急】電話番号',13,false,true)==false){return false};						//【緊急】電話番号チェック
	if (afChkStrBlk(frmKakunin.txtKinkyuMail,'【緊急】ﾒｰﾙｱﾄﾞﾚｽ',50,false,true,true)==false){return false};					//【緊急】ﾒｰﾙｱﾄﾞﾚｽチェック

    // 適格請求書発行事業者登録番号チェック
	if (frmKakunin.txtSeikyusyoHakkouZigyosyaNo.disabled == false){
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
	csFuncChkSQL_Master(frmKakunin.txtShiiresakiNm);		//仕入先名称チェック
	csFuncChkSQL(frmKakunin.txtShiiresakiKana);				//仕入先カナ名称チェック
	csFuncChkSQL_Master(frmKakunin.txtShiiresakiRyaku);		//仕入先略称チェック
	csFuncChkSQL(frmKakunin.txtDaihyoNm);					//代表者名チェック
	csFuncChkSQL(frmKakunin.txtPostNo);						//所在地郵便番号チェック
	csFuncChkSQL(frmKakunin.txtAddress1Nm);					//所在地１チェック
	csFuncChkSQL(frmKakunin.txtAddress2Nm);					//所在地２チェック
	csFuncChkSQL(frmKakunin.txtTelNo);						//電話番号チェック
	csFuncChkSQL(frmKakunin.txtFaxNo);						//FAX番号チェック
	csFuncChkSQL(frmKakunin.txtAspTantou);					//ASP担当窓口チェック
	csFuncChkSQL(frmKakunin.txtAspRenrakusaki);				//ASP担当窓口連絡先チェック
	csFuncChkSQL(frmKakunin.txtAspMail);					//ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽチェック
	csFuncChkSQL(frmKakunin.txtAspSubTantou);				//ASP担当窓口副窓口チェック
	csFuncChkSQL(frmKakunin.txtAspSubRenrakusaki);			//ASP担当窓口副窓口連絡先チェック
	csFuncChkSQL(frmKakunin.txtAspSubMail);					//ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽチェック
	csFuncChkSQL(frmKakunin.txtKouzaNo);					//口座番号チェック
	csFuncChkSQL(frmKakunin.txtKouzaNm);					//口座名チェック
	csFuncChkSQL(frmKakunin.txtHattyuFax1);					//発注FAX番号1チェック
	csFuncChkSQL(frmKakunin.txtHattyuFax2);					//発注FAX番号2チェック
	csFuncChkSQL(frmKakunin.txtKaishiNo);					//自社開始伝票番号チェック
	csFuncChkSQL(frmKakunin.txtSyuryoNo);					//自社終了伝票番号チェック

	csFuncChkSQL(frmKakunin.txtJyutyusv);					//受注データサーバーパスチェック
	csFuncChkSQL(frmKakunin.txtJyutyulocal);				//受注データローカルパスチェック
	csFuncChkSQL(frmKakunin.txtSyukkosv);					//出庫データサーバーパスチェック
	csFuncChkSQL(frmKakunin.txtSyukkolocal);				//出庫データローカルパスチェック
	csFuncChkSQL(frmKakunin.txtShiharaisv);					//支払データサーバーパスチェック
	csFuncChkSQL(frmKakunin.txtShiharailocal);				//支払データローカルパスチェック
	csFuncChkSQL(frmKakunin.txtSyokuzaisv);					//食材データサーバーパスチェック
	csFuncChkSQL(frmKakunin.txtSyokuzailocal);				//食材データローカルパスチェック
	csFuncChkSQL(frmKakunin.txtFDBMail);

	csFuncChkSQL(frmKakunin.txtKinkyuFax);					//【緊急】FAXチェック
	csFuncChkSQL(frmKakunin.txtKinkyuTanto);				//【緊急】担当窓口チェック
	csFuncChkSQL(frmKakunin.txtKinkyuTelNo);				//【緊急】電話番号チェック
	csFuncChkSQL(frmKakunin.txtKinkyuMail);					//【緊急】ﾒｰﾙｱﾄﾞﾚｽチェック
}

	
//新規登録＆複写登録データチェック
function afChkShinki()
{
	asPathSet();
	if (afChkCode(frmKakunin.txtShiiresakiCd,'仕入先コード',8,true,1)==false){return false;}	//仕入先CDチェック
	if (afChkKakunin()==false){return false;}											//その他項目チェック
	return true;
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
	//発注区分の取得
	document.frmKakunin.hidHattyuNm.value = document.frmKakunin.selHattyuList[document.frmKakunin.selHattyuList.selectedIndex].text;
	//TOHO連携受注ファイル形式区分の取得
	document.frmKakunin.hidJyutyuFileKbnNm.value = document.frmKakunin.hidJyutyuFileKbn[document.frmKakunin.hidJyutyuFileKbn.selectedIndex].text;
	//FTPｴﾗｰ送信区分の取得
	document.frmKakunin.hidFtpErrorNm.value = document.frmKakunin.hidFtpError[document.frmKakunin.hidFtpError.selectedIndex].text;
	//支払通知書明細区分の取得
	document.frmKakunin.hidMeisaiNm.value = document.frmKakunin.selMeisaiList[document.frmKakunin.selMeisaiList.selectedIndex].text;
	//FDB使用区分の取得　→　食の安心情報サービス 項目名のみ変更 by清家
	document.frmKakunin.hidFDBKbnNm.value = document.frmKakunin.hidFDBKbn[document.frmKakunin.hidFDBKbn.selectedIndex].text;	
	//Finet使用区分の取得　→　FDB加入 項目名のみ変更 by清家
	document.frmKakunin.hidFinetKbnNm.value = document.frmKakunin.hidFinetKbn[document.frmKakunin.hidFinetKbn.selectedIndex].text;
    //利用中・・・登録用に2000/01の形に整形
	var xstartMNouhin = document.frmKakunin.selDensiChoboStartMNouhin.value
	if (document.frmKakunin.selDensiChoboStartMNouhin.value.length == 1){
	    xstartMNouhin = String("0" + document.frmKakunin.selDensiChoboStartMNouhin.value);
	}
	document.frmKakunin.hidDensiChoboStartYMNouhin.value = String(document.frmKakunin.txtDensiChoboStartYNouhin.value + '/' + xstartMNouhin);
}

function ajGinkoChk(){

<%	if cint(aglngGinkoCd)<>0 or cint(aglngGinkoshitenCd)<>0 then	%>
		if (frmKakunin.selGinkoCdList.value!=<%=aglngGinkoCd%> || frmKakunin.selShitenCdList.value!=<%=aglngGinkoshitenCd%>){
			alert("銀行マスタが削除されています。再度設定してください")
		}
<%	end if	%>
}

function afSinseiChenge()
{
    if (confirm("反映更新処理を行いますか？")) {
		//反映更新ボタンを非表示に
		frmKakunin.btnHaneiKoushin.style.display = 'none';
		//申請の内容をテキストに反映
		frmKakunin.txtShiiresakiNm.value = '<%=agstrSinseiShiiresakiNm%>';
		frmKakunin.txtShiiresakiKana.value = '<%=agstrSinseiShiiresakiKana%>';
		frmKakunin.txtShiiresakiRyaku.value = '<%=agstrSinseiShiiresakiRyaku%>';
		frmKakunin.hidHaneiFlg.value = "1";
		document.frmKakunin.hidPhase.value=10;
    } else {
        return false
	}
}

// 電子帳簿利用設定(納品明細書)の有効無効設定
function asChgDensiChoboRiyouSetteiNouhin()
{
    if (frmKakunin.radDensiChoboRiyouSetteiNouhin1.checked == true){  //電子帳簿利用設定(納品明細書)：利用する
        frmKakunin.txtDensiChoboStartYNouhin.disabled = false
        frmKakunin.selDensiChoboStartMNouhin.disabled = false
    } else {
        frmKakunin.txtDensiChoboStartYNouhin.disabled = true
        frmKakunin.selDensiChoboStartMNouhin.disabled = true
    }
}

//入力リセット押下時
function afResetOnclick(apPhase,apHanei){

	if (apHanei == '1') {
		if (apPhase == '1') {
			frmKakunin.reset();
		} else {
			frmKakunin.hidHaneiFlg.value=''
			frmKakunin.btnHaneiKoushin.style.display = 'block'
			frmKakunin.reset();
		}	
	}else{
	
		frmKakunin.reset();
	}	
    //チェック状態からﾊﾟｽ表示を初期化
	asChangeOutDataRenkeiKubun(<%cwStr(aglngOutDataRenkeiKubun) %>);
}
    
// jControl:入力ﾎﾞｯｸｽ　jKeta:入力可能最大桁数
// jMode:1→取引銀行,2→取引銀行支店
function csjChkSearchSyukeiCode(jControl,jControlNm,jKeta,jMode)
{
	if (afChkCode(jControl,jControlNm,jKeta,false,1)==false){return false};
	if (jControl.value!=''){
		//ｺｰﾄﾞｾｯﾄ
	    if (csjSetSearchCode(jControl,jMode)==true){
			jControl.value=''
			return true;
		} else {
			return false;
		}
	} else {
		switch(jMode){
			//取引銀行
		    case 1:
		        frmKakunin.selGinkoCdList.value="NOSELECT"
		        $("#GinkoCdList").trigger("change");
			//取引銀行支店
			case 2:
				frmKakunin.selShitenCdList.value="NOSELECT"	
		}
		jControl.value=''
		return true;
	}
	
	return true;
}

// jControl:入力ﾎﾞｯｸｽ　jMode:1→取引銀行,2→取引銀行支店
function csjSetSearchCode(jControl,jMode)
{
var jIndx;
	jIndx=0;
	switch(jMode){
		//取引銀行
		case 1:
			while (jIndx <= frmKakunin.selGinkoCdList.length-1){
				if (jControl.value==frmKakunin.selGinkoCdList[jIndx].value)
				{
				    frmKakunin.selGinkoCdList[jIndx].selected=true;
				    $("#GinkoCdList").trigger("change");
					return true;
				}
				jIndx++;
			}
			alert('入力されたコードは存在しません。')
			jControl.focus()
			return false;
		//取引銀行支店
		case 2:
			while (jIndx <= frmKakunin.selShitenCdList.length-1){
				if (jControl.value==frmKakunin.selShitenCdList[jIndx].value)
				{
					frmKakunin.selShitenCdList[jIndx].selected=true;
					return true;
				}
				jIndx++;
			}
			alert('入力されたコードは存在しません。')
			jControl.focus()
			return false;
	}
}

<%'
'********************************************************************************
'*  JS関数名    : asChangeOutDataRenkeiKubun
'*  機能概要    : 選択されたファイル出力先区分から表示ﾊﾟｽに使用する変数などの更新
'*  引数        : vIdx : MNT_ﾌｧｲﾙ出力先管理の選択表示順
'*  備考        : なし
'*  更新履歴    : Rev 16.10.13 新規作成 by 力久
'********************************************************************************
%>
function asChangeOutDataRenkeiKubun(vIdx)
{
    var xIdx = vIdx - 1
    //選択されたファイル出力先区分のインデックスから必要なPathを取得
    var xJusinPath =  agJusinPathValues[xIdx];
    var xSousinPath = agSousinPathValues[xIdx];


    //使用するﾊﾟｽを変数とhidden値に代入
    frmKakunin.hidJusinPath.value=xJusinPath;
    agstrJusinSVPath = xJusinPath;
    frmKakunin.hidSousinPath.value=xSousinPath;
    agstrSousinSVPath = xSousinPath;
    frmKakunin.hidFileOutputKubun.value = agFileOutputKubun[xIdx]
    frmKakunin.hidFileOutputKubunNm.value = agFileOutputKubunNm[xIdx]


    asPathSet();
}

<%'
'************************************************************************
'*  JS関数名    : afGetSelect
'*  機能概要    : ファイル出力先区分のチェック状態取得
'*  引数        : なし
'*  備考        : なし
'*  更新履歴    : Rev 16.10.13 新規作成 by 力久
'************************************************************************
%>
function afGetSelect() {
    return frmKakunin.lngOutDataRenkeiKubun.value;
}

<%'
'************************************************************************
'*  JS関数名    : asCheckServerPathMatch
'*  機能概要    : 選択したファイル出力先区分のチェック処理
'*  引数        : なし
'*  備考        : なし
'*  更新履歴    : Rev 16.10.13 新規作成 by 力久
'************************************************************************
%>
function asCheckServerPathMatch(vIdx) {
    
    var xIdx = vIdx - 1
    //選択したファイル出力先区分とM_仕入先営業所.受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽが異なるかチェック
    for(var i = 0; i < <% cwStr(agstrShiiresakiEigyoMaster.RecordCnt) %> ; i++) { 
        if(agFileOutputKubun[xIdx] != agShiiresakiEigyoFileOutputKubun[i]){
            if(!confirm('<% cwStr(P_CON_MSG_COMF_FILE_OUTPUT) %>')) {                 
                //キャンセル時、ファイル出力先区分を元に戻す
                frmKakunin.lngOutDataRenkeiKubun.value=frmKakunin.hidFileOutputKubun.value;
            }else{                
                //OK時、hidden値に値を残す
                frmKakunin.hidFileOutputKubun.value=vIdx;
            }
            //一つでも異なるｻｰﾊﾞｰﾊﾟｽがある場合、for分を抜ける
            break;
        }        
    }
    //異なるｻｰﾊﾞｰﾊﾟｽがない場合、hidden値に値を残す
    frmKakunin.hidFileOutputKubun.value=vIdx;
}

//-->
</script>
<%
	
end sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData() 
'*  機能概要　: M_仕入先ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2006/12/21 Ver 001 版数を001とする  by 山村
'*            : 2011/05/18 Rev 11.5.18 緊急連絡先取得処理、申請情報取得処理追加 by 江崎
'*            : 2012/10/11 Rev 12.10.1 業務区分の条件を削除 by 井上
'*            : Rev 15.7.14 No.14_037 各種メール受信設定 メール送信設定ボタンの削除 by 福岡
'*            : Rev 17.3.2  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理）WITH(NOLOCK)追加 by 酒匂
'*            : Rev 19.3.14 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号、代表消費税率区分追加 by田原
'*            : Rev 24.1.16　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
'*            : Rev 24.9.30 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 高柳
'************************************************************************

	afGetData=false
    err = 0

	'データベース接続
'	call cfConnectDatabase
		
	'SQL文作成
	xStr = "select * from M_仕入先 WITH(NOLOCK) where 仕入先CD = " & aglngShiiresakiCd
	
	objRS.Open xStr,objConn,3
	
	if objRS.EOF then
		objRS.close
		call asDisplayMsg(9)
		exit function
	end if
	
	aglngShiiresakiCd = objRS("仕入先CD")
	agstrShiiresakiNm = objRS("仕入先名称")
	agstrShiiresakiKana = objRS("仕入先カナ名称")
	agstrShiiresakiRyaku = objRS("仕入先略称")
	agstrDaihyoNm = objRS("代表者名")
	agstrPostNo = objRS("所在地郵便番号")
	agstrAddress1Nm = objRS("所在地１")
	agstrAddress2Nm = objRS("所在地２")
	agstrTelNo = objRS("電話番号")
	agstrFaxNo = objRS("FAX番号")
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
	aglngselHasuuketaList = objRS("合計端数桁数")
	aglngselHasuusyoriList = objRS("合計端数処理区分")
	aglngselZeiList = objRS("消費税区分")
	aglngselZeikeisanList = objRS("消費税計算区分")
	aglngselZeiketaList = objRS("消費税端数桁数")
	aglngselZeisyoriList = objRS("消費税端数処理区分")
	aglngselHattyuList = objRS("発注区分")
	aglngJyutyuFileKbn = objRS("受注ファイル区分")
	aglngHattyuFax1 = objRS("発注FAX番号1")
	aglngHattyuFax2 = objRS("発注FAX番号2")
	aglngselMeisaiList = objRS("支払通知書明細区分")
	aglngKaishiNo = objRS("自社開始伝票番号")		
	aglngSyuryoNo = objRS("自社終了伝票番号")	
	aglngSaisyuNo = objRS("自社最終伝票番号")
	agstrJyutyusv = objRS("受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ")
	agstrJyutyulocal = objRS("受注ﾃﾞｰﾀﾛｰｶﾙﾊﾟｽ") 
	agstrSyukkosv = objRS("出庫ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ")
	agstrSyukkolocal = objRS("出庫ﾃﾞｰﾀﾛｰｶﾙﾊﾟｽ")
	agstrShiharaisv = objRS("支払ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ")
	agstrShiharailocal = objRS("支払ﾃﾞｰﾀﾛｰｶﾙﾊﾟｽ")
	agstrSyokuzaisv = objRS("食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ")
	agstrSyokuzailocal = objRS("食材ﾃﾞｰﾀﾛｰｶﾙﾊﾟｽ")
	agintFtpErr = objRS("FTPｴﾗｰ送信区分")
	agintFDBKbn = objRS("FDB使用区分") 
	agstrFDBMail = objRS("FDB担当窓口ﾒｰﾙｱﾄﾞﾚｽ")	
	agintFinetKbn = objRS("FINET使用区分") 
	agstrFileOutputKubun = objRS("ﾌｧｲﾙ出力先区分")
    agstrSeikyusyoHakkouZigyosyaNo  = Replace(objRS("適格請求書発行事業者登録番号"), INITIALS_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO, "", 1, 1)
    agintDaihyoTaxRateKubun = objRS("消費税率区分")
    agintNoEigyoUserAllOperationFlg = objRS("営業所無しユーザ全営業所操作フラグ") 
	agintRiyoKiyakuKubun = objRS("利用規約表示区分") 
    agintDensiChoboRiyouSetteiNouhin = objRS("電子帳簿利用区分_納品明細書")
    agstrDensiChoboRiyouNenGetsuNouhin = objRS("電子帳簿利用開始年月_納品明細書")
	
	objRS.close
'	call cfCloseDatabase
	if err<>0 then
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afGetData(meisai.asp):ﾃﾞｰﾀ取得[" & ERR.DESCRIPTION & "]", "Error","gmf110")
		call asDisplayMsg(99)
		exit function
	end if
	
	'緊急連絡先取得
	xStr = " SELECT TOP 1" & _
		   "        ID," & _
		   "        FAX1," & _
		   "        担当者," & _
		   "        電話番号," & _
		   "        Eﾒｰﾙｱﾄﾞﾚｽ1" & _
		   "   FROM M_緊急連絡先_取引先 WITH(NOLOCK) " & _
		   "  WHERE (枝 = 0 OR 枝 IS NULL)" & _
		   "    AND 企業CD='" & aglngShiiresakiCd & "'" & _
		   " ORDER BY ID "

	objRS.Open xStr,objConn,3
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afGetData(meisai.asp):ﾃﾞｰﾀ取得[" & ERR.DESCRIPTION & "]", "Error","gmf110")
		call asDisplayMsg(99)
		exit function
	end if
	
	if objRS.EOF=false then
		agintKinkyuID = objRS("ID")
		aglngKinkyuFax = objRS("FAX1")
		agstrKinkyuTanto = objRS("担当者")
		agstrKinkyuTelNo = objRS("電話番号")
		agstrKinkyuMail = objRS("Eﾒｰﾙｱﾄﾞﾚｽ1")
	end if
	
	objRS.close			


	'申請情報取得
	xStr = " SELECT " & _
		   "        仕入先CD," & _
		   "        仕入先名称," & _
		   "        仕入先ｶﾅ名称," & _
		   "        仕入先略称" & _
		   "   FROM M_仕入先_申請 WITH(NOLOCK) " & _
		   "  WHERE 仕入先CD=" & aglngShiiresakiCd & _
		   "    AND 反映済ﾌﾗｸﾞ=0"

	objRS.Open xStr,objConn,3
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afGetData(meisai.asp):ﾃﾞｰﾀ取得[" & ERR.DESCRIPTION & "]", "Error","gmf110")
		call asDisplayMsg(99)
		exit function
	end if
	
	if objRS.EOF=false then
		agstrSinseiShiiresakiCD = objRS("仕入先CD")
		agstrSinseiShiiresakiNm = objRS("仕入先名称")
		agstrSinseiShiiresakiKana = objRS("仕入先ｶﾅ名称")
		agstrSinseiShiiresakiRyaku = objRS("仕入先略称")
	end if

	objRS.close	
	
	afGetData=true		

end function
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/05 Ver 001 版数を001とする  by 田中
'*  更新履歴　: 2006/12/21 Ver 002 ソースの簡素化  by 山村
'*            : 2011/05/18 Rev 11.5.18 反映更新ボタン追加 by 江崎
'*            : 2012/10/11 Rev 12.10.1 お知らせﾒｰﾙ送信設定の登録件数移送処理追加
'*            :                        明細幅の調整 by 井上
'*            : Rev 15.4.14 "仕入先名称"と"仕入先略称"における禁則文字種の追加 by 藤本
'*            : Rev 15.7.14 No.14_037 各種メール受信設定 メール送信設定ボタンの削除 by 福岡
'*            : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'*            : Rev 19.3.14 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号、代表消費税率区分追加 by田原
'*            : Rev 24.1.16　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
'*            : Rev 24.9.30 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 高柳
'************************************************************************
Dim xEnable
	
	if cstr(Session("ComType"))=CON_ASPIT then
		xEnable=""
	else
		xEnable="disabled"
	end if
   
    'ファイル出力先区分の初期値取得
    aglngOutDataRenkeiKubun = afOutRenkeiDataCheck(CLng(agstrFileOutputKubun))

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	'call csOutputLogTxt(err.number, "asMeisaiHTML(meisai.asp):HTML作成", CON_DEBUG,"gmf110")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e					

	'HTML作成
	call asHTML_HEADDER
	call asCreateComboSQL

%>
<body>

<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center">
	<form action="kakunin.asp" method="post" name="frmKakunin" id="frmKakunin" target="fraMeisai" onsubmit="return false">

    <input type="hidden" id="idSelect_Common_FormId"				value="frmKakunin" />
	<input type="hidden" name="hidFlagShinki"                       value="0">
	
    <table width="587px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="26px">
		<td nowrap width="180px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕入先コード</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngShiiresakiCd %>
			<input type="hidden" name="hidShiiresakiCd" value="<% = aglngShiiresakiCd %>">
			<input type="hidden" name="txtShiiresakiCd" value="<% = aglngShiiresakiCd %>"></td></tr>

<%
	call asCommonHTML(P_CON_COMMON_HTML_MODE_UPDATE)
%>
	</table>    
	<table align="center" border="0" cellpadding="0" cellspacing="2" width="587px">
	<tr height="26px">

		<td nowrap colspan = 2>
		<%	if agstrOshirase ="1" then %>
			<input type="checkbox" name="chkOshirase" value="1" checked><font color="red">ASPITからのお知らせを自動登録</font>
		<%	else %>
			<input type="checkbox" name="chkOshirase" value="1"><font color="red">ASPITからのお知らせを自動登録</font>
		<%	end if %>
		</td>
	</tr>
	</table>
	<p>
	<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
	<tr height="26px">
		<td align="center">
			<input type="button" value="更新" name="btnKoushin" style="HEIGHT:25px;WIDTH:110px" id="btnKoushin"
			       onclick="afSendMeisyou();frmKakunin.hidPhase.value=9;if (afChkKakunin()){frmKakunin.submit();}"></td>
<%
	'仕入先(申)が表示されている、反映更新ボタン押下前
	if ((agstrSinseiShiiresakiCD <> "") and (agintHaneiFlg <> "1")) then
%>
		<td align="center">
			<input type="button" value="反映更新" name="btnHaneiKoushin" style="HEIGHT:25px;WIDTH:110px" id="btnHaneiKoushin"
			       onclick="afSinseiChenge();"></td>
<%
	end if
%>
		<td align="center">
		   
			<input type="button" value="入力リセット" style="HEIGHT:25px;WIDTH:110px" id="reset1" name="reset1" 
				   onclick="afResetOnclick(frmKakunin.hidPhase.value,frmKakunin.hidHaneiFlg.value);
    afSetimg();asChgDensiChoboRiyouSetteiNouhin();">				   
		</td>
		<td align="center">
			<input type="button" value="削除" style="HEIGHT:25px;WIDTH:110px" id="button2" name="btnDelete" <%=xEnable%>
				   onclick="afChkAllKoumokuSql();afSendMeisyou();frmKakunin.hidPhase.value=7; frmKakunin.submit();"></td>
		<td align="center">
			<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="btnCopyAdd"
				   onclick="frmKakunin.hidPhase.value=4;frmKakunin.hidSinseiShiiresakiCD.value='';frmKakunin.chkOshirase.value='';frmKakunin.action='meisai.asp';frmKakunin.submit();"></td></tr>
	</table>
		<input type="hidden" name="hidPhase" value="<% = apintPhase %>">
		<input type="hidden" name="hidJusinPath" value="<%=agstrJusinSVPath%>">
		<input type="hidden" name="hidSousinPath" value="<%=agstrSousinSVPath%>">
		<input type="hidden" name="hidGinkoNm">
		<input type="hidden" name="hidShitenNm">
		<input type="hidden" name="hidYokinNm">
		<input type="hidden" name="hidHasuuketaNm">
		<input type="hidden" name="hidHasuusyoriNm">
		<input type="hidden" name="hidZeiNm">
		<input type="hidden" name="hidZeikeisanNm">
		<input type="hidden" name="hidZeiketaNm">
		<input type="hidden" name="hidZeisyoriNm">
		<input type="hidden" name="hidHattyuNm">
		<input type="hidden" name="hidJyutyuFileKbnNm">
		<input type="hidden" name="hidFtpErrorNm">
		<input type="hidden" name="hidMeisaiNm">
		<input type="hidden" name="hidFDBKbnNm">
		<input type="hidden" name="hidFinetKbnNm">
		<input type="hidden" name="hidHaneiFlg" value="<% = agintHaneiFlg %>">
		<input type="hidden" name="hidKinkyuID" value="<%=agintKinkyuID%>">
		<input type="hidden" name="hidSinseiShiiresakiCD" value="<%=agstrSinseiShiiresakiCD%>">
		<input type="hidden" name="hidSinseiShiiresakiNm" value="<%=agstrSinseiShiiresakiNm%>">
		<input type="hidden" name="hidSinseiShiiresakiKana" value="<%=agstrSinseiShiiresakiKana%>">
		<input type="hidden" name="hidSinseiShiiresakiRyaku" value="<%=agstrSinseiShiiresakiRyaku%>">
		<input type="hidden" name="hidOutDataRenkeiKubun" value="<%cwStr(aglngOutDataRenkeiKubun) %>">
		<input type="hidden" name="hidFileOutputKubun" value="<% cwStr(agstrFileOutputKubun) %>">
		<input type="hidden" name="hidFileOutputKubunNm" value="<% cwStr(agstrFileOutputKubunNm) %>">
        <input type="hidden" name="hidSeikyusyoHakkouZigyosyaNo" value="<% cwStr(agstrSeikyusyoHakkouZigyosyaNo) %>">
        <input type="hidden" name="hidDaihyoTaxRateKubun" value="<%=agintDaihyoTaxRateKubun%>">
	</form>

</td></tr></table>
</body>
</html>

<%
End sub
%>


<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  機能概要　: 新規登録時のHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/06 Ver 001 版数を001とする  by 田中
'*  更新履歴　: 2006/12/21 Ver 002 ｿｰｽの簡素化&項目追加  by 山村
'*            : 2012/10/11 Rev 12.10.1 明細幅の調整 by 井上
'*            : Rev 15.7.14 No.14_037 各種メール受信設定 メール送信設定ボタンの削除 by 福岡
'*            : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'*            : Rev 19.3.14 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号、代表消費税率区分追加 by田原
'*            : Rev 24.1.16　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
'*            : Rev 24.9.30 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 高柳
'************************************************************************

	'HTML文作成
	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
'	call csOutputLogTxt(err.number, "asShinkiHTML(meisai.asp):HTML作成", CON_DEBUG,"gmf110")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e					
       
    'ファイル出力先区分の初期値取得
    If agstrFileOutputKubun = "" Then   '新規登録の際、初期値
        agstrFileOutputKubun= 1
    End If
    aglngOutDataRenkeiKubun = afOutRenkeiDataCheck(CLng(agstrFileOutputKubun))

	call asCreateComboSQL
	call asHTML_HEADDER
	
%>
	
<body>

	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
	<td nowrap align="center">
	<form action="kakunin.asp" method="post" name="frmKakunin" id="frmKakunin" target="fraMeisai" onsubmit="return false">
	
    <input type="hidden" id="idSelect_Common_FormId"				value="frmKakunin" />
	<input type="hidden" name="hidFlagShinki"                       value="1">
	
	<table width="587px" ALIGN="center" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="26px">
	    <td nowrap width="180px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕入先コード</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtShiiresakiCd" style="text-align:right;HEIGHT:22px;WIDTH:80px" maxlength="8" onblur="asChangeOutDataRenkeiKubun(afGetSelect());" value="<% = aglngShiiresakiCd %>"><%=NECESSARY_HTML%></td></tr> 
<%
	call asCommonHTML(P_CON_COMMON_HTML_MODE_INSERT)
%>
	</table>
	<table align="center" border="0" cellpadding="0" cellspacing="2" width="587px">
	<tr height="26px">
		<td nowrap colspan = 2>
		<%	if agstrOshirase ="1" then %>
			<input type="checkbox" name="chkOshirase" value="1" checked><font color="red">ASPITからのお知らせを自動登録</font>
		<%	else %>
			<input type="checkbox" name="chkOshirase" value="1"><font color="red">ASPITからのお知らせを自動登録</font>
		<%	end if %>
		</td>	
	</table>
	<p>
	<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
	<tr height="26px">
		<td nowrap align="center">
			<input type="button" value="登録" style="HEIGHT:25px;WIDTH:110px" id="button1" name="btnTouroku"
				   onclick="afSendMeisyou();frmKakunin.hidPhase.value=8;if(afChkShinki()){frmKakunin.submit();}"></td>
		<td nowrap align="center">
			<input type="button" value="入力リセット" style="HEIGHT:25px;WIDTH:110px" id="reset1" name="reset1"
				   onclick="reset();asChangeOutDataRenkeiKubun(<%cwStr(aglngOutDataRenkeiKubun) %>);afSetimg();asChgDensiChoboRiyouSetteiNouhin();"></td></tr>
	</table>
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidJusinPath" value="<%=agstrJusinSVPath%>">
		<input type="hidden" name="hidSousinPath" value="<%=agstrSousinSVPath%>">
		<input type="hidden" name="hidGinkoNm">
		<input type="hidden" name="hidShitenNm">
		<input type="hidden" name="hidYokinNm">
		<input type="hidden" name="hidShimeNm">
		<input type="hidden" name="hidShiharaiNm">
		<input type="hidden" name="hidShiharaiDNm">
		<input type="hidden" name="hidShiharaihouNm">
		<input type="hidden" name="hidHasuuketaNm">
		<input type="hidden" name="hidHasuusyoriNm">
		<input type="hidden" name="hidZeiNm">
		<input type="hidden" name="hidZeikeisanNm">
		<input type="hidden" name="hidZeiketaNm">
		<input type="hidden" name="hidZeisyoriNm">
		<input type="hidden" name="hidHattyuNm">
		<input type="hidden" name="hidJyutyuFileKbnNm">
		<input type="hidden" name="hidFtpErrorNm">
		<input type="hidden" name="hidMeisaiNm">
		<input type="hidden" name="hidFDBKbnNm">
		<input type="hidden" name="hidFinetKbnNm">
		<input type="hidden" name="hidFileOutputKubun" value="<% cwStr(agstrFileOutputKubun) %>">
		<input type="hidden" name="hidFileOutputKubunNm" value="<% cwStr(agstrFileOutputKubunNm) %>">
        <input type="hidden" name="hidSeikyusyoHakkouZigyosyaNo" value="<% cwStr(agstrSeikyusyoHakkouZigyosyaNo) %>">
        <input type="hidden" name="hidDaihyoTaxRateKubun" value="<%=agintDaihyoTaxRateKubun%>">
	</form>
	
</td></tr></table>
</body>
</html>

<%
End sub
%>

<%
Sub asCommonHTML(ByVal vMode)
'************************************************************************
'*  関数名　　: Sub asCommonHTML() 
'*  機能概要　: 共通部のHTML文作成
'*  引数　　　: vMode 1:登録 2:更新
'*  備考　　　: 共通部分を関数化
'*  更新履歴　: 2006/12/21 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2009/01/20 Rev 9.1.20 項目『FDB使用区分』『FDB担当窓口ﾒｰﾙｱﾄﾞﾚｽ』追加 by 大庭
'*          　: 2009/05/29 Rev 9.5.29 項目『Finet使用区分』追加 by 土井
'*          　: 2009/07/16 Rev 9.7.16 項目『Finet使用区分』の項目名を『FDB加入』に変更 by清家
'*          　: 2009/07/16 Rev 9.7.16 項目『FDB使用区分』の項目名を『食の安心情報サービス』に変更 by清家
'*            : 2011/05/18 Rev 11.5.18 ユーザー項目変更申請対応 by 江崎
'*            : 2012/10/11 Rev 12.10.1 項目『お知らせﾒｰﾙ送信設定』の項目名変更
'*            :                        取引銀行、取引銀行支店の検索機能追加 by 井上
'*            : Rev 15.7.14 No.14_037 各種メール受信設定 メール送信設定ボタンの削除 by 福岡
'*            : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'*            : Rev 17.3.2  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理）WITH(NOLOCK)追加 by 酒匂
'*            : Rev 19.3.14 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号、代表消費税率区分追加 by田原
'*            : Rev 23.5.31　V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 森口
'*            : Rev 24.1.16　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
'*            : Rev 24.9.30 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 高柳
'************************************************************************

	Dim apColor_SiireskiNm					'仕入先名称(申)フォントカラー
	Dim apColor_ShiiresakiKana				'仕入先カナ名称(申)フォントカラー(申請用)
	Dim apColor_ShiiresakiRyaku				'仕入先略称(申)フォントカラー(申請用)
    Dim xCheckServerPathMatch               'ﾌｧｲﾙ出力先区分チェック


    '銀行セレクトボックスを利用
    Call asIncludeBankSelectHeader("GinkoCdList", agblnDebugMode)
    '銀行支店セレクトボックスを利用
    Call asIncludeBankBranchSelectHeader("ShitenCdList", agblnDebugMode)
    
    If vMode = P_CON_COMMON_HTML_MODE_UPDATE Then
        xCheckServerPathMatch = "asCheckServerPathMatch(this.value);"
    Else
        '登録の際は、ﾌｧｲﾙ出力先区分チェックを行わない
        xCheckServerPathMatch = ""
    End If

	'複写登録の場合は申請の項目を表示しない
	if apintPhase = 4 then
		agstrSinseiShiiresakiCD = ""
        if cint(agintRiyoKiyakuKubun) = 2 then
            agintRiyoKiyakuKubun = 1
        end if
	end if 
    
	' -------------------------------------
	'  入力値と申請の値が違う場合、赤表示
	' -------------------------------------
	'仕入先名称
	if (StrComp(agstrShiiresakiNm,agstrSinseiShiiresakiNm)) = 0 then
		apColor_SiireskiNm = "black"
	else
		apColor_SiireskiNm = "red"
	end if
	'仕入先カナ名称
	if (StrComp(agstrShiiresakiKana,agstrSinseiShiiresakiKana)) = 0 then
		apColor_ShiiresakiKana = "black"
	else
		apColor_ShiiresakiKana = "red"
	end if
	'仕入先略称
	if (StrComp(agstrShiiresakiRyaku,agstrSinseiShiiresakiRyaku)) = 0 then
		apColor_ShiiresakiRyaku = "black"
	else
		apColor_ShiiresakiRyaku = "red"
	end if

	'申請データが存在する場合のみ表示
	if (agstrSinseiShiiresakiCD <> "") then
%>
	<tr height="26px">
	    <td nowrap bgcolor="FFCD35"><font color="red">仕入先名称(申)</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>"><font color="<%=apColor_SiireskiNm%>" id="SinseiShiiresakiNm">&nbsp;<label><%=agstrSinseiShiiresakiNm%></label></font></td></tr> 
<%
	end if
%>
	<tr height="26px">
	    <td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕入先名称</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtShiiresakiNm" style="HEIGHT:22px;WIDTH:270px" maxlength="50" value="<%=agstrShiiresakiNm%>"><%=NECESSARY_HTML%></td></tr> 
<%
	'申請データが存在する場合のみ表示
	if (agstrSinseiShiiresakiCD <> "") then
%>
	<tr height="26px">
	    <td nowrap bgcolor="FFCD35"><font color="red">仕入先カナ名称(申)</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>"><font color="<%=apColor_ShiiresakiKana%>" id="SinseiShiiresakiKana">&nbsp;<label><%=agstrSinseiShiiresakiKana%></label></font></td></tr> 
<%
	end if
%>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕入先カナ名称</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
	  		<input name="txtShiiresakiKana" style="HEIGHT:22px;WIDTH:170px" maxlength="30" value="<%=agstrShiiresakiKana%>"><%=NECESSARY_HTML%></td></tr> 
<%
	'申請データが存在する場合のみ表示
	if (agstrSinseiShiiresakiCD <> "") then
%>
	<tr height="26px">
	    <td nowrap bgcolor="FFCD35"><font color="red">仕入先略称(申)</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>"><font color="<%=apColor_ShiiresakiRyaku%>" id="SinseiShiiresakiRyaku">&nbsp;<label><%=agstrSinseiShiiresakiRyaku%></label></font></td></tr> 
<%
	end if
%>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕入先略称</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>"> 
			<input name="txtShiiresakiRyaku" style="HEIGHT:22px;WIDTH:170px" maxlength="30" value="<%=agstrShiiresakiRyaku%>"><%=NECESSARY_HTML%></td></tr> 
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">代表者名</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtDaihyoNm" style="HEIGHT:22px;WIDTH:130px" maxlength="20" value="<%=agstrDaihyoNm%>"><%=NECESSARY_HTML%></td></tr> 
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地郵便番号</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtPostNo" style="HEIGHT:22px;WIDTH:80px" maxlength="8" value="<%=agstrPostNo%>"><%=NECESSARY_HTML%>(例) 999-9999</td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地１</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtAddress1Nm" style="HEIGHT:22px;WIDTH:270px" maxlength="50" value="<%=agstrAddress1Nm%>"><%=NECESSARY_HTML%></td></tr> 
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地２</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtAddress2Nm" style="HEIGHT:22px;WIDTH: 270px" maxlength="50" value="<%=agstrAddress2Nm%>"></td></tr>       
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">電話番号</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtTelNo" style="HEIGHT:22px;WIDTH:120px" maxlength="13" value="<%=agstrTelNo%>"><%=NECESSARY_HTML%>(例) 999-999-9999</td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">FAX番号</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtFaxNo" style="HEIGHT:22px;WIDTH:120px" maxlength="13" value="<%=agstrFaxNo%>">(例) 999-999-9999</td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtAspTantou" style="HEIGHT:22px;WIDTH:130px" maxlength="20" value="<%=agstrAspTantou%>"><%=NECESSARY_HTML%>(氏名)</td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口連絡先</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtAspRenrakusaki" style="HEIGHT:22px;WIDTH:120px" maxlength="13" value="<%=agstrAspRenrakusaki%>"><%=NECESSARY_HTML%>(例) 999-999-9999</td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtAspMail" style="HEIGHT:22px;WIDTH:270px" maxlength="50" value="<%=agstrAspMail%>"></td></tr> 
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口副窓口</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtAspSubTantou" style="HEIGHT:22px;WIDTH:130px" maxlength="20" value="<%=agstrAspSubTantou%>">(氏名)</td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口副窓口連絡先</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtAspSubRenrakusaki" style="HEIGHT:22px;WIDTH:120px" maxlength="13" value="<%=agstrAspSubRenrakusaki%>">(例) 999-999-9999</td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtAspSubMail" style="HEIGHT:22px;WIDTH:270px" maxlength="50" value="<%=agstrAspSubMail%>"></td></tr>
<tr height="26px">
        <td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">取引銀行</font></td>
        <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
            <select size="1" id="GinkoCdList" name="selGinkoCdList" style="HEIGHT:22px;WIDTH:270px"
             onchange="afSetEtc();">
            </select>
            <input type="text" name="txtSrchGinko" value size="10" maxlength="4" style="HEIGHT:22px;">
            <input type="button" value="検索" name="btnSrchGinko" id="btnSrchGinko" style="HEIGHT:22px;WIDTH:50px;"
             onclick="csjChkSearchSyukeiCode(frmKakunin.txtSrchGinko,'銀行コード',4,1)"></td></tr>
    <tr height="26px">
        <td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">取引銀行支店</font></td>
        <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
            <select size="1" id="ShitenCdList" name="selShitenCdList" style="HEIGHT:22px;WIDTH:270px"></select>
            <input type="text" name="txtSrchShiten" value size="10" maxlength="4" style="HEIGHT:22px;">
            <input type="button" value="検索" name="btnSrchShiten" id="btnSrchShiten" style="HEIGHT:22px;WIDTH:50px;"
             onclick="csjChkSearchSyukeiCode(frmKakunin.txtSrchShiten,'支店コード',4,2);">
            </td></tr>
            <input type="hidden" id="GinkoCdList_InitValue"           value="<% = aglngGinkoCd %>">
            <input type="hidden" id="ShitenCdList_InitValue"          value="<% = aglngGinkoshitenCd %>">
            <input type="hidden" id="ShitenCdList_FlagNoSelect"       value="2">
            <input type="hidden" id="ShitenCdList_idGinkoSelect"      value="GinkoCdList">
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">預金種別</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selYokinList" style="HEIGHT:22px; WIDTH:80px">
<%	select case cint(aglngselYokinList) 
	case 0	%>
			<option value="0" selected>普通</option>
			<option value="1">当座</option>
			<option value="9">選択なし</option>
<%	case 1	%>
			<option value="0">普通</option>
			<option value="1" selected>当座</option>
			<option value="9">選択なし</option>
<%	case 9	%>		
			<option value="0">普通</option>
			<option value="1">当座</option>
			<option value="9" selected>選択なし</option>
<%	end select	%>
			</select></td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">口座番号</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtKouzaNo" style="HEIGHT:22px;WIDTH:80px" maxlength="7" value="<%=agstrKouzaNo%>"><span id="idKouza"></span></td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">口座名</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtKouzaNm" style="HEIGHT:22px;WIDTH:270px" maxlength="50" value="<%=agstrKouzaNm%>"><span id="idKouzaNm"></span></td></tr>
    <tr height="26px">
        <td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">適格請求書発行事業者登録番号</font></td>
        <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<font color="black"><%=INITIALS_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO%></font>
            <input name="txtSeikyusyoHakkouZigyosyaNo" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" value="<%=agstrSeikyusyoHakkouZigyosyaNo%>"
		</td>
    </tr>
    <tr height="26px">
        <td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">代表消費税率区分</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
<%          If (cint(agintDaihyoTaxRateKubun) = 0) then %>
		        <label>
			        <input type="radio" name="radDaihyoTaxRateKubun" value="0" checked>軽減税率
			    </label>
			    <label>
			        <input type="radio" name="radDaihyoTaxRateKubun" value="1">標準税率
			    </label>
<%          Else %>
		        <label>
			        <input type="radio" name="radDaihyoTaxRateKubun" value="0">軽減税率
		        </label>
		        <label>
			        <input type="radio" name="radDaihyoTaxRateKubun" value="1" checked>標準税率
		        </label>
<%          End If %>
		</td>
	</tr>

	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">合計端数桁数</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selHasuuketaList" style="HEIGHT: 22px; WIDTH: 80px">
<%	select Case cint(aglngselHasuuketaList)
	Case 3	%>
			<option value="1">1円</option>
			<option value="2">10円</option>
			<option value="3" selected>100円</option>
<%	Case 2	%>
			<option value="1">1円</option>
			<option value="2" selected>10円</option>
			<option value="3">100円</option>
<%	Case else	%>
			<option value="1" selected>1円</option>
			<option value="2">10円</option>
			<option value="3">100円</option>
<%	End select	%>
			</select></td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">合計端数処理区分</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selHasuusyoriList" style="HEIGHT:22px;WIDTH:80px">
<%	select Case cint(aglngselHasuusyoriList)
	Case 0	%>
			<option value="0" selected>切捨て</option>
			<option value="1">四捨五入</option>
			<option value="2">切上げ</option>
<%	Case 1	%>
			<option value="0">切捨て</option>
			<option value="1" selected>四捨五入</option>
			<option value="2">切上げ</option>
<%	Case else	%>
			<option value="0">切捨て</option>
			<option value="1">四捨五入</option>
			<option value="2" selected>切上げ</option>
<%	End select	%>
			</select></td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">消費税区分</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selZeiList" style="HEIGHT:22px;WIDTH:80px">
<%	select Case cint(aglngselZeiList)
	Case 2	%>
			<option value="0">外税</option>
			<option value="1">内税</option>
			<option value="2" selected>非課税</option>
<%	Case 1	%>
			<option value="0">外税</option>
			<option value="1" selected>内税</option>
			<option value="2">非課税</option>
<%	Case else	%>
			<option value="0" selected>外税</option>
			<option value="1">内税</option>
			<option value="2">非課税</option>
<%	End select	%>
			</select></td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">消費税計算区分</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selZeikeisanList" style="HEIGHT:22px;WIDTH:110px">
<%	select case cint(aglngselZeikeisanList) 
	case 2	%>
			<option value="0">企業請求単位</option>
			<option value="2" selected>店舗請求単位</option>
			<option value="1">伝票単位</option>
<%	case 1	%>
			<option value="0">企業請求単位</option>
			<option value="2">店舗請求単位</option>
			<option value="1" selected>伝票単位</option>
<%	case else	%>	
			<option value="0" selected>企業請求単位</option>
			<option value="2">店舗請求単位</option>
			<option value="1">伝票単位</option>
<%	end select	%>
			</select></td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">消費税端数桁数</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selZeiketaList" style="HEIGHT:22px;WIDTH:80px">
<%	select Case cint(aglngselZeiketaList)
	Case 3	%>
			<option value="1">1円</option>
			<option value="2">10円</option>
			<option value="3" selected>100円</option>
<%	Case 2	%>
			<option value="1">1円</option>
			<option value="2" selected>10円</option>
			<option value="3">100円</option>
<%	Case else	%>
			<option value="1" selected>1円</option>
			<option value="2">10円</option>
			<option value="3">100円</option>
<%	End select	%>
			</select></td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">消費税端数処理区分</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selZeisyoriList" style="HEIGHT:22px;WIDTH:80px">
<%	select Case cint(aglngselZeisyoriList)
	Case 0	%>
			<option value="0" selected>切捨て</option>
			<option value="1">四捨五入</option>
			<option value="2">切上げ</option>
<%	Case 1	%>
			<option value="0">切捨て</option>
			<option value="1" selected>四捨五入</option>
			<option value="2">切上げ</option>
<%	Case else	%>
			<option value="0">切捨て</option>
			<option value="1">四捨五入</option>
			<option value="2" selected>切上げ</option>
<%	End select	%>
			</select></td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注区分</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selHattyuList" style="HEIGHT:22px;WIDTH:100px" onchange="afSetimg();">
<%	select Case cstr(aglngselHattyuList)
	Case "0"	%>
			<option value="2">ＷＥＢ</option>
			<option value="0" selected>ＷＥＢ(DAT)</option>
			<option value="1">ＦＴＰ</option>
			<option value="3">ＦＡＸ</option>
			<option value="4">不参加</option>
<%	Case "1"	%>
			<option value="2">ＷＥＢ</option>
			<option value="0">ＷＥＢ(DAT)</option>
			<option value="1" selected>ＦＴＰ</option>
			<option value="3">ＦＡＸ</option>
			<option value="4">不参加</option>
<%	Case "3"	%>
			<option value="2">ＷＥＢ</option>
			<option value="0">ＷＥＢ(DAT)</option>
			<option value="1">ＦＴＰ</option>
			<option value="3" selected>ＦＡＸ</option>
			<option value="4">不参加</option>
<%	Case "4"	%>
			<option value="2">ＷＥＢ</option>
			<option value="0">ＷＥＢ(DAT)</option>
			<option value="1">ＦＴＰ</option>
			<option value="3">ＦＡＸ</option>
			<option value="4" selected>不参加</option>
<%	Case else	%>
			<option value="2" selected>ＷＥＢ</option>
			<option value="0">ＷＥＢ(DAT)</option>
			<option value="1">ＦＴＰ</option>
			<option value="3">ＦＡＸ</option>
			<option value="4">不参加</option>
<%	End select	%>
			</select></td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">TOHO連携受注ファイル形式区分</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="hidJyutyuFileKbn" style="HEIGHT:22px;WIDTH:100px">
<%	if cint(aglngJyutyuFileKbn)=1 then	%>
			<option value="1" selected>ＤＡＴ</option>
			<option value="2">ＣＳＶ</option>
<%	else	%>
			<option value="1">ＤＡＴ</option>
			<option value="2" selected>ＣＳＶ</option>
<%	end if	%>
			</select></td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">FTPｴﾗｰ送信区分</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="hidFtpError" style="HEIGHT:22px;WIDTH:100px">
<%	if cint(agintFtpErr)=0 then%>
			<option value="0" selected>不要</option>
			<option value="1">必要</option>
<%	else	%>
			<option value="0">不要</option>
			<option value="1" selected>必要</option>
<%	end if	%>
			</select></td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注FAX番号1</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtHattyuFax1" style="HEIGHT:22px;WIDTH:120px" maxlength="13" value="<%=aglngHattyuFax1%>"><span id="hattyuFax1"></span>(例) 999-999-9999</td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注FAX番号2</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtHattyuFax2" style="HEIGHT:22px;WIDTH:120px" maxlength="13" value="<%=aglngHattyuFax2%>"><span id="hattyuFax2"></span>(例) 999-999-9999</td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">支払通知書明細区分</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selMeisaiList" style="HEIGHT:22px;WIDTH:80px">
<%	if cint(aglngselMeisaiList)=0 then	%>
			<option value="0" selected>有り</option>
			<option value="1">無し</option>
<%	else	%>
			<option value="0">有り</option>
			<option value="1" selected>無し</option>
<%	end if	%>
			</select></td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">自社開始伝票番号</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtKaishiNo" style="text-align:right;HEIGHT:22px;WIDTH:80px" maxlength="8" value="<%=aglngKaishiNo%>"><%=NECESSARY_HTML%></td></tr>		  
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">自社終了伝票番号</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtSyuryoNo" style="text-align:right;HEIGHT:22px;WIDTH:80px" maxlength="8" value="<%=aglngSyuryoNo%>"><%=NECESSARY_HTML%></td></tr>
	<tr HEIGHT="26">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">自社最終伝票番号</font></td>
		<td nowrap width="80px" style="padding-right:360px;" bgcolor="<% = MASTER_TABLE_FIELD %>" align="right">
            <% = aglngSaisyuNo %>
			<input type="hidden" name="txtSaisyuNo" value="<% = aglngSaisyuNo %>"></td></tr>
	<tr height="26px">
		<td bgcolor=<%cwStr(MASTER_TABLE_TITLE) %>><font color="white">ファイル出力先区分</font></td>
		<td nowrap bgcolor=<%cwStr(MASTER_TABLE_FIELD) %>>
			<select id="lngOutDataRenkeiKubun" name="lngOutDataRenkeiKubun" style = "width:200px;" onchange="<%cwStr(xCheckServerPathMatch) %>asChangeOutDataRenkeiKubun(this.value)">
				<% Call csMakeTblList3(agstrOutDataRenkeiPath.RecordTbl, agstrOutDataRenkeiPath.RecordCnt, P_CON_OUTDATA_RENKEI_KANRI_OUTPUT_KBN, P_CON_OUTDATA_RENKEI_KANRI_DISPLAY_NAME, aglngOutDataRenkeiKubun, NULL,NULL ) %>
		    </select>
		</td>
	</tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">受注データサーバーパス</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" id="idJutyupath">&nbsp;<%=agstrJyutyusv%></td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">受注データローカルパス</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtJyutyulocal" style="HEIGHT:22px;WIDTH:270px" maxlength="50" value="<%=agstrJyutyulocal%>">
			<input name="txtJyutyusv" type="hidden" value="<%=agstrJyutyusv%>"></td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">出庫データサーバーパス</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" id="idSyukkopath">&nbsp;<%=agstrSyukkosv%></td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">出庫データローカルパス</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtSyukkolocal" style="HEIGHT:22px;WIDTH:270px" maxlength="50" value="<%=agstrSyukkolocal%>">
			<input name="txtSyukkosv" type="hidden" value="<%=agstrSyukkosv%>"></td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">支払データサーバーパス</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" id="idShiharaipath">&nbsp;<%=agstrShiharaisv%></td></tr>  
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">支払データローカルパス</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtShiharailocal" style="HEIGHT:22px;WIDTH:270px" maxlength="50" value="<%=agstrShiharailocal%>">
			<input name="txtShiharaisv" type="hidden" value="<%=agstrShiharaisv%>"></td></tr>  					                 
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">食材データサーバーパス</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" id="idSyokuzaipath">&nbsp;<%=agstrSyokuzaisv%></td></tr>  
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">食材データローカルパス</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtSyokuzailocal" style="HEIGHT:22px;WIDTH:270px" maxlength="50" value="<%=agstrSyokuzailocal%>">
			<input name="txtSyokuzaisv" type="hidden" value="<%=agstrSyokuzaisv%>"></td></tr>  					                 
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">食の安心情報サービス</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="hidFDBKbn" style="HEIGHT:22px;WIDTH:100px">
<%	if cstr(agintFDBKbn)="0" then%>
			<option value="0" selected>利用しない</option>
			<option value="1">利用する</option>
<%	else	%>
			<option value="0">利用しない</option>
			<option value="1" selected>利用する</option>
<%	end if	%>
			</select></td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">FDB担当窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtFDBMail" style="HEIGHT:22px;WIDTH:270px" maxlength="50" value="<%=agstrFDBMail%>">
		</td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">FDB加入</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="hidFinetKbn" style="HEIGHT:22px;WIDTH:100px">
<%	if cstr(agintFinetKbn)="0" then%>
			<option value="0" selected>未加入</option>
			<option value="1">加入</option>
<%	else	%>
			<option value="0">未加入</option>
			<option value="1" selected>加入</option>
<%	end if	%>
			</select></td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所無しユーザ全営業所操作ﾌﾗｸﾞ</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
		<%	if agintNoEigyoUserAllOperationFlg then %>
			<input type="checkbox" name="chkNoEigyoUserAllOperationFlg" value="1" checked>営業所ログイン指定無しの場合、全営業所を参照可とする
		<%	else %>
			<input type="checkbox" name="chkNoEigyoUserAllOperationFlg" value="1">営業所ログイン指定無しの場合、全営業所を参照可とする
		<%	end if %>
		</td>
	</tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">利用規約ページ表示区分</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
		<% select case cint(agintRiyoKiyakuKubun) 
			case 0	%>
				<label>
			        <input type="radio" name="radRiyoKiyakuKubun" value="0" checked>表示しない
			    </label>
			    <label>
			        <input type="radio" name="radRiyoKiyakuKubun" value="1">表示する
			    </label>
			<% case 1 %>
				<label>
			        <input type="radio" name="radRiyoKiyakuKubun" value="0">表示しない
			    </label>
			    <label>
			        <input type="radio" name="radRiyoKiyakuKubun" value="1" checked>表示する
			    </label>
			<% case 2 %>
				<label>
			        表示する　※同意済
                    <input type="hidden" name="radRiyoKiyakuKubun" value="2">
			    </label>
		<%	end select	%>
		</td>
	</tr>
	</tr><!--電子帳簿利用設定(納品明細書)・電子帳簿利用開始年月(納品明細書)　追加-->
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">電子帳簿利用設定(納品明細書)</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
<%         If Cint(agintDensiChoboRiyouSetteiNouhin) = 0 then %>
			<label for="radDensiChoboRiyouSetteiNouhin0" >
				<input type="radio" name="radDensiChoboRiyouSetteiNouhin" id="radDensiChoboRiyouSetteiNouhin0" value="0" onclick="asChgDensiChoboRiyouSetteiNouhin();" checked>利用しない
			</label>
			<label for="radDensiChoboRiyouSetteiNouhin1" >
				<input type="radio" name="radDensiChoboRiyouSetteiNouhin" id="radDensiChoboRiyouSetteiNouhin1" value="1" onclick="asChgDensiChoboRiyouSetteiNouhin();">利用する
			</label>
<%         Else%>
			<label for="radDensiChoboRiyouSetteiNouhin0" >
				<input type="radio" name="radDensiChoboRiyouSetteiNouhin" id="radDensiChoboRiyouSetteiNouhin0" value="0" onclick="asChgDensiChoboRiyouSetteiNouhin();">利用しない
			</label>
			<label for="radDensiChoboRiyouSetteiNouhin1" >
				<input type="radio" name="radDensiChoboRiyouSetteiNouhin" id="radDensiChoboRiyouSetteiNouhin1" value="1" onclick="asChgDensiChoboRiyouSetteiNouhin();" checked>利用する
			</label>
<%         End If %>
		</td>
	</tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">電子帳簿利用開始年月(納品明細書)</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
               <input type ="text" name="txtDensiChoboStartYNouhin" style="width: 37px; height: 22px; text-align: right;" maxlength="4" value="<%= Left(agstrDensiChoboRiyouNenGetsuNouhin,4)%>">
               年
			<select size="1" name="selDensiChoboStartMNouhin" style="width: 40px; height: 22px;  text-align: right;" >
<%             i = ""%>
                   <option value="" ><%=i%></option>
<%                 if agstrDensiChoboRiyouNenGetsuNouhin <> "" then
                       for i=1 to 12
                       	if i = cint(right(agstrDensiChoboRiyouNenGetsuNouhin,2)) then
	                        %><option value="<%=i%>" selected><%=i%></option><%
	                    else
	                        %><option value="<%=i%>"><%=i%></option><%
	                    end if
                       next
                   else%>
<%                     for i=1 to 12
	                        %><option value="<%=i%>"><%=i%></option><%
                       next
                   end if
%>             <input type="hidden" name="hidDensiChoboStartYMNouhin" value="<%= agstrDensiChoboRiyouNenGetsuNouhin%>">
			</select>
               月
		</td>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"colspan="2" align="center"><font color="white">緊急連絡先</font></td>
	</tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】FAX</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtKinkyuFax" style="HEIGHT:22px;WIDTH:130px" maxlength="13" value="<%=aglngKinkyuFax%>"><span id="hattyuFax1"></span>(例) 999-999-9999</td></tr>
	<tr height="26px">
	    <td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】担当窓口</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtKinkyuTanto" style="HEIGHT:22px;WIDTH:200px" maxlength="100" value="<%=agstrKinkyuTanto%>">(氏名)</td></tr> 
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】電話番号</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtKinkyuTelNo" style="HEIGHT:22px;WIDTH:130px" maxlength="13" value="<%=agstrKinkyuTelNo%>">(例) 999-999-9999</td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】ﾒｰﾙｱﾄﾞﾚｽ</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtKinkyuMail" style="HEIGHT:22px;WIDTH:270px" maxlength="50" value="<%=agstrKinkyuMail%>"></td></tr> 
<%
end Sub
%>

<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/05 Ver 001 版数を001とする  by 田中
'*  更新履歴　: 2009/01/20 Rev 9.1.20 項目『FDB使用区分』『FDB担当窓口ﾒｰﾙｱﾄﾞﾚｽ』追加 by 大庭
'*          　: 2009/05/29 Rev 9.5.29 項目『Finet使用区分』追加 by 大庭
'*            : 2010/05/20 Rev 10.5.20 2003サーバ移行対応 by M.Iiduka
'*            : 2011/05/18 Rev 11.5.18 M_仕入先_申請、M_緊急連絡先_取引先、MP_お知らせ更新処理追加 by 江崎
'*            : 2012/10/11 Rev 12.10.1 エラー内容を変数に格納 by 井上
'*            : Rev 17.3.2  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理）WITH(NOLOCK)追加 by 酒匂
'*            : Rev 17.3.30 No.17_008 会員様個人情報の名称(企業・店舗・仕入先・営業所・メーカー)自動変更機能（s-54） by チュン
'*            : Rev 19.3.14 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号、代表消費税率区分追加 by田原
'*            : Rev 24.1.16　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
'*            : Rev 24.9.30 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 高柳
'************************************************************************
	Dim agstrTemp	'検索結果格納変数
	Dim apintRecCont	'更新レコード件数
	Dim xSql
	Dim apintInfoReturn		'お知らせ登録実行結果
	Dim xErrNo
	Dim xErrMsg
    Dim xPreUpdateServerDrive   '更新前のサーバードライブ名
	Dim xShimeCheckFlg          '発注締チェック
    Dim xstrShiiresakiMeishou
on error resume next

	'データベース接続
'	call cfConnectDatabase
	
	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	'call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):ﾏｽﾀ存在ﾁｪｯｸ", CON_DEBUG,"gmf110")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e		
	
	if aglngGinkoCd<>"0" then
		'M_銀行存在チェック
		xStr ="select 銀行CD from M_銀行 WITH(NOLOCK) "
		xStr = xStr & "where 銀行CD = " & aglngGinkoCd
		if cfGetSearchData(xStr,agstrTemp,false) <> SQL_SUCCESS then
			Response.Redirect ("../../common/errorselect.asp?errorCd=2")
			exit sub
		end if
	
		'M_銀行支店存在チェック
		xStr ="select 銀行支店CD from M_銀行支店  WITH(NOLOCK) "
		xStr = xStr & "where 銀行支店CD = " & aglngGinkoshitenCd
		if cfGetSearchData(xStr,agstrTemp,false) <> SQL_SUCCESS then
			Response.Redirect ("../../common/errorselect.asp?errorCd=2")
			exit sub
		end if
	else
		aglngGinkoCd=0
		aglngGinkoshitenCd=0
	end if

	'SQL文作成
	xStr = "select * from M_仕入先 WITH(NOLOCK) where 仕入先CD = " & aglngShiiresakiCd
	
	objRS.Open xStr,objConn,3,3
    
    'サーバードライブ名取得
    xPreUpdateServerDrive = CStr(objRS("ﾌｧｲﾙ出力先区分").value)

	call asHTML_HEADDER
	
	if objRS.EOF then
		objRS.close
		'データがすでに削除されている時の処理
		call asDisplayMsg(9)
	else
        xstrShiiresakiMeishou = objRS("仕入先名称")

		objRS.close
    
	    'サーバーパスのドライブが変わっていなければ、発注締処理チェックを行わない		
        If xPreUpdateServerDrive <> agstrFileOutputKubun Then
            xShimeCheckFlg = True
        Else
            xShimeCheckFlg = False
        End If

        '発注締チェック
        If xShimeCheckFlg Then
            If Not afCheckHacchuJime Then
                Exit Sub        
            End If
        End If

		if cint(aglngselHattyuList)=1 or cint(aglngselHattyuList)=0 then
			if not(asDriveChk()) then 
				exit sub
			end if
		end if
		'データ更新
'		objRS("仕入先名称") = agstrShiiresakiNm
'		objRS("仕入先カナ名称") = agstrShiiresakiKana 
'		objRS("仕入先略称") = agstrShiiresakiRyaku
'		objRS("代表者名") = agstrDaihyoNm
'		objRS("所在地郵便番号") = agstrPostNo
'		objRS("所在地１") = agstrAddress1Nm
'		objRS("所在地２") = agstrAddress2Nm
'		objRS("電話番号") = agstrTelNo
'		objRS("FAX番号") = agstrFaxNo
'		objRS("ASP担当窓口") = agstrAspTantou				
'		objRS("ASP担当窓口連絡先") =	agstrAspRenrakusaki		
'		objRS("ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ") = agstrAspMail			
'		objRS("ASP担当窓口副窓口") = agstrAspSubTantou			
'		objRS("ASP担当窓口副窓口連絡先") = agstrAspSubRenrakusaki	
'		objRS("ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ") = agstrAspSubMail				
'		objRS("取引銀行CD") = aglngGinkoCd
'		objRS("取引銀行支店CD") = aglngGinkoshitenCd  
'		objRS("預金種別") = aglngselYokinList
'		objRS("口座番号") = agstrKouzaNo
'		objRS("口座名") = agstrKouzaNm
'		objRS("合計端数桁数") = aglngselHasuuketaList
'		objRS("合計端数処理区分") = aglngselHasuusyoriList
'		objRS("消費税区分") = aglngselZeiList
'		objRS("消費税計算区分") = aglngselZeikeisanList
'		objRS("消費税端数桁数") = aglngselZeiketaList
'		objRS("消費税端数処理区分") = aglngselZeisyoriList
'		objRS("発注区分") = aglngselHattyuList
'		objRS("発注FAX番号1") = aglngHattyuFax1
'		objRS("発注FAX番号2") = aglngHattyuFax2
'		objRS("支払通知書明細区分") = aglngselMeisaiList
'		objRS("自社開始伝票番号")	 = aglngKaishiNo	
'		objRS("自社終了伝票番号")	 = aglngSyuryoNo
'		objRS("自社最終伝票番号") = aglngSaisyuNo
'		objRS("受注データサーバーパス") = agstrJyutyusv
'		objRS("受注データローカルパス") = agstrJyutyulocal 
'		objRS("出庫データサーバーパス") = agstrSyukkosv
'		objRS("出庫データローカルパス") = agstrSyukkolocal
'		objRS("支払データサーバーパス") = agstrShiharaisv
'		objRS("支払データローカルパス") = agstrShiharailocal
'		objRS("食材データサーバーパス") = agstrSyokuzaisv
'		objRS("食材データローカルパス") = agstrSyokuzailocal
'		objRS("ユーザID") = aglngUserCd
'		objRS("更新日付") = cfSetDatetime() 
'		objRS.Update 

		'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
		'call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):ﾃﾞｰﾀ更新", CON_DEBUG,"gmf110")
		'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e		
	
		objConn.BeginTrans
	
    '画面.仕入先名称を変更した場合、ユーザ情報の更新を行う
    '☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
    '☆ M_ユ―ザ更新                   ☆
    '☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
    if (xstrShiiresakiMeishou <> agstrShiiresakiNm) then
        xStr ="UPDATE M_ユーザ SET "
        xStr = xStr & "企業名称 = '" & agstrShiiresakiNm & "',"
        xStr = xStr & "更新日付 = '" & cfSetDatetime() & "'"
        xStr = xStr & " WHERE 企業CD = " & aglngShiiresakiCd
        xStr = xStr & " AND 利用者区分 = " & CON_SIIRE

        objConn.EXECUTE xStr,apintRecCont
        xErrNo=err.number
		xErrMsg=err.Description
        if xErrNo<>0 then
		'ﾒｯｾｰｼﾞ表示
			'ｴﾗｰﾛｸﾞ出力
			call csOutputLogTxt(xErrNo, "asKoushinHTML(meisai.asp):ﾃﾞｰﾀ更新[" & xErrMsg & "]", "Error","gmf110")
			CALL csInsLog(1,xStr,0,xErrNo,xErrMsg,FALSE)
			objConn.RollbackTrans
			call asDisplayMsg(99)
			exit sub
	    else
			CALL csInsLog(1,xStr,apintRecCont,xErrNo,xErrMsg,FALSE)
		end if
    end if	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_仕入先の更新                ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		xStr = "UPDATE M_仕入先 SET "
		xStr = xStr & "仕入先名称 = '" & agstrShiiresakiNm & "',"
		xStr = xStr & "仕入先カナ名称 = '" & agstrShiiresakiKana & "',"
		xStr = xStr & "仕入先略称 = '" & agstrShiiresakiRyaku & "',"
		xStr = xStr & "代表者名 = '" & agstrDaihyoNm & "',"
		xStr = xStr & "所在地郵便番号 = '" & agstrPostNo & "',"
		xStr = xStr & "所在地１ = '" & agstrAddress1Nm & "',"
		xStr = xStr & "所在地２ = '" & agstrAddress2Nm & "',"
		xStr = xStr & "電話番号 = '" & agstrTelNo & "',"
		xStr = xStr & "FAX番号 = '" & agstrFaxNo & "',"
		xStr = xStr & "ASP担当窓口 = '" & agstrAspTantou & "',"				
		xStr = xStr & "ASP担当窓口連絡先 = '" & agstrAspRenrakusaki & "',"		
		xStr = xStr & "ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ = '" & agstrAspMail & "',"			
		xStr = xStr & "ASP担当窓口副窓口 = '" & agstrAspSubTantou & "',"			
		xStr = xStr & "ASP担当窓口副窓口連絡先 = '" & agstrAspSubRenrakusaki & "',"	
		xStr = xStr & "ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ = '" & agstrAspSubMail & "',"				
		xStr = xStr & "取引銀行CD = " & aglngGinkoCd & ","
		xStr = xStr & "取引銀行支店CD = " & aglngGinkoshitenCd & ","  
		xStr = xStr & "預金種別 = " & aglngselYokinList & ","
		xStr = xStr & "口座番号 = '" & agstrKouzaNo & "',"
		xStr = xStr & "口座名 = '" & agstrKouzaNm & "',"
		xStr = xStr & "合計端数桁数 = " & aglngselHasuuketaList & ","
		xStr = xStr & "合計端数処理区分 = " & aglngselHasuusyoriList & ","
		xStr = xStr & "消費税区分 = " & aglngselZeiList & ","
		xStr = xStr & "消費税計算区分 = " & aglngselZeikeisanList & ","
		xStr = xStr & "消費税端数桁数 = " & aglngselZeiketaList & ","
		xStr = xStr & "消費税端数処理区分 = " & aglngselZeisyoriList & ","
		xStr = xStr & "発注区分 = " & aglngselHattyuList & ","
		xStr = xStr & "受注ファイル区分 = " & aglngJyutyuFileKbn & ","
		xStr = xStr & "FTPｴﾗｰ送信区分 = " & agintFtpErr & ","
		xStr = xStr & "発注FAX番号1 = '" & aglngHattyuFax1 & "',"
		xStr = xStr & "発注FAX番号2 = '" & aglngHattyuFax2 & "',"
		xStr = xStr & "支払通知書明細区分 = " & aglngselMeisaiList & ","
		xStr = xStr & "自社開始伝票番号 = " & aglngKaishiNo & ","	
		xStr = xStr & "自社終了伝票番号 = " & aglngSyuryoNo & ","
'		xStr = xStr & "自社最終伝票番号 = " & aglngSaisyuNo & ","
		xStr = xStr & "受注データサーバーパス = '" & agstrJyutyusv & "',"
		xStr = xStr & "受注データローカルパス = '" & agstrJyutyulocal & "'," 
		xStr = xStr & "出庫データサーバーパス = '" & agstrSyukkosv & "',"
		xStr = xStr & "出庫データローカルパス = '" & agstrSyukkolocal & "',"
		xStr = xStr & "支払データサーバーパス = '" & agstrShiharaisv & "',"
		xStr = xStr & "支払データローカルパス = '" & agstrShiharailocal & "',"
		xStr = xStr & "食材データサーバーパス = '" & agstrSyokuzaisv & "',"
		xStr = xStr & "食材データローカルパス = '" & agstrSyokuzailocal & "',"
		xStr = xStr & "FDB使用区分 = " & agintFDBKbn & ","
		xStr = xStr & "FDB担当窓口ﾒｰﾙｱﾄﾞﾚｽ = '" & agstrFDBMail & "',"		
		xStr = xStr & "FINET使用区分 = " & agintFinetKbn & ","
		xStr = xStr & "ﾌｧｲﾙ出力先区分 = " & agstrFileOutputKubun & ","
        If agstrSeikyusyoHakkouZigyosyaNo <> "" Then
             xStr = xStr & "適格請求書発行事業者登録番号 = '" & INITIALS_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO & agstrSeikyusyoHakkouZigyosyaNo & "',"
        Else
            xStr =	xStr &	"適格請求書発行事業者登録番号 = '',"
        End If
		xStr = xStr & "消費税率区分 = " & agintDaihyoTaxRateKubun & ","
    	xStr = xStr & "営業所無しユーザ全営業所操作フラグ = " & agintNoEigyoUserAllOperationFlg & ","
    	xStr = xStr & "利用規約表示区分 = " & agintRiyoKiyakuKubun & ","
		xStr = xStr & "ユーザID = '" & aglngUserCd & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime() & "'"
        xStr =  xStr &  ",電子帳簿利用区分_納品明細書 = " & agintDensiChoboRiyouSetteiNouhin
        If agintDensiChoboRiyouSetteiNouhin = 1 Then
            xStr =  xStr &  ",電子帳簿利用開始年月_納品明細書 = '" & agstrDensiChoboRiyouNenGetsuNouhin & "'"
        End If
		xStr = xStr & " where 仕入先CD = " & aglngShiiresakiCd
		objConn.EXECUTE xStr,apintRecCont
	
		xErrNo=err.number
		xErrMsg=err.Description
		if xErrNo<>0 then
		'ﾒｯｾｰｼﾞ表示
			'ｴﾗｰﾛｸﾞ出力
			call csOutputLogTxt(xErrNo, "asKoushinHTML(meisai.asp):ﾃﾞｰﾀ更新[" & xErrMsg & "]", "Error","gmf110")
			CALL csInsLog(1,xStr,0,xErrNo,xErrMsg,FALSE)
			objConn.RollbackTrans
			call asDisplayMsg(99)
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,xErrNo,xErrMsg,FALSE)
		end if
	end if
	
	'契約日未入力(請求マスタメンテ前)のデータのみ更新対象とするように変更 by yamamura Rev 10.12.1
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  D_請求の更新                  ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xStr = "UPDATE D_請求 SET "
	xStr = xStr & "郵便番号 = '" & agstrPostNo & "',"
	xStr = xStr & "住所1 = '" & agstrAddress1Nm & "',"
	xStr = xStr & "住所2 = '" & agstrAddress2Nm & "',"
	xStr = xStr & "更新日付 = '" & cfSetDatetime() & "'"
	xStr = xStr & " WHERE 企業区分=2 AND 企業CD = " & aglngShiiresakiCd
	xStr = xStr & " AND IsNull(契約開始日,'')=''"
	
	objConn.EXECUTE xStr
	xErrNo=err.number
	xErrMsg=err.Description
	if xErrNo<>0 then
		'メッセージ表示
		call csOutputLogTxt(xErrNo, "asKoushinHTML(meisai.asp):" & xErrMsg & "【SQL】" & xStr, "Error", "gmf110")
		CALL csInsLog(1,xStr,0,xErrNo,xErrMsg,FALSE)
		objConn.RollbackTrans
		call asDisplayMsg(99)
		exit sub
	else
		CALL csInsLog(1,xStr,1,xErrNo,xErrMsg,FALSE)
	end if	

	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_仕入先_申請の更新           ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'反映更新ボタン押下後のみ更新
	if agintHaneiFlg = "1" then
		xStr = " UPDATE M_仕入先_申請 SET " & _
			   "        反映済ﾌﾗｸﾞ = 1," & _
			   "        更新日付 = '" & cfSetDatetime() & "'" & _
			   "  WHERE 仕入先CD=" & aglngShiiresakiCd & _
			   "    AND 反映済ﾌﾗｸﾞ=0"
		objConn.EXECUTE xStr,apintRecCont
		xErrNo=err.number
		xErrMsg=err.Description
		if xErrNo<>0 then
			'メッセージ表示
			call csOutputLogTxt(xErrNo, "asKoushinHTML(meisai.asp):ﾃﾞｰﾀ更新(M_仕入先_申請)[" & xErrMsg & "]", "Error","gmf110")
			CALL csInsLog(1,xStr,0,xErrNo,xErrMsg,FALSE)
			objConn.RollbackTrans
			call asDisplayMsg(99)
			exit sub
		else
			CALL csInsLog(1,xStr,1,xErrNo,xErrMsg,FALSE)
		end if	
	end if

    

	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_緊急連絡先_取引先の更新 (なければ登録、あれば更新   ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xStr = " SELECT " & _
		   "        ID" & _
		   "   FROM M_緊急連絡先_取引先 WITH(NOLOCK) " & _
		   "  WHERE 企業CD='" & aglngShiiresakiCd & "'" & _
		   "    AND 枝=0"	

	'緊急連絡先IDが入っている場合
	if agintKinkyuID <> "" then
		xStr = xStr & _
		       "    AND ID='" & agintKinkyuID & "'"
	end if

	objRS.Open xStr,objConn,3
	
	if objRS.EOF then
		objRS.close
		'データが存在しない場合(登録)
		xStr = "INSERT INTO M_緊急連絡先_取引先 (" & _
			   "       企業CD," & _
		       "       枝," & _
		       "       郵便番号," & _
		       "       住所," & _
		       "       住所２," & _
		       "       会社名," & _
		       "       FAX1," & _
		       "       Eﾒｰﾙｱﾄﾞﾚｽ1," & _
		       "       電話番号," & _
		       "       担当者" & _
			   ") VALUES (" & _
			   "'" & aglngShiiresakiCd & "'," & _
			   "0," & _
			   "'" & agstrPostNo & "'," & _
			   "'" & agstrAddress1Nm & "'," & _
			   "'" & agstrAddress2Nm & "'," & _
			   "'" & agstrShiiresakiNm & "'," & _
			   "'" & aglngKinkyuFax & "'," & _
			   "'" & agstrKinkyuMail & "'," & _
			   "'" & agstrKinkyuTelNo & "'," & _
			   "'" & agstrKinkyuTanto & "'" & _
			   ")"

	else
		objRS.close
		'データが存在する場合(更新)
		xStr = "UPDATE M_緊急連絡先_取引先 SET " & _
		       "       郵便番号=" & "'" & agstrPostNo & "'," & _
		       "       住所=" & "'" & agstrAddress1Nm & "'," & _
		       "       住所２=" & "'" & agstrAddress2Nm & "'," & _
		       "       会社名=" & "'" & agstrShiiresakiNm & "'," & _
		       "       FAX1=" & "'" & aglngKinkyuFax & "'," & _
		       "       Eﾒｰﾙｱﾄﾞﾚｽ1=" & "'" & agstrKinkyuMail & "'," & _
		       "       電話番号=" & "'" & agstrKinkyuTelNo & "'," & _
		       "       担当者=" & "'" & agstrKinkyuTanto & "'" & _
		       " WHERE ID=" & agintKinkyuID & _
		       "   AND 企業CD='" & aglngShiiresakiCd & "'"
	end if

	objConn.EXECUTE xStr,apintRecCont

	xErrNo=err.number
	xErrMsg=err.Description
	if xErrNo<>0 then
		'メッセージ表示
		call csOutputLogTxt(xErrNo, "asKoushinHTML(meisai.asp):ﾃﾞｰﾀ更新(M_緊急連絡先_取引先)[" & xErrMsg & "]", "Error","gmf110")
		CALL csInsLog(1,xStr,0,xErrNo,xErrMsg,FALSE)
		objConn.RollbackTrans
		call asDisplayMsg(99)
		exit sub
	else
		CALL csInsLog(1,xStr,1,xErrNo,xErrMsg,FALSE)
	end if	

    
	
    objConn.commitTrans

	'PM_請求システム連携_請求階層1プロシージャ実行
    If Not(afProcedureSeikyuKaiso1()) then
        call asDisplayMsg(99)
        exit sub
	End If

	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  MP_お知らせの更新             ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'ASPITお知らせ自動登録関数呼び出し
	if (agstrOshirase ="1") then
		apintInfoReturn = aspitinfo("2", _
								    aglngShiiresakiCd, _
								    agstrShiiresakiNm, _
								    "0", _
								    "", _
									aglngKinkyuFax, _
									agstrKinkyuTanto, _
									agstrKinkyuTelNo, _
									agstrKinkyuMail, _
									1)

		select case apintInfoReturn
		case 0
		'正常終了
			call asDisplayMsg(6)
			exit sub
		case 1
		'ユーザが存在しない
			call asDisplayMsg(24)
		case 2
		'登録失敗
			call asDisplayMsg(23)
		end select
	end if

	call asDisplayMsg(6)

'	call cfCloseDatabase
End sub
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

    afProcedureSeikyuKaiso1 = false

    On Error Resume Next

    'プロシージャを実行
    xSql = ""
	xSql = xSql & "EXEC [dbo].[PM_請求システム連携_請求階層1] "
	xSql = xSql & " @numUserKbn=2"
	xSql = xSql & ",@numKaisou1Cd=" &aglngShiiresakiCd 
    xSql = xSql & ",@numInsertFlg=0"

    'クエリ実行
	objConn.execute xSql

    'DBエラー発生時処理
	If err<>0 Then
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
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/06 Ver 001 版数を001とする  by 田中
'*            : 2011/05/18 Rev 11.5.18 仕入先_申請、緊急連絡先_取引先削除処理追加 by 江崎
'*            : 2012/10/11 Rev 12.10.1 エラー内容を変数に格納 by 井上
'*            : Rev 17.3.2  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理）WITH(NOLOCK)追加 by 酒匂
'************************************************************************
	Dim agstrTemp	'検索結果格納変数
	Dim apintRecCont	'更新レコード件数
	Dim xErrNo
	Dim xErrMsg

on error resume next	'データベース接続
	
	'データベース接続
'	call cfConnectDatabase
	
	'SQL文作成
	xStr = "select * from M_仕入先 WITH(NOLOCK)  where 仕入先CD = " & aglngShiiresakiCd

	objRS.Open xStr,objConn,3,3	
	
'	call asHTML_HEADDER
	if objRS.EOF then
		objRS.close
		'データがすでに削除されている時の処理
		call asDisplayMsg(9)
	else
		'データ削除
'		objRS.Delete
		objRS.close
		
		xStr = "select 仕入先CD from M_企業仕入先  WITH(NOLOCK) where 仕入先CD = " & aglngShiiresakiCd
		xStr = xStr & "UNION select 仕入先CD from M_仕入先営業所  WITH(NOLOCK) where 仕入先CD = " & aglngShiiresakiCd
		xStr = xStr & "UNION select 仕入先CD from M_企業選択  WITH(NOLOCK) where 仕入先CD = " & aglngShiiresakiCd

		objRS.Open xStr,objConn,3,3

		if objRS.EOF then	
			objRS.close

			'トランザクション
			objConn.BeginTrans

			'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
			'call csOutputLogTxt(err.number, "asDelHTML(meisai.asp):ﾃﾞｰﾀ削除", CON_DEBUG,"gmf110")
			'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e		

			'*******************************************************
			'仕入先の削除
			xStr ="DELETE from M_仕入先 where 仕入先CD = " & aglngShiiresakiCd
	
			objConn.execute xStr,apintRecCont

			xErrNo=err.number
			xErrMsg=err.Description
			if xErrNo<>0 then
				'ｴﾗｰﾛｸﾞ出力
				call csOutputLogTxt(xErrNo, "asDelHTML(meisai.asp):ﾃﾞｰﾀ削除[" & xErrMsg & "]", "Error","gmf110")
				CALL csInsLog(1,xStr,0,xErrNo,xErrMsg,FALSE)
				objConn.RollbackTrans
				'ﾒｯｾｰｼﾞ表示
				call asDisplayMsg(99)
				exit sub
			else
				CALL csInsLog(1,xStr,apintRecCont,xErrNo,xErrMsg,FALSE)
			end if
		
			'*******************************************************
			'請求の削除
			xStr ="DELETE from D_請求 where 企業CD = " & aglngShiiresakiCd & " AND 企業区分=2"
	
			objConn.execute xStr,apintRecCont
				
			xErrNo=err.number
			xErrMsg=err.Description
			if xErrNo<>0 then
				'ｴﾗｰﾛｸﾞ出力
				call csOutputLogTxt(xErrNo, "asDelHTML(meisai.asp):ﾃﾞｰﾀ削除(D_請求)[" & xErrMsg & "]", "Error","gmf110")
				CALL csInsLog(1,xStr,0,xErrNo,xErrMsg,FALSE)
				objConn.RollbackTrans
				'ﾒｯｾｰｼﾞ表示
				call asDisplayMsg(99)
				exit sub
			else
				CALL csInsLog(1,xStr,apintRecCont,xErrNo,xErrMsg,FALSE)
			end if
			
			'*******************************************************
			'仕入先_申請の削除
			xStr ="DELETE FROM M_仕入先_申請 WHERE 仕入先CD = " & aglngShiiresakiCd
	
			objConn.execute xStr,apintRecCont
			xErrNo=err.number
			xErrMsg=err.Description
			if xErrNo<>0 then
				'ｴﾗｰﾛｸﾞ出力
				call csOutputLogTxt(xErrNo, "asDelHTML(meisai.asp):ﾃﾞｰﾀ削除(M_仕入先_申請)[" & xErrMsg & "]", "Error","gmf110")
				CALL csInsLog(1,xStr,0,xErrNo,xErrMsg,FALSE)
				objConn.RollbackTrans
				'ﾒｯｾｰｼﾞ表示
				call asDisplayMsg(99)
				exit sub
			else
				CALL csInsLog(1,xStr,apintRecCont,xErrNo,xErrMsg,FALSE)
			end if

			'*******************************************************
			'緊急連絡先_取引先の削除
			xStr ="DELETE FROM M_緊急連絡先_取引先 WHERE 企業CD = '" & aglngShiiresakiCd & "'"
	
			objConn.execute xStr,apintRecCont
			xErrNo=err.number
			xErrMsg=err.Description
			if xErrNo<>0 then
				'ｴﾗｰﾛｸﾞ出力
				call csOutputLogTxt(xErrNo, "asDelHTML(meisai.asp):ﾃﾞｰﾀ削除(緊急連絡先_取引先)[" & xErrMsg & "]", "Error","gmf110")
				CALL csInsLog(1,xStr,0,xErrNo,xErrMsg,FALSE)
				objConn.RollbackTrans
				'ﾒｯｾｰｼﾞ表示
				call asDisplayMsg(99)
				exit sub
			else
				CALL csInsLog(1,xStr,apintRecCont,xErrNo,xErrMsg,FALSE)
			end if


			'コミット
			objConn.CommitTrans

		else
			objRS.close
			call  asDisplayMsg(8)
			exit sub
		end if 
	end if
	
	'ﾒｯｾｰｼﾞ表示
	call asDisplayMsg(5)

'	call cfCloseDatabase
End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/06 Ver 001 版数を001とする  by 田中
'*  更新履歴　: 2009/01/20 Rev 9.1.20 項目『FDB使用区分』『FDB担当窓口ﾒｰﾙｱﾄﾞﾚｽ』追加 by 大庭
'*          　: 2009/05/29 Rev 9.5.29 項目『Finet使用区分』追加 by 土井
'*            : 2010/05/20 Rev 10.5.20 2003サーバ移行対応 by M.Iiduka
'*            : 2011/05/18 Rev 11.5.18 緊急連絡先、お知らせテーブルへの登録処理を追加 by 江崎
'*            : 2012/10/11 Rev 12.10.1 エラー内容を変数に格納 by 井上
'*            : Rev 17.3.2  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理）WITH(NOLOCK)追加 by 酒匂
'*            : Rev 19.3.14 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号、代表消費税率区分追加 by田原
'*            : Rev 24.1.16　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
'*            : Rev 24.9.30 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 高柳
'************************************************************************
Dim agstrTemp			'検索結果格納変数
Dim apintRecCont		'更新レコード件数
Dim xSql
Dim apintInfoReturn		'お知らせ登録実行結果
Dim xErrNo
Dim xErrMsg

on error resume next	
	
	'データベース接続
'	call cfConnectDatabase

	if cint(aglngselHattyuList)=1 or cint(aglngselHattyuList)=0 then
		if not(asDriveChk()) then 
			exit sub
		end if
	end if
	
	if aglngGinkoCd<>"0" then
	
		'M_銀行存在チェック
		xStr ="select 銀行CD from M_銀行 WITH(NOLOCK)  "
		xStr = xStr & "where 銀行CD = " & aglngGinkoCd
		if cfGetSearchData(xStr,agstrTemp,false) <> SQL_SUCCESS then
			Response.Redirect ("../../common/errorselect.asp?errorCd=2")
			exit sub
		end if
	
		'M_銀行支店存在チェック
		xStr ="select 銀行支店CD from M_銀行支店 WITH(NOLOCK)  "
		xStr = xStr & "where 銀行支店CD = " & aglngGinkoshitenCd
		if cfGetSearchData(xStr,agstrTemp,false) <> SQL_SUCCESS then
			Response.Redirect ("../../common/errorselect.asp?errorCd=2")
			exit sub
		end if
	else
		aglngGinkoCd=0
		aglngGinkoshitenCd=0
	end if

'	call cfConnectDatabase
	
	'データ重複チェック
	xStr = "select * from M_仕入先 WITH(NOLOCK) where 仕入先CD = " & aglngShiiresakiCd
	
	objRS.Open xStr,objConn,3
	
	call asHTML_HEADDER
	
	if objRS.EOF = false then
		objRS.close
		%>
		<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center">
		<td nowrap align="center">
		<center><font color="red" size="4"><strong>仕入先コード「<% = aglngShiiresakiCd %>」は登録済みです</strong></font>
		<p>
		<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmJuhuku" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="3">
			<input type="hidden" name="txtShiiresakiCd" value="<% = aglngShiiresakiCd %>">
			<input type="hidden" name="txtShiiresakiNm" value="<% = agstrShiiresakiNm %>">
			<input type="hidden" name="txtShiiresakiKana" value="<% = agstrShiiresakiKana %>">
			<input type="hidden" name="txtShiiresakiRyaku" value="<% = agstrShiiresakiRyaku %>">
			<input type="hidden" name="txtDaihyoNm" value="<% = agstrDaihyoNm %>">
			<input type="hidden" name="txtPostNo" value="<% = agstrPostNo %>">
			<input type="hidden" name="txtAddress1Nm" value="<% = agstrAddress1Nm %>">
			<input type="hidden" name="txtAddress2Nm" value="<% = agstrAddress2Nm %>">
			<input type="hidden" name="txtTelNo" value="<% = agstrTelNo %>">
			<input type="hidden" name="txtFaxNo" value="<% = agstrFaxNo %>">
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
            <input type="hidden" name="txtSeikyusyoHakkouZigyosyaNo" value="<% = agstrSeikyusyoHakkouZigyosyaNo %>">
			<input type="hidden" name="radDaihyoTaxRateKubun" value="<% = agintDaihyoTaxRateKubun %>">
			<input type="hidden" name="selHasuuketaList" value="<% = aglngselHasuuketaList %>">
			<input type="hidden" name="selHasuusyoriList" value="<% = aglngselHasuusyoriList %>">
			<input type="hidden" name="selZeiList" value="<% = aglngselZeiList %>">
			<input type="hidden" name="selZeikeisanList" value="<% = aglngselZeikeisanList %>">
			<input type="hidden" name="selZeiketaList" value="<% = aglngselZeiketaList %>">
			<input type="hidden" name="selZeisyoriList" value="<% = aglngselZeisyoriList %>">
			<input type="hidden" name="selHattyuList" value="<% = aglngselHattyuList %>">
			<input type="hidden" name="hidJyutyuFileKbn" value="<% = aglngJyutyuFileKbn %>">
			<input type="hidden" name="hidFtpError" value="<% = agintFtpErr %>">
			<input type="hidden" name="txtHattyuFax1" value="<% = aglngHattyuFax1 %>">
			<input type="hidden" name="txtHattyuFax2" value="<% = aglngHattyuFax2 %>"> 
			<input type="hidden" name="selMeisaiList" value="<% = aglngselMeisaiList %>">
			<input type="hidden" name="txtKaishiNo" value="<% = aglngKaishiNo %>">
			<input type="hidden" name="txtSyuryoNo" value="<% = aglngSyuryoNo %>">
			<input type="hidden" name="txtSaisyuNo" value="<% = aglngSaisyuNo %>">
			<input type="hidden" name="txtJyutyusv" value="<% = agstrJyutyusv %>">
			<input type="hidden" name="txtJyutyulocal" value="<% = agstrJyutyulocal %>">
			<input type="hidden" name="txtSyukkosv" value="<% = agstrSyukkosv %>">
			<input type="hidden" name="txtSyukkolocal" value="<% = agstrSyukkolocal %>">
			<input type="hidden" name="txtShiharaisv" value="<% = agstrShiharaisv %>">
			<input type="hidden" name="txtShiharailocal" value="<% = agstrShiharailocal %>">
			<input type="hidden" name="txtSyokuzaisv" value="<% = agstrSyokuzaisv %>">
			<input type="hidden" name="txtSyokuzailocal" value="<% = agstrSyokuzailocal %>">
			<input type="hidden" name="selJutyuMailKbn" value="<% = apintJutyuMailKbn %>">
			<input type="hidden" name="txtJutyuMail" value="<% = apstrJutyuMailAdd %>">
			<input type="hidden" name="hidFDBKbn" value="<% = agintFDBKbn %>">
			<input type="hidden" name="txtFDBMail" value="<% = agstrFDBMail %>">
			<input type="hidden" name="hidFinetKbn" value="<% = agintFinetKbn %>">
            <input type="hidden" name="radDensiChoboRiyouSetteiNouhin" value="<% = agintDensiChoboRiyouSetteiNouhin %>">
            <input type="hidden" name="hidDensiChoboRiyouNenGetsuNouhin" value="<% = agstrDensiChoboRiyouNenGetsuNouhin %>">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="subBack">
		</form>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
'		call cfCloseDatabase
		exit sub
	end if
	
	objRS.Close

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	'call csOutputLogTxt(err.number, "asTourokuHTML(meisai.asp):ﾃﾞｰﾀ登録(M_仕入先)", CON_DEBUG,"gmf110")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e		
		
	'トランザクション
	objConn.BeginTrans

	xStr = "INSERT INTO M_仕入先 ("
	xStr = xStr & "仕入先CD,仕入先名称,仕入先カナ名称,仕入先略称,代表者名,所在地郵便番号,"
	xStr = xStr & "所在地１,所在地２,電話番号,FAX番号,ASP担当窓口,ASP担当窓口連絡先,"
	xStr = xStr & "ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ,ASP担当窓口副窓口,ASP担当窓口副窓口連絡先,"
	xStr = xStr & "ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ,取引銀行CD,取引銀行支店CD,預金種別,"
	xStr = xStr & "口座番号,口座名,合計端数桁数,合計端数処理区分,消費税区分,消費税計算区分,"
	xStr = xStr & "消費税端数桁数,消費税端数処理区分,発注区分,受注ファイル区分,FTPｴﾗｰ送信区分,発注FAX番号1,発注FAX番号2,"
	xStr = xStr & "支払通知書明細区分,自社開始伝票番号,自社終了伝票番号,自社最終伝票番号,"
	xStr = xStr & "受注データサーバーパス,受注データローカルパス,出庫データサーバーパス,"
	xStr = xStr & "出庫データローカルパス,支払データサーバーパス,支払データローカルパス,"
    xStr = xStr & "食材データサーバーパス,食材データローカルパス,FDB使用区分,FDB担当窓口ﾒｰﾙｱﾄﾞﾚｽ,FINET使用区分,ﾌｧｲﾙ出力先区分," 
	xStr = xStr & "適格請求書発行事業者登録番号,消費税率区分,営業所無しユーザ全営業所操作フラグ,利用規約表示区分,"
    xStr = xStr & "ユーザID,更新日付,電子帳簿利用区分_納品明細書,電子帳簿利用開始年月_納品明細書" 
	xStr = xStr & ") VALUES ("
	xStr = xStr & aglngShiiresakiCd & ","
	xStr = xStr & "'" & agstrShiiresakiNm & "',"
	xStr = xStr & "'" & agstrShiiresakiKana & "'," 
	xStr = xStr & "'" & agstrShiiresakiRyaku & "',"
	xStr = xStr & "'" & agstrDaihyoNm & "',"
	xStr = xStr & "'" & agstrPostNo & "',"
	xStr = xStr & "'" & agstrAddress1Nm & "',"
	xStr = xStr & "'" & agstrAddress2Nm & "',"
	xStr = xStr & "'" & agstrTelNo & "',"
	xStr = xStr & "'" & agstrFaxNo & "',"
	xStr = xStr & "'" & agstrAspTantou & "',"			
	xStr = xStr & "'" & agstrAspRenrakusaki & "',"		
	xStr = xStr & "'" & agstrAspMail & "',"
	xStr = xStr & "'" & agstrAspSubTantou & "',"		
	xStr = xStr & "'" & agstrAspSubRenrakusaki & "',"
	xStr = xStr & "'" & agstrAspSubMail & "',"
	xStr = xStr & aglngGinkoCd & ","
	xStr = xStr & aglngGinkoshitenCd & "," 
	xStr = xStr & aglngselYokinList & ","
	xStr = xStr & "'" & agstrKouzaNo & "',"
	xStr = xStr & "'" & agstrKouzaNm & "',"
	xStr = xStr & aglngselHasuuketaList & ","
	xStr = xStr & aglngselHasuusyoriList & ","
	xStr = xStr & aglngselZeiList & ","
	xStr = xStr & aglngselZeikeisanList & ","
	xStr = xStr & aglngselZeiketaList & ","
	xStr = xStr & aglngselZeisyoriList & ","
	xStr = xStr & aglngselHattyuList & ","
	xStr = xStr & aglngJyutyuFileKbn & ","
	xStr = xStr & agintFtpErr & ","
	xStr = xStr &  "'" & aglngHattyuFax1 & "',"
	xStr = xStr &  "'" & aglngHattyuFax2 & "',"
	xStr = xStr & aglngselMeisaiList & ","
	xStr = xStr & aglngKaishiNo & ","
	xStr = xStr & aglngSyuryoNo & ","
	xStr = xStr & aglngSaisyuNo & ","
	xStr = xStr & "'" & agstrJyutyusv & "',"
	xStr = xStr & "'" & agstrJyutyulocal & "',"
	xStr = xStr & "'" & agstrSyukkosv & "',"
	xStr = xStr & "'" & agstrSyukkolocal & "',"
	xStr = xStr & "'" & agstrShiharaisv & "',"
	xStr = xStr & "'" & agstrShiharailocal & "',"
	xStr = xStr & "'" & agstrSyokuzaisv & "',"
	xStr = xStr & "'" & agstrSyokuzailocal & "',"
	xStr = xStr & agintFDBKbn & ","
	xStr = xStr & "'" & agstrFDBMail & "',"
	xStr = xStr & agintFinetKbn & ","
	xStr = xStr & agstrFileOutputKubun & ","
    If agstrSeikyusyoHakkouZigyosyaNo <> "" Then
        xStr = xStr & "'" & INITIALS_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO & agstrSeikyusyoHakkouZigyosyaNo & "',"
    Else
        xStr = xStr & "'',"
    End If
    xStr = xStr & agintDaihyoTaxRateKubun & ","
    xStr = xStr & agintNoEigyoUserAllOperationFlg & ","
	xStr = xStr & agintRiyoKiyakuKubun & ","
    xStr = xStr & "'" & aglngUserCd & "',"
	xStr = xStr & "'" & cfSetDatetime() & "',"
    xStr = xStr & agintDensiChoboRiyouSetteiNouhin & ","
    xStr = xStr & "'" & agstrDensiChoboRiyouNenGetsuNouhin & "'"
    xStr = xStr & ")"

	objConn.EXECUTE xStr,apintRecCont
	'HTML作成
	xErrNo=err.number
	xErrMsg=err.Description
	if xErrNo<>0 then
	'ﾒｯｾｰｼﾞ表示
		''ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(xErrNo, "asTourokuHTML(meisai.asp):ﾃﾞｰﾀ登録[" & xErrMsg & "]", "Error","gmf110")
        CALL csInsLog(1,xStr,0,xErrNo,xErrMsg,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans
'		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,xErrNo,xErrMsg,FALSE)
	end if
				
'*******************************************************
' 請求Mへの登録
	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	'call csOutputLogTxt(err.number, "asTourokuHTML(meisai.asp):ﾃﾞｰﾀ登録(D_請求)", CON_DEBUG,"gmf110")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e		

	xStr = "INSERT INTO D_請求 ("
	xStr = xStr & "企業区分,企業CD,郵便番号,住所1,住所2,"
	xStr = xStr & "現課金区分,新課金区分,更新日付"
	xStr = xStr & ") VALUES ("
	xStr = xStr & "2," 
	xStr = xStr & aglngShiiresakiCd & "," 
	xStr = xStr & "'" & agstrPostNo & "',"
	xStr = xStr & "'" & agstrAddress1Nm & "',"
	xStr = xStr & "'" & agstrAddress2Nm & "',"
	xStr = xStr & "1,1," 
	xStr = xStr & "'" & cfSetDatetime() & "')"

	objConn.EXECUTE xStr,apintRecCont

	'HTML作成
	xErrNo=err.number
	xErrMsg=err.Description
	if xErrNo<>0 then
	'ﾒｯｾｰｼﾞ表示
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(xErrNo, "asTourokuHTML(meisai.asp):ﾃﾞｰﾀ登録[" & xErrMsg & "]", "Error","gmf110")
		CALL csInsLog(1,xStr,0,xErrNo,xErrMsg,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,xErrNo,xErrMsg,FALSE)
'		call asDisplayMsg(4)
	end if

'*******************************************************
' 緊急連絡先_取引先への登録
	'緊急連絡先の登録がある場合のみ	
'	if (cstr(aglngKinkyuFax) <> ""  or _
'		cstr(agstrKinkyuTanto) <> ""  or _
'		cstr(agstrKinkyuTelNo) <> ""  or _
'		cstr(agstrKinkyuMail) <> "") then
		'登録
		xStr = "INSERT INTO M_緊急連絡先_取引先 (" & _
			   "       企業CD," & _
		       "       枝," & _
		       "       郵便番号," & _
		       "       住所," & _
		       "       住所２," & _
		       "       会社名," & _
		       "       FAX1," & _
		       "       Eﾒｰﾙｱﾄﾞﾚｽ1," & _
		       "       電話番号," & _
		       "       担当者" & _
			   ") VALUES (" & _
			   "'" & aglngShiiresakiCd & "'," & _
			   "0," & _
			   "'" & agstrPostNo & "'," & _
			   "'" & agstrAddress1Nm & "'," & _
			   "'" & agstrAddress2Nm & "'," & _
			   "'" & agstrShiiresakiNm & "'," & _
			   "'" & aglngKinkyuFax & "'," & _
			   "'" & agstrKinkyuMail & "'," & _
			   "'" & agstrKinkyuTelNo & "'," & _
			   "'" & agstrKinkyuTanto & "'" & _
			   ")"
		objConn.EXECUTE xStr,apintRecCont

		xErrNo=err.number
		xErrMsg=err.Description
		if xErrNo<>0 then
		'ﾒｯｾｰｼﾞ表示
			'ｴﾗｰﾛｸﾞ出力
			call csOutputLogTxt(xErrNo, "asTourokuHTML(meisai.asp):ﾃﾞｰﾀ登録(緊急連絡先_取引先)[" & xErrMsg & "]", "Error","gmf110")
			CALL csInsLog(1,xStr,0,xErrNo,xErrMsg,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,xErrNo,xErrMsg,FALSE)
		end if

'	end if

'	call cfCloseDatabase

	'コミット
    objConn.CommitTrans
	
'*******************************************************
' お知らせデータ取得
	'ASPITお知らせ自動登録関数呼び出し
	if (agstrOshirase ="1") then
		apintInfoReturn = aspitinfo("2", _
								    aglngShiiresakiCd, _
								    agstrShiiresakiNm, _
								    "0", _
								    "", _
									aglngKinkyuFax, _
									agstrKinkyuTanto, _
									agstrKinkyuTelNo, _
									agstrKinkyuMail, _
									1)

		select case apintInfoReturn
		case 0
		'正常終了
			call asDisplayMsg(4)
			exit sub
		case 1
		'ユーザが存在しない
			call asDisplayMsg(22)
		case 2
		'登録失敗
			call asDisplayMsg(23)
		end select
	end if

	call asDisplayMsg(4)

End sub
%>


<%
Sub asCreateComboSQL()
'************************************************************************
'*  関数名　　: asCreateComboSQL
'*  機能概要　: コンボ作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/05 Ver 001 版数を001とする  by 田中
'*            : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'*            : Rev 17.3.2  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理）WITH(NOLOCK)追加 by 酒匂
'************************************************************************
	
    'ﾃﾞｰﾀ受信ﾌｧｲﾙﾊﾟｽ,ﾃﾞｰﾀ送信ﾌｧｲﾙﾊﾟｽを変数に格納
	agstrJusinSVPath = agstrOutDataRenkeiPath.RecordTbl(P_CON_OUTDATA_RENKEI_KANRI_RECV_PATH, 0)
	agstrSousinSVPath = agstrOutDataRenkeiPath.RecordTbl(P_CON_OUTDATA_RENKEI_KANRI_SEND_PATH, 0)

End sub
%>


<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'*            : 2011/05/18 Rev 11.5.18 お知らせテーブルへの登録失敗時ﾒｯｾｰｼﾞ追加 by 江崎
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 4
		apstrMsg = "登録が終了しました"
		if agblnFolda=true then
			apstrMsg = apstrMsg & "<br>発注区分:ＷＥＢ(DAT)、ＦＴＰは別途フォルダ設定が必要です。管理者にご連絡ください"
		end if
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
		if agblnFolda=true then
			apstrMsg = apstrMsg & "<br>発注区分:ＷＥＢ(DAT)、ＦＴＰは別途フォルダ設定が必要です。管理者にご連絡ください"
		end if
	case 8
		apstrMsg = "他のマスタ(企業仕入先,企業選択,仕入先営業所)で使用されていますので削除できません"
	case 9
		apstrMsg = "仕入先コード「" & aglngShiiresakiCd & "」は、他のユーザにより<br>データが削除されています"
	case 10
		apstrMsg = "サーバーに指定ドライブ『" & left(agstrJyutyusv,1) & "』が用意されていません<br>システム管理者にご連絡下さい。"
	case 11
		apstrMsg = "サーバーに指定ドライブ『" & left(agstrSyukkosv,1) & "』が用意されていません<br>システム管理者にご連絡下さい。"
	case 19
		apstrMsg = "ファイル操作エラー<br>システム管理者にご連絡下さい。"
	case 20
		apstrMsg = "コントロールマスタが正しく設定されていません"
	case 22
		apstrMsg = "登録が終了しました<br>ユーザが存在しないため、お知らせ登録処理は行われませんでした"
	case 24
		apstrMsg = "更新が終了しました<br>ユーザが存在しないため、お知らせ登録処理は行われませんでした"
	case 23
		apstrMsg = "更新が終了しました<br>お知らせテーブルへの登録は出来ませんでした"
	case 25
		apstrMsg = "発注締処理中のため、更新処理が行われませんでした。<br>時間をおいて再度実行してください"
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
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>

<%
Function GetUnusedDrive(xChoseDrive,xResultDrive)
'************************************************************************
'*  関数名　　: Function GetUnusedDrive() 
'*  機能概要　: 空きドライブを取得
'*  引数　　　: xChoseDrive 初回検索時指定ドライブ("X:")
'*  　　　　　: xResultDrive 検索結果ドライブ("X:")
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: xChoseDriveは空文字でも可
'*  更新履歴　:
'************************************************************************
Dim FS               'FileSystemObject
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
%>

<%
function asDriveChk()
'************************************************************************
'*  関数名　　: asDriveChk() 
'*  機能概要　: ドライブ・フォルダチェック
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/06 Ver 001 版数を001とする  by ヤマムラ
'*  更新履歴　: 2001/09/05 Ver 001 外部ネットワークフォルダに対応  by 志藤
'*            : 2010/05/20 Rev 10.5.20 2003サーバ移行対応 by M.Iiduka
'*            : Rev 16.11.11 No.16_044 SFTPでのデータ連携 by 佐藤
'*            : Rev 17.3.2  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理）WITH(NOLOCK)追加 by 酒匂
'************************************************************************
Dim FSO
Dim FS
Dim xSql
Dim xResultDrive
Dim xParameterList
Dim xDBResult
Dim xDrivePass
Dim xIdx
Dim xArray
Dim xPass

on error resume next

	asDriveChk = false

    Set xParameterList = New ParameterList    
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT ﾄﾞﾗｲﾌﾞﾊﾟｽ "             
    xSql = xSql & "  FROM MNT_ﾌｧｲﾙ出力先管理 WITH(NOLOCK)"
    xSql = xSql & "  WHERE 利用区分 = ? "        
    xSql = xSql & "  AND ﾌｧｲﾙ出力先区分 = ? "  
    Call xParameterList.AddNumeric(P_CON_OUTDATA_RENKEI_KANRI_USE_SHIIRESAKI, 1, 0) '利用区分:Numeric(1, 0)
    Call xParameterList.AddNumeric(agstrFileOutputKubun, 1, 0)                      'ﾌｧｲﾙ出力先区分:Numeric(1, 0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "asDriveChk(meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        xDrivePass = cfTryCStr(xDBResult.FirstData)
    Case Else
        'SQL_NG, SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
        Else
        End If
        Set xParameterList = Nothing
        Call asDisplayMsg(99)
        Exit Function
    End Select    
    Set xParameterList = Nothing

	'ネットワークドライブに接続
	xResultDrive = Left(agstrJyutyusv, 2)
	Set FS = CreateObject("Scripting.FileSystemObject")
	If Not FS.DriveExists(xResultDrive) Then
		Set WshNetwork = CreateObject("WScript.Network")
		WshNetwork.MapNetworkDrive xResultDrive,xDrivePass,,LOAD_USER,LOAD_PASSWORD
		Set WshNetwork = Nothing
	end if
	Set FS = Nothing
	
	'FileSystemObjectの作成	
	Set FSO = CreateObject("Scripting.FileSystemObject")

	'指定ドライブの存在チェック(受信)
	If Not FSO.DriveExists(left(agstrJyutyusv,1)) Then
		call asDisplayMsg(10)
		exit function
	End If

	'指定ドライブの存在チェック(送信)
	If Not FSO.DriveExists(left(agstrSyukkosv,1)) Then
		call asDisplayMsg(11)
		exit function
	End If

	'■受注データサーバーパス,支払データサーバーパス
    xArray = Split(agstrJyutyusv, "\")

    For xIdx = 0 To UBound(xArray) -1
        xPass = xPass & xArray(xIdx) & "\"

        If (xIdx > 0) Then
	        '指定フォルダの存在チェック
	        If NOT FSO.FolderExists(xPass) Then
		        FSO.CreateFolder(xPass)	'ディレクトリの作成
		        agblnFolda=true
	        End If

	        If ERR.NUMBER <> 0 Then
		        'ｴﾗｰLog出力
		        call csOutputLogTxt(err.number, "asDriveChk(meisai.asp):ﾌｫﾙﾀﾞ作成失敗(受信)[" & err.Description & "]" , "Error","gmf110")
		        call asDisplayMsg(19)
		        exit function
	        End If
        End If
    Next

    xPass = ""
    
	'■出庫データサーバーパス,食材データサーバーパス
    xArray = Split(agstrSyukkosv, "\")

    For xIdx = 0 To UBound(xArray) -1
        xPass = xPass & xArray(xIdx) & "\"

        If (xIdx > 0) Then
	        '指定フォルダの存在チェック
	        If NOT FSO.FolderExists(xPass) Then
		        FSO.CreateFolder(xPass)	'ディレクトリの作成
		        agblnFolda=true
	        End If

	        If ERR.NUMBER <> 0 Then
		        'ｴﾗｰLog出力
		        call csOutputLogTxt(err.number, "asDriveChk(meisai.asp):ﾌｫﾙﾀﾞ作成失敗(送信)[" & err.Description & "]" , "Error","gmf110")
		        call asDisplayMsg(19)
		        exit function
	        End If
        End If
    Next

	asDriveChk = true

end function

Function afGetOutDataRenkeiPath()
'************************************************************************
'*  関数名      : Function afGetOutDataRenkeiPath
'*  機能概要    : ファイル出力先ﾊﾟｽ取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.13 新規作成 by 力久
'*              : Rev 17.3.2  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理）WITH(NOLOCK)追加 by 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetOutDataRenkeiPath = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "  ﾃﾞｰﾀ受信ﾌｧｲﾙﾊﾟｽ "     '0
    xSql = xSql & ", ﾃﾞｰﾀ送信ﾌｧｲﾙﾊﾟｽ "     '1
    xSql = xSql & ", 表示項目名"           '2
    xSql = xSql & ", ﾌｧｲﾙ出力先区分"       '3
    xSql = xSql & " FROM MNT_ﾌｧｲﾙ出力先管理 WITH(NOLOCK)"
    xSql = xSql & " WHERE 利用区分 = ? "
    Call xParameterList.AddNumeric(P_CON_OUTDATA_RENKEI_KANRI_USE_SHIIRESAKI, 1, 0)   '利用区分:Numeric(1, 0)
    xSql = xSql & " ORDER BY 表示順 "
        
    Set agstrOutDataRenkeiPath = cfSelectArrayData(xSql, xParameterList, "afGetOutDataRenkeiPath(meisai.asp)")
    Select Case agstrOutDataRenkeiPath.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If agstrOutDataRenkeiPath.IsSystemRetryPossible() Then
        Else
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetOutDataRenkeiPath = True
    
End Function

Function afGetShiiresakiEigyoMaster()
'************************************************************************
'*  関数名      : Function afGetShiiresakiEigyoMaster
'*  機能概要    : [M_仕入先営業所]からｻｰﾊﾞｰﾊﾟｽを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.13 新規作成 by 力久
'*              : Rev 17.3.2  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理）WITH(NOLOCK)追加 by 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xShiiresakiCd
    
    afGetShiiresakiEigyoMaster = False
    
    '新規登録時
    If IsEmpty(aglngShiiresakiCd) Then
        xShiiresakiCd = 0
    Else
        xShiiresakiCd = aglngShiiresakiCd
    End If

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "  ﾌｧｲﾙ出力先区分 "                 '0
    xSql = xSql & " FROM M_仕入先営業所 WITH(NOLOCK)"
    xSql = xSql & " WHERE 仕入先CD = ? "
    Call xParameterList.AddNumeric(xShiiresakiCd, 8, 0)   '仕入先CD:Numeric(8, 0)
        
    Set agstrShiiresakiEigyoMaster = cfSelectArrayData(xSql, xParameterList, "afGetShiiresakiEigyoMaster(meisai.asp)")
    Select Case agstrShiiresakiEigyoMaster.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If agstrShiiresakiEigyoMaster.IsSystemRetryPossible() Then
        Else
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetShiiresakiEigyoMaster = True
    
End Function

Function afCheckHacchuJime()
'************************************************************************
'*  関数名      : Function afCheckHacchuJime
'*  機能概要    : 発注締処理中チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時、発注締中
'*  備考        :
'*  更新履歴    : Rev 16.10.13 新規作成 by 力久
'*              : Rev 17.3.2  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理）WITH(NOLOCK)追加 by 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xHacchubiKirikaeTime    '発注日切替時間
    Dim xSetDate                '発注日切替時間を考慮したシステム日付
    
    afCheckHacchuJime = False

    Set xParameterList = New ParameterList    
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT 発注日切替時間 "               '0
    xSql = xSql & "  FROM M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
    xSql = xSql & "  WHERE ID = 1 "        
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afCheckHacchuJime(meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        xHacchubiKirikaeTime = cfTryCStr(xDBResult.FirstData)
    Case Else
        'SQL_NG, SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
        Else
        End If
        Set xParameterList = Nothing
        Call asDisplayMsg(99)
        Exit Function
    End Select    
    xParameterList.Clear()
    
    '発注日切替時間を考慮し、今の時間が切り替わる前の場合、システム日付 - 1日を発注日とする
    xSetDate = cfSetDatetime
    If cfHour(xSetDate) & ":" & cfMinute(xSetDate) <= xHacchubiKirikaeTime Then
        xSetDate = DateAdd("d", -1, xSetDate)
    End If

    'SQL文
    xSql = ""
    xSql = xSql & " SELECT 発注締日 "               '0
	xSql = xSql & "      , 終了時間 "               '1
    xSql = xSql & "  FROM H_発注締監視F WITH(NOLOCK)"
	xSql = xSql & "  WHERE 発注締日 = ? "
	xSql = xSql & "    AND (終了時間 = '' Or 終了時間 IS NULL) "
    Call xParameterList.AddVarchar(cfFormatDateYMD(xSetDate), 10)   'システム日付:Varchar(10)
        
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afCheckHacchuJime(meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        Call asDisplayMsg(25)
        Exit Function
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
        Else
        End If
        Set xParameterList = Nothing
        Call asDisplayMsg(99)
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afCheckHacchuJime = True
    
End Function

Function afOutRenkeiDataCheck(ByVal vOutputKubun)
'************************************************************************
'*  関数名      : Function afOutRenkeiDataCheck
'*  機能概要    : ファイル出力先区分の初期選択状態を取得
'*  引数        : vOutputKubun : ファイル出力先区分
'*  戻り値      : 受注データパスと紐付くファイル出力先区分
'*  備考        :
'*  更新履歴    : Rev 16.10.13 新規作成 by 力久
'************************************************************************
    Dim xIdx    
    
    If vOutputKubun <> 0 Then   '空の場合、新規登録により初期値
        For xIdx = 0 To UBound(agstrOutDataRenkeiPath.RecordTbl, 2)
            If CLng(vOutputKubun) = CLng(agstrOutDataRenkeiPath.RecordTbl(P_CON_OUTDATA_RENKEI_KANRI_OUTPUT_KBN, xIdx)) Then 
                agstrFileOutputKubunNm = CStr(agstrOutDataRenkeiPath.RecordTbl(P_CON_OUTDATA_RENKEI_KANRI_DISPLAY_NAME, xIdx))
                afOutRenkeiDataCheck = CLng(agstrOutDataRenkeiPath.RecordTbl(P_CON_OUTDATA_RENKEI_KANRI_OUTPUT_KBN, xIdx))     '設定されているドライブの表示順を初期値としてセット
                Exit Function
            End If
        Next
    End If    

    agstrFileOutputKubunNm = CStr(agstrOutDataRenkeiPath.RecordTbl(P_CON_OUTDATA_RENKEI_KANRI_DISPLAY_NAME, 0))
    afOutRenkeiDataCheck = 1

End Function

%>

