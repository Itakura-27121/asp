<!-- crw.asp Rev 18.3.7 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->			<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_print.asp"--><% 'VBScript標準関数ファイル（帳票用機能） %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->	<% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../common_t/vbs_sql.asp"-->		    <% '共通SQL関数 %>
<!--#INCLUDE FILE="../../common/format.asp"-->		        <% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common/javascript.asp"-->		    <% 'JavaScript文記述) %>
<!--#INCLUDE FILE="../../common/javacheck.asp"-->		    <% 'JavaScript文記述2) %>
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->			<% 'ログ出力ファイル %>
<!--#INCLUDE FILE="../../common/svfAccessor.asp"-->			<% 'SVF帳票操作クラスファイル %>



<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/busho/BushoSelect_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/kanrikubun/KanriKubunSelect_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/kanrikubun/KanriKubunSelect_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/existstenpo/ExistsTenpoSearch.asp"-->


<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../tb/common_old/include.asp"-->
<!--#INCLUDE FILE="../../tb/common_old/vbs_pageInfomation.asp"-->
<!--#INCLUDE FILE="default_Common.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<%
'************************************************************************
'*  ファイル名　: crw.asp
'*  機能概要　　: 帳票・明細画面を表示
'*  備考　　　　: 
'*  更新履歴　　: 2011/04/27 Ver 001 版数を001とする by 神田
'*  　　　　　　: 2011/10/03 Ver 11.10.3 配送部門が表示されないバグ修正 By M.Iiduka
'*  　　　　　　: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'*  　　　　　　: Rev 12.6.11  No.362 新勤怠管理 ４次(画面遷移対応) by 吉村
'*  　　　　　　: Rev 12.10.10 新勤怠4次(月給者・画面遷移対応) by 神田
'*  　　　　　　: Rev 12.12.4  帳票出力フォーマットで人件費・人件費累計を選択時、端数まるめ処理がされていないバグ対応 by 神田
'*  　　　　　　: Rev 13.8.9   ループブレーク時に給与区分を取得していなかったバグに対応 by 吉村
'*  　　　　　　: Rev 13.12.2  土曜・日祝の単価時間設定が存在するかつ土曜が祝日かつその日に応援に出たかつ応援表示あり（表示１）の場合に出勤日数・勤務時間が正しく表示されない by 鈴木
'*  　　　　　　: Rev 14.6.11  土曜の単価時間設定が存在するかつ土曜が祝日かつその日に応援に出たかつ応援表示あり（表示２）の場合に単価１～４時間が正しく表示されない by tamura
'*  　　　　　　: Rev 14.7.10  応援時間が1時間未満の場合に応援者が表示されないバグ対応 by 土井
'*  　　　　　　: Rev 14.7.29  単価１～４設定時の単価ＵＰ設定が考慮されていなかった為、改修  by 山内
'*  　　　　　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'*              :              勤怠４次改修バグ（SQL不備）対応  by 高木
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  　　　　　　: Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'*				: Rev 15.12.16 応援人件費と応援交通費を分けて使用  by tamura
'*  　　　　　　: Rev 16.1.6   SPが年跨ぎの場合のバグ修正 by 山村
'*              : Rev 16.1.13 tb/common → tb/common_old に変更（エラー検知ログ未対応のため）  by 土井
'*              : Rev 16.3.29  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 16.12.27 人件費合計金額端数処理修正(勤怠一覧表と合わせ、小数点4桁分判断)  by tamura
'*	            : Rev 17.3.21  No.17_005 勤怠集計表と勤怠一覧表の人件費差異(s-684)対応 by 力久
'*              : Rev 18.3.7   【保守対応】FCｻﾞｰﾛｸﾞｲﾝ時に明細が正しく取得できない不具合修正（help-2210） by 末永
'************************************************************************
%>

<%
Response.Charset = "Shift_JIS"

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>
<%
'◆◆変数宣言◆◆
Dim apintKigyoCd		'企業CD
Dim apstrDateTime		'作成日時
Dim apintScreenId		'呼出元判別用CD(1:tbr041 2:tbr042 3:tbr043)
Dim apintTenpoKbn		'店舗区分(0：店舗 1:本部)
Dim apintHizukePhase    '抽出期間区分(0:月度指定 1:日付範囲指定)
Dim apintErrCd			'ｴﾗｰCD

Dim apPageInfomation	'ページ情報

Dim apstrNengetu		'年月
Dim apstrNengetuS		'年月（FROM日付から計算した社員月度）
Dim apstrNengetuPA		'年月（FROM日付から計算したPA月度）
Dim apstrHizuke_Start   '日付範囲指定開始日
Dim apstrHizuke_End     '日付範囲指定終了日
Dim apstrDateF			'日付FROM
Dim apstrDateT			'日付TO
Dim apstrDateFPA		'日付FROM
Dim apstrDateTPA		'日付TO
Dim apstrSelTenpoTxt	'選択店舗CD(ｶﾝﾏ区切り)
Dim apstrSelTenpoArr()	'選択店舗CD(配列)
Dim apstrSelKigyoTenpoTxt '選択店舗CD(企業CD + 店舗CD  ver ｶﾝﾏ区切り)
Dim apstrShimebi()		'締め日
Dim apintJugyoinKbn		'社員区分
Dim apintSort
Dim apintBusyoCd		'部署CD
Dim apintKanriKubunCd	'管理区分CD
Dim apintHyoujiSyozoku	'表示所属
Dim apintKoutuuhiKbn	'交通費区分(0:人件費に含む / 1:表示しない)
Dim apintCountMoneyKbn	'ｶｳﾝﾄ金額(0:人件費に含む / 1:表示しない)
Dim apintExeFlg         '実行フラグ(0:帳票出力 / 1:明細表示)
Dim apintFormatFlg      '帳票出力ﾊﾟﾀｰﾝ
Dim apstrKey			'改頁(検索結果のプルダウン　改ページキー)
Dim apintKanriKubunJyoken'管理区分条件
Dim apstrJinkenhiTermMsg	        '人件費累計期間文言
Dim apstrJinkenhiTermMsg_Disp       '人件費累計期間文言(画面)
Dim apstrJinkenhiRuikeiFromDate     '人件費累計開始日From
Dim apstrJinkenhiRuikeiToDate       '人件費累計終了日To
Dim apstrJinkenhiRuikeiFromDatePa   '人件費累計開始日From・PA
Dim apstrJinkenhiRuikeiToDatePa     '人件費累計終了日To・PA

Dim apstrKigyoArray()	'選択無し」選択時の処理対象企業配列

Dim apTankaTime()			'単価時間テーブル
Dim apintTankaTimeCnt
'配列の添字(B_勤怠F or B_勤怠締集計F)
Const COL_GYOTAI = 0		'業態CD
Const COL_TENP = 1			'店舗CD
Const COL_TEKIYOKBN = 2		'適用区分
Const COL_DATE_S = 3		'特殊日付FROM
Const COL_DATE_E = 4		'特殊日付TO
Const COL_TIME_KBN1 = 5		'単価1区分
Const COL_TIME_KBN2 = 6		'単価2区分
Const COL_TIME_KBN3 = 7		'単価3区分
Const COL_TIME_KBN4 = 8		'単価4区分
Const COL_TIME_UP1 = 9		'単価1Up幅
Const COL_TIME_UP2 = 10		'単価2Up幅
Const COL_TIME_UP3 = 11		'単価3Up幅
Const COL_TIME_UP4 = 12		'単価4Up幅
Const COL_TIME_STA1 = 13	'単価1開始時間
Const COL_TIME_STA2 = 14	'単価2開始時間
Const COL_TIME_STA3 = 15	'単価3開始時間
Const COL_TIME_STA4 = 16	'単価4開始時間
Const COL_KIHON_KBN = 17	'基本単価UP設定
Const COL_KIHON_UP = 18		'基本単価Up幅
Const COL_TOKUTEI_KBN = 19	'特定単価UP区分
'ワーク作成用
Dim apTenpTb()				
Dim apintTenpTbCnt
'配列の添字
Const T_COL_KIGYO_NM = 0		' 企業名称
Const T_COL_TENP_CD = 1			' 店舗CD
Const T_COL_TENP_NM = 2			' 店舗名称
Const T_COL_GYOTAI_CD = 3		' 業態CD
Const T_COL_KIGYO_CD = 4		' 企業CD
Const T_COL_REF_KIGYO_CD = 5	' 参照企業CD
Const T_COL_FC_FLG = 6			' FCﾌﾗｸﾞ
Const T_COL_SIMEBI = 7			' 締日
Const T_COL_SIMEBI_PA = 8		' 締日PA
Const T_COL_GATSUDO_FLG = 9		' 月度ﾌﾗｸﾞ
Const T_COL_GATSUDO_FLG_PA = 10	' 月度ﾌﾗｸﾞPA
Const T_COL_K_SIME = 11			' 企業締年月度
Const T_COL_K_SIME_PA = 12		' 企業締年月度PA
Const T_COL_T_SIME = 13			' 企業締年月度
Const T_COL_T_SIME_PA = 14		' 企業締年月度PA
Const T_COL_HYOJI_GEKKYU   = 15
Const T_COL_HYOJI_NIKKYU   = 16
Const T_COL_HYOJI_JIKKYU   = 17
Const T_COL_COUNT1_NAME = 18	' ｶｳﾝﾄ1名称
Const T_COL_COUNT2_NAME = 19	' ｶｳﾝﾄ2名称
Const T_COL_COUNT3_NAME = 20	' ｶｳﾝﾄ3名称
Const T_COL_RUIKEIKAISI = 21	' 累計開始日
Const T_COL_RUIKEIKAISI_PA = 22	' 累計開始日PA

'ワーク作成用
Dim agWorkTb()				
Dim apintWorkTbCnt
Dim apWorkIdx
'配列の添字
Const W_COL_SYAIN_CD = 0			' 社員CD
Const W_COL_SYAIN_NM = 1			' 氏名
Const W_COL_SYAIN_KBN = 2			' 社員区分
Const W_COL_TEKIYO_KBN = 3			' 適用区分
Const W_COL_JITUDO = 4				' 実労働時間
Const W_COL_TAN1 = 5				' 単価1時間
Const W_COL_TAN2 = 6				' 単価2時間
Const W_COL_TAN3 = 7				' 単価3時間
Const W_COL_TAN4 = 8				' 単価4時間
Const W_COL_HAYADE = 9				' 早出時間
Const W_COL_ZANGYO = 10				' 残業時間
Const W_COL_SINYA = 11				' 深夜時間
Const W_COL_SINZAN = 12				' 深夜残業時間
Const W_COL_SYUKINSU = 13			' 出勤日数
Const W_COL_YUKYUSU = 14			' 有休
Const W_COL_KEKKINSU = 15			' 欠勤
Const W_COL_JINKENHI = 16			' 人件費
Const W_COL_JINKENHIKEI = 17 		' 人件費累計
Const W_COL_KIHON = 18				' 基本単価
Const W_COL_TANKA1 = 19				' 単価1
Const W_COL_TANKA2 = 20				' 単価2
Const W_COL_TANKA3 = 21				' 単価3
Const W_COL_TANKA4 = 22				' 単価4
Const W_COL_S_TANKIA_DATE = 23		' 新単価開始日
Const W_COL_S_KIHON = 24			' 新基本単価
Const W_COL_S_TANKA1 = 25			' 新単価1
Const W_COL_S_TANKA2 = 26			' 新単価2
Const W_COL_S_TANKA3 = 27			' 新単価3
Const W_COL_S_TANKA4 = 28			' 新単価4
Const W_COL_BUSYO_CD = 29			' 部署CD
Const W_COL_BUSYO_NM = 30			' 部署名称
Const W_COL_KANRI_CD = 31			' 管理区分CD
Const W_COL_KANRI_NM = 32			' 管理区分名称
Const W_COL_COUNTMONEY = 33			' ｶｳﾝﾄ金額
Const W_COL_KOUTUUHI = 34			' 交通費
Const W_COL_GEKKYUU = 35			' 月給人件費
Const W_COL_GEKKYU_FLG = 36			' 月給者ﾌﾗｸﾞ
Const W_COL_KEIKOKUKBN = 37 		' 警告金額設定区分
Const W_COL_MAX = 38				' 配列サイズ指定用 
'(社員単位の情報)
Dim apWorkTb_S()			'社員毎のワーク編集用配列(0:基本～5:SP3)
'(店舗単位の情報)
Dim apTankaSet(5,3)			'1:単価設定,0:未設定[0:基本～5:SP3,0:単価時間1～3:単価時間4]
Dim apTimeKbn(5,3)			'単価設定区分
Dim apTimeUp(5,3)			'単価Up率・額
Dim apTimeDate(5,1)			'単価対象日付[0:基本～5:SP3,0:From,1:To]
Dim apKihonKbn(5)			'基本単価設定区分
Dim apKihonUp(5)			'基本単価Up率・額
Dim apTokuteiKbn(5)			'特定単価UP区分[0:特定単価UP適用無し,1:特定単価（単価１～単価４）もUPを適用する]

Dim apintOuenHyoji          '応援表示有無     
Dim xOuenDate()             '日付ﾃﾞｰﾀ格納配列
Const DATE_FROM = 0
Const DATE_TO = 1
Const KIHON = 0
Const SP1 = 1
Const SP2 = 2
Const SP3 = 3

Const STR_HYOJI_TAISYOU0 = "現在の所属の店舗で集約して表示"
Const STR_HYOJI_TAISYOU1 = "入力実績の店舗で表示"
Const STR_CAPTION_OUEN1  = "※人件費には、応援(出)は含まれません。出勤日数は所属店での勤務日数を表示します。"
Const STR_CAPTION_OUEN2  = "※人件費には、応援(出)は含まれません。出勤日数は応援を含む勤務日数を表示します。"
Const TEKIYOU_KBN_OUEN   = "6"

'M_勤怠基本・時間表示方法
Const P_CON_TIMEDISP_10 = 1             '10進表示

Dim apstrKaiPage(5)
apstrKaiPage(0) = "0:店舗(改頁), 従業員区分"
apstrKaiPage(1) = "1:店舗(改頁), 従業員コード"
apstrKaiPage(2) = "2:店舗, 部署(改頁), 従業員区分"
apstrKaiPage(3) = "3:店舗, 部署(改頁), 従業員コード"
apstrKaiPage(4) = "4:店舗, 部署, 管理区分(改頁), 従業員区分"
apstrKaiPage(5) = "5:店舗, 部署, 管理区分(改頁), 従業員コード"

Dim apMeisaiData()			'明細データ(自店舗分)
Dim apMeisaiOuenData()		'明細データ(応援分)
Dim apIntKaiPageKeyCnt		'検索結果の改頁プルダウン用
Dim apStrKaiPageKey()		'検索結果の改頁プルダウン用
Dim apStrKigyo			    '検索結果の企業(ｼﾞｰ、ｻﾞｰ)
Dim apStrTenpoCd			'検索結果の店舗コード
Dim apStrTenpoName			'検索結果の店舗名
Dim apStrBushoCd			'検索結果の部署コード
Dim apStrBushoName			'検索結果の部署名
Dim apStrKanriKbnCd			'検索結果の管理区分コード
Dim apStrKanriKbnName		'検索結果の管理区分名
Dim apStrKoutuhi       		'検索結果の交通費
Dim apStrCountGak   		'検索結果のｶｳﾝﾄ金額
Dim apStrJinRuiGakMsg  		'検索結果の人件費累計金額メッセージ
Dim apStrJinkenhiMsg  		'検索結果の人件費項目メッセージ
Dim apblnButtonPrevVisible	'前へボタン表示制御
Dim apblnButtonNextVisible	'次へボタン表示制御
Dim apSetteiItemData()		'帳票出力設定項目データ
Dim apSetteiItemDataCnt		'帳票出力設定項目データ数
Dim apIntKyuyoKbn			'社員の給与区分
Dim apStrSelSetItem1		'項目1(検索画面プルダウン値)
Dim apStrSelSetItem2		'項目2(検索画面プルダウン値)
Dim apStrSelSetItem3		'項目3(検索画面プルダウン値)
Dim apStrSelSetItemName1	'項目1名称
Dim apStrSelSetItemName2	'項目2名称
Dim apStrSelSetItemName3	'項目3名称
Dim apStrSelSetItemColName1	'項目1名称(M_勤怠集計表設定項目.TBL項目名)
Dim apStrSelSetItemColName2	'項目2名称(M_勤怠集計表設定項目.TBL項目名)
Dim apStrSelSetItemColName3 '項目3名称(M_勤怠集計表設定項目.TBL項目名)
Dim apShimebiFlg
Dim apArrCountName()		'VM_店舗別勤怠設定.ｶｳﾝﾄ1～3名称の配列
Redim apArrCountName(0,0)
Dim apStrTitle1				'明細見出し(ｶｳﾝﾄ1)
Dim apStrTitle2				'明細見出し(ｶｳﾝﾄ2)
Dim apStrTitle3				'明細見出し(ｶｳﾝﾄ3)
Dim apstrRuikeiKingakuFrom  '累計金額FROM
Dim apstrRuikeiKingakuTo    '累計金額TO
Dim apstrRuikeiKingakuFrom2 '累計金額FROM*1000*
Dim apstrRuikeiKingakuTo2   '累計金額TO*10000
Dim apintJinkenhiMsgKbn     '人件費文言区分 
Dim apintRuikeiKingakuKubun '累計金額区分 0:入力無、1:入力有
Dim apIntKeikoku            '警告金額区分 0:設定有、1:全員
Dim apblnConst_DebugMode    'デバッグ用
Dim apIntTimeDisplayMethod  '時間表示方法 1:10進、2:60進

On Error Resume Next

apintErrCd = ""

	Set objBASP = Server.CreateObject("BASP21")
	Set apPageInfomation = New PageInfomation

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not(cfSessionCheck_t) Then
		Response.End
	End If

	'DB接続
	If Not cfConnectDatabase() Then
		Call asEditError(99)
	Else
		'ﾒｲﾝ処理
		apintErrCd = afMain_Meisai()
		
		'DB接続解除
		Call cfCloseDatabase()

		'ｴﾗｰ時HTML表示
		If apintErrCd <> "" Then
			Call asEditError(CLng(apintErrCd))
		End If
	End If

	Set apPageInfomation = Nothing
	Set objBASP = Nothing
%>

<%
Function afMain_Meisai()
'************************************************************************
'*	関数名		: Function afMain_Meisai() 
'*	機能概要	: メイン処理
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'*  　　　　　　: 2014/11/11 Ver 002 勤怠４次改修　人件費警告の条件追加  by 樋野
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 16.3.29  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
Dim xFlg		'データ有無
'Dim xShimebiFlg '勤怠マスタ登録有無
Dim xKanriKbnCd
Dim xIdx

On Error Resume Next

	afMain_Meisai = ""

	'-------------------------
	'---- 引数の設定 ---------
	'-------------------------
	apintHizukePhase  = Request("hidHizukePhase")	'抽出期間(0:月度指定 1:日付範囲指定)
	
	'画面識別ID
	apintScreenId = Right(SESSION("PROCID"),1)
	If IsNull(apintScreenId) Or apintScreenId = "" Then
		apintScreenId = 0
	End If
	
	'企業CD
	If InStr(Request("selKigyoList"), "-99") > 0 Or Request("selKigyoList") = "" Then
		'選択無しが含まれている場合(ｼﾞｰ・ｻﾞｰのみ)
		apintKigyoCd = "0"
	Else
		apintKigyoCd = Clng(Request("selKigyoList"))
	End If
	'ｿｰﾄ順
	apintSort		= Request("selSort")
	'応援表示
	apintOuenHyoji		= Request("hidOuen")
	'帳票出力ﾊﾟﾀｰﾝ
	apintFormatFlg      = Request("selPdfFormat")
	'表示所属
	apintHyoujiSyozoku	= Request("hidHyoujiSyozoku")
	'交通費区分
	apintKoutuuhiKbn	= Request("hidKoutuuhi")
	'ｶｳﾝﾄ金額
	apintCountMoneyKbn	= Request("hidCountMoney")
	'人件費警告
	apIntKeikoku    	= Request("hidKeikoku")

    'データ取得時アクセスログの出力
    If Request("hidExeFlg") = "1" Then
        If Request("selKaiPage") = "" Then
            Call csWriteAccessLog("勤怠集計表（従業員）")
        End If
    Else
        If Request("hidPhase") = "0" Then
            Call csWriteAccessLog("勤怠集計表（従業員）（帳票）")
        End If
    End If

	'明細上のﾎﾞﾀﾝ押下時
	If Request("hidPhase") <> "0" Then
		apstrDateTime   = Request("hidStrDateTime")
		apstrKey        = Request("selKaiPage")
		apstrSelTenpoTxt = CLng(Mid(Request("selKaiPage"),9,4))
		apintKigyoCd = Left(apstrKey,8)
		
		'改頁ﾌﾟﾙﾀﾞｳﾝ、前へ次へﾎﾞﾀﾝ押下時
		If Request("hidExeFlg") = "1" Then
			If Not afGetVMTenpobetu () Then
				afMain_Meisai = 99
				Exit Function
			End If
			
			'表示データ取得
			If Not afGetSTBKintaiSyukei() Then
				afMain_Meisai = 99
				Exit Function
			End If
			
			'検索結果の条件出力
		    If afCreateSearchConditionHtml() = False Then
				afMain_Meisai = apintErrCd
				Exit Function
			End If
		
			'明細画面表示
			If afCreateHtmlMeisaiAjax() = False Then
				Exit Function
			End If
			Exit Function
		End If
			
		'全ﾃﾞｰﾀ、選択ﾃﾞｰﾀ出力ﾎﾞﾀﾝ押下時
		If Request("hidExeFlg") = "0" Then
			If Not afReportHTML() Then
				afMain_Meisai = 99
				Exit Function
			End If
			Exit Function
		End If
	End If
	
	'店舗区分
	apintTenpoKbn	= Request("hidTenpoKbn")
	'対象年月度／日付範囲
	If apintHizukePhase = 0 Then
		'月度指定時
		apstrNengetu	= Request("Taisho_Year") & "/" & Request("Taisho_Month")
	Else
		'日付範囲指定時
		apstrNengetu	  = Request("selHizuke_StartY") & "/" & Right("0"& Request("selHizuke_StartM"),2)
		apstrHizuke_Start = apstrNengetu & "/" & Right("0"& Request("selHizuke_StartD"),2)
		apstrHizuke_End	  = Request("hiddateKikanDateTo_Y")&"/"& Right("0"& Request("hiddateKikanDateTo_M"),2) & "/" & Right("0"& Request("hiddateKikanDateTo_D"),2)
	End If

	'従業員区分
	apintJugyoinKbn	= Request("rdoJugyoin")
	'現在日時
	apstrDateTime	= Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	If CLng(apintTenpoKbn) = 1 Then
		'本部ﾛｸﾞｲﾝの場合
		apstrSelTenpoTxt	= Request("selTenpo")	'選択店舗CD
		If Cstr(apstrSelTenpoTxt) <> "0" Then
			'店舗が選択された場合、店舗CDを取得　※Request("selTenpo")は表示順のため
			If afGetTenpoCd() = False Then
				afMain_Meisai = 99
				Exit Function
			End If
		End If
	Else
		'店舗ﾛｸﾞｲﾝの場合
		apstrSelTenpoTxt	= Request("hidTenpoCd")	'店舗CD
	End If
	'部署CD
	apintBusyoCd = Request("selBusyo")
	If IsNull(apintBusyoCd) Or apintBusyoCd = "" Then
		apintBusyoCd = "0"
	End If
	'管理区分条件
	apintKanriKubunJyoken = Request("hidKanriKbn")
	'管理区分CD
	If apintKanriKubunJyoken = 0 Then
		If InStr(Request("selKanriKubun"), ",") > 0 Then
			xKanriKbnCd = Split(Request("selKanriKubun"),",")
			For xIdx = 0 To Ubound(xKanriKbnCd)
				If xIdx = 0 Then 
					apintKanriKubunCd = CLng(Right(xKanriKbnCd(xIdx),2))
				Else
					apintKanriKubunCd = apintKanriKubunCd & "," & Clng(Right(xKanriKbnCd(xIdx),2))
				End If
			Next
		Else
			apintKanriKubunCd = CLng(Right(Request("selKanriKubun"),2))
		End If
	Else
		If Request("selKanriKbn1") <> "" Then
			apintKanriKubunCd = CLng(Request("selKanriKbn1"))
		End If
		If Request("selKanriKbn2") <> "" Then 
			If apintKanriKubunCd = "" Then
				apintKanriKubunCd = CLng(Request("selKanriKbn2"))
			Else
				apintKanriKubunCd = apintKanriKubunCd & "," & CLng(Request("selKanriKbn2"))
			End If
		End If
		If Request("selKanriKbn3") <> "" Then 
			If apintKanriKubunCd = "" Then
				apintKanriKubunCd = CLng(Request("selKanriKbn3"))
			Else
				apintKanriKubunCd = apintKanriKubunCd & "," & CLng(Request("selKanriKbn3"))
			End If
		End If
	End If

	'実行処理フラグ
	apintExeFlg         = Request("hidExeFlg")

	'「固定出力項目」以外を選択時は設定項目を取得する
	If apintFormatFlg <> 0 Then
		'出力項目1～3
		apStrSelSetItem1      = Request("selSetItem1")
		apStrSelSetItem2      = Request("selSetItem2")
		apStrSelSetItem3      = Request("selSetItem3")
	Else
		apStrSelSetItem1      = ""
		apStrSelSetItem2      = ""
		apStrSelSetItem3      = ""
	End If
	'改頁
	apstrKey            = Request("selKaiPage")

    '人件費累計金額取得
    CALL asGetRuiKin()
    
	'検索条件を保持
	Call asSetPageInformation()

	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrDateTime)
	End If
	
	If apintKigyoCd = 0 Then
	'※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※
	'※ｼﾞｰ・ｻﾞｰﾛｸﾞｵﾝ時 and 企業選択が「選択無し」時 処理 ※※※※※※※※※※※※※※※※※※※※
	'※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※
	
		'対象となる企業,店舗を取得
		If afGetTaisyoKigyo() = False Then
			afMain_Meisai = apintErrCd
			Exit Function
		End If

		xFlg = False
		apShimebiFlg = false
		'取得した企業CD配列から1企業ずつ処理実行
		For Each apintKigyoCd In apstrKigyoArray
			'締日取得
			'Select Case afGetShimebi()
				'Case SQL_NG '異常終了
					'afMain_Meisai = 99
					'Exit Function
				'Case SQL_DATA_NONE 'ﾃﾞｰﾀ無し…次の企業へ
				'Case SQL_SUCCESS   '成功

					'xShimebiFlg = True
					
					'ワーク作成
					Select Case afoutWork1()
						Case SQL_NG
							afMain_Meisai = 99
							Exit Function
						Case SQL_SUCCESS
							' 1企業でも見つかればOK
							xFlg = True

							'ワークの残りの項目をUPDATE
							If afWorkUpdate() = False Then
								afMain_Meisai = 99
								Exit Function
							End If
					End Select
			'End Select
		Next
		
		'全対象企業にて勤怠企業マスタに登録無し
		If apShimebiFlg = False Then
			If PG_KANSHI = "ON" Then
				' 操作監視履歴意終了を出力
				Call cfSrchWriteEndLog(False, apstrDateTime)
			End If
			afMain_Meisai = 4
			Exit Function
		End If
		
		'全対象企業にてデータが見つからなかった
		If xFlg = False Then
			If PG_KANSHI = "ON" Then
				' 操作監視履歴意終了を出力
				Call cfSrchWriteEndLog(false, apstrDateTime)
			End If
			afMain_Meisai = 0
			Exit Function
		End If

	Else
	'※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※
	'※本部・店舗ﾛｸﾞｵﾝ時 or ｼﾞｰ･ｻﾞｰで企業選択時※※※※※※※※※※※※※※※※※※※※
	'※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※※
	
		'締日取得
		'Select Case afGetShimebi()
		'	Case SQL_NG        '異常終了
		'		afMain_Meisai = 99
		'		Exit Function
		'	Case SQL_DATA_NONE 'ﾃﾞｰﾀ無し
		'		afMain_Meisai = 4
		'		Exit Function
		'End Select

		'ワーク作成
		Select Case afoutWork1()
		Case SQL_NG
			afMain_Meisai = 99
			Exit Function
		Case SQL_DATA_NONE
			If PG_KANSHI = "ON" Then
				' 操作監視履歴意終了を出力
				Call cfSrchWriteEndLog(false, apstrDateTime)
			End If
			afMain_Meisai = 0
			Exit Function
		End Select
		
		'ワークの残りの項目をUPDATE
		If afWorkUpdate() = False Then
			afMain_Meisai = 99
			Exit Function
		End If			
	End If

	'ワークの人件費を再更新処理
	If Not afUpdateJinkenhiHasuu() Then
		afMain_Meisai = 99
		Exit Function
	End If

	'警告設定区分を更新処理
	If Not afUpdateWarningKbn() Then
		afMain_Meisai = 99
		Exit Function
	End If

	If apintExeFlg = 0 Then
		'帳票出力
		If afReportHTML() = False Then
			afMain_Meisai = apintErrCd
			Exit Function
		End If
	Else 
		'明細データ取得
		If afGetSTBKintaiSyukei() = False Then
			afMain_Meisai = apintErrCd
			Exit Function
		End If
		
		'検索結果の条件出力
		If afCreateSearchConditionHtml() = False Then
			afMain_Meisai = apintErrCd
			Exit Function
		End If

		'明細画面表示
		If afCreateHtmlMeisaiAjax() = False Then
			Exit Function
		End If
	End If
    
    'データ取得成功時アクセスログの出力
    If Request("hidExeFlg") = "1" Then
        If Request("selKaiPage") = "" Then
            Call csWriteAccessLogSuccess("勤怠集計表（従業員）")
        End If
    Else
        If Request("hidPhase") = "0" Then
            Call csWriteAccessLogSuccess("勤怠集計表（従業員）（帳票）")
        End If
    End If

End Function
%>

<%
Function afUpdateWarningKbn()
'************************************************************************
'*  関数名　　　: Function afUpdateWarningKbn()
'*  機能概要　　: 警告設定区分更新
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'*  　　　　　　: Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'************************************************************************
Dim xSql
Dim xCnt
Dim xCnt2
Dim xData()
Dim xData2()
Dim xSyainCd
Dim xIdx

	afUpdateWarningKbn = False

	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "  企業CD "
	xSql = xSql & " ,店舗CD "
	xSql = xSql & " ,部署CD "
	xSql = xSql & " ,社員CD "
	xSql = xSql & " ,適用区分 "
	xSql = xSql & " ,応援区分 "
	xSql = xSql & " ,警告設定区分 "
	xSql = xSql & " ,CASE WHEN STB_勤怠集計表_従業員.応援区分 < 2 THEN 0 ELSE 1 END AS 応援出力区分 "
	xSql = xSql & " FROM STB_勤怠集計表_従業員 "
	xSql = xSql & "  WHERE STB_勤怠集計表_従業員.SESSIONID    = '" & apstrSessionId & "'"
	xSql = xSql & "    AND STB_勤怠集計表_従業員.作成日時     = '" & apstrDateTime & "'"
	xSql = xSql & "    AND STB_勤怠集計表_従業員.サーバー名   = '" & apstrServerName & "'"
	xSql = xSql & "    AND STB_勤怠集計表_従業員.警告設定区分 = 1 " 
	xSql = xSql & "    AND STB_勤怠集計表_従業員.応援区分     < 2 " 
	xSql = xSql & " ORDER BY CASE WHEN STB_勤怠集計表_従業員.企業CD=" & SESSION("Wk_ComCD") & " THEN 0 ELSE STB_勤怠集計表_従業員.企業CD END"
	xSql = xSql & " , STB_勤怠集計表_従業員.店舗CD "
	Select Case apintSort
		Case 0	'店舗(改頁), 従業員区分
			xSql = xSql & " , STB_勤怠集計表_従業員.社員区分, STB_勤怠集計表_従業員.社員CD , STB_勤怠集計表_従業員.適用区分"
		Case 1	'店舗(改頁), 従業員コード
			xSql = xSql & " , STB_勤怠集計表_従業員.社員CD "
		Case 2	'店舗, 部署(改頁), 従業員区分
			xSql = xSql & " , STB_勤怠集計表_従業員.部署CD, STB_勤怠集計表_従業員.社員区分, STB_勤怠集計表_従業員.社員CD,STB_勤怠集計表_従業員.適用区分 "
		Case 3	'店舗, 部署(改頁), 従業員コード
			xSql = xSql & " , STB_勤怠集計表_従業員.部署CD, STB_勤怠集計表_従業員.社員CD "
		Case 4	'店舗, 部署, 管理区分(改頁), 従業員区分
			xSql = xSql & " , STB_勤怠集計表_従業員.部署CD, STB_勤怠集計表_従業員.管理区分, STB_勤怠集計表_従業員.社員区分, STB_勤怠集計表_従業員.社員CD ,STB_勤怠集計表_従業員.適用区分"
		Case 5	'店舗, 部署, 管理区分(改頁), 従業員コード
			xSql = xSql & " , STB_勤怠集計表_従業員.部署CD, STB_勤怠集計表_従業員.管理区分, STB_勤怠集計表_従業員.社員CD ,STB_勤怠集計表_従業員.適用区分"
	End Select

	Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afUpdateWarningKbn(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
			Exit Function
		Case SQL_DATA_NONE
            afUpdateWarningKbn = True
		    Exit Function
		Case SQL_SUCCESS
	End Select

    If xCnt = 1 Then
        afUpdateWarningKbn = True
	    Exit Function
    End If

    Redim Preserve xData2(6,xCnt -1)

	xSyainCd = xData(3,0)
    xData2(6,0) = 1 

	For xIdx = 0 To xCnt - 1
	    If Not isEmpty(xData(0,xIdx)) Then
	        If ccur(xSyainCd) = ccur(xData(3,xIdx)) Then
	            If xIdx > 0 Then	        
    	            xData2(6,xIdx) = 0         '応援区分
	            End If
	        Else
	            xData2(6,xIdx) = 1         '警告設定区分
	            xSyainCd = xData(3,xIdx)
	        End If	
            xData2(0,xIdx) = xData(0,xIdx)     '企業CD
            xData2(1,xIdx) = xData(1,xIdx)     '店舗CD
            xData2(2,xIdx) = xData(2,xIdx)     '部署CD
            xData2(3,xIdx) = xData(3,xIdx)     '社員CD
            xData2(4,xIdx) = xData(4,xIdx)     '適用区分
            xData2(5,xIdx) = xData(5,xIdx)     '応援区分
            xCnt2 = xCnt2 + 1
        End If
	Next

	For xIdx = 0 To xCnt - 1
	    xSql = ""
	    xSql = xSql & " UPDATE STB_勤怠集計表_従業員 "
	    xSql = xSql & "    SET 警告設定区分 = " & xData2(6,xIdx)
	    xSql = xSql & "  WHERE STB_勤怠集計表_従業員.SESSIONID = '" & apstrSessionId & "'"
	    xSql = xSql & "    AND STB_勤怠集計表_従業員.作成日時  = '" & apstrDateTime  & "'"
	    xSql = xSql & "    AND STB_勤怠集計表_従業員.サーバー名= '" & apstrServerName  & "'"
	    xSql = xSql & "    AND STB_勤怠集計表_従業員.企業CD    = "  & xData2(0,xIdx)
	    xSql = xSql & "    AND STB_勤怠集計表_従業員.店舗CD    = "  & xData2(1,xIdx)
	    xSql = xSql & "    AND STB_勤怠集計表_従業員.部署CD    = "  & xData2(2,xIdx)
	    xSql = xSql & "    AND STB_勤怠集計表_従業員.社員CD    = "  & xData2(3,xIdx)
	    xSql = xSql & "    AND STB_勤怠集計表_従業員.適用区分  = "  & xData2(4,xIdx)
	    xSql = xSql & "    AND STB_勤怠集計表_従業員.応援区分  = "  & xData2(5,xIdx)
	    'エラー
	    If cfExecSql(xSql) = false then 
		    Call csOutputLogTxt(err.number, "afUpdateWarningKbn(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
		    Exit Function
	    End If
	Next
	
	afUpdateWarningKbn = True

End Function
%>

<%
Sub asSetPageInformation()
'************************************************************************
'*  関数名　　　: Sub asSetPageInformation
'*  機能概要　　: 引継店舗CDを取得
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.10.10 新規作成 by 神田
'*  　　　　　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'************************************************************************
Dim xKigyo

	xKigyo = "00000000" & apintKigyoCd
	xKigyo = Right(xKigyo,8)

	'ページ情報設定
	Call apPageInfomation.SetItem("KikanJyoken", apintHizukePhase)
	Call apPageInfomation.SetItem("FromY", Request("selHizuke_StartY"))
	Call apPageInfomation.SetItem("FromM", Request("selHizuke_StartM"))
	Call apPageInfomation.SetItem("FromD", Request("selHizuke_StartD"))
	Call apPageInfomation.SetItem("ToY", Request("hiddateKikanDateTo_Y"))
	Call apPageInfomation.SetItem("ToM", Request("hiddateKikanDateTo_M"))
	Call apPageInfomation.SetItem("ToD", Request("hiddateKikanDateTo_D"))
	Call apPageInfomation.SetItem("GatsudoY", Request("Taisho_Year"))
	Call apPageInfomation.SetItem("GatsudoM", Request("Taisho_Month"))
	Call apPageInfomation.SetItem("Nissu", Request("selKikanDateNissu"))
	Call apPageInfomation.SetItem("Kigyo", apintKigyoCd)
	Call apPageInfomation.SetItem("Tenpo", apstrSelTenpoTxt)
	Call apPageInfomation.SetItem("Busho", apintBusyoCd)
	Call apPageInfomation.SetItem("KanriKbnType", apintKanriKubunJyoken)
	Call apPageInfomation.SetItem("KanriKbn", Request("selKanriKubun"))
	Call apPageInfomation.SetItem("KanriKbn1", xKigyo & Request("selKanriKbn1"))
	Call apPageInfomation.SetItem("KanriKbn2", xKigyo & Request("selKanriKbn2"))
	Call apPageInfomation.SetItem("KanriKbn3", xKigyo & Request("selKanriKbn3"))
	Call apPageInfomation.SetItem("ShainKbn", apintJugyoinKbn)
	Call apPageInfomation.SetItem("HyojiShozoku", apintHyoujiSyozoku)
	Call apPageInfomation.SetItem("Ouen", apintOuenHyoji)
	Call apPageInfomation.SetItem("Koutuuhi", apintKoutuuhiKbn)
	Call apPageInfomation.SetItem("CountMoney", apintCountMoneyKbn)
	Call apPageInfomation.SetItem("Keikoku", Request("hidKeikoku"))
	Call apPageInfomation.SetItem("JinkenhiKingaku_From", Request("hidJinkenhiKingaku_From"))
	Call apPageInfomation.SetItem("JinkenhiKingaku_To", Request("hidJinkenhiKingaku_To"))	
	Call apPageInfomation.SetItem("Sort", apintSort)
	Call apPageInfomation.SetItem("PdfFormat", apintFormatFlg)
	Call apPageInfomation.SetItem("SetItem1", apStrSelSetItem1)
	Call apPageInfomation.SetItem("SetItem2", apStrSelSetItem2)
	Call apPageInfomation.SetItem("SetItem3", apStrSelSetItem3)

End Sub
%>

<%
Function afGetTenpoCd()
'************************************************************************
'*	関数名		: Function afGetTenpoCd
'*	機能概要	: 引継店舗CDを取得
'*	引数		: 無し
'*	戻り値		: True:正常 / False:異常
'*	備考		:
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'*  　　　　　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'************************************************************************
Dim xSql
Dim xCnt
Dim xTenpoCd
Dim xKigyoTenpo
Dim xIdx

	on error resume next
	afGetTenpoCd = False

	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "      ,店舗CD"
	xSql = xSql & "  FROM ("
	xSql = xSql &  cfGetSelectedTenpoSql(apintScreenId, Session("wk_ComCd"), Session("LOGONID"), 9, apintKigyoCd, apstrSelTenpoTxt)
	xSql = xSql & "       ) WK_選択店舗"
	Call asOutputDebugModeSqlLogTxt("afGetTenpoCd(crw.asp)", xSql)

	'店舗CDﾃﾞｰﾀ取得
	Select Case cfMkArraySearchData(xSql, xCnt, apstrSelTenpoArr, False)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetTenpoCd(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 99
			Exit Function
	End Select

	'店舗CDのｶﾝﾏ区切り編集
	xTenpoCd = ""
	xKigyoTenpo = ""
	For xIdx = 0 To Ubound(apstrSelTenpoArr,2)
		If xIdx = 0 Then
			xTenpoCd    = xTenpoCd & Trim(apstrSelTenpoArr(1,xIdx))
			xKigyoTenpo = xKigyoTenpo & Right("00000000" & Trim(apstrSelTenpoArr(0,xIdx)),8) & Right("0000" & Trim(apstrSelTenpoArr(1,xIdx)),4)
		Else
			xTenpoCd    = xTenpoCd & "," & Trim(apstrSelTenpoArr(1,xIdx))
			xKigyoTenpo = xKigyoTenpo & "," & Right("00000000" & Trim(apstrSelTenpoArr(0,xIdx)),8) & Right("0000" & Trim(apstrSelTenpoArr(1,xIdx)),4)
		End If
	Next
	
	apstrSelTenpoTxt      = xTenpoCd	'店舗CD (ｶﾝﾏ区切り)
	apstrSelKigyoTenpoTxt = xKigyoTenpo	'企業CD + 店舗CD (ｶﾝﾏ区切り)
	
	afGetTenpoCd = True

End Function


Function afGetTaisyoKigyo()
'************************************************************************
'*	関数名		: Function afGetTaisyoKigyo
'*	機能概要	: 処理対象の企業CDを取得
'*	引数		: 無し
'*	戻り値		: True:正常 / False:異常
'*	備考		:
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx

On Error Resume Next

	afGetTaisyoKigyo = False

	Select Case CLng(apintScreenId)
		Case 1
			' ﾛｸﾞｲﾝ企業がFCジー企業
			xSql = "SELECT 企業CD FROM M_店舗"
			xSql = xSql & " WHERE FCｵｰﾅｰ企業CD = " & Session("wk_ComCd") & " "
		Case 2
			' ﾛｸﾞｲﾝ企業がFCｻﾞｰ企業
			xSql = "SELECT 企業CD FROM M_店舗"
			xSql = xSql & " WHERE (FCｻﾞｰ企業CD = " & Session("wk_ComCd") & " OR 企業CD = " & Session("wk_ComCd") & ") "
		Case 3
			'SVR
			xSql = "SELECT 企業CD FROM M_SVR担当店舗"
			xSql = xSql & " WHERE (ﾛｸﾞｲﾝ企業CD = " & Session("wk_ComCd") & " AND ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LOGONID") & "') "
	End Select
		
	'店舗が選択されてるとき
	If Cstr(apstrSelTenpoTxt) <> "0" Then
		xSql = xSql & " AND RIGHT('0000000' + CONVERT(varchar,企業CD),8)"
		'xSql = xSql & "   + RIGHT('000' + CONVERT(varchar,店舗CD),4) IN ('" & apstrSelKigyoTenpoTxt & "')"	
		xSql = xSql & "   + RIGHT('000' + CONVERT(varchar,店舗CD),4) IN (" & afAddQuotation(apstrSelKigyoTenpoTxt) & ")"	
	End If	
	
	xSql = xSql & " GROUP BY 企業CD"
	xSql = xSql & " ORDER BY 企業CD "
	Call asOutputDebugModeSqlLogTxt("afGetTaisyoKigyo(crw.asp)", xSql)

	Select Case cfMkArraySearchData(xSql, xCnt, apstrKigyoArray, False)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetTaisyoKigyo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 10
			Exit Function
	End Select

	afGetTaisyoKigyo = True

End Function
%>

<%
Function afConvertDecimalToSexagesimalSql(ByVal vDecimalTimeItem, ByVal vDecimalTimeItemName)
'************************************************************************
'*  関数名　　: Function afConvertDecimalToSexagesimalSql()
'*  機能概要　: 時間表示を10進法から60進法に変換するSQLを返却(NULL時は''を返す)
'*  引数　　　: vDecimalTimeItem:10進法の時間項目
'*  　　　　　: vDecimalTimeItemName:ASの項目名
'*  戻り値　　: 60進表示の変換SQL
'*  備考　　　:
'*  更新履歴　: Rev 15.9.3 新規作成 by 福岡
'************************************************************************
    Dim xSql

    xSql = ""
    xSql = xSql & " CASE WHEN " & vDecimalTimeItem & " IS NULL "
    xSql = xSql & "   THEN '' "
    xSql = xSql & "   ELSE CONVERT(VARCHAR, " & cfConvertDecimalToSexagesimalSql(vDecimalTimeItem, "") & ")"
    xSql = xSql & " END "

	If (vDecimalTimeItemName <> "") Then
		xSql = xSql & " AS " & vDecimalTimeItemName & " "
	End If

    afConvertDecimalToSexagesimalSql = xSql

End  Function
%>

<%
Function afReportHTML()
'************************************************************************
'*	関数名		: Function afReportHTML() 
'*	機能概要	: 帳票表示HTMLの作成
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  　　　　　　: Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xobjSvf		'帳票エンジン
	Dim xIdx

On Error Resume Next
	
	afReportHTML = False

	'帳票データ抽出用SQL
	xSql = "SELECT STB_勤怠集計表_従業員.* , " & apintScreenId & " AS 画面ID, " & apintSort & " AS ｿｰﾄ順 "
	xSql = xSql & ",CASE WHEN STB_勤怠集計表_従業員.応援区分 < 2 THEN 0 ELSE 1 END AS 応援出力区分 "
	xSql = xSql & "," & trim(apintOuenHyoji) & " AS 応援表示有無 "
	xSql = xSql & ",Right('0000000'+convert(varchar,STB_勤怠集計表_従業員.企業CD),8)+"
	If CLng(apintSort) < 2 Then
		' 店舗が改頁条件
		xSql = xSql & " Right('0000'+convert(varchar,STB_勤怠集計表_従業員.店舗CD),4) "
	Else
		If CLng(apintSort) > 3 Then
			' 管理区分が改頁条件
			xSql = xSql & " Right('0000'+convert(varchar,STB_勤怠集計表_従業員.店舗CD),4)+Right('0000'+convert(varchar,STB_勤怠集計表_従業員.部署CD),4)+Right('00'+convert(varchar,STB_勤怠集計表_従業員.管理区分),2) "
		Else
			' 部署が改頁条件"
			xSql = xSql & " Right('0000'+convert(varchar,STB_勤怠集計表_従業員.店舗CD),4)+Right('0000'+convert(varchar,STB_勤怠集計表_従業員.部署CD),4) "
		End If
	End If
	xSql = xSql & " AS 改ページキー "
	xSql = xSql & " ,Right('       '+convert(varchar,STB_勤怠集計表_従業員.社員CD),8) AS 社員CD表示"
	xSql = xSql & " ,VM_店舗別勤怠設定.時間表示方法 "
	xSql = xSql & " ," & afConvertDecimalToSexagesimalSql("STB_勤怠集計表_従業員.実労働時間", "実労働時間60")
	xSql = xSql & " ," & afConvertDecimalToSexagesimalSql("STB_勤怠集計表_従業員.単価1時間", "単価1時間60")
	xSql = xSql & " ," & afConvertDecimalToSexagesimalSql("STB_勤怠集計表_従業員.単価2時間", "単価2時間60")
	xSql = xSql & " ," & afConvertDecimalToSexagesimalSql("STB_勤怠集計表_従業員.単価3時間", "単価3時間60")
	xSql = xSql & " ," & afConvertDecimalToSexagesimalSql("STB_勤怠集計表_従業員.単価4時間", "単価4時間60")
	xSql = xSql & " ," & afConvertDecimalToSexagesimalSql("STB_勤怠集計表_従業員.早出時間", "早出時間60")
	xSql = xSql & " ," & afConvertDecimalToSexagesimalSql("STB_勤怠集計表_従業員.残業時間", "残業時間60")
	xSql = xSql & " ," & afConvertDecimalToSexagesimalSql("STB_勤怠集計表_従業員.深夜時間", "深夜時間60")
	xSql = xSql & " ," & afConvertDecimalToSexagesimalSql("STB_勤怠集計表_従業員.深夜残業時間", "深夜残業時間60")
	xSql = xSql & " ," & afConvertDecimalToSexagesimalSql("STB_勤怠集計表_従業員.実労働時間応援", "実労働時間応援60")
	xSql = xSql & " ," & afConvertDecimalToSexagesimalSql("STB_勤怠集計表_従業員.単価1時間応援", "単価1時間応援60")
	xSql = xSql & " ," & afConvertDecimalToSexagesimalSql("STB_勤怠集計表_従業員.単価2時間応援", "単価2時間応援60")
	xSql = xSql & " ," & afConvertDecimalToSexagesimalSql("STB_勤怠集計表_従業員.単価3時間応援", "単価3時間応援60")
	xSql = xSql & " ," & afConvertDecimalToSexagesimalSql("STB_勤怠集計表_従業員.単価4時間応援", "単価4時間応援60")
	xSql = xSql & " FROM STB_勤怠集計表_従業員 "
	xSql = xSql & " LEFT JOIN VM_店舗別勤怠設定 "
	xSql = xSql & "  ON STB_勤怠集計表_従業員.企業CD = VM_店舗別勤怠設定.企業CD "
	xSql = xSql & " AND STB_勤怠集計表_従業員.店舗CD = VM_店舗別勤怠設定.店舗CD "
	xSql = xSql & " LEFT JOIN M_店舗部署設定 "
	xSql = xSql & "  ON STB_勤怠集計表_従業員.企業CD = M_店舗部署設定.企業CD "
	xSql = xSql & " AND STB_勤怠集計表_従業員.店舗CD = M_店舗部署設定.店舗CD "
	xSql = xSql & " AND STB_勤怠集計表_従業員.部署CD = M_店舗部署設定.部署CD "

	xSql = xSql & "WHERE STB_勤怠集計表_従業員.SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & " AND STB_勤怠集計表_従業員.作成日時 = '" & apstrDateTime & "'"
	xSql = xSql & " AND STB_勤怠集計表_従業員.サーバー名 = '" & apstrServerName & "'"
	
	'選択データ出力ボタン押下時は、画面表示データのみ帳票出力するため、SQLに条件追加
	If Request("hidPhase") = "2" Then
		xSql = xSql & " AND STB_勤怠集計表_従業員.企業CD = " & apintKigyoCd
		xSql = xSql & " AND STB_勤怠集計表_従業員.店舗CD = " & Clng(Mid(apstrKey,9,4))
		'改頁条件
		Select Case apintSort
			Case 0,1'店舗
			Case 2,3'店舗, 部署
				xSql = xSql & " AND STB_勤怠集計表_従業員.部署CD = " & Clng(Right(apstrKey,4))
			Case 4,5'店舗, 部署, 管理区分
				xSql = xSql & " AND STB_勤怠集計表_従業員.部署CD = " & Clng(Mid(apstrKey,13,4))
				xSql = xSql & " AND STB_勤怠集計表_従業員.管理区分 = " & Clng(Right(apstrKey,2))
		End Select
	End If

	xSql = xSql & " ORDER BY CASE WHEN STB_勤怠集計表_従業員.企業CD=" & SESSION("Wk_ComCD") & " THEN 0 ELSE STB_勤怠集計表_従業員.企業CD END"
	xSql = xSql & " , STB_勤怠集計表_従業員.店舗CD, 応援出力区分 "
	Select Case apintSort
		Case 0	'店舗(改頁), 従業員区分
			xSql = xSql & " , STB_勤怠集計表_従業員.社員区分, STB_勤怠集計表_従業員.社員CD "
		Case 1	'店舗(改頁), 従業員コード
			xSql = xSql & " , STB_勤怠集計表_従業員.社員CD "
		Case 2	'店舗, 部署(改頁), 従業員区分
			xSql = xSql & " , CASE WHEN VM_店舗別勤怠設定.部署管理単位 = 1 THEN ISNULL(M_店舗部署設定.部署表示順,9999) ELSE 0 END, STB_勤怠集計表_従業員.部署CD, STB_勤怠集計表_従業員.社員区分, STB_勤怠集計表_従業員.社員CD "
		Case 3	'店舗, 部署(改頁), 従業員コード
			xSql = xSql & " , CASE WHEN VM_店舗別勤怠設定.部署管理単位 = 1 THEN ISNULL(M_店舗部署設定.部署表示順,9999) ELSE 0 END, STB_勤怠集計表_従業員.部署CD, STB_勤怠集計表_従業員.社員CD "
		Case 4	'店舗, 部署, 管理区分(改頁), 従業員区分
			xSql = xSql & " , CASE WHEN VM_店舗別勤怠設定.部署管理単位 = 1 THEN ISNULL(M_店舗部署設定.部署表示順,9999) ELSE 0 END, STB_勤怠集計表_従業員.部署CD, STB_勤怠集計表_従業員.管理区分, STB_勤怠集計表_従業員.社員区分, STB_勤怠集計表_従業員.社員CD "
		Case 5	'店舗, 部署, 管理区分(改頁), 従業員コード
			xSql = xSql & " , CASE WHEN VM_店舗別勤怠設定.部署管理単位 = 1 THEN ISNULL(M_店舗部署設定.部署表示順,9999) ELSE 0 END, STB_勤怠集計表_従業員.部署CD, STB_勤怠集計表_従業員.管理区分, STB_勤怠集計表_従業員.社員CD "
	End Select
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, false)
		Case SQL_NG
			'SQLエラー
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintErrCd = 0
			Exit Function
	End Select

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	If apintFormatFlg = 0 Then
	    xobjSvf.pLayoutFileName = "tbr040.xml"
	Else
		xobjSvf.pLayoutFileName = "tbr040_2.xml"
	End If
	
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

	If apintHizukePhase = 0 Then
		xobjSvf.AddItemAssign "範囲名","月度　 ："
	Else
		xobjSvf.AddItemAssign "範囲名","年月日 ："
	End If
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CLng(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing


	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, apstrDateTime)
	End If

	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
		<script language="javascript">
		<!--
    var jOption
    jOption = ''
    jOption = jOption + 'width = 900'
    jOption = jOption + ',height = 600'
    jOption = jOption + ',left = 50'
    jOption = jOption + ',top = 50'
    jOption = jOption + ',menubar = no'
    jOption = jOption + ',toolbar = no'
    jOption = jOption + ',location = no'
    jOption = jOption + ',status = no'
    jOption = jOption + ',resizable = yes'
    jOption = jOption + ',scrollbars = no'
    SubPdfWin = window.open('../tbr040/pop_pdf.asp?hidPdfName=<%=fName%>', '', jOption)
    //-->
		</script>
<%	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If
	
	afReportHTML = True

End Function
%>

<%
Function afGetSTBKintaiSyukei()
'************************************************************************
'*	関数名		: Function afGetSTBKintaiSyukei() 
'*	機能概要	: 明細出力データの取得
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'*  			: Rev 12.6.11  No.362 新勤怠管理 ４次(画面遷移対応) by 吉村
'*  　　　　　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  　　　　　　: Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xIdx
	Dim xIdy
	Dim xData()
	Dim xPageCnt
	Dim xTenpoCd
	Dim xLength
	Dim xVal
	Dim xTmp
	Dim xKigyo

On Error Resume Next
	
	afGetSTBKintaiSyukei = False

	'明細データ抽出用SQL
	xSql = "SELECT STB_勤怠集計表_従業員.* "
	xSql = xSql & ", " & apintScreenId & " AS 画面ID "
	xSql = xSql & ", " & apintSort & " AS ｿｰﾄ順 "
	xSql = xSql & ", CASE WHEN STB_勤怠集計表_従業員.応援区分 < 2 THEN 0 ELSE 1 END AS 応援出力区分 "
	xSql = xSql & ", " & trim(apintOuenHyoji) & " AS 応援表示有無 "
	xSql = xSql & ", Right('0000000' + convert(varchar,STB_勤怠集計表_従業員.企業CD),8) + "
	If CLng(apintSort) < 2 Then
		' 店舗が改頁条件
		xSql = xSql & " Right('0000'+convert(varchar,STB_勤怠集計表_従業員.店舗CD),4) "
	Else
		If CLng(apintSort) > 3 Then
			' 管理区分が改頁条件
			xSql = xSql & " Right('0000'+convert(varchar,STB_勤怠集計表_従業員.店舗CD),4)+Right('0000'+convert(varchar,STB_勤怠集計表_従業員.部署CD),4)+Right('00'+convert(varchar,STB_勤怠集計表_従業員.管理区分),2) "
		Else
			' 部署が改頁条件
			xSql = xSql & " Right('0000'+convert(varchar,STB_勤怠集計表_従業員.店舗CD),4)+Right('0000'+convert(varchar,STB_勤怠集計表_従業員.部署CD),4) "
		End If
	End If
	xSql = xSql & " AS 改ページキー "
	xSql = xSql & ", Right('       '+convert(varchar,STB_勤怠集計表_従業員.社員CD),8) AS 社員CD表示"
	xSql = xSql & ", TMP_店舗.表示順 AS 店舗表示順 "
	xSql = xSql & ", VM_店舗別勤怠設定.時間表示方法 "
	'FROM
	xSql = xSql & " FROM STB_勤怠集計表_従業員 "
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xSql = xSql & ") TMP_店舗"
	xSql = xSql & "  ON TMP_店舗.企業CD=[STB_勤怠集計表_従業員].[企業CD]"
	xSql = xSql & " AND TMP_店舗.店舗CD=[STB_勤怠集計表_従業員].[店舗CD]"
	xSql = xSql & " LEFT JOIN VM_店舗別勤怠設定 "
	xSql = xSql & "  ON STB_勤怠集計表_従業員.企業CD = VM_店舗別勤怠設定.企業CD "
	xSql = xSql & " AND STB_勤怠集計表_従業員.店舗CD = VM_店舗別勤怠設定.店舗CD "
	xSql = xSql & " LEFT JOIN M_店舗部署設定 "
	xSql = xSql & "  ON STB_勤怠集計表_従業員.企業CD = M_店舗部署設定.企業CD "
	xSql = xSql & " AND STB_勤怠集計表_従業員.店舗CD = M_店舗部署設定.店舗CD "
	xSql = xSql & " AND STB_勤怠集計表_従業員.部署CD = M_店舗部署設定.部署CD "
	xSql = xSql & " "
	xSql = xSql & "WHERE STB_勤怠集計表_従業員.SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & "  AND STB_勤怠集計表_従業員.作成日時 = '" & apstrDateTime & "'"
	xSql = xSql & "  AND STB_勤怠集計表_従業員.サーバー名 = '" & apstrServerName & "'"
	
	xSql = xSql & " ORDER BY CASE WHEN STB_勤怠集計表_従業員.企業CD=" & SESSION("Wk_ComCD") & " THEN 0 ELSE STB_勤怠集計表_従業員.企業CD END"
	xSql = xSql & " , STB_勤怠集計表_従業員.店舗CD, 応援出力区分 "
	Select Case apintSort
		Case 0	'店舗(改頁), 従業員区分
			xSql = xSql & " , STB_勤怠集計表_従業員.社員区分, STB_勤怠集計表_従業員.社員CD "
		Case 1	'店舗(改頁), 従業員コード
			xSql = xSql & " , STB_勤怠集計表_従業員.社員CD "
		Case 2	'店舗, 部署(改頁), 従業員区分
			xSql = xSql & " , CASE WHEN VM_店舗別勤怠設定.部署管理単位 = 1 THEN ISNULL(M_店舗部署設定.部署表示順,9999) ELSE 0 END, STB_勤怠集計表_従業員.部署CD, STB_勤怠集計表_従業員.社員区分, STB_勤怠集計表_従業員.社員CD "
		Case 3	'店舗, 部署(改頁), 従業員コード
			xSql = xSql & " , CASE WHEN VM_店舗別勤怠設定.部署管理単位 = 1 THEN ISNULL(M_店舗部署設定.部署表示順,9999) ELSE 0 END, STB_勤怠集計表_従業員.部署CD, STB_勤怠集計表_従業員.社員CD "
		Case 4	'店舗, 部署, 管理区分(改頁), 従業員区分
			xSql = xSql & " , CASE WHEN VM_店舗別勤怠設定.部署管理単位 = 1 THEN ISNULL(M_店舗部署設定.部署表示順,9999) ELSE 0 END, STB_勤怠集計表_従業員.部署CD, STB_勤怠集計表_従業員.管理区分, STB_勤怠集計表_従業員.社員区分, STB_勤怠集計表_従業員.社員CD "
		Case 5	'店舗, 部署, 管理区分(改頁), 従業員コード
			xSql = xSql & " , CASE WHEN VM_店舗別勤怠設定.部署管理単位 = 1 THEN ISNULL(M_店舗部署設定.部署表示順,9999) ELSE 0 END, STB_勤怠集計表_従業員.部署CD, STB_勤怠集計表_従業員.管理区分, STB_勤怠集計表_従業員.社員CD "
	End Select
	Call asOutputDebugModeSqlLogTxt("afGetSTBKintaiSyukei(crw.asp)", xSql)
	
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
		Case SQL_NG
			'SQLエラー
			apstrDetail = "afGetSTBKintaiSyukei(crw.asp):" & err.Description & "【SQL】" & xSql
			Call asErrorLogTxt(apstrDetail)
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintErrCd = 0
			Exit Function
	End Select
	
	If Cstr(apstrSelTenpoTxt) = "0" Then
		xTenpoCd = xData(6,0)
	Else
		xTmp = Split(apstrSelTenpoTxt,",")
		xTenpoCd = xTmp(0)
	End If
	
	If Not afGetKaiPageKey Then
		Exit Function
	End If
	
	'改頁キーをもとに画面表示データのみを配列に設定
	If apstrKey = "" Then
		'ｼﾞｰ、ｻﾞｰ、SVRﾛｸﾞｲﾝ時
		If apintScreenId = "1" Or apintScreenId = "2" Or apintScreenId = "3" Then
			apstrKey = Right("00000000" & Cstr(xData(2,0)),8) & Right("0000" & Cstr(xTenpoCd),4)
		Else
			apstrKey = Right("00000000" & Cstr(apintKigyoCd),8) & Right("0000" & Cstr(xTenpoCd),4)
		End If
		If apintSort >= 2 Then
			apstrKey = apstrKey &  Right("0000" & Cstr(xData(8,0)),4)
		End If
		If apintSort >= 4 Then
			apstrKey = apstrKey &  Right("00" & Cstr(xData(15,0)),2)
		End If
		If Request("hidCurrentTenpo") <> "" Then
			'初期表示店舗指定あり
			For xIdx = 0 To UBound(xData, 2)
				If CStr(xData(80,xIdx)) = CStr(Trim(Request("hidCurrentTenpo"))) Then
					If apintScreenId = "1" Or apintScreenId = "2" Or apintScreenId = "3" Then
						apstrKey = Right("00000000" & Cstr(xData(2,xIdx)),8) & Right("0000" & Cstr(xData(6,xIdx)),4)
					Else
						apstrKey = Right("00000000" & Cstr(apintKigyoCd),8) & Right("0000" & Cstr(xData(6,xIdx)),4)
					End If
					Exit For
				End If
			Next
		End If
	End If

	'検索実行結果表示用の値を設定
	xLength = Len(apstrKey)
	'改頁条件⇒店舗
	If xLength = 12 Then
		apStrTenpoCd = CStr(apstrKey)
		For xIdx = 0 To apIntKaiPageKeyCnt-1
			If CStr(apStrKaiPageKey(1,xIdx)) = apStrTenpoCd Then
				apStrTenpoName = apStrKaiPageKey(2,xIdx)
				apStrTenpoCd = CLng(Right(apStrTenpoCd,4))
				Exit For
			End If
		Next
	End If
	'改頁条件⇒店舗、部署
	If xLength = 16 Then
		apStrTenpoCd = CStr(Left(apstrKey,12))
		For xIdx = 0 To apIntKaiPageKeyCnt-1
			If CStr(apStrKaiPageKey(1,xIdx)) = apStrTenpoCd Then
				apStrTenpoName = apStrKaiPageKey(2,xIdx)
				apStrTenpoCd = CLng(Right(apStrTenpoCd,4))
				Exit For
			End If
		Next
		apStrBushoCd = CLng(Right(apstrKey,4))
		For xIdx = 0 To apIntKaiPageKeyCnt-1
			If CLng(apStrKaiPageKey(3,xIdx)) = apStrBushoCd Then
				apStrBushoName = apStrKaiPageKey(4,xIdx)
				Exit For
			End If
		Next
	End If
	'改頁条件⇒店舗、部署、管理区分
	If xLength = 18 Then
		apStrTenpoCd = CStr(Left(apstrKey,12))
		For xIdx = 0 To apIntKaiPageKeyCnt-1
			If CStr(apStrKaiPageKey(1,xIdx)) = apStrTenpoCd Then
				apStrTenpoName = apStrKaiPageKey(2,xIdx)
				apStrTenpoCd = CLng(Right(apStrTenpoCd,4))
				Exit For
			End If
		Next
		apStrBushoCd = CLng(Mid(apstrKey,13,4))
		For xIdx = 0 To apIntKaiPageKeyCnt-1
			If CLng(apStrKaiPageKey(3,xIdx)) = apStrBushoCd Then
				apStrBushoName = apStrKaiPageKey(4,xIdx)
				Exit For
			End If
		Next
		apStrKanriKbnCd = CLng(Right(apstrKey,2))
		For xIdx = 0 To apIntKaiPageKeyCnt-1
			If CLng(apStrKaiPageKey(5,xIdx)) = apStrKanriKbnCd Then
				apStrKanriKbnName = apStrKaiPageKey(6,xIdx)
				Exit For
			End If
		Next
	End If
	
	Redim Preserve apMeisaiData(78,0)
	Redim Preserve apMeisaiOuenData(78,0)

	'画面表示用データを配列にセット
	For xIdx = 0 To xCnt-1
		If Cstr(Trim(apstrKey)) = Cstr(Trim(xData(78,xIdx))) Then
			'自店舗分
			If Cstr(xData(17,xIdx)) <> TEKIYOU_KBN_OUEN Or (Cstr(xData(17,xIdx)) = TEKIYOU_KBN_OUEN And Cstr(xData(38,xIdx)) = "1") Then
				If Not isEmpty(apMeisaiData(0,0)) Then
					Redim Preserve apMeisaiData(78,Ubound(apMeisaiData,2)+1)
				End If
				For xIdy = 0 To Ubound(apMeisaiData)
					apMeisaiData(xIdy,Clng(Ubound(apMeisaiData,2))) = xData(xIdy,xIdx)
				Next
			Else
			'他店からの応援分
				If Not isEmpty(apMeisaiOuenData(0,0)) Then
					Redim Preserve apMeisaiOuenData(78,Ubound(apMeisaiOuenData,2)+1)
				End If
				For xIdy = 0 To Ubound(apMeisaiData)
					apMeisaiOuenData(xIdy,Clng(Ubound(apMeisaiOuenData,2))) = xData(xIdy,xIdx)
				Next
			End If
			'ｼﾞｰ、ｻﾞｰﾛｸﾞｲﾝ時、検索条件の企業名
			If (apintScreenId = "1" Or apintScreenId = "2") And apStrKigyo = "" Then
				xKigyo = Split(xData(5,xIdx),":")
				If Cstr(xKigyo(1)) = "" Then
					apStrKigyo = "(自企業)"
				Else
					apStrKigyo = Trim(Cstr(xKigyo(1)))	
				End If
			End If
            '時間表示方法のセット
            apIntTimeDisplayMethod = CLng(xData(81,xIdx))
		End If
	Next

    '明細見出し設定(交通費)
    If CLng(apintKoutuuhiKbn) = 0 Then
        apStrKoutuhi = "人件費に含む"
    Else
        apStrKoutuhi = "人件費に含まない"
    End If
    
    '明細見出し設定(ｶｳﾝﾄ金額)
    If CLng(apintCountMoneyKbn) = 0 Then
        apStrCountGak = "人件費に含む"
    Else
        apStrCountGak = "人件費に含まない"
    End If
	
	'明細の見出し設定(ｶｳﾝﾄ1～3)
	For xIdx = 0 To Ubound(apArrCountName,2)
		If apArrCountName(0,xIdx) = Left(apstrKey,8) & Right("0000" & apStrTenpoCd,4) Then
			apStrTitle1 = apArrCountName(1,xIdx)
			apStrTitle2 = apArrCountName(2,xIdx)
			apStrTitle3 = apArrCountName(3,xIdx)
			Exit For
		End If
	Next
			
	afGetSTBKintaiSyukei = True

End Function
%>

<%
Function afUpdateJinkenhiHasuu()
'************************************************************************
'*  関数名　　　: Function afUpdateJinkenhiHasuu()
'*  機能概要　　: 人件費の更新(端数処理を加味)
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.10.10 新規作成 by 神田
'*  　　　　　　: Rev 12.12.4  帳票出力フォーマットで人件費・人件費累計を選択時、端数まるめ処理がされていないバグ対応 by 神田
'*  　　　　　　: Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'*              : Rev 16.12.27 人件費合計金額端数処理修正(勤怠一覧表と合わせ、小数点4桁分判断)  by tamura
'************************************************************************
Dim xSql
Dim xCnt
Dim xKomokuSql
Dim xKomoku1Sql
Dim xKomoku2Sql
Dim xKomoku3Sql

On Error Resume Next

	afUpdateJinkenhiHasuu = False


	xSql = ""
	xSql = xSql & " UPDATE STB_勤怠集計表_従業員 "
	xSql = xSql & "    SET 人件費 = CASE WHEN STB_勤怠集計表_従業員.人件費 IS NULL THEN NULL ELSE "
	xSql = xSql & "                      CASE VM_店舗別勤怠設定.金額計算端数"
	xSql = xSql & "                           WHEN 0 THEN ROUND( ISNULL(STB_勤怠集計表_従業員.人件費,0) + 0.4999, 0)"
	xSql = xSql & "                           WHEN 1 THEN FLOOR( ISNULL(STB_勤怠集計表_従業員.人件費,0) )"
	xSql = xSql & "                           WHEN 2 THEN ROUND( ISNULL(STB_勤怠集計表_従業員.人件費,0) ,0)"
	xSql = xSql & "                      END "
	xSql = xSql & "                 END "
	xSql = xSql & "      , 人件費累計 = CASE WHEN STB_勤怠集計表_従業員.人件費累計 IS NULL THEN NULL ELSE "
	xSql = xSql & "                          CASE VM_店舗別勤怠設定.金額計算端数"
	xSql = xSql & "                               WHEN 0 THEN ROUND( ISNULL(STB_勤怠集計表_従業員.人件費累計,0) + 0.4999, 0)"
	xSql = xSql & "                               WHEN 1 THEN FLOOR( ISNULL(STB_勤怠集計表_従業員.人件費累計,0) )"
	xSql = xSql & "                               WHEN 2 THEN ROUND( ISNULL(STB_勤怠集計表_従業員.人件費累計,0) ,0)"
	xSql = xSql & "                          END "
	xSql = xSql & "                     END "
	xSql = xSql & "      , 人件費応援 = CASE WHEN STB_勤怠集計表_従業員.人件費応援 IS NULL THEN NULL ELSE "
	xSql = xSql & "                          CASE VM_店舗別勤怠設定.金額計算端数"
	xSql = xSql & "                               WHEN 0 THEN ROUND( ISNULL(STB_勤怠集計表_従業員.人件費応援,0) + 0.4999, 0)"
	xSql = xSql & "                               WHEN 1 THEN FLOOR( ISNULL(STB_勤怠集計表_従業員.人件費応援,0) )"
	xSql = xSql & "                              WHEN 2 THEN ROUND( ISNULL(STB_勤怠集計表_従業員.人件費応援,0) ,0)"
	xSql = xSql & "                          END "
	xSql = xSql & "                     END "
	xSql = xSql & "      , 人件費累計応援 = CASE WHEN STB_勤怠集計表_従業員.人件費累計応援 IS NULL THEN NULL ELSE "
	xSql = xSql & "                              CASE VM_店舗別勤怠設定.金額計算端数"
	xSql = xSql & "                                   WHEN 0 THEN ROUND( ISNULL(STB_勤怠集計表_従業員.人件費累計応援,0) + 0.4999, 0)"
	xSql = xSql & "                                   WHEN 1 THEN FLOOR( ISNULL(STB_勤怠集計表_従業員.人件費累計応援,0) )"
	xSql = xSql & "                                   WHEN 2 THEN ROUND( ISNULL(STB_勤怠集計表_従業員.人件費累計応援,0) ,0)"
	xSql = xSql & "                              END "
	xSql = xSql & "                         END "
	xSql = xSql & "      , 人件費集計用 = CASE WHEN STB_勤怠集計表_従業員.人件費集計用 IS NULL THEN NULL ELSE "
	xSql = xSql & "                            CASE VM_店舗別勤怠設定.金額計算端数"
	xSql = xSql & "                                 WHEN 0 THEN ROUND( ISNULL(STB_勤怠集計表_従業員.人件費集計用,0) + 0.4999, 0)"
	xSql = xSql & "                                 WHEN 1 THEN FLOOR( ISNULL(STB_勤怠集計表_従業員.人件費集計用,0) )"
	xSql = xSql & "                                 WHEN 2 THEN ROUND( ISNULL(STB_勤怠集計表_従業員.人件費集計用,0) ,0)"
	xSql = xSql & "                            END "
	xSql = xSql & "                     END "
	xSql = xSql & "      , 人件費累計集計用 = CASE WHEN STB_勤怠集計表_従業員.人件費累計集計用 IS NULL THEN NULL ELSE "
	xSql = xSql & "                                CASE VM_店舗別勤怠設定.金額計算端数"
	xSql = xSql & "                                     WHEN 0 THEN ROUND( ISNULL(STB_勤怠集計表_従業員.人件費累計集計用,0) + 0.4999, 0)"
	xSql = xSql & "                                     WHEN 1 THEN FLOOR( ISNULL(STB_勤怠集計表_従業員.人件費累計集計用,0) )"
	xSql = xSql & "                                     WHEN 2 THEN ROUND( ISNULL(STB_勤怠集計表_従業員.人件費累計集計用,0) ,0)"
	xSql = xSql & "                                END "
	xSql = xSql & "                         END "
	xSql = xSql & "   FROM STB_勤怠集計表_従業員 "
	xSql = xSql & "   LEFT JOIN VM_店舗別勤怠設定 "
	xSql = xSql & "     ON STB_勤怠集計表_従業員.企業CD = VM_店舗別勤怠設定.企業CD "
	xSql = xSql & "    AND ISNULL(STB_勤怠集計表_従業員.所属店舗ＣＤ,STB_勤怠集計表_従業員.店舗CD) = VM_店舗別勤怠設定.店舗CD "
	xSql = xSql & "  WHERE STB_勤怠集計表_従業員.SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & "    AND STB_勤怠集計表_従業員.作成日時 = '" & apstrDateTime & "'"
	xSql = xSql & "    AND STB_勤怠集計表_従業員.サーバー名 = '" & apstrServerName & "'"

	objConn.execute xSql,xCnt
	'エラー
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afUpdateJinkenhiHasuu(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
		Exit Function
	End If


	'項目1～項目3に人件費・人件費累計が存在する場合、項目1～項目3をUPDATE
	'１.取得する項目名を設定
	xKomokuSql = ""
	xKomokuSql = xKomokuSql & " CASE WHEN '人件費' = 'KoumokuName' "
	xKomokuSql = xKomokuSql & "           THEN CASE WHEN STB_勤怠集計表_従業員.応援区分 = 0 "
	xKomokuSql = xKomokuSql & "                     THEN STB_勤怠集計表_従業員.人件費 "
	xKomokuSql = xKomokuSql & "                     ELSE STB_勤怠集計表_従業員.人件費応援 "
	xKomokuSql = xKomokuSql & "                END "
	xKomokuSql = xKomokuSql & "      WHEN '人件費累計' = 'KoumokuName' "
	xKomokuSql = xKomokuSql & "           THEN CASE WHEN STB_勤怠集計表_従業員.応援区分 = 0 "
	xKomokuSql = xKomokuSql & "                     THEN STB_勤怠集計表_従業員.人件費累計 "
	xKomokuSql = xKomokuSql & "                     ELSE STB_勤怠集計表_従業員.人件費累計応援 "
	xKomokuSql = xKomokuSql & "                END "
	xKomokuSql = xKomokuSql & "      ELSE STB_勤怠集計表_従業員.項目1 "
	xKomokuSql = xKomokuSql & " END "
	'  項目1
	xKomoku1Sql = Replace(xKomokuSql, "KoumokuName", apStrSelSetItemColName1)
	'  項目2
	xKomoku2Sql = Replace(xKomokuSql, "KoumokuName", apStrSelSetItemColName2)
	xKomoku2Sql = Replace(xKomoku2Sql, "項目1", "項目2")
	'  項目3
	xKomoku3Sql = Replace(xKomokuSql, "KoumokuName", apStrSelSetItemColName3)
	xKomoku3Sql = Replace(xKomoku3Sql, "項目1", "項目3")
	'２.UPDATEのSQL作成
	xSql = ""
	xSql = xSql & " UPDATE STB_勤怠集計表_従業員 "
	xSql = xSql & "    SET 項目1 = " & xKomoku1Sql
	xSql = xSql & "      , 項目2 = " & xKomoku2Sql
	xSql = xSql & "      , 項目3 = " & xKomoku3Sql
	xSql = xSql & "   FROM STB_勤怠集計表_従業員 "
	xSql = xSql & "  WHERE STB_勤怠集計表_従業員.SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & "    AND STB_勤怠集計表_従業員.作成日時 = '" & apstrDateTime & "'"
	xSql = xSql & "    AND STB_勤怠集計表_従業員.サーバー名 = '" & apstrServerName & "'"
	objConn.execute xSql,xCnt
	'エラー
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afUpdateJinkenhiHasuu(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
		Exit Function
	End If


	afUpdateJinkenhiHasuu = True

End Function
%>

<%
Function afGetShimebi(ByVal vShime, ByVal vGetudoFlg, ByVal vShimePA, ByVal vGetudoFlgPA)
'************************************************************************
'*	関数名		: Function afGetShimebi() 
'*	機能概要	: 締め日取得
'*	引数		: vShime:締日
'*				: vGetudoFlg:月度フラグ
'*				: vShimePA:締日PA
'*				: vGetudoFlgPA:月度フラグPA
'*	戻り値		: SQL_NG        :異常終了
'*				: SQL_DATA_NONE :ﾃﾞｰﾀ無し
'*				: SQL_SUCCESS   :成功
'*	備考		: 日付範囲指定時はセレクトボックスにて選択した日付を使用
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'*				: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'************************************************************************
Dim xSql
Dim xRecCnt

On Error Resume Next

	afGetShimebi = False 

	If apintHizukePhase = 0 Then
	'月度指定時
		'社員の開始日・終了日取得
		Call csGetGetudoDate(apstrNengetu,vShime,vGetudoFlg,apstrDateF,apstrDateT)
		'PAの開始日・終了日取得
		Call csGetGetudoDate(apstrNengetu,vShimePA,vGetudoFlgPA,apstrDateFPA,apstrDateTPA)
		
		apstrNengetuS	= apstrNengetu
		apstrNengetuPA	= apstrNengetu
	Else
	'日付範囲指定時
		apstrDateF	 = apstrHizuke_Start	'社員の開始日
		apstrDateT	 = apstrHizuke_End		'社員の終了日
		apstrDateFPA = apstrHizuke_Start	'PAの開始日
		apstrDateTPA = apstrHizuke_End		'PAの終了日
		
		'FROM日付：社員の月度取得
		Call csGetGetudo(apstrDateF,apstrShimebi(0,0),apstrShimebi(1,0),apstrNengetuS)	'月度取得
		'FROM日付：PAの開始日・終了日取得
		Call csGetGetudo(apstrDateF,apstrShimebi(3,0),apstrShimebi(4,0),apstrNengetuPA)	'月度取得
		
	End If
	apShimebiFlg = True
	afGetShimebi = True
	
End Function
%>

<%
Function afGetRuiTerm(vSKigyoCd,vSimebi,vSimebiPA,vGatudoFg,vGatudoFgPA,vRuikeiKaisi,vRuikeiKaisiPA)
'************************************************************************
'*	関数名		: afGetRuiTerm
'*	機能概要	: 人件費累計期間取得
'*	引数		: vSKigyoCd     :参照企業コード
'*	    		: vSimebi       :締日
'*	    		: vSimebiPA     :締日PA
'*	    		: vGatudoFg     :月度ﾌﾗｸﾞ
'*	    		: vGatudoFgPA   :月度ﾌﾗｸﾞPA
'*	    		: vRuikeiKaisi  :累計開始日
'*	    		: vRuikeiKaisiPA:累計開始日PA
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*  　　　　　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'************************************************************************
Dim xSql		'SQL文字列
Dim xCnt		'件数
Dim xData()		'決算ﾃﾞｰﾀ
Dim xShimebi    '締日・社員
Dim xGatudoFg   '月度ﾌﾗｸﾞ・社員
Dim xRuiFrom    '人件費累計開始月・社員
Dim xMsgKbn

    afGetRuiTerm = false

    '人件費累計期間取得 社員
    If afCalcTerm(0,Mid(apstrNengetu,1,7),apstrJinkenhiRuikeiFromDate,apstrJinkenhiRuikeiToDate,vSKigyoCd,vSimebi,vGatudoFg,vRuikeiKaisi)  = False Then
	    Call csOutputLogTxt(err.number, "afCalcTerm(crw.asp):" & err.Description & "【SQL】" , "Error","tbr040")
	    Exit Function    
    End If
    '人件費累計期間取得 PA
    If afCalcTerm(1,Mid(apstrNengetu,1,7),apstrJinkenhiRuikeiFromDatePa,apstrJinkenhiRuikeiToDatePa,vSKigyoCd,vSimebiPA,vGatudoFgPA,vRuikeiKaisiPA)  = False Then
	    Call csOutputLogTxt(err.number, "afCalcTerm(crw.asp):" & err.Description & "【SQL】" , "Error","tbr040")
	    Exit Function    
    End If
 
    Select Case apintJugyoinKbn
        Case 0 '社員
            apstrJinkenhiTermMsg = "人件費累計は" & _ 
                                   Left(apstrJinkenhiRuikeiFromDate,4) & "年" &  Mid(apstrJinkenhiRuikeiFromDate,6,2) & "月" & _
                                   Mid(apstrJinkenhiRuikeiFromDate,9,2) & "日～" & _
                                   Left(apstrJinkenhiRuikeiToDate,4) & "年" &  Mid(apstrJinkenhiRuikeiToDate,6,2) & "月" & _
                                   Mid(apstrJinkenhiRuikeiToDate,9,2) & "日の累計金額です"                                  
            apstrJinkenhiTermMsg_Disp = "人件費累計は" & _ 
                                   Left(apstrJinkenhiRuikeiFromDate,4) & "年" &  Mid(apstrJinkenhiRuikeiFromDate,6,2) & "月" & _
                                   Mid(apstrJinkenhiRuikeiFromDate,9,2) & "日～" & _
                                   Left(apstrJinkenhiRuikeiToDate,4) & "年" &  Mid(apstrJinkenhiRuikeiToDate,6,2) & "月" & _
                                   Mid(apstrJinkenhiRuikeiToDate,9,2) & "日の累計金額です。"                                  
        Case 1 'ＰＡ
            apstrJinkenhiTermMsg = "人件費累計は" & _ 
                                   Left(apstrJinkenhiRuikeiFromDatePa,4) & "年" &  Mid(apstrJinkenhiRuikeiFromDatePa,6,2) & "月" & _
                                   Mid(apstrJinkenhiRuikeiFromDatePa,9,2) & "日～" & _
                                   Left(apstrJinkenhiRuikeiToDatePa,4) & "年" &  Mid(apstrJinkenhiRuikeiToDatePa,6,2) & "月" & _
                                   Mid(apstrJinkenhiRuikeiToDatePa,9,2) & "日の累計金額です"                                          
            apstrJinkenhiTermMsg_Disp = "人件費累計は" & _ 
                                   Left(apstrJinkenhiRuikeiFromDatePa,4) & "年" &  Mid(apstrJinkenhiRuikeiFromDatePa,6,2) & "月" & _
                                   Mid(apstrJinkenhiRuikeiFromDatePa,9,2) & "日～" & _
                                   Left(apstrJinkenhiRuikeiToDatePa,4) & "年" &  Mid(apstrJinkenhiRuikeiToDatePa,6,2) & "月" & _
                                   Mid(apstrJinkenhiRuikeiToDatePa,9,2) & "日の累計金額です。"                                          

        Case 2 '全員
            If (apstrJinkenhiRuikeiFromDate = apstrJinkenhiRuikeiFromDatePa) And (apstrJinkenhiRuikeiToDate = apstrJinkenhiRuikeiToDatePa) Then              
                apstrJinkenhiTermMsg = "人件費累計は" & _ 
                                       Left(apstrJinkenhiRuikeiFromDate,4) & "年" &  Mid(apstrJinkenhiRuikeiFromDate,6,2) & "月" & _
                                       Mid(apstrJinkenhiRuikeiFromDate,9,2) & "日～" & _
                                       Left(apstrJinkenhiRuikeiToDate,4) & "年" &   Mid(apstrJinkenhiRuikeiToDate,6,2) & "月" & _
                                       Mid(apstrJinkenhiRuikeiToDate,9,2) & "日の累計金額です" 
                apstrJinkenhiTermMsg_Disp = "人件費累計は" & _ 
                                       Left(apstrJinkenhiRuikeiFromDate,4) & "年" &  Mid(apstrJinkenhiRuikeiFromDate,6,2) & "月" & _
                                       Mid(apstrJinkenhiRuikeiFromDate,9,2) & "日～" & _
                                       Left(apstrJinkenhiRuikeiToDate,4) & "年" &   Mid(apstrJinkenhiRuikeiToDate,6,2) & "月" & _
                                       Mid(apstrJinkenhiRuikeiToDate,9,2) & "日の累計金額です。" 
           Else                
                apstrJinkenhiTermMsg = "人件費累計は社員：" & _ 
                                       Left(apstrJinkenhiRuikeiFromDate,4) & "年" &  Mid(apstrJinkenhiRuikeiFromDate,6,2) & "月" & _
                                       Mid(apstrJinkenhiRuikeiFromDate,9,2) & "日～" & _
                                       Left(apstrJinkenhiRuikeiToDate,4) & "年" &   Mid(apstrJinkenhiRuikeiToDate,6,2) & "月" & _
                                       Mid(apstrJinkenhiRuikeiToDate,9,2) & "日、ＰＡ：" & _
                                       Left(apstrJinkenhiRuikeiFromDatePa,4) & "年" &  Mid(apstrJinkenhiRuikeiFromDatePa,6,2) & "月" & _
                                       Mid(apstrJinkenhiRuikeiFromDatePa,9,2) & "日～" & _
                                       Left(apstrJinkenhiRuikeiToDatePa,4) & "年" & Mid(apstrJinkenhiRuikeiToDatePa,6,2) & "月" & _
                                       Mid(apstrJinkenhiRuikeiToDatePa,9,2) & "日の累計金額です" 
                apstrJinkenhiTermMsg_Disp = "人件費累計は社員：" & _ 
                                       Left(apstrJinkenhiRuikeiFromDate,4) & "年" &  Mid(apstrJinkenhiRuikeiFromDate,6,2) & "月" & _
                                       Mid(apstrJinkenhiRuikeiFromDate,9,2) & "日～" & _
                                       Left(apstrJinkenhiRuikeiToDate,4) & "年" &   Mid(apstrJinkenhiRuikeiToDate,6,2) & "月" & _
                                       Mid(apstrJinkenhiRuikeiToDate,9,2) & "日、ＰＡ：" & _
                                       Left(apstrJinkenhiRuikeiFromDatePa,4) & "年" &  Mid(apstrJinkenhiRuikeiFromDatePa,6,2) & "月" & _
                                       Mid(apstrJinkenhiRuikeiFromDatePa,9,2) & "日～" & _
                                       Left(apstrJinkenhiRuikeiToDatePa,4) & "年" & Mid(apstrJinkenhiRuikeiToDatePa,6,2) & "月" & _
                                       Mid(apstrJinkenhiRuikeiToDatePa,9,2) & "日の累計金額です。" 
           End If                                                                                                                            
    End Select

     '明細見出し設定(人件費項目)
    xMsgKbn = 0
    If apintKoutuuhiKbn = 0 Then
        If apintCountMoneyKbn = 0 Then
            xMsgKbn = 1 '両方含む
        Else
            xMsgKbn = 2 '交通費含む
        End If
    Else
        If apintCountMoneyKbn = 0 Then
            xMsgKbn = 3 'カウント金額含む
        Else
            xMsgKbn = 4 '両方含まない
        End If
    End If
    Select Case xMsgKbn
        Case 1
            apStrJinkenhiMsg       = "※人件費には「交通費・ｶｳﾝﾄ金額」が含まれています。"
            apintJinkenhiMsgKbn = 0
        Case 2
            apStrJinkenhiMsg       = "※人件費には「交通費」が含まれています。"
            apintJinkenhiMsgKbn = 1
        Case 3
            apStrJinkenhiMsg       = "※人件費には「カウント金額」が含まれています。"
            apintJinkenhiMsgKbn = 2
        Case 4
            apStrJinkenhiMsg       = ""
            apintJinkenhiMsgKbn = 3
    End Select  

    afGetRuiTerm = True
	
End Function
%>

<%
Function afCalcTerm(vJkbn,vNengetu,vFromDate,vToDate,vSKigyoCd,vSimebi,vGatudoFg,vRuikeiKaisi)
'************************************************************************
'*	関数名		: afCalcTerm
'*	機能概要	: 人件費累計日付取得(年月指定)
'*	引数		: vJkbn         :従業員区分(0:社員,1:PA)
'*	    		: vNengetu      :年月
'*	      		: vFromDate     :開始日
'*	      		: vToDate       :終了日
'*	      		: vSKigyoCd     :参照企業CD
'*	    		: vSimebi       :締日
'*	    		: vGatudoFg     :月度ﾌﾗｸﾞ
'*	    		: vRuikeiKaisi  :累計開始日
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*  更新履歴　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xKigyoCd
Dim xSql		'SQL文字列
Dim xCnt		'件数
Dim xData()		'決算ﾃﾞｰﾀ
Dim xShimebi    '締日・社員
Dim xGatudoFg   '月度ﾌﾗｸﾞ・社員
Dim xRuiFrom    '人件費累計開始月・社員
Dim xTempDateF
Dim xTempDateT
Dim xYear
Dim xNendo
Dim xWorkYm
Dim xWorkMd
Dim xWorkYmd
Dim xWorkMm
Dim xWorkDd

    afCalcTerm = false

    xShimebi     = vSimebi          '締日
    xGatudoFg    = vGatudoFg        '月度ﾌﾗｸﾞ
    xRuiFrom     = vRuikeiKaisi     '人件費累計開始日
  
	If CLng(xRuiFrom) <  CLng(Mid(apstrNengetu,6,2)) Then
		xYear = Mid(apstrNengetu,1,4)
	Else	
		If CLng(xRuiFrom) = CLng(Mid(apstrNengetu,6,2)) Then
			xYear = Mid(apstrNengetu,1,4)
		Else
			xYear = Mid(apstrNengetu,1,4) - 1
		End If
	End IF
	        
    If apintHizukePhase  =  0  Then
        xWorkYm = xYear & "/" & xRuiFrom
        '開始年月日
        Call csGetGetudoDate(xWorkYm, xShimebi, xGatudoFg, vFromDate, xTempDateT)
        '終了年月日 
        Call csGetGetudoDate(vNengetu, xShimebi, xGatudoFg, xTempDateF, vToDate)
    Else

        xNendo = Left(apstrHizuke_Start,4)

        If  CLng(xShimebi) = 99 Then
           xWorkDd = 1
        Else
           xWorkDd = CLng(xShimebi) + 1
        End If

        If  CLng(xShimebi) = 99 Then 
            xWorkMm = xRuiFrom
        Else   
            xWorkMm = CLng(xRuiFrom) - CLng(xGatudoFg)
            If CLng(xWorkMm) = 0 Then
                xWorkMm = 12
            End If
        End If

        xWorkMd = Right("0" & xWorkMm,2) & "/" & Right("0" & xWorkDd,2)
        If Mid(apstrHizuke_Start,6,5)  <  xWorkMd Then
            xNendo = xNendo - 1
        End If   

        call asChangeNendo(xNendo,xRuiFrom,xShimebi,0,xGatudoFg,vFromDate,vToDate)

        If vToDate < apstrHizuke_End Then
        Else
            vToDate = apstrHizuke_End
        End If
        
    End If

	afCalcTerm = True
	
End Function
%>
<%
sub asChangeNendo(apstrNendo,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,apstrDateF,apstrDateT)
'************************************************************************
'*  関数名      : sub asChangeNendo(apstrNendo,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg,apstrDateF,apstrDateT)
'*  機能概要    : 開始日付と終了日付を取得
'*  引数        : apstrNendo        :年度(yyyy)
'*              : apstrKessanM      :決算月(mm)
'*              : apstrKessanD      :決算日(dd)
'*              : apintNendoFlg     :年度ﾌﾗｸﾞ 
'*              : apintGetudoFlg    :月度ﾌﾗｸﾞ 
'*              : apstrDateF        :開始日付(yyyy/mm/dd) 
'*              : apstrDateT        :終了日付(yyyy/mm/dd)
'*  備考        :
'*  更新履歴　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim apstrY
Dim apstrM
Dim apstrD

	'開始日
	if (apstrKessanM = "12") and (apstrKessanD = "99") then
		apstrY = apstrNendo
	else
		apstrY = CLng(apstrNendo) - CLng(apintNendoFlg)
	end if
		
	if (apstrKessanD = "99") then
'		apstrM = right("00" & Datepart("m",Dateadd("m",1,apstrY & "/" & apstrKessanM & "/01")),2)
		apstrM = right("00" & Datepart("m",Dateadd("m",0,apstrY & "/" & apstrKessanM & "/01")),2)
		apstrD = "01"
	else
'		apstrM = right("00" & Datepart("m",Dateadd("m",1,Dateadd("m",-CLng(apintGetudoFlg),apstrY & "/" & apstrKessanM & "/01"))),2)
		apstrM = right("00" & Datepart("m",Dateadd("m",0,Dateadd("m",-CLng(apintGetudoFlg),apstrY & "/" & apstrKessanM & "/01"))),2)
		apstrD = right("00" & Datepart("d",Dateadd("d",1,apstrY & "/" & apstrM & "/" & apstrKessanD)),2)
	end if
	
	apstrDateF = apstrY & "/" & apstrM & "/" & apstrD
	
	'終了日
	apstrY = Datepart("yyyy",Dateadd("d",-1,Dateadd("yyyy",1,apstrDateF)))
	apstrM = right("00" & Datepart("m",Dateadd("d",-1,Dateadd("yyyy",1,apstrDateF))),2)
	apstrD = right("00" & Datepart("d",Dateadd("d",-1,Dateadd("yyyy",1,apstrDateF))),2)
	
	apstrDateT = apstrY & "/" & apstrM & "/" & apstrD
	
end sub
%>

<%
Sub asGetRuiKin()
'************************************************************************
'*	関数名		: asGetRuiKin
'*	機能概要	: 人件費累計金額取得
'*	引数		: 無し
'*	備考		:
'*  更新履歴　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'************************************************************************
	
    apstrRuikeiKingakuFrom = Request("hidJinkenhiKingaku_From")
    apstrRuikeiKingakuTo   = Request("hidJinkenhiKingaku_To")
 
    If apstrRuikeiKingakuFrom = "" Then
        apstrRuikeiKingakuFrom = 0
    End If
    If apstrRuikeiKingakuTo = "" Then
        apstrRuikeiKingakuTo = 0
    End If
  
    apintRuikeiKingakuKubun = 0
    
    If apstrRuikeiKingakuFrom > 0 Then
        apintRuikeiKingakuKubun = 1 
    End If
    If  apstrRuikeiKingakuTo > 0 Then
        If apintRuikeiKingakuKubun = 0 Then
            apintRuikeiKingakuKubun = 2
        Else
            apintRuikeiKingakuKubun = 3
        End If 
    End If

    If apstrRuikeiKingakuFrom  = 0 Then
        apstrRuikeiKingakuFrom = 0
    End If
    If apstrRuikeiKingakuTo    = 0 Then
        apstrRuikeiKingakuTo   = 9999
    End If

    apstrRuikeiKingakuFrom2 = apstrRuikeiKingakuFrom * 10000
    apstrRuikeiKingakuTo2   = apstrRuikeiKingakuTo   * 10000

    Select Case apintRuikeiKingakuKubun
    Case 0 '双方入力無
        apStrJinRuiGakMsg = ""
    Case 1 'Fromのみ入力
        apStrJinRuiGakMsg = apstrRuikeiKingakuFrom & "万円～"
    Case 2 'Toのみ入力
        apStrJinRuiGakMsg = "～" & apstrRuikeiKingakuTo & "万円"
    Case 3 '双方入力無
        apStrJinRuiGakMsg = apstrRuikeiKingakuFrom & "万円～" & apstrRuikeiKingakuTo & "万円"
    End Select

End Sub
%>

<%
Function afGetVMTenpobetu()
'************************************************************************
'*	関数名		: Function afGetVMTenpobetu
'*	機能概要	: VM_店舗別勤怠設定を取得
'*	引数		: 無し
'*	戻り値		: True:正常 / False:異常
'*	備考		:
'*	更新履歴	: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'*  更新履歴　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'************************************************************************
Dim xSql
Dim xCnt

On Error Resume Next

	afGetVMTenpobetu = False
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " M_企業.企業略称,"
	xSql = xSql & " VM_店舗別勤怠設定.店舗CD,"
	xSql = xSql & " M_店舗.店舗名称,"
	xSql = xSql & " M_店舗.業態CD,"
	xSql = xSql & " VM_店舗別勤怠設定.企業CD,"
	xSql = xSql & " VM_店舗別勤怠設定.参照企業CD,"
	xSql = xSql & " CASE WHEN VM_店舗別勤怠設定.FCｵｰﾅｰ企業CD = 0 OR VM_店舗別勤怠設定.FCｵｰﾅｰ企業CD <> VM_店舗別勤怠設定.参照企業CD THEN 0 ELSE 1 END AS FC判定ﾌﾗｸﾞ,"
	xSql = xSql & " VM_店舗別勤怠設定.締日,"
	xSql = xSql & " VM_店舗別勤怠設定.締日PA,"
	xSql = xSql & " VM_店舗別勤怠設定.月度ﾌﾗｸﾞ,"
	xSql = xSql & " VM_店舗別勤怠設定.月度ﾌﾗｸﾞPA,"
	xSql = xSql & " 勤怠締企業CHK.締年月度 AS 企業締年月度,"
	xSql = xSql & " 勤怠締企業CHK.締年月度PA AS 企業締年月度PA,"
	xSql = xSql & " 勤怠締店舗CHK.締年月度 AS 店舗締年月度,"
	xSql = xSql & " 勤怠締店舗CHK.締年月度PA AS 店舗締年月度PA,"
	xSql = xSql & " VM_店舗別勤怠設定.人件費表示月給者,"
	xSql = xSql & " VM_店舗別勤怠設定.人件費表示日給者,"
	xSql = xSql & " VM_店舗別勤怠設定.人件費表示時給者,"
	xSql = xSql & " VM_店舗別勤怠設定.ｶｳﾝﾄ1名称,"
	xSql = xSql & " VM_店舗別勤怠設定.ｶｳﾝﾄ2名称,"
	xSql = xSql & " VM_店舗別勤怠設定.ｶｳﾝﾄ3名称,"
	xSql = xSql & " VM_店舗別勤怠設定.人件費累計開始日,"
	xSql = xSql & " VM_店舗別勤怠設定.人件費累計開始日PA"
	xSql = xSql & " FROM VM_店舗別勤怠設定"
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & " SELECT 企業CD, 店舗CD,締年月度,締年月度PA"
	xSql = xSql & " FROM B_勤怠締F"
    xSql = xSql & " WHERE 店舗CD = 0 ) AS 勤怠締企業CHK"
	xSql = xSql & " ON VM_店舗別勤怠設定.参照企業CD = 勤怠締企業CHK.企業CD"
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & " SELECT 企業CD, 店舗CD,締年月度,締年月度PA"
	xSql = xSql & " FROM B_勤怠締F"
	xSql = xSql & " WHERE 店舗CD > 0 ) AS 勤怠締店舗CHK"
	xSql = xSql & " ON VM_店舗別勤怠設定.企業CD = 勤怠締店舗CHK.企業CD "
	xSql = xSql & " AND VM_店舗別勤怠設定.店舗CD = 勤怠締店舗CHK.店舗CD "
	xSql = xSql & " LEFT JOIN M_店舗 ON"
	xSql = xSql & " M_店舗.企業CD = VM_店舗別勤怠設定.企業CD"
	xSql = xSql & " AND M_店舗.店舗CD = VM_店舗別勤怠設定.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業 ON"
	xSql = xSql & " M_企業.企業CD = VM_店舗別勤怠設定.企業CD"
	
	Select Case apintScreenId
		Case 0
			xSql = xSql &  " WHERE VM_店舗別勤怠設定.企業CD = " & Session("Wk_ComCd")
		Case 1
			xSql = xSql &  " WHERE VM_店舗別勤怠設定.FCｵｰﾅｰ企業CD = " & Session("Wk_ComCd")
			xSql = xSql &  " AND VM_店舗別勤怠設定.企業CD = " & apintKigyoCd
		Case 2
			If CLng(apintKigyoCd) = 0 Then
				xSql = xSql &  " WHERE VM_店舗別勤怠設定.企業CD = " & Session("Wk_ComCd")
				xSql = xSql &  " OR VM_店舗別勤怠設定.FCｻﾞｰ企業CD = " & Session("Wk_ComCd")
			ElseIf CLng(apintKigyoCd) = CLng(Session("Wk_ComCd")) Then
				xSql = xSql &  " WHERE VM_店舗別勤怠設定.企業CD = " & Session("Wk_ComCd")
			Else
				xSql = xSql &  " WHERE VM_店舗別勤怠設定.FCｻﾞｰ企業CD = " & Session("Wk_ComCd")
			End If
		Case 3 
			xSql = xSql &  " INNER JOIN"
			xSql = xSql &  "  (SELECT 企業CD,店舗CD FROM M_SVR担当店舗"
			xSql = xSql &  "     WHERE ﾛｸﾞｲﾝ企業CD = " & Session("Wk_ComCd")
			xSql = xSql &  "     AND ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") & "') SVR店舗TBL"           
			xSql = xSql &  " ON VM_店舗別勤怠設定.企業CD = SVR店舗TBL.企業CD"
			xSql = xSql &  " AND VM_店舗別勤怠設定.店舗CD = SVR店舗TBL.店舗CD"
			xSql = xSql &  " AND VM_店舗別勤怠設定.企業CD = " & apintKigyoCd
	End Select
	
	If apstrSelKigyoTenpoTxt <> "0" Then
	Select Case apintScreenId
		Case 0,1,2
			If apstrSelKigyoTenpoTxt <> 0 Then
				xSql = xSql & " AND RIGHT('0000000' + CONVERT(varchar,VM_店舗別勤怠設定.企業CD),8)"
				xSql = xSql & "   + RIGHT('000' + CONVERT(varchar,VM_店舗別勤怠設定.店舗CD),4) IN (" & apstrSelKigyoTenpoTxt & ")"
			End If
		Case 3
			If apstrSelKigyoTenpoTxt <> 0 Then
				xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(varchar,VM_店舗別勤怠設定.企業CD),8)"
				xSql = xSql & "   + RIGHT('000' + CONVERT(varchar,VM_店舗別勤怠設定.店舗CD),4) IN (" & apstrSelKigyoTenpoTxt & ")"
			End If
	End Select
	End If
	xSql = xSql &  " ORDER BY VM_店舗別勤怠設定.店舗CD"
	Call asOutputDebugModeSqlLogTxt("afGetVMTenpobetu(crw.asp)", xSql)
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql,apintTenpTbCnt,apTenpTb,False)
		Case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afGetVMTenpobetu(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
			Exit Function
		Case SQL_DATA_NONE
		'該当データなし
			afoutWork1 = SQL_DATA_NONE
			Exit Function
	End Select
	
	'明細、CSVの見出しのｶｳﾝﾄ1～3用に配列へ設定
	Call asSetArrCountName()
	
	afGetVMTenpobetu = True

End Function
%>

<%
Function afoutWork1()
'************************************************************************
'*	関数名		: Function afoutWork1
'*	機能概要	: ワーク作成
'*	引数		: 無し
'*	戻り値		: SQL_NG        :ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*				: SQL_DATA_NONE :ﾃﾞｰﾀ無し
'*				: SQL_SUCCESS   :成功
'*	備考		:
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'*				: 2011/10/03 Ver 11.10.3 配送部門が表示されないバグ修正 By M.Iiduka
'* 				: Rev 12.7.2 FCｻﾞｰﾛｸﾞｲﾝﾊﾞｸﾞ対応 by 西野
'*  　　        : Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 18.3.7   【保守対応】FCｻﾞｰﾛｸﾞｲﾝ時に明細が正しく取得できない不具合修正（help-2210） by 末永
'************************************************************************
Dim xSql
Dim xIdx
Dim xIdx2
Dim xCnt
Dim xSimeYm	'勤怠締月度

On Error Resume Next

	afoutWork1 = SQL_NG
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " M_企業.企業略称,"
	xSql = xSql & " VM_店舗別勤怠設定.店舗CD,"
	xSql = xSql & " M_店舗.店舗名称,"
	xSql = xSql & " M_店舗.業態CD,"
	xSql = xSql & " VM_店舗別勤怠設定.企業CD,"
	xSql = xSql & " VM_店舗別勤怠設定.参照企業CD,"
	xSql = xSql & " CASE WHEN VM_店舗別勤怠設定.FCｵｰﾅｰ企業CD = 0 OR VM_店舗別勤怠設定.FCｵｰﾅｰ企業CD <> VM_店舗別勤怠設定.参照企業CD THEN 0 ELSE 1 END AS FC判定ﾌﾗｸﾞ,"
	xSql = xSql & " VM_店舗別勤怠設定.締日,"
	xSql = xSql & " VM_店舗別勤怠設定.締日PA,"
	xSql = xSql & " VM_店舗別勤怠設定.月度ﾌﾗｸﾞ,"
	xSql = xSql & " VM_店舗別勤怠設定.月度ﾌﾗｸﾞPA,"
	xSql = xSql & " 勤怠締企業CHK.締年月度 AS 企業締年月度,"
	xSql = xSql & " 勤怠締企業CHK.締年月度PA AS 企業締年月度PA,"
	xSql = xSql & " 勤怠締店舗CHK.締年月度 AS 店舗締年月度,"
	xSql = xSql & " 勤怠締店舗CHK.締年月度PA AS 店舗締年月度PA,"
	xSql = xSql & " VM_店舗別勤怠設定.人件費表示月給者,"
	xSql = xSql & " VM_店舗別勤怠設定.人件費表示日給者,"
	xSql = xSql & " VM_店舗別勤怠設定.人件費表示時給者,"
	xSql = xSql & " VM_店舗別勤怠設定.ｶｳﾝﾄ1名称,"
	xSql = xSql & " VM_店舗別勤怠設定.ｶｳﾝﾄ2名称,"
	xSql = xSql & " VM_店舗別勤怠設定.ｶｳﾝﾄ3名称,"
	xSql = xSql & " VM_店舗別勤怠設定.人件費累計開始日,"
	xSql = xSql & " VM_店舗別勤怠設定.人件費累計開始日PA"
	xSql = xSql & " FROM VM_店舗別勤怠設定"
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & "      SELECT 企業CD, 店舗CD,締年月度,締年月度PA"
	xSql = xSql & "        FROM B_勤怠締F"
    xSql = xSql & "       WHERE 店舗CD = 0 "
    xSql = xSql & "           ) AS 勤怠締企業CHK"
	xSql = xSql & "   ON VM_店舗別勤怠設定.参照企業CD = 勤怠締企業CHK.企業CD"
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & "      SELECT 企業CD, 店舗CD,締年月度,締年月度PA"
	xSql = xSql & "        FROM B_勤怠締F"
	xSql = xSql & "       WHERE 店舗CD > 0 "
	xSql = xSql & "           ) AS 勤怠締店舗CHK"
	xSql = xSql & "   ON VM_店舗別勤怠設定.企業CD = 勤怠締店舗CHK.企業CD "
	xSql = xSql & "  AND VM_店舗別勤怠設定.店舗CD = 勤怠締店舗CHK.店舗CD "
	xSql = xSql & " LEFT JOIN M_店舗 "
	xSql = xSql & "   ON M_店舗.企業CD = VM_店舗別勤怠設定.企業CD"
	xSql = xSql & "  AND M_店舗.店舗CD = VM_店舗別勤怠設定.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業 "
	xSql = xSql & "   ON M_企業.企業CD = VM_店舗別勤怠設定.企業CD"
	Select Case apintScreenId
		Case 0
			xSql = xSql &  " WHERE VM_店舗別勤怠設定.企業CD = " & Session("Wk_ComCd")
		Case 1
			xSql = xSql &  " WHERE VM_店舗別勤怠設定.FCｵｰﾅｰ企業CD = " & Session("Wk_ComCd")
			xSql = xSql &  "   AND VM_店舗別勤怠設定.企業CD = " & apintKigyoCd
		Case 2
			If CLng(Session("Wk_ComCd")) = CLng(apintKigyoCd) Then
				xSql = xSql &  " WHERE VM_店舗別勤怠設定.企業CD = " & apintKigyoCd
			Else
				xSql = xSql &  " WHERE VM_店舗別勤怠設定.FCｻﾞｰ企業CD = " & Session("Wk_ComCd")
				If apintKigyoCd <> "0" Then
				xSql = xSql &  "   AND VM_店舗別勤怠設定.企業CD = " & apintKigyoCd
				End If
			End If
		Case 3 
			xSql = xSql &  " INNER JOIN"
			xSql = xSql &  "  (SELECT 企業CD,店舗CD FROM M_SVR担当店舗"
			xSql = xSql &  "     WHERE ﾛｸﾞｲﾝ企業CD = " & Session("Wk_ComCd")
			xSql = xSql &  "     AND ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") & "') SVR店舗TBL"           
			xSql = xSql &  "  ON VM_店舗別勤怠設定.企業CD = SVR店舗TBL.企業CD"
			xSql = xSql &  " AND VM_店舗別勤怠設定.店舗CD = SVR店舗TBL.店舗CD"
			xSql = xSql &  " AND VM_店舗別勤怠設定.企業CD = " & apintKigyoCd
	End Select
	If apstrSelKigyoTenpoTxt <> "0" Or CLng(apintTenpoKbn) = 0 Then
	Select Case apintScreenId
		Case 0,1,2
			If apstrSelKigyoTenpoTxt <> 0 Or CLng(apintTenpoKbn) = 0 Then
				xSql = xSql & " AND RIGHT('0000000' + CONVERT(varchar,VM_店舗別勤怠設定.企業CD),8)"
				If CLng(apintTenpoKbn) = 0 Then
					xSql = xSql & "   + RIGHT('000' + CONVERT(varchar,VM_店舗別勤怠設定.店舗CD),4) IN (" & Right("00000000" & apintKigyoCd,8) & Right("0000" & apstrSelTenpoTxt,4) & ")"				
				Else
					xSql = xSql & "   + RIGHT('000' + CONVERT(varchar,VM_店舗別勤怠設定.店舗CD),4) IN (" & apstrSelKigyoTenpoTxt & ")"
				End If
			End If
		Case 3
			If apstrSelKigyoTenpoTxt <> 0 Or CLng(apintTenpoKbn) = 0 Then
				xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(varchar,VM_店舗別勤怠設定.企業CD),8)"
				xSql = xSql & "   + RIGHT('000' + CONVERT(varchar,VM_店舗別勤怠設定.店舗CD),4) IN (" & apstrSelKigyoTenpoTxt & ")"
			End If
	End Select
	End If
	xSql = xSql &  " ORDER BY VM_店舗別勤怠設定.店舗CD"

	Call asOutputDebugModeSqlLogTxt("afoutWork1(crw.asp)", xSql)
	'SQL実行
	Select Case cfMkArraySearchData(xSql,apintTenpTbCnt,apTenpTb,False)
		Case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afoutWork1(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
			Exit Function
		Case SQL_DATA_NONE
		'該当データなし
			afoutWork1 = SQL_DATA_NONE
			Exit Function
	End Select
	
	'明細、CSVの見出しのｶｳﾝﾄ1～3用に配列へ設定
	Call asSetArrCountName()
	
	xCnt = 0
	For xIdx = 0 To apintTenpTbCnt - 1
		If Not afGetShimebi(apTenpTb(T_COL_SIMEBI,xIdx),apTenpTb(T_COL_GATSUDO_FLG,xIdx),apTenpTb(T_COL_SIMEBI_PA,xIdx),apTenpTb(T_COL_GATSUDO_FLG_PA,xIdx)) Then
			Exit function
		End If

        '人件費累計期間取得
        If afGetRuiTerm(apTenpTb(T_COL_REF_KIGYO_CD,xIdx),apTenpTb(T_COL_SIMEBI,xIdx),apTenpTb(T_COL_SIMEBI_PA,xIdx),_
                        apTenpTb(T_COL_GATSUDO_FLG,xIdx),apTenpTb(T_COL_GATSUDO_FLG_PA,xIdx),_
                        apTenpTb(T_COL_RUIKEIKAISI,xIdx),apTenpTb(T_COL_RUIKEIKAISI_PA,xIdx))  = False Then
            Exit Function
        End If
	
		'*** 単価設定取得 ***
		If Cstr(apTenpTb(T_COL_FC_FLG,xIdx)) = "0" Then
			If afGetTankaTime() = False Then
				Exit Function
			End If
		Else
			If afGetTankaTimeFC(apTenpTb(T_COL_REF_KIGYO_CD,xIdx),apTenpTb(T_COL_TENP_CD,xIdx)) = False Then
				Exit Function
			End If
		End If
	
		'---単価設定取得
		If afSetTankaTime(apTenpTb(T_COL_TENP_CD,xIdx),apTenpTb(T_COL_GYOTAI_CD,xIdx),apTimeKbn,apTimeUp,apTimeDate,apTankaSet,apKihonKbn,apKihonUp,apTokuteiKbn) = False Then
			Exit Function
		End If
		
		If apintFormatFlg <> 0 Then
			'項目1～3を設定
			If Not afGetSyukeiHyouSetteiItem(xIdx) Then
				Exit Function
			End If
		End If
		
		'一回目：社員、二回目：PA/A
		For xIdx2 = 0 To 1
			'---------------------------------------------------------
			'勤怠締月度ｾｯﾄ
			xSimeYm = ""
			'一回目：社員
			If xIdx2 = 0 Then
				'企業か店舗で勤怠締済の場合
				If IsNull(apTenpTb(T_COL_K_SIME,xIdx)) = False Or IsNull(apTenpTb(T_COL_T_SIME,xIdx)) = False Then
					If IsNull(apTenpTb(T_COL_T_SIME,xIdx)) = True Then
						xSimeYm = apTenpTb(T_COL_K_SIME,xIdx)
					ElseIf IsNull(apTenpTb(T_COL_K_SIME,xIdx)) = True Then
						xSimeYm = apTenpTb(T_COL_T_SIME,xIdx)
					Else
						'店舗月度 >= 企業月度
						If apTenpTb(T_COL_T_SIME,xIdx) >= apTenpTb(T_COL_K_SIME,xIdx) Then
							xSimeYm = apTenpTb(T_COL_T_SIME,xIdx)
						Else
							xSimeYm = apTenpTb(T_COL_K_SIME,xIdx)
						End If					
					End If
				End If
			
			'二回目：PA/A
			Else
				'企業か店舗で勤怠締済の場合
				If IsNull(apTenpTb(T_COL_K_SIME_PA,xIdx)) = False Or IsNull(apTenpTb(T_COL_T_SIME_PA,xIdx)) = False Then
					If IsNull(apTenpTb(T_COL_T_SIME_PA,xIdx)) = True Then
						xSimeYm = apTenpTb(T_COL_K_SIME_PA,xIdx)
					ElseIf IsNull(apTenpTb(T_COL_K_SIME_PA,xIdx)) = True Then
						xSimeYm = apTenpTb(T_COL_T_SIME_PA,xIdx)
					Else
						'店舗月度 >= 企業月度
						If apTenpTb(T_COL_T_SIME_PA,xIdx) >= apTenpTb(T_COL_K_SIME_PA,xIdx) Then
							xSimeYm = apTenpTb(T_COL_T_SIME_PA,xIdx)
						Else
							xSimeYm = apTenpTb(T_COL_K_SIME_PA,xIdx)
						End If					
					End If
				End If
			End If			
			'---------------------------------------------------------
			
			'データ抽出対象かチェック
			If (xIdx2 = 0 And trim(apintJugyoinKbn) <> "1") Or _
			   (xIdx2 = 1 And trim(apintJugyoinKbn) <> "0") Then
			
				' 勤怠締済みでかつ日付指定で「月度指定」が、表示所属で「現所属」が選択されている場合
				' 応援表示無しの場合　勤怠締め集計からﾚｺｰﾄﾞ表示
				If (xSimeYm <> "" And xSimeYm >= apstrNengetu) And CLng(apintHyoujiSyozoku) = 0 And apintHizukePhase = 0 And apintOuenHyoji = "0" Then

					'勤怠締集計ファイル抽出
					Select Case afoutWork2(xIdx,xIdx2)
						Case SQL_NG
							Exit Function
						Case SQL_SUCCESS
							xCnt = 1
					End Select
		
				'勤怠締されていない場合 日付指定が「日付範囲指定」の場合
				Else
					'勤怠ファイル抽出
					Select Case afoutWork3(xIdx,xIdx2,xSimeYm)
						Case SQL_NG
							Exit Function
						Case SQL_SUCCESS
							xCnt = 1
					End Select
				End If
				
			End If
			
		Next			
		
		If apintOuenHyoji <> "0" then
			'応援ファイル抽出
			Select Case afoutWorkOuen(xIdx,apintJugyoinKbn)
				Case SQL_NG
					Exit Function
				Case SQL_SUCCESS
					xCnt = 1
			End Select
		End If

    Next

	'データ無し
	If xCnt = 0 Then
		afoutWork1 = SQL_DATA_NONE
		Exit Function
	End If
	
	afoutWork1 = SQL_SUCCESS
	
End Function
%>

<%
Function afoutWork2(inIdx,inSyainKbn)
'************************************************************************
'*	関数名		: Function afoutWork2
'*	機能概要	: ワーク作成
'*	引数		: inIdx      :添字
'*				: inSyainKbn :社員区分
'*	戻り値		: SQL_NG        :ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*				: SQL_DATA_NONE :ﾃﾞｰﾀ無し
'*				: SQL_SUCCESS   :成功
'*	備考		:
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'*  　　　　　　: Rev 12.11.14 対象期間にない適用区分が人件費累計の数値に加算されないバグ対応(B_勤怠締集計F) by 西野
'*  　　　　　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*				: Rev 15.12.16 応援人件費と応援交通費を分けて使用  by tamura
'************************************************************************
Dim xSql
Dim xIdx
'編集用
Dim xSyainCd			'社員コード
Dim xSyainNm			'社員名称
Dim xSyainKbn			'社員区分
Dim xJitudo				'実働時間計
Dim xJinkenhi			'人件費
Dim xJinkenhiRui		'人件費累計
Dim xSubJinkenhiRui		'人件費累計用交通費&ｶｳﾝﾄ金額
Dim xBusyoCd			'部署CD
Dim xBusyoNm			'部署名称
Dim xKanriKubunCd		'管理区分CD
Dim xKanriKubunNm		'管理区分名称
Dim xShukkinsu			'出勤数
Dim xYukyusu			'有給数
Dim xKekkinsu			'欠勤数
Dim xOuenJitudo			'B_応援F.実労働時間
Dim xOuenTan1			'B_応援F.単価1時間
Dim xOuenTan2			'B_応援F.単価2時間
Dim xOuenTan3			'B_応援F.単価3時間
Dim xOuenTan4			'B_応援F.単価4時間
Dim xOuenJinkenhi		'B_応援F.人件費
Dim xOuenJinkenhiRui	'応援Fの人件費累計
Dim xOuenKoutuhi		'B_応援F.交通費
Dim xOuenKoutuhiRui		'応援Fの交通費累計
Dim xOuenNisu			'応援回数
Dim xInsCount			'出力回数

Dim xCount1Kin
Dim xCount2Kin
Dim xCount3Kin
Dim xCount1Kai
Dim xCount2Kai
Dim xCount3Kai
Dim xCountTotalKin
Dim xJinkenhiHyoji
Dim xKoutuhi
Dim xRuikeiKingakuFg    '人件費累計金額がFrom～Toに含まれない場合:0、含まれる場合:1
Dim xWarningKbn

Redim xOuenDate(3,1)	'日付ﾃﾞｰﾀ格納配列

On Error Resume Next

	afoutWork2 = SQL_NG
	
	'--------------------------------------------------------------------
	'①B_勤怠集計Fから対象データを抽出し、WB_勤怠集計表_従業員別に出力
	'--------------------------------------------------------------------
	xSql = "SELECT "
	xSql = xSql & " B_勤怠締集計F.社員CD"
	xSql = xSql & ",B_勤怠締集計F.氏名"
	xSql = xSql & ",B_勤怠締集計F.社員区分"
	xSql = xSql & ",B_勤怠締集計F.適用区分"
	xSql = xSql & ",B_勤怠締集計F.実労働時間 AS 実労働時間"
	xSql = xSql & ",B_勤怠締集計F.単価1時間 AS 単価1時間"
	xSql = xSql & ",B_勤怠締集計F.単価2時間 AS 単価2時間"
	xSql = xSql & ",B_勤怠締集計F.単価3時間 AS 単価3時間"
	xSql = xSql & ",B_勤怠締集計F.単価4時間 AS 単価4時間"
	xSql = xSql & ",B_勤怠締集計F.早出時間 AS 早出時間"
	xSql = xSql & ",B_勤怠締集計F.残業時間 AS 残業時間"
	xSql = xSql & ",B_勤怠締集計F.深夜時間 AS 深夜時間"
	xSql = xSql & ",B_勤怠締集計F.深夜残業時間 AS 深夜残業時間"
	xSql = xSql & ",B_勤怠締集計F.区分0件数 + B_勤怠締集計F.区分1件数 +"
	xSql = xSql & " (CASE WHEN 勤務区分7.企業CD IS NULL THEN 0 ELSE B_勤怠締集計F.区分7件数 END) +"
	xSql = xSql & " (CASE WHEN 勤務区分8.企業CD IS NULL THEN 0 ELSE B_勤怠締集計F.区分8件数 END) +"
	xSql = xSql & " (CASE WHEN 勤務区分9.企業CD IS NULL THEN 0 ELSE B_勤怠締集計F.区分9件数 END) "
	xSql = xSql & " AS 出勤日数"
	xSql = xSql & ",B_勤怠締集計F.区分3件数 AS 有休"
	xSql = xSql & ",B_勤怠締集計F.区分5件数 AS 欠勤"
	xSql = xSql & ",B_勤怠締集計F.人件費"
	xSql = xSql & ",B_勤怠締集計F.人件費累計"
	xSql = xSql & ",B_勤怠締集計F.基本単価"
	xSql = xSql & ",B_勤怠締集計F.単価1,B_勤怠締集計F.単価2"
	xSql = xSql & ",B_勤怠締集計F.単価3,B_勤怠締集計F.単価4"
	xSql = xSql & ",B_勤怠締集計F.新単価開始日"
	xSql = xSql & ",B_勤怠締集計F.新基本単価"
	xSql = xSql & ",B_勤怠締集計F.新単価1,B_勤怠締集計F.新単価2"
	xSql = xSql & ",B_勤怠締集計F.新単価3,B_勤怠締集計F.新単価4 "
	xSql = xSql & ",IsNull(M_社員.部署CD, 0) AS 部署CD, IsNull(M_部署.部署名称, '') AS 部署名称 "
	xSql = xSql & ",IsNull(M_社員.管理区分, 0) AS 管理区分CD, IsNull(M_管理区分.管理区分名称, '') AS 管理区分名称 "
	xSql = xSql & ",B_勤怠締集計F.ｶｳﾝﾄ金額1 + B_勤怠締集計F.ｶｳﾝﾄ金額2 + B_勤怠締集計F.ｶｳﾝﾄ金額3 "
	xSql = xSql & ",B_勤怠締集計F.交通費 + B_勤怠締集計F.応援元交通費 + B_勤怠締集計F.応援先交通費"
	xSql = xSql & ",0 AS 月給人件費 "	'←※項目数を合わせるため追加
	xSql = xSql & ",M_社員.給与区分 "
	xSql = xSql & ",M_社員.人件費警告金額_万円"	
	xSql = xSql & " FROM B_勤怠締集計F "
	xSql = xSql & " LEFT JOIN (SELECT M_社員.企業CD"
	xSql = xSql & "                 , M_社員.社員CD"
	xSql = xSql & "                 , CASE WHEN M_社員.新店舗開始日 IS NULL OR M_社員.新店舗開始日 = '9999/99/99' OR M_社員.新店舗開始日 > '" & Format(now, "yyyy/mm/dd") & "' "
	xSql = xSql & "                        THEN M_社員.店舗CD"
	xSql = xSql & "                        ELSE M_社員.新店舗CD END AS 店舗CD"
	xSql = xSql & "                 , CASE WHEN M_社員.新店舗開始日 IS NULL OR M_社員.新店舗開始日 = '9999/99/99' OR M_社員.新店舗開始日 > '" & Format(now, "yyyy/mm/dd") & "' "
	xSql = xSql & "                        THEN M_社員.部署CD"
	xSql = xSql & "                        ELSE M_社員.新部署CD END AS 部署CD"
	xSql = xSql & "	                , M_社員.管理区分"
	xSql = xSql & "	                , M_社員.管理区分2"
	xSql = xSql & "	                , M_社員.管理区分3"
	xSql = xSql & "	                , M_社員.給与区分"
	xSql = xSql & "	                , M_社員.人件費警告金額_万円"
	xSql = xSql & "            FROM M_社員"
	xSql = xSql & "            WHERE 企業CD = " & apintKigyoCd & ") AS M_社員"
	xSql = xSql & "   ON B_勤怠締集計F.企業CD = M_社員.企業CD"
	xSql = xSql & "  AND B_勤怠締集計F.社員CD = M_社員.社員CD"
	xSql = xSql & " LEFT JOIN M_部署"
	xSql = xSql & "   ON B_勤怠締集計F.企業CD = M_部署.企業CD"
	xSql = xSql & "  AND M_社員.部署CD = M_部署.部署CD"
	xSql = xSql & " LEFT JOIN M_管理区分 M_管理区分"
	xSql = xSql & "   ON B_勤怠締集計F.企業CD = M_管理区分.企業CD"
	xSql = xSql & "  AND M_社員.管理区分 = M_管理区分.管理区分CD"
	xSql = xSql & " LEFT JOIN M_管理区分 M_管理区分2"
	xSql = xSql & "   ON B_勤怠締集計F.企業CD = M_管理区分2.企業CD"
	xSql = xSql & "  AND M_社員.管理区分 = M_管理区分2.管理区分CD"
	xSql = xSql & " LEFT JOIN M_管理区分 M_管理区分3"
	xSql = xSql & "   ON B_勤怠締集計F.企業CD = M_管理区分3.企業CD"
	xSql = xSql & "  AND M_社員.管理区分 = M_管理区分3.管理区分CD"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD FROM VM_勤怠基本勤務区分設定"
	xSql = xSql & "  WHERE 区分 =7 AND 種別 = 0 AND 企業CD = " & apintKigyoCd
	xSql = xSql & "  AND 店舗CD = " & apTenpTb(T_COL_TENP_CD, inIdx) & ") 勤務区分7"
	xSql = xSql & "   ON B_勤怠締集計F.企業CD = 勤務区分7.企業CD and M_社員.店舗CD = 勤務区分7.店舗CD"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD FROM VM_勤怠基本勤務区分設定"
	xSql = xSql & "  WHERE 区分 =8 AND 種別 = 0 AND 企業CD = " & apintKigyoCd
	xSql = xSql & "  AND 店舗CD = " & apTenpTb(T_COL_TENP_CD, inIdx) & ") 勤務区分8"
	xSql = xSql & "   ON B_勤怠締集計F.企業CD = 勤務区分8.企業CD and M_社員.店舗CD = 勤務区分8.店舗CD"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD FROM VM_勤怠基本勤務区分設定"
	xSql = xSql & "  WHERE 区分 =9 AND 種別 = 0 AND 企業CD = " & apintKigyoCd
	xSql = xSql & "  AND 店舗CD = " & apTenpTb(T_COL_TENP_CD, inIdx) & ") 勤務区分9"
	xSql = xSql & "   ON B_勤怠締集計F.企業CD = 勤務区分9.企業CD and M_社員.店舗CD = 勤務区分9.店舗CD"
	
	xSql = xSql & " WHERE"
	xSql = xSql & " B_勤怠締集計F.企業CD = " & apintKigyoCd
	xSql = xSql & " AND B_勤怠締集計F.年月 = '" & apstrNengetu & "'"
	'店舗選択
	xSql = xSql & " AND M_社員.店舗CD = " & apTenpTb(T_COL_TENP_CD, inIdx)
	If CStr(apintBusyoCd) <> "0" Then
		xSql = xSql & " AND RIGHT('00000000' + CONVERT(VARCHAR,M_社員.企業CD),8) + RIGHT('0000' + CONVERT(VARCHAR,M_社員.部署CD),4) IN (" & apintBusyoCd & ") "
	End If

	' 管理区分
	If apintKanriKubunJyoken = "0" Then
		If apintKanriKubunCd <> 0 Then
			xSql = xSql & " AND (M_社員.管理区分 IN (" & apintKanriKubunCd & ") OR M_社員.管理区分2 IN (" & apintKanriKubunCd & ") OR M_社員.管理区分3 IN (" & apintKanriKubunCd & "))"
		End If
	Else
		If Request("selKanriKbn1") <> "" Then
			xSql = xSql & " AND ((M_社員.管理区分 = " & CLng(Request("selKanriKbn1")) & " OR M_社員.管理区分2 = " & CLng(Request("selKanriKbn1")) & " OR M_社員.管理区分3 =" & CLng(Request("selKanriKbn1")) & ")"
		End If
		If Request("selKanriKbn2") <> "" Then
			If Request("selKanriKbn1") = "" Then
				xSql = xSql & " AND (("
			Else
				xSql = xSql & " AND ("
			End If	
			xSql = xSql & "M_社員.管理区分 = " & CLng(Request("selKanriKbn2")) & " OR M_社員.管理区分2 = " & CLng(Request("selKanriKbn2")) & " OR M_社員.管理区分3 =" & CLng(Request("selKanriKbn2")) & ")"
		End If
		If Request("selKanriKbn3") <> "" Then
			If Request("selKanriKbn1") = "" And Request("selKanriKbn2") = "" Then
				xSql = xSql & " AND (("
			Else
				xSql = xSql & " AND ("
			End If
				xSql = xSql & " M_社員.管理区分 = " & CLng(Request("selKanriKbn3")) & " OR M_社員.管理区分2 = " & CLng(Request("selKanriKbn3")) & " OR M_社員.管理区分3 =" & CLng(Request("selKanriKbn3")) & ")"
		End If
		If apintKanriKubunCd <> "" Then
			xSql = xSql & ")"
		End If
	End If
	
	'社員区分
	If inSyainKbn = 0 Then
		xSql = xSql & " AND B_勤怠締集計F.社員区分 = 0"
	Else
		xSql = xSql & " AND B_勤怠締集計F.社員区分 > 0"
	End If
    '警告設定
	If Request("rdoKeikoku") = 0 Then   '設定有 			
        xSql = xSql & " AND   M_社員.人件費警告金額_万円 > 0 "   						
	End If		
	xSql = xSql & " AND (B_勤怠締集計F.実労働時間 > 0 OR (B_勤怠締集計F.区分0件数 + B_勤怠締集計F.区分1件数) > 0"
	xSql = xSql & "      OR B_勤怠締集計F.区分3件数 > 0 OR B_勤怠締集計F.区分5件数 > 0 OR B_勤怠締集計F.人件費累計 > 0)"

	xSql = xSql & " ORDER BY "
	xSql = xSql & " B_勤怠締集計F.社員CD,B_勤怠締集計F.適用区分"
	Call asOutputDebugModeSqlLogTxt("afoutWork2(crw.asp)", xSql)

	'SQL実行
	Select Case cfMkArraySearchData(xSql,apintWorkTbCnt,agWorkTb,false)
	Case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afoutWork2(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
		Exit Function
	Case SQL_DATA_NONE
	'該当データなし or 勤怠締されていない場合
		afoutWork2 = SQL_DATA_NONE
		Exit Function
	End Select
	
    '---初期設定
	xJitudo			= 0								'実働時間計
	xJinkenhi		= 0								'人件費
	xJinkenhiRui	= 0								'人件費累計
	xSubJinkenhiRui = 0								'人件費累計用交通費&ｶｳﾝﾄ金額
	xSyainCd		= agWorkTb(W_COL_SYAIN_CD,0)	'社員コード
	xSyainNm		= agWorkTb(W_COL_SYAIN_NM,0)	'社員名称
	xSyainKbn		= agWorkTb(W_COL_SYAIN_KBN,0)	'社員区分
	xBusyoCd		= agWorkTb(W_COL_BUSYO_CD, 0)	'部署CD
	xBusyoNm		= agWorkTb(W_COL_BUSYO_NM, 0)	'部署名称
	xKanriKubunCd	= agWorkTb(W_COL_KANRI_CD, 0)	'管理区分CD
	xKanriKubunNm	= agWorkTb(W_COL_KANRI_NM, 0)	'管理区分名称
	xInsCount		= 0								'出力ﾚｺｰﾄﾞ数
	xShukkinsu		= 0								'出勤数
	xYukyusu		= 0								'有給数
	xKekkinsu		= 0								'欠勤数
	
	xCount1Kin      = 0
	xCount2Kin      = 0
	xCount3Kin      = 0
	xCount1Kai      = 0
	xCount2Kai      = 0
	xCount3Kai      = 0
	xCountTotalKin  = 0
	xJinkenhiHyoji  = 0
	xKoutuhi        = 0
	xWarningKbn     = 0

	xOuenJinkenhiRui= 0								'人件費累計応援    '従業員単位での警告設定有無
	If CLng(agWorkTb(W_COL_KEIKOKUKBN, 0)) > 0 Then
        xWarningKbn     = 1
	End If
	
	Redim apWorkTb_S(5,W_COL_MAX - 1)				'社員用配列
	
	'**社員区分によって検索日付ﾃﾞｰﾀをｾｯﾄ**
	If inSyainKbn = 0 Then 
		xOuenDate(KIHON,DATE_FROM)	= apstrDateF
		xOuenDate(KIHON,DATE_TO)	= apstrDateT
	Else
		xOuenDate(KIHON,DATE_FROM)	= apstrDateFPA
		xOuenDate(KIHON,DATE_TO)	= apstrDateTPA
	End If
	
	For apWorkIdx = 0 To apintWorkTbCnt - 1
		
		'◆社員コードブレイク◆
		If Cstr(xSyainCd) <> Cstr(agWorkTb(W_COL_SYAIN_CD,apWorkIdx)) Then
			'人件費累計取得
			Call asGetJinkenhikei(apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,inSyainKbn,1,xJinkenhiRui)
			'ｶｳﾝﾄ取得
			Call asGetCount(apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,inSyainKbn,0,xCount1Kin,xCount2Kin,xCount3Kin,xCount1Kai,xCount2Kai,xCount3Kai,xCountTotalKin)
			
			'給与区分の取得
			If Not afGetSyain(xSyainCd) Then
				Exit Function
			End If

            '人件費累計金額での判定
            xRuikeiKingakuFg = 0          
            If (apstrRuikeiKingakuFrom2 > xJinkenhiRui) OR (apstrRuikeiKingakuTo2 < xJinkenhiRui) Then
                xRuikeiKingakuFg = 1   '対象外
            End If
			
			'給与区分に応じて人件費表示を設定(ただし、本部ﾛｸﾞｲﾝ時は必ず人件費表示する)
			If apintTenpoKbn = "0" Then
				Select Case CLng(apIntKyuyoKbn)
					Case 0
						xJinkenhiHyoji = apTenpTb(T_COL_HYOJI_GEKKYU,inIdx)
					Case 1
						xJinkenhiHyoji = apTenpTb(T_COL_HYOJI_NIKKYU,inIdx)
					Case 2
						xJinkenhiHyoji = apTenpTb(T_COL_HYOJI_JIKKYU,inIdx)
				End Select
			Else
				xJinkenhiHyoji = 1
			End If
				
			'実働時間ありor出勤・有給・欠勤日数がある
			If CLng(xJitudo) > 0 Or _
				CLng(xShukkinsu)>0 Or CLng(xYukyusu)>0 Or CLng(xKekkinsu)>0 Then
				If xRuikeiKingakuFg = 0 Then
				    '実働時間が有る場合のみワーク作成
				    If afInsWork(1,apTenpTb(T_COL_TENP_CD,inIdx),apTenpTb(T_COL_TENP_NM,inIdx), _
						    xSyainCd,xSyainNm,xSyainKbn,xJitudo,xJinkenhi,xJinkenhiRui,xBusyoCd,_
						    xBusyoNm,xKanriKubunCd,xKanriKubunNm,xCount1Kin,xCount2Kin,xCount3Kin,_
						    xCount1Kai,xCount2Kai,xCount3Kai,xCountTotalKin,xKoutuhi,xJinkenhiHyoji,xWarningKbn) = False Then
					    Exit Function
				    End If
				    If apintFormatFlg <> "0" Then
					    If Not afUpdateItem(apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,xBusyoCd,0) Then
						    Exit Function
					    End If
				    End If
				    xInsCount = Clng(xInsCount) + 1  '出力ﾚｺｰﾄﾞ数
		        End If
			End If
			
			'** 応援ﾃﾞｰﾀ作成処理 **
			'①応援表示有りのとき
			If apintOuenHyoji <> "0" Then
											
				'**B_応援Fから対象ﾃﾞｰﾀを取得する**
				If afGetOuenData(apintKigyoCd,apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,xOuenDate(KIHON,DATE_FROM),xOuenDate(KIHON,DATE_TO),inSyainKbn, _ 
				     xOuenJitudo,xOuenTan1,xOuenTan2,xOuenTan3,xOuenTan4,xOuenJinkenhi,xOuenNisu,xOuenNisu,xOuenKoutuhi) = True Then
								
					'**応援人件費累計取得**
					Call asGetJinkenhikeiOuen(apintKigyoCd,0,xSyainCd,1,xOuenJinkenhiRui,xOuenKoutuhiRui)
					If xOuenJinkenhiRui = "" Then
						Exit Function
					End If

                    '人件費累計金額での判定
                    xRuikeiKingakuFg = 0          
                    If (apstrRuikeiKingakuFrom2 > xOuenJinkenhiRui) OR (apstrRuikeiKingakuTo2 < xOuenJinkenhiRui) Then
                        xRuikeiKingakuFg = 1   '対象外
                    End If

                    If xRuikeiKingakuFg = 0 Then
					    '**応援ﾃﾞｰﾀﾜｰｸ作成及び実労働時間更新処理**
					    If afInsWorkOuen(apTenpTb(T_COL_TENP_CD,inIdx),apTenpTb(T_COL_TENP_NM,inIdx), _
						    xSyainCd,xSyainNm,xSyainKbn,xJitudo,xOuenJitudo,xOuenTan1,xOuenTan2,xOuenTan3,xOuenTan4,_
						    xOuenNisu,xOuenJinkenhi,xOuenJinkenhiRui,apTenpTb(T_COL_TENP_CD,inIdx),apTenpTb(T_COL_TENP_NM,inIdx), _ 
						    xBusyoCd,xBusyoNm,xKanriKubunCd,xKanriKubunNm,1,"B_勤怠締集計F",xJinkenhiHyoji,xWarningKbn,xOuenKoutuhi,xOuenKoutuhiRui) = False Then
						    Exit Function
					    End If
					    If apintFormatFlg <> "0" Then
						    If Not afUpdateItem(apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,xBusyoCd,1) Then
							    Exit Function
						    End If
				        End If
					    xInsCount = xInsCount + 1
				    End If
				End If
			End If

			xJitudo			= 0										'実働時間計
			xJinkenhi		= 0										'人件費
			xJinkenhiRui	= 0										'人件費累計
			xSyainCd		= agWorkTb(W_COL_SYAIN_CD,apWorkIdx)	'社員コード
			xSyainNm		= agWorkTb(W_COL_SYAIN_NM,apWorkIdx)	'社員名称
			xSyainKbn		= agWorkTb(W_COL_SYAIN_KBN,apWorkIdx)	'社員区分
			xBusyoCd		= agWorkTb(W_COL_BUSYO_CD, apWorkIdx)	'部署CD
			xBusyoNm		= agWorkTb(W_COL_BUSYO_NM, apWorkIdx)	'部署名称
			xKanriKubunCd	= agWorkTb(W_COL_KANRI_CD, apWorkIdx)	'管理区分CD
			xKanriKubunNm	= agWorkTb(W_COL_KANRI_NM, apWorkIdx)	'管理区分名称
			Redim apWorkTb_S(5,W_COL_MAX - 1)						'社員用配列
			xOuenJitudo		= 0										'実働時間計応援
			xOuenTan1		= 0										'単価1時間応援
			xOuenTan2		= 0										'単価2時間応援
			xOuenTan3		= 0										'単価3時間応援
			xOuenTan4		= 0										'単価4時間応援
			xOuenNisu		= 0										'出勤日数応援
			xOuenJinkenhi	= 0										'人件費応援
			xOuenJinkenhiRui= 0										'人件費累計応援
			xOuenKoutuhi	= 0										'交通費応援
			xOuenKoutuhiRui = 0										'交通費累計応援
			xShukkinsu		= 0										'出勤数
			xYukyusu		= 0										'有給数
			xKekkinsu		= 0										'欠勤数
            xKoutuhi        = 0
             '従業員単位での警告設定有無
	        If CLng(agWorkTb(W_COL_KEIKOKUKBN, 0)) > 0 Then
                xWarningKbn     = 1
	        End If
		End If
		
		'------------------------------[配列編集]------------------------------
		For xIdx = 0 To W_COL_MAX - 1
			apWorkTb_S(CLng(agWorkTb(W_COL_TEKIYO_KBN,apWorkIdx)),xIdx) = agWorkTb(xIdx,apWorkIdx)
		Next
		
		'------------------------------[集計処理]------------------------------
		xJitudo		= xJitudo + Ccur(agWorkTb(W_COL_JITUDO,apWorkIdx))
		
		xJinkenhi	= xJinkenhi + Ccur(agWorkTb(W_COL_JINKENHI,apWorkIdx))
		xJinkenhiRui= xJinkenhiRui + Ccur(agWorkTb(W_COL_JINKENHIKEI,apWorkIdx))
		'人件費に月給人件費(=0)を加算
		xJinkenhi	= xJinkenhi + Ccur(agWorkTb(W_COL_GEKKYUU,apWorkIdx))
		xKoutuhi	= xKoutuhi + Ccur(agWorkTb(W_COL_KOUTUUHI,apWorkIdx))
		If Cstr(apintKoutuuhiKbn) = "0" Then
		'人件費に交通費を加算
			xJinkenhi	= xJinkenhi + Ccur(agWorkTb(W_COL_KOUTUUHI,apWorkIdx))
		End If
		If Cstr(apintCountMoneyKbn) = "0" Then
		'人件費にｶｳﾝﾄ金額を加算
			xJinkenhi	= xJinkenhi + Ccur(agWorkTb(W_COL_COUNTMONEY,apWorkIdx))
		End If
		xShukkinsu	= xShukkinsu + Ccur(agWorkTb(W_COL_SYUKINSU,apWorkIdx))
		xYukyusu	= xYukyusu + Ccur(agWorkTb(W_COL_YUKYUSU,apWorkIdx))
		xKekkinsu	= xKekkinsu + Ccur(agWorkTb(W_COL_KEKKINSU,apWorkIdx))

	Next
	
	'◆終了処理◆
	'人件費累計用取得
	Call asGetJinkenhikei(apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,inSyainKbn,1,xJinkenhiRui)

    '人件費累計金額での判定
    xRuikeiKingakuFg = 0          
    If (apstrRuikeiKingakuFrom2 > xJinkenhiRui) OR (apstrRuikeiKingakuTo2 < xJinkenhiRui) Then
        xRuikeiKingakuFg = 1   '対象外
    End If

	'ｶｳﾝﾄ取得
	Call asGetCount(apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,inSyainKbn,0,xCount1Kin,xCount2Kin,xCount3Kin,xCount1Kai,xCount2Kai,xCount3Kai,xCountTotalKin)

	'給与区分の取得
	If Not afGetSyain(xSyainCd) Then
		Exit Function
	End If
	'給与区分に応じて人件費表示を設定(ただし、本部ﾛｸﾞｲﾝ時は必ず人件費表示する)
	If apintTenpoKbn = "0" Then
		Select Case CLng(apIntKyuyoKbn)
			Case 0
				xJinkenhiHyoji = apTenpTb(T_COL_HYOJI_GEKKYU,inIdx)
			Case 1
				xJinkenhiHyoji = apTenpTb(T_COL_HYOJI_NIKKYU,inIdx)
			Case 2
				xJinkenhiHyoji = apTenpTb(T_COL_HYOJI_JIKKYU,inIdx)
		End Select
	Else
		xJinkenhiHyoji = 1
	End If

	'実働時間ありor出勤・有給・欠勤日数がある
	If CLng(xJitudo) > 0 Or _
		CLng(xShukkinsu)>0 Or CLng(xYukyusu)>0 Or CLng(xKekkinsu)>0 Then
		If xRuikeiKingakuFg = 0 Then
		    '実働時間が有る場合のみワーク作成
		    If afInsWork(1,apTenpTb(T_COL_TENP_CD,inIdx),apTenpTb(T_COL_TENP_NM,inIdx), _
				    xSyainCd,xSyainNm,xSyainKbn,xJitudo,xJinkenhi,xJinkenhiRui,xBusyoCd,_
				    xBusyoNm,xKanriKubunCd,xKanriKubunNm,xCount1Kin,xCount2Kin,xCount3Kin,_
				    xCount1Kai,xCount2Kai,xCount3Kai,xCountTotalKin,xKoutuhi,xJinkenhiHyoji,xWarningKbn) = false then
			    Exit Function
		    End If
		    If apintFormatFlg <> "0" Then
			    If Not afUpdateItem(apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,xBusyoCd,0) Then
				    Exit Function
			    End If
		    End If
		    xInsCount = CLng(xInsCount) + 1  '出力ﾚｺｰﾄﾞ数
	    End If	
	End If
	
	'** 応援ﾃﾞｰﾀ作成処理 **
	'①応援表示有りのとき
	If apintOuenHyoji <> "0" Then
	
		'**B_応援Fから対象ﾃﾞｰﾀを取得する**
		If afGetOuenData(apintKigyoCd,apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,xOuenDate(KIHON,DATE_FROM),xOuenDate(KIHON,DATE_TO),inSyainKbn, _ 
		                 xOuenJitudo,xOuenTan1,xOuenTan2,xOuenTan3,xOuenTan4,xOuenJinkenhi,xOuenNisu,xOuenNisu,xOuenKoutuhi) = True Then
			
			'**応援人件費累計取得**
			Call asGetJinkenhikeiOuen(apintKigyoCd,0,xSyainCd,1,xOuenJinkenhiRui,xOuenKoutuhiRui)
			If xOuenJinkenhiRui = "" Then
				Exit Function
			End If

            '人件費累計金額での判定
            xRuikeiKingakuFg = 0          
            If (apstrRuikeiKingakuFrom2 > xOuenJinkenhiRui) OR (apstrRuikeiKingakuTo2 < xOuenJinkenhiRui) Then
                xRuikeiKingakuFg = 1   '対象外
            End If

            If xRuikeiKingakuFg = 0 Then
			    '**応援ﾃﾞｰﾀﾜｰｸ作成及び実労働時間更新処理**
			    If afInsWorkOuen(apTenpTb(T_COL_TENP_CD,inIdx),apTenpTb(T_COL_TENP_NM,inIdx), _
					    xSyainCd,xSyainNm,xSyainKbn,xJitudo,xOuenJitudo,xOuenTan1,xOuenTan2,xOuenTan3,xOuenTan4,_
					    xOuenNisu,xOuenJinkenhi,xOuenJinkenhiRui,apTenpTb(T_COL_TENP_CD,inIdx),apTenpTb(T_COL_TENP_NM,inIdx),_
					    xBusyoCd,xBusyoNm,xKanriKubunCd,xKanriKubunNm,1,"B_勤怠締集計F",xJinkenhiHyoji,xWarningKbn,xOuenKoutuhi,xOuenKoutuhiRui) = False Then
				    Exit Function
				    xInsCount = Clng(xInsCount) + 1
			    End If                
		        If apintFormatFlg <> "0" Then
				    If Not afUpdateItem(apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,xBusyoCd,1) Then
					    Exit Function
				    End If
			    End If
	        End If
		ElseIf Clng(xInsCount) =< 0 Then
			afoutWork2 = SQL_DATA_NONE
			Exit Function
		End If
	Else
	'②応援表示無しのとき
		If Clng(xInsCount) =< 0 Then
			afoutWork2 = SQL_DATA_NONE
			Exit Function
		end If
	End If

	afoutWork2 = SQL_SUCCESS
	
End Function
%>

<%
Function afInsWork(inOutKbn,inTenpCd,inTenpNm,inSyainCd,inSyainNm,inSyainKbn,_
                   inJitudo,inJinkenhi,inJinkenhiRui,inBusyoCd,inBusyoNm,inKanriCd,_
                   inKanriNm,inCount1Kin,inCount2Kin,inCount3Kin, inCount1Kai,_
                   inCount2Kai,inCount3Kai,inCountKinTotal,inKoutuuhi,inJinkenhiHyoji,inWarningKbn)
'************************************************************************
'*	関数名		: Function afInsWork
'*	機能概要	: ワーク挿入
'*	引数		: inOutKbn      :0:B_勤怠Fから出力,1:B_勤怠締集計Fから出力
'*				: inTenpCd      :店舗コード
'*				: inTenpNm      :店舗名称
'*				: inSyainCd     :社員コード
'*				: inSyainNm     :社員名称
'*				: inSyainKbn    :社員区分
'*				: inJitudo      :実労働時間
'*				: inJinkenhi    :人件費
'*				: inJinkenhiRui :人件費累計
'*				: inBusyoCd     :部署CD
'*				: inBusyoNm     :部署名称
'*				: inKanriCd     :管理区分CD
'*				: inKanriNm     :管理区分名称
'*				: inCountKin1   :ｶｳﾝﾄ1金額
'*				: inCountKin2   :ｶｳﾝﾄ2金額
'*				: inCountKin3   :ｶｳﾝﾄ3金額
'*	戻り値		: True:成功 / False:失敗
'*	備考		:
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'*				: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'*              : Rev 14.7.29  単価１～４設定時の単価ＵＰ設定が考慮されていなかった為、改修  by 山内
'*  　　　　　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'*  　　　　　　: Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'*  　　　　　　: Rev 16.1.6   SPが年跨ぎの場合のバグ修正 by 山村
'************************************************************************
Dim xSql
Dim xIdx
Dim xIdx2
Dim xCnt
Dim xKihon
Dim xTanka(3)
Dim xYm_Fr
Dim xYm_To
Dim xYmd_Fr
Dim xYmd_To
Dim xInsertOn
Dim xHizuke
Dim xFlg
Dim xSpDateFrom
Dim xSpDateTo

On Error Resume Next

	afInsWork = False

	On Error Resume Next

	xCnt = 0
	xFlg = False

	'月度／日付範囲の表示内容
	If apintHizukePhase = 0 Then
		xHizuke =  Left(apstrNengetu,4) & "年" & Mid(apstrNengetu,6,2) & "月度"
	Else
		xHizuke =  Left(apstrHizuke_Start,4) & "年" & Mid(apstrHizuke_Start,6,2) & "月" & _
					Mid(apstrHizuke_Start,9,2) & "日(" & weekdayname(weekday(apstrHizuke_Start),true) & ") ～ " & _
					Left(apstrHizuke_End,4) & "年" & Mid(apstrHizuke_End,6,2) & "月" & _
					Mid(apstrHizuke_End,9,2) & "日(" & weekdayname(weekday(apstrHizuke_End),true) & ")" 
	End If

    xSysYear = Left(Format(now, "yyyy/mm/dd"),4)

	'基本～SP3
	For xIdx = 0 To 5
		
		xInsertOn = 0
		
		'--------------------------------------------------------------------------------
		'SP設定がされているが、SP日付が出力月度に含まれない場合は、画面表示しない。
		If xIdx >= 3 Then
			
			If apTankaSet(xIdx,0) = 1 Then		'単価時間が設定されている場合
			
				If cstr(inSyainKbn) = "0" Then
				'社員
					xYm_Fr  = Mid(apstrDateF,6,5)
					xYm_To  = Mid(apstrDateT,6,5)
					xYmd_Fr = apstrDateF
					xYmd_To = apstrDateT
				Else
				'PA/A
					xYm_Fr  = Mid(apstrDateFPA,6,5)
					xYm_To  = Mid(apstrDateTPA,6,5)
					xYmd_Fr = apstrDateFPA
					xYmd_To = apstrDateTPA
				End If
				
				'月度開始日 < 月度終了日
				If xYm_Fr < xYm_To or xYmd_Fr = xYmd_To Then
					'SP開始日 > SP終了日(年跨ぎ) 
					If apTimeDate(xIdx,0) > apTimeDate(xIdx,1) Then
					    xSpDateFrom = Mid(apstrNengetu,1,4) & "/" & apTimeDate(xIdx,0)
					    xSpDateTo   = CStr(CLng(mid(apstrNengetu,1,4)) + 1) & "/" & apTimeDate(xIdx,1)					    
                        
						'月度開始日～月度終了日までにSP開始日が含まれるか
				        If apTimeDate(xIdx,0) >= xYm_Fr And apTimeDate(xIdx,0) <= xYm_To Then
							xInsertOn = 1
						End If

						'月度開始日～月度終了日までにSP終了日が含まれるか
				        If apTimeDate(xIdx,1) >= xYm_Fr And apTimeDate(xIdx,1) <= xYm_To Then
							xInsertOn = 1
						End If
						
					'SP開始日 <= SP終了日(年跨ぎでない) 
					Else
						' 月度開始日から月度終了日までの間にSP開始日かSP終了日が含まれているか
					    If Not(apTimeDate(xIdx,1) < xYm_Fr Or xYm_To < apTimeDate(xIdx,0)) Then
							xInsertOn = 1
							'実労働時間更新用フラグ
							If xFlg Then
								xFlg = True
							End If
						End If
					End If
				'月度開始日 > 月度終了日(年跨ぎ)
				Else
					'SP開始日 > SP終了日(年跨ぎ) 
					If apTimeDate(xIdx,0) > apTimeDate(xIdx,1) Then
						xInsertOn = 1
					'月度開始日 <= SP開始日 又は SP終了日 <= 月度終了日
					Else
					    If apTimeDate(xIdx,0) = apTimeDate(xIdx,1) Then
					        xSpDateFrom = Mid(apstrNengetu,1,4) & "/" & apTimeDate(xIdx,0)
					        xSpDateTo   = Mid(apstrNengetu,1,4) & "/" & apTimeDate(xIdx,1)			    
					    Else
					        xSpDateFrom = Mid(apstrNengetu,1,4) & "/" & apTimeDate(xIdx,0)
					        xSpDateTo   = CStr(CLng(mid(apstrNengetu,1,4)) + 1) & "/" & apTimeDate(xIdx,1)	
					    End If				    
						'01/01～月度終了日までにSP開始日またはSP終了日が含まれるか
				        If apTimeDate(xIdx,0) <= xYm_To Or apTimeDate(xIdx,1) <= xYm_To Then
							xInsertOn = 1
						End If

						'月度開始日～12/31までにSP開始日またはSP終了日が含まれるか
				        If apTimeDate(xIdx,0) >= xYm_Fr Or apTimeDate(xIdx,1) >= xYm_Fr Then
							xInsertOn = 1
						End If
					End If
				End If			
			End If
		Else
			xInsertOn = apTankaSet(xIdx,0) 		'単価時間設定
		End If

		
		If inOutKbn = 1 And CStr(apWorkTb_S(xIdx, W_COL_TEKIYO_KBN)) = CStr(xIdx) Then
			' B_勤怠締集計Fからの参照データでデータが存在する適用日のみ表示する
			xInsertOn = 1
		End IF		
		'--------------------------------------------------------------------------------

		If xInsertOn = 1 Then
		'単価時間が設定されている場合
			xSql = "INSERT INTO [STB_勤怠集計表_従業員]("
			xSql = xSql & "[SESSIONID], [作成日時], [サーバー名], "
			xSql = xSql & "[企業CD], "
			xSql = xSql & "[店舗CD], [店舗名称], "
			xSql = xSql & "[部署CD], [部署名称], "
			xSql = xSql & "[月度], "
			xSql = xSql & "[社員CD], [氏名], "
			xSql = xSql & "[社員区分], [社員区分名], "
			xSql = xSql & "[管理区分], [管理区分名称], "
			xSql = xSql & "[適用区分], [適用区分名], "
			xSql = xSql & "[出力行№], "
			xSql = xSql & "[実労働時間], "
			xSql = xSql & "[単価1時間], [単価2時間], [単価3時間], [単価4時間], "
			xSql = xSql & "[単価1], [単価2], [単価3], [単価4], "
			xSql = xSql & "[早出時間], [残業時間], [深夜時間], [深夜残業時間], "
			xSql = xSql & "[出勤日数], [有休日数], [欠勤日数], "
			xSql = xSql & "[ｶｳﾝﾄ1回数], [ｶｳﾝﾄ1金額], [ｶｳﾝﾄ2回数], "
			xSql = xSql & "[ｶｳﾝﾄ2金額], [ｶｳﾝﾄ3回数], [ｶｳﾝﾄ3金額], [ｶｳﾝﾄ金額合計],"
			xSql = xSql & "[交通費],[項目1名称], [項目2名称], [項目3名称], "
			xSql = xSql & "[人件費], [人件費累計], " 
			xSql = xSql & "[応援区分],[人件費表示], "
			xSql = xSql & "[人件費文言区分],[人件費累計期間], "
			xSql = xSql & "[人件費累計金額区分],[人件費累計金額FROM], "
			xSql = xSql & "[人件費累計金額TO],[警告設定区分] "
			xSql = xSql & ") VALUES ("
			xSql = xSql & "'" & apstrSessionId & "','" & apstrDateTime & "','" & apstrServerName & "',"
			xSql = xSql & apintKigyoCd & ","
			xSql = xSql & inTenpCd & ","
			xSql = xSql & "'" & inTenpNm & "',"
			xSql = xSql & inBusyoCd & ",'" & inBusyoNm & "',"
			xSql = xSql & "'" & xHizuke & "',"
			xSql = xSql & inSyainCd & ","
			xSql = xSql & "'" & inSyainNm & "',"
			'社員区分
			xSql = xSql & inSyainKbn & ","
			xSql = xSql & "'" & afgetSyaKbnNm(inSyainKbn) & "',"
			'管理区分
			xSql = xSql & inKanriCd & ",'" & inKanriNm & "',"
			'適用区分
			xSql = xSql & xIdx & ","
			xSql = xSql & "'" & afgetTekiyoNm(xIdx) & "',"
			'出力行№
			xSql = xSql & xCnt & ","
			'実働時間
			If Not xFlg Then
			    xSql = xSql & inJitudo & ","
			    xFlg = True
			Else
			    xSql = xSql & "NULL,"
			End If
			'単価時間1～4
			If apWorkTb_S(xIdx,W_COL_TAN1) = "" Then
				xSql = xSql & "NULL,NULL,NULL,NULL,"
			Else
				'--------------------------------------------
				'基本単価取得
				'--------------------------------------------
				'月度開始日と新単価開始日を比較
				If inSyainKbn = "0" And apstrDateF >= Cstr(apWorkTb_S(xIdx,W_COL_S_TANKIA_DATE)) Or _
						inSyainKbn <> "0" And apstrDateFPA >= Cstr(apWorkTb_S(xIdx,W_COL_S_TANKIA_DATE)) Then
					'新単価から計算
					xKihon    = apWorkTb_S(xIdx,W_COL_S_KIHON)
					xTanka(0) = apWorkTb_S(xIdx,W_COL_S_TANKA1)
					xTanka(1) = apWorkTb_S(xIdx,W_COL_S_TANKA2)
					xTanka(2) = apWorkTb_S(xIdx,W_COL_S_TANKA3)
					xTanka(3) = apWorkTb_S(xIdx,W_COL_S_TANKA4)
				Else
					'単価から計算
					xKihon    = apWorkTb_S(xIdx,W_COL_KIHON)
					xTanka(0) = apWorkTb_S(xIdx,W_COL_TANKA1)
					xTanka(1) = apWorkTb_S(xIdx,W_COL_TANKA2)
					xTanka(2) = apWorkTb_S(xIdx,W_COL_TANKA3)
					xTanka(3) = apWorkTb_S(xIdx,W_COL_TANKA4)
				End If
				
				If CCur(apWorkTb_S(xIdx, W_COL_TAN1)) <> "" Then
					xSql = xSql & apWorkTb_S(xIdx,W_COL_TAN1) & ","
				Else
					xSql = xSql & " null, "
				End If

				'単価時間が設定されている場合
				If (inOutKbn = 1 And apTankaSet(xIdx, 1) = 1) Or Ccur(apWorkTb_S(xIdx,W_COL_TAN2)) > 0 Or _
						(inOutKbn = 0 and apTankaSet(xIdx,1) = 1) Or Ccur(apWorkTb_S(xIdx,W_COL_TAN2)) > 0 Then
					xSql = xSql & apWorkTb_S(xIdx,W_COL_TAN2) & ","
				Else
					xSql = xSql & "NULL,"
				End If
				If (inOutKbn = 1 And apTankaSet(xIdx, 2) = 1) Or Ccur(apWorkTb_S(xIdx,W_COL_TAN3)) > 0 Or _
						(inOutKbn = 0 and apTankaSet(xIdx,2) = 1) Or Ccur(apWorkTb_S(xIdx,W_COL_TAN3)) > 0 Then
					xSql = xSql & apWorkTb_S(xIdx,W_COL_TAN3) & ","
				Else
					xSql = xSql & "NULL,"
				End If
				If (inOutKbn = 1 And apTankaSet(xIdx, 3) = 1) Or Ccur(apWorkTb_S(xIdx,W_COL_TAN4)) > 0 Or _
						(inOutKbn = 0 And apTankaSet(xIdx,3) = 1) Or Ccur(apWorkTb_S(xIdx,W_COL_TAN4)) > 0 Then
					xSql = xSql & apWorkTb_S(xIdx,W_COL_TAN4) & ","
				Else
					xSql = xSql & "NULL,"
				End If
			End If
			
			If apWorkTb_S(xIdx,W_COL_S_KIHON) = "" Then
				xSql = xSql & "NULL,NULL,NULL,NULL,"
			Else
				
				'--------------------------------------------
				'単価計算
				'--------------------------------------------
				
				'基本単価設定(B_勤怠Fを抽出時)
				If inOutKbn = 0 Then
					'Up率
					If apKihonKbn(xIdx) = "1" Then
						xKihon = Ccur(xKihon) * (1 + Ccur(apKihonUp(xIdx)))
					'Up額
					Else
						xKihon = Ccur(xKihon) + Ccur(apKihonUp(xIdx))
					End If	
								
					For xIdx2 = 0 To 3
						If xTanka(xIdx2) = "0" Then
							'Up率
							If apTimeKbn(xIdx,xIdx2) = "1"  Then
								xTanka(xIdx2) = Ccur(xKihon) * (1 + Ccur(apTimeUp(xIdx,xIdx2)))
							'Up額
							Else
								xTanka(xIdx2) = Ccur(xKihon) + Ccur(apTimeUp(xIdx,xIdx2))
							End If
						Else  
						'単価１～４の設定がある時
							'特定単価UP設定があれば
							If apTokuteiKbn(xIdx) = "1"  Then
								'Up率
								If apKihonKbn(xIdx) = "1" Then
								       xTanka(xIdx2) = Ccur(xTanka(xIdx2)) * (1 + Ccur(apKihonUp(xIdx)))
								'Up額
								Else
								       xTanka(xIdx2) = Ccur(xTanka(xIdx2)) + Ccur(apKihonUp(xIdx))
								End If
							Else
							'特定単価UP設定が無ければ

							End If
						End If
					Next
					For xIdx2 = 0 To 3
						'単価時間が設定されている場合
						If apTankaSet(xIdx,xIdx2) = 1 Then
							xSql = xSql & xTanka(xIdx2) & ","
						Else
							xSql = xSql & "NULL,"
						End If
					Next
				
				'(B_勤怠締集計Fを抽出時)
				Else
					For xIdx2 = 0 To 3
						'単価時間が設定されている場合
						If Ccur(xTanka(xIdx2)) > 0 Then
							xSql = xSql & xTanka(xIdx2) & ","
						Else
							xSql = xSql & "NULL,"
						End If
					Next
				End If

			End If
			'早出時間～欠勤日数
			If apWorkTb_S(xIdx,W_COL_HAYADE) = "" Then
				xSql = xSql & "NULL,NULL,NULL,NULL,NULL,NULL,NULL,"
			Else
				xSql = xSql & apWorkTb_S(xIdx,W_COL_HAYADE) & ","
				xSql = xSql & apWorkTb_S(xIdx,W_COL_ZANGYO) & ","
				xSql = xSql & apWorkTb_S(xIdx,W_COL_SINYA) & ","
				xSql = xSql & apWorkTb_S(xIdx,W_COL_SINZAN) & ","
				xSql = xSql & apWorkTb_S(xIdx,W_COL_SYUKINSU) & ","
				xSql = xSql & apWorkTb_S(xIdx,W_COL_YUKYUSU) & ","
				xSql = xSql & apWorkTb_S(xIdx,W_COL_KEKKINSU) & ","				
			End If
			If xIdx = 0 Then
				'ｶｳﾝﾄ1～3回数、金額
				xSql = xSql & inCount1Kai & ","
				xSql = xSql & inCount1Kin & ","
				xSql = xSql & inCount2Kai & ","
				xSql = xSql & inCount2Kin & ","
				xSql = xSql & inCount3Kai & ","
				xSql = xSql & inCount3Kin & ","
				'ｶｳﾝﾄ金額合計
				xSql = xSql & inCountKinTotal & ","
			Else
				xSql = xSql & "NULL,NULL,NULL,NULL,NULL,NULL,NULL,"
			End If
			'交通費
			If xIdx <> 0 Then
				xSql = xSql & "NULL ,"
			Else
				xSql = xSql & inKoutuuhi & ","
			End If
			'項目1～3名称
			If apStrSelSetItemName1 = "" Then
				xSql = xSql & "NULL,"
			Else
				xSql = xSql & "'" & apStrSelSetItemName1 & "',"
			End If
			If apStrSelSetItemName2 = "" Then
				xSql = xSql & "NULL,"
			Else
				xSql = xSql & "'" & apStrSelSetItemName2 & "',"
			End If
			If apStrSelSetItemName1 = "" Then
				xSql = xSql & "NULL,"
			Else
				xSql = xSql & "'" & apStrSelSetItemName3 & "',"
			End If
			'人件費
			xSql = xSql & inJinkenhi & ","
			'人件費累計
			xSql = xSql & inJinkenhiRui & ", "
			'応援区分
			xSql = xSql & "0, "
			'人件費表示
			xSql = xSql & inJinkenhiHyoji
			xSql = xSql & " ,"
			'人件費文言区分
			xSql = xSql & apintJinkenhiMsgKbn & ",'"
			'人件費累計期間
			xSql = xSql & apstrJinkenhiTermMsg & "', "	
			'人件費累計金額区分
			xSql = xSql & apintRuikeiKingakuKubun & ","	
			'人件費累計金額FROM
			xSql = xSql & apstrRuikeiKingakuFrom & ","				
			'人件費累計金額TO
			xSql = xSql & apstrRuikeiKingakuTo & ","				
			'警告設定区分
			xSql = xSql & inWarningKbn 							
			xSql = xSql & " ) "	

			objConn.execute xSql,xCnt
	
			'エラー
			If err<>0 Then
				Call csOutputLogTxt(err.number, "afInsWork(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
				Exit Function
			End If	

		End If
		
	Next
	
	afInsWork = True
	
End Function


Function afoutWork3(inIdx,inSyainKbn,inSimeYm)
'************************************************************************
'*	関数名		: Function afoutWork3
'*	機能概要	: ワーク作成
'*	引数		: inIdx:添字
'*				: inSyainKbn:社員区分
'*				: inSimeYm:勤怠締済月度
'*	戻り値		: SQL_NG        :ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*				: SQL_DATA_NONE :ﾃﾞｰﾀ無し
'*				: SQL_SUCCESS   :成功
'*	備考		:
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'*  　　　　　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*				: Rev 15.12.16 応援人件費と応援交通費を分けて使用  by tamura
'*	            : Rev 17.3.21  No.17_005 勤怠集計表と勤怠一覧表の人件費差異(s-684)対応 by 力久
'************************************************************************
Dim xSql
Dim xIdx
Dim xIdx2
'編集用
Dim xSyainCd			'社員コード
Dim xSyainNm			'社員名称
Dim xSyainKbn			'社員区分
Dim xJitudo				'実働時間計
Dim xJinkenhi			'人件費
Dim xJinkenhiRui		'人件費累計
Dim xSubJinkenhi		'人件費(B_勤怠ｻﾌﾞF)
Dim xSubKoutuuhi		'交通費(B_勤怠ｻﾌﾞF)
Dim xSubCountMoney		'ｶｳﾝﾄ金額1～3(B_勤怠ｻﾌﾞF)
Dim xSubDateF			'B_勤怠ｻﾌﾞF抽出用年月日(From)
Dim xSubDateT			'B_勤怠ｻﾌﾞF抽出用年月日(To)
Dim xBusyoCd			'部署CD
Dim xBusyoNm			'部署名称
Dim xKanriKubunCd		'管理区分CD
Dim xKanriKubunNm		'管理区分名称
Dim xDateFr				'特殊日付Fr
Dim xDateTo				'特殊日付To
Dim xShukkinsu			'出勤数
Dim xYukyusu			'有給数
Dim xKekkinsu			'欠勤数
Dim xOuenJitudo			'B_応援F.実労働時間
Dim xOuenTan1			'B_応援F.単価1時間
Dim xOuenTan2			'B_応援F.単価2時間
Dim xOuenTan3			'B_応援F.単価3時間
Dim xOuenTan4			'B_応援F.単価4時間
Dim xOuenJinkenhi		'B_応援F.人件費
Dim xOuenJinkenhiRui	'応援Fの人件費累計
Dim xOuenKotuhiRui		'応援Fの交通費累計
Dim xOuenNisu			'応援回数
Dim xInsCount			'出力回数
Dim xTekiyouKbn			'適用区分
Dim xGekkyuKubun		'月給者区分
Redim xOuenDate(3,1)	'日付ﾃﾞｰﾀ格納配列

Dim xCount1Kin
Dim xCount2Kin
Dim xCount3Kin
Dim xCount1Kai
Dim xCount2Kai
Dim xCount3Kai
Dim xCountTotalKin
Dim xJinkenhiHyoji
Dim xOuenKotuhi
Dim xKinmuKubunCount
Dim xRuikeiKingakuFg
Dim xWarningKbn

On Error Resume Next

	afoutWork3 = SQL_NG

	'--------------------------------------------------------------------
	'②WB_勤怠集計表_従業員別に店舗データがない場合(勤怠未締)、
	'  B_勤怠Fから対象データを抽出、ワークに出力
	'--------------------------------------------------------------------
	xSql = ""

	'0:基本～日祝日、1:SP1、2:SP2、3:SP3
	For xIdx = 0 To 3
		
		'0:基本～日祝日、SP設定がある時に抽出
		If xIdx = 0 Or (xIdx > 0 And apTankaSet(2 + xIdx,0) = 1) Then

			'SQL文用(適用区分 土曜/日・祝日設定)の設定
			xTekiyouKbn = ""
			'日・祝日設定がある場合
			If apTankaSet(2,0) = 1 Then
				xTekiyouKbn = xTekiyouKbn & " CASE WHEN M_祝祭日.年月日 IS NOT NULL THEN 2 ELSE"
				xTekiyouKbn = xTekiyouKbn & " CASE WHEN DATEPART(WEEKDAY, B_勤怠F.年月日) = 1 THEN 2 ELSE "
			Else
				xTekiyouKbn = xTekiyouKbn & " CASE WHEN M_祝祭日.年月日 IS NOT NULL THEN 0 ELSE"
				xTekiyouKbn = xTekiyouKbn & " CASE WHEN DATEPART(WEEKDAY, B_勤怠F.年月日) = 1 THEN 0 ELSE "
			End If
			'土曜設定がある場合
			If apTankaSet(1,0) = 1 Then
				xTekiyouKbn = xTekiyouKbn & " CASE WHEN DATEPART(WEEKDAY, B_勤怠F.年月日) = 7 THEN 1 ELSE"
			Else
				xTekiyouKbn = xTekiyouKbn & " CASE WHEN DATEPART(WEEKDAY, B_勤怠F.年月日) = 7 THEN 0 ELSE"
			End If
			xTekiyouKbn = xTekiyouKbn & " 0 END END END "

			'SQL文
			If xIdx > 0 Then
				xSql = xSql & " UNION "
			End If
			xSql = xSql & "SELECT"
			xSql = xSql & " B_勤怠F.社員CD"
			xSql = xSql & ",M_社員.氏名"
			xSql = xSql & ",M_社員.社員区分"
			'(適用区分)
			If xIdx = 0 Then
				xSql = xSql & "," & xTekiyouKbn
			Else
				xSql = xSql & "," & xIdx + 2
			End If
			xSql = xSql & " AS 適用区分"
			xSql = xSql & ",SUM(ISNULL(B_勤怠F.実労働時間,0)) AS 実労働時間"
			xSql = xSql & ",SUM(ISNULL(B_勤怠F.単価1時間,0)) AS 単価1時間"
			xSql = xSql & ",SUM(ISNULL(B_勤怠F.単価2時間,0)) AS 単価2時間"
			xSql = xSql & ",SUM(ISNULL(B_勤怠F.単価3時間,0)) AS 単価3時間"
			xSql = xSql & ",SUM(ISNULL(B_勤怠F.単価4時間,0)) AS 単価4時間"
			xSql = xSql & ",SUM(ISNULL(B_勤怠F.早出時間,0)) AS 早出時間"
			xSql = xSql & ",SUM(ISNULL(B_勤怠F.残業時間,0)) AS 残業時間"
			xSql = xSql & ",SUM(ISNULL(B_勤怠F.深夜時間,0)) AS 深夜時間"
			xSql = xSql & ",SUM(ISNULL(B_勤怠F.深夜残業時間,0)) AS 深夜残業時間"
			xSql = xSql & ",COUNT(出勤日数F.勤務区分) AS 出勤"
			xSql = xSql & ",COUNT(有休日数F.勤務区分) AS 有休"
			xSql = xSql & ",COUNT(欠勤日数F.勤務区分) AS 欠勤"
			xSql = xSql & ",SUM(ISNULL(B_勤怠F.人件費,0)) AS 人件費"
			xSql = xSql & ",0 AS 人件費累計"
			xSql = xSql & ",M_社員.基本単価"
			xSql = xSql & ",M_社員.単価1,M_社員.単価2"
			xSql = xSql & ",M_社員.単価3,M_社員.単価4"
			xSql = xSql & ",M_社員.新単価開始日"
			xSql = xSql & ",M_社員.新基本単価"
			xSql = xSql & ",M_社員.新単価1,M_社員.新単価2"
			xSql = xSql & ",M_社員.新単価3,M_社員.新単価4 "
			If CLng(apintHyoujiSyozoku) = 0 Then
				' 「現所属」が選択されてい場合
				xSql = xSql & ",IsNull(M_社員.部署CD, 0) AS 部署CD"
				xSql = xSql & ",IsNull(M_部署.部署名称, '') AS 部署名称"
			Else
				' 「実績入力」が選択されている場合
				xSql = xSql & ",IsNull(B_勤怠F.部署CD, 0) AS 部署CD"
				xSql = xSql & ",IsNull(M_部署.部署名称, '') AS 部署名称"
			End If
			xSql = xSql & ",IsNull(M_社員.管理区分, 0) AS 管理区分CD"
			xSql = xSql & ",IsNull(M_管理区分.管理区分名称, '') AS 管理区分名称"
			xSql = xSql & ",0 AS ｶｳﾝﾄ金額 "
			xSql = xSql & ",0 AS 交通費 "
			xSql = xSql & ",0 AS 月給人件費 "
			xSql = xSql & ",CASE WHEN WK_社員M.給与区分 = 0 THEN 1 ELSE 0 END AS 月給者ﾌﾗｸﾞ "
			xSql = xSql & ",M_社員.人件費警告金額_万円 "
			xSql = xSql & "FROM B_勤怠F "
			xSql = xSql & " LEFT JOIN M_祝祭日"
			xSql = xSql & "   ON M_祝祭日.年月日 = B_勤怠F.年月日"
			If CLng(apintHyoujiSyozoku) = 0 Then
				' 「現所属」が選択されてい場合
				xSql = xSql & " LEFT JOIN (SELECT 企業CD, 社員CD, 氏名, 社員区分, 基本単価, 単価1, 単価2 "
				xSql = xSql & "                 , 単価3, 単価4, 新単価開始日, 新基本単価, 新単価1, 新単価2, 新単価3, 新単価4, 管理区分, 管理区分2, 管理区分3 ,人件費警告金額_万円"
				xSql = xSql & "                 , CASE WHEN 新店舗開始日 IS NULL OR 新店舗開始日 = '9999/99/99' OR 新店舗開始日 > '" & Format(now, "yyyy/mm/dd") & "' "
				xSql = xSql & "                        THEN 部署CD ELSE 新部署CD END AS 部署CD"
				xSql = xSql & "                 , CASE WHEN 新店舗開始日 IS NULL OR 新店舗開始日 = '9999/99/99' OR 新店舗開始日 > '" & Format(now, "yyyy/mm/dd") & "' "
				xSql = xSql & "                        THEN 店舗CD ELSE 新店舗CD END AS 店舗CD "
				xSql = xSql & "            FROM M_社員) AS M_社員"
			Else
				' 「実績入力」が選択されている場合
				xSql = xSql & " LEFT JOIN M_社員"
			End If
			xSql = xSql & "   ON B_勤怠F.企業CD = M_社員.企業CD"
			xSql = xSql & "  AND B_勤怠F.社員CD = M_社員.社員CD"
			xSql = xSql & " LEFT JOIN M_社員 WK_社員M "
			xSql = xSql & "   ON B_勤怠F.企業CD = WK_社員M.企業CD"
			xSql = xSql & "  AND B_勤怠F.社員CD = WK_社員M.社員CD"
			xSql = xSql & " LEFT JOIN (SELECT DISTINCT B_勤怠F.企業CD,B_勤怠F.店舗CD,B_勤怠F.社員CD,B_勤怠F.年月日,勤務区分 FROM B_勤怠F"
			xSql = xSql & "              LEFT JOIN VM_勤怠基本勤務区分設定 勤務区分 ON B_勤怠F.企業CD = 勤務区分.企業CD AND B_勤怠F.店舗CD = 勤務区分.店舗CD AND 勤務区分.区分 = B_勤怠F.勤務区分"
			xSql = xSql & "            WHERE 勤務区分.種別 = 0"
			xSql = xSql & " ) AS 出勤日数F"
			xSql = xSql & "   ON 出勤日数F.企業CD = B_勤怠F.企業CD"
			xSql = xSql & "  AND 出勤日数F.社員CD = B_勤怠F.社員CD"
			xSql = xSql & "  AND 出勤日数F.年月日 = B_勤怠F.年月日"
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,社員CD,年月日,勤務区分"
			xSql = xSql & "            FROM B_勤怠F"
			xSql = xSql & "            WHERE 勤務区分 = 3 ) AS 有休日数F"
			xSql = xSql & "   ON 有休日数F.企業CD = B_勤怠F.企業CD"
			xSql = xSql & "  AND 有休日数F.社員CD = B_勤怠F.社員CD"
			xSql = xSql & "  AND 有休日数F.年月日 = B_勤怠F.年月日"
			xSql = xSql & " LEFT JOIN (SELECT 企業CD,社員CD,年月日,勤務区分"
			xSql = xSql & "            FROM B_勤怠F"
			xSql = xSql & "            WHERE 勤務区分 = 5 ) AS 欠勤日数F"
			xSql = xSql & "   ON 欠勤日数F.企業CD = B_勤怠F.企業CD"
			xSql = xSql & "  AND 欠勤日数F.社員CD = B_勤怠F.社員CD"
			xSql = xSql & "  AND 欠勤日数F.年月日 = B_勤怠F.年月日"
			xSql = xSql & " LEFT JOIN (SELECT * FROM M_部署"
			xSql = xSql & "            WHERE 企業CD = " & apintKigyoCd & ") AS M_部署"
			If CLng(apintHyoujiSyozoku) = 0 Then
				' 「現所属」が選択されてい場合
				xSql = xSql & "   ON B_勤怠F.企業CD = M_部署.企業CD"
				xSql = xSql & "  AND M_社員.部署CD = M_部署.部署CD "
			Else
				' 「実績入力」が選択されている場合
				xSql = xSql & "   ON B_勤怠F.企業CD = M_部署.企業CD"
				xSql = xSql & "  AND B_勤怠F.部署CD = M_部署.部署CD"
			End If
			xSql = xSql & " LEFT JOIN (SELECT * FROM M_管理区分"
			xSql = xSql & "            WHERE 企業CD = " & apintKigyoCd & ") AS M_管理区分"
			xSql = xSql & "   ON B_勤怠F.企業CD = M_管理区分.企業CD"
			xSql = xSql & "  AND M_社員.管理区分 = M_管理区分.管理区分CD"
			xSql = xSql & " WHERE"
			xSql = xSql & " B_勤怠F.企業CD = " & apintKigyoCd
			If CLng(apintHyoujiSyozoku) = 0 Then
				' 現所属の場合
				xSql = xSql & " AND M_社員.店舗CD = " & apTenpTb(T_COL_TENP_CD, inIdx)
			Else
				' 入力実績の場合
				xSql = xSql & " AND B_勤怠F.店舗CD = " & apTenpTb(T_COL_TENP_CD,inIdx)
			End If
			'社員区分
			If inSyainKbn = 0 Then
				xSql = xSql & " AND M_社員.社員区分 = 0" 
			Else
				xSql = xSql & " AND M_社員.社員区分 > 0"
			End If
			'勤務区分
			xSql = xSql & " AND ( B_勤怠F.勤務区分 <> 2 OR WK_社員M.給与区分 = 0 ) "
			' 部署
			If CStr(Trim(apintBusyoCd)) <> "0" Then
				If CLng(apintHyoujiSyozoku) = 0 Then
					' 現所属の場合
					xSql = xSql & " AND RIGHT('00000000' + CONVERT(VARCHAR,M_社員.企業CD),8) + RIGHT('0000' + CONVERT(VARCHAR,M_社員.部署CD),4) IN (" & apintBusyoCd & ") "
				Else
					' 入力実績の場合
					xSql = xSql & " AND RIGHT('00000000' + CONVERT(VARCHAR,B_勤怠F.企業CD),8) + RIGHT('0000' + CONVERT(VARCHAR,B_勤怠F.部署CD),4) IN (" & apintBusyoCd & ") "
				End If
			End If
			' 管理区分
			If apintKanriKubunJyoken = "0" Then
				If apintKanriKubunCd <> 0 Then
					xSql = xSql & " AND (M_社員.管理区分 IN (" & apintKanriKubunCd & ") OR M_社員.管理区分2 IN (" & apintKanriKubunCd & ") OR M_社員.管理区分3 IN (" & apintKanriKubunCd & "))"
				End If
			Else
				If Request("selKanriKbn1") <> "" Then
					xSql = xSql & " AND ((M_社員.管理区分 = " & CLng(Request("selKanriKbn1")) & " OR M_社員.管理区分2 = " & CLng(Request("selKanriKbn1")) & " OR M_社員.管理区分3 =" & CLng(Request("selKanriKbn1")) & ")"
				End If
				If Request("selKanriKbn2") <> "" Then
					If Request("selKanriKbn1") = "" Then
						xSql = xSql & " AND (("
					Else
						xSql = xSql & " AND ("
					End If	
					xSql = xSql & "M_社員.管理区分 = " & CLng(Request("selKanriKbn2")) & " OR M_社員.管理区分2 = " & CLng(Request("selKanriKbn2")) & " OR M_社員.管理区分3 =" & CLng(Request("selKanriKbn2")) & ")"
				End If
				If Request("selKanriKbn3") <> "" Then
					If Request("selKanriKbn1") = "" And Request("selKanriKbn2") = "" Then
						xSql = xSql & " AND (("
					Else
						xSql = xSql & " AND ("
					End If
						xSql = xSql & " M_社員.管理区分 = " & CLng(Request("selKanriKbn3")) & " OR M_社員.管理区分2 = " & CLng(Request("selKanriKbn3")) & " OR M_社員.管理区分3 =" & CLng(Request("selKanriKbn3")) & ")"
				End If
				If apintKanriKubunCd <> "" Then
					xSql = xSql & ")"
				End If
			End If

            '警告設定
	        If apIntKeikoku = 0 	Then		
                xSql = xSql & " AND   M_社員.人件費警告金額_万円 > 0 "
	        End If													
			'対象月度の日付範囲
			If inSyainKbn = 0 Then
			'社員
				xSql = xSql & " AND B_勤怠F.年月日 BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
				xOuenDate(KIHON,DATE_FROM) = apstrDateF
				xOuenDate(KIHON,DATE_TO)   = apstrDateT
				If xIdx = 0 Then
					'SP1～3範囲を除く
					For xIdx2 = 1 To 3
						If apTankaSet(2 + xIdx2,0) = 1 Then
							'月度範囲が年跨ぎでない場合
							If Mid(apstrDateF,1,4) = Mid(apstrDateT,1,4) Then
								'特殊日付が年跨ぎの場合
								If apTimeDate(2 + xIdx2,0) > apTimeDate(2 + xIdx2,1) Then
									xDateFr = Mid(apstrNengetu,1,4) & "/" & apTimeDate(2 + xIdx2,0)
									xDateTo = CStr(CLng(mid(apstrNengetu,1,4)) + 1) & "/" & apTimeDate(2 + xIdx2,1)
								Else
									xDateFr = Mid(apstrNengetu,1,4) & "/" & apTimeDate(2 + xIdx2,0)
									xDateTo = Mid(apstrNengetu,1,4) & "/" & apTimeDate(2 + xIdx2,1)
								End If
							'月度範囲が年跨ぎの場合
							Else
								'特殊日付が年跨ぎの場合
								If apTimeDate(2 + xIdx2,0) > apTimeDate(2 + xIdx2,1) Then
									xDateFr = Mid(apstrDateF,1,4) & "/" & apTimeDate(2 + xIdx2,0)
									xDateTo = Mid(apstrDateT,1,4) & "/" & apTimeDate(2 + xIdx2,1)
								'特殊日付が年跨ぎでない場合
								Else
									'月度開始日(年を含まない) <= 特殊日付Fr
									If mid(apstrDateF,6,5) <= apTimeDate(2 + xIdx2,0) Then
										xDateFr = Mid(apstrDateF,1,4) & "/" & apTimeDate(2 + xIdx2,0)
										xDateTo = Mid(apstrDateF,1,4) & "/" & apTimeDate(2 + xIdx2,1)
									Else
										xDateFr = Mid(apstrDateT,1,4) & "/" & apTimeDate(2 + xIdx2,0)
										xDateTo = Mid(apstrDateT,1,4) & "/" & apTimeDate(2 + xIdx2,1)
									End If
								End If
							End If
							xSql = xSql & " AND NOT (B_勤怠F.年月日 BETWEEN '" & xDateFr & "' AND '" & xDateTo & "'"
							xSql = xSql & " OR B_勤怠F.年月日 BETWEEN '" & dateadd("yyyy",-1,xDateFr) & "' AND '" & dateadd("yyyy",-1,xDateTo) & "')"
						End If
					Next
				ElseIf apTankaSet(2 + xIdx,0) = 1 Then
					'SP範囲
					
					'月度範囲が年跨ぎでない場合
					If Mid(apstrDateF,1,4) = Mid(apstrDateT,1,4) Then
						'特殊日付が年跨ぎの場合
						If apTimeDate(2 + xIdx,0) > apTimeDate(2 + xIdx,1) Then
							xDateFr = Mid(apstrNengetu,1,4) & "/" & apTimeDate(2 + xIdx,0)
							xDateTo = CStr(CLng(mid(apstrNengetu,1,4)) + 1) & "/" & apTimeDate(2 + xIdx,1)
						Else
							xDateFr = Mid(apstrNengetu,1,4) & "/" & apTimeDate(2 + xIdx,0)
							xDateTo = Mid(apstrNengetu,1,4) & "/" & apTimeDate(2 + xIdx,1)
						End If
					'月度範囲が年跨ぎの場合
					Else
						'特殊日付が年跨ぎの場合
						If apTimeDate(2 + xIdx,0) > apTimeDate(2 + xIdx,1) Then
							xDateFr = Mid(apstrDateF,1,4) & "/" & apTimeDate(2 + xIdx,0)
							xDateTo = Mid(apstrDateT,1,4) & "/" & apTimeDate(2 + xIdx,1)
						'特殊日付が年跨ぎでない場合
						Else
							'月度開始日(年を含まない) <= 特殊日付Fr
							If mid(apstrDateF,6,5) <= apTimeDate(2 + xIdx,0) Then
								xDateFr = Mid(apstrDateF,1,4) & "/" & apTimeDate(2 + xIdx,0)
								xDateTo = Mid(apstrDateF,1,4) & "/" & apTimeDate(2 + xIdx,1)
							Else
								xDateFr = Mid(apstrDateT,1,4) & "/" & apTimeDate(2 + xIdx,0)
								xDateTo = Mid(apstrDateT,1,4) & "/" & apTimeDate(2 + xIdx,1)
							End If
						End If
					End If
					xSql = xSql & " AND (B_勤怠F.年月日 BETWEEN '" & xDateFr & "' AND '" & xDateTo & "'"
					xSql = xSql & " OR B_勤怠F.年月日 BETWEEN '" & dateadd("yyyy",-1,xDateFr) & "' AND '" & dateadd("yyyy",-1,xDateTo) & "')"
					xOuenDate(xIdx,DATE_FROM) = xDateFr
					xOuenDate(xIdx,DATE_TO)   = xDateTo
				End If
			Else
			'PA/A
				xSql = xSql & " AND B_勤怠F.年月日 BETWEEN '" & apstrDateFPA & "' AND '" & apstrDateTPA & "'"
				xOuenDate(KIHON,DATE_FROM) = apstrDateFPA
				xOuenDate(KIHON,DATE_TO)   = apstrDateTPA
				If xIdx = 0 Then
					'SP1～3範囲を除く
					For xIdx2 = 1 To 3
						If apTankaSet(2 + xIdx2,0) = 1 Then
							'月度範囲が年跨ぎでない場合
							If Mid(apstrDateFPA,1,4) = Mid(apstrDateTPA,1,4) Then
								'特殊日付が年跨ぎの場合
								If apTimeDate(2 + xIdx2,0) > apTimeDate(2 + xIdx2,1) Then
									xDateFr = Mid(apstrNengetu,1,4) & "/" & apTimeDate(2 + xIdx2,0)
									xDateTo = CStr(CLng(mid(apstrNengetu,1,4)) + 1) & "/" & apTimeDate(2 + xIdx2,1)
								Else
									xDateFr = Mid(apstrNengetu,1,4) & "/" & apTimeDate(2 + xIdx2,0)
									xDateTo = Mid(apstrNengetu,1,4) & "/" & apTimeDate(2 + xIdx2,1)
								End If
							'月度範囲が年跨ぎの場合
							Else
								'特殊日付が年跨ぎの場合
								If apTimeDate(2 + xIdx2,0) > apTimeDate(2 + xIdx2,1) Then
									xDateFr = Mid(apstrDateFPA,1,4) & "/" & apTimeDate(2 + xIdx2,0)
									xDateTo = Mid(apstrDateTPA,1,4) & "/" & apTimeDate(2 + xIdx2,1)
								'特殊日付が年跨ぎでない場合
								Else
									'月度開始日(年を含まない) <= 特殊日付Fr
									If mid(apstrDateFPA,6,5) <= apTimeDate(2 + xIdx2,0) Then
										xDateFr = Mid(apstrDateFPA,1,4) & "/" & apTimeDate(2 + xIdx2,0)
										xDateTo = Mid(apstrDateFPA,1,4) & "/" & apTimeDate(2 + xIdx2,1)
									Else
										xDateFr = Mid(apstrDateTPA,1,4) & "/" & apTimeDate(2 + xIdx2,0)
										xDateTo = Mid(apstrDateTPA,1,4) & "/" & apTimeDate(2 + xIdx2,1)
									End If
								End If
							End If
							xSql = xSql & " AND NOT (B_勤怠F.年月日 BETWEEN '" & xDateFr & "' AND '" & xDateTo & "'"
							xSql = xSql & " or B_勤怠F.年月日 BETWEEN '" & dateadd("yyyy",-1,xDateFr) & "' AND '" & dateadd("yyyy",-1,xDateTo) & "')"
						End If
					Next
				ElseIf apTankaSet(2 + xIdx,0) = 1 Then
					'SP範囲
					
					'月度範囲が年跨ぎでない場合
					If Mid(apstrDateFPA,1,4) = Mid(apstrDateTPA,1,4) Then
						'特殊日付が年跨ぎの場合
						If apTimeDate(2 + xIdx,0) > apTimeDate(2 + xIdx,1) Then
							xDateFr = Mid(apstrNengetu,1,4) & "/" & apTimeDate(2 + xIdx,0)
							xDateTo = CStr(CLng(mid(apstrNengetu,1,4)) + 1) & "/" & apTimeDate(2 + xIdx,1)
						Else
							xDateFr = Mid(apstrNengetu,1,4) & "/" & apTimeDate(2 + xIdx,0)
							xDateTo = Mid(apstrNengetu,1,4) & "/" & apTimeDate(2 + xIdx,1)
						End If
					'月度範囲が年跨ぎの場合
					Else
						'特殊日付が年跨ぎの場合
						If apTimeDate(2 + xIdx,0) > apTimeDate(2 + xIdx,1) Then
							xDateFr = Mid(apstrDateFPA,1,4) & "/" & apTimeDate(2 + xIdx,0)
							xDateTo = Mid(apstrDateTPA,1,4) & "/" & apTimeDate(2 + xIdx,1)
						'特殊日付が年跨ぎでない場合
						Else
							'月度開始日(年を含まない) <= 特殊日付Fr
							If Mid(apstrDateFPA,6,5) <= apTimeDate(2 + xIdx,0) Then
								xDateFr = Mid(apstrDateFPA,1,4) & "/" & apTimeDate(2 + xIdx,0)
								xDateTo = Mid(apstrDateFPA,1,4) & "/" & apTimeDate(2 + xIdx,1)
							Else
								xDateFr = Mid(apstrDateTPA,1,4) & "/" & apTimeDate(2 + xIdx,0)
								xDateTo = Mid(apstrDateTPA,1,4) & "/" & apTimeDate(2 + xIdx,1)
							End If
						End If
					End If
					xSql = xSql & " AND (B_勤怠F.年月日 BETWEEN '" & xDateFr & "' AND '" & xDateTo & "'"
					xSql = xSql & " OR B_勤怠F.年月日 BETWEEN '" & dateadd("yyyy",-1,xDateFr) & "' AND '" & dateadd("yyyy",-1,xDateTo) & "')"
					xOuenDate(xIdx,DATE_FROM) = xDateFr
					xOuenDate(xIdx,DATE_TO)   = xDateTo
				End If				
			End If

			xSql = xSql & " GROUP BY "
			xSql = xSql & " B_勤怠F.社員CD"
			xSql = xSql & ",M_社員.氏名"
			xSql = xSql & ",M_社員.社員区分"
			xSql = xSql & ",B_勤怠F.企業CD"
			'(適用区分)
			If xIdx = 0 Then
				xSql = xSql & "," & xTekiyouKbn
			End If
			If CLng(apintHyoujiSyozoku) = 0 Then
				' 現所属の場合
				xSql = xSql & ", M_社員.店舗CD "
			Else
				' 入力実績の場合
				xSql = xSql & ",B_勤怠F.店舗CD "
			End If
			xSql = xSql & ",M_社員.基本単価"
			xSql = xSql & ",M_社員.単価1,M_社員.単価2,M_社員.単価3,M_社員.単価4"
			xSql = xSql & ",M_社員.新単価開始日"
			xSql = xSql & ",M_社員.新基本単価"
			xSql = xSql & ",M_社員.新単価1,M_社員.新単価2,M_社員.新単価3,M_社員.新単価4"
			If CLng(apintHyoujiSyozoku) = 0 Then
				' 「現所属」が選択されてい場合
				xSql = xSql & ", M_社員.部署CD, M_部署.部署名称, M_社員.管理区分, M_管理区分.管理区分名称 "
			Else
				' 「実績入力」が選択されている場合
				xSql = xSql & ", B_勤怠F.部署CD, M_部署.部署名称, M_社員.管理区分, M_管理区分.管理区分名称 "
			End If
			xSql = xSql & ",WK_社員M.給与区分"
		    xSql = xSql & ",M_社員.人件費警告金額_万円"
		End If
		
	Next	
	xSql = xSql & " ORDER BY"
	xSql = xSql & " B_勤怠F.社員CD,部署CD,適用区分"
	Call asOutputDebugModeSqlLogTxt("afoutWork3(crw.asp)", xSql)	
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql,apintWorkTbCnt,agWorkTb,false)
	Case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afoutWork3(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
		Exit Function
	Case SQL_DATA_NONE
	'該当データなし or 勤怠締されていない場合
		afoutWork3 = SQL_DATA_NONE
		Exit Function
	End Select
	
    '---初期設定
	xJitudo			= 0								'実働時間計
	xJinkenhi		= 0								'人件費
	xJinkenhiRui	= 0								'人件費累計
	xSubJinkenhi	= 0								'人件費(B_勤怠ｻﾌﾞF)
	xSubKoutuuhi	= 0								'交通費(B_勤怠ｻﾌﾞF)
	xSubCountMoney	= 0								'ｶｳﾝﾄ金額1～3(B_勤怠ｻﾌﾞF)
	xSyainCd		= agWorkTb(W_COL_SYAIN_CD,0)	'社員コード
	xSyainNm		= agWorkTb(W_COL_SYAIN_NM,0)	'社員名称
	xSyainKbn		= agWorkTb(W_COL_SYAIN_KBN,0)	'社員区分
	xBusyoCd		= agWorkTb(W_COL_BUSYO_CD,0)	'部署CD
	xBusyoNm		= agWorkTb(W_COL_BUSYO_NM,0)	'部署名称
	xKanriKubunCd	= agWorkTb(W_COL_KANRI_CD,0)	'管理区分CD
	xKanriKubunNm	= agWorkTb(W_COL_KANRI_NM,0)	'管理区分名称
	xShukkinsu		= 0								'出勤数
	xYukyusu		= 0								'有給数
	xKekkinsu		= 0								'欠勤数
	xGekkyuKubun    = 0								'月給者区分
	Redim apWorkTb_S(5,W_COL_MAX - 1)				'社員用配列
	xInsCount		= 0								'出力ﾚｺｰﾄﾞ数
	xCount1Kin		= 0								'ｶｳﾝﾄ金額1
	xCount2Kin		= 0								'ｶｳﾝﾄ金額2
	xCount3Kin		= 0								'ｶｳﾝﾄ金額3
	xCount1Kai		= 0								'ｶｳﾝﾄ回数1
	xCount2Kai		= 0								'ｶｳﾝﾄ回数2
	xCount3Kai		= 0								'ｶｳﾝﾄ回数3
	xCountTotalKin  = 0                             'ｶｳﾝﾄ金額合計

	xOuenJinkenhiRui= 0								'人件費累計応援
	xOuenKoutuhiRui = 0								'交通費累計応援
	xJinkenhiHyoji  = 0
	xOuenKotuhi     = 0
	xWarningKbn     = 0
    '従業員単位での警告設定有無
	If  CLng(agWorkTb(W_COL_KEIKOKUKBN, 0)) > 0 Then
        xWarningKbn     = 1
	End If
	
	For apWorkIdx = 0 To apintWorkTbCnt - 1 

		'◆社員コードブレイク◆
		If Cstr(xSyainCd) <> Cstr(agWorkTb(W_COL_SYAIN_CD,apWorkIdx)) Or _
		   (CLng(apintSort)>1 And Cstr(xBusyoCd) <> Cstr(agWorkTb(W_COL_BUSYO_CD,apWorkIdx))) Then			
			'人件費累計取得
			Call asGetJinkenhikei(apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,inSyainKbn,0,xJinkenhiRui)
			'ｶｳﾝﾄ取得
			Call asGetCount(apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,inSyainKbn,0,xCount1Kin,xCount2Kin,xCount3Kin,xCount1Kai,xCount2Kai,xCount3Kai,xCountTotalKin)			
			
			If xJinkenhiRui = "" Then
				Exit Function
			End If

            '人件費累計金額での判定
            xRuikeiKingakuFg = 0
            If (apstrRuikeiKingakuFrom2 > xJinkenhiRui) OR (apstrRuikeiKingakuTo2 < xJinkenhiRui) Then
                xRuikeiKingakuFg = 1   '対象外
            End If			
			
			'実働時間ありor出勤・有給・欠勤日数があるor月給者である
			If CLng(xJitudo) > 0 Or _
				CLng(xShukkinsu)>0 Or CLng(xYukyusu)>0 Or CLng(xKekkinsu)>0 Or _
				CLng(xGekkyuKubun)>0 Then

				'******************************
				'**** B_勤怠ｻﾌﾞFを取得 ********
				'******************************
				'対象月度の日付範囲を取得
				If inSyainKbn = 0 Then
				'社員
					xSubDateF = apstrDateF
					xSubDateT = apstrDateT
				Else
				'PA/A
					xSubDateF = apstrDateFPA
					xSubDateT = apstrDateTPA
				End If
				'B_勤怠ｻﾌﾞFの取得
				If afGetKintaiSub(xSyainCd,xSubDateF,xSubDateT,apTenpTb(T_COL_TENP_CD,inIdx),xSubJinkenhi,xSubKoutuuhi,xSubCountMoney,xKinmuKubunCount) = False Then
					Exit Function
				End If
							
				If (CLng(xGekkyuKubun)>0 And xSubJinkenhi = 0 And CLng(xKinmuKubunCount) = 0) or (xRuikeiKingakuFg = 1) Then
				    '(月給者 And B_勤怠ｻﾌﾞF.月給人件費が無い And 勤怠データが全て公休 は登録対象外) or (人件費累計金額が対象外) 
				Else			
					'B_応援の取得(交通費計算のため)
					If Not afGetOuen(0, xSyainCd, xSubDateF, xSubDateT, 0, 0, xSubKoutuuhi, xOuenKotuhi) Then
					    Exit Function
					End If			
					'人件費に月給人件費を加算
					xJinkenhi	= xJinkenhi + Ccur(xSubJinkenhi)
					If Cstr(apintKoutuuhiKbn) = "0" Then
					'人件費に交通費を加算
						xJinkenhi	= xJinkenhi + Ccur(xSubKoutuuhi)
					End If
					If Cstr(apintCountMoneyKbn) = "0" Then
					'人件費にｶｳﾝﾄ金額を加算
						xJinkenhi	= xJinkenhi + Ccur(xSubCountMoney)
					End If

					'給与区分の取得
					If Not afGetSyain(xSyainCd) Then
						Exit Function
					End If
					'給与区分に応じて人件費表示を設定
					If apintTenpoKbn = "0" Then
						Select Case CLng(apIntKyuyoKbn)
							Case 0
								xJinkenhiHyoji = apTenpTb(T_COL_HYOJI_GEKKYU,inIdx)
							Case 1
								xJinkenhiHyoji = apTenpTb(T_COL_HYOJI_NIKKYU,inIdx)
							Case 2
								xJinkenhiHyoji = apTenpTb(T_COL_HYOJI_JIKKYU,inIdx)
						End Select
					Else
						xJinkenhiHyoji = 1
					End If			

					If afInsWork(0,apTenpTb(T_COL_TENP_CD,inIdx),apTenpTb(T_COL_TENP_NM,inIdx), _
							xSyainCd,xSyainNm,xSyainKbn,xJitudo,xJinkenhi,xJinkenhiRui,xBusyoCd,_
							xBusyoNm,xKanriKubunCd,xKanriKubunNm,xCount1Kin,xCount2Kin,xCount3Kin,_
							xCount1Kai,xCount2Kai,xCount3Kai,xCountTotalKin,xSubKoutuuhi,xJinkenhiHyoji,xWarningKbn) = False Then
						Exit Function
					End If
					If apintFormatFlg <> "0" Then
						If Not afUpdateItem(apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,xBusyoCd,0) Then
							Exit Function
						End If
					End If
					xInsCount = CLng(xInsCount) + 1  '出力ﾚｺｰﾄﾞ数
				End If			
				
			End If
			
			'** 応援ﾃﾞｰﾀ作成処理 **
			'①応援表示有りのとき
			If apintOuenHyoji <> "0" Then
					
				'**B_応援Fから対象ﾃﾞｰﾀを取得する**
				If afGetOuenData(apintKigyoCd,apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,xOuenDate(KIHON,DATE_FROM),xOuenDate(KIHON,DATE_TO),inSyainKbn, _ 
				     xOuenJitudo,xOuenTan1,xOuenTan2,xOuenTan3,xOuenTan4,xOuenJinkenhi,xOuenNisu,xOuenKoutuhi) = True Then

					'**応援人件費累計取得**
					Call asGetJinkenhikeiOuen(apintKigyoCd,apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,1,xOuenJinkenhiRui,xOuenKoutuhiRui)
					If xOuenJinkenhiRui = "" Then
						Exit Function
					End If
					
                    '人件費累計金額での判定
                    xRuikeiKingakuFg = 0          
                    If (apstrRuikeiKingakuFrom2 > xOuenJinkenhiRui) OR (apstrRuikeiKingakuTo2 < xOuenJinkenhiRui) Then
                        xRuikeiKingakuFg = 1   '対象外
                    End If

                    xWarningKbn     = 0
	                If CLng(agWorkTb(W_COL_KEIKOKUKBN, apWorkIdx)) > 0 Then
                        xWarningKbn     = 1
	                End If
	                If xRuikeiKingakuFg = 0 Then						
					    '**応援ﾃﾞｰﾀﾜｰｸ作成及び実労働時間更新処理**
					    If afInsWorkOuen(apTenpTb(T_COL_TENP_CD,inIdx),apTenpTb(T_COL_TENP_NM,inIdx), _
						    xSyainCd,xSyainNm,xSyainKbn,xJitudo,xOuenJitudo,xOuenTan1,xOuenTan2,xOuenTan3,xOuenTan4,_
						    xOuenNisu,xOuenJinkenhi,xOuenJinkenhiRui,apTenpTb(T_COL_TENP_CD,inIdx),apTenpTb(T_COL_TENP_NM,inIdx), _ 
						    xBusyoCd,xBusyoNm,xKanriKubunCd,xKanriKubunNm,1,"B_勤怠F",xJinkenhiHyoji,xWarningKbn,xOuenKoutuhi,xOuenKoutuhiRui) = False Then
						    Exit Function
					    End If
					    If apintFormatFlg <> "0" Then
						    If Not afUpdateItem(apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,xBusyoCd,1) Then
							    Exit Function
						    End If
				        End If
					    xInsCount = xInsCount + 1
				    End If
				End If
			End If

			xJitudo			= 0										'実働時間計
			xJinkenhi		= 0										'人件費
			xJinkenhiRui	= 0										'人件費累計
			xSyainCd		= agWorkTb(W_COL_SYAIN_CD,apWorkIdx)	'社員コード
			xSyainNm		= agWorkTb(W_COL_SYAIN_NM,apWorkIdx)	'社員名称
			xSyainKbn		= agWorkTb(W_COL_SYAIN_KBN,apWorkIdx)	'社員区分
			xBusyoCd		= agWorkTb(W_COL_BUSYO_CD,apWorkIdx)	'部署CD
			xBusyoNm		= agWorkTb(W_COL_BUSYO_NM,apWorkIdx)	'部署名称
			xKanriKubunCd	= agWorkTb(W_COL_KANRI_CD,apWorkIdx)	'管理区分CD
			xKanriKubunNm	= agWorkTb(W_COL_KANRI_NM,apWorkIdx)	'管理区分名称
			Redim apWorkTb_S(5,W_COL_MAX - 1)						'社員用配列
			xOuenJitudo		= 0										'実働時間計応援
			xOuenTan1		= 0										'単価1時間応援
			xOuenTan2		= 0										'単価2時間応援
			xOuenTan3		= 0										'単価3時間応援
			xOuenTan4		= 0										'単価4時間応援
			xOuenNisu		= 0										'出勤日数応援
			xOuenJinkenhi	= 0										'人件費応援
			xOuenKoutuhi	= 0										'交通費応援
			xOuenJinkenhiRui= 0										'人件費累計応援
			xOuenKoutuhiRui	= 0										'交通費累計応援
			xShukkinsu		= 0										'出勤数
			xYukyusu		= 0										'有給数
			xKekkinsu		= 0										'欠勤数
			xGekkyuKubun    = 0										'月給者区分
			xWarningKbn     = 0
	        If  CLng(agWorkTb(W_COL_KEIKOKUKBN, apWorkIdx)) > 0 Then
	            xWarningKbn     = 1
	        End If						
		End If		
		
		'------------------------------[配列編集]------------------------------
		For xIdx = 0 To W_COL_MAX - 1
			If xIdx>=4 And xIdx<=14 Then
				apWorkTb_S(CLng(agWorkTb(W_COL_TEKIYO_KBN,apWorkIdx)),xIdx) = Ccur(apWorkTb_S(CLng(agWorkTb(W_COL_TEKIYO_KBN,apWorkIdx)),xIdx))+agWorkTb(xIdx,apWorkIdx)
			Else
				apWorkTb_S(CLng(agWorkTb(W_COL_TEKIYO_KBN,apWorkIdx)),xIdx) = agWorkTb(xIdx,apWorkIdx)
			End If
		Next
		
		'------------------------------[集計処理]------------------------------
		xJitudo		= xJitudo      + Ccur(agWorkTb(W_COL_JITUDO,apWorkIdx))
		xJinkenhi	= xJinkenhi    + Ccur(agWorkTb(W_COL_JINKENHI,apWorkIdx))
		xJinkenhiRui= xJinkenhiRui + Ccur(agWorkTb(W_COL_JINKENHIKEI,apWorkIdx))
		xShukkinsu	= xShukkinsu   + Ccur(agWorkTb(W_COL_SYUKINSU,apWorkIdx))	
		xYukyusu	= xYukyusu     + Ccur(agWorkTb(W_COL_YUKYUSU,apWorkIdx))
		xKekkinsu	= xKekkinsu    + Ccur(agWorkTb(W_COL_KEKKINSU,apWorkIdx))
		xBusyoCd	= agWorkTb(W_COL_BUSYO_CD,apWorkIdx)		'部署CD
		xGekkyuKubun = xGekkyuKubun + Ccur(agWorkTb(W_COL_GEKKYU_FLG,apWorkIdx))	
	Next
	
	'◆終了処理◆
	
	'人件費累計取得
	Call asGetJinkenhikei(apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,inSyainKbn,0,xJinkenhiRui)
	'ｶｳﾝﾄ取得
	Call asGetCount(apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,inSyainKbn,0,xCount1Kin,xCount2Kin,xCount3Kin,xCount1Kai,xCount2Kai,xCount3Kai,xCountTotalKin)
	
	If xJinkenhiRui = "" Then
		Exit Function
	End If

     '人件費累計金額での判定
    xRuikeiKingakuFg = 0          
    If (apstrRuikeiKingakuFrom2 > xJinkenhiRui) OR (apstrRuikeiKingakuTo2 < xJinkenhiRui) Then
        xRuikeiKingakuFg = 1   '対象外
    End If
		
	'実働時間ありor出勤・有給・欠勤日数があるor月給者である
	If CLng(xJitudo) > 0 Or _
		CLng(xShukkinsu)>0 Or CLng(xYukyusu)>0 Or CLng(xKekkinsu)>0 Or _
		CLng(xGekkyuKubun)>0 Then

		'******************************
		'**** B_勤怠ｻﾌﾞFを取得 ********
		'******************************
		'対象月度の日付範囲を取得
		If inSyainKbn = 0 Then
		'社員
			xSubDateF = apstrDateF
			xSubDateT = apstrDateT
		Else
		'PA/A
			xSubDateF = apstrDateFPA
			xSubDateT = apstrDateTPA
		End If
		'B_勤怠ｻﾌﾞFの取得
		If afGetKintaiSub(xSyainCd,xSubDateF,xSubDateT,apTenpTb(T_COL_TENP_CD,inIdx),xSubJinkenhi,xSubKoutuuhi,xSubCountMoney,xKinmuKubunCount) = False Then
			Exit Function
		End If
		If (CLng(xGekkyuKubun)>0 And xSubJinkenhi = 0 And CLng(xKinmuKubunCount) = 0) or (xRuikeiKingakuFg = 1) Then
		'  月給者でB_勤怠ｻﾌﾞF.月給人件費が無いものは登録対象外
		Else
			'B_応援の取得(交通費計算のため)
			If Not afGetOuen(0, xSyainCd, xSubDateF, xSubDateT, 0, 0, xSubKoutuuhi, xOuenKotuhi) Then
				Exit Function
			End If
			'人件費に月給人件費を加算
			xJinkenhi	= xJinkenhi + Ccur(xSubJinkenhi)
			If Cstr(apintKoutuuhiKbn) = "0" Then
			'人件費に交通費を加算
				xJinkenhi	= xJinkenhi + Ccur(xSubKoutuuhi)
			End If
			If Cstr(apintCountMoneyKbn) = "0" Then
			'人件費にｶｳﾝﾄ金額を加算
				xJinkenhi	= xJinkenhi + Ccur(xSubCountMoney)
			End If

			'給与区分の取得
			If Not afGetSyain(xSyainCd) Then
				Exit Function
			End If
			'給与区分に応じて人件費表示を設定(ただし、本部ﾛｸﾞｲﾝ時は必ず人件費表示する)
			If apintTenpoKbn = "0" Then
				Select Case CLng(apIntKyuyoKbn)
					Case 0
						xJinkenhiHyoji = apTenpTb(T_COL_HYOJI_GEKKYU,inIdx)
					Case 1
						xJinkenhiHyoji = apTenpTb(T_COL_HYOJI_NIKKYU,inIdx)
					Case 2
						xJinkenhiHyoji = apTenpTb(T_COL_HYOJI_JIKKYU,inIdx)
				End Select
			Else
				xJinkenhiHyoji = 1
			End If
		
			If afInsWork(0,apTenpTb(T_COL_TENP_CD,inIdx),apTenpTb(T_COL_TENP_NM,inIdx), _
			             xSyainCd,xSyainNm,xSyainKbn,xJitudo,xJinkenhi,xJinkenhiRui,xBusyoCd,_
			             xBusyoNm,xKanriKubunCd,xKanriKubunNm,xCount1Kin,xCount2Kin,xCount3Kin,_
			             xCount1Kai,xCount2Kai,xCount3Kai,xCountTotalKin,xSubKoutuuhi,xJinkenhiHyoji,xWarningKbn) = False Then
				Exit Function
			End If
			If apintFormatFlg <> "0" Then
				If Not afUpdateItem(apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,xBusyoCd,0) Then
					Exit Function
				End If
			End If
			xInsCount = CLng(xInsCount) + 1 '出力ﾚｺｰﾄﾞ数
		End If
	End If
	
	'** 応援ﾃﾞｰﾀ作成処理 **
	'①応援表示有りのとき
	If apintOuenHyoji <> "0" Then
		
		'**B_応援Fから対象ﾃﾞｰﾀを取得する**
		If afGetOuenData(apintKigyoCd,apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,xOuenDate(KIHON,DATE_FROM),xOuenDate(KIHON,DATE_TO),inSyainKbn, _ 
		                 xOuenJitudo,xOuenTan1,xOuenTan2,xOuenTan3,xOuenTan4,xOuenJinkenhi,xOuenNisu,xOuenKoutuhi) = True Then
			
			'**応援人件費累計取得**
			Call asGetJinkenhikeiOuen(apintKigyoCd,apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,1,xOuenJinkenhiRui,xOuenKoutuhiRui)
			If xOuenJinkenhiRui = "" Then
				Exit Function
			End If

            '人件費累計金額での判定
            xRuikeiKingakuFg = 0
            If (apstrRuikeiKingakuFrom2 > xOuenJinkenhiRui) OR (apstrRuikeiKingakuTo2 < xOuenJinkenhiRui) Then
                xRuikeiKingakuFg = 1   '対象外
            END IF

            If xRuikeiKingakuFg = 0 Then
			    '**応援ﾃﾞｰﾀﾜｰｸ作成及び実労働時間更新処理**
			    If afInsWorkOuen(apTenpTb(T_COL_TENP_CD,inIdx),apTenpTb(T_COL_TENP_NM,inIdx), _
					    xSyainCd,xSyainNm,xSyainKbn,xJitudo,xOuenJitudo,xOuenTan1,xOuenTan2,xOuenTan3,xOuenTan4,_
					    xOuenNisu,xOuenJinkenhi,xOuenJinkenhiRui,apTenpTb(T_COL_TENP_CD,inIdx),apTenpTb(T_COL_TENP_NM,inIdx),_
					    xBusyoCd,xBusyoNm,xKanriKubunCd,xKanriKubunNm,1,"B_勤怠F",xJinkenhiHyoji,xWarningKbn,xOuenKoutuhi,xOuenKoutuhiRui) = False Then
				    Exit Function
				    xInsCount = CLng(xInsCount) + 1
			    End If                
		        If apintFormatFlg <> "0" Then
				    If Not afUpdateItem(apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,xBusyoCd,1) Then
					    Exit Function
				    End If
			    End If 
	        End If 
		ElseIf CLng(xInsCount) =< 0 Then
			afoutWork3 = SQL_DATA_NONE
			Exit Function
		End If
	Else
	'②応援表示無しのとき
		If CLng(xInsCount) =< 0 Then
			afoutWork3 = SQL_DATA_NONE
			Exit Function
		End If
	End If

	afoutWork3 = SQL_SUCCESS
	
End Function


Function afGetOuenData(xKigyoCd,xTempoCd,xSyainCd,xDateFr,xDateTo,inSyainKbn, _
					   xOuenJitudo,xOuenTan1,xOuenTan2,xOuenTan3,xOuenTan4,xOuenJinkenhi,xOuenNisu,xOuenKoutuhi)
'************************************************************************
'*	関数名		: Function afGetOuenData
'*	機能概要	: 応援ﾌｧｲﾙﾃﾞｰﾀ取得
'*	引数		: xKigyoCd   :企業CD
'*				: xSyainCd   :社員CD
'*				: xDateFr    :開始日
'*				: xDateTo    :終了日
'*				: inSyainKbn :社員区分
'*				: xOuenJitudo 
'*				: xOuenTan1 
'*				: xOuenTan2 
'*				: xOuenTan3 
'*				: xOuenTan4 
'*				: xOuenJinkenhi 
'*				: xOuenNisu 
'*				: xOuenKoutuhi  :応援交通費
'*	戻り値		: SQL_NG        :ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*				: SQL_DATA_NONE :ﾃﾞｰﾀ無し
'*				: SQL_SUCCESS   :成功
'*	備考		: 
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'*  　　　　　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'*				: Rev15.12.16  応援人件費と応援交通費を分けて使用  by tamura
'************************************************************************
Dim xSql
Dim agintOuenCnt
Dim agstrOuenTbl()
Dim idx1

On Error Resume Next

	afGetOuenData = False

	'**B_応援Fから他店に応援に行ったデータを抽出する**
	xSql = "SELECT "
	xSql = xSql & " SUM(ISNULL(B_応援F.実労働時間,0)) AS 実労働時間"
	xSql = xSql & ",SUM(ISNULL(B_応援F.単価1時間,0)) AS 単価1時間"
	xSql = xSql & ",SUM(ISNULL(B_応援F.単価2時間,0)) AS 単価2時間"
	xSql = xSql & ",SUM(ISNULL(B_応援F.単価3時間,0)) AS 単価3時間"
	xSql = xSql & ",SUM(ISNULL(B_応援F.単価4時間,0)) AS 単価4時間"
	xSql = xSql & ",SUM(ISNULL(B_応援F.人件費,0))"
	xSql = xSql & ",COUNT(DISTINCT B_応援F.年月日) AS 出勤日数"
	If Cstr(apintKoutuuhiKbn) = "0" Then
		xSql = xSql & " ,(SELECT ISNULL(SUM(ISNULL(B_応援F.応援交通費,0)),0)"
		xSql = xSql & " FROM B_応援F"
		xSql = xSql & " LEFT JOIN B_勤怠F   ON B_応援F.企業CD = B_勤怠F.企業CD"
		xSql = xSql & " AND B_応援F.社員CD = B_勤怠F.社員CD"
		xSql = xSql & " AND B_応援F.年月日 = B_勤怠F.年月日"
		xSql = xSql & " WHERE B_応援F.企業CD = " & xKigyoCd
		xSql = xSql & " AND B_応援F.店舗CD <>  B_勤怠F.店舗CD"
 		xSql = xSql & " AND B_応援F.社員CD = " & xSyainCd
		xSql = xSql & " AND ( B_応援F.年月日 BETWEEN '" & xDateFr & "' AND '" & xDateTo & "') "
		xSql = xSql & " AND B_応援F.実労働時間 > 0"
		xSql = xSql & " AND B_応援F.交通費支払元 = 1) AS 応援交通費"
	End If
	xSql = xSql & " FROM B_応援F "
	xSql = xSql & " LEFT JOIN B_勤怠F"
	xSql = xSql & "   ON B_応援F.企業CD = B_勤怠F.企業CD"
	xSql = xSql & "  AND B_応援F.社員CD = B_勤怠F.社員CD"
	xSql = xSql & "  AND B_応援F.年月日 = B_勤怠F.年月日"
	
	xSql = xSql & " WHERE B_応援F.企業CD = " & xKigyoCd
	If CStr(apintHyoujiSyozoku) = "1" Then
		xSql = xSql & "   AND B_勤怠F.店舗CD = " & xTempoCd
	End If
	xSql = xSql & "   AND B_応援F.店舗CD <>  B_勤怠F.店舗CD"
 	xSql = xSql & "   AND B_応援F.社員CD = " & xSyainCd

	xSql = xSql & "   AND ( B_応援F.年月日 BETWEEN '" & xDateFr & "' AND '" & xDateTo & "') "
	xSql = xSql & "   AND B_応援F.実労働時間 > 0 "
        
	Call asOutputDebugModeSqlLogTxt("afGetOuenData(crw.asp)", xSql)
	'SQL実行
	Select Case cfMkArraySearchData(xSql,agintOuenCnt,agstrOuenTbl,false)
		Case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afGetOuenData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
			Exit Function
		Case SQL_DATA_NONE
		'該当データなし
			afGetOuenData = False
			Exit function
	End Select
        
    '取得値をｾｯﾄ
	If agstrOuenTbl(0,0) > 0 And agstrOuenTbl(6,0) > 0 Then
	    xOuenJitudo = agstrOuenTbl(0,0)
		xOuenTan1 = agstrOuenTbl(1,0)
		xOuenTan2 = agstrOuenTbl(2,0)
		xOuenTan3 = agstrOuenTbl(3,0)
		xOuenTan4 = agstrOuenTbl(4,0)
		If Cstr(apintKoutuuhiKbn) = "0" Then
			xOuenKoutuhi = Ccur(agstrOuenTbl(7,0))
		Else
			xOuenKoutuhi = 0
		End If
		xOuenJinkenhi = agstrOuenTbl(5,0)
		xOuenNisu = agstrOuenTbl(6,0)
	Else
		afGetOuenData = False
		Exit function
	End If
    
	
	afGetOuenData = True
		
End Function
%>

<%
Sub asGetJinkenhikeiOuen(ByVal inKigyoCd,ByVal inTempoCd,ByVal inSyainCd, _
                              ByVal inOuenKbn,ByRef inOuenJinkenhiRui,ByRef inOuenKoutuhiRui)
'************************************************************************
'*	関数名		: Sub afGetJinkenhikeiOuen
'*	機能概要	: 応援ﾌｧｲﾙﾃﾞｰﾀ人件費累計取得
'*	引数		: xKigyoCd  :企業CD
'*				: xTempoCd  :店舗CD
'*				: xSyainCd  :社員CD
'*				: inOuenKbn :応援区分
'*				: inOuenJinkenhiRui :応援人件費累計
'*				: inOuenKoutuhiRui  :応援交通費累計
'*	戻り値		: SQL_NG:ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*	備考		: 
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'*				: Rev15.12.16  応援人件費と応援交通費を分けて使用  by tamura
'*              : Rev 16.11.18 不要な引数・コメントを削除 by 末永
'************************************************************************
Dim xSql
Dim agintOuenCnt
Dim agstrOuenTbl()
Dim agintOuenCntPA
Dim agstrOuenTblPA()
Dim xOuenCnt
Dim xOuenTbl()

On Error Resume Next

    inOuenJinkenhiRui = 0

	'**B_応援Fから他店に応援に行った人件費累計を取得する(社員)**
	xSql = "SELECT "
	xSql = xSql & "ISNULL(SUM(ISNULL(B_応援F.人件費,0)),0)"
	xSql = xSql & ",ISNULL(SUM(CASE WHEN B_応援F.交通費支払元 = 0 THEN 0 ELSE ISNULL (B_応援F.応援交通費, 0 ) END),0)"
	xSql = xSql & " FROM B_応援F "
	xSql = xSql & "  LEFT JOIN B_勤怠F"
	xSql = xSql & "    ON B_応援F.企業CD = B_勤怠F.企業CD"
	xSql = xSql & "   AND B_応援F.社員CD = B_勤怠F.社員CD"
	xSql = xSql & "   AND B_応援F.年月日 = B_勤怠F.年月日"
	'JOIN(M_社員)	
	xSql = xSql & "  LEFT JOIN M_社員"
	xSql = xSql & "    ON M_社員.企業CD = B_応援F.企業CD"
	xSql = xSql & "   AND M_社員.社員CD = B_応援F.社員CD"			
	xSql = xSql & " WHERE B_応援F.企業CD = " & inKigyoCd
	
	If inOuenKbn = "1" Then
		xSql = xSql & "   AND B_応援F.店舗CD <> B_勤怠F.店舗CD"			 
	Else
		xSql = xSql & "   AND B_応援F.店舗CD = " & inTempoCd
	End If
	xSql = xSql & "   AND B_応援F.社員CD = " & inSyainCd
    xSql = xSql & "   AND M_社員.社員区分 = 0" 
    xSql = xSql & "   AND B_応援F.年月日 BETWEEN '" & apstrJinkenhiRuikeiFromDate   & "' AND '" & apstrJinkenhiRuikeiToDate   & "'" 	
	Call asOutputDebugModeSqlLogTxt("afGetJinkenhikeiOuen(crw.asp)", xSql)

	'SQL実行
	Select Case cfMkArraySearchData(xSql,agintOuenCnt,agstrOuenTbl,false)
	Case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetJinkenhikeiOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
		Exit Sub
	Case SQL_DATA_NONE
	'該当データなし
		inOuenJinkenhiRui = 0
		inOuenKoutuhiRui  = 0
	End Select
	
    '**B_応援Fから他店に応援に行った人件費累計を取得する(PA)**
	xSql = "SELECT "
	xSql = xSql & "ISNULL(SUM(ISNULL(B_応援F.人件費,0)),0)"
	xSql = xSql & ",ISNULL(SUM(CASE WHEN B_応援F.交通費支払元 = 0 THEN 0 ELSE ISNULL (B_応援F.応援交通費, 0 ) END),0)"
	xSql = xSql & " FROM B_応援F "
	xSql = xSql & "  LEFT JOIN B_勤怠F"
	xSql = xSql & "    ON B_応援F.企業CD = B_勤怠F.企業CD"
	xSql = xSql & "   AND B_応援F.社員CD = B_勤怠F.社員CD"
	xSql = xSql & "   AND B_応援F.年月日 = B_勤怠F.年月日"
	'JOIN(M_社員)	
	xSql = xSql & "  LEFT JOIN M_社員"
	xSql = xSql & "    ON M_社員.企業CD = B_応援F.企業CD"
	xSql = xSql & "   AND M_社員.社員CD = B_応援F.社員CD"
	xSql = xSql & " WHERE B_応援F.企業CD = " & inKigyoCd
	
	If inOuenKbn = "1" Then
		xSql = xSql & "   AND B_応援F.店舗CD <> B_勤怠F.店舗CD"
	Else
		xSql = xSql & "   AND B_応援F.店舗CD = " & inTempoCd
	End If
	xSql = xSql & "   AND B_応援F.社員CD = " & inSyainCd
    xSql = xSql & "   AND M_社員.社員区分 > 0" 
    xSql = xSql & "   AND B_応援F.年月日 BETWEEN '" & apstrJinkenhiRuikeiFromDatePa   & "' AND '" & apstrJinkenhiRuikeiToDatePa   & "'" 
	Call asOutputDebugModeSqlLogTxt("afGetJinkenhikeiOuen(crw.asp)", xSql)

	'SQL実行
	Select Case cfMkArraySearchData(xSql,agintOuenCntPA,agstrOuenTblPA,false)
	Case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetJinkenhikeiOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
		Exit Sub
	Case SQL_DATA_NONE
	'該当データなし
	    IF inOuenJinkenhiRui = 0 Then
    		Exit Sub
   		End If		
	End Select
	
	If agstrOuenTblPA(1,0) = null OR agstrOuenTblPA(1,0) = "" then
	    agstrOuenTblPA(1,0) = 0
	End If
	
	'取得値をｾｯﾄ
	inOuenJinkenhiRui = agstrOuenTbl(0,0) + agstrOuenTblPA(0,0)
	
	If Cstr(apintKoutuuhiKbn) = "0" Then
		inOuenKoutuhiRui = Ccur(agstrOuenTbl(1,0)) + Ccur(agstrOuenTblPA(1,0))
	End If

End Sub
%>


<%
Function afInsWorkOuen(inTenpCd,inTenpNm,inSyainCd,inSyainNm,inSyainKbn,inJitudo,inOuenJitudo, _
                       inOuenTan1,inOuenTan2,inOuenTan3,inOuenTan4,inOuenNisu,inJinkenhi,inJinkenhiRui,_
                       inOuenTempoCd,inOuenTempoNm,inBusyoCd,inBusyoNm,inKanriCd,inKanriNm,inOuenKbn,_
                       inTableNm,inJinkenhiHyoji,inWarningKbn,inOuenKoutuhi,inOuenKoutuhiRui)
'************************************************************************
'*	関数名		: Function afInsWorkOuen
'*	機能概要	: ワーク挿入
'*	引数		: inTenpCd      :店舗コード
'*				: inTenpNm      :店舗名称
'*				: inSyainCd     :社員コード
'*				: inSyainNm     :社員名称
'*				: inSyainKbn    :社員区分
'*				: inJitudo      :実労働時間
'*				: inOuenJitudo  :応援実労働時間
'*				: inOuenTan1～inOuenTan4:単価1時間～単価4時間
'*				: inOuenNisu    :応援日数
'*				: inJinkenhi    :人件費
'*				: inJinkenhiRui :人件費累計
'*				: inOuenTempoCd :応援元店舗
'*				: inOuenTempoNm :応援元店舗名称
'*				: inBusyoCd     :部署CD
'*				: inBusyoNm     :部署名称
'*				: inKanriCd     :管理区分CD
'*				: inKanriNm     :管理区分名称
'*				: inOuenKbn     :応援区分 1;応援出 2;応援入
'*				: inTableNm     :勤怠ﾃﾞｰﾀ取得ﾃｰﾌﾞﾙ名
'*				: inJinkenhiHyoji     
'*				: inWarningKbn        
'*				: inOuenKoutuhi       :応援交通費
'*				: inOuenKoutuhiRui    :応援交通費累計
'*	戻り値		: True:成功 / False:失敗
'*	備考		:
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'*  　　　　　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  　　　　　　: Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'*				: Rev 15.12.16 応援人件費と応援交通費を分けて使用  by tamura
'************************************************************************
Dim xSql
Dim xWhere
Dim xCnt
Dim xHizuke
Dim xKotuuhi
Dim xOuenKotuhi

On Error Resume Next

	afInsWorkOuen = False
	xCnt = 0
	
	'**出力行No取得**(応援出ﾃﾞｰﾀは出力行No=ﾚｺｰﾄﾞ数+1,応援入ﾃﾞｰﾀは出力行No=0)
	If inOuenKbn = "1" Then
		xSql = "SELECT ISNULL(MAX([出力行№]),0) "
		xSql = xSql & "FROM STB_勤怠集計表_従業員 "
		xWhere = "WHERE "
		xWhere = xWhere & " [SESSIONID] = '" & apstrSessionId & "' AND "
		xWhere = xWhere & " [作成日時]  = '" & apstrDateTime & "' AND "
		xWhere = xWhere & " [サーバー名]= '" & apstrServerName & "' AND "
		xWhere = xWhere & " [企業CD]    = " & apintKigyoCd & " AND "
		xWhere = xWhere & " [店舗CD]    = " & inTenpCd & " AND "
		xWhere = xWhere & " [部署CD]    = " & inBusyoCd & " AND "
		xWhere = xWhere & " [社員CD]    = " & inSyainCd 
	
		'SQL実行
		Select Case cfGetSearchData(xSql & xWhere ,xCnt,false)
			Case SQL_SUCCESS
				If xCnt = "0" Then
					xCnt = "0"
				Else
					xCnt = CLng(xCnt) + 1
				End If
			Case SQL_NG
			'エラー
				Call csOutputLogTxt(err.number, "afInsWorkOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
				Exit Function
		End Select
	
	End If
	
	'**月度／日付範囲の表示内容**
	If apintHizukePhase = 0 Then
		xHizuke = "" & Left(apstrNengetu,4) & "年" & Mid(apstrNengetu,6,2) & "月度"
	Else
		xHizuke = "" & Left(apstrHizuke_Start,4) & "年" & Mid(apstrHizuke_Start,6,2) & "月" & _
					Mid(apstrHizuke_Start,9,2) & "日(" & weekdayname(weekday(apstrHizuke_Start),true) & ") ～ " & _
					Left(apstrHizuke_End,4) & "年" & Mid(apstrHizuke_End,6,2) & "月" & _
					Mid(apstrHizuke_End,9,2) & "日(" & weekdayname(weekday(apstrHizuke_End),true) & ")" 
	End If
	
	'**応援ﾃﾞｰﾀINSERT**			
	xSql = "INSERT INTO [STB_勤怠集計表_従業員]("
	xSql = xSql & "[SESSIONID], [作成日時], [サーバー名], "
	xSql = xSql & "[企業CD], "
	xSql = xSql & "[店舗CD], [店舗名称], "
	xSql = xSql & "[部署CD], [部署名称], "
	xSql = xSql & "[月度], "
	xSql = xSql & "[社員CD], [氏名], "
	xSql = xSql & "[社員区分], [社員区分名], "
	xSql = xSql & "[管理区分], [管理区分名称], "
	xSql = xSql & "[適用区分], [適用区分名], "
	xSql = xSql & "[出力行№], "
	xSql = xSql & "[単価1], [単価2], [単価3], [単価4], "
	xSql = xSql & "[早出時間], [残業時間], [深夜時間], [深夜残業時間], "
	xSql = xSql & "[有休日数], [欠勤日数], "
	xSql = xSql & "[応援区分], "
	xSql = xSql & "[実労働時間応援], "
	xSql = xSql & "[単価1時間応援], [単価2時間応援], [単価3時間応援], [単価4時間応援], "
	xSql = xSql & "[出勤日数応援],[交通費], "
	xSql = xSql & "[人件費応援], [人件費累計応援], "
	xSql = xSql & "[所属店舗CD], [所属店舗名称], "
	xSql = xSql & "[ｶｳﾝﾄ1回数], [ｶｳﾝﾄ1金額], "
	xSql = xSql & "[ｶｳﾝﾄ2回数], [ｶｳﾝﾄ2金額],"
	xSql = xSql & "[ｶｳﾝﾄ3回数], [ｶｳﾝﾄ3金額], "
	xSql = xSql & "[人件費表示] ,"
	xSql = xSql & "[人件費文言区分],[人件費累計期間], "
	xSql = xSql & "[人件費累計金額区分],[人件費累計金額FROM], "
	xSql = xSql & "[人件費累計金額TO],[警告設定区分] "
	xSql = xSql & ") VALUES ("			
	xSql = xSql & "'" & apstrSessionId & "','" & apstrDateTime & "','" & apstrServerName & "',"
	xSql = xSql & apintKigyoCd & ","
	xSql = xSql & inTenpCd & ","
	xSql = xSql & "'" & inTenpNm & "',"
	xSql = xSql & inBusyoCd & ",'" & inBusyoNm & "',"
	xSql = xSql & "'" & xHizuke & "',"
	xSql = xSql & inSyainCd & ","
	xSql = xSql & "'" & inSyainNm & "',"
	'社員区分
	If inSyainKbn <> "" Then
		xSql = xSql & inSyainKbn & ","
	Else
		xSql = xSql & "null,"
	End If
	xSql = xSql & "'" & afgetSyaKbnNm(inSyainKbn) & "',"
	'管理区分
	xSql = xSql & inKanriCd & ",'" & inKanriNm & "',"
	'適用区分
	xSql = xSql & "6,"
	xSql = xSql & "'" & afgetTekiyoNm(6) & "',"
	'出力行№
	xSql = xSql & xCnt & ","
	'単価1～欠勤日数
	xSql = xSql & "null,null,null,null,null,null,null,null,null,null,"
	'応援区分
	xSql = xSql & inOuenKbn & ","
	'実働時間応援
	If inOuenKbn = "1" Then
		xSql = xSql & inJitudo & ","
	Else
		xSql = xSql & inOuenJitudo & ","
	End If
	'単価時間1～4応援
	If inOuenKbn = "1" Then
		If CLng(inOuenTan1) > 0 Or apTankaSet(0,0) = 1 Then
			xSql = xSql & inOuenTan1 & ","
		Else
			xSql = xSql & "null,"
		End If
		If CLng(inOuenTan2) > 0 Or apTankaSet(0,1) = 1 Then
			xSql = xSql & inOuenTan2 & ","
		Else
			xSql = xSql & "null,"
		End If
		If CLng(inOuenTan3) > 0 Or apTankaSet(0,2) = 1 Then
			xSql = xSql & inOuenTan3 & ","
		Else
			xSql = xSql & "null,"
		End If
		If CLng(inOuenTan4) > 0 Or apTankaSet(0,3) = 1 Then
			xSql = xSql & inOuenTan4 & ","
		Else
			xSql = xSql & "null,"
		End If
	Else
		xSql = xSql & inOuenTan1 & "," & inOuenTan2 & "," & inOuenTan3 & "," & inOuenTan4 & ","
	End If
	'出勤日数応援
	xSql = xSql & inOuenNisu & ","
	'交通費
	Dim xTenpo
	Dim xBusho
	xTenpo = inTenpCd
	xBusho = inBusyoCd
	If CStr(inOuenKbn) = "1" Then
		xTenpo = 0
		xBusho = 0
	End If

	'応援出の場合、応援元交通費は基本～SPの中に合算される
	If inOuenKbn = "1" Then 
	   xSql = xSql & "null,"
	'応援入の場合、応援先交通費を取得
	Else

	    If inSyainKbn = 0 Then
		    '社員
		    If Not afGetOuen(1, inSyainCd, apstrDateF, apstrDateT, xTenpo, xBusho, xKotuuhi, xOuenKotuhi) Then
			    xSql = xSql & "null,"
		    Else
			    xSql = xSql & xKotuuhi & ","
		    End if
	    Else
		    'PA/A
		    If Not afGetOuen(1, inSyainCd, apstrDateFPA, apstrDateTPA, xTenpo, xBusho, xKotuuhi, xOuenKotuhi) Then
			    xSql = xSql & "null,"
		    Else
			    xSql = xSql & xKotuuhi & ","
		    End If
	    End If
	End If
	
	'交通費を人件費に含む場合のみ足しこむ
	If Cstr(apintKoutuuhiKbn) = "0" Then
		'人件費応援
		xSql = xSql & inJinkenhi + inOuenKoutuhi & ","
		'人件費累計応援
		xSql = xSql & inJinkenhiRui + inOuenKoutuhiRui & ","
	else
		'人件費応援
		xSql = xSql & inJinkenhi & ","
		'人件費累計応援
		xSql = xSql & inJinkenhiRui & ","
	End If
	'所属店舗CD、所属店舗名称
	If inOuenKbn = 1 Then
		xSql = xSql &  "null,"
		xSql = xSql &  "null "
	Else
		xSql = xSql &  inOuenTempoCd & ","
		xSql = xSql & "'" & inOuenTempoNm & "'"
	End If
	'ｶｳﾝﾄ1～3
	xSql = xSql & ",null,null,null,null,null,null"
	'人件費表示
	xSql = xSql & "," & inJinkenhiHyoji
	xSql = xSql & ","
	'人件費文言区分
	xSql = xSql & apintJinkenhiMsgKbn & ",'"
	'人件費累計期間
	xSql = xSql & apstrJinkenhiTermMsg & "', "	
	'人件費累計金額区分
	xSql = xSql & apintRuikeiKingakuKubun & ","	
	'人件費累計金額FROM
	xSql = xSql & apstrRuikeiKingakuFrom & ","				
	'人件費累計金額TO
	xSql = xSql & apstrRuikeiKingakuTo & ","				
	'警告設定区分
	xSql = xSql & inWarningKbn
	xSql = xSql & ")"
	objConn.execute xSql,xCnt
				
	'エラー
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afInsWorkOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
		Exit Function
	End If
	
	'**応援出ﾃﾞｰﾀの時、基本～SP3ﾜｰｸ更新処理**
	If inOuenKbn = "1" Then
		If afUpdWorkOuen(inTenpCd,inBusyoCd,inSyainCd,inJitudo,inOuenJitudo, _
						 inOuenTan1,inOuenTan2,inOuenTan3,inOuenTan4, _
						 inOuenNisu,inJinkenhi,inJinkenhiRui,inTableNm) = False Then
			Exit Function
		End If                
	End If

	afInsWorkOuen = True
	
End Function
%>

<%
Function afUpdWorkOuen(inTenpCd,inBusyoCd,inSyainCd,inJitudo,inOuenJitudo, _
					   inOuenTan1,inOuenTan2,inOuenTan3,inOuenTan4,_
					   inOuenNisu,inJinkenhi,inJinkenhiRui,inTableNm)
'************************************************************************
'*	関数名		: Function afUpdWorkOuen
'*	機能概要	: ワーク更新
'*	引数		: inTenpCd      :店舗コード
'*				: inBusyoCd     :部署CD
'*				: inSyainCd     :社員コード
'*				: inJitudo      :実労働時間
'*				: inOuenJitudo  :応援実労働時間
'*				: inOuenTan1～inOuenTan4:単価1時間～単価4時間
'*				: inOuenNisu    :応援日数
'*				: inJinkenhi    :人件費
'*				: inJinkenhiRui :人件費累計
'*				: inTableNm     :勤怠ﾃﾞｰﾀ取得ﾃｰﾌﾞﾙ名
'*	戻り値		: True:成功,False:失敗
'*	備考		:
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'*				: Rev 14.6.11  土曜の単価時間設定が存在するかつ土曜が祝日かつその日に応援に出たかつ応援表示あり（表示２）の場合に単価１～４時間が正しく表示されない by tamura
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  　　　　　　: Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'************************************************************************
Dim xSql
Dim xSql1
Dim xCnt
Dim agintCnt       '応援以外の勤怠のﾚｺｰﾄﾞ数
Dim agstrTbl()     '応援以外の勤怠のﾚｺｰﾄﾞ
Dim agintOuenCnt   '各勤怠に該当する応援ﾃﾞｰﾀ数
Dim agstrOuenTbl() '各勤怠に該当する応援ﾃﾞｰﾀ
Dim xIndex
Dim xSPIndex
Dim xUpdFlg
Dim xDelFlg
Dim xOuenJitudo
Dim xSatFlg        '出勤日数更新の為のﾌﾗｸﾞ(土曜)
Dim xSunFlg        '出勤日数更新の為のﾌﾗｸﾞ(日祝) 
Dim xSp1Flg        '出勤日数更新の為のﾌﾗｸﾞ(SP1) 
Dim xSp2Flg        '出勤日数更新の為のﾌﾗｸﾞ(SP2) 
Dim xSp3Flg        '出勤日数更新の為のﾌﾗｸﾞ(SP3) 


On Error Resume Next
	
	afUpdWorkOuen = False
	xDelFlg = False
		
	'**①出力されたSTB_勤怠集計表_従業員ﾃﾞｰﾀを取得**
	xSql = "SELECT  [適用区分],[実労働時間],[単価1時間],[単価2時間],[単価3時間],[単価4時間],[人件費],[人件費累計], "
	xSql = xSql & " (ISNULL([単価1時間],0) + ISNULL([単価2時間],0) + ISNULL([単価3時間],0) + ISNULL([単価4時間],0)) AS 単価時間集計, "
	xSql = xSql & " ISNULL([出勤日数],0),ISNULL([有休日数],0),ISNULL([欠勤日数],0) "
	xSql = xSql & " FROM STB_勤怠集計表_従業員 "
	xSql = xSql & " WHERE "
	xSql = xSql & " [SESSIONID] = '" & apstrSessionId & "' AND "
	xSql = xSql & " [作成日時]  = '" & apstrDateTime & "' AND "
	xSql = xSql & " [サーバー名]= '" & apstrServerName & "' AND "
	xSql = xSql & " [企業CD]    = " & apintKigyoCd & " AND "
	xSql = xSql & " [店舗CD]    = " & inTenpCd & " AND "
	xSql = xSql & " [部署CD]    = " & inBusyoCd & " AND "
	xSql = xSql & " [社員CD]    = " & inSyainCd & " AND "
	xSql = xSql & " [適用区分]  <> 6 "
	xSql = xSql & " ORDER BY [適用区分] DESC "
	Call asOutputDebugModeSqlLogTxt("afUpdWorkOuen(crw.asp)", xSql)
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql,agintCnt,agstrTbl,false)
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			afUpdWorkOuen = True
			Exit Function
		Case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afUpdWorkOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
			Exit Function
	End Select
	
	'**②B_応援Fから基本～SP3に該当する集計データを抽出する**
	For xIndex = 0 To agintCnt-1
	    
	    xUpdFlg = False
	    If agstrTbl(0,xIndex) <> "0" Then
			xSql = "SELECT "
			xSql = xSql & "  ISNULL(SUM(B_応援F.実労働時間),0) AS 実労働時間"
			xSql = xSql & " ,ISNULL(SUM(B_応援F.単価1時間),0) AS 単価1時間"
			xSql = xSql & " ,ISNULL(SUM(B_応援F.単価2時間),0) AS 単価2時間"
			xSql = xSql & " ,ISNULL(SUM(B_応援F.単価3時間),0) AS 単価3時間"
			xSql = xSql & " ,ISNULL(SUM(B_応援F.単価4時間),0) AS 単価4時間"
			xSql = xSql & " ,ISNULL(SUM(B_応援F.人件費),0)"
			xSql = xSql & " FROM B_応援F "
			xSql = xSql & " LEFT JOIN M_祝祭日"
			xSql = xSql & "   ON M_祝祭日.年月日 = B_応援F.年月日 "
			xSql = xSql & " WHERE B_応援F.企業CD = " & apintKigyoCd
			xSql = xSql & "   AND B_応援F.店舗CD <> " & inTenpCd
			xSql = xSql & "   AND B_応援F.社員CD = " & inSyainCd
			xSql = xSql & "   AND ( B_応援F.年月日 BETWEEN '" & xOuenDate(KIHON,DATE_FROM) & "' AND '" & xOuenDate(KIHON,DATE_TO) & "')"
			xSql = xSql & "   AND B_応援F.実労働時間 > 0 "
	    
			Select Case agstrTbl(0,xIndex)			
				Case "1"
					xSql = xSql & "   AND DATEPART(WEEKDAY, B_応援F.年月日) = 7 "					
					xSql = xSql & "   AND M_祝祭日.年月日 IS NULL "
					'Rev 14.6.11_sta tamura コメント化 何のためのフラグかわからない
					'If xSunFlg = True Then
					'    xSql = xSql & "         AND (M_祝祭日.年月日 IS NULL "
					'    xSql = xSql & "         AND DATEPART(WEEKDAY, B_応援F.年月日) <> 1 )"
					'End If
					'Rev 14.6.11_end
					For xSPIndex = 1 To 3 
						If xOuenDate(xSPIndex,DATE_FROM) <> "" Then
							xSql = xSql & "   AND (B_応援F.年月日 NOT BETWEEN '" & xOuenDate(xSPIndex,DATE_FROM) & "' AND '" & xOuenDate(xSPIndex,DATE_TO) & "') "
						End If
					Next
				Case "2"
					xSql = xSql & "   AND (M_祝祭日.年月日 IS NOT NULL "
					xSql = xSql & "        OR DATEPART(WEEKDAY, B_応援F.年月日) = 1 )"
					For xSPIndex = 1 To 3 
						If xOuenDate(xSPIndex,DATE_FROM) <> "" Then
							xSql = xSql & "   AND (B_応援F.年月日 NOT BETWEEN '" & xOuenDate(xSPIndex,DATE_FROM) & "' AND '" & xOuenDate(xSPIndex,DATE_TO) & "') "
						End If
					Next
		            xSunFlg = False
				Case "3"
					xSql = xSql & "   AND ( B_応援F.年月日 BETWEEN '" & xOuenDate(SP1,DATE_FROM) & "' AND '" & xOuenDate(SP1,DATE_TO) & "') "
				Case "4"
					xSql = xSql & "   AND ( B_応援F.年月日 BETWEEN '" & xOuenDate(SP2,DATE_FROM) & "' AND '" & xOuenDate(SP2,DATE_TO) & "') "
				Case "5"
					xSql = xSql & "   AND ( B_応援F.年月日 BETWEEN '" & xOuenDate(SP3,DATE_FROM) & "' AND '" & xOuenDate(SP3,DATE_TO) & "') "
			End Select
		
			Select Case agstrTbl(0,xIndex)			
				Case "1", "2", "3", "4", "5"
					'SQL実行
					Select Case cfMkArraySearchData(xSql,agintOuenCnt,agstrOuenTbl,false)
						Case SQL_SUCCESS
						    If agstrOuenTbl(0,0) <> "" Then
								inOuenTan1 = Ccur(inOuenTan1)-Ccur(agstrOuenTbl(1,0))
								inOuenTan2 = Ccur(inOuenTan2)-Ccur(agstrOuenTbl(2,0))
								inOuenTan3 = Ccur(inOuenTan3)-Ccur(agstrOuenTbl(3,0))
								inOuenTan4 = Ccur(inOuenTan4)-Ccur(agstrOuenTbl(4,0))
								xUpdFlg = True
							End If
						Case SQL_NG
						'エラー
							Call csOutputLogTxt(err.number, "afUpdWorkOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
							Exit Function
					End Select
			End Select
		Else
			xUpdFlg = True
		End If
		
		If xUpdFlg = True Then
		    Select Case agstrTbl(0,xIndex)
		    Case "0"
		        '**③-1該当適用区分の実労働時間>0,もしくは有休>0,もしくは欠勤>0のとき更新処理
		    	If Ccur(agstrTbl(8,xIndex)) > 0 Or CLng(agstrTbl(10,xIndex)) > 0 Or CLng(agstrTbl(11,xIndex)) > 0 Then
					xSql = "UPDATE [STB_勤怠集計表_従業員] SET "
					If agstrTbl(2,xIndex) <> "" Then
						xSql = xSql & "[単価1時間] =" & (Ccur(agstrTbl(2,xIndex))-Ccur(inOuenTan1))
					End If
					If agstrTbl(3,xIndex) <> "" Then
						xSql = xSql & ",[単価2時間] =" & (Ccur(agstrTbl(3,xIndex))-Ccur(inOuenTan2))
					End If
					If agstrTbl(4,xIndex) <> "" Then
						xSql = xSql & ",[単価3時間] =" & (Ccur(agstrTbl(4,xIndex))-Ccur(inOuenTan3)) 
					End If
					If agstrTbl(5,xIndex) <> "" Then
						xSql = xSql & ",[単価4時間] =" & (Ccur(agstrTbl(5,xIndex))-Ccur(inOuenTan4)) 
					End If
					xSql = xSql & " WHERE "
					xSql = xSql & " [SESSIONID] = '" & apstrSessionId & "' AND "
					xSql = xSql & " [作成日時]  = '" & apstrDateTime & "' AND "
					xSql = xSql & " [サーバー名]= '" & apstrServerName & "' AND "
					xSql = xSql & " [企業CD]    = " & apintKigyoCd & " AND "
					xSql = xSql & " [店舗CD]    = " & inTenpCd & " AND "
					xSql = xSql & " [部署CD]    = " & inBusyoCd & " AND "
					xSql = xSql & " [社員CD]    = " & inSyainCd & " AND "
					xSql = xSql & " [適用区分]  = " & agstrTbl(0,xIndex)
					
					objConn.execute xSql,xCnt
									
					'エラー
					If err<>0 Then
						Call csOutputLogTxt(err.number, "afUpdWorkOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
						Exit Function
					End If
				End If
							
			Case Else
				'**③-1該当適用区分の実労働時間>0もしくは有休>0,もしくは欠勤>0のとき更新処理
				If Ccur(agstrTbl(8,xIndex)) > 0 Or CLng(agstrTbl(10,xIndex)) > 0 Or CLng(agstrTbl(11,xIndex)) > 0 Then
					xSql = "UPDATE [STB_勤怠集計表_従業員] SET "				
					If agstrTbl(2,xIndex) <> "" Then
						xSql = xSql & "[単価1時間] =" & (Ccur(agstrTbl(2,xIndex))-Ccur(agstrOuenTbl(1,0))) 
					End If
					If agstrTbl(3,xIndex) <> "" Then
						xSql = xSql & ",[単価2時間] =" & (Ccur(agstrTbl(3,xIndex))-Ccur(agstrOuenTbl(2,0))) 
					End If
					If agstrTbl(4,xIndex) <> "" Then
						xSql = xSql & ",[単価3時間] =" & (Ccur(agstrTbl(4,xIndex))-Ccur(agstrOuenTbl(3,0))) 
					End If
					If agstrTbl(5,xIndex) <> "" Then
						xSql = xSql & ",[単価4時間] =" & (Ccur(agstrTbl(5,xIndex))-Ccur(agstrOuenTbl(4,0))) 
					End If
					xSql = xSql & "WHERE "
					xSql = xSql & "[SESSIONID] = '" & apstrSessionId & "' AND "
					xSql = xSql & "[作成日時]  = '" & apstrDateTime & "' AND "
					xSql = xSql & "[サーバー名]= '" & apstrServerName & "' AND "
					xSql = xSql & "[企業CD]    = " & apintKigyoCd & " AND "
					xSql = xSql & "[店舗CD]    = " & inTenpCd & " AND "
					xSql = xSql & "[部署CD]    = " & inBusyoCd & " AND "
					xSql = xSql & "[社員CD]    = " & inSyainCd & " AND "
					xSql = xSql & "[適用区分]  = " & agstrTbl(0,xIndex)
					
					objConn.execute xSql,xCnt
									
					'エラー
					If err<>0 Then
						Call csOutputLogTxt(err.number, "afUpdWorkOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
						Exit Function
					End If
				End If
			End Select
	

		End If
		
	Next
	
	'**④実労働時間,人件費,人件費累計の更新**
	xSql1 = "UPDATE [STB_勤怠集計表_従業員] SET "
	xSql1= xSql1 & "[実労働時間] =" & (Ccur(inJitudo)-Ccur(inOuenJitudo)) 
	If agstrTbl(6,0) <> "" Then
		xSql1 = xSql1 & ",[人件費] =" & (Ccur(agstrTbl(6,0))-Ccur(inJinkenhi)) 
	End If
	If agstrTbl(7,0) <> "" Then
		xSql1 = xSql1 & ",[人件費累計] =" & (Ccur(agstrTbl(7,0))-Ccur(inJinkenhiRui)) 
	End If
	xSql1 = xSql1 & " WHERE "
	xSql1 = xSql1 & " [SESSIONID] = '" & apstrSessionId & "' AND "
	xSql1 = xSql1 & " [作成日時]  = '" & apstrDateTime & "' AND "
	xSql1 = xSql1 & " [サーバー名]= '" & apstrServerName & "' AND "
	xSql1 = xSql1 & " [企業CD]    = " & apintKigyoCd & " AND "
	xSql1 = xSql1 & " [店舗CD]    = " & inTenpCd & " AND "
	xSql1 = xSql1 & " [部署CD]    = " & inBusyoCd & " AND "
	xSql1 = xSql1 & " [社員CD]    = " & inSyainCd & " AND "
	xSql1 = xSql1 & " [適用区分]  = " & agstrTbl(0,agintCnt-1)
	
	objConn.execute xSql1,xCnt
							
	'エラー
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afUpdWorkOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
		Exit Function
	End If
	
	
	'**⑤削除が実行された場合、出力行NOを更新**
	If xDelFlg = True Then
		
		xSql = "UPDATE  [STB_勤怠集計表_従業員] SET "
		xSql = xSql & " [出力行№] = 0 "
		xSql = xSql & " WHERE [出力行№] = "
		xSql = xSql & " (SELECT MIN([出力行№]) "
		xSql = xSql & " FROM [STB_勤怠集計表_従業員] "
		xSql = xSql & " WHERE "
		xSql = xSql & " [SESSIONID] = '" & apstrSessionId & "' AND "
		xSql = xSql & " [作成日時]  = '" & apstrDateTime & "' AND "
		xSql = xSql & " [サーバー名]= '" & apstrServerName & "' AND "
		xSql = xSql & " [企業CD]    = " & apintKigyoCd & " AND "
		xSql = xSql & " [店舗CD]    = " & inTenpCd & " AND "
		xSql = xSql & " [部署CD]    = " & inBusyoCd & " AND "
		xSql = xSql & " [社員CD]    = " & inSyainCd & ") AND "
		xSql = xSql & " [SESSIONID] = '" & apstrSessionId & "' AND "
		xSql = xSql & " [作成日時]  = '" & apstrDateTime & "' AND "
		xSql = xSql & " [サーバー名]= '" & apstrServerName & "' AND "
		xSql = xSql & " [企業CD]    = " & apintKigyoCd & " AND "
		xSql = xSql & " [店舗CD]    = " & inTenpCd & " AND "
		xSql = xSql & " [部署CD]    = " & inBusyoCd & " AND "
		xSql = xSql & " [社員CD]    = " & inSyainCd
		
		objConn.execute xSql,xCnt
							
		'エラー
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afUpdWorkOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
			Exit Function
		End If
	End If
		
	If inTableNm = "B_勤怠F" Then
		xSatFlg = False
		xSunFlg = False
		xSp1Flg = False
		xSp2Flg = False
		xSp3Flg = False
		For xIndex = 0 To agintCnt-1
			
			'**⑥B_応援Fから基本～SP3に該当するデータを抽出する**
			xUpdFlg = False
			xSql = "SELECT SUM(更新.出勤日数)"
			xSql = xSql & " FROM (SELECT B_応援F.年月日 AS 年月日"
			xSql = xSql & "             ,CASE WHEN  SUM(B_応援F.実労働時間) = B_勤怠F.実労働時間 THEN -1 ELSE 0 END AS 出勤日数"
			xSql = xSql & "       FROM B_応援F"
			xSql = xSql & "       LEFT JOIN M_祝祭日"
			xSql = xSql & "         ON M_祝祭日.年月日 = B_応援F.年月日"
			xSql = xSql & "       LEFT JOIN B_勤怠F"
			xSql = xSql & "         ON B_応援F.企業CD = B_勤怠F.企業CD"
			xSql = xSql & "        AND B_勤怠F.店舗CD = " & inTenpCd
			xSql = xSql & "        AND B_勤怠F.部署CD = " & inBusyoCd
			xSql = xSql & "        AND B_応援F.社員CD = B_勤怠F.社員CD"
			xSql = xSql & "        AND B_応援F.年月日 = B_勤怠F.年月日 "
			xSql = xSql & "       WHERE B_応援F.企業CD = " & apintKigyoCd
			xSql = xSql & "         AND B_応援F.店舗CD <> " & inTenpCd
			xSql = xSql & "         AND B_応援F.社員CD = " & inSyainCd
			xSql = xSql & "         AND ( B_応援F.年月日 BETWEEN '" & xOuenDate(KIHON,DATE_FROM) & "' AND '" & xOuenDate(KIHON,DATE_TO) & "')"
			xSql = xSql & "         AND B_応援F.実労働時間 > 0 "
		    
			Select Case agstrTbl(0,xIndex)
				Case "0"
					If xSatFlg = True Then
					    xSql = xSql & "         AND DATEPART(WEEKDAY, B_応援F.年月日) <> 7 "
					End If
					If xSunFlg = True Then
					    xSql = xSql & "         AND (M_祝祭日.年月日 IS NULL "
					    xSql = xSql & "         AND DATEPART(WEEKDAY, B_応援F.年月日) <> 1 )"
					End If
					If xSp1Flg = True Then
						xSql = xSql & "         AND (B_応援F.年月日 NOT BETWEEN '" & xOuenDate(1,DATE_FROM) & "' AND '" & xOuenDate(1,DATE_TO) & "') "
					End If
					If xSp2Flg = True Then
						xSql = xSql & "         AND (B_応援F.年月日 NOT BETWEEN '" & xOuenDate(2,DATE_FROM) & "' AND '" & xOuenDate(2,DATE_TO) & "') "
					End If
					If xSp3Flg = True Then
						xSql = xSql & "         AND (B_応援F.年月日 NOT BETWEEN '" & xOuenDate(3,DATE_FROM) & "' AND '" & xOuenDate(3,DATE_TO) & "') "
					End If
				Case "1"
					xSql = xSql & "         AND DATEPART(WEEKDAY, B_応援F.年月日) = 7 "
					If xSunFlg = True Then
					    xSql = xSql & "         AND (M_祝祭日.年月日 IS NULL "
					    xSql = xSql & "         AND DATEPART(WEEKDAY, B_応援F.年月日) <> 1 )"
					End If
					For xSPIndex = 1 To 3 
						If xOuenDate(xSPIndex,DATE_FROM) <> "" Then
							xSql = xSql & "         AND (B_応援F.年月日 NOT BETWEEN '" & xOuenDate(xSPIndex,DATE_FROM) & "' AND '" & xOuenDate(xSPIndex,DATE_TO) & "') "
						End If
					Next
					xSatFlg = True
				Case "2"
					xSql = xSql & "         AND (M_祝祭日.年月日 IS NOT NULL "
					xSql = xSql & "              OR DATEPART(WEEKDAY, B_応援F.年月日) = 1 )"
					For xSPIndex = 1 To 3 
						If xOuenDate(xSPIndex,DATE_FROM) <> "" Then
							xSql = xSql & "         AND (B_応援F.年月日 NOT BETWEEN '" & xOuenDate(xSPIndex,DATE_FROM) & "' AND '" & xOuenDate(xSPIndex,DATE_TO) & "') "
						End If
					Next
					xSunFlg = True
				Case "3"
					xSql = xSql & "         AND ( B_応援F.年月日 BETWEEN '" & xOuenDate(SP1,DATE_FROM) & "' AND '" & xOuenDate(SP1,DATE_TO) & "') "
					xSp1Flg = True
				Case "4"
					xSql = xSql & "         AND ( B_応援F.年月日 BETWEEN '" & xOuenDate(SP2,DATE_FROM) & "' AND '" & xOuenDate(SP2,DATE_TO) & "') "
					xSp2Flg = True
				Case "5"
					xSql = xSql & "         AND ( B_応援F.年月日 BETWEEN '" & xOuenDate(SP3,DATE_FROM) & "' AND '" & xOuenDate(SP3,DATE_TO) & "') "
					xSp3Flg = True	
			End Select			
			xSql = xSql & "       GROUP BY B_応援F.年月日,B_勤怠F.実労働時間) 更新"

			'SQL実行
			Select Case cfMkArraySearchData(xSql,agintOuenCnt,agstrOuenTbl,false)
			Case SQL_SUCCESS
			    If agstrOuenTbl(0,0) <> "" And agstrOuenTbl(0,0) <> "0" Then
					xUpdFlg = True
				End If
			Case SQL_NG
			'エラー
				Call csOutputLogTxt(err.number, "afUpdWorkOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
				Exit Function
			End Select

			If apintOuenHyoji = "1" Then
				'**⑦B_応援F.実労働時間=B_勤怠F.実労働時間のとき、勤怠側の出勤日数を更新**
				If xUpdFlg = True Then
					xSql = "UPDATE [STB_勤怠集計表_従業員] SET "
					xSql = xSql & "[出勤日数] = " & CLng(agstrTbl(9,xIndex)) + CLng(agstrOuenTbl(0,0))
					xSql = xSql & " WHERE "
					xSql = xSql & " [SESSIONID] = '" & apstrSessionId & "' AND "
					xSql = xSql & " [作成日時]  = '" & apstrDateTime & "' AND "
					xSql = xSql & " [サーバー名]= '" & apstrServerName & "' AND "
					xSql = xSql & " [企業CD]    = " & apintKigyoCd & " AND "
					xSql = xSql & " [店舗CD]    = " & inTenpCd & " AND "
					xSql = xSql & " [部署CD]    = " & inBusyoCd & " AND "
					xSql = xSql & " [社員CD]    = " & inSyainCd & " AND "
					xSql = xSql & " [適用区分]  = " & agstrTbl(0,xIndex)
					
					objConn.execute xSql,xCnt
									
					'エラー
					If err<>0 Then
						Call csOutputLogTxt(err.number, "afUpdWorkOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
						Exit Function
					End If
				End If
			End If
		Next
	End If
	
	If apintFormatFlg <> "0" Then
		If Not afUpdateItem(inTenpCd,inSyainCd,inBusyoCd,0) Then
			Exit Function
		End If
	End If
	
	
		
	afUpdWorkOuen = True
	
End Function
%>

<%
Function afoutWorkOuen(inIdx,inSyainKbn)
'************************************************************************
'*	関数名		: Function afoutWorkOuen
'*	機能概要	: ワーク作成
'*	引数		: inIdx      :添字
'*				: inSyainKbn :社員区分
'*	戻り値		: SQL_NG        :ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*				: SQL_DATA_NONE :ﾃﾞｰﾀ無し
'*				: SQL_SUCCESS   :成功
'*	備考		: 
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'*  　　　　　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*				: Rev 15.12.16 応援人件費と応援交通費を分けて使用  by tamura
'*              : Rev 16.11.18 勤怠集計表 応援入りの月度集計において、PAの締日を見ていない不具合を修正 by 末永
'************************************************************************
Dim xSql
Dim xIdx
Dim xCnt
Dim xData()
'編集用
Dim xSyainCd			'社員コード
Dim xSyainNm			'社員名称
Dim xSyainKbn			'社員区分
Dim xJitudo				'実働時間計
Dim xJinkenhi			'人件費
Dim xJinkenhiRui		'人件費累計
Dim xBusyoCd			'部署CD
Dim xBusyoNm			'部署名称
Dim xKanriKubunCd		'管理区分CD
Dim xKanriKubunNm		'管理区分名称
Dim xOuenDateFr			'日付Fr
Dim xOuenDateTo			'日付To
Dim xOuenJitudo			'B_応援F.実労働時間
Dim xOuenTan1			'B_応援F.単価1時間
Dim xOuenTan2			'B_応援F.単価2時間
Dim xOuenTan3			'B_応援F.単価3時間
Dim xOuenTan4			'B_応援F.単価4時間
Dim xOuenJinkenhi		'B_応援F.人件費
Dim xOuenJinkenhiRui	'応援Fの人件費累計
Dim xOuenKoutuhiRui		'応援Fの交通費累計
Dim xOuenNisu			'応援回数
Dim xOuenTempoCd		'応援元店舗CD
Dim xOuenTempoNm		'応援元店舗名称
Dim agintOuenCnt
Dim agstrOuenTbl()
Dim xOuenKoutuhi
Dim xRuikeiKingakuFg
Dim xWarningKbn
Dim xOuenWarningGak

On Error Resume Next

	afoutWorkOuen = SQL_NG

	
    '**応援入りﾃﾞｰﾀ取得**	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " B_応援F.社員CD"
	xSql = xSql & ",M_社員.氏名"
	xSql = xSql & ",M_社員.社員区分"
	xSql = xSql & ",B_応援F.部署CD AS 部署CD, M_部署.部署名称 AS 部署名称"
	xSql = xSql & ",ISNULL(M_社員.管理区分, 0) AS 管理区分CD, ISNULL(M_管理区分.管理区分名称, '') AS 管理区分名称 "
	xSql = xSql & ",SUM(ISNULL(B_応援F.実労働時間,0)) AS 実労働時間応援"			
	xSql = xSql & ",SUM(ISNULL(B_応援F.単価1時間,0)) AS 単価1時間応援"			
	xSql = xSql & ",SUM(ISNULL(B_応援F.単価2時間,0)) AS 単価2時間応援"			
	xSql = xSql & ",SUM(ISNULL(B_応援F.単価3時間,0)) AS 単価3時間応援"			
	xSql = xSql & ",SUM(ISNULL(B_応援F.単価4時間,0)) AS 単価4時間応援"				
	xSql = xSql & ",COUNT(DISTINCT B_応援F.年月日) AS 出勤日数応援"
	xSql = xSql & ",SUM(ISNULL(B_応援F.人件費,0)) AS 人件費応援 "
	xSql = xSql & ",M_店舗.店舗CD "
	xSql = xSql & ",M_店舗.店舗名称 "
	xSql = xSql & ",SUM(CASE WHEN B_応援F.交通費支払元 = 0 THEN 0 ELSE ISNULL(B_応援F.応援交通費,0) END) AS 応援交通費"
	xSql = xSql & ",M_社員.人件費警告金額_万円"
	xSql = xSql & " FROM B_応援F "
	
	If CLng(apintHyoujiSyozoku) = 0 Then
		'現所属が選択されてい場合
		xSql = xSql & " LEFT JOIN (SELECT 企業CD, 社員CD, 氏名, 社員区分, 管理区分, 管理区分2, 管理区分3, 人件費警告金額_万円 "
		xSql = xSql & "                 , CASE WHEN 新店舗開始日 IS NULL OR 新店舗開始日 = '9999/99/99' OR 新店舗開始日 > '" & Format(now, "yyyy/mm/dd") & "' "
		xSql = xSql & "                        THEN 部署CD ELSE 新部署CD END AS 部署CD "
		xSql = xSql & "                 , CASE WHEN 新店舗開始日 IS NULL OR 新店舗開始日 = '9999/99/99' OR 新店舗開始日 > '" & Format(now, "yyyy/mm/dd") & "' "
		xSql = xSql & "                        THEN 店舗CD ELSE 新店舗CD END AS 店舗CD "
		xSql = xSql & "            FROM M_社員) AS M_社員"
	Else
		'実績入力が選択されている場合
		xSql = xSql & " LEFT JOIN M_社員"
	End If
	
	xSql = xSql & "   ON B_応援F.企業CD = M_社員.企業CD"
	xSql = xSql & "  AND B_応援F.社員CD = M_社員.社員CD"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,社員CD"
	xSql = xSql & "                 , CASE WHEN 新店舗開始日 IS NULL OR 新店舗開始日 = '9999/99/99' OR 新店舗開始日 > '" & Format(now, "yyyy/mm/dd") & "' "
	xSql = xSql & "                        THEN 店舗CD ELSE 新店舗CD END AS 店舗CD "
	xSql = xSql & "            FROM M_社員) AS 応援元社員情報"
	xSql = xSql & "   ON B_応援F.企業CD = 応援元社員情報.企業CD"
	xSql = xSql & "  AND B_応援F.社員CD = 応援元社員情報.社員CD"
	xSql = xSql & " LEFT JOIN M_店舗"
	xSql = xSql & "   ON M_店舗.企業CD = 応援元社員情報.企業CD"
	xSql = xSql & "  AND M_店舗.店舗CD = 応援元社員情報.店舗CD"
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_部署"
	xSql = xSql & "            WHERE 企業CD = " & apintKigyoCd & ") AS M_部署"
	xSql = xSql & "   ON B_応援F.企業CD = M_部署.企業CD"
	xSql = xSql & "  AND B_応援F.部署CD = M_部署.部署CD"
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_管理区分"
	xSql = xSql & "            WHERE 企業CD = " & apintKigyoCd & ") AS M_管理区分"
	xSql = xSql & "   ON B_応援F.企業CD = M_管理区分.企業CD"
	xSql = xSql & "  AND M_社員.管理区分 = M_管理区分.管理区分CD"
	xSql = xSql & " LEFT JOIN B_勤怠F"
	xSql = xSql & "   ON B_応援F.企業CD = B_勤怠F.企業CD"
	xSql = xSql & "  AND B_応援F.社員CD = B_勤怠F.社員CD"
	xSql = xSql & "  AND B_応援F.年月日 = B_勤怠F.年月日"
	xSql = xSql & " WHERE B_応援F.企業CD = " & apintKigyoCd
	xSql = xSql & "   AND B_応援F.店舗CD = " & apTenpTb(T_COL_TENP_CD,inIdx)
    xSql = xSql & "   AND B_勤怠F.店舗CD <> " & apTenpTb(T_COL_TENP_CD,inIdx)
	'社員区分
	If inSyainKbn = 0 Then
		xSql = xSql & "  AND M_社員.社員区分 = 0" 
	ElseIf inSyainKbn = 1 Then
		xSql = xSql & "  AND M_社員.社員区分 > 0"
	End If
	'部署
	If cstr(Trim(apintBusyoCd)) <> "0" Then
		xSql = xSql & "  AND RIGHT('00000000' + CONVERT(VARCHAR,B_応援F.企業CD),8) + RIGHT('0000' + CONVERT(VARCHAR,B_応援F.部署CD),4) IN (" & apintBusyoCd & ") "
	End If
	' 管理区分
	If apintKanriKubunJyoken = "0" Then
		If apintKanriKubunCd <> 0 Then
			xSql = xSql & " AND (M_社員.管理区分 IN (" & apintKanriKubunCd & ") OR M_社員.管理区分2 IN (" & apintKanriKubunCd & ") OR M_社員.管理区分3 IN (" & apintKanriKubunCd & "))"
		End If
	Else
		If Request("selKanriKbn1") <> "" Then
			xSql = xSql & " AND ((M_社員.管理区分 = " & CLng(Request("selKanriKbn1")) & " OR M_社員.管理区分2 = " & CLng(Request("selKanriKbn1")) & " OR M_社員.管理区分3 =" & CLng(Request("selKanriKbn1")) & ")"
		End If
		If Request("selKanriKbn2") <> "" Then
			If Request("selKanriKbn1") = "" Then
				xSql = xSql & " AND (("
			Else
				xSql = xSql & " AND ("
			End If	
			xSql = xSql & "M_社員.管理区分 = " & CLng(Request("selKanriKbn2")) & " OR M_社員.管理区分2 = " & CLng(Request("selKanriKbn2")) & " OR M_社員.管理区分3 =" & CLng(Request("selKanriKbn2")) & ")"
		End If
		If Request("selKanriKbn3") <> "" Then
			If Request("selKanriKbn1") = "" And Request("selKanriKbn2") = "" Then
				xSql = xSql & " AND (("
			Else
				xSql = xSql & " AND ("
			End If
				xSql = xSql & " M_社員.管理区分 = " & CLng(Request("selKanriKbn3")) & " OR M_社員.管理区分2 = " & CLng(Request("selKanriKbn3")) & " OR M_社員.管理区分3 =" & CLng(Request("selKanriKbn3")) & ")"
		End If
		If apintKanriKubunCd <> "" Then
			xSql = xSql & ")"
		End If
	End If
			
	'対象月度の日付範囲
	If apintHizukePhase = 0 Then
        xSql = xSql & "  AND B_応援F.年月日 BETWEEN "
        xSql = xSql & "         CASE WHEN M_社員.社員区分 = 0 THEN '" & apstrDateF & "' ELSE '" & apstrDateFPA & "' END "
        xSql = xSql & "     AND CASE WHEN M_社員.社員区分 = 0 THEN '" & apstrDateT & "' ELSE '" & apstrDateTPA & "' END "
    Else
		xOuenDateFr = apstrHizuke_Start
		xOuenDateTo = apstrHizuke_End
        xSql = xSql & "  AND B_応援F.年月日 BETWEEN '" & xOuenDateFr & "' AND '" & xOuenDateTo & "'"
    End If
    

    '警告設定
    If apIntKeikoku = 0 	Then		
        xSql = xSql & " AND   M_社員.人件費警告金額_万円 > 0 "
    End If													
    
	xSql = xSql & " GROUP BY "
	xSql = xSql & "  B_応援F.社員CD "
	xSql = xSql & ", M_社員.氏名 "
	xSql = xSql & ", M_社員.社員区分 "
	xSql = xSql & ", B_応援F.店舗CD "
	xSql = xSql & ", M_社員.管理区分 "
	xSql = xSql & ", M_管理区分.管理区分名称 "
	xSql = xSql & ", M_店舗.店舗CD "
	xSql = xSql & ", M_店舗.店舗名称 "
    xSql = xSql & ", B_応援F.部署CD"	
    xSql = xSql & ", M_部署.部署名称"
	xSql = xSql & ", M_社員.人件費警告金額_万円 "
	xSql = xSql & " ORDER BY"
	xSql = xSql & " B_応援F.社員CD,部署CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql,agintOuenCnt,agstrOuenTbl,false)
		Case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afoutWorkOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
			Exit Function
		Case SQL_DATA_NONE
		'該当データなし 
			afoutWorkOuen = SQL_DATA_NONE
			Exit Function
	End Select
	
	For apWorkIdx = 0 To agintOuenCnt - 1 
				
		xSyainCd		= agstrOuenTbl(0,apWorkIdx)		'社員コード
		xSyainNm		= agstrOuenTbl(1,apWorkIdx)		'社員名称
		xSyainKbn		= agstrOuenTbl(2,apWorkIdx)		'社員区分
		xBusyoCd		= agstrOuenTbl(3, apWorkIdx)	'部署CD
		xBusyoNm		= agstrOuenTbl(4, apWorkIdx)	'部署名称
		xKanriKubunCd	= agstrOuenTbl(5,apWorkIdx)		'管理区分CD
		xKanriKubunNm	= agstrOuenTbl(6,apWorkIdx)		'管理区分名称
		xOuenJitudo		= agstrOuenTbl(7,apWorkIdx)		'B_応援F.実労働時間
		xOuenTan1		= agstrOuenTbl(8,apWorkIdx)		'B_応援F.単価1時間
		xOuenTan2		= agstrOuenTbl(9,apWorkIdx)		'B_応援F.単価2時間
		xOuenTan3		= agstrOuenTbl(10,apWorkIdx)	'B_応援F.単価3時間
		xOuenTan4		= agstrOuenTbl(11,apWorkIdx)	'B_応援F.単価4時間
		xOuenNisu		= agstrOuenTbl(12, apWorkIdx)	'出勤日数応援
		xOuenJinkenhi	= agstrOuenTbl(13,apWorkIdx)	'B_応援F.人件費
		xOuenTempoCd	= agstrOuenTbl(14, apWorkIdx)	'応援元店舗CD
		xOuenTempoNm	= agstrOuenTbl(15, apWorkIdx)	'応援元店舗名称
		xOuenKoutuhi    = agstrOuenTbl(16, apWorkIdx)	'応援交通費
		xOuenWarningGak = agstrOuenTbl(17, apWorkIdx)	'警告設定金額
        xWarningKbn     = 0

	    If CLng(xOuenWarningGak) > 0 Then
            xWarningKbn     = 1
	    End If
		
		'Rev 14.7.10 edit
		'If Clng(xOuenJitudo) > 0 Then
		If xOuenJitudo > 0 Then			
			'**応援人件費累計取得**
			Call asGetJinkenhikeiOuen(apintKigyoCd,apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,2,xOuenJinkenhiRui,xOuenKoutuhiRui)
			If xOuenJinkenhiRui = "" Then
				Exit Function
			End If

            '人件費累計金額での判定
            xRuikeiKingakuFg = 0
            If (apstrRuikeiKingakuFrom2 > xOuenJinkenhiRui) OR (apstrRuikeiKingakuTo2 < xOuenJinkenhiRui) Then
                xRuikeiKingakuFg = 1   '対象外
            END IF
	
			'給与区分の取得
			If Not afGetSyain(xSyainCd) Then
				Exit Function
			End If
			'給与区分に応じて人件費表示を設定(ただし、本部ﾛｸﾞｲﾝ時は必ず人件費表示する)
			If apintTenpoKbn = "0" Then
				Select Case CLng(apIntKyuyoKbn)
					Case 0
						xJinkenhiHyoji = apTenpTb(T_COL_HYOJI_GEKKYU,inIdx)
					Case 1
						xJinkenhiHyoji = apTenpTb(T_COL_HYOJI_NIKKYU,inIdx)
					Case 2
						xJinkenhiHyoji = apTenpTb(T_COL_HYOJI_JIKKYU,inIdx)
				End Select
			Else
				xJinkenhiHyoji = 1
			End If

            If xRuikeiKingakuFg = 0 Then			
			    '**応援ﾃﾞｰﾀﾜｰｸ作成及び実労働時間更新処理**
			    If afInsWorkOuen(apTenpTb(T_COL_TENP_CD,inIdx),apTenpTb(T_COL_TENP_NM,inIdx), _
					    xSyainCd,xSyainNm,xSyainKbn,xJitudo,xOuenJitudo,xOuenTan1,xOuenTan2,xOuenTan3,xOuenTan4,_
					    xOuenNisu,xOuenJinkenhi,xOuenJinkenhiRui,xOuenTempoCd,xOuenTempoNm, _
					    xBusyoCd,xBusyoNm,xKanriKubunCd,xKanriKubunNm,2,"",xJinkenhiHyoji,xWarningKbn,xOuenKoutuhi,xOuenKoutuhiRui) = False Then
				    Exit Function
			    End If
			    If apintFormatFlg <> "0" Then
				    If Not afUpdateItem(apTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,xBusyoCd,1) Then
					    Exit Function
					End If
				End If
			End If
        End If		
	Next
	
	afoutWorkOuen = SQL_SUCCESS
	
End Function
%>

<%
Function afgetTekiyoNm(inKbn)
'************************************************************************
'*	関数名		: afgetTekiyoNm
'*	機能概要	: 適用名を戻す
'*	引数		: inKbn:適用区分
'*	戻り値		: 適用名
'*	備考		:
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'************************************************************************
	
	Select Case inKbn
		Case "0"
			afgetTekiyoNm = "基本"
		Case "1"
			afgetTekiyoNm = "土曜"
		Case "2"
			afgetTekiyoNm = "日祝"
		Case "3"
			afgetTekiyoNm = "SP1"
		Case "4"
			afgetTekiyoNm = "SP2"
		Case "5"
			afgetTekiyoNm = "SP3"
		Case "6"
			afgetTekiyoNm = "応援"
	End Select
	
End Function
%>

<%
Function afgetSyaKbnNm(inKbn)
'************************************************************************
'*	関数名		: afgetSyaKbnNm
'*	機能概要	: 社員区分名を戻す
'*	引数		: inKbn:社員区分
'*	戻り値		: 適用名
'*	備考		:
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'************************************************************************
	
	Select Case inKbn
		Case "0"
			afgetSyaKbnNm = "社"
		Case "1"
			afgetSyaKbnNm = "P"
		Case "2"
			afgetSyaKbnNm = "A"
	End Select
	
End Function
%>

<%
Sub asSetArrCountName()
'************************************************************************
'*	関数名		: asSetArrCountName
'*	機能概要	: ｶｳﾝﾄ名称を配列に設定
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'************************************************************************
	Dim xIdx
	Dim xSize
	
	If IsEmpty(apArrCountName(0,0)) Then
		xSize = 0
		Redim apArrCountName(3,apintTenpTbCnt-1)
	Else
		xSize = Ubound(apArrCountName,2) + 1
		Redim Preserve apArrCountName(3,Ubound(apArrCountName,2) + apintTenpTbCnt)
	End If
	
	For xIdx = 0 To Ubound(apTenpTb,2)
		apArrCountName(0,xSize + xIdx) = Right("00000000" & Cstr(apTenpTb(T_COL_KIGYO_CD,xIdx)),8) & Right("0000" & Cstr(apTenpTb(T_COL_TENP_CD,xIdx)),4)
		apArrCountName(1,xSize + xIdx) = Cstr(apTenpTb(T_COL_COUNT1_NAME,xIdx))
		apArrCountName(2,xSize + xIdx) = Cstr(apTenpTb(T_COL_COUNT2_NAME,xIdx))
		apArrCountName(3,xSize + xIdx) = Cstr(apTenpTb(T_COL_COUNT3_NAME,xIdx))
	Next
	
End Sub
%>

<%
Function afSetTankaTime(inTempcd,inGyotaicd,byRef outTimeKbn(),byRef outTimeUp(),byRef outTimeDate(),byRef outTankaSet(),byRef outKihonKbn(),byRef outKihonUp(),byRef outTokuteiKbn()) 
'************************************************************************
'*	関数名		: Function afSetTankaTime()
'*	機能概要	: 単価時間１～４取得
'*	引数		: inTempcd				:店舗CD
'*				: inGyotaicd				:業態CD
'*				: outTimeKbn(0～5,0～3)	:単価設定区分
'*				: outTimeUp(0～5,0～3)	:Up幅
'*				: outTimeDate(0～5,0～3)	:特殊日付
'*				: outTankaSet:(0～5,0～3)	:単価設定判定
'*				: outKihonKbn(0～5)			:基本単価区分
'*				: outKihonUp(0～5)			:基本単価Up幅
'*				: outTokuteiKbn(0～5)		:特定単価ＵＰ区分
'*	戻り値		: True:成功 / False:失敗
'*	備考		:
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'*              : Rev 14.7.29   特定単価ＵＰ区分を追加  by 山内
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xIdx				'ｶｳﾝﾀ
Dim xIdx2				'ｶｳﾝﾀ

On Error Resume Next

    afSetTankaTime = False   '戻値初期化
	
	'変数の初期化
	For xIdx = 0 To 5
		For xIdx2 = 0 To 3
			outTimeKbn(xIdx,xIdx2)	= 1
			outTimeUp(xIdx,xIdx2)	= 0
			outTankaSet(xIdx,xIdx2)	= 0	'Off
		Next
		For xIdx2 = 0 To 1
			outTimeDate(xIdx,xIdx2) = ""
		Next
		outKihonKbn(xIdx)			= 1
		outKihonUp(xIdx)			= 0
		outTokuteiKbn(xIdx)			= 0
	Next
	
	'0:店舗検索、1:業態検索、2:企業検索
	For xIdx2 = 0 To 2
		For xIdx = 0 To apintTankaTimeCnt - 1 
			'------------------------------------
			'店舗・業態・企業一致データ検索
			'------------------------------------
			If (xIdx2 = 0 And Cstr(inTempcd) = Cstr(apTankaTime(COL_TENP,xIdx))) Or _
			   (xIdx2 = 1 And Cstr(inGyotaicd) = Cstr(apTankaTime(COL_GYOTAI,xIdx)) And Cstr(apTankaTime(COL_TENP,xIdx)) = "0") Or _ 
			   (xIdx2 = 2 And Cstr(apTankaTime(COL_GYOTAI,xIdx)) = "0" And Cstr(apTankaTime(COL_TENP,xIdx)) = "0") Then
				
				'単価設定判定
				If apTankaTime(COL_TIME_STA1,xIdx) <> "" Then
					outTankaSet(CLng(apTankaTime(COL_TEKIYOKBN,xIdx)),0) = 1	'On
				End If
				If apTankaTime(COL_TIME_STA2,xIdx) <> "" Then
					outTankaSet(CLng(apTankaTime(COL_TEKIYOKBN,xIdx)),1) = 1	'On
				End If
				If apTankaTime(COL_TIME_STA3,xIdx) <> "" Then
					outTankaSet(CLng(apTankaTime(COL_TEKIYOKBN,xIdx)),2) = 1	'On
				End If
				If apTankaTime(COL_TIME_STA4,xIdx) <> "" Then
					outTankaSet(CLng(apTankaTime(COL_TEKIYOKBN,xIdx)),3) = 1	'On
				End If
				
				'基本・土日・日祭日・ＳＰ３～１をｾｯﾄ
				outTimeKbn(CLng(apTankaTime(COL_TEKIYOKBN,xIdx)),0)	= apTankaTime(COL_TIME_KBN1,xIdx)
				outTimeKbn(CLng(apTankaTime(COL_TEKIYOKBN,xIdx)),1)	= apTankaTime(COL_TIME_KBN2,xIdx)
				outTimeKbn(CLng(apTankaTime(COL_TEKIYOKBN,xIdx)),2)	= apTankaTime(COL_TIME_KBN3,xIdx)
				outTimeKbn(CLng(apTankaTime(COL_TEKIYOKBN,xIdx)),3)	= apTankaTime(COL_TIME_KBN4,xIdx)
				outTimeUp(CLng(apTankaTime(COL_TEKIYOKBN,xIdx)),0)	= apTankaTime(COL_TIME_UP1,xIdx)
				outTimeUp(CLng(apTankaTime(COL_TEKIYOKBN,xIdx)),1)	= apTankaTime(COL_TIME_UP2,xIdx)
				outTimeUp(CLng(apTankaTime(COL_TEKIYOKBN,xIdx)),2)	= apTankaTime(COL_TIME_UP3,xIdx)
				outTimeUp(CLng(apTankaTime(COL_TEKIYOKBN,xIdx)),3)	= apTankaTime(COL_TIME_UP4,xIdx)
				outTimeDate(CLng(apTankaTime(COL_TEKIYOKBN,xIdx)),0)= apTankaTime(COL_DATE_S,xIdx)
				outTimeDate(CLng(apTankaTime(COL_TEKIYOKBN,xIdx)),1)= apTankaTime(COL_DATE_E,xIdx)
				outKihonKbn(CLng(apTankaTime(COL_TEKIYOKBN,xIdx)))	= apTankaTime(COL_KIHON_KBN,xIdx)
				outKihonUp(CLng(apTankaTime(COL_TEKIYOKBN,xIdx)))	= apTankaTime(COL_KIHON_UP,xIdx)
				outTokuteiKbn(CLng(apTankaTime(COL_TEKIYOKBN,xIdx)))= apTankaTime(COL_TOKUTEI_KBN,xIdx)
				
				'平日(平日設定が存在する事を前提とする。)
				If apTankaTime(COL_TEKIYOKBN,xIdx) = "0" Then
					afSetTankaTime = True   '戻値初期化
					Exit Function
				End If
			End If
		Next
	Next
	
	afSetTankaTime = True	'戻値初期化
	outTankaSet(0,0) = 1	'単価が全く設定されていない場合

End Function
%>

<%
Function afGetTankaTime() 
'************************************************************************
'*	関数名		: Function afGetTankaTime()
'*	機能概要	: M_単価時間設定から単価時間１～４を取得
'*	引数		: 無し
'*	戻り値		: True:取得成功 / False:取得失敗
'*	備考		:
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'*  　　　　　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xTekiyouDate
Dim xTekiyouHiduke
Dim xGetTable
Dim xRirekiFg

On Error Resume Next

    afGetTankaTime = False   '戻値初期化

	'単価時間適用日付の設定
	If apintHizukePhase = 0 Then
		'月度指定時
		xTekiyouDate = apstrNengetu & "/01"
	Else
		'日付範囲指定時
		xTekiyouDate = apstrHizuke_Start
	End If

	'M_単価時間設定_履歴の存在ﾁｪｯｸ
	xSql = ""
	xSql = xSql & " SELECT 企業CD FROM M_単価時間設定_履歴"
	xSql = xSql & " WHERE 企業CD = " & apintKigyoCd
	xSql = xSql & "   AND 適用開始日付 <= '" & xTekiyouDate & "'"
	xSql = xSql & "   AND 適用終了日付 >= '" & xTekiyouDate & "'"
	'店舗CD指定
	If Cstr(apstrSelTenpoTxt) <> "0" Then
		xSql = xSql & "   AND 店舗CD IN ( 0," & apstrSelTenpoTxt & ")"
	End If

	Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetTankaTime(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
			Exit Function
		Case SQL_DATA_NONE
		    'ﾃﾞｰﾀ無しはﾏｽﾀから取得(M_単価時間設定)
            xRirekiFg = 0
		Case SQL_SUCCESS
		    'ﾃﾞｰﾀ有りは履歴から取得(M_単価時間設定_履歴)
		    xRirekiFg = 1
	End Select

	'M_単価時間設定 or M_単価時間設定_履歴 からデータ抽出
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "   [業態CD]"
	xSql = xSql & " , [店舗CD]"
	xSql = xSql & " , [適用区分]"
	xSql = xSql & " , [特殊日付FROM]"
	xSql = xSql & " , [特殊日付TO]"
	xSql = xSql & " , [単価1UP設定区分]"
	xSql = xSql & " , [単価2UP設定区分]"
	xSql = xSql & " , [単価3UP設定区分]"
	xSql = xSql & " , [単価4UP設定区分]"
	xSql = xSql & " , [単価1UP設定]"
	xSql = xSql & " , [単価2UP設定]"
	xSql = xSql & " , [単価3UP設定]"
	xSql = xSql & " , [単価4UP設定]"
	xSql = xSql & " , [単価1開始時間]"
	xSql = xSql & " , [単価2開始時間]"
	xSql = xSql & " , [単価3開始時間]"
	xSql = xSql & " , [単価4開始時間]"
	xSql = xSql & " , [基本単価UP設定区分]"
	xSql = xSql & " , [基本単価UP設定]"
	xSql = xSql & " , [特定単価UP区分]"
	If xRirekiFg = 0 Then
	    xSql = xSql & " FROM M_単価時間設定 "
	Else
        xSql = xSql & " FROM M_単価時間設定_履歴 "
	End If
	xSql = xSql & " WHERE 企業CD = " & apintKigyoCd
	'店舗CD指定
	If Cstr(apstrSelTenpoTxt) <> "0" Then
		xSql = xSql & "    AND 店舗CD IN ( 0," & apstrSelTenpoTxt & ")"
	End If
	'履歴の時は日付指定
	If xRirekiFg = 1 Then
		xSql = xSql & "    AND 適用開始日付 <= '" & xTekiyouDate & "'"
		xSql = xSql & "    AND 適用終了日付 >= '" & xTekiyouDate & "'"
	End If
	xSql = xSql & " ORDER BY 業態CD DESC"
	xSql = xSql & "         ,店舗CD DESC"
	xSql = xSql & "         ,適用区分 DESC"


	Select Case cfMkArraySearchData(xSql,apintTankaTimeCnt,apTankaTime,false)
		Case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afGetTankaTime(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
			Exit Function
		Case SQL_DATA_NONE
		'検索データなし
			apintTankaTimeCnt = 1
			'Redim apTankaTime(COL_KIHON_UP,0)
			Redim apTankaTime(COL_TOKUTEI_KBN,0)
			
			apTankaTime(COL_GYOTAI,0)		= 0
			apTankaTime(COL_TENP,0)			= 0
			apTankaTime(COL_TEKIYOKBN,0)	= 0
			apTankaTime(COL_TIME_KBN1,0)	= 0
			apTankaTime(COL_TIME_KBN2,0)	= 0
			apTankaTime(COL_TIME_KBN3,0)	= 0
			apTankaTime(COL_TIME_KBN4,0)	= 0
			apTankaTime(COL_TIME_UP1,0)		= 0
			apTankaTime(COL_TIME_UP2,0)		= 0
			apTankaTime(COL_TIME_UP3,0)		= 0
			apTankaTime(COL_TIME_UP4,0)		= 0
			apTankaTime(COL_TIME_STA1,0)	= "00:00"
			apTankaTime(COL_TIME_STA2,0)	= ""
			apTankaTime(COL_TIME_STA3,0)	= ""
			apTankaTime(COL_TIME_STA4,0)	= ""
			apTankaTime(COL_KIHON_KBN,0)	= 0
			apTankaTime(COL_KIHON_UP,0)		= 0
			apTankaTime(COL_TOKUTEI_KBN,0)	= 0
	End Select

	afGetTankaTime = True	'戻値設定
	
End Function
%>

<%
Function afGetTankaTimeFC(ByVal vRefKigyoCd,ByVal vTenpoCd) 
'************************************************************************
'*	関数名		: Function afGetTankaTimeFC()
'*	機能概要	: M_単価時間設定から単価時間１～４を取得
'*	引数		: vRefKigyoCd:参照企業CD
'*	戻り値		: True:取得成功 / False:取得失敗
'*	備考		:
'*	更新履歴	: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'*  　　　　　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xTekiyouDate
Dim xTekiyouHiduke
Dim xGetTable
Dim xRirekiFg

On Error Resume Next

    afGetTankaTimeFC = False   '戻値初期化

	'単価時間適用日付の設定
	If apintHizukePhase = 0 Then
		'月度指定時
		xTekiyouDate = apstrNengetu & "/01"
	Else
		'日付範囲指定時
		xTekiyouDate = apstrHizuke_Start
	End If

	'M_単価時間設定_履歴の存在ﾁｪｯｸ
	xSql = ""
	xSql = xSql & " SELECT 企業CD FROM M_単価時間設定_履歴"
	xSql = xSql & " WHERE 企業CD = " & apintKigyoCd
	xSql = xSql & "   AND 適用開始日付 <= '" & xTekiyouDate & "'"
	xSql = xSql & "   AND 適用終了日付 >= '" & xTekiyouDate & "'"
	'店舗CD指定
	xSql = xSql & "   AND 店舗CD =" & vTenpoCd

	Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetTankaTimeFC(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無しはﾏｽﾀから取得(M_単価時間設定)
		    xRirekiFg = 0
		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有りは履歴から取得(M_単価時間設定_履歴)
		    xRirekiFg = 1						
	End Select

	'M_単価時間設定 or M_単価時間設定_履歴 からデータ抽出
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "   [業態CD]"
	xSql = xSql & " , [店舗CD]"
	xSql = xSql & " , [適用区分]"
	xSql = xSql & " , [特殊日付FROM]"
	xSql = xSql & " , [特殊日付TO]"
	xSql = xSql & " , [単価1UP設定区分]"
	xSql = xSql & " , [単価2UP設定区分]"
	xSql = xSql & " , [単価3UP設定区分]"
	xSql = xSql & " , [単価4UP設定区分]"
	xSql = xSql & " , [単価1UP設定]"
	xSql = xSql & " , [単価2UP設定]"
	xSql = xSql & " , [単価3UP設定]"
	xSql = xSql & " , [単価4UP設定]"
	xSql = xSql & " , [単価1開始時間]"
	xSql = xSql & " , [単価2開始時間]"
	xSql = xSql & " , [単価3開始時間]"
	xSql = xSql & " , [単価4開始時間]"
	xSql = xSql & " , [基本単価UP設定区分]"
	xSql = xSql & " , [基本単価UP設定]"
	xSql = xSql & " , [特定単価UP区分]"
	If xRirekiFg = 0 Then
	    xSql = xSql & " FROM M_単価時間設定 "
	Else
        xSql = xSql & " FROM M_単価時間設定_履歴 "
	End If	
	xSql = xSql & " WHERE 企業CD = " & apintKigyoCd
	'店舗CD指定
	xSql = xSql & "   AND 店舗CD =" & vTenpoCd
	'履歴の時は日付指定
	If xRirekiFg = 1 Then
		xSql = xSql & "    AND 適用開始日付 <= '" & xTekiyouDate & "'"
		xSql = xSql & "    AND 適用終了日付 >= '" & xTekiyouDate & "'"
	End If
	xSql = xSql & " ORDER BY 業態CD DESC"
	xSql = xSql & "         ,店舗CD DESC"
	xSql = xSql & "         ,適用区分 DESC"

	Select Case cfMkArraySearchData(xSql,apintTankaTimeCnt,apTankaTime,false)
		Case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afGetTankaTimeFC(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
			Exit Function
		Case SQL_DATA_NONE
			'M_単価時間設定_履歴の存在ﾁｪｯｸ
			xSql = ""
			xSql = xSql & " SELECT 企業CD FROM M_単価時間設定_履歴"
			xSql = xSql & " WHERE 企業CD = " & vRefKigyoCd
			xSql = xSql & " AND 業態CD = 0"
			xSql = xSql & " AND 店舗CD = 0"
			xSql = xSql & "   AND 適用開始日付 <= '" & xTekiyouDate & "'"
			xSql = xSql & "   AND 適用終了日付 >= '" & xTekiyouDate & "'"
			Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
			Case SQL_NG
			'ｴﾗｰ
				Call csOutputLogTxt(err.number, "afGetTankaTimeFC(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
				Exit Function

			Case SQL_DATA_NONE
			    'ﾃﾞｰﾀ無しはﾏｽﾀから取得(M_単価時間設定)
				 xRirekiFg = 0
			Case SQL_SUCCESS
			    'ﾃﾞｰﾀ有りは履歴から取得(M_単価時間設定_履歴)
				xRirekiFg = 1				
			End Select

			xSql = ""
			xSql = xSql & " SELECT"
			xSql = xSql & "   [業態CD]"
			xSql = xSql & " , [店舗CD]"
			xSql = xSql & " , [適用区分]"
			xSql = xSql & " , [特殊日付FROM]"
			xSql = xSql & " , [特殊日付TO]"
			xSql = xSql & " , [単価1UP設定区分]"
			xSql = xSql & " , [単価2UP設定区分]"
			xSql = xSql & " , [単価3UP設定区分]"
			xSql = xSql & " , [単価4UP設定区分]"
			xSql = xSql & " , [単価1UP設定]"
			xSql = xSql & " , [単価2UP設定]"
			xSql = xSql & " , [単価3UP設定]"
			xSql = xSql & " , [単価4UP設定]"
			xSql = xSql & " , [単価1開始時間]"
			xSql = xSql & " , [単価2開始時間]"
			xSql = xSql & " , [単価3開始時間]"
			xSql = xSql & " , [単価4開始時間]"
			xSql = xSql & " , [基本単価UP設定区分]"
			xSql = xSql & " , [基本単価UP設定]"
			xSql = xSql & " , [特定単価UP区分]"
	        If xRirekiFg = 0 Then
	            xSql = xSql & " FROM M_単価時間設定 "
	        Else
                xSql = xSql & " FROM M_単価時間設定_履歴 "
	        End If
			xSql = xSql & " WHERE 企業CD = " & vRefKigyoCd
			xSql = xSql & " AND 業態CD = 0"
			xSql = xSql & " AND 店舗CD = 0"
			'履歴の時は日付指定
			If xRirekiFg = 1 Then
				xSql = xSql & "    AND 適用開始日付 <= '" & xTekiyouDate & "'"
				xSql = xSql & "    AND 適用終了日付 >= '" & xTekiyouDate & "'"
			End If
			xSql = xSql & " ORDER BY 業態CD DESC"
			xSql = xSql & "         ,店舗CD DESC"
			xSql = xSql & "         ,適用区分 DESC"


			Select Case cfMkArraySearchData(xSql,apintTankaTimeCnt,apTankaTime,false)
			Case SQL_NG
				'エラー
				Call csOutputLogTxt(err.number, "afGetTankaTimeFC(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
				Exit Function
			Case SQL_DATA_NONE
				'検索データなし
				apintTankaTimeCnt = 1
				'Redim apTankaTime(COL_KIHON_UP,0)
				Redim apTankaTime(COL_TOKUTEI_KBN,0)
				
				apTankaTime(COL_GYOTAI,0)		= 0
				apTankaTime(COL_TENP,0)			= 0
				apTankaTime(COL_TEKIYOKBN,0)	= 0
				apTankaTime(COL_TIME_KBN1,0)	= 0
				apTankaTime(COL_TIME_KBN2,0)	= 0
				apTankaTime(COL_TIME_KBN3,0)	= 0
				apTankaTime(COL_TIME_KBN4,0)	= 0
				apTankaTime(COL_TIME_UP1,0)		= 0
				apTankaTime(COL_TIME_UP2,0)		= 0
				apTankaTime(COL_TIME_UP3,0)		= 0
				apTankaTime(COL_TIME_UP4,0)		= 0
				apTankaTime(COL_TIME_STA1,0)	= "00:00"
				apTankaTime(COL_TIME_STA2,0)	= ""
				apTankaTime(COL_TIME_STA3,0)	= ""
				apTankaTime(COL_TIME_STA4,0)	= ""
				apTankaTime(COL_KIHON_KBN,0)	= 0
				apTankaTime(COL_KIHON_UP,0)		= 0
				apTankaTime(COL_TOKUTEI_KBN,0)	= 0
			End Select
	End Select

	afGetTankaTimeFC = True	'戻値設定
	
End Function
%>
<%
Sub asGetJinkenhikei(ByVal inTenpcd,ByVal inSyainCd,ByVal inSyainKbn,ByVal inTblFlg,ByRef inJinkenhi)
'************************************************************************
'*	関数名		: Sub asGetJinkenhikei()
'*	機能概要	: 人件費累計を取得
'*	引数		: inTenpcd   :店舗コード
'*				: inSyainCd  :社員コード
'*				: inSyainKbn :社員区分
'*				: inTblFlg   :取得ﾃｰﾌﾞﾙﾌﾗｸﾞ(0:B_勤怠F  1:B_勤怠締集計F)
'*	戻り値		: inTblFlg = 0 :人件費累計(B_勤怠F + B_勤怠ｻﾌﾞF の合算)
'*				: inTblFlg = 1 :人件費累計(B_勤怠締集計F の合算)
'*	備考		:
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'*				: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'*  　　　　　　: Rev 12.11.14 対象期間にない適用区分が人件費累計の数値に加算されないバグ対応(B_勤怠締集計F) by 西野
'*  　　　　　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'*              :              勤怠４次改修バグ（SQL不備）対応  by 高木
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xIdx
Dim xintTempCnt
Dim xTemp()
Dim xintTempCntPA
Dim xTempPA()
Dim xStr
Dim xOutYm_Fr
Dim xOutYm_To
Dim xJinkenhi

On Error Resume Next
	
	'月度指定時
	If apintHizukePhase = 0 Then
		'画面年月の開始日・終了日をｾｯﾄ
'		If inSyainKbn = 0 Then
'			'社員
'			xOutYm_Fr = apstrDateF
'			xOutYm_To = apstrDateT
'		Else
'			'PA/A
'			xOutYm_Fr = apstrDateFPA
'			xOutYm_To = apstrDateTPA
'		End If
	Else
	'日付範囲指定時
		xOutYm_Fr = apstrHizuke_Start
		xOutYm_To = apstrHizuke_End
	End If

	'SQL文(社員)
	If inSyainKbn = 0  Then
	    If CLng(inTblFlg) = 0 Then	 
	    'B_勤怠Fから取得の場合
		    xStr = "SELECT SUM(ISNULL(B_勤怠F.人件費,0))"
		    xStr = xStr & " + IsNull(SUM(B_勤怠ｻﾌﾞF.月給人件費),0)"		'月給人件費を加算
		    If Cstr(apintKoutuuhiKbn) = "0" Then
			    xStr = xStr & " + IsNull(SUM(B_勤怠ｻﾌﾞF.交通費),0)"		'交通費を加算
			    xStr = xStr & " + IsNull(SUM(応援F.応援交通費),0)"
		    End If
		    If Cstr(apintCountMoneyKbn) = "0" Then
			    xStr = xStr & " + IsNull(SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額1),0)"	'ｶｳﾝﾄ金額を加算
			    xStr = xStr & " + IsNull(SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額2),0)"
			    xStr = xStr & " + IsNull(SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額3),0)"
		    End If
		    xStr = xStr & "    AS 人件費累計"
		    xStr = xStr & ", IsNull(SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額1),0)"
		    xStr = xStr & ", IsNull(SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額2),0)"
		    xStr = xStr & ", IsNull(SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額3),0)"
		    xStr = xStr & ", IsNull(SUM(B_勤怠F.ｶｳﾝﾄ1),0)"
		    xStr = xStr & ", IsNull(SUM(B_勤怠F.ｶｳﾝﾄ2),0)"
		    xStr = xStr & ", IsNull(SUM(B_勤怠F.ｶｳﾝﾄ3),0)"
		    'FROM
		    xStr = xStr & "  FROM B_勤怠F "
		    'JOIN(B_勤怠ｻﾌﾞF)
		    xStr = xStr & "  LEFT JOIN B_勤怠ｻﾌﾞF"
		    xStr = xStr & "    ON B_勤怠ｻﾌﾞF.企業CD = B_勤怠F.企業CD"
		    xStr = xStr & "   AND B_勤怠ｻﾌﾞF.社員CD = B_勤怠F.社員CD"
		    xStr = xStr & "   AND B_勤怠ｻﾌﾞF.年月日 = B_勤怠F.年月日"
		    'JOIN(M_社員)	
		    xStr = xStr & "  LEFT JOIN M_社員"
		    xStr = xStr & "    ON M_社員.企業CD = B_勤怠F.企業CD"
		    xStr = xStr & "   AND M_社員.社員CD = B_勤怠F.社員CD"			
		    'JOIN(B_応援F)
		    xStr = xStr & "  LEFT JOIN ( "
		    xStr = xStr & "    SELECT 企業CD "
		    xStr = xStr & "         ,年月日 "
		    xStr = xStr & "         ,社員CD "
		    xStr = xStr & "         ,SUM(ISNULL(応援交通費,0)) AS 応援交通費 "
		    xStr = xStr & "    FROM B_応援F " 
		    xStr = xStr & "    WHERE 交通費支払元 = 0 "
		    xStr = xStr & "    GROUP BY 企業CD,年月日,社員CD )応援F "
		    xStr = xStr & "   ON 応援F.企業CD = B_勤怠F.企業CD"
		    xStr = xStr & "   AND 応援F.社員CD = B_勤怠F.社員CD"
		    xStr = xStr & "   AND 応援F.年月日 = B_勤怠F.年月日"
		    'WHERE
		    xStr = xStr & " WHERE B_勤怠F.企業CD = " & apintKigyoCd
		    xStr = xStr & "   AND B_勤怠F.社員CD = " & inSyainCd
		    xStr = xStr & "   AND M_社員.社員区分 = 0 "
		    xStr = xStr & "   AND  " 
            xStr = xStr & " ( B_勤怠F.年月日 BETWEEN '" & apstrJinkenhiRuikeiFromDate   & "' AND '" & apstrJinkenhiRuikeiToDate   & "' ) "
	    Else
	    'B_勤怠締集計Fから取得の場合
		    'SELECT
		    xStr = "SELECT SUM(IsNull(B_勤怠締集計F.人件費,0))"
		    If Cstr(apintKoutuuhiKbn) = "0" Then
			    xStr = xStr & " + SUM(IsNull(B_勤怠締集計F.交通費,0))"		'交通費を加算
			    xStr = xStr & " + SUM(IsNull(B_勤怠締集計F.応援元交通費,0))"
		    End If
		    If Cstr(apintCountMoneyKbn) = "0" Then
			    xStr = xStr & " + SUM(IsNull(B_勤怠締集計F.ｶｳﾝﾄ金額1,0))"	'ｶｳﾝﾄ金額を加算
			    xStr = xStr & " + SUM(IsNull(B_勤怠締集計F.ｶｳﾝﾄ金額2,0))"
			    xStr = xStr & " + SUM(IsNull(B_勤怠締集計F.ｶｳﾝﾄ金額3,0))"
		    End If
		    xStr = xStr & "    AS 人件費累計"
		    xStr = xStr & ", IsNull(SUM(B_勤怠締集計F.ｶｳﾝﾄ金額1),0)"
		    xStr = xStr & ", IsNull(SUM(B_勤怠締集計F.ｶｳﾝﾄ金額2),0)"
		    xStr = xStr & ", IsNull(SUM(B_勤怠締集計F.ｶｳﾝﾄ金額3),0)"
		    xStr = xStr & ", IsNull(SUM(B_勤怠締集計F.ｶｳﾝﾄ1),0)"
		    xStr = xStr & ", IsNull(SUM(B_勤怠締集計F.ｶｳﾝﾄ2),0)"
		    xStr = xStr & ", IsNull(SUM(B_勤怠締集計F.ｶｳﾝﾄ3),0)"
		    'FROM
		    xStr = xStr & " FROM B_勤怠締集計F"
		    'JOIN(M_社員)	
		    xStr = xStr & "  LEFT JOIN M_社員"
		    xStr = xStr & "    ON M_社員.企業CD = B_勤怠締集計F.企業CD"
		    xStr = xStr & "   AND M_社員.社員CD = B_勤怠締集計F.社員CD"
		    'WHERE
		    xStr = xStr & " WHERE B_勤怠締集計F.企業CD = " & apintKigyoCd
		    xStr = xStr & "   AND B_勤怠締集計F.社員CD = " & inSyainCd
		    xStr = xStr & "   AND M_社員.社員区分 = 0 "
		    xStr = xStr & "   AND  " 
            xStr = xStr & "  B_勤怠締集計F.年月 BETWEEN '" & Mid(apstrJinkenhiRuikeiFromDate,1,7)   & "' AND '" & Mid(apstrJinkenhiRuikeiToDate,1,7)   & "'  "
        End If
	    Select Case cfMkArraySearchData(xStr,xintTempCnt,xTemp,false)
		    Case SQL_NG
		    'エラー
			    Call csOutputLogTxt(err.number, "afGetJinkenhikei(crw.asp):" & err.Description & "【SQL】" & xStr, "Error","tbr040")
			    'Exit Function
			    Exit Sub
		    Case SQL_DATA_NONE
		    '検索データなし
			    inJinkenhi = 0
			    Exit Sub
	    End Select
	End If

	'SQL文
    If inSyainKbn > 0   Then    
	    If CLng(inTblFlg) = 0 Then
	    'B_勤怠Fから取得の場合
		    'SELECT
		    xStr = "SELECT SUM(ISNULL(B_勤怠F.人件費,0))"
		    xStr = xStr & " + IsNull(SUM(B_勤怠ｻﾌﾞF.月給人件費),0)"		'月給人件費を加算
		    If Cstr(apintKoutuuhiKbn) = "0" Then
			    xStr = xStr & " + IsNull(SUM(B_勤怠ｻﾌﾞF.交通費),0)"		'交通費を加算
			    xStr = xStr & " + IsNull(SUM(応援F.応援交通費),0)"
		    End If
		    If Cstr(apintCountMoneyKbn) = "0" Then
			    xStr = xStr & " + IsNull(SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額1),0)"	'ｶｳﾝﾄ金額を加算
			    xStr = xStr & " + IsNull(SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額2),0)"
			    xStr = xStr & " + IsNull(SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額3),0)"
		    End If
		    xStr = xStr & "    AS 人件費累計"
		    xStr = xStr & ", IsNull(SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額1),0)"
		    xStr = xStr & ", IsNull(SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額2),0)"
		    xStr = xStr & ", IsNull(SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額3),0)"
		    xStr = xStr & ", IsNull(SUM(B_勤怠F.ｶｳﾝﾄ1),0)"
		    xStr = xStr & ", IsNull(SUM(B_勤怠F.ｶｳﾝﾄ2),0)"
		    xStr = xStr & ", IsNull(SUM(B_勤怠F.ｶｳﾝﾄ3),0)"
		    'FROM
		    xStr = xStr & "  FROM B_勤怠F "
		    'JOIN(B_勤怠ｻﾌﾞF)
		    xStr = xStr & "  LEFT JOIN B_勤怠ｻﾌﾞF"
		    xStr = xStr & "    ON B_勤怠ｻﾌﾞF.企業CD = B_勤怠F.企業CD"
		    xStr = xStr & "   AND B_勤怠ｻﾌﾞF.社員CD = B_勤怠F.社員CD"
		    xStr = xStr & "   AND B_勤怠ｻﾌﾞF.年月日 = B_勤怠F.年月日"
		    'JOIN(M_社員)	
		    xStr = xStr & "  LEFT JOIN M_社員"
		    xStr = xStr & "    ON M_社員.企業CD = B_勤怠F.企業CD"
		    xStr = xStr & "   AND M_社員.社員CD = B_勤怠F.社員CD"			
		    'JOIN(B_応援F)
		    xStr = xStr & "  LEFT JOIN ( "
		    xStr = xStr & "  SELECT 企業CD,年月日,社員CD,SUM(ISNULL(応援交通費,0)) AS 応援交通費 "
		    xStr = xStr & "  FROM B_応援F WHERE 交通費支払元 = 0 GROUP BY 企業CD,年月日,社員CD )応援F "
		    xStr = xStr & "    ON 応援F.企業CD = B_勤怠F.企業CD"
		    xStr = xStr & "   AND 応援F.社員CD = B_勤怠F.社員CD"
		    xStr = xStr & "   AND 応援F.年月日 = B_勤怠F.年月日"
		    'WHERE
		    xStr = xStr & " WHERE B_勤怠F.企業CD = " & apintKigyoCd
		    xStr = xStr & "   AND B_勤怠F.社員CD = " & inSyainCd
		    xStr = xStr & "   AND M_社員.社員区分 > 0 "
            xStr = xStr & "   AND B_勤怠F.年月日 BETWEEN '" & apstrJinkenhiRuikeiFromDatePa & "' AND '" & apstrJinkenhiRuikeiToDatePa & "'  "
	    Else
	    'B_勤怠締集計Fから取得の場合
		    'SELECT
		    xStr = "SELECT SUM(IsNull(B_勤怠締集計F.人件費,0))"
		    If Cstr(apintKoutuuhiKbn) = "0" Then
			    xStr = xStr & " + SUM(IsNull(B_勤怠締集計F.交通費,0))"		'交通費を加算
			    xStr = xStr & " + SUM(IsNull(B_勤怠締集計F.応援元交通費,0))"
		    End If
		    If Cstr(apintCountMoneyKbn) = "0" Then
			    xStr = xStr & " + SUM(IsNull(B_勤怠締集計F.ｶｳﾝﾄ金額1,0))"	'ｶｳﾝﾄ金額を加算
			    xStr = xStr & " + SUM(IsNull(B_勤怠締集計F.ｶｳﾝﾄ金額2,0))"
			    xStr = xStr & " + SUM(IsNull(B_勤怠締集計F.ｶｳﾝﾄ金額3,0))"
		    End If
		    xStr = xStr & "    AS 人件費累計"
		    xStr = xStr & ", IsNull(SUM(B_勤怠締集計F.ｶｳﾝﾄ金額1),0)"
		    xStr = xStr & ", IsNull(SUM(B_勤怠締集計F.ｶｳﾝﾄ金額2),0)"
		    xStr = xStr & ", IsNull(SUM(B_勤怠締集計F.ｶｳﾝﾄ金額3),0)"
		    xStr = xStr & ", IsNull(SUM(B_勤怠締集計F.ｶｳﾝﾄ1),0)"
		    xStr = xStr & ", IsNull(SUM(B_勤怠締集計F.ｶｳﾝﾄ2),0)"
		    xStr = xStr & ", IsNull(SUM(B_勤怠締集計F.ｶｳﾝﾄ3),0)"
		    'FROM
		    xStr = xStr & " FROM B_勤怠締集計F"
		    'JOIN(M_社員)	
		    xStr = xStr & "  LEFT JOIN M_社員"
		    xStr = xStr & "    ON M_社員.企業CD = B_勤怠締集計F.企業CD"
		    xStr = xStr & "   AND M_社員.社員CD = B_勤怠締集計F.社員CD"			
		    'WHERE
		    xStr = xStr & " WHERE B_勤怠締集計F.企業CD = " & apintKigyoCd
		    xStr = xStr & "   AND B_勤怠締集計F.社員CD = " & inSyainCd
		    xStr = xStr & "   AND M_社員.社員区分 > 0 "		    
            xStr = xStr & "   AND B_勤怠締集計F.年月 BETWEEN '" & Mid(apstrJinkenhiRuikeiFromDatePa,1,7) & "' AND '" & Mid(apstrJinkenhiRuikeiToDatePa,1,7) & "'  "
	    End If
	    Select Case cfMkArraySearchData(xStr,xintTempCntPA,xTempPA,false)
		    Case SQL_NG
		    'エラー
			    Call csOutputLogTxt(err.number, "afGetJinkenhikei(crw.asp):" & err.Description & "【SQL】" & xStr, "Error","tbr040")
			    Exit Sub
		    Case SQL_DATA_NONE
		    '検索データなし
	    End Select
	End If
	
	xJinkenhi = 0
	'社員
	For xIdx = 0 To xintTempCnt - 1
		If xTemp(0,xIdx) <> "" Then
			xJinkenhi = xJinkenhi + Ccur(xTemp(0,xIdx))
		End If
	Next 
	'PA
	For xIdx = 0 To xintTempCntPA - 1
		If xTempPA(0,xIdx) <> "" Then
			xJinkenhi = xJinkenhi + Ccur(xTempPA(0,xIdx))
		End If
	Next 
	
	inJinkenhi = xJinkenhi
	If IsNull(xTemp(1,0)) Or xTemp(1,0) = "0" Or IsNull(xTempPA(1,0)) Or xTempPA(1,0) = "0" Then
		inCount1Kin = "Null"
	Else
		inCount1Kin = xTemp(1,0) + xTempPA(1,0)
	End If
	
	If IsNull(xTemp(2,0)) Or xTemp(2,0) = "0" Or IsNull(xTempPA(2,0)) Or xTempPA(2,0) = "0" Then
		inCount2Kin = "Null"
	Else
		inCount2Kin = xTemp(2,0) + xTempPA(2,0)
	End If
	
	If IsNull(xTemp(3,0)) Or xTemp(3,0) = "0" Or IsNull(xTempPA(3,0)) Or xTempPA(3,0) = "0"Then
		inCount3Kin = "Null"
	Else
		inCount3Kin = xTemp(3,0) + xTempPA(3,0)
	End If
	
	If IsNull(xTemp(4,0)) Or xTemp(4,0) = "0" Or IsNull(xTempPA(4,0)) Or xTempPA(4,0) = "0"Then
		inCount1Kai = "Null"
	Else
		inCount1Kai = xTemp(4,0) + xTempPA(4,0)
	End If
	
	If IsNull(xTemp(5,0)) Or xTemp(5,0) = "0" Or IsNull(xTempPA(5,0)) Or xTempPA(5,0) = "0"Then
		inCount2Kai = "Null"
	Else
		inCount2Kai = xTemp(5,0) + xTempPA(5,0)
	End If
	
	If IsNull(xTemp(6,0)) Or xTemp(6,0) = "0" Or IsNull(xTempPA(6,0)) Or xTempPA(6,0) = "0" Then
		inCount3Kai = "Null"
	Else
		inCount3Kai = xTemp(6,0) + xTempPA(6,0)
	End If
	
	If (IsNull(xTemp(1,0)) And IsNull(xTemp(2,0)) And IsNull(xTemp(3,0)))          Or _
	    (xTemp(1,0) = "0"  And xTemp(2,0) = "0"   And xTemp(3,0) = "0")            Or _
	   (IsNull(xTempPA(1,0)) And IsNull(xTempPA(2,0)) And IsNull(xTempPA(3,0)))    Or _
	    (xTempPA(1,0) = "0"  And xTempPA(2,0) = "0"   And xTempPA(3,0) = "0") Then
		inCountKinTotal = "Null"
	Else
		inCountKinTotal = cfNullToZero(xTemp(1,0))   + cfNullToZero(xTemp(2,0))   + cfNullToZero(xTemp(3,0))  + _
		                  cfNullToZero(xTempPA(1,0)) + cfNullToZero(xTempPA(2,0)) + cfNullToZero(xTempPA(3,0))
	End If
		
End Sub
%>
<%
Sub asGetCount(ByVal inTenpcd,ByVal inSyainCd,ByVal inSyainKbn,ByVal inTblFlg,_
               ByRef inCount1Kin,ByRef inCount2Kin,ByRef inCount3Kin,_
               ByRef inCount1Kai,ByRef inCount2Kai,ByRef inCount3Kai,ByRef inCountKinTotal)
'************************************************************************
'*	関数名		: Sub asGetCount()
'*	機能概要	: ｶｳﾝﾄ金額・回数・金額合計を取得
'*	引数		: inTenpcd   :店舗コード(IN)
'*				: inSyainCd  :社員コード(IN)
'*				: inSyainKbn :社員区分(IN)
'*				: inTblFlg   :取得ﾃｰﾌﾞﾙﾌﾗｸﾞ(0:B_勤怠F  1:B_勤怠締集計F)(IN)
'*				: inCount1Kin:ｶｳﾝﾄ1金額(OUT)
'*				: inCount2Kin:ｶｳﾝﾄ2金額(OUT)
'*				: inCount3Kin:ｶｳﾝﾄ3金額(OUT)
'*				: inCount1Kai:ｶｳﾝﾄ1回数(OUT)
'*				: inCount2Kai:ｶｳﾝﾄ2回数(OUT)
'*				: inCount3Kai:ｶｳﾝﾄ3回数(OUT)
'*				: inCountKinTotal:ｶｳﾝﾄ金額合計(OUT)
'*	戻り値		: なし
'*	備考		:
'*	更新履歴	: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xIdx
Dim xCnt
Dim xData()
Dim xSql
Dim xOutYm_Fr
Dim xOutYm_To
Dim xVal

On Error Resume Next
	
	'月度指定時
	If apintHizukePhase = 0 Then
		'画面年月の開始日・終了日をｾｯﾄ
		If inSyainKbn = 0 Then
			'社員
			xOutYm_Fr = apstrDateF
			xOutYm_To = apstrDateT
		Else
			'PA/A
			xOutYm_Fr = apstrDateFPA
			xOutYm_To = apstrDateTPA
		End If
	Else
	'日付範囲指定時
		xOutYm_Fr = apstrHizuke_Start
		xOutYm_To = apstrHizuke_End
	End If


	'SQL文
	If CLng(inTblFlg) = 0 Then
	'B_勤怠Fから取得の場合
		'SELECT
		xSql = "SELECT"
		xSql = xSql & " IsNull(SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額1),0)"
		xSql = xSql & ", IsNull(SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額2),0)"
		xSql = xSql & ", IsNull(SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額3),0)"
		xSql = xSql & ", IsNull(SUM(B_勤怠F.ｶｳﾝﾄ1),0)"
		xSql = xSql & ", IsNull(SUM(B_勤怠F.ｶｳﾝﾄ2),0)"
		xSql = xSql & ", IsNull(SUM(B_勤怠F.ｶｳﾝﾄ3),0)"
		'FROM
		xSql = xSql & "  FROM B_勤怠F "
		'JOIN(B_勤怠ｻﾌﾞF)
		xSql = xSql & "  LEFT JOIN B_勤怠ｻﾌﾞF"
		xSql = xSql & "    ON B_勤怠ｻﾌﾞF.企業CD = B_勤怠F.企業CD"
		xSql = xSql & "   AND B_勤怠ｻﾌﾞF.社員CD = B_勤怠F.社員CD"
		xSql = xSql & "   AND B_勤怠ｻﾌﾞF.年月日 = B_勤怠F.年月日"
		'WHERE
		xSql = xSql & " WHERE B_勤怠F.企業CD = " & apintKigyoCd
		xSql = xSql & "   AND B_勤怠F.社員CD = " & inSyainCd
		xSql = xSql & " AND B_勤怠F.年月日 BETWEEN '" & xOutYm_Fr & "' AND '" & xOutYm_To & "'"
	Else
	'B_勤怠締集計Fから取得の場合
		'SELECT
		xSql = "SELECT"
		xSql = xSql & " IsNull(SUM(B_勤怠締集計F.ｶｳﾝﾄ金額1),0)"
		xSql = xSql & ", IsNull(SUM(B_勤怠締集計F.ｶｳﾝﾄ金額2),0)"
		xSql = xSql & ", IsNull(SUM(B_勤怠締集計F.ｶｳﾝﾄ金額3),0)"
		xSql = xSql & ", IsNull(SUM(B_勤怠締集計F.ｶｳﾝﾄ1),0)"
		xSql = xSql & ", IsNull(SUM(B_勤怠締集計F.ｶｳﾝﾄ2),0)"
		xSql = xSql & ", IsNull(SUM(B_勤怠締集計F.ｶｳﾝﾄ3),0)"
		'FROM
		xSql = xSql & " FROM B_勤怠締集計F"
		'WHERE
		xSql = xSql & " WHERE B_勤怠締集計F.企業CD = " & apintKigyoCd
		xSql = xSql & "   AND B_勤怠締集計F.社員CD = " & inSyainCd
		xSql = xSql & "   AND B_勤怠締集計F.年月 BETWEEN '" & Mid(apstrNengetu,1,4) & "/01" & "' AND '" & apstrNengetu & "'"
	End If

	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
		Case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afGetJinkenhikei(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
			Exit Sub
		Case SQL_DATA_NONE
		'検索データなし
			inCount1Kin = 0
			inCount2Kin = 0
			inCount3Kin = 0
			inCount1Kai = 0
			inCount2Kai = 0
			inCount3Kai = 0
			Exit Sub
	End Select
	'取得データが0の場合、0を設定
	If IsNull(xData(0,0)) Or xData(0,0) = "0" Then
		inCount1Kin = 0
	Else
		inCount1Kin = xData(0,0)
	End If
	If IsNull(xData(1,0)) Or xData(1,0) = "0" Then
		inCount2Kin = 0
	Else
		inCount2Kin = xData(1,0)
	End If
	If IsNull(xData(2,0)) Or xData(2,0) = "0" Then
		inCount3Kin = 0
	Else
		inCount3Kin = xData(2,0)
	End If
	If IsNull(xData(3,0)) Or xData(3,0) = "0" Then
		inCount1Kai = 0
	Else
		inCount1Kai = xData(3,0)
	End If
	If IsNull(xData(4,0)) Or xData(4,0) = "0" Then
		inCount2Kai = 0
	Else
		inCount2Kai = xData(4,0)
	End If
	If IsNull(xData(5,0)) Or xData(5,0) = "0" Then
		inCount3Kai = 0
	Else
		inCount3Kai = xData(5,0)
	End If
	'ｶｳﾝﾄ金額合計
	xVal = cfNullToZero(inCount1Kin) + cfNullToZero(inCount2Kin) + cfNullToZero(inCount3Kin)
	If xVal = 0 Then
		inCountKinTotal = 0
	Else
		inCountKinTotal = xVal
	End If
	
End Sub
%>

<%
Function afWorkUpdate()
'************************************************************************
'*	関数名		: Function afWorkUpdate()
'*	機能概要	: ワークの残りの項目をUPDATE
'*	引数		: 無し
'*	戻り値		: True:成功 / False:失敗
'*	備考		:
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  　　　　　　: Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'************************************************************************
Dim xSql
Dim xCnt
Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoNM_R
Dim xstrItemTenpoNM
Dim xVal1
Dim xVal2
Dim xVal3
Dim xData()
Dim xIdx
	
On Error Resume Next
	
	afWorkUpdate = false
	
	'----------------------------------------------
	'①帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(Session("wk_ComCD")), Trim(Session("wk_BrcCD")), trim(Session("wk_ComType")), "WK", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R _
						, xstrItemTenpoNM, False) Then
		'エラー	
		Call csOutputLogTxt(err.number, "afInsWork(meisai.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
		Call asErrorHTML(99)
		Exit Function		
	End If	

	'締めが終わっていれば集計ﾌｧｲﾙに持つ単価をもってくる(FROM日付判断)
	xSql = "UPDATE STB_勤怠集計表_従業員 SET "
	xSql = xSql & " 単価1 = CASE WHEN STB_勤怠集計表_従業員.社員区分 = 0"
	xSql = xSql & "              THEN (CASE WHEN B_勤怠締集計社員F.企業CD IS NULL"
	xSql = xSql & "                         THEN ROUND(STB_勤怠集計表_従業員.単価1,0)"
	xSql = xSql & "                         ELSE (CASE WHEN B_勤怠締集計社員F.新単価開始日<='" & apstrDateF & "'"
	xSql = xSql & "                                    THEN ROUND(B_勤怠締集計社員F.新単価1,0)"
	xSql = xSql & "                                    ELSE ROUND(B_勤怠締集計社員F.単価1,0)"
	xSql = xSql & "                               END)"
	xSql = xSql & "                    END)"
	xSql = xSql & "              ELSE (CASE WHEN B_勤怠締集計PAF.企業CD IS NULL"
	xSql = xSql & "                         THEN ROUND(STB_勤怠集計表_従業員.単価1,0)"
	xSql = xSql & "                         ELSE (CASE WHEN B_勤怠締集計PAF.新単価開始日<='" & apstrDateFPA & "'"
	xSql = xSql & "                                    THEN ROUND(B_勤怠締集計PAF.新単価1,0)"
	xSql = xSql & "                                    ELSE ROUND(B_勤怠締集計PAF.単価1,0)"
	xSql = xSql & "                               END)"
	xSql = xSql & "                    END)"
	xSql = xSql & "         END"
	xSql = xSql & ",単価2 = CASE WHEN STB_勤怠集計表_従業員.社員区分 = 0"
	xSql = xSql & "              THEN (CASE WHEN B_勤怠締集計社員F.企業CD IS NULL"
	xSql = xSql & "                         THEN ROUND(STB_勤怠集計表_従業員.単価2,0)"
	xSql = xSql & "                         ELSE (CASE WHEN B_勤怠締集計社員F.新単価開始日<='" & apstrDateF & "'"
	xSql = xSql & "                                    THEN ROUND(B_勤怠締集計社員F.新単価2,0)"
	xSql = xSql & "                                    ELSE ROUND(B_勤怠締集計社員F.単価2,0)"
	xSql = xSql & "                               END)"
	xSql = xSql & "                    END)"
	xSql = xSql & "              ELSE (CASE WHEN B_勤怠締集計PAF.企業CD IS NULL"
	xSql = xSql & "                         THEN ROUND(STB_勤怠集計表_従業員.単価2,0)"
	xSql = xSql & "                         ELSE (CASE WHEN B_勤怠締集計PAF.新単価開始日<='" & apstrDateFPA & "'"
	xSql = xSql & "                                    THEN ROUND(B_勤怠締集計PAF.新単価2,0)"
	xSql = xSql & "                                    ELSE ROUND(B_勤怠締集計PAF.単価2,0)"
	xSql = xSql & "                               END)"
	xSql = xSql & "                    END)"
	xSql = xSql & "         END"
	xSql = xSql & ",単価3 = CASE WHEN STB_勤怠集計表_従業員.社員区分 = 0"
	xSql = xSql & "              THEN (CASE WHEN B_勤怠締集計社員F.企業CD IS NULL"
	xSql = xSql & "                         THEN ROUND(STB_勤怠集計表_従業員.単価3,0)"
	xSql = xSql & "                         ELSE (CASE WHEN B_勤怠締集計社員F.新単価開始日<='" & apstrDateF & "'"
	xSql = xSql & "                                    THEN ROUND(B_勤怠締集計社員F.新単価3,0)"
	xSql = xSql & "                                    ELSE ROUND(B_勤怠締集計社員F.単価3,0)"
	xSql = xSql & "                               END)"
	xSql = xSql & "                    END)"
	xSql = xSql & "              ELSE (CASE WHEN B_勤怠締集計PAF.企業CD IS NULL"
	xSql = xSql & "                         THEN ROUND(STB_勤怠集計表_従業員.単価3,0)"
	xSql = xSql & "                         ELSE (CASE WHEN B_勤怠締集計PAF.新単価開始日<='" & apstrDateFPA & "'"
	xSql = xSql & "                                    THEN ROUND(B_勤怠締集計PAF.新単価3,0)"
	xSql = xSql & "                                    ELSE ROUND(B_勤怠締集計PAF.単価3,0)"
	xSql = xSql & "                               END)"
	xSql = xSql & "                    END)"
	xSql = xSql & "         END"
	xSql = xSql & ",単価4 = CASE WHEN STB_勤怠集計表_従業員.社員区分 = 0"
	xSql = xSql & "              THEN (CASE WHEN B_勤怠締集計社員F.企業CD IS NULL"
	xSql = xSql & "                         THEN ROUND(STB_勤怠集計表_従業員.単価4,0)"
	xSql = xSql & "                         ELSE (CASE WHEN B_勤怠締集計社員F.新単価開始日<='" & apstrDateF & "'"
	xSql = xSql & "                                    THEN ROUND(B_勤怠締集計社員F.新単価4,0)"
	xSql = xSql & "                                    ELSE ROUND(B_勤怠締集計社員F.単価4,0)"
	xSql = xSql & "                               END)"
	xSql = xSql & "                    END)"
	xSql = xSql & "              ELSE (CASE WHEN B_勤怠締集計PAF.企業CD IS NULL"
	xSql = xSql & "                         THEN ROUND(STB_勤怠集計表_従業員.単価4,0)"
	xSql = xSql & "                         ELSE (CASE WHEN B_勤怠締集計PAF.新単価開始日<='" & apstrDateFPA & "'"
	xSql = xSql & "                                    THEN ROUND(B_勤怠締集計PAF.新単価4,0)"
	xSql = xSql & "                                    ELSE ROUND(B_勤怠締集計PAF.単価4,0)"
	xSql = xSql & "                               END)"
	xSql = xSql & "                    END)"
	xSql = xSql & "         END"
	xSql = xSql & ",企業CDL = " & xstrItemKigyoCD_L 
	xSql = xSql & ",企業名称L = " & xstrItemKigyoNM_L
	If right(session("ProcId"),1)="2" Then 
		xSql = xSql & ",企業名称R = CASE WHEN WK.企業CD = " & Session("Wk_ComCd")
		xSql = xSql & "                  THEN ''"
		xSql = xSql & "                  ELSE " & xstrItemKigyoNM_R & " END"
	Else
		xSql = xSql & ",企業名称R = " & xstrItemKigyoNM_R 
	End If		
	xSql = xSql & ",店舗名称 = " & xstrItemTenpoNM
	xSql = xSql & ",実労働時間集計用 = WK.実労働時間集計用"
	xSql = xSql & ",人件費集計用 = WK.人件費集計用"
	xSql = xSql & ",人件費累計集計用 = WK.人件費累計集計用"

	xSql = xSql & " FROM ( "
	xSql = xSql & "   SELECT 企業CD "
    xSql = xSql & "          ,店舗CD "
    xSql = xSql & "          ,部署CD "
    xSql = xSql & "          ,社員CD "
    xSql = xSql & "          ,適用区分 "
    xSql = xSql & "          ,応援区分,"
	xSql = xSql & "   CASE WHEN [出力行№]=0 THEN 実労働時間 ELSE NULL END AS 実労働時間集計用, "
	xSql = xSql & "   CASE WHEN [出力行№]=0 THEN 人件費 ELSE NULL END AS 人件費集計用, "
	xSql = xSql & "   CASE WHEN [出力行№]=0 THEN 人件費累計 ELSE NULL END AS 人件費累計集計用 "
	xSql = xSql & "   FROM STB_勤怠集計表_従業員"
	xSql = xSql & "   WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & "     AND 作成日時 = '" & apstrDateTime & "'"	
	xSql = xSql & "     AND サーバー名 = '" & apstrServerName & "'"	
	xSql = xSql & "   ) WK "
	
	xSql = xSql & " LEFT JOIN (SELECT * FROM B_勤怠締集計F "
	xSql = xSql & "              WHERE 年月='" & apstrNengetuS & "') B_勤怠締集計社員F  "
	xSql = xSql & "    ON WK.企業CD = B_勤怠締集計社員F.企業CD "
	xSql = xSql & "   AND WK.社員CD = B_勤怠締集計社員F.社員CD "
	xSql = xSql & "   AND WK.適用区分 = B_勤怠締集計社員F.適用区分 "
	xSql = xSql & " LEFT JOIN (SELECT * FROM B_勤怠締集計F "
	xSql = xSql & "             WHERE 年月='" & apstrNengetuPA & "') B_勤怠締集計PAF "
	xSql = xSql & "   ON WK.企業CD = B_勤怠締集計PAF.企業CD "
	xSql = xSql & "  AND WK.社員CD = B_勤怠締集計PAF.社員CD "
	xSql = xSql & "  AND WK.適用区分 = B_勤怠締集計PAF.適用区分 "

	xSql = xSql & xstrJoinSql
	xSql = xSql & " "
	xSql = xSql & "WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & "  AND 作成日時 = '" & apstrDateTime & "'"	
	xSql = xSql & "  AND サーバー名 = '" & apstrServerName & "'"	
	xSql = xSql & "  AND STB_勤怠集計表_従業員.企業CD=WK.企業CD"
	xSql = xSql & "  AND STB_勤怠集計表_従業員.店舗CD=WK.店舗CD"
	xSql = xSql & "  AND STB_勤怠集計表_従業員.部署CD=WK.部署CD"
	xSql = xSql & "  AND STB_勤怠集計表_従業員.社員CD=WK.社員CD"
	xSql = xSql & "  AND STB_勤怠集計表_従業員.適用区分=WK.適用区分"
	xSql = xSql & "  AND STB_勤怠集計表_従業員.応援区分=WK.応援区分"

	objConn.execute xSql,xCnt
								
	'エラー
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afWorkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
		Exit Function
	End If
	
	'月給者、日給者の単価1～単価4のUPDATE　
	xSql = ""
	xSql = xSql & "	UPDATE STB_勤怠集計表_従業員 SET"
	xSql = xSql & "	単価1 = NULL,"
	xSql = xSql & "	単価2 = NULL,"
	xSql = xSql & " 単価3 = NULL,"
	xSql = xSql & " 単価4 = NULL"
	xSql = xSql & " FROM("
	xSql = xSql & " SELECT DISTINCT"
	xSql = xSql & " SESSIONID,"
	xSql = xSql & " 作成日時,"
	xSql = xSql & " サーバー名,"
	xSql = xSql & " STB_勤怠集計表_従業員.企業CD,"
	xSql = xSql & " STB_勤怠集計表_従業員.社員CD"
	xSql = xSql & " FROM"
	xSql = xSql & " STB_勤怠集計表_従業員"
	xSql = xSql & " INNER JOIN M_社員 ON"
	xSql = xSql & " STB_勤怠集計表_従業員.社員CD = M_社員.社員CD"
	xSql = xSql & " AND STB_勤怠集計表_従業員.企業CD = M_社員.企業CD"
	xSql = xSql & " WHERE"
	xSql = xSql & " STB_勤怠集計表_従業員.企業CD = " & apintKigyoCd
	xSql = xSql & " AND STB_勤怠集計表_従業員.SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrDateTime & "'"
	xSql = xSql & " AND サーバー名 = '" & apstrServerName & "'"
	xSql = xSql & " AND (M_社員. 給与区分 = 0 OR M_社員. 給与区分 = 1)) 更新元"
	xSql = xSql & " WHERE"
    xSql = xSql & " STB_勤怠集計表_従業員.SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & " AND STB_勤怠集計表_従業員.作成日時 = '" & apstrDateTime & "'"
	xSql = xSql & " AND STB_勤怠集計表_従業員.サーバー名 = '" & apstrServerName & "'"
	xSql = xSql & " AND STB_勤怠集計表_従業員.SESSIONID = 更新元.SESSIONID"
	xSql = xSql & " AND STB_勤怠集計表_従業員.作成日時 = 更新元.作成日時"
	xSql = xSql & " AND STB_勤怠集計表_従業員.サーバー名 = 更新元.サーバー名"
	xSql = xSql & " AND STB_勤怠集計表_従業員.企業CD = 更新元.企業CD"
	xSql = xSql & " AND STB_勤怠集計表_従業員.社員CD = 更新元.社員CD"

	objConn.execute xSql,xCnt
								
	'エラー
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afWorkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
		Exit Function
	End If
	
	'店舗ﾛｸﾞｲﾝ時、人件費表示＝0のレコードをNULLで更新
	If apintTenpoKbn = 0 Then
		xSql = ""
		xSql = xSql & "UPDATE STB_勤怠集計表_従業員"
		xSql = xSql & " SET"
		xSql = xSql & "	単価1 = NULL"
		xSql = xSql & "	,単価2 = NULL"
		xSql = xSql & " ,単価3 = NULL"
		xSql = xSql & " ,単価4 = NULL"
		xSql = xSql & " ,人件費 = NULL"
		xSql = xSql & " ,人件費累計 = NULL"
		xSql = xSql & " ,人件費応援 = NULL"
		xSql = xSql & " ,人件費累計応援 = NULL"
		xSql = xSql & " ,人件費集計用 = NULL"
		xSql = xSql & " ,人件費累計集計用 = NULL"
		If apintFormatFlg <> 0 Then
			If InStr(apStrSelSetItemColName1, "人件費") > 0 Then
				xSql = xSql & " ,項目1 = NULL"
			End If
			If InStr(apStrSelSetItemColName2, "人件費") > 0 Then
				xSql = xSql & " ,項目2 = NULL"
			End If
			If InStr(apStrSelSetItemColName3, "人件費") > 0 Then
				xSql = xSql & " ,項目3 = NULL"
			End If
		End If
		xSql = xSql & " WHERE"
		xSql = xSql & " STB_勤怠集計表_従業員.SESSIONID = '" & apstrSessionId & "'"
		xSql = xSql & " AND STB_勤怠集計表_従業員.作成日時 = '" & apstrDateTime & "'"
		xSql = xSql & " AND STB_勤怠集計表_従業員.サーバー名 = '" & apstrServerName & "'"
		xSql = xSql & " AND STB_勤怠集計表_従業員.人件費表示 = 0"

		objConn.execute xSql,xCnt
										
		'エラー
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afWorkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
			Exit Function
		End If
	
	End If
	
	xSql = ""
	xSql = "UPDATE STB_勤怠集計表_従業員 SET "
	xSql = xSql & " 人件費 = NULL"
	xSql = xSql & " ,人件費累計 = NULL"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrDateTime & "'"	
	xSql = xSql & " AND サーバー名 = '" & apstrServerName & "'"	
	xSql = xSql & " AND 企業CD = " & apintKigyoCd
	xSql = xSql & " AND 適用区分 <> ("
	xSql = xSql & " SELECT MIN(適用区分) FROM STB_勤怠集計表_従業員"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrDateTime & "'"	
	xSql = xSql & " AND サーバー名 = '" & apstrServerName & "'"	
	xSql = xSql & " AND 企業CD = " & apintKigyoCd & ")"
	xSql = xSql & " AND 適用区分 <> 6"
	
	objConn.execute xSql,xCnt
										
	'エラー
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afWorkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
		Exit Function
	End If
	
	afWorkUpdate = True

End Function
%>

<%
Function afGetKintaiSub(vShainCd ,vDateStart ,vDateEnd ,vTenpoCd ,ByRef rJinkenhi ,ByRef rKoutuuhi ,ByRef rCountMoney, ByRef rKinmuKubun)
'************************************************************************
'*	関数名		: Function afGetKintaiSub()
'*	機能概要	: B_勤怠ｻﾌﾞFを取得
'*	引数		: vShainCd    :社員コード
'*				: vDateStart  :年月日(From)
'*				: vDateEnd    :年月日(To)
'*				: vTenpoCd    :店舗コード
'*				: rJinkenhi   :B_勤怠ｻﾌﾞF.月給人件費 の合計
'*				: rKoutuuhi   :B_勤怠ｻﾌﾞF.交通費 の合計
'*				: rCountMoney :B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額1 ～ ｶｳﾝﾄ金額3 の合計
'*				: rKinmuKubun :B_勤怠F.勤務区分 の合計(※公休=-1とみなし、全て公休の場合-1が入る)
'*	戻り値		: rJinkenhi   :B_勤怠ｻﾌﾞF.月給人件費 の合計
'*				: rKoutuuhi   :B_勤怠ｻﾌﾞF.交通費 の合計
'*				: rCountMoney :B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額1 ～ ｶｳﾝﾄ金額3 の合計
'*	備考		:
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'*				: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

    afGetKintaiSub = False		'戻値初期化
	
	xSql = ""
	'SELECT
	xSql = xSql & " SELECT B_勤怠ｻﾌﾞF.企業CD"
	xSql = xSql & "       ,B_勤怠ｻﾌﾞF.社員CD"
	xSql = xSql & "       ,ISNULL(SUM(B_勤怠ｻﾌﾞF.月給人件費),0) AS 月給人件費"
	xSql = xSql & "       ,ISNULL(SUM(B_勤怠ｻﾌﾞF.交通費),0) AS 交通費"
	xSql = xSql & "       ,ISNULL(SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額1) + SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額2) + SUM(B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額3),0) AS ｶｳﾝﾄ金額"
	xSql = xSql & "       ,SUM(CASE WHEN ISNULL(B_勤怠F.勤務区分,2) = 2 THEN 0 "
	xSql = xSql & "                 WHEN B_勤怠F.勤務区分 = 0 THEN 1 "
	xSql = xSql & "                 ELSE B_勤怠F.勤務区分 END) AS 勤務区分 "
	'FROM
	xSql = xSql & " FROM B_勤怠ｻﾌﾞF"
	'INNER JOIN
	xSql = xSql & " INNER JOIN B_勤怠F"
	xSql = xSql & "    ON B_勤怠ｻﾌﾞF.企業CD = B_勤怠F.企業CD"
	xSql = xSql & "   AND B_勤怠ｻﾌﾞF.社員CD = B_勤怠F.社員CD"
	xSql = xSql & "   AND B_勤怠ｻﾌﾞF.年月日 = B_勤怠F.年月日"
	'JOIN(M_社員)
	If CLng(apintHyoujiSyozoku) = 0 Then
		' 「現所属」が選択されてい場合
		xSql = xSql & " LEFT JOIN (SELECT 企業CD, 社員CD, 氏名, 社員区分 "
		xSql = xSql & "                 , CASE WHEN 新店舗開始日 IS NULL OR 新店舗開始日 = '9999/99/99' OR 新店舗開始日 > '" & Format(now, "yyyy/mm/dd") & "' "
		xSql = xSql & "                        THEN 部署CD ELSE 新部署CD END AS 部署CD"
		xSql = xSql & "                 , CASE WHEN 新店舗開始日 IS NULL OR 新店舗開始日 = '9999/99/99' OR 新店舗開始日 > '" & Format(now, "yyyy/mm/dd") & "' "
		xSql = xSql & "                        THEN 店舗CD ELSE 新店舗CD END AS 店舗CD "
		xSql = xSql & "            FROM M_社員) AS M_社員"
	Else
		' 「実績入力」が選択されている場合
		xSql = xSql & " LEFT JOIN M_社員"
	End If
	xSql = xSql & "   ON B_勤怠F.企業CD = M_社員.企業CD"
	xSql = xSql & "  AND B_勤怠F.社員CD = M_社員.社員CD"
	'JOIN(M_部署)
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_部署"
	xSql = xSql & "            WHERE 企業CD = " & apintKigyoCd & ") AS M_部署"
	If CLng(apintHyoujiSyozoku) = 0 Then
		' 「現所属」が選択されてい場合
		xSql = xSql & "   ON B_勤怠F.企業CD = M_部署.企業CD"
		xSql = xSql & "  AND M_社員.部署CD = M_部署.部署CD "
	Else
		' 「実績入力」が選択されている場合
		xSql = xSql & "   ON B_勤怠F.企業CD = M_部署.企業CD"
		xSql = xSql & "  AND B_勤怠F.部署CD = M_部署.部署CD"
	End If
	'WHERE
	xSql = xSql & " WHERE B_勤怠ｻﾌﾞF.企業CD = " & apintKigyoCd
	xSql = xSql & "   AND B_勤怠ｻﾌﾞF.社員CD = " & vShainCd
	xSql = xSql & "   AND B_勤怠ｻﾌﾞF.年月日 BETWEEN '" & vDateStart & "' AND '" & vDateEnd & "'"
	If CLng(apintHyoujiSyozoku) = 0 Then
		' 現所属の場合
		xSql = xSql & " AND M_社員.店舗CD = " & vTenpoCd
	Else
		' 入力実績の場合
		xSql = xSql & " AND B_勤怠F.店舗CD = " & vTenpoCd
	End If
	' 部署
	If CStr(Trim(apintBusyoCd)) <> "0" Then
		If CLng(apintHyoujiSyozoku) = 0 Then
			' 現所属の場合
			xSql = xSql & " AND RIGHT('00000000' + CONVERT(VARCHAR,M_社員.企業CD),8) + RIGHT('0000' + CONVERT(VARCHAR,M_社員.部署CD),4) IN (" & apintBusyoCd & ") "
		Else
			' 入力実績の場合
			xSql = xSql & " AND RIGHT('00000000' + CONVERT(VARCHAR,B_勤怠F.企業CD),8) + RIGHT('0000' + CONVERT(VARCHAR,B_勤怠F.部署CD),4) IN (" & apintBusyoCd & ") "
		End If
	End If
	xSql = xSql & " GROUP BY B_勤怠ｻﾌﾞF.企業CD,B_勤怠ｻﾌﾞF.社員CD"
	Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetKintaiSub(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
			Exit Function

		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無
			rJinkenhi   = 0
			rKoutuuhi   = 0
			rCountMoney = 0
			rKinmuKubun = -1

		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有
			rJinkenhi   = xData(2,0)
			rKoutuuhi   = xData(3,0)
			rCountMoney = xData(4,0)
			rKinmuKubun = xData(5,0)
	End Select
	
	afGetKintaiSub = True
	
End Function

Function afGetKaiPageKey()
'************************************************************************
'*	関数名		: Function afGetKaiPageKey
'*	機能概要	: 検索実行結果画面の改頁プルダウン用データ取得
'*	引数		: なし
'*	戻り値		: True:成功 / False:失敗
'*	備考		:
'*	更新履歴	: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  　　　　　　: Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'************************************************************************
	Dim xSql
	Dim xSqlGroup
	Dim xSqlOrder
	
	afGetKaiPageKey = False
	
	xSql = ""
	xSqlUni = ""
	xSqlGroup = ""
	xSqlOrder = ""
	
	xSql = xSql & "SELECT"
	xSql = xSql & " STB_勤怠集計表_従業員.企業CD, "
	xSql = xSql & "RIGHT('00000000' + CONVERT(VARCHAR,STB_勤怠集計表_従業員.企業CD),8)"
	xSql = xSql & "+RIGHT('0000' + CONVERT(VARCHAR,STB_勤怠集計表_従業員.店舗CD),4), 店舗名称"

	xSqlGroup = xSqlGroup & " GROUP BY STB_勤怠集計表_従業員.企業CD, STB_勤怠集計表_従業員.店舗CD, 店舗名称"
	
	If CLng(apintSort) >= 2 Then
		xSql = xSql & ", STB_勤怠集計表_従業員.部署CD, 部署名称"
		xSqlGroup = xSqlGroup & ", STB_勤怠集計表_従業員.部署CD, 部署名称"
        xSqlOrder = xSqlOrder & ", CASE WHEN VM_店舗別勤怠設定.部署管理単位 = 1 THEN ISNULL(M_店舗部署設定.部署表示順,9999) ELSE 0 END "
		If apintScreenId <> "2" Then
			xSqlOrder = xSqlOrder & ", STB_勤怠集計表_従業員.部署CD"
		End If
	End If
	If CLng(apintSort) >= 4 Then
		xSql = xSql & ", 管理区分, CASE WHEN 管理区分名称 = '' THEN '未設定' ELSE 管理区分名称 END"
		xSqlGroup = xSqlGroup & ", 管理区分, 管理区分名称"
		xSqlOrder = xSqlOrder & ", 管理区分"
	End If
	
	xSqlGroup = xSqlGroup & ",企業名称L, 企業名称R"
	xSqlOrder = xSqlOrder & " ORDER BY CASE WHEN STB_勤怠集計表_従業員.企業CD =" & SESSION("Wk_ComCd") & " THEN 0 ELSE STB_勤怠集計表_従業員.企業CD END, STB_勤怠集計表_従業員.店舗CD " & xSqlOrder
	
	xSql = xSql & " ,企業名称L, 企業名称R"
	xSql = xSql & " FROM STB_勤怠集計表_従業員"
	xSql = xSql & " LEFT JOIN VM_店舗別勤怠設定 "
	xSql = xSql & "  ON STB_勤怠集計表_従業員.企業CD = VM_店舗別勤怠設定.企業CD "
	xSql = xSql & " AND STB_勤怠集計表_従業員.店舗CD = VM_店舗別勤怠設定.店舗CD "
	xSql = xSql & " LEFT JOIN M_店舗部署設定 "
	xSql = xSql & "  ON STB_勤怠集計表_従業員.企業CD = M_店舗部署設定.企業CD "
	xSql = xSql & " AND STB_勤怠集計表_従業員.店舗CD = M_店舗部署設定.店舗CD "
	xSql = xSql & " AND STB_勤怠集計表_従業員.部署CD = M_店舗部署設定.部署CD "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrDateTime & "'"
	xSql = xSql & " AND サーバー名 = '" & apstrServerName & "'"
	xSql = xSql & xSqlGroup & xSqlOrder
	
	Select Case cfMkArraySearchData(xSql, apIntKaiPageKeyCnt, apStrKaiPageKey, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetKaiPageKey(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無
			Exit Function
		Case SQL_SUCCESS
	End Select
	
	afGetKaiPageKey = True
	
End Function

Function afGetSyukeiHyouSetteiItem(ByVal vIdx)
'************************************************************************
'*	関数名		: Function afGetSyukeiHyouSetteiItem
'*	機能概要	: M_勤怠集計表設定項目の取得
'*	引数		: vIdx:afoutwork1のループカウンタ
'*	戻り値		: True:成功 / False:失敗
'*	備考		:
'*	更新履歴	: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xIdx
	Dim xResult()
	Dim xVal
	Const STR_COUNT1_KIN = "ｶｳﾝﾄ金額1"
	Const STR_COUNT2_KIN = "ｶｳﾝﾄ金額2"
	Const STR_COUNT3_KIN = "ｶｳﾝﾄ金額3"
	Const STR_COUNT1_KAI = "ｶｳﾝﾄ回数1"
	Const STR_COUNT2_KAI = "ｶｳﾝﾄ回数2"
	Const STR_COUNT3_KAI = "ｶｳﾝﾄ回数3"
	Const STR_KAISUU     = "回数"
	Const STR_KINGAKU    = "金額"

	afGetSyukeiHyouSetteiItem = False

	For xIdx = 1 To 3
		xSql = ""
		xSql = xSql & "SELECT"
		xSql = xSql & " 項目名,TBL項目名"
		xSql = xSql & " FROM"
		xSql = xSql & " M_勤怠集計表設定項目"
		xSql = xSql & " WHERE 項目CD = "
		Select Case xIdx
			Case 1
				xSql = xSql & apStrSelSetItem1
			Case 2
				xSql = xSql & apStrSelSetItem2
			Case 3
				xSql = xSql & apStrSelSetItem3
		End Select
	
		Select Case cfMkArraySearchData(xSql,xCnt,xResult,False)
			Case SQL_NG
			'ｴﾗｰ
				Call csOutputLogTxt(err.number, "afGetSyukeiHyouSetteiItem(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
				Exit Function
			Case SQL_DATA_NONE
				'ﾃﾞｰﾀ無
				Select Case xIdx
					Case 1
						apStrSelSetItemName1    = ""
						apStrSelSetItemColName1 = ""
					Case 2
						apStrSelSetItemName2    = ""
						apStrSelSetItemColName2 = ""
					Case 3
						apStrSelSetItemName3    = ""
						apStrSelSetItemColName3 = ""
				End Select
			Case SQL_SUCCESS
				Select Case xIdx
					Case 1
						apStrSelSetItemName1    = xResult(0,0)
						apStrSelSetItemColName1 = xResult(1,0)
					Case 2
						apStrSelSetItemName2    = xResult(0,0)
						apStrSelSetItemColName2 = xResult(1,0)
					Case 3
						apStrSelSetItemName3    = xResult(0,0)
						apStrSelSetItemColName3 = xResult(1,0)
				End Select
				
				xVal = ""
				'ｶｳﾝﾄ金額1～3、ｶｳﾝﾄ回数1～3選択時、M_勤怠基本のｶｳﾝﾄ1名称～3名称の値を設定
				If Cstr(xResult(0,0)) = STR_COUNT1_KIN Then
					xVal = apTenpTb(T_COL_COUNT1_NAME,vIdx) & STR_KINGAKU
				ElseIf Cstr(xResult(0,0)) = STR_COUNT1_KAI Then
					xVal = apTenpTb(T_COL_COUNT1_NAME,vIdx) & STR_KAISUU
				ElseIf Cstr(xResult(0,0)) = STR_COUNT2_KIN Then
					xVal = apTenpTb(T_COL_COUNT2_NAME,vIdx) & STR_KINGAKU
				ElseIf Cstr(xResult(0,0)) = STR_COUNT2_KAI Then
					xVal = apTenpTb(T_COL_COUNT2_NAME,vIdx) & STR_KAISUU
				ElseIf Cstr(xResult(0,0)) = STR_COUNT3_KIN Then
					xVal = apTenpTb(T_COL_COUNT3_NAME,vIdx) & STR_KINGAKU
				ElseIf Cstr(xResult(0,0)) = STR_COUNT3_KAI Then
					xVal = apTenpTb(T_COL_COUNT3_NAME,vIdx) & STR_KAISUU
				End If

				If xVal <> "" Then
					Select Case xIdx
						Case 1
							apStrSelSetItemName1    = xVal
						Case 2
							apStrSelSetItemName2    = xVal
						Case 3
							apStrSelSetItemName3    = xVal
					End Select
				End If
			End Select
	Next
	
	afGetSyukeiHyouSetteiItem = True
	
End Function

Function afUpdateItem(ByVal vTenpoCd, ByVal vShainCd, ByVal vBushoCd, ByVal vFlg)
'************************************************************************
'*	関数名		: Function afUpdateItem()
'*	機能概要	: 項目1～3、項目1～3名称を更新
'*	引数		: vTenpoCd:店舗CD
'*				: vShainCd:社員CD
'*				: vBushoCd:部署CD
'*				: vFlg:0⇒自店舗 1⇒応援 
'*	戻り値		: True:成功 / False:失敗
'*	備考		:
'*	更新履歴	: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'*  　　　　　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加(既存バグ改修)  by 樋野
'*  　　　　　　: Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xVal1
	Dim xVal2
	Dim xVal3
	Dim xColName1
	Dim xColName2
	Dim xColName3

	xColName1 = apStrSelSetItemColName1
	xColName2 = apStrSelSetItemColName2
	xColName3 = apStrSelSetItemColName3
	
	afUpdateItem = False
	If vFlg = "1" Then
		If InStr(apStrSelSetItemColName1,"人件費") > 0  Then
			xColName1 = apStrSelSetItemColName1 & "応援"
		End If
		If InStr(apStrSelSetItemColName2,"人件費") > 0  Then
			xColName2 = apStrSelSetItemColName2 & "応援"
		End If
		If InStr(apStrSelSetItemColName3,"人件費") > 0  Then
			xColName3 = apStrSelSetItemColName3 & "応援"
		End If
	End If
	
	'項目1～3を更新
	Call asGetKoumokuValue(xColName1,vTenpoCd,vBushoCd,vShainCd,xVal1,vFlg)
	Call asGetKoumokuValue(xColName2,vTenpoCd,vBushoCd,vShainCd,xVal2,vFlg)
	Call asGetKoumokuValue(xColName3,vTenpoCd,vBushoCd,vShainCd,xVal3,vFlg)
	
	xSql = ""
	xSql = "UPDATE STB_勤怠集計表_従業員 SET "
	xSql = xSql & " 項目1 =" & xVal1 & ","
	xSql = xSql & " 項目2 =" & xVal2 & ","
	xSql = xSql & " 項目3 =" & xVal3
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrDateTime & "'"	
	xSql = xSql & " AND サーバー名 = '" & apstrServerName & "'"	
	xSql = xSql & " AND 企業CD = " & apintKigyoCd
	xSql = xSql & " AND 店舗CD = " & vTenpoCd
	xSql = xSql & " AND 社員CD = " & vShainCd
	xSql = xSql & " AND 部署CD = " & vBushoCd
	If vFlg = 0 Then
		xSql = xSql & " AND 適用区分 = ("
		xSql = xSql & " SELECT TOP(1) 適用区分 FROM STB_勤怠集計表_従業員"
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionId & "'"
		xSql = xSql & " AND 作成日時 = '" & apstrDateTime & "'"	
		xSql = xSql & " AND サーバー名 = '" & apstrServerName & "'"	
		xSql = xSql & " AND 企業CD = " & apintKigyoCd
		xSql = xSql & " AND 店舗CD = " & vTenpoCd
		xSql = xSql & " AND 社員CD = " & vShainCd
		xSql = xSql & " AND 部署CD = " & vBushoCd
		xSql = xSql & " ORDER BY 適用区分)"
	Else
		xSql = xSql & " AND 適用区分 = 6"
	End If
	objConn.execute xSql,xCnt
								
	'エラー
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afUpdateItem(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
		Exit Function
	End If
	
	'項目1～3名称を更新
	xSql = ""
	xSql = "UPDATE STB_勤怠集計表_従業員 SET "
	xSql = xSql & " 項目1名称 = '" & apStrSelSetItemName1 & "',"
	xSql = xSql & " 項目2名称 = '" & apStrSelSetItemName2 & "',"
	xSql = xSql & " 項目3名称 = '" & apStrSelSetItemName3 & "'"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrDateTime & "'"	
	xSql = xSql & " AND サーバー名 = '" & apstrServerName & "'"	
	xSql = xSql & " AND 企業CD = " & apintKigyoCd
	xSql = xSql & " AND 店舗CD = " & vTenpoCd
	xSql = xSql & " AND 社員CD = " & vShainCd
	xSql = xSql & " AND 部署CD = " & vBushoCd
	xSql = xSql & " AND 適用区分 = 6"
	
	objConn.execute xSql,xCnt
								
	'エラー
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afUpdateItem(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
		Exit Function
	End If
	
	afUpdateItem = True

End Function

Function afGetSyain(ByVal vSyainCd)
'************************************************************************
'*	関数名		: Function afGetSyain
'*	機能概要	: M_社員からデータ取得
'*	引数		: なし
'*				: vSyainCd : 社員CD
'*	戻り値		: True:成功 / False:失敗
'*	備考		:
'*	更新履歴	: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'************************************************************************
	Dim xSql
	
	afGetSyain = False
	
	xSql = ""
	xSql = xSql & "SELECT 給与区分"
	xSql = xSql & " FROM M_社員"
	xSql = xSql & " WHERE 企業CD = " & apintKigyoCd
	xSql = xSql & " AND 社員CD = " & vSyainCd
	
	Select Case cfGetSearchData(xSql,apIntKyuyoKbn,False)
	Case SQL_NG
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afGetSyain(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
		Exit Function
	Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無
		Exit Function
	End Select

	afGetSyain = True
	
End Function

Function afGetOuen(ByVal vFlg, ByVal vSyainCd, ByVal vFromDay, ByVal vToDay, ByVal vTenpo, ByVal vBusho, ByRef rKotuhi, ByRef rOuenKohtuhi)
'************************************************************************
'*	関数名		: Function afGetOuen
'*	機能概要	: B_応援Fデータ取得
'*	引数		: vFlg:(IN)
'*				: vSyainCd:社員CD(IN)
'*				: vFromDay:開始日(IN)
'*				: vToDay  :終了日(IN)
'*				: vTenpo  :店舗CD(IN)※店舗CD=0の場合は条件で店舗CDは見ない
'*				: vBusho  :部署CD(IN)※部署CD=0の場合は条件で部署CDは見ない
'*				: rKotuhi :交通費(OUT)
'*				: vOuenKbn :応援区分(IN) 1:出,入:2
'*	戻り値		: True:成功 / False:失敗
'*	備考		:
'*	更新履歴	: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'*  　　　　　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加(既存バグ改修)  by 樋野
'************************************************************************
	Dim xSql
	Dim xSum
	Dim xData()
	Dim xCnt
	Dim idx1
	Dim xSiharaiFg
	
	afGetOuen = False
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " ISNULL(SUM(応援交通費),0)"
	xSql = xSql & " FROM B_応援F"
	xSql = xSql & " WHERE 企業CD = " & apintKigyoCd
	xSql = xSql & " AND 社員CD = " & vSyainCd
	If apintOuenHyoji <> 0 Then
	xSql = xSql & " AND 交通費支払元 = " & vFlg
	End If
	xSql = xSql & " AND 年月日 >= '" & vFromDay & "'"
	xSql = xSql & " AND 年月日 <= '" & vToDay & "'"
	If CStr(vTenpo) <> "0" Then
	xSql = xSql & " AND 店舗CD = " & vTenpo
	End If
	If CStr(vBusho) <> "0" Then
	xSql = xSql & " AND 部署CD = " & vBusho
	End If
	Select Case cfGetSearchData(xSql,xSum,False)
	Case SQL_NG
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afGetOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
		Exit Function
	Case SQL_DATA_NONE
		'ﾃﾞｰﾀ
		Exit Function
	End Select
		
	rKotuhi = rKotuhi + xSum
	rOuenKohtuhi = xSum

	afGetOuen = True

End Function

Function afGetKintaiShimeSyukei(ByVal vTekiyoKbn,ByVal vNengetsu,ByVal vSyainCd)
'************************************************************************
'*	関数名		: Function afGetKintaiShimeSyukei
'*	機能概要	: B_勤怠締集計Fデータ取得
'*	引数		: なし
'*	戻り値		: True:成功 / False:失敗
'*	備考		:
'*	更新履歴	: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'************************************************************************
	Dim xSql
	Dim xResult
	
	afGetKintaiShimeSyukei = ""
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " ISNULL(応援元交通費,0)"
	xSql = xSql & " FROM B_勤怠締集計F"
	xSql = xSql & " WHERE 企業CD = " & apintKigyoCd
	xSql = xSql & " AND 適用区分 = " & vTekiyoKbn
	xSql = xSql & " AND 年月 = '" & vNengetsu & "'"
	xSql = xSql & " AND 社員CD = " & vSyainCd
	
	Select Case cfGetSearchData(xSql,xResult,False)
	Case SQL_NG
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afGetKintaiShimeSyukei(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
		Exit Function
	Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無
		xResult = 0
		Exit Function
	End Select
	
	afGetKintaiShimeSyukei = xResult
	
End Function

Sub asGetKoumokuValue(ByVal vKoumokuNm, ByVal vTenpoCd, ByVal vBushoCd, ByVal vShainCd, _
                      ByRef rKoumokuVal,ByVal vFlg)
'************************************************************************
'*	関数名		: Function asGetKoumokuValue
'*	機能概要	: 項目1～3の値を取得
'*	引数		: vKoumokuNm:項目名(IN)
'*				: vTenpoCd:店舗CD(IN)
'*				: vBushoCd:部署CD(IN)
'*				: vShainCd:社員CD(IN)
'*				: rKoumokuVal:項目1～3の値(OUT)
'*	戻り値		: True:成功 / False:失敗
'*	備考		:
'*	更新履歴	: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'*  　　　　　　: Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'************************************************************************
	Dim xSql
	Dim xColNm
	DIm xResult
	
	xSql = ""
	If vKoumokuNm <> "" Then
		xSql = xSql & "SELECT TOP(1)"
		xSql = xSql & "[" & vKoumokuNm & "]"  
		xSql = xSql & " FROM STB_勤怠集計表_従業員"
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionId & "'"
		xSql = xSql & "  AND 作成日時 = '" & apstrDateTime & "'"
		xSql = xSql & "  AND サーバー名 = '" & apstrServerName & "'"
		xSql = xSql & "  AND 企業CD = " & apintKigyoCd
		xSql = xSql & "  AND 部署CD = " & vBushoCd
		xSql = xSql & "  AND 店舗CD =" & vTenpoCd
		xSql = xSql & "  AND 社員CD =" & vShainCd
		If vFlg = "0" Then
			xSql = xSql & " ORDER BY 適用区分 "
		Else
			xSql = xSql & " AND 適用区分 = 6"
		End If

		Select Case cfGetSearchData(xSql,xResult,False)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number, "asGetKoumokuValue(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tbr040")
			Exit Sub
		Case SQL_DATA_NONE
			'ﾃﾞｰﾀ無
			rKoumokuVal = 0
			Exit Sub
		Case SQL_SUCCESS
			If IsNull(xResult) Then
				rKoumokuVal = "Null"
			Else
				rKoumokuVal = xResult
			End If
		End Select
	Else
		rKoumokuVal = "Null"
	End If
		
End Sub

Function afDecimalOrSexagesimal(ByVal vDecimalTime, ByVal vTimeDisplayMethod)
'************************************************************************
'*  関数名　　: Function afDecimalOrSexagesimal()
'*  機能概要　: 時間表示方法より10進法 Or 60進法の時間を返却
'*  引数　　　: vDecimalTime      :10進法の時間
'*  　　　　　: vTimeDisplayMethod:時間表示方法
'*  戻り値　　: 10進法 Or 60進法の時間
'*  備考　　　:
'*  更新履歴　: Rev 15.9.3 新規作成 by 福岡
'************************************************************************

	If vTimeDisplayMethod = P_CON_TIMEDISP_10 Then
    	afDecimalOrSexagesimal = FormatNumber(vDecimalTime, 2, -1, 0, 0)
	Else
		afDecimalOrSexagesimal = cfConvertDecimalToSexagesimal(vDecimalTime)
	End if

End  Function

Function afAddQuotation(ByVal vStr)
'************************************************************************
'*	関数名		: Function afAddQuotation
'*	機能概要	: カンマ区切り文字列に''を追加
'*	引数		: vStr:文字列
'*	戻り値		: ''付文字列
'*	備考		:
'*	更新履歴	: Rev 15.9.3 №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'************************************************************************
Dim xQuotationStr
Dim xarrStr
Dim xIdx

    If InStr(1, vStr, ",") = 0 Then
        xQuotationStr = "'" & vStr & "'"
    Else
        xarrStr = Split(vStr, ",")
        xQuotationStr = "'" & xarrStr(0) & "'"
        For xIdx = 1 To Ubound(xarrStr)
            xQuotationStr = xQuotationStr & ",'" & xarrStr(xIdx) & "'"
        Next
    End If

    afAddQuotation = xQuotationStr

End Function

Function afCreateSearchConditionHtml()
'************************************************************************
'*	関数名		: Function afCreateSearchConditionHtml
'*	機能概要	: 検索実行結果画面の作成
'*	引数		: なし
'*	戻り値		: True:成功 / False:失敗
'*	備考		:
'*	更新履歴	: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'*  　　　　　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
	Dim xIdx
	Dim xIntSearchJyoken
	Dim xRukeiMsg
	
	
	afCreateSearchConditionHtml = False
	
	'画面遷移用の値を設定	'抽出期間(0:月度指定 1:日付範囲指定)
	If apintHizukePhase = 0 Then
		xIntSearchJyoken = 1
	ElseIf apintHizukePhase = 1 Then
		xIntSearchJyoken = 2
	End If	
	
	If Not isEmpty(apMeisaiData(0,0)) Then
	    xRukeiMsg = apMeisaiData(68,0)
    Else
	    If Not isEmpty(apMeisaiOuenData(0,0)) Then
	        xRukeiMsg = apMeisaiOuenData(68,0)
	    End If
	End If
	
%>
<form action="default.asp" method="post" name="frmMeisai" onsubmit="return false">
<div id="divSearchCondition">
	<div id="divBtnMovePage" class="clearfix nodisp">
		<img src="<%= G_CON_IMG_BTN_SUB_PREV_DATA %>" id="imgSubPrevData" alt="前のデータ" class="img_left img_button img_hidden" style="margin-right: 10px;" onclick="afSearch('2')" />
		<img src="<%= G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="imgSubNextData" alt="次のデータ" class="img_left img_button img_hidden" onclick="afSearch('3')" />
	</div>
	<div id="divKensakuInfo" class="divKensakuFrame clearfix commonArea">
		<table>
			<tr height="20px">
				<td>対象期間</td>
				<td>：</td>
				<td><% If apintHizukePhase = 0 Then
		                   '月度指定時
		                   Response.Write(Request("Taisho_Year") & "年" & Request("Taisho_Month") & "月度")
					   ElseIf  apintHizukePhase = 1 Then 
		                   '日付範囲指定時
		                   Response.Write(Request("selHizuke_StartY") & "年" & Right("0"& Request("selHizuke_StartM"),2) & "月" & Right("0"& Request("selHizuke_StartD"),2) & "日" & objBASP.Base64(Trim(CStr(Request("Youbi_Start"))),5) & "～" &_
		                   Request("hiddateKikanDateTo_Y") & "年" & Right("0"& Request("hiddateKikanDateTo_M"),2) & "月" & Right("0"& Request("hiddateKikanDateTo_D"),2) & "日"  & objBASP.Base64(Trim(CStr(Request("Youbi_End"))),5))
	                   End If %>
	            </td>
			</tr>
			<tr height="20px">
			<% If Cstr(apintScreenId) = "1" Or Cstr(apintScreenId) = "2" Then %>
				<td><% If Cstr(apintScreenId) = "1" Then
				           Response.Write("企業(R)")
				       Else
				           Response.Write("企業(E)")
				       End If%></td>
				<td>：</td>
				<td><%= apStrKigyo %></td>
			<% Else %>
				<td></td>
				<td></td>
				<td></td>
			<% End If %>
				<td>表示対象</td>
				<td>：</td>
				<td><% If apintHyoujiSyozoku = 0 Then
				           Response.Write(STR_HYOJI_TAISYOU0)
				       ElseIf apintHyoujiSyozoku = 1 Then
				           Response.Write(STR_HYOJI_TAISYOU1)
				       End If %>
				</td>
			</tr>
			
			<tr height="20px">
				<td width="100px" >店舗名</td>
				<td width="20px" >：</td>
				<td width="330px" ><%= apStrTenpoCd %>&nbsp;<%= apStrTenpoName %></td>
				<td width="100px" >交通費</td>
				<td width="20px" >：</td>
				<td width="330px" ><%= apStrKoutuhi %></td>
			</tr>
			<% If CLng(apintSort) >= 2 Then %> 
			<tr height="20px">
				<td>部署名</td>
				<td>：</td>
				<td>
				<% Response.Write(apStrBushoCd & " " & apStrBushoName) %>
				</td>
				<td>ｶｳﾝﾄ金額</td>
				<td>：</td>
				<td><%= apStrCountGak %></td>
			</tr>
			<% Else %>
			<tr height="20px">			
				<td></td>
				<td></td>
				<td></td>
				<td>ｶｳﾝﾄ金額</td>
				<td>：</td>
				<td><%= apStrCountGak %></td>
			</tr>			
			<% End If %>
			<% If CLng(apintSort) >= 4 Then %> 
			<tr height="20px">
				<td>区分名</td>
				<td>：</td>
				<td>
				<% Response.Write(apStrKanriKbnCd & " " & apStrKanriKbnName) %>
                </td>
                <% If apintRuikeiKingakuKubun = 1 or apintRuikeiKingakuKubun = 2 or apintRuikeiKingakuKubun = 3 Then %>
				    <td>人件費累計金額</td>
				    <td>：</td>
				    <td><%= apStrJinRuiGakMsg %></td>
				<% End If %>
			</tr>
			<% else %>
			<tr height="20px">
				<td></td>
				<td></td>
				<td></td>
				<% If apintRuikeiKingakuKubun = 1 or apintRuikeiKingakuKubun = 2 or apintRuikeiKingakuKubun = 3 Then %>
				    <td>人件費累計金額</td>
				    <td>：</td>
				    <td><%= apStrJinRuiGakMsg %></td>      
				<% End If %>             
			</tr>
			<% End If %>
			<tr height="20px">
				<td>改頁</td>
				<td>：</td>
				<td colspan="4">
					<select id="idSelkaiPage" name="selKaiPage" style="width:100%" onchange="afSearch('1')">
					<% For xIdx = 0 To apIntKaiPageKeyCnt-1 %>
						<option	value="<%= Right("00000000" & apStrKaiPageKey(0,xIdx),8) & Right("0000" & apStrKaiPageKey(1,xIdx),4)%>
						               <% If CLng(apintSort) >= 2 Then Response.Write(Right("0000" & apStrKaiPageKey(3,xIdx),4)) End If%>
						               <% If CLng(apintSort) >= 4 Then Response.Write(Right("00" & apStrKaiPageKey(5,xIdx),2)) End If %>">
						店舗名：<%= apStrKaiPageKey(2,xIdx) %>
						<% If CLng(apintSort) >= 2 Then %>
						&nbsp;部署名：<%= apStrKaiPageKey(4,xIdx) %>
						<% End If %>
						<% If CLng(apintSort) >= 4 Then %>
						&nbsp;区分名：<%= apStrKaiPageKey(6,xIdx) %>
						<% End If %>
						</option>
					<% Next %>
					</select>
				</td>
			</tr>
		</table>
	</div>
	<div id="divControlArea" class="clearfix commonArea" style="margin-top: 5px">
		<% If apIntKaiPageKeyCnt > 1 Then %>
		<img src="<%= G_CON_IMG_BTN_ALLDATA_PDF %>" id="imgAllDataPdf" alt="全データ出力" class="img_left img_button " style="margin-right: 10px;" onclick="window.scroll(0,0);afPreview('1');" />
		<% End If %>
		<img src="<%= G_CON_IMG_BTN_SELECTDATA_PDF %>" id="imgSelectDataPdf" alt="選択データ出力" class="img_left img_button " onclick="window.scroll(0,0);afPreview('2');" />
		
		<%'右側 %>
		<span id="idLinkKintaiList" class="forLinkText right" onclick="document.frmMovePage.submit();">勤怠一覧表</span>
	</div>
	<% If apStrJinkenhiMsg <> "" Then %>
        <%=apStrJinkenhiMsg%>
    <% End If %>
	<br>    
	<span id="idLabelCaption" class="">
		※深夜時間外は深夜時間、時間外の内数です。<% = xRukeiMsg %>。
	</span>
	<br>
	<span id="idLabelCaptionOuen" class="">
	<% If Request("hidOuen") = "1" Then
		Response.Write(STR_CAPTION_OUEN1) %> <br>
	<% ElseIf Request("hidOuen") = "2" Then
		Response.Write(STR_CAPTION_OUEN2) %><br>
	<% End If %>
	</span>  
        ※*：警告設定がある従業員です。
</div>
<input type="hidden" name="hidHizukePhase" value="<%=xIntSearchJyoken%>">
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
<input type="hidden" id="idHidSelTenpoCd" name="hidSelTenpoCd" value="<%=apstrSelTenpoTxt%>">
</form>

<%'勤怠一覧表に遷移する引数%>
<form action="<%=LCase("../../tb/tbr02" & CLng(Right(Trim(CStr(SESSION("PROCID"))), 1)) & "/default.asp")%>" method="post" name="frmMovePage" onsubmit="return false">
	<input type="hidden" name="hidPageMove"   value="1">
	<input type="hidden" name="hidSearchJyoken" value="<% = CLng(apintHizukePhase) + 1 %>">
	<input type="hidden" name="hidKikanJyoken"  value="<% = apintHizukePhase %>">
	<input type="hidden" name="hidFromY"        value="<% = Left(apstrDateF,4) %>">
	<input type="hidden" name="hidFromM"        value="<% = Mid(apstrDateF,6,2) %>">
	<input type="hidden" name="hidFromD"        value="<% = Right(apstrDateF,2) %>">
	<input type="hidden" name="hidToY"          value="<% = Left(apstrDateT,4) %>">
	<input type="hidden" name="hidToM"          value="<% = Mid(apstrDateT,6,2) %>">
	<input type="hidden" name="hidToD"          value="<% = Right(apstrDateT,2) %>">
	<input type="hidden" name="hidKigyoCd"      value="<% = apintKigyoCd %>">
	<input type="hidden" name="hidTenpo"        value="<% = Request("selTenpo") %>">
<%	Dim xCsv
	Dim xArray
	xCsv = ""
	If CStr(apintBusyoCd) <> "" Then
		xArray = Split(apintBusyoCd,",")
		For xIdx = 0 To Ubound(xArray)
			If xCsv <> "" Then
				xCsv = xCsv & ","
			End If
			xCsv = xCsv & Right(xArray(xIdx),4)
		Next
	End If
	%>
	<input type="hidden" name="hidBusho"        value="<% = xCsv %>">
	<input type="hidden" name="hidKanriKbnType" value="<% = apintKanriKubunJyoken %>">
<%	xCsv = ""
	If CStr(Request("selKanriKubun")) <> "" Then
		xArray = Split(Request("selKanriKubun"),",")
		For xIdx = 0 To Ubound(xArray)
			If xCsv <> "" Then
				xCsv = xCsv & ","
			End If
			xCsv = xCsv & Right(xArray(xIdx),2)
		Next
	End If
	%>
	<input type="hidden" name="hidKanriKbn"     value="<% = xCsv %>">
	<input type="hidden" name="hidKanriKbn1"    value="<% = Right(Request("selKanriKbn1"),2) %>">
	<input type="hidden" name="hidKanriKbn2"    value="<% = Right(Request("selKanriKbn2"),2) %>">
	<input type="hidden" name="hidKanriKbn3"    value="<% = Right(Request("selKanriKbn3"),2) %>">
	<input type="hidden" name="hidShainKbn"     value="<% = apintJugyoinKbn %>">
	<input type="hidden" name="hidHyojiShozoku" value="<% = apintHyoujiSyozoku %>">
	<input type="hidden" name="hidShainCd"      value="">
<%	Dim xUrl
	xUrl = ""
	xUrl = Request.ServerVariables("PATH_INFO")
	xUrl = Replace(xUrl, "tbr040", LCase(SESSION("PROCID")))
	xUrl = Replace(xUrl, "crw.asp", "default.asp")%>
	<input type="hidden" name="hidBackUrl"    value="<% = xUrl %>">
	<input type="hidden" name="hidBackInfo"   value="<% = apPageInfomation.GetStringPageInfo() %>">
<%	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()%>
</form>

<script language="javascript">
<!--
    $("#idSelkaiPage").val('<%= apstrkey %>');
    //-->
</script>
<%
	afCreateSearchConditionHtml = True
	
End Function

Function afCreateHtmlMeisaiAjax()
'************************************************************************
'*	関数名		: Sub asCreateHtmlMeisaiAjax
'*	機能概要	: 結果HTMLの作成
'*	引数		: なし
'*	戻り値		: True:成功 / False:失敗
'*	備考		:
'*  更新履歴	: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'*  　　　　　　: Rev 12.11.14 時間四捨五入表示 by 西野
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  　　　　　　: Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'************************************************************************
Dim xHeaderTitle()
Dim xHeadRowspan()
Dim xHeadColspan()
Dim xHeadPadding()
Dim xIdxMeisai
Dim xIdx
Dim xIdy

Dim xTanka1JikanGokei
Dim xTanka2JikanGokei
Dim xTanka3JikanGokei
Dim xTanka4JikanGokei
Dim xHayadeGokei
Dim xJikangaiGokei
Dim xShinyaGokei
Dim xShinyaJikangaiGokei
Dim xShukkinGokei
Dim xYuukyuGokei
Dim xKekkinGokei
Dim xCount1KaiGokei
Dim xCount2KaiGokei
Dim xCount3kaiGokei
Dim xCount1KinGokei
Dim xCount2KinGokei
Dim xCount3KinGokei
Dim xCountKingakuGokei
Dim xJituroShokei
Dim xKotuhiShokei
Dim xJinkenhiShokei
Dim xJinkenhiRuiKeiShokei

Dim xTanka1OuenJikanShokei
Dim xTanka2OuenJikanShokei
Dim xTanka3OuenJikanShokei
Dim xTanka4OuenJikanShokei
Dim xJituroOuenShokei
Dim xJinkenhiOuenShokei
Dim xJinkenhiOuenRuiKeiShokei
Dim xKotuhiOuenShokei
Dim xShukkinOuenShokei

Dim xShainCd
Dim xCustFlg
Dim xOuenFlg
Dim xCellRowspan()
Dim xCellOuenRowspan()

'氏名リンク用変数
Dim xLinkSearchJoken
Dim xLinkDateFrom
Dim xLinkDateTo
Dim xWarningSign

	afCreateHtmlMeisaiAjax = False
	
	ReDim xHeaderTitle(22)
	ReDim xHeadRowspan(22)
	ReDim xHeadColspan(22)
	ReDim xHeadPadding(22)
	xHeaderTitle(0) = "従業員<br>コード"
	xHeaderTitle(1) = "氏名"
	xHeaderTitle(2) = "区<br>分"
	xHeaderTitle(3) = "実労<br>時間"
	xHeaderTitle(4) = ""
	xHeaderTitle(5) = "単価1"
	xHeaderTitle(6) = "単価2"
	xHeaderTitle(7) = "単価3"
	xHeaderTitle(8) = "単価4"
	xHeaderTitle(9) = "<br>早出"
	xHeaderTitle(10) = "<br>時間外"
	xHeaderTitle(11) = "<br>深夜"
	xHeaderTitle(12) = "深夜<br>時間外"
	xHeaderTitle(13) = "日数"
	xHeaderTitle(14) = apStrTitle1
	xHeaderTitle(15) = apStrTitle2
	xHeaderTitle(16) = apStrTitle3
	xHeaderTitle(17) = "ｶｳﾝﾄ<br>金額合計"
	xHeaderTitle(18) = "<br>交通費"
	xHeaderTitle(19) = "<br>人件費"
	xHeaderTitle(20) = "人件費<br>累計"
	xHeaderTitle(21) = "所属<br>店舗名"
	xHeaderTitle(22) = ""
	
'	For xIdx = 0 To 21
	For xIdx = 0 To 22
		Select Case xIdx
		Case 5,6,7,8,14,15,16
			xHeadRowspan(xIdx) = "1"
			xHeadColspan(xIdx) = "2"
			xHeadPadding(xIdx) = "style=""padding: 12px;"""
		Case 13
			xHeadRowspan(xIdx) = "1"
			xHeadColspan(xIdx) = "3"
			xHeadPadding(xIdx) = "style=""padding: 10px;"""
		Case 9,10,11,18,19
			xHeadRowspan(xIdx) = "2"
			xHeadColspan(xIdx) = "1"
			xHeadPadding(xIdx) = "style=""padding: 25px 3px 16px 3px;"""
		Case 22
			xHeadRowspan(xIdx) = "2"
			xHeadColspan(xIdx) = "1"
			xHeadPadding(xIdx) = "style=""padding: 18px;"""
		Case Else
			xHeadRowspan(xIdx) = "2"
			xHeadColspan(xIdx) = "1"
			xHeadPadding(xIdx) = "style=""padding: 18px 3px 16px 3px;"""
		End Select
	Next
	
	Redim xCellRowspan(1,0)
	For xIdx = 0 To Ubound(apMeisaiData,2)
		If xIdx = 0 Or (xIdx <> 0 And Clng(xShainCd) <> Clng(apMeisaiData(11,xIdx))) Then
			If xIdx <> 0 Then
				Redim Preserve xCellRowspan(1,Ubound(xCellRowspan,2)+1)
			End If
			If xCellRowspan(1,Ubound(xCellRowspan,2)) = "" Then
				xCellRowspan(1,Ubound(xCellRowspan,2)) = CLng(xCellRowspan(1,Ubound(xCellRowspan,2))) + 1
			End If
		Else
			xCellRowspan(0,Ubound(xCellRowspan,2)) = Clng(apMeisaiData(11, xIdx))
			xCellRowspan(1,Ubound(xCellRowspan,2)) = CLng(xCellRowspan(1,Ubound(xCellRowspan,2))) + 1
		End If
		xShainCd = apMeisaiData(11, xIdx)
	Next
	
	Redim xCellOuenRowspan(1,0)
	If apintOuenHyoji <> 0 Then
		For xIdx=0 To Ubound(apMeisaiData,2)
			If xIdx = 0 Or (xIdx <> 0 And Clng(xShainCd) <> Clng(apMeisaiData(11,xIdx))) Then
				If xIdx <> 0 Then
					Redim Preserve xCellOuenRowspan(1,Ubound(xCellOuenRowspan,2)+1)
				End If
				If xCellOuenRowspan(1,Ubound(xCellOuenRowspan,2)) = "" Then
					If Cstr(apMeisaiData(17, xIdx)) <> "6" Then
						xCellOuenRowspan(1,Ubound(xCellOuenRowspan,2)) = CLng(xCellOuenRowspan(1,Ubound(xCellOuenRowspan,2))) + 1
					End If
				End If
			Else
				xCellOuenRowspan(0,Ubound(xCellOuenRowspan,2)) = Clng(apMeisaiData(11, xIdx))
				If Cstr(apMeisaiData(17, xIdx)) <> "6" Then
					xCellOuenRowspan(1,Ubound(xCellOuenRowspan,2)) = CLng(xCellOuenRowspan(1,Ubound(xCellOuenRowspan,2))) + 1
				End If
			End If
			xShainCd = apMeisaiData(11, xIdx)
		Next
	End if
	xJituroShokei = 0.0

	'氏名リンク用変数
	xLinkSearchJoken = CLng(apintHizukePhase) + 1
	If CStr(apintHizukePhase) = "0" Then
		'月度
		xLinkDateFrom = apstrNengetu
		xLinkDateTo   = ""
	Else
		'日付
		xLinkDateFrom = apstrDateF
		xLinkDateTo   = apstrDateT
	End If
	
	xWarningSign = " *  "
	
%>
<!-- デバッグ用 -->
<!--<a href="javascript:void(window.open('', '', 'scrollbars=yes,dependent=yes').document.write('<plaintext>' + document.body.innerHTML))">ソース確認</a> -->
<div id="divMeisaiMain" class="clearfix" style="margin-top: 5px">
	<table class="tbl_radius tbl_shadow ">
		<tbody>
		<tr>
			<% For xIdx = 0 To UBound(xHeaderTitle)
			       If xIdx = 4 Then %>
			<td class="cell_header cell_center" rowspan="<% = xHeadRowspan(xIdx) %>" colspan="<% = xHeadColspan(xIdx) %>" style="height:60px" nowrap>
			<img src="<% = G_CON_IMG_BTN_ALL_DISPLAY %>" id="imgDisplayAll" alt="全項目表示" class="img_button" />
			</td>  
			<%	   ElseIf xIdx < 5 Then %>
			<td class="cell_header cell_center" rowspan="<% = xHeadRowspan(xIdx) %>" colspan="<% = xHeadColspan(xIdx) %>" nowrap>
			<% =         xHeaderTitle(xIdx) %>
			</td>
			<%	   ElseIf xIdx = 22 Then %>
			<td  class="cell_nopadding cell_KintaiClosable<% = xIdx %>" rowspan="<% = xHeadRowspan(xIdx) %>" colspan="<% = xHeadColspan(xIdx) %>" nowrap>
			</td>
			
			<%     Else %>
			<td class="cell_header cell_nopadding cell_KintaiClosable<% = xIdx %>" rowspan="<% = xHeadRowspan(xIdx) %>" colspan="<% = xHeadColspan(xIdx) %>" nowrap>
				 <div style="width:100%;height:100%;">
				     <div class="right">
					     <img src="<% = G_CON_IMG_BTN_CLOSE_MEISAI %>" alt="閉じる" class="img_button imgKintaiClose<% = xIdx %>" />
					 </div>
					 <table width="100%"><tr><td style="color: white; text-align: center;" nowrap><% = xHeaderTitle(xIdx) %></td></tr></table>
				 </div>
			</td>
			<%     End If
			   Next %>
		</tr>
		<tr>
			<td class="cell_header cell_center cell_KintaiClosable5" nowrap>時間</td><%'単価1%>
			<td class="cell_header cell_center cell_KintaiClosable5" nowrap>単価</td>
			<td class="cell_header cell_center cell_KintaiClosable6" nowrap>時間</td><%'単価2%>
			<td class="cell_header cell_center cell_KintaiClosable6" nowrap>単価</td>
			<td class="cell_header cell_center cell_KintaiClosable7" nowrap>時間</td><%'単価3%>
			<td class="cell_header cell_center cell_KintaiClosable7" nowrap>単価</td>
			<td class="cell_header cell_center cell_KintaiClosable8" nowrap>時間</td><%'単価4%>
			<td class="cell_header cell_center cell_KintaiClosable8" nowrap>単価</td>
			<td class="cell_header cell_center cell_KintaiClosable13" nowrap>出勤</td>
			<td class="cell_header cell_center cell_KintaiClosable13" nowrap>有休</td>
			<td class="cell_header cell_center cell_KintaiClosable13" nowrap>欠勤</td>
			<td class="cell_header cell_center cell_KintaiClosable14" nowrap>回数</td><%'ｶｳﾝﾄ1%>
			<td class="cell_header cell_center cell_KintaiClosable14" nowrap>金額</td>
			<td class="cell_header cell_center cell_KintaiClosable15" nowrap>回数</td><%'ｶｳﾝﾄ2%>
			<td class="cell_header cell_center cell_KintaiClosable15" nowrap>金額</td>
			<td class="cell_header cell_center cell_KintaiClosable16" nowrap>回数</td><%'ｶｳﾝﾄ3%>
			<td class="cell_header cell_center cell_KintaiClosable16" nowrap>金額</td>
		</tr>

		<% If Not IsEmpty(apMeisaiData(0,0)) Then
		       For xIdx = 0 To Ubound(apMeisaiData,2)
		           If xIdx = 0 Or (xIdx <> 0 And Clng(xShainCd) <> Clng(apMeisaiData(11,xIdx))) Then
			            xCustFlg = True %>
		<%	       End If
		           If Cstr(apMeisaiData(17,xIdx)) = "6" Then
		               xOuenFlg = True
		           End If %>
		<tr>
		<% '従業員コード
		       If xCustFlg Then %>
			<td id="idjyugyoin" class="cell_field cell_right" nowrap 
			<%     For xIdy = 0 To Ubound(xCellRowspan,2)
			           If xCellRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			               rowspan="<%=xCellRowspan(1,xIdy)%>"
			<%             Exit For
			           End If
			       Next
			 %>>
			 <%    If xIdx = 0 Or (xIdx <> 0 And Clng(xShainCd) <> Clng(apMeisaiData(11,xIdx))) Then
			           xCustFlg = True
			           Response.Write(apMeisaiData(11,xIdx))
			       Else
			           xCustFlg = False
			       End If %>
			</td>
			<% End If
			   '氏名
			   If xCustFlg Then %>
			<td id="idname" class="cell_field cell_left" nowrap 
			<%     For xIdy = 0 To Ubound(xCellRowspan,2)
			           If xCellRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			               rowspan="<%=xCellRowspan(1,xIdy)%>"
			<%             Exit For
			           End If
			       Next
			 %>>
				<span id="idLinkForTBR020<%=xIdx%>" class="forLinkText"
				 onclick="asOutputPDF_ToTBR02('<%= apMeisaiData(2,xIdx) %>','<%= apMeisaiData(11,xIdx) %>','<%= xLinkSearchJoken %>','<%= xLinkDateFrom %>','<%= xLinkDateTo %>');">
					<%= apMeisaiData(12,xIdx) %>
				</span>
			</td>
			<% End If
			   '区分
			   If xCustFlg Then %>
			<td id="idkbn" class="cell_field cell_center" nowrap 
			<%     For xIdy = 0 To Ubound(xCellRowspan,2)
			           If xCellRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			               rowspan="<%=xCellRowspan(1,xIdy)%>"
			<%             Exit For
			           End If
			       Next
			%>>
			<%= apMeisaiData(14,xIdx) %>
			</td>
			<% End If
			   '実労時間(応援表示なし)
			   If apintOuenHyoji = 0 And xCustFlg Then %>
			<td class="cell_field cell_right" nowrap
			<%     For xIdy = 0 To Ubound(xCellRowspan,2)
			           If xCellRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			               rowspan="<%=xCellRowspan(1,xIdy)%>"
			<%             Exit For
			           End If
			       Next
			%>>
			<%= afDecimalOrSexagesimal(apMeisaiData(20,xIdx), apIntTimeDisplayMethod) %>
			</td>
			<% ElseIf apintOuenHyoji <> 0 Then
			       If xCustFlg Then %>
			<td class="cell_field cell_right" nowrap
			<%         For xIdy = 0 To Ubound(xCellRowspan,2)
			               If xCellOuenRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			                   rowspan="<%=xCellOuenRowspan(1,xIdy)%>"
			<%                 Exit For
			               End If
			           Next
			%>>
			<%= afDecimalOrSexagesimal(apMeisaiData(20,xIdx), apIntTimeDisplayMethod) %>
			</td>
			<%     ElseIf Cstr(apMeisaiData(17,xIdx)) = "6" Then %>
			<td class="cell_field cell_right" nowrap>
			<%= afDecimalOrSexagesimal(apMeisaiData(39,xIdx), apIntTimeDisplayMethod) %>
			</td>
			<%     End If
			   End If
			   '適用区分 %>
			<td class="cell_field cell_center" nowrap>
			<%= apMeisaiData(18,xIdx) %>
			</td>
			<% '単価1 時間 %>
			<td class="cell_field cell_right cell_KintaiClosable5" nowrap>
			<% If apMeisaiData(17,xIdx) <> "6" Then
				  If Not IsNull(apMeisaiData(21,xIdx)) Then %>
				  <%= afDecimalOrSexagesimal(apMeisaiData(21,xIdx), apIntTimeDisplayMethod) %>
			   <% End If
			   Else
			      If Not IsNull(apMeisaiData(40,xIdx)) Then %>
			      <%= afDecimalOrSexagesimal(apMeisaiData(40,xIdx), apIntTimeDisplayMethod) %>
			   <% End If  
			   End If %>
			</td>
			<% '単価1 単価 %>
			<td class="cell_field cell_right cell_KintaiClosable5" nowrap>
			<% If Not IsNull(apMeisaiData(25,xIdx)) Then %>
			<%= FormatNumber(apMeisaiData(25,xIdx), 0, -1, 0, -1) %>
			<% End If %>
			</td>
			<% '単価2 時間 %>
			<td class="cell_field cell_right cell_KintaiClosable6" nowrap>
			<% If apMeisaiData(17,xIdx) <> "6" Then
			       If Not IsNull(apMeisaiData(22,xIdx)) Then %>
			       <%= afDecimalOrSexagesimal(apMeisaiData(22,xIdx), apIntTimeDisplayMethod) %>
			    <% End If
			   Else
			       If Not IsNull(apMeisaiData(41,xIdx)) Then %>
			       <%= afDecimalOrSexagesimal(apMeisaiData(41,xIdx), apIntTimeDisplayMethod) %>
			    <% End If
			   End If %>
			</td>
			<% '単価2 単価 %>
			<td class="cell_field cell_right cell_KintaiClosable6" nowrap>
			<% If Not IsNull(apMeisaiData(26,xIdx)) Then %>
			<%= FormatNumber(apMeisaiData(26,xIdx), 0, -1, 0, -1) %>
			<% End If %>
			</td>
			<% '単価3 時間 %>
			<td class="cell_field cell_right cell_KintaiClosable7" nowrap>
			<% If apMeisaiData(17,xIdx) <> "6" Then
			       If Not IsNull(apMeisaiData(23,xIdx)) Then %>
			       <%= afDecimalOrSexagesimal(apMeisaiData(23,xIdx), apIntTimeDisplayMethod) %>
			    <% End If
			   Else
			       If Not IsNull(apMeisaiData(42,xIdx)) Then %>
			       <%= afDecimalOrSexagesimal(apMeisaiData(42,xIdx), apIntTimeDisplayMethod) %>
			    <% End If
			   End If %> 
			</td>
			<% '単価3 単価 %>
			<td class="cell_field cell_right cell_KintaiClosable7" nowrap>
			<% If Not IsNull(apMeisaiData(27,xIdx)) Then %>
			<%= FormatNumber(apMeisaiData(27,xIdx), 0, -1, 0, -1) %>
			<% End If %>
			</td>
			<% '単価4 時間 %>
			<td class="cell_field cell_right cell_KintaiClosable8" nowrap>
			<% If apMeisaiData(17,xIdx) <> "6" Then
			       If Not IsNull(apMeisaiData(24,xIdx)) Then %>
				   <%= afDecimalOrSexagesimal(apMeisaiData(24,xIdx), apIntTimeDisplayMethod) %>
				<% End If
			   Else
			       If Not IsNull(apMeisaiData(43,xIdx)) Then %>
			       <%= afDecimalOrSexagesimal(apMeisaiData(43,xIdx), apIntTimeDisplayMethod) %>
			    <% End If
			   End If %> 
			</td>
			<% '単価4 単価 %>
			<td class="cell_field cell_right cell_KintaiClosable8" nowrap>
			<% If Not IsNull(apMeisaiData(28,xIdx)) Then %>
			<%= FormatNumber(apMeisaiData(28,xIdx), 0, -1, 0, -1) %>
			<% End If %>
			</td>
			<% '早出 %>
			<td class="cell_field cell_right cell_KintaiClosable9" nowrap>
			<% If Not IsNull(apMeisaiData(29,xIdx)) Then %>
			<%= afDecimalOrSexagesimal(apMeisaiData(29,xIdx), apIntTimeDisplayMethod) %>
			<% End If %>
			</td>
			<% '時間外 %>
			<td class="cell_field cell_right cell_KintaiClosable10" nowrap>
			<% If Not IsNull(apMeisaiData(30,xIdx)) Then %>
			<%= afDecimalOrSexagesimal(apMeisaiData(30,xIdx), apIntTimeDisplayMethod) %>
			<% End If %>
			</td>
			<% '深夜 %>
			<td class="cell_field cell_right cell_KintaiClosable11" nowrap>
			<% If Not IsNull(apMeisaiData(31,xIdx)) Then %>
			<%= afDecimalOrSexagesimal(apMeisaiData(31,xIdx), apIntTimeDisplayMethod) %>
			<% End If %>
			</td>
			<% '深夜時間外 %>
			<td class="cell_field cell_right cell_KintaiClosable12" nowrap>
			<% If Not IsNull(apMeisaiData(32,xIdx)) Then %>
			<%= afDecimalOrSexagesimal(apMeisaiData(32,xIdx), apIntTimeDisplayMethod) %>
			<% End If %>
			</td>
			<% '日数 出勤 %>
			<td class="cell_field cell_right cell_KintaiClosable13" nowrap>
			<% If Cstr(apMeisaiData(17,xIdx)) <> "6" Then %>
			<%= cfNullToZero(apMeisaiData(33,xIdx)) %>
			<% Else %>
			<%= cfNullToZero(apMeisaiData(44,xIdx)) %>
			<% End If %>
			</td>
			<% '日数 有休 %>
			<td class="cell_field cell_right cell_KintaiClosable13" nowrap>
			<%= cfNullToZero(apMeisaiData(34,xIdx)) %>
			</td>
			<% '日数 欠勤 %>
			<td class="cell_field cell_right cell_KintaiClosable13" nowrap>
			<%= cfNullToZero(apMeisaiData(35,xIdx)) %>
			</td>
			<% 'ｶｳﾝﾄ1回数
			   If apintOuenHyoji = 0 And xCustFlg Then %>
			<td class="cell_field cell_right cell_KintaiClosable14" style="vertical-align:top;padding-top:6px;" nowrap
			<%     For xIdy = 0 To Ubound(xCellRowspan,2)
			           If xCellRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			               rowspan="<%=xCellRowspan(1,xIdy)%>"
			<%             Exit For
			           End If
			       Next
			 %>>
			<%= cfNullToZero(apMeisaiData(52,xIdx)) %>
			<% xCount1KaiGokei = Ccur(xCount1KaiGokei) + Ccur(cfNullToZero(apMeisaiData(52,xIdx))) %>
			<% ElseIf apintOuenHyoji <> 0 Then
			       If xCustFlg Then %>
			<td class="cell_field cell_right cell_KintaiClosable14"  style="vertical-align:top;padding-top:6px;" nowrap
			<%         For xIdy = 0 To Ubound(xCellRowspan,2)
			               If xCellOuenRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			                   rowspan="<%=xCellOuenRowspan(1,xIdy)%>"
			<%                 Exit For
			               End If
			           Next
			%>>
			<%= cfNullToZero(apMeisaiData(52,xIdx)) %>
			<% xCount1KaiGokei = Ccur(xCount1KaiGokei) + Ccur(cfNullToZero(apMeisaiData(52,xIdx))) %>
			</td>
			<%     ElseIf Cstr(apMeisaiData(17,xIdx)) = "6" Then %>
			<td class="cell_field cell_right cell_KintaiClosable14" nowrap>
			    &nbsp;
			</td>
			<%     End If
			   End If
			   'ｶｳﾝﾄ1金額
			   If apintOuenHyoji = 0 And xCustFlg Then %>
			<td class="cell_field cell_right cell_KintaiClosable14" style="vertical-align:top;padding-top:6px;" nowrap
			<%     For xIdy = 0 To Ubound(xCellRowspan,2)
			           If xCellRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			               rowspan="<%=xCellRowspan(1,xIdy)%>"
			<%             Exit For
			           End If
			       Next
			 %>>
			<%= FormatNumber(cfNullToZero(apMeisaiData(53,xIdx)), 0, -1, 0, -1) %>
			<% xCount1KinGokei = Ccur(xCount1KinGokei) + Ccur(cfNullToZero(apMeisaiData(53,xIdx))) %>
			<% ElseIf apintOuenHyoji <> 0 Then
			       If xCustFlg Then %>
			<td class="cell_field cell_right cell_KintaiClosable14" style="vertical-align:top;padding-top:6px;" nowrap
			<%         For xIdy = 0 To Ubound(xCellRowspan,2)
			               If xCellOuenRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			                   rowspan="<%=xCellOuenRowspan(1,xIdy)%>"
			<%                 Exit For
			               End If
			           Next
			%>>
			<%= FormatNumber(cfNullToZero(apMeisaiData(53,xIdx)), 0, -1, 0, -1) %>
			<% xCount1KinGokei = Ccur(xCount1KinGokei) + Ccur(cfNullToZero(apMeisaiData(53,xIdx))) %>
			</td>
			<%     ElseIf Cstr(apMeisaiData(17,xIdx)) = "6" Then %>
			<td class="cell_field cell_right cell_KintaiClosable14" style="vertical-align:top;padding-top:6px;" nowrap>
			    &nbsp;
			</td>
			<%     End If
			   End If
			    'ｶｳﾝﾄ2回数 
			   If apintOuenHyoji = 0 And xCustFlg Then %>
			<td class="cell_field cell_right cell_KintaiClosable15" style="vertical-align:top;padding-top:6px;" nowrap
			<%     For xIdy = 0 To Ubound(xCellRowspan,2)
			           If xCellRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			               rowspan="<%=xCellRowspan(1,xIdy)%>"
			<%             Exit For
			           End If
			       Next
			 %>>
			<%= cfNullToZero(apMeisaiData(54,xIdx)) %>
			<% xCount2KaiGokei = Ccur(xCount2KaiGokei) + Ccur(cfNullToZero(apMeisaiData(54,xIdx))) %>
			<% ElseIf apintOuenHyoji <> 0 Then
			       If xCustFlg Then %>
			<td class="cell_field cell_right cell_KintaiClosable15"  style="vertical-align:top;padding-top:6px;" nowrap
			<%         For xIdy = 0 To Ubound(xCellRowspan,2)
			               If xCellOuenRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			                   rowspan="<%=xCellOuenRowspan(1,xIdy)%>"
			<%                 Exit For
			               End If
			           Next
			%>>
			<%= cfNullToZero(apMeisaiData(54,xIdx)) %>
			<% xCount2KaiGokei = Ccur(xCount2KaiGokei) + Ccur(cfNullToZero(apMeisaiData(54,xIdx))) %>
			</td>
			<%     ElseIf Cstr(apMeisaiData(17,xIdx)) = "6" Then %>
			<td class="cell_field cell_right cell_KintaiClosable15" nowrap>
			    &nbsp;
			</td>
			<%     End If
			   End If
		       'ｶｳﾝﾄ2金額
			If apintOuenHyoji = 0 And xCustFlg Then %>
			<td class="cell_field cell_right cell_KintaiClosable15" style="vertical-align:top;padding-top:6px;" nowrap
			<%     For xIdy = 0 To Ubound(xCellRowspan,2)
			           If xCellRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			               rowspan="<%=xCellRowspan(1,xIdy)%>"
			<%             Exit For
			           End If
			       Next
			%>>
			<%= FormatNumber(cfNullToZero(apMeisaiData(55,xIdx)), 0, -1, 0, -1) %>
			<% xCount2KinGokei = Ccur(xCount2KinGokei) + Ccur(cfNullToZero(apMeisaiData(55,xIdx))) %>
			<% ElseIf apintOuenHyoji <> 0 Then
			       If xCustFlg Then %>
			<td class="cell_field cell_right cell_KintaiClosable15" style="vertical-align:top;padding-top:6px;" nowrap
			<%         For xIdy = 0 To Ubound(xCellRowspan,2)
			               If xCellOuenRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			                   rowspan="<%=xCellOuenRowspan(1,xIdy)%>"
			<%                 Exit For
			               End If
			           Next
			%>>
			<%= FormatNumber(cfNullToZero(apMeisaiData(55,xIdx)), 0, -1, 0, -1) %>
			<% xCount2KinGokei = Ccur(xCount2KinGokei) + Ccur(cfNullToZero(apMeisaiData(55,xIdx))) %>
			</td>
			<%     ElseIf Cstr(apMeisaiData(17,xIdx)) = "6" Then %>
			<td class="cell_field cell_right cell_KintaiClosable15" nowrap>
			    &nbsp;
			</td>
			<%     End If
			   End If
			   'ｶｳﾝﾄ3回数
			If apintOuenHyoji = 0 And xCustFlg Then %>
			<td class="cell_field cell_right cell_KintaiClosable16" style="vertical-align:top;padding-top:6px;" nowrap
			<%     For xIdy = 0 To Ubound(xCellRowspan,2)
			           If xCellRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			               rowspan="<%=xCellRowspan(1,xIdy)%>"
			<%             Exit For
			           End If
			       Next
			%>>
			<%= cfNullToZero(apMeisaiData(56,xIdx)) %>
			<% xCount3KaiGokei = Ccur(xCount3KaiGokei) + Ccur(cfNullToZero(apMeisaiData(56,xIdx))) %>
			<% ElseIf apintOuenHyoji <> 0 Then
			       If xCustFlg Then %>
			<td class="cell_field cell_right cell_KintaiClosable16" style="vertical-align:top;padding-top:6px;" nowrap
			<%         For xIdy = 0 To Ubound(xCellRowspan,2)
			               If xCellOuenRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			                   rowspan="<%=xCellOuenRowspan(1,xIdy)%>"
			<%                 Exit For
			               End If
			           Next
			%>>
			<%= cfNullToZero(apMeisaiData(56,xIdx)) %>
			<% xCount3KaiGokei = Ccur(xCount3KaiGokei) + Ccur(cfNullToZero(apMeisaiData(56,xIdx))) %>
			</td>
			<%     ElseIf Cstr(apMeisaiData(17,xIdx)) = "6" Then %>
			<td class="cell_field cell_right cell_KintaiClosable16" nowrap>
			    &nbsp;
			</td>
			<%     End If
			   End If
			   'ｶｳﾝﾄ3 金額
			   If apintOuenHyoji = 0 And xCustFlg Then %>
			<td class="cell_field cell_right cell_KintaiClosable16" style="vertical-align:top;padding-top:6px;" nowrap
			<%     For xIdy = 0 To Ubound(xCellRowspan,2)
			           If xCellRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			               rowspan="<%=xCellRowspan(1,xIdy)%>"
			<%             Exit For
			           End If
			       Next
			%>>
			<%= FormatNumber(cfNullToZero(apMeisaiData(57,xIdx)), 0, -1, 0, -1) %>
			<% xCount3KinGokei = Ccur(xCount3KinGokei) + Ccur(cfNullToZero(apMeisaiData(57,xIdx))) %>
			<% ElseIf apintOuenHyoji <> 0 Then
			       If xCustFlg Then %>
			<td class="cell_field cell_right cell_KintaiClosable16" style="vertical-align:top;padding-top:6px;" nowrap
			<%         For xIdy = 0 To Ubound(xCellRowspan,2)
			               If xCellOuenRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			                   rowspan="<%=xCellOuenRowspan(1,xIdy)%>"
			<%                 Exit For
			               End If
			           Next
			%>>
			<%= FormatNumber(cfNullToZero(apMeisaiData(57,xIdx)), 0, -1, 0, -1) %>
			<% xCount3KinGokei = Ccur(xCount3KinGokei) + Ccur(cfNullToZero(apMeisaiData(57,xIdx))) %>
			</td>
			<%     ElseIf Cstr(apMeisaiData(17,xIdx)) = "6" Then %>
			<td class="cell_field cell_right cell_KintaiClosable16" nowrap>
			    &nbsp;
			</td>
			<%     End If
			   End If
			   'ｶｳﾝﾄ金額合計
		       If apintOuenHyoji = 0 And xCustFlg Then %>
			<td class="cell_field cell_right cell_KintaiClosable17" style="vertical-align:top;padding-top:6px;" nowrap
			<%     For xIdy = 0 To Ubound(xCellRowspan,2)
			           If xCellRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			               rowspan="<%=xCellRowspan(1,xIdy)%>"
			<%             Exit For
			           End If
			       Next
			 %>>
			<%= FormatNumber(cfNullToZero(apMeisaiData(58,xIdx)), 0, -1, 0, -1) %>
			<% xCountKingakuGokei = Ccur(xCountKingakuGokei) + Ccur(cfNullToZero(apMeisaiData(58,xIdx))) %>
			<% ElseIf apintOuenHyoji <> 0 Then
			       If xCustFlg Then %>
			<td class="cell_field cell_right cell_KintaiClosable17" style="vertical-align:top;padding-top:6px;" nowrap
			<%         For xIdy = 0 To Ubound(xCellRowspan,2)
			               If xCellOuenRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			                   rowspan="<%=xCellOuenRowspan(1,xIdy)%>"
			<%                 Exit For
			               End If
			           Next
			%>>
			<%= FormatNumber(cfNullToZero(apMeisaiData(58,xIdx)), 0, -1, 0, -1) %>
			<% xCountKingakuGokei = Ccur(xCountKingakuGokei) + Ccur(cfNullToZero(apMeisaiData(58,xIdx))) %>
			</td>
			<%     ElseIf Cstr(apMeisaiData(17,xIdx)) = "6" Then %>
			<td class="cell_field cell_right cell_KintaiClosable17" nowrap>
			    &nbsp;
			</td>
			<%     End If
			   End If
			   '交通費
			   If apintOuenHyoji = 0 And xCustFlg Then %>
			<td class="cell_field cell_right cell_KintaiClosable18" style="vertical-align:top;padding-top:6px;" nowrap
			<%     For xIdy = 0 To Ubound(xCellRowspan,2)
			           If xCellRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			               rowspan="<%=xCellRowspan(1,xIdy)%>"
			<%             Exit For
			           End If
			       Next
			 %>>
			<%     If Not IsNull(apMeisaiData(59,xIdx)) Then %>
			<%= FormatNumber(apMeisaiData(59,xIdx), 0, -1, 0, -1) %>
			<%     End If %>
			<% xKotuhiShokei = Ccur(xKotuhiShokei) + Ccur(cfNullToZero(apMeisaiData(59,xIdx))) %>
			<% ElseIf apintOuenHyoji <> 0 Then
			       If xCustFlg Then %>
			<td class="cell_field cell_right cell_KintaiClosable18" style="vertical-align:top;padding-top:6px;" nowrap
			<%         For xIdy = 0 To Ubound(xCellRowspan,2)
			               If xCellOuenRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			                   rowspan="<%=xCellOuenRowspan(1,xIdy)%>"
			<%                 Exit For
			               End If
			           Next
			%>>
			<%         If Not IsNull(apMeisaiData(59,xIdx)) Then %>
			           <%= FormatNumber(apMeisaiData(59,xIdx), 0, -1, 0, -1) %>
			<%         End If %>
			<%         xKotuhiShokei = Ccur(xKotuhiShokei) + Ccur(cfNullToZero(apMeisaiData(59,xIdx))) %>
			</td>
			<%     ElseIf Cstr(apMeisaiData(17,xIdx)) = "6" Then %>
			<td class="cell_field cell_right cell_KintaiClosable18" nowrap>
			<%     If Not IsNull(apMeisaiData(59,xIdx)) Then %>
			<%=  FormatNumber(apMeisaiData(59,xIdx), 0, 0, 0, -1) %>
			<%     End If %>
			</td>
			<%     End If
			   End If
			   '人件費
			   If apintOuenHyoji = 0 And xCustFlg Then %>
			<td class="cell_field cell_right cell_KintaiClosable19" style="vertical-align:top;padding-top:6px;" nowrap
			<%     For xIdy = 0 To Ubound(xCellRowspan,2)
			           If xCellRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			               rowspan="<%=xCellRowspan(1,xIdy)%>"
			<%             Exit For
			           End If
			       Next
			%>>
			<%     If Not IsNull(apMeisaiData(36,xIdx)) Then %>
			<%= FormatNumber(apMeisaiData(36,xIdx), 0, -1, 0, -1) %>
			<%     End If %>
			<% xJinkenhiShokei = Ccur(xJinkenhiShokei) + Ccur(cfNullToZero(apMeisaiData(36,xIdx))) %>
			<% ElseIf apintOuenHyoji <> 0 Then
			       If xCustFlg Then %>
			<td class="cell_field cell_right cell_KintaiClosable19" style="vertical-align:top;padding-top:6px;" nowrap
			<%         For xIdy = 0 To Ubound(xCellRowspan,2)
			               If xCellOuenRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			                   rowspan="<%=xCellOuenRowspan(1,xIdy)%>"
			<%                 Exit For
			               End If
			           Next
			%>>
			<%         If Not IsNull(apMeisaiData(36,xIdx)) Then %>
			<%= FormatNumber(apMeisaiData(36,xIdx), 0,  -1, 0, -1) %>
			<%         End If %>
			<% xJinkenhiShokei = Ccur(xJinkenhiShokei) + Ccur(cfNullToZero(apMeisaiData(36,xIdx))) %>
			</td>
			<%     ElseIf Cstr(apMeisaiData(17,xIdx)) = "6" Then %>
			<td class="cell_field cell_right cell_KintaiClosable19" nowrap>
			<%         If Not IsNull(apMeisaiData(45,xIdx)) Then %>
			<%= FormatNumber(apMeisaiData(45,xIdx), 0,  -1, 0, -1) %>
			<%         End If %>
			</td>
			<%     End If
			   End If
			   '人件費累計
			   If apintOuenHyoji = 0 And xCustFlg Then %>
			<td class="cell_field cell_right cell_KintaiClosable20" style="vertical-align:top;padding-top:6px;" nowrap
			<%     For xIdy = 0 To Ubound(xCellRowspan,2)
			           If xCellRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			               rowspan="<%=xCellRowspan(1,xIdy)%>"
			<%             Exit For
			           End If
			       Next
			%>>
			<%     If Not IsNull(apMeisaiData(37,xIdx)) Then %>
			<%= FormatNumber(apMeisaiData(37,xIdx), 0,  -1, 0, -1) %>
			<%     End If%>
			<% xJinkenhiRuiKeiShokei = Ccur(xJinkenhiRuiKeiShokei) + Ccur(cfNullToZero(apMeisaiData(37,xIdx))) %>
			<% ElseIf apintOuenHyoji <> 0 Then
			       If xCustFlg Then %>
			<td class="cell_field cell_right cell_KintaiClosable20" style="vertical-align:top;padding-top:6px;" nowrap
			<%         For xIdy = 0 To Ubound(xCellRowspan,2)
			               If xCellOuenRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			                   rowspan="<%=xCellOuenRowspan(1,xIdy)%>"
			<%                 Exit For
			               End If
			           Next
			%>>
			<%     If Not IsNull(apMeisaiData(37,xIdx)) Then %>
			<%= FormatNumber(apMeisaiData(37,xIdx), 0,  -1, 0, -1) %>
			<%     End If %>
			<% xJinkenhiRuiKeiShokei = Ccur(xJinkenhiRuiKeiShokei) + Ccur(cfNullToZero(apMeisaiData(37,xIdx))) %>
			</td>
			<%     ElseIf Cstr(apMeisaiData(17,xIdx)) = "6" Then %>
			<td class="cell_field cell_right cell_KintaiClosable20" nowrap>
			<%         If Not IsNull(apMeisaiData(45,xIdx)) Then %>
			<%= FormatNumber(apMeisaiData(46,xIdx), 0,  -1, 0, -1) %>
			<%         End If %>
			</td>
			<%     End If
			   End If
			   '所属店舗名
			   If apintOuenHyoji = 0 And xCustFlg Then %>
			<td class="cell_field cell_right cell_KintaiClosable21" style="vertical-align:top;padding-top:6px;" nowrap
			<%     For xIdy = 0 To Ubound(xCellRowspan,2)
			           If xCellRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			               rowspan="<%=xCellRowspan(1,xIdy)%>"
			<%             Exit For
			           End If
			       Next
			%>>
			&nbsp;
			<% ElseIf apintOuenHyoji <> 0 Then
			       If xCustFlg Then %>
			<td class="cell_field cell_right cell_KintaiClosable21" style="vertical-align:top;padding-top:6px;" nowrap
			<%         For xIdy = 0 To Ubound(xCellRowspan,2)
			               If xCellOuenRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			                   rowspan="<%=xCellOuenRowspan(1,xIdy)%>"
			<%                 Exit For
			               End If
			           Next
			%>>
			&nbsp;
			</td>
			<%     ElseIf Cstr(apMeisaiData(17,xIdx)) = "6" Then %>
			<td class="cell_field cell_right cell_KintaiClosable21" nowrap>
			&nbsp;
			</td>
			<%     End If
			   End If %>

			<% '警告設定 %>
			
			<%   If apintOuenHyoji = 0 And xCustFlg Then %>
			<td  nowrap valign="top" 
			<%     For xIdy = 0 To Ubound(xCellRowspan,2)
			           If xCellRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			               rowspan="<%=xCellRowspan(1,xIdy)%>"
			<%             Exit For
			           End If
			       Next
			%>><span style="font-size:13pt">
			
                <% If Cstr(apMeisaiData(72,xIdx)) = "1" Then %>	
			           <%=xWarningSign%>&nbsp;&nbsp;
			    <% End IF %>	
			<% ElseIf apintOuenHyoji <> 0 Then			   
			       If xCustFlg Then %>
			<td  nowrap valign="top"
			<%         For xIdy = 0 To Ubound(xCellRowspan,2)
			               If xCellOuenRowspan(0,xIdy) = Clng(apMeisaiData(11,xIdx)) Then %>
			                   rowspan="<%=xCellOuenRowspan(1,xIdy)%>"
			<%                 Exit For
			               End If
			           Next
			%>><span style="font-size:13pt">
                <% If Cstr(apMeisaiData(72,xIdx)) = "1" Then %>	
			            <%=xWarningSign%>&nbsp;&nbsp;
			    <% End IF %>	
			</span></td>
			<%     ElseIf Cstr(apMeisaiData(17,xIdx)) = "6" Then %>
			<td  nowrap valign="top"><span style="font-size:13pt">
                <% If Cstr(apMeisaiData(72,xIdx)) = "1" Then %>	
			            <%=xWarningSign%>&nbsp;&nbsp;
			    <% End IF %>	
			</span></td>
			<%     End If
			   End If %>
			   			   
		</tr>
		    <% 
				xTanka1JikanGokei = Ccur(xTanka1JikanGokei) + Ccur(cfNullToZero(apMeisaiData(21,xIdx)))
				xTanka2JikanGokei = Ccur(xTanka2JikanGokei) + Ccur(cfNullToZero(apMeisaiData(22,xIdx)))
				xTanka3JikanGokei = Ccur(xTanka3JikanGokei) + Ccur(cfNullToZero(apMeisaiData(23,xIdx)))
				xTanka4JikanGokei = Ccur(xTanka4JikanGokei) + Ccur(cfNullToZero(apMeisaiData(24,xIdx)))
				xHayadeGokei      = Ccur(xHayadeGokei) + Ccur(cfNullToZero(apMeisaiData(29,xIdx)))
				xJikangaiGokei    = Ccur(xJikangaiGokei) + Ccur(cfNullToZero(apMeisaiData(30,xIdx)))
				xShinyaGokei      = Ccur(xShinyaGokei) + Ccur(cfNullToZero(apMeisaiData(31,xIdx)))
				xShinyaJikangaiGokei = Ccur(xShinyaJikangaiGokei) + Ccur(cfNullToZero(apMeisaiData(32,xIdx)))
				xShukkinGokei     = CLng(xShukkinGokei) + CLng(cfNullToZero(apMeisaiData(33,xIdx)))
				xYuukyuGokei      = CLng(xYuukyuGokei) + CLng(cfNullToZero(apMeisaiData(34,xIdx)))
				xKekkinGokei      = CLng(xKekkinGokei) + CLng(cfNullToZero(apMeisaiData(35,xIdx)))
				xJituroShokei = Ccur(xJituroShokei) + Ccur(cfNullToZero(apMeisaiData(49,xIdx)))

				'従業員コード判定用
				xShainCd = apMeisaiData(11,xIdx)
				xCustFlg = False
	       Next 

		   If apintOuenHyoji > 0 Then %>
		<tr>
			<td class="sub_cell_field cell_center" colspan="3" nowrap>小計</td>
			<% '実労時間 %>
			<td class="sub_cell_field cell_right" nowrap>
			<%= afDecimalOrSexagesimal(xJituroShokei, apIntTimeDisplayMethod) %>
			</td>
			<td class="sub_cell_field cell_center" nowrap></td>
			<% '単価1時間 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable5" nowrap>
			<%= afDecimalOrSexagesimal(xTanka1JikanGokei, apIntTimeDisplayMethod) %>
			</td>
			<td class="sub_cell_field cell_right cell_KintaiClosable5" nowrap></td>
			<% '単価2時間 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable6" nowrap>
			<%= afDecimalOrSexagesimal(xTanka2JikanGokei, apIntTimeDisplayMethod) %>
			</td>
			<td class="sub_cell_field cell_right cell_KintaiClosable6" nowrap></td>
			<% '単価3時間 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable7" nowrap>
			<%= afDecimalOrSexagesimal(xTanka3JikanGokei, apIntTimeDisplayMethod) %>
			</td>
			<td class="sub_cell_field cell_right cell_KintaiClosable7" nowrap></td>
			<% '単価4時間 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable8" nowrap>
			<%= afDecimalOrSexagesimal(xTanka4JikanGokei, apIntTimeDisplayMethod) %>
			</td>
			<td class="sub_cell_field cell_right cell_KintaiClosable8" nowrap></td>
			<% '早出 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable9" nowrap>
			<%= afDecimalOrSexagesimal(xHayadeGokei, apIntTimeDisplayMethod) %>
			</td>
			<% '時間外 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable10" nowrap>
			<%= afDecimalOrSexagesimal(xJikangaiGokei, apIntTimeDisplayMethod) %>
			</td>
			<% '深夜 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable11" nowrap>
			<%= afDecimalOrSexagesimal(xShinyaGokei, apIntTimeDisplayMethod) %>
			</td>
			<% '深夜時間外 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable12" nowrap>
			<%= afDecimalOrSexagesimal(xShinyaJikangaiGokei, apIntTimeDisplayMethod) %>
			</td>
			<% '出勤日数 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable13" nowrap>
			<%= xShukkinGokei %>
			</td>
			<% '有休日数 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable13" nowrap>
			<%= xYuukyuGokei %>
			</td>
			<% '欠勤日数 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable13" nowrap>
			<%= xKekkinGokei %>
			</td>
			<% 'ｶｳﾝﾄ1回数 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable14" nowrap>
			<%= FormatNumber(xCount1KaiGokei, 0, -1, 0, -1) %>
			</td>
			<% 'ｶｳﾝﾄ1金額 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable14" nowrap>
			<%= FormatNumber(xCount1KinGokei, 0, -1, 0, -1) %>
			</td>
			<% 'ｶｳﾝﾄ2回数 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable15" nowrap>
			<%= FormatNumber(xCount2KaiGokei, 0, -1, 0, -1) %>
			</td>
			<% 'ｶｳﾝﾄ2金額 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable15" nowrap>
			<%= FormatNumber(xCount2KinGokei, 0, -1, 0, -1) %>
			</td>
			<% 'ｶｳﾝﾄ3回数 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable16" nowrap>
			<%= FormatNumber(xCount3KaiGokei, 0, -1, 0, -1) %>
			</td>
			<% 'ｶｳﾝﾄ3金額 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable16" nowrap>
			<%= FormatNumber(xCount3KinGokei, 0, -1, 0, -1) %>
			</td>
			<% 'ｶｳﾝﾄ金額合計 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable17" nowrap>
			<%= FormatNumber(xCountKingakuGokei, 0, -1, 0, -1) %>
			</td>
			<% '交通費 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable18" nowrap>
			<%= FormatNumber(xKotuhiShokei, 0, 0, 0, -1) %>
			</td>
			<% '人件費 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable19" nowrap>
			<%= FormatNumber(xJinkenhiShokei, 0, 0, 0, -1) %>
			</td>
			<% '人件費累計 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable20" nowrap>
			<%= FormatNumber(xJinkenhiRuiKeiShokei, 0, 0, 0, -1) %>
			</td>
			<td class="sub_cell_field cell_left cell_KintaiClosable21" nowrap></td>
			<td  nowrap></td>
		</tr>
		<% End If
		   End If 
		   If apintOuenHyoji > 0 And Not IsEmpty(apMeisaiOuenData(0,0)) Then
		       For xIdx = 0 To Ubound(apMeisaiOuenData,2) %>
		<tr>
			<% '従業員コード %>
			<td class="cell_ouen cell_right" nowrap><%= apMeisaiOuenData(11,xIdx) %></td>
			<% '氏名 %>
			<td class="cell_ouen cell_left" nowrap>
			<span id="idLinkOuenForTBR020<%=xIdx%>" class="forLinkText"
			 onclick="asOutputPDF_ToTBR02('<%= apMeisaiOuenData(2,xIdx) %>','<%= apMeisaiOuenData(11,xIdx) %>','<%= xLinkSearchJoken %>','<%= xLinkDateFrom %>','<%= xLinkDateTo %>');">
				<%= apMeisaiOuenData(12,xIdx) %>
			</span>
			</td>
			<% '区分 %>
			<td class="cell_ouen cell_center" nowrap><%= apMeisaiOuenData(14,xIdx) %></td>
			<% '実労時間 %>
			<td class="cell_ouen cell_right" nowrap>
			<%= afDecimalOrSexagesimal(apMeisaiOuenData(39,xIdx), apIntTimeDisplayMethod) %></td>
			</td>
			<% '適用区分 %>
			<td class="cell_ouen cell_center" nowrap><%= apMeisaiOuenData(18,xIdx) %></td>
			<% '単価1時間 %>
			<td class="cell_ouen cell_right cell_KintaiClosable5" nowrap>
			<%= afDecimalOrSexagesimal(apMeisaiOuenData(40,xIdx), apIntTimeDisplayMethod) %> 
			</td>
			<td class="cell_ouen cell_right cell_KintaiClosable5" nowrap></td>
			<% '単価2時間 %>
			<td class="cell_ouen cell_right cell_KintaiClosable6" nowrap>
			<%= afDecimalOrSexagesimal(apMeisaiOuenData(41,xIdx), apIntTimeDisplayMethod) %>
			</td>
			<td class="cell_ouen cell_right cell_KintaiClosable6" nowrap></td>
			<% '単価3時間 %>
			<td class="cell_ouen cell_right cell_KintaiClosable7" nowrap>
			<%= afDecimalOrSexagesimal(apMeisaiOuenData(42,xIdx), apIntTimeDisplayMethod) %>
			</td>
			<td class="cell_ouen cell_right cell_KintaiClosable7" nowrap></td>
			<% '単価4時間 %>
			<td class="cell_ouen cell_right cell_KintaiClosable8" nowrap>
			<%= afDecimalOrSexagesimal(apMeisaiOuenData(43,xIdx), apIntTimeDisplayMethod) %>
			</td>
			<td class="cell_ouen cell_right cell_KintaiClosable8" nowrap></td>
			<% '早出～深夜時間外 %>
			<td class="cell_ouen cell_right cell_KintaiClosable9" nowrap></td>
			<td class="cell_ouen cell_right cell_KintaiClosable10" nowrap></td>
			<td class="cell_ouen cell_right cell_KintaiClosable11" nowrap></td>
			<td class="cell_ouen cell_right cell_KintaiClosable12" nowrap></td>
			<% '出勤日数 %>
			<td class="cell_ouen cell_right cell_KintaiClosable13" nowrap>
			<%= apMeisaiOuenData(44,xIdx) %>
			</td>
			<td class="cell_ouen cell_right cell_KintaiClosable13" nowrap></td>
			<td class="cell_ouen cell_right cell_KintaiClosable13" nowrap></td>
			<% 'ｶｳﾝﾄ1回数～ｶｳﾝﾄ3金額%>
			<td class="cell_ouen cell_right cell_KintaiClosable14" nowrap></td>
			<td class="cell_ouen cell_right cell_KintaiClosable14" nowrap></td>
			<td class="cell_ouen cell_right cell_KintaiClosable15" nowrap></td>
			<td class="cell_ouen cell_right cell_KintaiClosable15" nowrap></td>
			<td class="cell_ouen cell_right cell_KintaiClosable16" nowrap></td>
			<td class="cell_ouen cell_right cell_KintaiClosable16" nowrap></td>
			<td class="cell_ouen cell_right cell_KintaiClosable17" nowrap></td>
			<% '交通費 %>
			<td class="cell_ouen cell_right cell_KintaiClosable18" nowrap>
			<% If Not IsNull(apMeisaiOuenData(59,xIdx)) Then %>
			<%= FormatNumber(apMeisaiOuenData(59,xIdx), 0, 0, 0, -1) %>
			<% End If %>
			</td>
			<% '人件費 %>
			<td class="cell_ouen cell_right cell_KintaiClosable19" nowrap>
			<% If Not IsNull(apMeisaiOuenData(45,xIdx)) Then %>
			<%= FormatNumber(apMeisaiOuenData(45,xIdx), 0, 0, 0, -1) %>
			<% End If %></td>
			<% '人件費累計 %>
			<td class="cell_ouen cell_right cell_KintaiClosable20" nowrap>
			<% If Not IsNull(apMeisaiOuenData(46,xIdx)) Then %>
			<%= FormatNumber(apMeisaiOuenData(46,xIdx), 0, 0, 0, -1) %>
			<% End If %></td>
			<% '所属店舗名 %>
			<td class="cell_ouen cell_left cell_KintaiClosable21" nowrap><%= apMeisaiOuenData(48,xIdx) %></td>
			<% '警告設定 %>
			<td  nowrap><span style="font-size:13pt">
            <% If Cstr(apMeisaiOuenData(72,xIdx)) = "1" Then %>
			    <%=xWarningSign%>&nbsp;&nbsp;
			<% End IF %>
			</span></td>
		</tr>
		<%
			xShukkinOuenShokei    = Ccur(xShukkinOuenShokei) + Ccur(cfNullToZero(apMeisaiOuenData(44,xIdx)))
			xTanka1OuenJikanShokei = Ccur(xTanka1OuenJikanShokei) + Ccur(cfNullToZero(apMeisaiOuenData(40,xIdx)))
			xTanka2OuenJikanShokei = Ccur(xTanka2OuenJikanShokei) + Ccur(cfNullToZero(apMeisaiOuenData(41,xIdx)))
			xTanka3OuenJikanShokei = Ccur(xTanka3OuenJikanShokei) + Ccur(cfNullToZero(apMeisaiOuenData(42,xIdx)))
			xTanka4OuenJikanShokei = Ccur(xTanka4OuenJikanShokei) + Ccur(cfNullToZero(apMeisaiOuenData(43,xIdx)))
			xJituroOuenShokei     = Ccur(xJituroOuenShokei) + Ccur(cfNullToZero(apMeisaiOuenData(39,xIdx)))
		    xKotuhiOuenShokei     = Ccur(xKotuhiOuenShokei) + Ccur(cfNullToZero(apMeisaiOuenData(59,xIdx)))
		    xJinkenhiOuenShokei   = Ccur(xJinkenhiOuenShokei) + Ccur(cfNullToZero(apMeisaiOuenData(45,xIdx)))
            xJinkenhiOuenRuiKeiShokei = Ccur(xJinkenhiOuenRuiKeiShokei) + Ccur(cfNullToZero(apMeisaiOuenData(46,xIdx)))
		       Next %>
		<tr>
			<td class="sub_cell_field cell_center" colspan="3" nowrap>小計</td>
			<% '実労時間 %>
			<td class="sub_cell_field cell_right" nowrap>
			<%= afDecimalOrSexagesimal(xJituroOuenShokei, apIntTimeDisplayMethod) %>
			</td>
			<td class="sub_cell_field cell_center" nowrap></td>
			<% '単価1時間 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable5" nowrap><%= afDecimalOrSexagesimal(xTanka1OuenJikanShokei, apIntTimeDisplayMethod) %></td>
			<td class="sub_cell_field cell_right cell_KintaiClosable5" nowrap></td>
			<% '単価2時間 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable6" nowrap><%= afDecimalOrSexagesimal(xTanka2OuenJikanShokei, apIntTimeDisplayMethod) %></td>
			<td class="sub_cell_field cell_right cell_KintaiClosable6" nowrap></td>
			<% '単価3時間 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable7" nowrap><%= afDecimalOrSexagesimal(xTanka3OuenJikanShokei, apIntTimeDisplayMethod) %></td>
			<td class="sub_cell_field cell_right cell_KintaiClosable7" nowrap></td>
			<% '単価4時間 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable8" nowrap><%= afDecimalOrSexagesimal(xTanka4OuenJikanShokei, apIntTimeDisplayMethod) %></td>
			<td class="sub_cell_field cell_right cell_KintaiClosable8" nowrap></td>
			<% '早出～深夜時間外 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable9" nowrap></td>
			<td class="sub_cell_field cell_right cell_KintaiClosable10" nowrap></td>
			<td class="sub_cell_field cell_right cell_KintaiClosable11" nowrap></td>
			<td class="sub_cell_field cell_right cell_KintaiClosable12" nowrap></td>
			<% '出勤 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable13" nowrap><%= xShukkinOuenShokei %></td>
			<% '有休 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable13" nowrap></td>
			<% '欠勤 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable13" nowrap></td>
			<% 'ｶｳﾝﾄ1回数 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable14" nowrap></td>
			<td class="sub_cell_field cell_right cell_KintaiClosable14" nowrap></td>
			<% 'ｶｳﾝﾄ2回数 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable15" nowrap></td>
			<td class="sub_cell_field cell_right cell_KintaiClosable15" nowrap></td>
			<% 'ｶｳﾝﾄ3回数 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable16" nowrap></td>
			<td class="sub_cell_field cell_right cell_KintaiClosable16" nowrap></td>
			<% 'ｶｳﾝﾄ金額合計 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable17" nowrap></td>
			<% '交通費 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable18" nowrap>
			<%= FormatNumber(xKotuhiOuenShokei, 0, 0, 0, -1) %>
			</td>
			<% '人件費 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable19" nowrap>
			<%= FormatNumber(xJinkenhiOuenShokei, 0, 0, 0, -1) %>
			</td>
			<% '人件費累計 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable20" nowrap>
			<%= FormatNumber(xJinkenhiOuenRuiKeiShokei, 0, 0, 0, -1) %>
			</td>
			<td class="sub_cell_field cell_left cell_KintaiClosable21" nowrap></td>
			<td  nowrap></td>
		</tr>
		<% End If %>
		<tr>
			<td class="sub_cell_field cell_center" colspan="3" nowrap>合計</td>
			<% '実労時間 %>
			<td class="sub_cell_field cell_right" nowrap><%= afDecimalOrSexagesimal((xJituroShokei + xJituroOuenShokei), apIntTimeDisplayMethod) %></td>
			<td class="sub_cell_field cell_center" nowrap></td>
			<% '単価1時間 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable5" nowrap>
			<%= afDecimalOrSexagesimal((xTanka1JikanGokei + xTanka1OuenJikanShokei), apIntTimeDisplayMethod) %>
			</td>
			<td class="sub_cell_field cell_right cell_KintaiClosable5" nowrap></td>
			<% '単価2時間 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable6" nowrap>
			<%= afDecimalOrSexagesimal((xTanka2JikanGokei + xTanka2OuenJikanShokei), apIntTimeDisplayMethod) %>
			</td>
			<td class="sub_cell_field cell_right cell_KintaiClosable6" nowrap></td>
			<% '単価3時間 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable7" nowrap>
			<%= afDecimalOrSexagesimal((xTanka3JikanGokei + xTanka3OuenJikanShokei), apIntTimeDisplayMethod) %>
			</td>
			<td class="sub_cell_field cell_right cell_KintaiClosable7" nowrap></td>
			<% '単価4時間 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable8" nowrap>
			<%= afDecimalOrSexagesimal((xTanka4JikanGokei + xTanka4OuenJikanShokei), apIntTimeDisplayMethod) %>
			</td>
			<td class="sub_cell_field cell_right cell_KintaiClosable8" nowrap></td>
			<% '早出 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable9" nowrap>
			<%= afDecimalOrSexagesimal(xHayadeGokei, apIntTimeDisplayMethod) %>
			</td>
			<% '時間外 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable10" nowrap>
			<%= afDecimalOrSexagesimal(xJikangaiGokei, apIntTimeDisplayMethod) %>
			</td>
			<% '深夜 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable11" nowrap>
			<%= afDecimalOrSexagesimal(xShinyaGokei, apIntTimeDisplayMethod) %>
			</td>
			<% '深夜時間外 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable12" nowrap>
			<%= afDecimalOrSexagesimal(xShinyaJikangaiGokei, apIntTimeDisplayMethod) %>
			</td>
			<% '出勤 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable13" nowrap>
			<%= xShukkinGokei + xShukkinOuenShokei %>
			</td>
			<% '有休 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable13" nowrap>
			<%= xYuukyuGokei %>
			</td>
			<% '欠勤 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable13" nowrap>
			<%= xKekkinGokei %>
			</td>
			<% 'ｶｳﾝﾄ1回数 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable14" nowrap>
			<%= FormatNumber(xCount1KaiGokei, 0, -1, 0, -1) %>
			</td>
			<% 'ｶｳﾝﾄ1金額 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable14" nowrap>
			<%= FormatNumber(xCount1KinGokei, 0, -1, 0, -1) %>
			</td>
			<% 'ｶｳﾝﾄ2回数 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable15" nowrap>
			<%= FormatNumber(xCount2KaiGokei, 0, -1, 0, -1) %>
			</td>
			<% 'ｶｳﾝﾄ2金額 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable15" nowrap>
			<%= FormatNumber(xCount2KinGokei, 0, -1, 0, -1) %>
			</td>
			<% 'ｶｳﾝﾄ3回数 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable16" nowrap>
			<%= FormatNumber(xCount3KaiGokei, 0, -1, 0, -1) %>
			</td>
			<% 'ｶｳﾝﾄ3金額 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable16" nowrap>
			<%= FormatNumber(xCount3KinGokei, 0, -1, 0, -1) %>
			</td>
			<% 'ｶｳﾝﾄ金額合計 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable17" nowrap>
			<%= FormatNumber(xCountKingakuGokei, 0, -1, 0, -1) %>
			</td>
			<% '交通費 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable18" nowrap>
			<%= FormatNumber(xKotuhiShokei + xKotuhiOuenShokei, 0, 0, 0, -1) %>
			</td>
			<% '人件費 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable19" nowrap>
			<%= FormatNumber(xJinkenhiShokei + xJinkenhiOuenShokei, 0, 0, 0, -1) %>
			</td>
			<% '人件費累計 %>
			<td class="sub_cell_field cell_right cell_KintaiClosable20" nowrap>
			<%= FormatNumber(xJinkenhiRuiKeiShokei + xJinkenhiOuenRuiKeiShokei, 0, 0, 0, -1) %>
			</td>
			<td class="sub_cell_field cell_left cell_KintaiClosable21" nowrap></td>
			<td  nowrap></td>
		</tr>
	</tbody>	
	</table>
</div>
<input type="hidden" id="idHidSortNo" value="<%=apintSort%>">
<script language="javascript">
<!--
    asSetBtnDispStyle();
    // 前へ次へボタン表示制御
    function asSetBtnDispStyle() {
        var xCnt = <%= apIntKaiPageKeyCnt %>;
        var xSelIdx = document.frmMeisai.selKaiPage.selectedIndex;
	
        if(xCnt == 1) {
            $("#imgSubPrevData").css("visibility", "hidden");
            $("#imgSubNextData").css("visibility", "hidden");
        } else if(xCnt-1 == xSelIdx) {
            $("#imgSubPrevData").css("visibility", "visible");
            $("#imgSubNextData").css("visibility", "hidden");
        } else {
            if (xSelIdx == 0) {
                $("#imgSubPrevData").css("visibility", "hidden");
                $("#imgSubNextData").css("visibility", "visible");
            } else {
                $("#imgSubPrevData").css("visibility", "visible");
                $("#imgSubNextData").css("visibility", "visible");
            }
        }
    }
    // 作成日付設定
    $("input[name='hidStrDateTime']").val("<%=apstrDateTime%>");
    //-->
</script>
<%
	afCreateHtmlMeisaiAjax = True
End Function
%>
