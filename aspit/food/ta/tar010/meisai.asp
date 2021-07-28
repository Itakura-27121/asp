<!-- meisai.asp Rev 21.6.14 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->

<%
	Dim agintPageCount				'ページカウント
	Dim xIdxNow                     '表示データインデックス
	Dim apstrUriageNm               '売上名称
	Dim apblnBackBtn                '戻るボタン
	Dim apblnNextBtn                '次へボタン
	Dim apbstrPDFGoukei             'PDF全店出力ボタン
	Dim apstrDispKigyoCD            '(ｼﾞｰｻﾞｰのみ)表示企業CD
	Dim apstrDispKigyoNm			'(ｼﾞｰｻﾞｰのみ)表示企業名称
	DIm arrSelKigyoCD               '企業CD
	Dim arrSelTenpoID               '店舗ID
	Dim arrSelTenpoName             '店舗名称
	Dim arrSelKigyoTenpoTxt			'企業CD+店舗CD
	Dim agintSelKigyoTenpoTxt       '選択企業CD+店舗CD
	Dim agintSelTenpoID             '選択店舗ID
	Dim agintSelKigyoID             '選択企業ID
	Dim agintmobileflg				'端末判定用ﾌﾗｸﾞ
    Dim apstrUriage			        '売上入力画面
    Dim apstrNippou			        '売上日報入力画面
    Dim apstrNewaribiki			    '値割引支払内訳
    Dim apstrJisekihibetu			'値割引支払内訳
    Dim apstrTorikeshi              'レシート取消照会
    Dim apstrNyuryokSeni            '入力画面遷移用    
    Dim apstrNyuryokSeniNm          '入力画面遷移名称用    
	Dim apstrBetuSoUriage			'総売上日計
	Dim agstrRuikeiSoUriage			'総売上累計
	Dim apstrBetuWariSu				'割引日計数
	Dim agstrRuikeiWariSu			'割引累計数
	Dim apstrBetuWari				'割引日計金額
	Dim agstrRuikeiWari				'割引累計金額
	Dim apstrBetuNebikiSu			'値引日計数
	Dim agstrRuikeiNebikiSu			'割引累計数
	Dim apstrBetuNebiki				'値引日計金額
	Dim agstrRuikeiNebiki			'値引累計金額
	Dim apstrBetuHansokuSu			'販促券日計数
	Dim agstrRuikeiHansokuSu		'販促券累計数
	Dim apstrBetuHansoku			'販促券日計金額
	Dim agstrRuikeiHansoku			'販促券累計金額
	Dim apstrBetuNebikigo			'値引後売上日計金額
	Dim agstrRuikeiNebikigo			'値引後売上累計金額
	Dim apstrBetuService			'サービス日計金額
	Dim agstrRuikeiService			'サービス累計金額
	Dim apstrBetuJunuri				'純売上日計
	Dim agstrRuikeiJunuri			'純売上累計
	Dim apstrBetuSotoZei			'外税日計
	Dim agstrRuikeiSotoZei			'外税累計
	Dim apstrBetuUchZei				'内税日計
	Dim agstrRuikeiUchZei			'内税累計
	Dim apstrBetuHikaZei			'非課税日計
	Dim agstrRuikeiHikaZei			'非課税累計
	Dim apstrBetuShohiZei			'消費税日計
	Dim agstrRuikeiShohiZei			'消費税累計
	Dim apstrBetuUchShohiZei		'内税消費税日計
	Dim agstrRuikeiUchShohiZei		'内税消費税累計
	Dim apstrBetuGokei				'合計日計
	Dim agstrRuikeiGokei			'合計累計
	Dim apstrBetuKumiSuSu			'組数日計数
	Dim agstrRuikeiKumiSuSu			'組数累計数
	Dim apstrBetuKumiSu				'組数日計金額
	Dim agstrRuikeiKumiSu			'組数累計金額
	Dim apstrBetuKyakuSuSu			'客数日計数
	Dim agstrRuikeiKyakuSuSu		'客数累計数
	Dim apstrBetuKyakuSu			'客数日計金額
	Dim agstrRuikeiKyakuSu			'客数累計金額
	Dim apstrBetuSekiKaitenSu		'席回転率日計数
	Dim agstrRuikeiSekiKaitenSu		'席回転率累計数
	Dim apstrBetuSekiKaiten			'席回転率日計金額
	Dim agstrRuikeiSekiKaiten		'席回転率累計金額
	Dim apstrBetuTsuboKaitenSu		'坪回転率日計数
	Dim agstrRuikeiTsuboKaitenSu	'坪回転率累計数
	Dim apstrBetuTsuboKaiten		'坪回転率日計金額
	Dim agstrRuikeiTsuboKaiten		'坪回転率累計金額
	Dim apstrBetuJinjiUriageSu		'人時売上高日計数
	Dim agstrRuikeiJinjiUriageSu	'人時売上高累計数
	Dim apstrBetuJinjiUriage		'人時売上高日計金額
	Dim agstrRuikeiJinjiUriage		'人時売上高累計金額
	Dim apstrBetuJinjiSekyaku		'人時接客数日計金額
	Dim agstrRuikeiJinjiSekyaku		'人時接客数累計金額
	Dim apstrBetuUriageYosanSu		'売上予算日計数
	Dim agstrRuikeiUriageYosanSu	'売上予算累計数
	Dim apstrBetuUriageYosan		'売上予算日計金額
	Dim agstrRuikeiUriageYosan		'売上予算累計金額
	Dim apstrBetuKyakuYosanSu		'客数予算日計数
	Dim agstrRuikeiKyakuYosanSu		'客数予算累計数
	Dim apstrBetuKyakuYosan			'客数予算日計金額
	Dim agstrRuikeiKyakuYosan		'客数予算累計金額
	Dim apstrBetuGenkinSu			'現金日計数
	Dim agstrRuikeiGenkinSu			'現金累計数
	Dim apstrBetuGenkin				'現金日計金額
	Dim agstrRuikeiGenkin			'現金累計金額
	Dim apstrBetuCreditSu			'クレジット日計数
	Dim agstrRuikeiTCreditSu		'クレジット累計数
	Dim apstrBetuCredit				'クレジット日計金額
	Dim agstrRuikeiTCredit			'クレジット累計金額
	Dim apstrBetuKinKenSu			'金券日計数
	Dim agstrRuikeiKinKenSu			'金券累計数
	Dim apstrBetuKinKen				'金券日計金額
	Dim agstrRuikeiKinKen			'金券累計金額
	Dim apstrBetuCooponAriSu		'クーポン(釣銭あり)日計数
	Dim agstrRuikeiCooponAriSu		'クーポン(釣銭あり)累計数
	Dim apstrBetuCooponAri			'クーポン(釣銭あり)日計金額
	Dim agstrRuikeiCooponAri		'クーポン(釣銭あり)累計金額
	Dim apstrBetuCooponNasiSu		'クーポン(釣銭なし)日計数
	Dim agstrRuikeiCooponNasiSu		'クーポン(釣銭なし)累計数
	Dim apstrBetuCooponNasi			'クーポン(釣銭なし)日計金額
	Dim agstrRuikeiCooponNasi		'クーポン(釣銭なし)累計金額
	Dim apstrBetukakeuriSu			'掛売日計数
	Dim agstrRuikeikakeuriU			'掛売累計数
	Dim apstrBetukakeuri			'掛売日計金額
	Dim agstrRuikeikakeuri			'掛売累計金額
	Dim apstrBetuNinni1Su			'任意設定１日計数
	Dim agstrRuikeiNinni1Su			'任意設定１累計数
	Dim apstrBetuNinni1				'任意設定１日計金額
	Dim agstrRuikeiNinni1			'任意設定１累計金額
	Dim apstrBetuNinni2Su			'任意設定２日計数
	Dim agstrRuikeiNinni2Su			'任意設定２累計数
	Dim apstrBetuNinni2				'任意設定２日計金額
	Dim agstrRuikeiNinni2			'任意設定２累計金額
	Dim apstrBetuSonotaSu			'その他日計数
	Dim agstrRuikeiSonotaSu			'その他累計数
	Dim apstrBetuSonota				'その他日計金額
	Dim agstrRuikeiSonota			'その他日計累計
	Dim apstrBetuHasuSu				'端数日計数
	Dim agstrRuikeiHasuSu			'端数累計数
	Dim apstrBetuHasu				'端数日計金額
	Dim agstrRuikeiHasu				'端数累計金額
	Dim apstrBetuSagaku				'差額日計
	Dim agstrRuikeiSagaku			'差額累計
	Dim apstrBetuModosiSu			'戻し日計数
	Dim agstrRuikeiModosiSu			'戻し累計数
	Dim apstrBetuModosi				'戻し日計金額
	Dim agstrRuikeiModosi			'戻し累計金額
	Dim apstrBetuTeiseiSu			'訂正日計数
	Dim agstrRuikeiTeiseiSu			'訂正累計数
	Dim apstrBetuTeisei				'訂正日計金額
	Dim agstrRuikeiTeisei			'訂正累計金額
	Dim apstrBetuJunbi				'準備金日計
	Dim agstrRuikeiJunbi			'準備金累計
	Dim apstrBetuGenkinUriage		'現金売上日計
	Dim agstrRuikeiGenkinUriage		'現金売上累計
	Dim apstrBetuNyukinSu			'入金日計数
	Dim agstrRuikeiNyukinSu			'入金累計数
	Dim apstrBetuNyukin				'入金日計金額
	Dim agstrRuikeiNyukin			'入金累計金額
	Dim apstrBetuShukinSu			'出金日計数
	Dim agstrRuikeiShukinSu			'出金累計数
	Dim apstrBetuShukin				'出金日計金額
	Dim agstrRuikeiShukin			'出金累計金額
	Dim apstrBetuHenkinSu			'返金日計数
	Dim agstrRuikeiHenkinSu			'返金累計数
	Dim apstrBetuHenkin				'返金日計金額
	Dim agstrRuikeiHenkin			'返金累計金額
	Dim apstrBetuRiron				'理論残高日計
	Dim agstrRuikeiRiron			'理論残高累計
	Dim apstrBetuReji				'レジ残高日計
	Dim agstrRuikeiReji				'レジ残高累計
	Dim apstrBetuKaFusoku			'過不足日計
	Dim agstrRuikeiKaFusoku			'過不足累計
	Dim apstrBetuShireJunbi			'仕入準備金日計
	Dim agstrRuikeiShireJunbi		'仕入準備金累計
	Dim apstrBetuShire				'仕入金日計
	Dim agstrRuikeiSHire			'仕入金累計
	Dim apstrBetuKurikosi			'繰越準備金日計
	Dim agstrRuikeiKurikosi			'繰越準備金累計
	Dim apstrBetuKaishu				'釣銭回収額日計
	Dim agstrRuikeiKaishu			'釣銭回収額累計
	Dim apstrBetuGinko				'銀行入金額日計
	Dim agstrRuikeiGinko			'銀行入金額累計
	Dim apstrBetuNyukingo			'入金後過不足日計
	Dim agstrRuikeiNyukingo			'入金後過不足累計
	Dim apstrMeisho					'名称
	Dim	agstrKaisu					'回数
	Dim apstrKingaku				'金額
	Dim agstrKinshu10000			'日計金種10000
	Dim agstrKinshu5000				'日計金種5000
	Dim agstrKinshu2000				'日計金種2000
	Dim agstrKinshu1000				'日計金種1000
	Dim agstrKinshu500				'日計金種500
	Dim agstrKinshu100				'日計金種100
	Dim agstrKinshu50				'日計金種50
	Dim agstrKinshu10				'日計金種10
	Dim agstrKinshu5				'日計金種5
	Dim agstrKinshu1				'日計金種1
	Dim apintKoumoku1Nm				'項目1名称
	Dim apintKoumoku2Nm				'項目2名称
	Dim apstrBetuNewaribiki			'値割引税
	Dim agstrRuikeiNewaribiki		'値割引税
	Dim apstrKikanFrom		        '対象期間FROM
	Dim agstrKikanTO		        '対象期間TO
    Dim apstrBetuhandySu            'ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数日計
    Dim apstrBetuhandy              'ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額日計
    Dim apstrBetuBeforeKaikeiSu     '会計前一括取消件数日計
    Dim apstrBetuBeforeKaikei       '会計前一括取消金額日計
    Dim agstrRuikeihandySu          'ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数累計
    Dim agstrRuikeihandy            'ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額累計
    Dim agstrRuikeiBeforeKaikeiSu   '会計前一括取消件数累計
    Dim agstrRuikeiBeforeKaikei     '会計前一括取消金額累計
	Dim agstrBetuNinni1Su
	Dim agstrBetuNinni1
	Dim agstrBetuNinni2Su
	Dim agstrBetuNinni2
	Dim apstrBetuSotoZeiHyojun         '外税日計_標準税率分
	Dim apstrBetuSotoZeiKeigen         '外税日計_軽減税率分
	Dim apstrBetuUchZeiHyojun          '内税日計_標準税率分
	Dim apstrBetuUchZeiKeigen          '内税日計_軽減税率分
	Dim apstrBetuShohiZeiHyojun        '消費税日計_標準税率分
	Dim apstrBetuShohiZeiKeigen        '消費税日計_軽減税率分
	Dim apstrBetuUchShohiZeiHyojun     '内税消費税日計_標準税率分
	Dim apstrBetuUchShohiZeiKeigen     '内税消費税日計_軽減税率分
	Dim agstrRuikeiSotoZeiHyojun       '外税累計_標準税率分
	Dim agstrRuikeiSotoZeiKeigen       '外税累計_軽減税率分
	Dim agstrRuikeiUchZeiHyojun        '内税累計_標準税率分
	Dim agstrRuikeiUchZeiKeigen        '内税累計_軽減税率分
	Dim agstrRuikeiShohiZeiHyojun      '消費税累計_標準税率分
	Dim agstrRuikeiShohiZeiKeigen      '消費税累計_軽減税率分
	Dim agstrRuikeiUchShohiZeiHyojun   '内税消費税累計_標準税率分
	Dim agstrRuikeiUchShohiZeiKeigen   '内税消費税累計_軽減税率分
	Dim apintCommentFlg                '注釈ﾌﾗｸﾞ

%>
<%
Function asMakeHtml(apMeisai,apMeisaiCnt)
'************************************************************************
'*  関数名　　: Sub asMakeHtml() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする  by T.Yamamura
'*  更新履歴　: 2015/05/29 任意設定２累計数の取得項目の誤りを修正  by 佐藤
'*            : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'*            : Rev 17.8.28  No.17_041 SVA_売上日報の SESSIONID と作成日時の項目順変更に対応 by 松尾
'*            : Rev 19.08.29 No.18_015 軽減税率対応(s-57)  by 白水
'*            : Rev 19.10.30 No.19_035  ios12,android9対応(s-978)  by 川浪
'*            : Rev 21.6.14   No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'************************************************************************    
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"

	agintmobileflg = request("hidmobileflg")

	select case Request("hidPhase")
	case "0"
		agintPageCount = 1
		xIdxNow = 0
    case "2"
 		agintPageCount = CLng(Request("hidPageCount")) + 1
    case "3"
		agintPageCount = CLng(Request("hidPageCount")) - 1		 
    case "4"
		agintPageCount = CLng(Request("hidPageCount")) + 1
	end select
	    		
	Dim agstrTenpoNm()
	Dim agstrTenpoCd()
	Redim agstrTenpoNm(apMeisaiCnt)
	Redim agstrTenpoCd(apMeisaiCnt)
	xIdy = 0
	xIdxNow = 0
	For xIdx = 0 To apMeisaiCnt - 1
		if xIdx = 0 then
			agstrTenpoNm(xIdy) = apMeisai(8,xIdx)
			agstrTenpoCd(xIdy) = apMeisai(6,xIdx)
			xIdy = 	xIdy+1
		else if apMeisai(8,xIdx-1) <> apMeisai(8,xIdx) then
					agstrTenpoNm(xIdy) = apMeisai(8,xIdx)
					agstrTenpoCd(xIdy) = apMeisai(6,xIdx)
					xIdy = 	xIdy+1
		           if Cstr(agintPageCount) = Cstr(xIdy) then
			           xIdxNow = xIdx
	               end if
			  end if							
		end if		
	next

    agintRuikeiFlg         = cfFormatCommaNumber(apMeisai(251,xIdxNow),0)               '累計フラグ
		
	apstrBetuSoUriage      = cfFormatCommaNumber(apMeisai(11,xIdxNow),0)				'総売上日計
	apstrBetuWariSu        = cfFormatCommaNumber(apMeisai(12,xIdxNow),0)				'割引日計数
	apstrBetuWari          = cfFormatCommaNumber(apMeisai(13,xIdxNow),0)				'割引日計金額
	apstrBetuNebikiSu      = cfFormatCommaNumber(apMeisai(14,xIdxNow),0)				'値引日計数
	apstrBetuNebiki        = cfFormatCommaNumber(apMeisai(15,xIdxNow),0)				'値引日計金額
	apstrBetuHansokuSu     = cfFormatCommaNumber(apMeisai(16,xIdxNow),0)				'販促券日計数
	apstrBetuHansoku       = cfFormatCommaNumber(apMeisai(17,xIdxNow),0)				'販促券日計金額
	apstrBetuNebikigo      = cfFormatCommaNumber(apMeisai(70,xIdxNow),0)				'値引後売上日計金額
	apstrBetuService       = cfFormatCommaNumber(apMeisai(18,xIdxNow),0)				'サービス日計金額
	apstrBetuJunuri        = cfFormatCommaNumber(apMeisai(19,xIdxNow),0)				'純売上日計
	apstrBetuSotoZei       = cfFormatCommaNumber(apMeisai(20,xIdxNow),0)				'外税日計
	apstrBetuUchZei        = cfFormatCommaNumber(apMeisai(21,xIdxNow),0)				'内税日計
	apstrBetuHikaZei       = cfFormatCommaNumber(apMeisai(22,xIdxNow),0)				'非課税日計
	apstrBetuShohiZei      = cfFormatCommaNumber(apMeisai(23,xIdxNow),0)				'消費税日計
	apstrBetuUchShohiZei   = cfFormatCommaNumber(apMeisai(24,xIdxNow),0)				'内税消費税日計
	apstrBetuGokei         = cfFormatCommaNumber(apMeisai(71,xIdxNow),0)				'合計日計
	apstrBetuKumiSuSu      = cfFormatCommaNumber(apMeisai(25,xIdxNow),0)				'組数日計数
	apstrBetuKumiSu        = cfFormatCommaNumber(apMeisai(78,xIdxNow),0)				'組数日計金額
	apstrBetuKyakuSuSu     = cfFormatCommaNumber(apMeisai(26,xIdxNow),0)				'客数日計数
	apstrBetuKyakuSu       = cfFormatCommaNumber(apMeisai(79,xIdxNow),0)				'客数日計金額
	apstrBetuSekiKaitenSu  = cfRoundFormatNumber(apMeisai(80,xIdxNow),2)	            '席回転率日計数
	apstrBetuSekiKaiten    = cfFormatCommaNumber(apMeisai(81,xIdxNow),0)				'席回転率日計金額
	apstrBetuTsuboKaitenSu = cfRoundFormatNumber(apMeisai(82,xIdxNow),2)	            '坪回転率日計数
	apstrBetuTsuboKaiten   = cfFormatCommaNumber(apMeisai(83,xIdxNow),0)				'坪回転率日計金額
	apstrBetuJinjiUriageSu = cfRoundFormatNumber(apMeisai(77,xIdxNow),2)	            '人時売上高日計数
	apstrBetuJinjiUriage   = cfFormatCommaNumber(apMeisai(84,xIdxNow),0)				'人時売上高日計金額
	apstrBetuJinjiSekyaku  = cfRoundFormatNumber(apMeisai(85,xIdxNow),3)				'人時接客数日計金額
	apstrBetuUriageYosanSu = cfRoundFormatNumber(apMeisai(86,xIdxNow),2)	            '売上予算日計数
	apstrBetuUriageYosan   = cfFormatCommaNumber(apMeisai(76,0),0)					    '売上予算日計金額
	apstrBetuKyakuYosanSu  = cfRoundFormatNumber(apMeisai(87,xIdxNow),2)	            '客数予算日計数
	apstrBetuKyakuYosan    = cfFormatCommaNumber(apMeisai(75,xIdxNow),0)				'客数予算日計金額
	apstrBetuGenkinSu      = cfFormatCommaNumber(apMeisai(27,xIdxNow),0)				'現金日計数
	apstrBetuGenkin        = cfFormatCommaNumber(apMeisai(28,xIdxNow),0)				'現金日計金額
	apstrBetuCreditSu      = cfFormatCommaNumber(apMeisai(29,xIdxNow),0)				'クレジット日計数
	apstrBetuCredit        = cfFormatCommaNumber(apMeisai(30,xIdxNow),0)				'クレジット日計金額
	apstrBetuKinKenSu      = cfFormatCommaNumber(apMeisai(31,xIdxNow),0)				'金券日計金額
	apstrBetuKinKen        = cfFormatCommaNumber(apMeisai(32,xIdxNow),0)				'金券日計金額
	apstrBetuCooponAriSu   = cfFormatCommaNumber(apMeisai(33,xIdxNow),0)				'クーポン(釣銭あり)日計数
	apstrBetuCooponAri     = cfFormatCommaNumber(apMeisai(34,xIdxNow),0)				'クーポン(釣銭あり)日計金額
	apstrBetuCooponNasiSu  = cfFormatCommaNumber(apMeisai(35,xIdxNow),0)				'クーポン(釣銭なし)日計数
	apstrBetuCooponNasi    = cfFormatCommaNumber(apMeisai(36,xIdxNow),0)				'クーポン(釣銭なし)日計金額
	apstrBetukakeuriSu     = cfFormatCommaNumber(apMeisai(37,xIdxNow),0)				'掛売日計数
	apstrBetukakeuri       = cfFormatCommaNumber(apMeisai(38,xIdxNow),0)				'掛売日計金額
	apintKoumoku1Nm			 = apMeisai(156,xIdxNow)					                '項目1名称
	If apintKoumoku1Nm = "" then '名称がNULLの場合値もNULL
		agstrBetuNinni1Su      = ""		'任意設定１数
		agstrBetuNinni1        = ""		'任意設定１金額
	Else
		agstrBetuNinni1Su      = cfFormatCommaNumber(apMeisai(252,xIdxNow),0)		'任意設定１数
		agstrBetuNinni1        = cfFormatCommaNumber(apMeisai(253,xIdxNow),0)		'任意設定１金額
    End If

	apintKoumoku2Nm			 = apMeisai(158,xIdxNow)					            '項目2名称
	If apintKoumoku2Nm = "" then '名称がNULLの場合値もNULL
		agstrBetuNinni2Su      = ""		'任意設定２数
		agstrBetuNinni2        = ""		'任意設定２金額
	Else
		agstrBetuNinni2Su      = cfFormatCommaNumber(apMeisai(254,xIdxNow),0)		'任意設定２数
		agstrBetuNinni2        = cfFormatCommaNumber(apMeisai(255,xIdxNow),0)		'任意設定２金額
    End If
	apstrBetuSonotaSu      = cfFormatCommaNumber(apMeisai(256,xIdxNow),0)			'その他日計数
	apstrBetuSonota        = cfFormatCommaNumber(apMeisai(257,xIdxNow),0)			'その他日計金額
	apstrBetuHasuSu        = cfFormatCommaNumber(apMeisai(39,xIdxNow),0)				'端数日計数
	apstrBetuHasu          = cfFormatCommaNumber(apMeisai(40,xIdxNow),0)				'端数日計金額
	apstrBetuSagaku        = cfFormatCommaNumber(apMeisai(72,xIdxNow),0)				'差額日計
    apstrBetuModosiSu      = cfFormatCommaNumber(apMeisai(41,xIdxNow),0)				'戻し日計数
	apstrBetuModosi        = cfFormatCommaNumber(apMeisai(42,xIdxNow),0)				'戻し日計金額
	apstrBetuTeiseiSu      = cfFormatCommaNumber(apMeisai(43,xIdxNow),0)				'訂正日計数
	apstrBetuTeisei        = cfFormatCommaNumber(apMeisai(44,xIdxNow),0)				'訂正日計数
	apstrBetuJunbi         = cfFormatCommaNumber(apMeisai(45,xIdxNow),0)				'準備金日計
	apstrBetuNyukinSu      = cfFormatCommaNumber(apMeisai(46,xIdxNow),0)				'入金日計数
	apstrBetuNyukin        = cfFormatCommaNumber(apMeisai(47,xIdxNow),0)				'入金日計金額
	apstrBetuShukinSu      = cfFormatCommaNumber(apMeisai(48,xIdxNow),0)				'出金日計数
	apstrBetuShukin        = cfFormatCommaNumber(apMeisai(49,xIdxNow),0)				'出金日計金額
	apstrBetuHenkinSu      = cfFormatCommaNumber(apMeisai(50,xIdxNow),0)				'返金日計数
	apstrBetuHenkin	       = cfFormatCommaNumber(apMeisai(51,xIdxNow),0)				'返金日計金額
	apstrBetuRiron         = cfFormatCommaNumber(apMeisai(73,xIdxNow),0)				'理論残高日計
	apstrBetuReji          = cfFormatCommaNumber(apMeisai(52,xIdxNow),0)				'レジ残高日計
	apstrBetuKaFusoku      = cfFormatCommaNumber(apMeisai(55,xIdxNow),0)				'過不足日計
	apstrBetuKaishu		   = cfFormatCommaNumber(apMeisai(54,xIdxNow),0)				'釣銭回収額日計
	apstrBetuGinko	       = cfFormatCommaNumber(apMeisai(53,xIdxNow),0)				'銀行入金額日計
    if agintJyoken = 3 then
	    apstrBetuShireJunbi = cfFormatCommaNumber(apMeisai(56,xIdxNow),0)			'仕入準備金日計
	    apstrBetuShire      = cfFormatCommaNumber(apMeisai(57,xIdxNow),0)			'仕入金日計
	    apstrBetuKurikosi   = cfFormatCommaNumber(apMeisai(58,xIdxNow),0)			'繰越準備金日計
	    apstrBetuNyukingo   = cfFormatCommaNumber(apMeisai(59,xIdxNow),0)			'入金後過不足日計
    end if
    if agintRuikeiFlg = 1 then 
		agstrRuikeiSoUriage      = cfFormatCommaNumber(apMeisai(88,xIdxNow),0)		'総売上累計
		agstrRuikeiWariSu        = cfFormatCommaNumber(apMeisai(89,xIdxNow),0)		'割引累計数
		agstrRuikeiWari          = cfFormatCommaNumber(apMeisai(90,xIdxNow),0)		'割引累計金額
		agstrRuikeiNebikiSu      = cfFormatCommaNumber(apMeisai(91,xIdxNow),0)		'割引累計数
		agstrRuikeiNebiki        = cfFormatCommaNumber(apMeisai(92,xIdxNow),0)		'値引累計金額
		agstrRuikeiHansokuSu     = cfFormatCommaNumber(apMeisai(93,xIdxNow),0)		'販促券累計数
		agstrRuikeiHansoku       = cfFormatCommaNumber(apMeisai(94,xIdxNow),0)		'販促券累計金額
		agstrRuikeiNebikigo      = cfFormatCommaNumber(apMeisai(137,xIdxNow),0)		'値引後売上累計金額
		agstrRuikeiService       = cfFormatCommaNumber(apMeisai(95,xIdxNow),0)		'サービス累計金額
		agstrRuikeiJunuri        = cfFormatCommaNumber(apMeisai(96,xIdxNow),0)		'純売上累計
		agstrRuikeiSotoZei       = cfFormatCommaNumber(apMeisai(97,xIdxNow),0)		'外税累計
		agstrRuikeiUchZei        = cfFormatCommaNumber(apMeisai(98,xIdxNow),0)		'内税累計
		agstrRuikeiHikaZei       = cfFormatCommaNumber(apMeisai(99,xIdxNow),0)		'非課税累計
		agstrRuikeiShohiZei      = cfFormatCommaNumber(apMeisai(100,xIdxNow),0)		'消費税累計
		agstrRuikeiUchShohiZei   = cfFormatCommaNumber(apMeisai(101,xIdxNow),0)		'内税消費税累計
		agstrRuikeiGokei         = cfFormatCommaNumber(apMeisai(138,xIdxNow),0)		'合計累計	
		agstrRuikeiKumiSuSu      = cfFormatCommaNumber(apMeisai(102,xIdxNow),0)		'組数累計数
		agstrRuikeiKumiSu        = cfFormatCommaNumber(apMeisai(145,xIdxNow),0)		'組数累計金額
		agstrRuikeiKyakuSuSu     = cfFormatCommaNumber(apMeisai(103,xIdxNow),0)		'客数累計数
		agstrRuikeiKyakuSu       = cfFormatCommaNumber(apMeisai(146,xIdxNow),0)		'客数累計金額
		agstrRuikeiSekiKaitenSu  = cfRoundFormatNumber(apMeisai(147,xIdxNow),2)     '席回転率累計数
		agstrRuikeiSekiKaiten    = cfFormatCommaNumber(apMeisai(148,xIdxNow),0)		'席回転率累計金額
		agstrRuikeiTsuboKaitenSu = cfRoundFormatNumber(apMeisai(149,xIdxNow),2)     '坪回転率累計数
		agstrRuikeiTsuboKaiten   = cfFormatCommaNumber(apMeisai(150,xIdxNow),0)		'坪回転率累計金額
		agstrRuikeiJinjiUriageSu = cfRoundFormatNumber(apMeisai(144,xIdxNow),2)		'人時売上高累計数
		agstrRuikeiJinjiUriage   = cfFormatCommaNumber(apMeisai(151,xIdxNow),0)		'人時売上高累計金額
		agstrRuikeiJinjiSekyaku  = cfRoundFormatNumber(apMeisai(152,xIdxNow),3)		'人時接客数累計金額
		agstrRuikeiUriageYosanSu = cfRoundFormatNumber(apMeisai(153,xIdxNow),2)     '売上予算累計数
		agstrRuikeiUriageYosan   = cfFormatCommaNumber(apMeisai(143,xIdxNow),0)		'売上予算累計金額
		agstrRuikeiKyakuYosanSu  = cfRoundFormatNumber(apMeisai(154,xIdxNow),2)     '客数予算累計数
		agstrRuikeiKyakuYosan    = cfFormatCommaNumber(apMeisai(142,xIdxNow),0)		'客数予算累計金額
		agstrRuikeiGenkinSu      = cfFormatCommaNumber(apMeisai(104,xIdxNow),0)		'現金累計数
		agstrRuikeiGenkin        = cfFormatCommaNumber(apMeisai(105,xIdxNow),0)		'現金累計金額
		agstrRuikeiTCreditSu     = cfFormatCommaNumber(apMeisai(106,xIdxNow),0)		'クレジット累計数
		agstrRuikeiTCredit       = cfFormatCommaNumber(apMeisai(107,xIdxNow),0)		'クレジット累計金額
		agstrRuikeiKinKenSu      = cfFormatCommaNumber(apMeisai(108,xIdxNow),0)		'金券累計数
		agstrRuikeiKinKen        = cfFormatCommaNumber(apMeisai(109,xIdxNow),0)		'金券累計金額
		agstrRuikeiCooponAriSu   = cfFormatCommaNumber(apMeisai(110,xIdxNow),0)		'クーポン(釣銭あり)累計数
		agstrRuikeiCooponAri     = cfFormatCommaNumber(apMeisai(111,xIdxNow),0)		'クーポン(釣銭あり)累計金額
		agstrRuikeiCooponNasiSu  = cfFormatCommaNumber(apMeisai(112,xIdxNow),0)		'クーポン(釣銭なし)累計数
		agstrRuikeiCooponNasi    = cfFormatCommaNumber(apMeisai(113,xIdxNow),0)		'クーポン(釣銭なし)累計金額
		agstrRuikeikakeuriU      = cfFormatCommaNumber(apMeisai(114,xIdxNow),0)		'掛売累計数
		agstrRuikeikakeuri       = cfFormatCommaNumber(apMeisai(115,xIdxNow),0)		'掛売累計金額
		If apintKoumoku1Nm = "" then '名称がNULLの場合値もNULL
			agstrRuikeiNinni1Su      = ""		'任意設定１累計数
			agstrRuikeiNinni1        = ""		'任意設定１累計金額
		Else
			agstrRuikeiNinni1Su      = cfFormatCommaNumber(apMeisai(258,xIdxNow),0)		'任意設定１累計数
			agstrRuikeiNinni1        = cfFormatCommaNumber(apMeisai(259,xIdxNow),0)		'任意設定１累計金額
		End If
		If apintKoumoku2Nm = "" then '名称がNULLの場合値もNULL
			agstrRuikeiNinni2Su      = ""		'任意設定２累計数
			agstrRuikeiNinni2        = ""		'任意設定２累計金額
		Else
			agstrRuikeiNinni2Su      = cfFormatCommaNumber(apMeisai(260,xIdxNow),0)		'任意設定２累計数
			agstrRuikeiNinni2        = cfFormatCommaNumber(apMeisai(261,xIdxNow),0)		'任意設定２累計金額
		End If
		agstrRuikeiSonotaSu      = cfFormatCommaNumber(apMeisai(262,xIdxNow),0)		'その他累計数
		agstrRuikeiSonota        = cfFormatCommaNumber(apMeisai(263,xIdxNow),0)		'その他累計金額
		agstrRuikeiHasuSu        = cfFormatCommaNumber(apMeisai(116,xIdxNow),0)		'端数累計数
		agstrRuikeiHasu          = cfFormatCommaNumber(apMeisai(117,xIdxNow),0)		'端数累計金額
		agstrRuikeiSagaku        = cfFormatCommaNumber(apMeisai(139,xIdxNow),0)		'差額累計
		agstrRuikeiModosiSu      = cfFormatCommaNumber(apMeisai(118,xIdxNow),0)		'戻し累計数
		agstrRuikeiModosi        = cfFormatCommaNumber(apMeisai(119,xIdxNow),0)		'戻し累計金額
		agstrRuikeiTeiseiSu	     = cfFormatCommaNumber(apMeisai(120,xIdxNow),0)		'訂正累計数
		agstrRuikeiTeisei        = cfFormatCommaNumber(apMeisai(121,xIdxNow),0)		'訂正累計金額
		agstrRuikeiJunbi         = cfFormatCommaNumber(apMeisai(122,xIdxNow),0)		'準備金累計
		agstrRuikeiNyukinSu	     = cfFormatCommaNumber(apMeisai(123,xIdxNow),0)		'入金累計数
		agstrRuikeiNyukin        = cfFormatCommaNumber(apMeisai(124,xIdxNow),0)		'入金累計金額
		agstrRuikeiShukinSu	     = cfFormatCommaNumber(apMeisai(125,xIdxNow),0)		'出金累計数
		agstrRuikeiShukin        = cfFormatCommaNumber(apMeisai(126,xIdxNow),0)		'出金累計金額
		agstrRuikeiHenkinSu	     = cfFormatCommaNumber(apMeisai(127,xIdxNow),0)		'返金累計数
		agstrRuikeiHenkin        = cfFormatCommaNumber(apMeisai(128,xIdxNow),0)		'返金累計金額
		agstrRuikeiRiron         = cfFormatCommaNumber(apMeisai(140,xIdxNow),0)		'理論残高累計
		agstrRuikeiReji          = cfFormatCommaNumber(apMeisai(129,xIdxNow),0)		'レジ残高累計
		agstrRuikeiKaFusoku      = cfFormatCommaNumber(apMeisai(132,xIdxNow),0)		'過不足累計
		agstrRuikeiKaishu        = cfFormatCommaNumber(apMeisai(131,xIdxNow),0)		'釣銭回収額累計
		agstrRuikeiGinko         = cfFormatCommaNumber(apMeisai(130,xIdxNow),0)		'銀行入金額累計
		if agintJyoken = 3 then
			agstrRuikeiShireJunbi = cfFormatCommaNumber(apMeisai(133,xIdxNow),0)		'仕入準備金累計
			agstrRuikeiSHire      = cfFormatCommaNumber(apMeisai(134,xIdxNow),0)		'仕入金累計
			agstrRuikeiKurikosi   = cfFormatCommaNumber(apMeisai(135,xIdxNow),0)		'繰越準備金累計
			agstrRuikeiNyukingo   = cfFormatCommaNumber(apMeisai(136,xIdxNow),0)		'入金後過不足累計
        end if
	end if
	apstrBetuNewaribiki    = cfFormatCommaNumber(apMeisai(265,xIdxNow),0)			'値割引税
    if agintRuikeiFlg = 1 then 
		agstrRuikeiNewaribiki  = cfFormatCommaNumber(apMeisai(266,xIdxNow),0)		    '値割引税累計
	End If
	agstrKinshu10000 =  apMeisai(60,xIdxNow)								'日計金種10000
	agstrKinshu5000	=	apMeisai(61,xIdxNow)								'日計金種5000
	agstrKinshu2000	=	apMeisai(62,xIdxNow)								'日計金種2000
	agstrKinshu1000	=	apMeisai(63,xIdxNow)								'日計金種1000
	agstrKinshu500	=	apMeisai(64,xIdxNow)								'日計金種500
	agstrKinshu100	=	apMeisai(65,xIdxNow)								'日計金種100
	agstrKinshu50	=	apMeisai(66,xIdxNow)								'日計金種50
	agstrKinshu10	=	apMeisai(67,xIdxNow)								'日計金種10
	agstrKinshu5	=	apMeisai(68,xIdxNow)								'日計金種5
	agstrKinshu1	=	apMeisai(69,xIdxNow)								'日計金種1
    apstrNow        =   apMeisai(1,xIdxNow)                                 '現在日時
	apstrKikanFrom	= apMeisai(246,xIdxNow)	'対象期間FROM
	agstrKikanTO	= apMeisai(247,xIdxNow)	'対象期間TO

    apstrBetuhandySu            = cfFormatCommaNumber(apMeisai(267,xIdxNow),0)		'ﾊﾝﾃﾞｨﾒﾆｭｰ取消日計数
	apstrBetuhandy              = cfFormatCommaNumber(apMeisai(268,xIdxNow),0)		'ﾊﾝﾃﾞｨﾒﾆｭｰ取消日計金額
	apstrBetuBeforeKaikeiSu     = cfFormatCommaNumber(apMeisai(269,xIdxNow),0)		'会計前一括取消日計数
	apstrBetuBeforeKaikei       = cfFormatCommaNumber(apMeisai(270,xIdxNow),0)		'会計前一括取消日計数
    agstrRuikeihandySu          = cfFormatCommaNumber(apMeisai(271,xIdxNow),0)		'ﾊﾝﾃﾞｨﾒﾆｭｰ取消累計数
	agstrRuikeihandy            = cfFormatCommaNumber(apMeisai(272,xIdxNow),0)		'ﾊﾝﾃﾞｨﾒﾆｭｰ取消累計金額
	agstrRuikeiBeforeKaikeiSu	= cfFormatCommaNumber(apMeisai(273,xIdxNow),0)		'会計前一括取消累計数
	agstrRuikeiBeforeKaikei     = cfFormatCommaNumber(apMeisai(274,xIdxNow),0)		'会計前一括取消累計金額

	agstrHeader = apMeisai(245,xIdxNow)

	apstrBetuSotoZeiHyojun         = cfFormatCommaNumber(apMeisai(275,xIdxNow),0)       '外税日計_標準税率分
	apstrBetuSotoZeiKeigen         = cfFormatCommaNumber(apMeisai(276,xIdxNow),0)		'外税日計_軽減税率分
	apstrBetuUchZeiHyojun          = cfFormatCommaNumber(apMeisai(277,xIdxNow),0)		'内税日計_標準税率分
	apstrBetuUchZeiKeigen          = cfFormatCommaNumber(apMeisai(278,xIdxNow),0)		'内税日計_軽減税率分
	apstrBetuShohiZeiHyojun        = cfFormatCommaNumber(apMeisai(279,xIdxNow),0)		'消費税日計_標準税率分
	apstrBetuShohiZeiKeigen        = cfFormatCommaNumber(apMeisai(280,xIdxNow),0)		'消費税日計_軽減税率分
	apstrBetuUchShohiZeiHyojun     = cfFormatCommaNumber(apMeisai(281,xIdxNow),0)		'内税消費税日計_標準税率分
	apstrBetuUchShohiZeiKeigen     = cfFormatCommaNumber(apMeisai(282,xIdxNow),0)		'内税消費税日計_軽減税率分

	agstrRuikeiSotoZeiHyojun       = cfFormatCommaNumber(apMeisai(283,xIdxNow),0)       '外税累計_標準税率分
	agstrRuikeiSotoZeiKeigen       = cfFormatCommaNumber(apMeisai(284,xIdxNow),0)		'外税累計_軽減税率分
	agstrRuikeiUchZeiHyojun        = cfFormatCommaNumber(apMeisai(285,xIdxNow),0)		'内税累計_標準税率分
	agstrRuikeiUchZeiKeigen        = cfFormatCommaNumber(apMeisai(286,xIdxNow),0)		'内税累計_軽減税率分
	agstrRuikeiShohiZeiHyojun      = cfFormatCommaNumber(apMeisai(287,xIdxNow),0)		'消費税累計_標準税率分
	agstrRuikeiShohiZeiKeigen      = cfFormatCommaNumber(apMeisai(288,xIdxNow),0)		'消費税累計_軽減税率分
	agstrRuikeiUchShohiZeiHyojun   = cfFormatCommaNumber(apMeisai(289,xIdxNow),0)		'内税消費税累計_標準税率分
	agstrRuikeiUchShohiZeiKeigen   = cfFormatCommaNumber(apMeisai(290,xIdxNow),0)		'内税消費税累計_軽減税率分

	apintCommentFlg  = CInt(apMeisai(291,xIdxNow))                                      '軽減税率注釈ﾌﾗｸﾞ

	'コメント判定
	Select Case apintUriage
		Case "1"
			apstrUriageNm = "純売上（税込）"		
		Case "2"
			apstrUriageNm = "純売上（税抜）"
		Case "3"
			apstrUriageNm = "総売上（税込）"
		Case "4"
			apstrUriageNm = "総売上（税抜）"		
	End Select

	'対象期間判定用カウント取得(総合計時のみ)
	If Cstr(agintJyoken) = "1" Or Cstr(agintJyoken) = "2" Then
		If Cstr(apMeisai(2,xIdxNow)) = "99999999999999" Then
			xMeisaiCnt = afJudgeGoukeiOutput
			If CLng(xMeisaiCnt) > 1  Then
				'データ無し
				asDisplayMsg("11")
				Exit Function	
			End If	
		End if
	End If

	apintMeisaiCnt = 1
					
	'**** 明細表示 ***************************************************
		If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
			'スマートフォン用
			Call asMakeHtml_List_mobile(apMeisai,apMeisaiCnt)
		Else
			'PC用 	    
			Call asMakeHtml_List(apMeisai,apMeisaiCnt)
		End If

End Function
%>


<%
Function asMakeHtml_List(apMeisai,apMeisaiCnt)
'************************************************************************
'*  関数名　　: Sub asMakeHtml_List() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする  by T.Yamamura
'*  更新履歴　: 2015/05/29 販促券の単位を「組」⇒「枚」に修正  by 佐藤
'*            : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'*            : Rev 19.08.29 No.18_015 軽減税率対応(s-57)  by 白水
'************************************************************************    
%>
<form name="frmMeisai">
<% 
	Call asMakeHtml_Info()
    '変数定義
    Dim asteriskMark
    Dim commentMessage
    If apintCommentFlg = 1 Then
        asteriskMark   = "　※2"
        commentMessage = "※2は、標準税率と軽減税率の合算値と一致しない場合があります。"
    Else
        asteriskMark   = ""
        commentMessage = ""
    End If
%>
<div id="divMeisaiHtml">	
    <table width="1000px" class="tbl_radius">
		<tr>
		    <td align="left" class="cell_left" width="700px">
		    ※印は<%=apstrUriageNm%>による計算値です
		    </td>
		    <td class="cell_left">
		    * チケット／クレジット売上 *
		    </td>
		</tr>
		<tr>
		    <td align="left" class="cell_left" width="700px" colspan="2">
		    <span class="color-red"><%=commentMessage%>
		    </td>
		</tr>
	</table>
	<table width="1100px" class="tbl_Meisai">
		<td align="left" class="cell_left" width="700px" valign="top">
			<table align="left" width="700px">
				<tr>
					<td colspan="10" >
						<table width="100%" class="tbl_radius tbl_shadow tbl_border">
							<tr>
								<td class="cell_header" colspan="2" style="width:24%"></td>
								<td class="cell_header" align="center" style="width:15%">日計</td>
								<td class="cell_header" align="center" style="width:8%"></td>
								<td class="cell_header" align="center" style="width:15%">累計</td>
								<td class="cell_header" align="center" style="width:8%"></td>
								<td class="cell_header" align="center" style="width:15%">日計</td>
								<td class="cell_header" align="center" style="width:15%">累計</td>
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;総　売　上</td>
								<td class="cell_field"></td> <!-- 日計 -->
								<td class="cell_field" align="center"></td> <!-- 単位 -->
								<td class="cell_field"></td> <!-- 累計 -->
								<td class="cell_field" align="center"></td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuSoUriage%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiSoUriage%></td> <!-- 累計 -->
							</tr>
							<tr>
							<%If Not cfCheckUseFunction_t("TAR83",false) Then%>
								<td class="cell_header" colspan="2" style="width:25%">&nbsp;&nbsp;&nbsp;割　引</td>
							<%Else%>
								<td class="cell_header" colspan="2" style="width:25%"><p>&nbsp;&nbsp;&nbsp;<a HREF="#" onClick="asLinkSubmit('<%=apstrNewaribiki%>','1');">割　引</a></p></td>
							<%End if%>
								<td class="cell_field" align="right"><%=apstrBetuWariSu%></td> <!-- 日計 -->
								<td class="cell_field" align="center">組</td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=agstrRuikeiWariSu%></td> <!-- 累計 -->
								<td class="cell_field" align="center">組</td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuWari%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiWari%></td> <!-- 累計 -->
							</tr>
							<tr>
							<%If Not cfCheckUseFunction_t("TAR83",false) Then%>
								<td class="cell_header" colspan="2" style="width:25%">&nbsp;&nbsp;&nbsp;値　引</td>
							<%Else%>
								<td class="cell_header" colspan="2"><p>&nbsp;&nbsp;&nbsp;<a HREF="#" onClick="asLinkSubmit('<%=apstrNewaribiki%>','1');">値　引</a></p></td>
							<%End if%>
								<td class="cell_field" align="right"><%=apstrBetuNebikiSu%></td> <!-- 日計 -->
								<td class="cell_field" align="center">組</td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=agstrRuikeiNebikiSu%></td> <!-- 累計 -->
								<td class="cell_field" align="center">組</td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuNebiki%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiNebiki%></td> <!-- 累計 -->
							</tr>
							<tr>
							<%If Not cfCheckUseFunction_t("TAR83",false) Then%>
								<td class="cell_header" colspan="2" style="width:25%">&nbsp;&nbsp;&nbsp;販促券</td>
							<%Else%>
								<td class="cell_header" colspan="2"><p>&nbsp;&nbsp;&nbsp;<a HREF="#" onClick="asLinkSubmit('<%=apstrNewaribiki%>','1');">販促券</a></p></td>
							<%End if%>
								<td class="cell_field" align="right"><%=apstrBetuHansokuSu%></td> <!-- 日計 -->
								<td class="cell_field" align="center">枚</td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=agstrRuikeiHansokuSu%></td> <!-- 累計 -->
								<td class="cell_field" align="center">枚</td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuHansoku%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiHansoku%></td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;値引後売上</td>
								<td class="cell_field"></td> <!-- 日計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field"></td> <!-- 累計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuNebikigo%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiNebikigo%></td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;サービス料</td>
								<td class="cell_field"></td> <!-- 日計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field"></td> <!-- 累計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuService%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiService%></td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;純　売　上</td>
								<td class="cell_field"></td> <!-- 日計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field"></td> <!-- 累計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuJunuri%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiJunuri%></td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;外税対象売上<%=asteriskMark%></td>
								<td class="cell_field"></td> <!-- 日計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field"></td> <!-- 累計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuSotoZei%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiSotoZei%></td> <!-- 累計 -->
							</tr>
                            <% If agintReducedtaxrateItemOutputFlg = 1 Then %>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;標準税率分</td>
								<td class="cell_field"></td> <!-- 日計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field"></td> <!-- 累計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuSotoZeiHyojun%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiSotoZeiHyojun%></td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;軽減税率分</td>
								<td class="cell_field"></td> <!-- 日計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field"></td> <!-- 累計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuSotoZeiKeigen%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiSotoZeiKeigen%></td> <!-- 累計 -->
							</tr>
                            <% End If %>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;内税対象売上<%=asteriskMark%></td>
								<td class="cell_field"></td> <!-- 日計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field"></td> <!-- 累計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuUchZei%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiUchZei%></td> <!-- 累計 -->
							</tr>
                            <% If agintReducedtaxrateItemOutputFlg = 1 Then %>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;標準税率分</td>
								<td class="cell_field"></td> <!-- 日計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field"></td> <!-- 累計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuUchZeiHyojun%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiUchZeiHyojun%></td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;軽減税率分</td>
								<td class="cell_field"></td> <!-- 日計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field"></td> <!-- 累計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuUchZeiKeigen%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiUchZeiKeigen%></td> <!-- 累計 -->
							</tr>
                            <% End If %>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;非課税対象売上</td>
								<td class="cell_field"></td> <!-- 日計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field"></td> <!-- 累計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuHikaZei%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiHikaZei%></td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;消　費　税<%=asteriskMark%></td>
								<td class="cell_field"></td> <!-- 日計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field"></td> <!-- 累計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuShohiZei%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiShohiZei%></td> <!-- 累計 -->
							</tr>
                            <% If agintReducedtaxrateItemOutputFlg = 1 Then %>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;標準税率分</td>
								<td class="cell_field"></td> <!-- 日計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field"></td> <!-- 累計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuShohiZeiHyojun%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiShohiZeiHyojun%></td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;軽減税率分</td>
								<td class="cell_field"></td> <!-- 日計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field"></td> <!-- 累計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuShohiZeiKeigen%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiShohiZeiKeigen%></td> <!-- 累計 -->
							</tr>
                            <% End If %>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;(内税消費税)<%=asteriskMark%></td>
								<td class="cell_field"></td> <!-- 日計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field"></td> <!-- 累計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuUchShohiZei%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiUchShohiZei%></td> <!-- 累計 -->
							</tr>
                            <% If agintReducedtaxrateItemOutputFlg = 1 Then %>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;標準税率分</td>
								<td class="cell_field"></td> <!-- 日計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field"></td> <!-- 累計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuUchShohiZeiHyojun%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiUchShohiZeiHyojun%></td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;軽減税率分</td>
								<td class="cell_field"></td> <!-- 日計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field"></td> <!-- 累計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuUchShohiZeiKeigen%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiUchShohiZeiKeigen%></td> <!-- 累計 -->
							</tr>
                            <% End If %>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;値割引税</td>
								<td class="cell_field"></td> <!-- 日計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field"></td> <!-- 累計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuNewaribiki%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiNewaribiki%></td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;合　計</td>
								<td class="cell_field"></td> <!-- 日計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field"></td> <!-- 累計 -->
								<td class="cell_field"></td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuGokei%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiGokei%></td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;組数／組単価 ※</td>
								<td class="cell_field" align="right"><%=apstrBetuKumiSuSu%></td> <!-- 日計 -->
								<td class="cell_field" align="center">組</td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=agstrRuikeiKumiSuSu%></td> <!-- 累計 -->
								<td class="cell_field" align="center">組</td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuKumiSu%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiKumiSu%></td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;客数／客単価 ※</td>
								<td class="cell_field" align="right"><%=apstrBetuKyakuSuSu%></td> <!-- 日計 -->
								<td class="cell_field" align="center">名</td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=agstrRuikeiKyakuSuSu%></td> <!-- 累計 -->
								<td class="cell_field" align="center">名</td> <!-- 単位 -->
								<td class="cell_field" align="right"><%=apstrBetuKyakuSu%></td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiKyakuSu%></td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;席回転率／席単価 ※</td>
		    					<td class="cell_field" align="right"><%=apstrBetuSekiKaitenSu%></td> <!-- 日計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiSekiKaitenSu%></td> <!-- 累計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuSekiKaiten%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiSekiKaiten%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;坪回転率／坪単価 ※</td>
		    					<td class="cell_field" align="right"><%=apstrBetuTsuboKaitenSu%></td> <!-- 日計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiTsuboKaitenSu%></td> <!-- 累計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuTsuboKaiten%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiTsuboKaiten%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2"><p>&nbsp;労働時間／人時売上高 ※</a></p></td>
		    					<td class="cell_field" align="right"><%=apstrBetuJinjiUriageSu%></td> <!-- 日計 -->
		    					<td class="cell_field" align="center">Ｈ</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiJinjiUriageSu%></td> <!-- 累計 -->
		    					<td class="cell_field" align="center">Ｈ</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuJinjiUriage%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiJinjiUriage%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2"><p>&emsp;&emsp;&emsp;&emsp;&emsp;&nbsp;人時接客数</a></p></td>
		    					<td class="cell_field" align="right"></td> <!-- 日計 -->
		    					<td class="cell_field" align="center"></td> <!-- 単位 -->
		    					<td class="cell_field" align="right"></td> <!-- 累計 -->
		    					<td class="cell_field" align="center"></td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuJinjiSekyaku%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiJinjiSekyaku%></td> <!-- 累計 -->
							</tr>
							<tr>
								<%If (agintJyoken = "2" Or agintJyoken = "3") And cfCheckUseFunction_t("TAR18",false) Then%>
		    					<td class="cell_header" colspan="2"><p>&nbsp;<a HREF="#" onClick="asLinkSubmit('<%=apstrJisekihibetu%>','0');">予算比／売上予算 ※</a></p></td>
		    					<%Else%>
		    					<td class="cell_header" colspan="2"><p>&nbsp;予算比／売上予算 ※</p></td>
		    					<%End If%>
		    					<td class="cell_field" align="right"><%=apstrBetuUriageYosanSu%></td> <!-- 日計 -->
		    					<td class="cell_field" align="center">％</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiUriageYosanSu%></td> <!-- 累計 -->
		    					<td class="cell_field" align="center">％</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuUriageYosan%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiUriageYosan%></td> <!-- 累計 -->
							</tr>
							<tr>
								<%If (agintJyoken = "2" Or agintJyoken = "3") And cfCheckUseFunction_t("TAR18",false) Then%>
		    					<td class="cell_header" colspan="2"><p>&nbsp;<a HREF="#" onClick="asLinkSubmit('<%=apstrJisekihibetu%>','0');">予算比／客数予算</a></p></td>
		    					<%Else%>
		    					<td class="cell_header" colspan="2"><p>&nbsp;予算比／客数予算</p></td>
		    					<%End If%>
		    					<td class="cell_field" align="right"><%=apstrBetuKyakuYosanSu%></td> <!-- 日計 -->
		    					<td class="cell_field" align="center">％</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiKyakuYosanSu%></td> <!-- 累計 -->
		    					<td class="cell_field" align="center">％</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuKyakuYosan%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiKyakuYosan%></td> <!-- 累計 -->
							</tr>
							<tr>
							<%If Not cfCheckUseFunction_t("TAR83",false) Then%>
		    					<td class="cell_header" rowspan="11" style="width:3%">支払内訳</td>
							<%Else%>
		    					<td class="cell_header" rowspan="11" style="width:3%"><p><a HREF="#" onClick="asLinkSubmit('<%=apstrNewaribiki%>','2');">支払内訳</a></p></td>
							<%End if%>
		    					<td class="cell_header">&nbsp;現金</td>
		    					<td class="cell_field" align="right"><%=apstrBetuGenkinSu%></td> <!-- 日計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiGenkinSu%></td> <!-- 累計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuGenkin%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiGenkin%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header">&nbsp;クレジット</td>
		    					<td class="cell_field" align="right"><%=apstrBetuCreditSu%></td> <!-- 日計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiTCreditSu%></td> <!-- 累計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuCredit%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiTCredit%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header">&nbsp;金券</td>
		    					<td class="cell_field" align="right"><%=apstrBetuKinKenSu%></td> <!-- 日計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiKinKenSu%></td> <!-- 累計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuKinKen%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiKinKen%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header">&nbsp;クーポン（釣銭あり）</td>
		    					<td class="cell_field" align="right"><%=apstrBetuCooponAriSu%></td> <!-- 日計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiCooponAriSu%></td> <!-- 累計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuCooponAri%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiCooponAri%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header">&nbsp;クーポン（釣銭なし）</td>
		    					<td class="cell_field" align="right"><%=apstrBetuCooponNasiSu%></td> <!-- 日計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiCooponNasiSu%></td> <!-- 累計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuCooponNasi%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiCooponNasi%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header">&nbsp;掛売</td>
		    					<td class="cell_field" align="right"><%=apstrBetukakeuriSu%></td> <!-- 日計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeikakeuriU%></td> <!-- 累計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetukakeuri%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeikakeuri%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header">&nbsp;<%=apintKoumoku1Nm%></td>
		    					<td class="cell_field" align="right"><%=agstrBetuNinni1Su%></td> <!-- 日計 -->
		    					<td class="cell_field" align="center">
		    					<% If apintKoumoku1Nm <> "" then '名称がNULLの場合値もNULL %>
		    					件
		    					<% End If%>
		    					</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiNinni1Su%></td> <!-- 累計 -->
		    					<td class="cell_field" align="center">
		    					<% If apintKoumoku1Nm <> "" then '名称がNULLの場合値もNULL %>
		    					件
		    					<% End If%>
		    					</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrBetuNinni1%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiNinni1%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header">&nbsp;<%=apintKoumoku2Nm%></td>
		    					<td class="cell_field" align="right"><%=agstrBetuNinni2Su%></td> <!-- 日計 -->
		    					<td class="cell_field" align="center">
		    					<% If apintKoumoku2Nm <> "" then '名称がNULLの場合値もNULL %>
		    					件
		    					<% End If%>
		    					</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiNinni2Su%></td> <!-- 累計 -->
		    					<td class="cell_field" align="center">
		    					<% If apintKoumoku2Nm <> "" then '名称がNULLの場合値もNULL %>
		    					件
		    					<% End If%>
		    					</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrBetuNinni2%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiNinni2%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header">&nbsp;その他</td>
		    					<td class="cell_field" align="right"><%=apstrBetuSonotaSu%></td> <!-- 日計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiSonotaSu%></td> <!-- 累計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuSonota%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiSonota%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header">&nbsp;端数値引</td>
		    					<td class="cell_field" align="right"><%=apstrBetuHasuSu%></td> <!-- 日計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiHasuSu%></td> <!-- 累計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuHasu%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiHasu%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header">&nbsp;差額</td>
		    					<td class="cell_field"></td> <!-- 日計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field"></td> <!-- 累計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuSagaku%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiSagaku%></td> <!-- 累計 -->
							</tr>
                            <tr>
                            <%If Cstr(apMeisai(2,xIdxNow)) = "99999999999999" Then%>
		    					<td class="cell_header" rowspan="4" style="width:3%">取消</td>
							<%Else%>
		    					<td class="cell_header" rowspan="4" style="width:3%"><p><a HREF="#" onClick="asLinkSubmit('<%=apstrTorikeshi%>','7');">取消</a></p></td>
							<%End if%>
                            <%If Cstr(apMeisai(2,xIdxNow)) = "99999999999999" Then%>
		    					<td class="cell_header" colspan="1">&nbsp;ﾊﾝﾃﾞｨﾒﾆｭｰ取消</td>
							<%Else%>
		    					<td class="cell_header" colspan="1"><p>&nbsp;<a HREF="#" onClick="asLinkSubmit('<%=apstrTorikeshi%>','3');">ﾊﾝﾃﾞｨﾒﾆｭｰ取消</a></p></td>
							<%End if%>
		    					<td class="cell_field" align="right"><%=apstrBetuhandySu%></td> <!-- 日計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeihandySu%></td> <!-- 累計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuhandy%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeihandy%></td> <!-- 累計 -->
							</tr>
							<tr>
                            <%If Cstr(apMeisai(2,xIdxNow)) = "99999999999999" Then%>
                                <td class="cell_header" colspan="1">&nbsp;POSﾒﾆｭｰ取消</td>
							<%Else%>
                                <td class="cell_header" colspan="1"><p>&nbsp;<a HREF="#" onClick="asLinkSubmit('<%=apstrTorikeshi%>','4');">POSﾒﾆｭｰ取消</a></p></td>
							<%End if%>
		    					<td class="cell_field" align="right"><%=apstrBetuTeiseiSu%></td> <!-- 日計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiTeiseiSu%></td> <!-- 累計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuTeisei%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiTeisei%></td> <!-- 累計 -->
							</tr>
							<tr>
                            <%If Cstr(apMeisai(2,xIdxNow)) = "99999999999999" Then%>
                                <td class="cell_header" colspan="1">&nbsp;会計前一括取消</td>
							<%Else%>
                                <td class="cell_header" colspan="1"><p>&nbsp;<a HREF="#" onClick="asLinkSubmit('<%=apstrTorikeshi%>','5');">会計前一括取消</a></p></td>
							<%End if%>
		    					<td class="cell_field" align="right"><%=apstrBetuBeforeKaikeiSu%></td> <!-- 日計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiBeforeKaikeiSu%></td> <!-- 累計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuBeforeKaikei%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiBeforeKaikei%></td> <!-- 累計 -->
							</tr>
							<tr>
                            <%If Cstr(apMeisai(2,xIdxNow)) = "99999999999999" Then%>
                                <td class="cell_header" colspan="1">&nbsp;会計後一括取消</td>
							<%Else%>
                                <td class="cell_header" colspan="1"><p>&nbsp;<a HREF="#" onClick="asLinkSubmit('<%=apstrTorikeshi%>','6');">会計後一括取消</a></p></td>
							<%End if%>
		    					<td class="cell_field" align="right"><%=apstrBetuModosiSu%></td> <!-- 日計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiModosiSu%></td> <!-- 累計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuModosi%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiModosi%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;準備金</td>
		    					<td class="cell_field"></td> <!-- 日計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field"></td> <!-- 累計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuJunbi%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiJunbi%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;現金売上</td>
		    					<td class="cell_field"></td> <!-- 日計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field"></td> <!-- 累計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuGenkin%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiGenkin%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2"><p>&nbsp;入　金</a></p></td>
		    					<td class="cell_field" align="right"><%=apstrBetuNyukinSu%></td> <!-- 日計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiNyukinSu%></td> <!-- 累計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuNyukin%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiNyukin%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2"><p>&nbsp;出　金</a></p></td>
		    					<td class="cell_field" align="right"><%=apstrBetuShukinSu%></td> <!-- 日計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiShukinSu%></td> <!-- 累計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuShukin%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiShukin%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2"><p>&nbsp;返　金</a></p></td>
		    					<td class="cell_field" align="right"><%=apstrBetuHenkinSu%></td> <!-- 日計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiHenkinSu%></td> <!-- 累計 -->
		    					<td class="cell_field" align="center">件</td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuHenkin%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiHenkin%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;理論残高</td>
		    					<td class="cell_field"></td> <!-- 日計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field"></td> <!-- 累計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuRiron%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiRiron%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;レジ残高</td>
		    					<td class="cell_field"></td> <!-- 日計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field"></td> <!-- 累計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuReji%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiReji%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;過不足</td>
		    					<td class="cell_field"></td> <!-- 日計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field"></td> <!-- 累計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuKaFusoku%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiKaFusoku%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;仕入準備金</td>
		    					<td class="cell_field"></td> <!-- 日計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field"></td> <!-- 累計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuShireJunbi%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiShireJunbi%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;仕入金</td>
		    					<td class="cell_field"></td> <!-- 日計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field"></td> <!-- 累計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuShire%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiSHire%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;繰越準備金</td>
		    					<td class="cell_field"></td> <!-- 日計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field"></td> <!-- 累計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuKurikosi%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiKurikosi%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;釣銭回収額</td>
		    					<td class="cell_field"></td> <!-- 日計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field"></td> <!-- 累計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuKaishu%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiKaishu%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;銀行入金額</td>
		    					<td class="cell_field"></td> <!-- 日計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field"></td> <!-- 累計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuGinko%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiGinko%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;入金後過不足</td>
		    					<td class="cell_field"></td> <!-- 日計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field"></td> <!-- 累計 -->
		    					<td class="cell_field"></td> <!-- 単位 -->
		    					<td class="cell_field" align="right"><%=apstrBetuNyukingo%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiNyukingo%></td> <!-- 累計 -->
							</tr>
	    				</table>
					</td>
				</tr>
				<tr>
					<td>
						<table width="100%" class="tbl_radius tbl_shadow tbl_border">
							<tr>
								<td class="cell_header" colspan="10" align="center">日計金種表</td>
							</tr>
							<tr>
								<td class="cell_header" width="10%" align="center">10,000</td>
								<td class="cell_header" width="10%" align="center">5,000</td>
								<td class="cell_header" width="10%" align="center">2,000</td>
								<td class="cell_header" width="10%" align="center">1,000</td>
								<td class="cell_header" width="10%" align="center">500</td>
								<td class="cell_header" width="10%" align="center">100</td>
								<td class="cell_header" width="10%" align="center">50</td>
								<td class="cell_header" width="10%" align="center">10</td>
								<td class="cell_header" width="10%" align="center">5</td>
								<td class="cell_header" width="10%" align="center">1</td>
							</tr>
							<tr>
								<td class="cell_field" align="right"><%=agstrKinshu10000%></td>
								<td class="cell_field" align="right"><%=agstrKinshu5000%></td>
								<td class="cell_field" align="right"><%=agstrKinshu2000%></td>
								<td class="cell_field" align="right"><%=agstrKinshu1000%></td>
								<td class="cell_field" align="right"><%=agstrKinshu500%></td>
								<td class="cell_field" align="right"><%=agstrKinshu100%></td>
								<td class="cell_field" align="right"><%=agstrKinshu50%></td>
								<td class="cell_field" align="right"><%=agstrKinshu10%></td>
								<td class="cell_field" align="right"><%=agstrKinshu5%></td>
								<td class="cell_field" align="right"><%=agstrKinshu1%></td>
							</tr>
						</table>
	    			</td>			
				</tr>
			</table>
		</td>
		<td class="tkcre" width="400px">
			<table class="tbl_radius tbl_shadow tbl_border" width="100%">
				<tr>
					<td class="cell_header" style="width:53%" align="center">名称</td>
					<td class="cell_header" style="width:20%" align="center">回数</td>
					<td class="cell_header" style="width:27%" align="center">金額</td>
				</tr>
<% 
	xIdx = xIdxNow	
	if xIdx = 0 then
%>
        <%If Not(IsNULL(apMeisai(612,xIdx))) Then %>
			<tr>
				<td class="cell_field" align="left"><%=apMeisai(610,xIdx)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(611,xIdx),0)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(612,xIdx),0)%></td>
			</tr>
        <%End If %>
        <%If Not(IsNULL(apMeisai(617,xIdx))) Then %>
			<tr>
				<td class="cell_field" align="left"><%=apMeisai(615,xIdx)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(616,xIdx),0)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(617,xIdx),0)%></td>
			</tr>
        <%End If %>
        <%If Not(IsNULL(apMeisai(622,xIdx))) Then %>
			<tr>
				<td class="cell_field" align="left"><%=apMeisai(620,xIdx)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(621,xIdx),0)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(622,xIdx),0)%></td>
			</tr>
        <%End If %>
        <%If Not(IsNULL(apMeisai(627,xIdx))) Then %>
			<tr>
				<td class="cell_field" align="left"><%=apMeisai(625,xIdx)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(626,xIdx),0)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(627,xIdx),0)%></td>
			</tr>
        <%End If %>
        <%If Not(IsNULL(apMeisai(632,xIdx))) Then %>
			<tr>
				<td class="cell_field" align="left"><%=apMeisai(630,xIdx)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(631,xIdx),0)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(632,xIdx),0)%></td>
			</tr>	
        <%End If %>

<%
		xIdx = xIdx +1
	end if		
    Do Until xIdx > UBound(apMeisai,2)
        If apMeisai(8,xIdx-1) <> apMeisai(8,xIdx) Then
            Exit Do
        End If
%>
        <%If Not(IsNULL(apMeisai(612,xIdx))) Then %>
			<tr>
				<td class="cell_field" align="left"><%=apMeisai(610,xIdx)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(611,xIdx),0)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(612,xIdx),0)%></td>
			</tr>
        <%End If %>
        <%If Not(IsNULL(apMeisai(617,xIdx))) Then %>
			<tr>
				<td class="cell_field" align="left"><%=apMeisai(615,xIdx)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(616,xIdx),0)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(617,xIdx),0)%></td>
			</tr>
        <%End If %>
        <%If Not(IsNULL(apMeisai(622,xIdx))) Then %>
			<tr>
				<td class="cell_field" align="left"><%=apMeisai(620,xIdx)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(621,xIdx),0)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(622,xIdx),0)%></td>
			</tr>
        <%End If %>
        <%If Not(IsNULL(apMeisai(627,xIdx))) Then %>
			<tr>
				<td class="cell_field" align="left"><%=apMeisai(625,xIdx)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(626,xIdx),0)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(627,xIdx),0)%></td>
			</tr>
        <%End If %>
        <%If Not(IsNULL(apMeisai(632,xIdx))) Then %>
			<tr>
				<td class="cell_field" align="left"><%=apMeisai(630,xIdx)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(631,xIdx),0)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(632,xIdx),0)%></td>
			</tr>	
        <%End If %>
<%
        xIdx = xIdx +1
    Loop
%>
			</table>
		</td>
	</table>	
</div>
<script Language="JavaScript">
<!--
    //明細条件をhiddenに設定
    jsSetHiddenMeisai();
    //検索ページに画面遷移に必要なデータを設定
    asSetPage();

//-->
</script>
</form>

<%
End Function
%>

<%
Function asMakeHtml_Info()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_Info() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする  by T.Yamamura
'*            : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'************************************************************************
    Dim xIdx
    Dim xSelKigyoCd
    Dim xDateF
    Dim xDateT
    Dim xstrDiv
 	
 	xSelKigyoCd = apstrSelKigyoCd
   
	Call afGetTenpoCdMisai(0)

    arrSelKigyoCD = split(apstrSelKigyoCd,",")
    arrSelTenpoID = split(apstrTenpoID,",")
    arrSelTenpoCD = split(apstrSelTenpoTxt,",")
	arrSelTenpoName = split(apstrSelTenpoName,",")
	arrSelKigyoTenpoTxt = split(apstrSelKigyoTenpoTxt,",")	
    agintSelTenpoID = Request("hidMeisaiselTenpo")
    agintSelKigyoID = Request("hidMeisaiselKigyo")
    agintSelKigyoTenpoTxt = Request("hidMeisaiselKigyoTenpo")

	'画面遷移先設定
    apstrUriage             = "../taf10" & Cstr(apintScreenId) & "/default.asp"		'売上入力画面
    apstrNippou             = "../taf11" & Cstr(apintScreenId) & "/default.asp"		'売上日報入力画面
    apstrNewaribiki         = "../tar83" & Cstr(apintScreenId) & "/default.asp"		'値割引支払内訳
    apstrJisekihibetu       = "../tar18" & Cstr(apintScreenId) & "/default.asp"		'予算実績日別
    apstrTorikeshi          = "../tafb5" & Cstr(apintScreenId) & "/default.asp"		'レシート取消照会

	xDateF = agintYearF & agintMonthF & agintDateF
	xDateT = agintYearT & agintMonthT & agintDateT

	'リンク先判定
	If (Cstr(request("rdoJyoken")) = "3" And Cstr(request("rdoKikan")) = "1") Or (Cstr(xDateF) = Cstr(xDateT) And Cstr(request("rdoKikan")) = "2" And Cstr(request("rdoJyoken")) = "3") Then
		apstrNyuryokSeni = apstrNippou
		apstrNyuryokSeniNm = "売上日報入力"		
 		If Not cfCheckUseFunction_t("TAF110",false) Then
			apstrNyuryokSeni = ""
			apstrNyuryokSeniNm = ""		
		End if			
   else
		apstrNyuryokSeni = apstrUriage
		apstrNyuryokSeniNm = "売上入力"		
		If Not cfCheckUseFunction_t("TAF100",false) Then
			apstrNyuryokSeni = ""
			apstrNyuryokSeniNm = ""		
		End if			
	End if
	     				
	'企業名判定
	If Cstr(apintScreenId) = "1" Then
		xKigyoTitle = "企業名(R)"
	End If
	If Cstr(apintScreenId) = "2" Then
		xKigyoTitle = "企業名(E)"
	End If
	'ｼﾞｰ・ｻﾞｰの場合は表示企業名称を取得
	if CLng(apintScreenId) = 1 or CLng(apintScreenId) = 2 then
		apstrDispKigyoCD = arrSelKigyoCD(0)			
		For xIdx = 0 To Ubound(arrSelTenpoCD)
			'If Cstr(agintSelTenpoID) = Cstr(arrSelTenpoCD(xIdx)) then
			If Cstr( right(("0000000" & agintSelKigyoID),8) & right(("00000" & agintSelTenpoID),5)) = Cstr(arrSelKigyoTenpoTxt(xIdx)) then
				apstrDispKigyoCD = arrSelKigyoCD(xIdx)
			End If
		Next
		
		If Not(afGetKigyoNm(apstrDispKigyoCD,xSelKigyoCd)) then
			exit function
		end if
	end if	

	'赤枠高さ調整
	if Cstr(Session("Wk_ComType")) <> CON_TENPO Then
		If (apintScreenId = 1 Or apintScreenId = 2) Then
			If apstrDispKigyoNm <> "" Then
				xstrDiv = "width:800px;height:50px;"
			Else
				xstrDiv = "width:800px;height:40px;"
			End If
		else
			xstrDiv = "width:800px;height:55px;"
		end if
	else
		xstrDiv = "width:800px;height:25px;"
	end if
		xstrDiv = "width:800px;"

	'ボタン表示判定
	'初期値設定
	apblnBackBtn = "hidden"
	apblnNextBtn = "visible"
	'戻るボタン
	If (Cstr(arrSelKigyoTenpoTxt(0)) <> Cstr( right(("0000000" & agintSelKigyoID),8) & right(("00000" & agintSelTenpoID),5))) And (agintSelTenpoID <> "") Then
		apblnBackBtn = "visible"
	End If

	'次へボタン	
	If Cstr(arrSelKigyoTenpoTxt(Ubound(arrSelTenpoCD)) = Cstr( right(("0000000" & agintSelKigyoID),8) & right(("00000" & agintSelTenpoID),5))) Or ubound(arrSelTenpoCD) < 1 Then
		apblnNextBtn = "hidden"
	End If
	
	'PDF全店出力ボタン
	if CLng(Request("tenpoKbn")) = 1 Or xIdy > 0 then
		xDispPDFAll = "display:block;"
	end if

Response.Charset = "Shift_JIS"
%>
<div style="width:810px;">
	<br>
	<table>
	  <tr>
	<%If Request("hidShuturyoku") <> "1" And Cstr(Session("Wk_ComType")) <> CON_TENPO Then %>
	    <td align="left" width="10px">
	      <img src="<%=G_CON_IMG_BTN_SUB_PREV_DATA%>" align="left" id="imgPrevPage" alt="前のデータ"
	           onclick="afPreview('3');" align="left" style="visibility:<%=apblnBackBtn%>;cursor:pointer;" />
	    </td>
	    <td width="10px">&nbsp;</td>
	    <td align="left">
	      <img src="<%=G_CON_IMG_BTN_SUB_NEXT_DATA%>"  align="left" id="imgNextPage" alt="次のデータ"
	           onclick="afPreview('2');" align="left" style="visibility:<%=apblnNextBtn%>;cursor:pointer;" />
	    </td>
	<% End If %>
	 </tr>	
    </table>
    <br>
	<div class="divMeisaiFrame">
			<table>
				<tr>
					<td width="60px">対象日</td>
					<td>：&nbsp;&nbsp;</td>
					<td><%=agstrHeader%></td>
				</tr>
				<% If Cstr(apintScreenId) = "1" or Cstr(apintScreenId) = "2" Then %>
				<tr>
					<td width="60px"><%=xKigyoTitle%></td>
					<td>：&nbsp;&nbsp;</td>
					<td><%=apstrDispKigyoNm%></td>
					</td>
				</tr>
				<%end if%>
			<% If Cstr(Session("Wk_ComType")) <> CON_TENPO Then %>
				<tr>
					<td width="60px">店舗名</td>
						<td>：&nbsp;&nbsp;</td>
						<td>
						<select size="1" name="selMeisaiTenpo" style="WIDTH:250px" onchange="afPreview('4');">
						<%For xIdx = 0 To Ubound(arrSelTenpoCD) %>
							<option value='<% = arrSelKigyoTenpoTxt(xIdx) %>'
							<%If Cstr( right(("0000000" & agintSelKigyoID),8) & right(("00000" & agintSelTenpoID),5)) = Cstr(arrSelKigyoTenpoTxt(xIdx)) then%>
								selected
							<%End If %>
						>
						<%If Cstr(arrSelKigyoTenpoTxt(xIdx)) = "9999999999999" Then %>
							★総合計★
						<%Else%>
							<%=arrSelTenpoName(xIdx)%>
						<%End If%>
						</option>
						<%Next%>
						</select>			
					</td>
				</tr>
			<%For xIdx = 0 To Ubound(arrSelTenpoCD) %>
				<input type="hidden" name="arrMeisaiKigyo[<%=xIdx%>]" value="<%=arrSelKigyoCD(xIdx)%>">
				<input type="hidden" name="arrMeisaiTenpo[<%=xIdx%>]" value="<%=arrSelTenpoCD(xIdx)%>">
			<%Next%>
			<%else%>
				<input type="hidden" name="selMeisaiTenpo" value="<%=Session("Wk_BrcCD")%>">
				<input type="hidden" name="arrMeisaiKigyo[0]" value="<%=Session("Wk_ComCD")%>">
				<input type="hidden" name="arrMeisaiTenpo[0]" value="<%=Session("Wk_BrcCD")%>">
			<%end if%>

			</table>
	</div>

			<input type="hidden" name="hidPhase"	value="1">
			<input type="hidden" name="selTenpo"	value="<%=aplngOwnerKigyoCD%>">
			<input type="hidden" name="hidMeisaiselTenpo" value=<%=agintSelTenpoID%>>
			<input type="hidden" name="hidMeisaiselKigyo" value=<%=agintSelKigyoID%>>
			<input type="hidden" name="hidMeisaiselKigyoTenpo" value=<%=agintSelKigyoTenpoTxt%>>
			<input type="hidden" name="selTenpoCd"	value="">
			<input type="hidden" name="hidPageCount"value="<%=agintPageCount%>">
			<input type="hidden" name="hidNow"      value="<%=apstrNow%>">
			<input type="hidden" name="hidMaxPage"  value="<%=xIdy%>">
			<input type="hidden" name="hidHeader"  value="<%=agstrHeader%>">			
			<input type="hidden" name="hidBunsekiKingaku"  value="<%=apintBunsekiKingaku%>">


    <br>
	<table width="100%">
	<tr>
	<%If Cstr(Session("Wk_ComType")) = CON_TENPO And apintMeisaiCnt > 0 Then%>				
	<td align="left" width="100px">				
		<img src="<%=G_CON_IMG_BTN_DATA_PDF%>" align="left" id="btnPDFGoukei" alt="データ出力"			
		onclick="afPreview('6');" align="right" style="cursor:pointer;<%=apbstrPDFGoukei%>;cursor:pointer;" />				
	</td>    				
	<td width="10px">&nbsp;</td>				
	<%End If%>
	<%
	If Cstr(apintMeisaiCnt) > "0" Then%>									
	<%If Request("hidShuturyoku") <> "1" And Cstr(Session("Wk_ComType")) <> CON_TENPO And  Cstr(Ubound(arrSelTenpoCD)) > "0"Then%>
	<td align="left" width="100px">
		<img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" align="left" id="btnPDFGoukei" alt="全店舗PDF出力"
	     onclick="afPreview('5');" align="right" style="visibility:<%=apbstrPDFGoukei%>;cursor:pointer;" />
	</td>    
	<td width="10px">&nbsp;</td>
	<%End If%>
	<%If xErrMsg <> MSG_INF007 And Cstr(Session("Wk_ComType")) <> CON_TENPO Then %>
	<td align="left" width="100px">
		<img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" align="left" id="btnPDFTenpo" alt="表示店舗PDF出力"
	     onclick="afPreview('6');" style="cursor:pointer;" align="right"  />
	</td>
	<%End If%> 
	<%End If%>
	<td align="right">
	<%If Cstr(right(("0000000" & agintSelKigyoID),8) & right(("00000" & agintSelTenpoID),5)) <> "9999999999999" And Cstr(agintJyoken) <> "1" And Cstr(apintScreenId) = "0" And apintGokeiFlg <> "1" Then%>   
	<p><a HREF="#" onClick="document.frmKensaku.action = '<%=apstrNyuryokSeni%>';f=document.frmKensaku; f.submit();"><%=apstrNyuryokSeniNm%></a></p>
	<%End If%>
	</td>
    </tr>
    </table>
</div>
    <br>
<%
End Function
%>

<%
Function asMakeHtml_Info_mobile()
'************************************************************************
'*  関数名　　: Function asMakeHtml_Info_mobile() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする  by T.Yamamura
'*            : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'************************************************************************
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"

 	If Request("hidHeader") <> "" Then
		agstrHeader = Request("hidHeader")
	End If
	Call afGetTenpoCdMisai(0)
	
    arrSelTenpoID = split(apstrTenpoID,",")
    arrSelTenpoCD = split(apstrSelTenpoTxt,",")
	arrSelTenpoName = split(apstrSelTenpoName,",")
    agintSelTenpoID = Request("hidMeisaiselTenpo")
		
%>

	<div style="height:70px">
	<table>
		<tr valign="left">
			<table align="left">
				<tr>
					<td nowrap style="height:30px;">対象日　：　<%=agstrHeader%></td>
					<td nowrap width="*">
					</td>
				</tr>
				<% If CLng(apintTenpoKbn) <> 1 Then %>
				<tr>
					<td nowrap style="height:30px;">店舗名　：　（<% = arrSelTenpoCD("0") %>）<%=arrSelTenpoName("0")%>			
					</td>
				</tr>
				<%end if%>
			</table>
			<input type="hidden" name="selTenpo"	value="<%=aplngOwnerKigyoCD%>">
			<input type="hidden" name="hidMeisaiselTenpo" value=<%=agintSelTenpoID%>>
			<input type="hidden" name="selTenpoCd"	value="">
		</tr>
	</table>
	</div>
    <br>
<%
End Function
%>
<%
Function asMakeHtml_List_mobile(apMeisai,apMeisaiCnt)
'************************************************************************
'*  関数名　　: Sub asMakeHtml_List_mobile() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする  by T.Yamamura
'*  更新履歴　: 2015/05/29 販促券の単位を「組」⇒「枚」に修正  by 佐藤
'*  更新履歴　: 2019/10/30 No.19_035  ios12,android9対応(s-978)  by 川浪
'*            : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************	
Dim xRowSpan

xRowSpan = 17
If apintKoumoku1Nm <> "" then
	xRowSpan = xRowSpan + 2
End If
If apintKoumoku2Nm <> "" then
	xRowSpan = xRowSpan + 2
End If


%>
<form name="frmMeisai">
<% 'Call asMakeHtml_Info_mobile() %>
<div id="divMeisaiHtml">	
    <table class="tbl_radius">
		<tr>
		    <td align="left" class="cell_left">
		    ※印は<%=apstrUriageNm%>による計算値です
		    </td>
		</tr>
	</table>
	<table class="tbl_smartphone">
		<tr>
		<td align="left" class="cell_left">
			<table align="left">
				<tr>
					<td colspan="10" >
						<table width="100%" class="tbl_radius tbl_shadow tbl_border">
							<tr>
								<td class="cell_header" colspan="2" style="width:45%"></td>
								<td class="cell_header" align="center" >日計</td>
								<td class="cell_header" align="center" >累計</td>
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;総　売　上</td>
								<td class="cell_field" align="right"><%=apstrBetuSoUriage%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiSoUriage%>円</td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2" rowspan="2">&nbsp;&nbsp;&nbsp;割　引</td>
								<td class="cell_field" align="right"><%=apstrBetuWariSu%>組</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiWariSu%>組</td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_field" align="right"><%=apstrBetuWari%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiWari%>円</td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2" rowspan="2">&nbsp;&nbsp;&nbsp;値　引</td>
								<td class="cell_field" align="right"><%=apstrBetuNebikiSu%>組</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiNebikiSu%>組</td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_field" align="right"><%=apstrBetuNebiki%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiNebiki%>円</td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2" rowspan="2">&nbsp;&nbsp;&nbsp;販促券</td>
								<td class="cell_field" align="right"><%=apstrBetuHansokuSu%>枚</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiHansokuSu%>枚</td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_field" align="right"><%=apstrBetuHansoku%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiHansoku%>円</td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;値引後売上</td>
								<td class="cell_field" align="right"><%=apstrBetuNebikigo%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiNebikigo%>円</td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;サービス料</td>
								<td class="cell_field" align="right"><%=apstrBetuService%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiService%>円</td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;純　売　上</td>
								<td class="cell_field" align="right"><%=apstrBetuJunuri%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiJunuri%>円</td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;外税対象売上</td>
								<td class="cell_field" align="right"><%=apstrBetuSotoZei%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiSotoZei%>円</td> <!-- 累計 -->
							</tr>
                            <% If agintReducedtaxrateItemOutputFlg = 1 Then %>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;標準税率分</td>
								<td class="cell_field" align="right"><%=apstrBetuSotoZeiHyojun%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiSotoZeiHyojun%>円</td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;軽減税率分</td>
								<td class="cell_field" align="right"><%=apstrBetuSotoZeiKeigen%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiSotoZeiKeigen%>円</td> <!-- 累計 -->
							</tr>
                            <% End If %>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;内税対象売上</td>
								<td class="cell_field" align="right"><%=apstrBetuUchZei%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiUchZei%>円</td> <!-- 累計 -->
							</tr>
                            <% If agintReducedtaxrateItemOutputFlg = 1 Then %>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;標準税率分</td>
								<td class="cell_field" align="right"><%=apstrBetuUchZeiHyojun%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiUchZeiHyojun%>円</td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;軽減税率分</td>
								<td class="cell_field" align="right"><%=apstrBetuUchZeiKeigen%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiUchZeiKeigen%>円</td> <!-- 累計 -->
							</tr>
                            <% End If %>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;非課税対象売上</td>
								<td class="cell_field" align="right"><%=apstrBetuHikaZei%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiHikaZei%>円</td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;消　費　税</td>
								<td class="cell_field" align="right"><%=apstrBetuShohiZei%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiShohiZei%>円</td> <!-- 累計 -->
							</tr>
                            <% If agintReducedtaxrateItemOutputFlg = 1 Then %>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;標準税率分</td>
								<td class="cell_field" align="right"><%=apstrBetuUchShohiZeiHyojun%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiUchShohiZeiHyojun%>円</td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;軽減税率分</td>
								<td class="cell_field" align="right"><%=apstrBetuUchShohiZeiKeigen%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiUchShohiZeiKeigen%>円</td> <!-- 累計 -->
							</tr>
                            <% End If %>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;(内税消費税)</td>
								<td class="cell_field" align="right"><%=apstrBetuUchShohiZei%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiUchShohiZei%>円</td> <!-- 累計 -->
							</tr>
                            <% If agintReducedtaxrateItemOutputFlg = 1 Then %>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;標準税率分</td>
								<td class="cell_field" align="right"><%=apstrBetuSotoZei%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiSotoZei%>円</td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;軽減税率分</td>
								<td class="cell_field" align="right"><%=apstrBetuSotoZei%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiSotoZei%>円</td> <!-- 累計 -->
							</tr>
                            <% End If %>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;値割引税</td>
								<td class="cell_field" align="right"><%=apstrBetuNewaribiki%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiNewaribiki%>円</td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2">&nbsp;合　計</td>
								<td class="cell_field" align="right"><%=apstrBetuGokei%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiGokei%>円</td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2" rowspan="2">&nbsp;組数／組単価 ※</td>
								<td class="cell_field" align="right"><%=apstrBetuKumiSuSu%>組</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiKumiSuSu%>組</td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_field" align="right"><%=apstrBetuKumiSu%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiKumiSu%>円</td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2" rowspan="2">&nbsp;客数／客単価 ※</td>
								<td class="cell_field" align="right"><%=apstrBetuKyakuSuSu%>名</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiKyakuSuSu%>名</td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_field" align="right"><%=apstrBetuKyakuSu%>円</td> <!-- 日計 -->
								<td class="cell_field" align="right"><%=agstrRuikeiKyakuSu%>円</td> <!-- 累計 -->
							</tr>
							<tr>
								<td class="cell_header" colspan="2" rowspan="2">&nbsp;席回転率／席単価 ※</td>
		    					<td class="cell_field" align="right"><%=apstrBetuSekiKaitenSu%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiSekiKaitenSu%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_field" align="right"><%=apstrBetuSekiKaiten%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiSekiKaiten%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2" rowspan="2">&nbsp;坪回転率／坪単価 ※</td>
		    					<td class="cell_field" align="right"><%=apstrBetuTsuboKaitenSu%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiTsuboKaitenSu%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_field" align="right"><%=apstrBetuTsuboKaiten%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiTsuboKaiten%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2" rowspan="2">&nbsp;労働時間／<br>&nbsp;&nbsp;&nbsp;&nbsp;人時売上高 ※</td>
		    					<td class="cell_field" align="right"><%=apstrBetuJinjiUriageSu%>Ｈ</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiJinjiUriageSu%>Ｈ</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_field" align="right"><%=apstrBetuJinjiUriage%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiJinjiUriage%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;人時接客数</td>
		    					<td class="cell_field" align="right"><%=apstrBetuJinjiSekyaku%></td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiJinjiSekyaku%></td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2" rowspan="2">&nbsp;予算比／売上予算 ※</td>
		    					<td class="cell_field" align="right"><%=apstrBetuUriageYosanSu%>％</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiUriageYosanSu%>％</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_field" align="right"><%=apstrBetuUriageYosan%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiUriageYosan%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2" rowspan="2">&nbsp;予算比／客数予算</td>
		    					<td class="cell_field" align="right"><%=apstrBetuKyakuYosanSu%>％</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiKyakuYosanSu%>％</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_field" align="right"><%=apstrBetuKyakuYosan%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiKyakuYosan%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" rowspan="<%=xRowSpan%>" style="width:8%">支払内訳</td>
		    					<td class="cell_header" rowspan="2">&nbsp;現金</td>
		    					<td class="cell_field" align="right"><%=apstrBetuGenkinSu%>件</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiGenkinSu%>件</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_field" align="right"><%=apstrBetuGenkin%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiGenkin%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" rowspan="2">&nbsp;クレジット</td>
		    					<td class="cell_field" align="right"><%=apstrBetuCreditSu%>件</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiTCreditSu%>件</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_field" align="right"><%=apstrBetuCredit%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiTCredit%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" rowspan="2">&nbsp;金券</td>
		    					<td class="cell_field" align="right"><%=apstrBetuKinKenSu%>件</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiKinKenSu%>件</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_field" align="right"><%=apstrBetuKinKen%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiKinKen%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" rowspan="2">&nbsp;クーポン<br>（釣銭あり）</td>
		    					<td class="cell_field" align="right"><%=apstrBetuCooponAriSu%>件</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiCooponAriSu%>件</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_field" align="right"><%=apstrBetuCooponAri%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiCooponAri%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" rowspan="2">&nbsp;クーポン<br>（釣銭なし）</td>
		    					<td class="cell_field" align="right"><%=apstrBetuCooponNasiSu%>件</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiCooponNasiSu%>件</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_field" align="right"><%=apstrBetuCooponNasi%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiCooponNasi%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" rowspan="2">&nbsp;掛売</td>
		    					<td class="cell_field" align="right"><%=apstrBetukakeuriSu%>件</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeikakeuriU%>件</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_field" align="right"><%=apstrBetukakeuri%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeikakeuri%>円</td> <!-- 累計 -->
							</tr>
		    				<% If apintKoumoku1Nm <> "" then '名称がNULLの場合値もNULL %>
							<tr>
		    					<td class="cell_header" rowspan="2">&nbsp;<%=apintKoumoku1Nm%></td>
		    					<td class="cell_field" align="right"><%=agstrBetuNinni1Su%>件</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiNinni1Su%>件</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_field" align="right"><%=agstrBetuNinni1%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiNinni1%>円</td> <!-- 累計 -->
							</tr>
		    				<% End If%>
		    				<% If apintKoumoku2Nm <> "" then '名称がNULLの場合値もNULL %>
							<tr>
		    					<td class="cell_header" rowspan="2">&nbsp;<%=apintKoumoku2Nm%></td>
		    					<td class="cell_field" align="right"><%=agstrBetuNinni2Su%>件</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiNinni2Su%>件</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_field" align="right"><%=agstrBetuNinni2%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiNinni2%>円</td> <!-- 累計 -->
							</tr>
		    				<% End If%>
							<tr>
		    					<td class="cell_header" rowspan="2">&nbsp;その他</td>
		    					<td class="cell_field" align="right"><%=apstrBetuSonotaSu%>件</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiSonotaSu%>件</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_field" align="right"><%=apstrBetuSonota%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiSonota%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" rowspan="2">&nbsp;端数値引</td>
		    					<td class="cell_field" align="right"><%=apstrBetuHasuSu%>件</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiHasuSu%>件</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_field" align="right"><%=apstrBetuHasu%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiHasu%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header">&nbsp;差額</td>
		    					<td class="cell_field" align="right"><%=apstrBetuSagaku%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiSagaku%>円</td> <!-- 累計 -->
							</tr>
							<tr>
                                <td class="cell_header" rowspan="8" style="width:5%">取消</td>
		    					<td class="cell_header" rowspan="2">&nbsp;ﾊﾝﾃﾞｨﾒﾆｭｰ取消</td>
		    					<td class="cell_field" align="right"><%=apstrBetuhandySu%>件</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeihandySu%>件</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_field" align="right"><%=apstrBetuhandy%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeihandy%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" rowspan="2">&nbsp;POSﾒﾆｭｰ取消</td>
		    					<td class="cell_field" align="right"><%=apstrBetuTeiseiSu%>件</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiTeiseiSu%>件</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_field" align="right"><%=apstrBetuTeisei%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiTeisei%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" rowspan="2">&nbsp;会計前一括取消</td>
		    					<td class="cell_field" align="right"><%=apstrBetuBeforeKaikeiSu%>件</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiBeforeKaikeiSu%>件</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_field" align="right"><%=apstrBetuBeforeKaikei%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiBeforeKaikei%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" rowspan="2">&nbsp;会計後一括取消</td>
		    					<td class="cell_field" align="right"><%=apstrBetuModosiSu%>件</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiModosiSu%>件</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_field" align="right"><%=apstrBetuModosi%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiModosi%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;準備金</td>
		    					<td class="cell_field" align="right"><%=apstrBetuJunbi%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiJunbi%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;現金売上</td>
		    					<td class="cell_field" align="right"><%=apstrBetuGenkin%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiGenkin%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2" rowspan="2">&nbsp;入　金</td>
		    					<td class="cell_field" align="right"><%=apstrBetuNyukinSu%>件</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiNyukinSu%>件</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_field" align="right"><%=apstrBetuNyukin%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiNyukin%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2" rowspan="2">&nbsp;出　金</td>
		    					<td class="cell_field" align="right"><%=apstrBetuShukinSu%>件</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiShukinSu%>件</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_field" align="right"><%=apstrBetuShukin%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiShukin%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2"  rowspan="2">&nbsp; 返　金</td>
		    					<td class="cell_field" align="right"><%=apstrBetuHenkinSu%>件</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiHenkinSu%>件</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_field" align="right"><%=apstrBetuHenkin%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiHenkin%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;理論残高</td>
		    					<td class="cell_field" align="right"><%=apstrBetuRiron%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiRiron%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;レジ残高</td>
		    					<td class="cell_field" align="right"><%=apstrBetuReji%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiReji%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;過不足</td>
		    					<td class="cell_field" align="right"><%=apstrBetuKaFusoku%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiKaFusoku%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;仕入準備金</td>
		    					<td class="cell_field" align="right"><%=apstrBetuShireJunbi%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiShireJunbi%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;仕入金</td>
		    					<td class="cell_field" align="right"><%=apstrBetuShire%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiSHire%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;繰越準備金</td>
		    					<td class="cell_field" align="right"><%=apstrBetuKurikosi%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiKurikosi%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;釣銭回収額</td>
		    					<td class="cell_field" align="right"><%=apstrBetuKaishu%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiKaishu%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;銀行入金額</td>
		    					<td class="cell_field" align="right"><%=apstrBetuGinko%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiGinko%>円</td> <!-- 累計 -->
							</tr>
							<tr>
		    					<td class="cell_header" colspan="2">&nbsp;入金後過不足</td>
		    					<td class="cell_field" align="right"><%=apstrBetuNyukingo%>円</td> <!-- 日計 -->
		    					<td class="cell_field" align="right"><%=agstrRuikeiNyukingo%>円</td> <!-- 累計 -->
							</tr>
	    				</table>
					</td>
				</tr>
				<tr>
					<td>
						<table width="100%" class="tbl_radius tbl_shadow tbl_border">
							<tr>
								<td class="cell_header" colspan="10" align="center">日計金種表</td>
							</tr>
							<tr>
								<td class="cell_header" width="30%" align="center">10,000</td>
								<td class="cell_field" align="right"><%=agstrKinshu10000%></td>
							</tr>
							<tr>
								<td class="cell_header" width="30%" align="center">5,000</td>
								<td class="cell_field" align="right"><%=agstrKinshu5000%></td>
							</tr>
							<tr>
								<td class="cell_header" width="30%" align="center">2,000</td>
								<td class="cell_field" align="right"><%=agstrKinshu2000%></td>
							</tr>
							<tr>
								<td class="cell_header" width="30%" align="center">1,000</td>
								<td class="cell_field" align="right"><%=agstrKinshu1000%></td>
							</tr>
							<tr>
								<td class="cell_header" width="30%" align="center">500</td>
								<td class="cell_field" align="right"><%=agstrKinshu500%></td>
							</tr>
							<tr>
								<td class="cell_header" width="30%" align="center">100</td>
								<td class="cell_field" align="right"><%=agstrKinshu100%></td>
							</tr>
							<tr>
								<td class="cell_header" width="30%" align="center">50</td>
								<td class="cell_field" align="right"><%=agstrKinshu50%></td>
							</tr>
							<tr>
								<td class="cell_header" width="30%" align="center">10</td>
								<td class="cell_field" align="right"><%=agstrKinshu10%></td>
							</tr>
							<tr>
								<td class="cell_header" width="30%" align="center">5</td>
								<td class="cell_field" align="right"><%=agstrKinshu5%></td>
							</tr>
							<tr>
								<td class="cell_header" width="30%" align="center">1</td>
								<td class="cell_field" align="right"><%=agstrKinshu1%></td>
							</tr>
						</table>
	    			</td>			
				</tr>
			</table>
		</td>
		</tr>
		<tr>
		<td align="left" class="cell_left tkcre">
			<table class="tbl_radius">
				<tr>
					<td class="cell_left">
						■チケット／クレジット売上
					</td>
				</tr>
			</table>			
			<table width="100%" class="tbl_radius tbl_shadow tbl_border">
				<tr>
					<td class="cell_header" style="width:53%" align="center">名称</td>
					<td class="cell_header" style="width:20%" align="center">回数</td>
					<td class="cell_header" style="width:27%" align="center">金額</td>
				</tr>
<% 
	xIdx = xIdxNow	
	if xIdx = 0 then
%>	
        <%If Not(IsNULL(apMeisai(612,xIdx))) Then %>
			<tr>
				<td class="cell_field" align="left"><%=apMeisai(610,xIdx)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(611,xIdx),0)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(612,xIdx),0)%></td>
			</tr>
        <%End If %>
        <%If Not(IsNULL(apMeisai(617,xIdx))) Then %>
			<tr>
				<td class="cell_field" align="left"><%=apMeisai(615,xIdx)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(616,xIdx),0)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(617,xIdx),0)%></td>
			</tr>
        <%End If %>
        <%If Not(IsNULL(apMeisai(622,xIdx))) Then %>
			<tr>
				<td class="cell_field" align="left"><%=apMeisai(620,xIdx)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(621,xIdx),0)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(622,xIdx),0)%></td>
			</tr>
        <%End If %>
        <%If Not(IsNULL(apMeisai(627,xIdx))) Then %>
			<tr>
				<td class="cell_field" align="left"><%=apMeisai(625,xIdx)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(626,xIdx),0)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(627,xIdx),0)%></td>
			</tr>
        <%End If %>
        <%If Not(IsNULL(apMeisai(632,xIdx))) Then %>
			<tr>
				<td class="cell_field" align="left"><%=apMeisai(630,xIdx)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(631,xIdx),0)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(632,xIdx),0)%></td>
			</tr>	
        <%End If %>

<%
		xIdx = xIdx +1
	end if		
    Do Until xIdx > UBound(apMeisai,2)
        If apMeisai(8,xIdx-1) <> apMeisai(8,xIdx) Then
            Exit Do
        End If
%>
		<%If Not(IsNULL(apMeisai(612,xIdx))) Then %>
			<tr>
				<td class="cell_field" align="left"><%=apMeisai(610,xIdx)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(611,xIdx),0)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(612,xIdx),0)%></td>
			</tr>
        <%End If %>
        <%If Not(IsNULL(apMeisai(617,xIdx))) Then %>
			<tr>
				<td class="cell_field" align="left"><%=apMeisai(615,xIdx)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(616,xIdx),0)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(617,xIdx),0)%></td>
			</tr>
        <%End If %>
        <%If Not(IsNULL(apMeisai(622,xIdx))) Then %>
			<tr>
				<td class="cell_field" align="left"><%=apMeisai(620,xIdx)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(621,xIdx),0)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(622,xIdx),0)%></td>
			</tr>
        <%End If %>
        <%If Not(IsNULL(apMeisai(627,xIdx))) Then %>
			<tr>
				<td class="cell_field" align="left"><%=apMeisai(625,xIdx)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(626,xIdx),0)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(627,xIdx),0)%></td>
			</tr>
        <%End If %>
        <%If Not(IsNULL(apMeisai(632,xIdx))) Then %>
			<tr>
				<td class="cell_field" align="left"><%=apMeisai(630,xIdx)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(631,xIdx),0)%></td>
				<td class="cell_field" align="right"><%=cfFormatCommaNumber(apMeisai(632,xIdx),0)%></td>
			</tr>	
        <%End If %>
		
   <%
		xIdx = xIdx +1
    Loop 
   %>		
			</table>
		</td>
		</tr>
	</table>	
</div>

</form>
<%
End Function
%>

<%
Function afGetKigyoNm(xKigyoCd,xSelKigyoCd)
'************************************************************************
'*  関数名　　: Function afGetKigyoNm() 
'*  機能概要　: 企業名取得(ｼﾞｰ・ｻﾞｰのみ)
'*  引数　　　: 企業Cd
'*  備考　　　:
'*  更新履歴　: Rev 11.6.2 新規作成  by T.Yamamura
'*            : Rev 16.1.27 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xResultCode
	
	'初期化
	afGetKigyoNm = false
		
	If (apintGokeiFlg = "1" Or Cstr( right(("0000000" & agintSelKigyoID),8) & right(("00000" & agintSelTenpoID),5)) = "9999999999999") And Cstr(xSelKigyoCd) = "0" Then
		afGetKigyoNm = true
		apstrDispKigyoNm = ""
		Exit Function
	End If
	
	If xSelKigyoCd = 0 Then
		xSelKigyoCd = xKigyoCd
	End If 
	
	xSql = "SELECT 企業略称 FROM M_企業 WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)) = " & xSelKigyoCd & " "

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetKigyoNm(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		asErrorHTML(SQL_DATA_NONE)
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			asErrorHTML(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE)
        Else
			asErrorHTML(G_CON_RESULT_CODE_NG)
        End If
		Exit Function
    End Select
	
	apstrDispKigyoNm = xData(0,0)
	
	afGetKigyoNm = true
End Function
%>
<%
Function afGetTenpoCdMisai(vFlg)
'************************************************************************
'*  関数名　　: Function afGetTenpoCdMisai
'*  版数　　　: 001
'*  機能概要　: 引継店舗CDを取得
'*  引数　　　: vFlg	:処理ﾌﾗｸﾞ
'*  戻り値　　: True:正常 / False:異常
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする  by T.Yamamura
'*		　　　: Rev 12.1.31 バグ修正 by 高木
'*            : Rev 16.1.27 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xKigyoCd
Dim xTenpoCd
Dim xTenpoName
Dim xKigyoTenpo
Dim xTable
Dim xIdx
Dim apstrSelTenpoArr()
Dim xResultCode

	afGetTenpoCdMisai = False

    	If Right(Trim(CStr(SESSION("PROCID"))), 1) = 3 Then
		    xTable = "  MT_店舗選択表示_Svr"
	    Else If Right(Trim(CStr(SESSION("PROCID"))), 1) = 2 Then
		        xTable =  "  MT_店舗選択表示_Sor"
		    Else If Right(Trim(CStr(SESSION("PROCID"))), 1) = 1 Then
				    xTable = "  MT_店舗選択表示_See"
			    Else 
				    xTable = "  MT_店舗選択表示"
			    End IF 
		    End If
	    End If

		xSql = ""
		xSql = xSql & "SELECT " & xTable & ".表示企業CD"
		xSql = xSql & "      ," & xTable & ".表示店舗CD"
		xSql = xSql & "      ," & xTable & ".表示名称"
		'xSql = xSql & "      ," & xTable & ".表示順"
		xSql = xSql & "     , case when 表示企業CD=" & Session("wk_ComCd") & " then 0 else 表示企業CD end as SORT企業CD "
    	If Right(Trim(CStr(SESSION("PROCID"))), 1) = 3 Then
		    xSql = xSql & "  FROM MT_店舗選択表示_Svr"
	    Else If Right(Trim(CStr(SESSION("PROCID"))), 1) = 2 Then
		    xSql = xSql & "  FROM MT_店舗選択表示_Sor"
		    Else If Right(Trim(CStr(SESSION("PROCID"))), 1) = 1 Then
				    xSql = xSql & "  FROM MT_店舗選択表示_See"
			    Else 
				    xSql = xSql & "  FROM MT_店舗選択表示"
			    End IF 
		    End If
	    End If
		xSql = xSql & "  INNER JOIN (" & cfGetSelectedTenpoSubQuery(apintScreenId, Session("wk_ComCd"), Session("LOGONID"), 0,apstrMasterStartDate , apstrSelKigyoCd, apstrTenpoID)
		xSql = xSql & "       ) WK_選択店舗"
		xSql = xSql & "  ON " & xTable & ".表示企業CD = WK_選択店舗.企業CD "
		xSql = xSql & "  AND " & xTable & ".表示店舗CD = WK_選択店舗.店舗CD "
		xSql = xSql & " WHERE " & xTable & ".ﾛｸﾞｵﾝ企業CD = '" & Session("Wk_ComCd") & "'"
		xSql = xSql & "  UNION "
		xSql = xSql & "SELECT 企業CD"
		xSql = xSql & "      ,店舗CD"
		xSql = xSql & "      ,店舗名称"
		xSql = xSql & "     , case when 企業CD=" & Session("wk_ComCd") & " then 0 else 企業CD end as SORT企業CD "
		'xSql = xSql & "      ,(CASE WHEN 表示順 IS NULL THEN 999 ELSE 表示順 END) AS 表示順"
		xSql = xSql & "  FROM SVA_売上日報 "
		'xSql = xSql & "  LEFT OUTER JOIN " & xTable 		
		'xSql = xSql & "  ON  SVA_売上日報.企業CD = " & xTable & ".表示企業CD"		
		'xSql = xSql & "  AND SVA_売上日報.企業CDL = " & xTable & ".ﾛｸﾞｵﾝ企業CD"		
		'xSql = xSql & "  AND SVA_売上日報.店舗CD = " & xTable & ".表示店舗CD"		
		xSql = xSql & " WHERE SVA_売上日報.SESSIONID = '" & SESSION.SessionID & "'"
		xSql = xSql & "   AND SVA_売上日報.作成日時  = '" & apstrNow & "'"
		If Cstr(apintGokeiFlg) = "1" Or	Cstr(apintGokeiFlg) = "2" Then
			xSql = xSql & "  UNION "
			xSql = xSql & "SELECT 99999999 AS 企業CD"
			xSql = xSql & "      ,99999 AS 店舗CD"
			xSql = xSql & "      ,'総合計' AS 店舗名称"
			xSql = xSql & "     , 99999999 AS SORT企業CD "
			xSql = xSql & "  FROM SVA_売上日報 "
		End If
		'xSql = xSql & "  ORDER BY 表示順 "
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       SORT企業CD"
		xSql = xSql & "     , 表示店舗CD "
				
	'店舗CDﾃﾞｰﾀ取得
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, apstrSelTenpoArr, "afGetTenpoCdMisai(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
		Exit Function
    End Select

	'店舗CDのｶﾝﾏ区切り編集
	xKigyoCd = ""
	xTenpoCd = ""
	xKigyoTenpo = ""
	
	For xIdx = 0 To Ubound(apstrSelTenpoArr,2)
		If xIdx = 0 Then
			xKigyoCd    = xKigyoCd & Trim(apstrSelTenpoArr(0,xIdx))
			xTenpoCd    = xTenpoCd & Trim(apstrSelTenpoArr(1,xIdx))
			xTenpoName    = xTenpoName & Trim(apstrSelTenpoArr(2,xIdx))
			xKigyoTenpo = xKigyoTenpo & Right("00000000" & Trim(apstrSelTenpoArr(0,xIdx)),8) & Right("00000" & Trim(apstrSelTenpoArr(1,xIdx)),5)

'--- ▼ （Rev 12.1.31 修正）
			if vFlg = 1 Then apstrMeisaiInitialTenpoCd = xTenpoCd
'--- ▲ （Rev 12.1.31 修正）

		Else
			xKigyoCd    = xKigyoCd & "," & Trim(apstrSelTenpoArr(0,xIdx))
			xTenpoCd    = xTenpoCd & "," & Trim(apstrSelTenpoArr(1,xIdx))
			xKigyoTenpo = xKigyoTenpo & "," & Right("00000000" & Trim(apstrSelTenpoArr(0,xIdx)),8) & Right("00000" & Trim(apstrSelTenpoArr(1,xIdx)),5)
			xTenpoName  = xTenpoName & "," & Trim(apstrSelTenpoArr(2,xIdx))
		End If
	Next
    If Request("hidShuturyoku") = "1" Then
			xKigyoCd    = "99999999"
			xTenpoCd    = "99999"
			xKigyoTenpo = "9999999999999"
			xTenpoName  = "★総合計★"
    End If

'--- ▼ （Rev 12.1.31 修正）
	if vFlg <> 1 Then
		apstrSelKigyoCd       = xKigyoCd    '企業CD (カンマ区切り) 
		apstrSelTenpoTxt      = xTenpoCd	'店舗CD (ｶﾝﾏ区切り)
		apstrSelKigyoTenpoTxt = xKigyoTenpo	'企業CD + 店舗CD (ｶﾝﾏ区切り)
		apstrSelTenpoName     = xTenpoName  '店舗名称
	end if
'--- ▲ （Rev 12.1.31 修正）
        
	afGetTenpoCdMisai = True

End Function
%>