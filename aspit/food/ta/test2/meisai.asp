<!-- meisai.asp Rev 11.6.16 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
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
'************************************************************************
    Const NIPOU_NYURYOKU              = "../gaf110/default.asp"'売上日報入力画面
    Const URIAGE_NYURYOKU             = "../gaf100/default.asp"'売上入力画面
    Const URIAGE_UCHIWAKE             = "../xxx/default.asp"   'リンク先未定
    Const URIAGE_YOSAN                = "../xxx/default.asp"   'リンク先未定
    Const KINMU_LINK                  = "../xxx/default.asp"   'リンク先未定
    
    Dim apstrNyuryokSeni            '入力画面遷移用    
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
	Dim agintPageCount				'ページカウント
	Dim xIdxNow                     '表示データインデックス
	Dim apstrUriageNm               '売上名称
	
	select case Request("hidPhase")
	case "0"
		agintPageCount = 1
		xIdxNow = 0
    case "2"
 		agintPageCount = Cint(Request("hidPageCount")) + 1
    case "3"
		agintPageCount = Cint(Request("hidPageCount")) - 1		 
    case "4"
		agintPageCount = Request("hidPageCount")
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
	'csdx
	apstrBetuSoUriage      = cfChgKingaku(apMeisai(11,xIdxNow))				'総売上日計
	apstrBetuWariSu        = cfChgKingaku(apMeisai(12,xIdxNow))				'割引日計数
	apstrBetuWari          = cfChgKingaku(apMeisai(13,xIdxNow))				'割引日計金額
	apstrBetuNebikiSu      = cfChgKingaku(apMeisai(14,xIdxNow))				'値引日計数
	apstrBetuNebiki        = cfChgKingaku(apMeisai(15,xIdxNow))				'値引日計金額
	apstrBetuHansokuSu     = cfChgKingaku(apMeisai(16,xIdxNow))				'販促券日計数
	apstrBetuHansoku       = cfChgKingaku(apMeisai(17,xIdxNow))				'販促券日計金額
	apstrBetuNebikigo      = cfChgKingaku(apMeisai(70,xIdxNow))				'値引後売上日計金額
	apstrBetuService       = cfChgKingaku(apMeisai(18,xIdxNow))				'サービス日計金額
	apstrBetuJunuri        = cfChgKingaku(apMeisai(19,xIdxNow))				'純売上日計
	apstrBetuSotoZei       = cfChgKingaku(apMeisai(20,xIdxNow))				'外税日計
	apstrBetuUchZei        = cfChgKingaku(apMeisai(21,xIdxNow))				'内税日計
	apstrBetuHikaZei       = cfChgKingaku(apMeisai(22,xIdxNow))				'非課税日計
	apstrBetuShohiZei      = cfChgKingaku(apMeisai(23,xIdxNow))				'消費税日計
	apstrBetuUchShohiZei   = cfChgKingaku(apMeisai(24,xIdxNow))				'内税消費税日計
	apstrBetuGokei         = cfChgKingaku(apMeisai(71,xIdxNow))				'合計日計
	apstrBetuKumiSuSu      = cfChgKingaku(apMeisai(25,xIdxNow))				'組数日計数
	apstrBetuKumiSu        = cfChgKingaku(apMeisai(78,xIdxNow))				'組数日計金額
	apstrBetuKyakuSuSu     = cfChgKingaku(apMeisai(26,xIdxNow))				'客数日計数
	apstrBetuKyakuSu       = cfChgKingaku(apMeisai(79,xIdxNow))				'客数日計金額
	apstrBetuSekiKaitenSu  = cfRoundFormatNumber(apMeisai(80,xIdxNow),2)	'席回転率日計数
	apstrBetuSekiKaiten    = cfChgKingaku(apMeisai(81,xIdxNow))				'席回転率日計金額
	apstrBetuTsuboKaitenSu = cfRoundFormatNumber(apMeisai(82,xIdxNow),2)	'坪回転率日計数
	apstrBetuTsuboKaiten   = cfChgKingaku(apMeisai(83,xIdxNow))				'坪回転率日計金額
	apstrBetuJinjiUriageSu = cfChgKingaku(apMeisai(77,xIdxNow))				'人時売上高日計数
	apstrBetuJinjiUriage   = cfChgKingaku(apMeisai(84,xIdxNow))				'人時売上高日計金額
	apstrBetuJinjiSekyaku  = cfChgKingaku(apMeisai(85,xIdxNow))				'人時接客数日計金額
	apstrBetuUriageYosanSu = cfRoundFormatNumber(apMeisai(86,xIdxNow),2)	'売上予算日計数
	apstrBetuUriageYosan   = cfChgKingaku(apMeisai(76,0))					'売上予算日計金額
	apstrBetuKyakuYosanSu  = cfRoundFormatNumber(apMeisai(87,xIdxNow),2)	'客数予算日計数
	apstrBetuKyakuYosan    = cfChgKingaku(apMeisai(75,xIdxNow))				'客数予算日計金額
	apstrBetuGenkinSu      = cfChgKingaku(apMeisai(27,xIdxNow))				'現金日計数
	apstrBetuGenkin        = cfChgKingaku(apMeisai(28,xIdxNow))				'現金日計金額
	apstrBetuCreditSu      = cfChgKingaku(apMeisai(29,xIdxNow))				'クレジット日計数
	apstrBetuCredit        = cfChgKingaku(apMeisai(30,xIdxNow))				'クレジット日計金額
	apstrBetuKinKenSu      = cfChgKingaku(apMeisai(31,xIdxNow))				'金券日計金額
	apstrBetuKinKen        = cfChgKingaku(apMeisai(32,xIdxNow))				'金券日計金額
	apstrBetuCooponAriSu   = cfChgKingaku(apMeisai(33,xIdxNow))				'クーポン(釣銭あり)日計数
	apstrBetuCooponAri     = cfChgKingaku(apMeisai(34,xIdxNow))				'クーポン(釣銭あり)日計金額
	apstrBetuCooponNasiSu  = cfChgKingaku(apMeisai(35,xIdxNow))				'クーポン(釣銭なし)日計数
	apstrBetuCooponNasi    = cfChgKingaku(apMeisai(36,xIdxNow))				'クーポン(釣銭なし)日計金額
	apstrBetukakeuriSu     = cfChgKingaku(apMeisai(37,xIdxNow))				'掛売日計数
	apstrBetukakeuri       = cfChgKingaku(apMeisai(38,xIdxNow))				'掛売日計金額
	apstrBetuNinni1Su      = cfChgKingaku(apMeisai(251,xIdxNow))			'任意設定１日計数
	apstrBetuNinni1        = cfChgKingaku(apMeisai(252,xIdxNow))			'任意設定１日計金額
	apstrBetuNinni2Su      = cfChgKingaku(apMeisai(253,xIdxNow))			'任意設定２日計数
	apstrBetuNinni2        = cfChgKingaku(apMeisai(254,xIdxNow))			'任意設定２日計金額
	apstrBetuSonotaSu      = cfChgKingaku(apMeisai(255,xIdxNow))			'その他日計数
	apstrBetuSonota        = cfChgKingaku(apMeisai(256,xIdxNow))			'その他日計金額
	apstrBetuHasuSu        = cfChgKingaku(apMeisai(39,xIdxNow))				'端数日計数
	apstrBetuHasu          = cfChgKingaku(apMeisai(40,xIdxNow))				'端数日計金額
	apstrBetuSagaku        = cfChgKingaku(apMeisai(72,xIdxNow))				'差額日計
    apstrBetuModosiSu      = cfChgKingaku(apMeisai(41,xIdxNow))				'戻し日計数
	apstrBetuModosi        = cfChgKingaku(apMeisai(42,xIdxNow))				'戻し日計金額
	apstrBetuTeiseiSu      = cfChgKingaku(apMeisai(43,xIdxNow))				'訂正日計数
	apstrBetuTeisei        = cfChgKingaku(apMeisai(44,xIdxNow))				'訂正日計数
	apstrBetuJunbi         = cfChgKingaku(apMeisai(45,xIdxNow))				'準備金日計
	apstrBetuNyukinSu      = cfChgKingaku(apMeisai(46,xIdxNow))				'入金日計数
	apstrBetuNyukin        = cfChgKingaku(apMeisai(47,xIdxNow))				'入金日計金額
	apstrBetuShukinSu      = cfChgKingaku(apMeisai(48,xIdxNow))				'出金日計数
	apstrBetuShukin        = cfChgKingaku(apMeisai(49,xIdxNow))				'出金日計金額
	apstrBetuHenkinSu      = cfChgKingaku(apMeisai(50,xIdxNow))				'返金日計数
	apstrBetuHenkin	       = cfChgKingaku(apMeisai(51,xIdxNow))				'返金日計金額
	apstrBetuRiron         = cfChgKingaku(apMeisai(73,xIdxNow))				'理論残高日計
	apstrBetuReji          = cfChgKingaku(apMeisai(52,xIdxNow))				'レジ残高日計
	apstrBetuKaFusoku      = cfChgKingaku(apMeisai(55,xIdxNow))				'過不足日計
    if agintJyoken = 3 then
	    apstrBetuShireJunbi = cfChgKingaku(apMeisai(56,xIdxNow))			'仕入準備金日計
	    apstrBetuShire      = cfChgKingaku(apMeisai(57,xIdxNow))			'仕入金日計
	    apstrBetuKurikosi   = cfChgKingaku(apMeisai(58,xIdxNow))			'繰越準備金日計
	    apstrBetuKaishu	    = cfChgKingaku(apMeisai(54,xIdxNow))			'釣銭回収額日計
	    apstrBetuGinko	    = cfChgKingaku(apMeisai(53,xIdxNow))			'銀行入金額日計
	    apstrBetuNyukingo   = cfChgKingaku(apMeisai(59,xIdxNow))			'入金後過不足日計
    end if
    if agintRuikeiFlg = 1 then 
		agstrRuikeiSoUriage      = cfChgKingaku(apMeisai(88,xIdxNow))		'総売上累計
		agstrRuikeiWariSu        = cfChgKingaku(apMeisai(89,xIdxNow))		'割引累計数
		agstrRuikeiWari          = cfChgKingaku(apMeisai(90,xIdxNow))		'割引累計金額
		agstrRuikeiNebikiSu      = cfChgKingaku(apMeisai(91,xIdxNow))		'割引累計数
		agstrRuikeiNebiki        = cfChgKingaku(apMeisai(92,xIdxNow))		'値引累計金額
		agstrRuikeiHansokuSu     = cfChgKingaku(apMeisai(93,xIdxNow))		'販促券累計数
		agstrRuikeiHansoku       = cfChgKingaku(apMeisai(94,xIdxNow))		'販促券累計金額
		agstrRuikeiNebikigo      = cfChgKingaku(apMeisai(137,xIdxNow))		'値引後売上累計金額
		agstrRuikeiService       = cfChgKingaku(apMeisai(95,xIdxNow))		'サービス累計金額
		agstrRuikeiJunuri        = cfChgKingaku(apMeisai(96,xIdxNow))		'純売上累計
		agstrRuikeiSotoZei       = cfChgKingaku(apMeisai(97,xIdxNow))		'外税累計
		agstrRuikeiUchZei        = cfChgKingaku(apMeisai(98,xIdxNow))		'内税累計
		agstrRuikeiHikaZei       = cfChgKingaku(apMeisai(99,xIdxNow))		'非課税累計
		agstrRuikeiShohiZei      = cfChgKingaku(apMeisai(100,xIdxNow))		'消費税累計
		agstrRuikeiUchShohiZei   = cfChgKingaku(apMeisai(101,xIdxNow))		'内税消費税累計
		agstrRuikeiGokei         = cfChgKingaku(apMeisai(138,xIdxNow))		'合計累計	
		agstrRuikeiKumiSuSu      = cfChgKingaku(apMeisai(102,xIdxNow))		'組数累計数
		agstrRuikeiKumiSu        = cfChgKingaku(apMeisai(145,xIdxNow))		'組数累計金額
		agstrRuikeiKyakuSuSu     = cfChgKingaku(apMeisai(103,xIdxNow))		'客数累計数
		agstrRuikeiKyakuSu       = cfChgKingaku(apMeisai(146,xIdxNow))		'客数累計金額
		agstrRuikeiSekiKaitenSu  = cfRoundFormatNumber(apMeisai(147,xIdxNow),2)'席回転率累計数
		agstrRuikeiSekiKaiten    = cfChgKingaku(apMeisai(148,xIdxNow))		'席回転率累計金額
		agstrRuikeiTsuboKaitenSu = cfRoundFormatNumber(apMeisai(149,xIdxNow),2)'坪回転率累計数
		agstrRuikeiTsuboKaiten   = cfChgKingaku(apMeisai(150,xIdxNow))		'坪回転率累計金額
		agstrRuikeiJinjiUriageSu = cfChgKingaku(apMeisai(144,xIdxNow))		'人時売上高累計数
		agstrRuikeiJinjiUriage   = cfChgKingaku(apMeisai(151,xIdxNow))		'人時売上高累計金額
		agstrRuikeiJinjiSekyaku  = cfChgKingaku(apMeisai(152,xIdxNow))		'人時接客数累計金額
		agstrRuikeiUriageYosanSu = cfRoundFormatNumber(apMeisai(153,xIdxNow),2)'売上予算累計数
		agstrRuikeiUriageYosan   = cfChgKingaku(apMeisai(143,xIdxNow))		'売上予算累計金額
		agstrRuikeiKyakuYosanSu  = cfRoundFormatNumber(apMeisai(154,xIdxNow),2)'客数予算累計数
		agstrRuikeiKyakuYosan    = cfChgKingaku(apMeisai(142,xIdxNow))		'客数予算累計金額
		agstrRuikeiGenkinSu      = cfChgKingaku(apMeisai(104,xIdxNow))		'現金累計数
		agstrRuikeiGenkin        = cfChgKingaku(apMeisai(105,xIdxNow))		'現金累計金額
		agstrRuikeiTCreditSu     = cfChgKingaku(apMeisai(106,xIdxNow))		'クレジット累計数
		agstrRuikeiTCredit       = cfChgKingaku(apMeisai(107,xIdxNow))		'クレジット累計金額
		agstrRuikeiKinKenSu      = cfChgKingaku(apMeisai(108,xIdxNow))		'金券累計数
		agstrRuikeiKinKen        = cfChgKingaku(apMeisai(109,xIdxNow))		'金券累計金額
		agstrRuikeiCooponAriSu   = cfChgKingaku(apMeisai(110,xIdxNow))		'クーポン(釣銭あり)累計数
		agstrRuikeiCooponAri     = cfChgKingaku(apMeisai(111,xIdxNow))		'クーポン(釣銭あり)累計金額
		agstrRuikeiCooponNasiSu  = cfChgKingaku(apMeisai(112,xIdxNow))		'クーポン(釣銭なし)累計数
		agstrRuikeiCooponNasi    = cfChgKingaku(apMeisai(113,xIdxNow))		'クーポン(釣銭なし)累計金額
		agstrRuikeikakeuriU      = cfChgKingaku(apMeisai(114,xIdxNow))		'掛売累計数
		agstrRuikeikakeuri       = cfChgKingaku(apMeisai(115,xIdxNow))		'掛売累計金額
		agstrRuikeiNinni1Su      = cfChgKingaku(apMeisai(257,xIdxNow))		'任意設定１累計数
		agstrRuikeiNinni1        = cfChgKingaku(apMeisai(258,xIdxNow))		'任意設定１累計金額
		agstrRuikeiNinni2Su      = cfChgKingaku(apMeisai(259,xIdxNow))		'任意設定２累計数
		agstrRuikeiNinni2        = cfChgKingaku(apMeisai(260,xIdxNow))		'任意設定２累計金額
		agstrRuikeiSonotaSu      = cfChgKingaku(apMeisai(261,xIdxNow))		'その他累計数
		agstrRuikeiSonota        = cfChgKingaku(apMeisai(262,xIdxNow))		'その他累計金額
		agstrRuikeiHasuSu        = cfChgKingaku(apMeisai(116,xIdxNow))		'端数累計数
		agstrRuikeiHasu          = cfChgKingaku(apMeisai(117,xIdxNow))		'端数累計金額
		agstrRuikeiSagaku        = cfChgKingaku(apMeisai(139,xIdxNow))		'差額累計
		agstrRuikeiModosiSu      = cfChgKingaku(apMeisai(118,xIdxNow))		'戻し累計数
		agstrRuikeiModosi        = cfChgKingaku(apMeisai(119,xIdxNow))		'戻し累計金額
		agstrRuikeiTeiseiSu	     = cfChgKingaku(apMeisai(120,xIdxNow))		'訂正累計数
		agstrRuikeiTeisei        = cfChgKingaku(apMeisai(121,xIdxNow))		'訂正累計金額
		agstrRuikeiJunbi         = cfChgKingaku(apMeisai(122,xIdxNow))		'準備金累計
		agstrRuikeiNyukinSu	     = cfChgKingaku(apMeisai(123,xIdxNow))		'入金累計数
		agstrRuikeiNyukin        = cfChgKingaku(apMeisai(124,xIdxNow))		'入金累計金額
		agstrRuikeiShukinSu	     = cfChgKingaku(apMeisai(125,xIdxNow))		'出金累計数
		agstrRuikeiShukin        = cfChgKingaku(apMeisai(126,xIdxNow))		'出金累計金額
		agstrRuikeiHenkinSu	     = cfChgKingaku(apMeisai(127,xIdxNow))		'返金累計数
		agstrRuikeiHenkin        = cfChgKingaku(apMeisai(128,xIdxNow))		'返金累計金額
		agstrRuikeiRiron         = cfChgKingaku(apMeisai(140,xIdxNow))		'理論残高累計
		agstrRuikeiReji          = cfChgKingaku(apMeisai(129,xIdxNow))		'レジ残高累計
		agstrRuikeiKaFusoku      = cfChgKingaku(apMeisai(132,xIdxNow))		'過不足累計
		if agintJyoken = 3 then
			agstrRuikeiShireJunbi = cfChgKingaku(apMeisai(133,xIdxNow))		'仕入準備金累計
			agstrRuikeiSHire      = cfChgKingaku(apMeisai(134,xIdxNow))		'仕入金累計
			agstrRuikeiKurikosi   = cfChgKingaku(apMeisai(135,xIdxNow))		'繰越準備金累計
			agstrRuikeiKaishu     = cfChgKingaku(apMeisai(131,xIdxNow))		'釣銭回収額累計
			agstrRuikeiGinko      = cfChgKingaku(apMeisai(130,xIdxNow))		'銀行入金額累計
			agstrRuikeiNyukingo   = cfChgKingaku(apMeisai(136,xIdxNow))		'入金後過不足累計
        end if
	end if   
	agstrHeader = apMeisai(245,xIdxNow)										'検索条件	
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
	
	If apintBunsekiKingaku = 0 then
		apstrUriageNm = "純売上"
	else
		apstrUriageNm = "総売上"
	end if
	
	If Cstr(request("rdoJyoken")) = "3" and Cstr(request("rdoKikan")) = 0 then
		apstrNyuryokSeni = NIPOU_NYURYOKU
    else
		apstrNyuryokSeni = URIAGE_NYURYOKU    
	End if	
%>
<form name="frmMeisai">
	<table width="100%" class="divKensakuFrame">
	<tr>
	 <%If agintPageCount > 1 then%>   
	    <a href="#"><img src="<%=G_CON_IMG_BTN_SUB_PREV_DATA%>" id="imgPrevPage" name="imgPrevPage" alt="前のデータへ" border="0" style="float: left;" onclick="afPreview('3');"></a>
     <%end if%>
	 <%If agintPageCount <> xIdy then%>   
 	    <a href="#"><img src="<%=G_CON_IMG_BTN_SUB_NEXT_DATA%>" id="imgNextPage" name="imgNextPage" alt="次のデータへ" border="0" style="float: left;" onclick="afPreview('2');"></a>
     <%end if%>
    </tr>
    </table>
	<div class="divKensakuFrame" style="width:800px;margin:5px; padding:2px;">
	<table width="100%">
	<tr valign="left">
		<td align="left">
		<table align="left" width="800px">
		<tr>
			<td nowrap width="700px" style="height:30px;">対象日　：　<%=agstrHeader%></td>
			<td nowrap width="*">
			</td>
		</tr>
        <%' If Cint(apintTenpoKbn) = 1 Then %>
		<tr>
			<td nowrap width="700px" style="height:30px;">店舗名　：　
			<select size="1" name="selTnpo" style="HEIGHT:22px;WIDTH:120px" onchange="afPreview('4');">
            <%For xIdx = 0 To xIdy - 1%>
            <option value='<% = xIdx %>'
            <%If xIdx = agintPageCount - 1 then%>
            selected
            <%End If %>
            ><%=agstrTenpoNm(xIdx)%></option>
            <%Next%>
			</select>			
			</td>
			<td nowrap width="*">			
			</td>
		</tr>
		<%'end if%>
			<input type="hidden" name="hidPhase"	value="1">
			<input type="hidden" name="selTenpo"	value="<%=aplngOwnerKigyoCD%>">
			<input type="hidden" name="selTenpoNm"	value="">
			<input type="hidden" name="selTenpoCd"	value="">
			<input type="hidden" name="hidPageCount"value="<%=agintPageCount%>">
			<input type="hidden" name="hidNow"value="<%=apstrNow%>">
			<input type="hidden" name="hidMaxPage"value="<%=xIdy%>">
		</table>
		</td>
	</tr>
	</table>
	</div>
    <br>
	<table width="700px">
	<tr>
	<td width="50%">
    <% If Cint(apintTenpoKbn) = 1 Then %>
	<input type="submit" value="全店舗PDF出力" name="btnPDFGukei" style="HEIGHT:25px;WIDTH:110px" onClick="afPreview('5');" id="btnPDFGukei">
    <%end if%>
	<input type="submit" value="表示店舗PDF出力" name="btnPDFTenpo" style="HEIGHT:25px;WIDTH:110px" onClick="afPreview('6');" id="btnPDFTenpo">
	</td>
 	<td align="right">
	<p><a HREF="#" onClick="document.frmKensaku.action = '<%=apstrNyuryokSeni%>';f=document.frmKensaku; f.submit();">売上日報入力</a></p>
	</td>
    </tr>
    </table>
    <br>
    <table width="1000px">
		<tr>
		    <td align="left" width="700px">
		    <font>※印は<%=apstrUriageNm%>(税込)による計算値です</font>
		    </td>
		    <td align="left">
		    <font>* チケット／クレジット売上 *</font>
		    </td>
		</tr>
	</table>
<div>	
	<table align="left" width="700px">
	    <tr>
	    <td colspan="10" >
	    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
		<tr>
		    <td class="cell_header" colspan="2" style="width:25%"></td>
		    <td class="cell_header" align="center" >日計</td>
		    <td class="cell_header" align="center" ></td>
		    <td class="cell_header" align="center" >累計</td>
		    <td class="cell_header" align="center" ></td>
		    <td class="cell_header" align="center" >日計</td>
		    <td class="cell_header" align="center" >累計</td>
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
		    <td class="cell_header" colspan="2" style="width:25%"><p>&nbsp;&nbsp;&nbsp;<a HREF="#" onClick="document.frmKensaku.action = '<%=URIAGE_UCHIWAKE%>';f=document.frmKensaku; f.submit();">割　引</a></p></td>
		    <td class="cell_field" align="right"><%=apstrBetuWariSu%></td> <!-- 日計 -->
		    <td class="cell_field" align="center">組</td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiWariSu%></td> <!-- 累計 -->
		    <td class="cell_field" align="center">組</td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=apstrBetuWari%></td> <!-- 日計 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiWari%></td> <!-- 累計 -->
		</tr>
		<tr>
		    <td class="cell_header" colspan="2"><p>&nbsp;&nbsp;&nbsp;<a HREF="#" onClick="document.frmKensaku.action = '<%=URIAGE_UCHIWAKE%>';f=document.frmKensaku; f.submit();">値　引</a></p></td>
		    <td class="cell_field" align="right"><%=apstrBetuNebikiSu%></td> <!-- 日計 -->
		    <td class="cell_field" align="center">組</td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiNebikiSu%></td> <!-- 累計 -->
		    <td class="cell_field" align="center">組</td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=apstrBetuNebiki%></td> <!-- 日計 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiNebiki%></td> <!-- 累計 -->
		</tr>
		<tr>
		    <td class="cell_header" colspan="2"><p>&nbsp;&nbsp;&nbsp;<a HREF="#" onClick="document.frmKensaku.action = '<%=URIAGE_UCHIWAKE%>';f=document.frmKensaku; f.submit();">販促券</a></p></td>
		    <td class="cell_field" align="right"><%=apstrBetuHansokuSu%></td> <!-- 日計 -->
		    <td class="cell_field" align="center">組</td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiHansokuSu%></td> <!-- 累計 -->
		    <td class="cell_field" align="center">組</td> <!-- 単位 -->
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
		    <td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;外税対象売上</td>
		    <td class="cell_field"></td> <!-- 日計 -->
		    <td class="cell_field"></td> <!-- 単位 -->
		    <td class="cell_field"></td> <!-- 累計 -->
		    <td class="cell_field"></td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=apstrBetuSotoZei%></td> <!-- 日計 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiSotoZei%></td> <!-- 累計 -->
		</tr>
		<tr>
		    <td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;内税対象売上</td>
		    <td class="cell_field"></td> <!-- 日計 -->
		    <td class="cell_field"></td> <!-- 単位 -->
		    <td class="cell_field"></td> <!-- 累計 -->
		    <td class="cell_field"></td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=apstrBetuUchZei%></td> <!-- 日計 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiUchZei%></td> <!-- 累計 -->
		</tr>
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
		    <td class="cell_header" colspan="2">&nbsp;消　費　税</td>
		    <td class="cell_field"></td> <!-- 日計 -->
		    <td class="cell_field"></td> <!-- 単位 -->
		    <td class="cell_field"></td> <!-- 累計 -->
		    <td class="cell_field"></td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=apstrBetuShohiZei%></td> <!-- 日計 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiShohiZei%></td> <!-- 累計 -->
		</tr>
		<tr>
		    <td class="cell_header" colspan="2">&nbsp;&nbsp;&nbsp;(内税消費税)</td>
		    <td class="cell_field"></td> <!-- 日計 -->
		    <td class="cell_field"></td> <!-- 単位 -->
		    <td class="cell_field"></td> <!-- 累計 -->
		    <td class="cell_field"></td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=apstrBetuUchShohiZei%></td> <!-- 日計 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiUchShohiZei%></td> <!-- 累計 -->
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
		    <td class="cell_header" colspan="2"><p>&nbsp;<a HREF="#" onClick="document.frmKensaku.action = '<%=KINMU_LINK%>';f=document.frmKensaku; f.submit();">労働時間／人時売上高 ※</a></p></td>
		    <td class="cell_field" align="right"><%=apstrBetuJinjiUriageSu%></td> <!-- 日計 -->
		    <td class="cell_field" align="center">Ｈ</td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiJinjiUriageSu%></td> <!-- 累計 -->
		    <td class="cell_field" align="center">Ｈ</td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=apstrBetuJinjiUriage%></td> <!-- 日計 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiJinjiUriage%></td> <!-- 累計 -->
		</tr>
		<tr>
		    <td class="cell_header" colspan="2"><p>　　　　　 　　<a HREF="#" onClick="document.frmKensaku.action = '<%=KINMU_LINK%>';f=document.frmKensaku; f.submit();">人時接客数</a></p></td>
		    <td class="cell_field" align="right"></td> <!-- 日計 -->
		    <td class="cell_field" align="center"></td> <!-- 単位 -->
		    <td class="cell_field" align="right"></td> <!-- 累計 -->
		    <td class="cell_field" align="center"></td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=apstrBetuJinjiSekyaku%></td> <!-- 日計 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiJinjiSekyaku%></td> <!-- 累計 -->
		</tr>
		<tr>
		    <td class="cell_header" colspan="2"><p>&nbsp;<a HREF="#" onClick="document.frmKensaku.action = '<%=URIAGE_YOSAN%>';f=document.frmKensaku; f.submit();">予算比／売上予算 ※</a></p></td>
		    <td class="cell_field" align="right"><%=apstrBetuUriageYosanSu%></td> <!-- 日計 -->
		    <td class="cell_field" align="center">％</td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiUriageYosanSu%></td> <!-- 累計 -->
		    <td class="cell_field" align="center">％</td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=apstrBetuUriageYosan%></td> <!-- 日計 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiUriageYosan%></td> <!-- 累計 -->
		</tr>
		<tr>
		    <td class="cell_header" colspan="2"><p>&nbsp;<a HREF="#" onClick="document.frmKensaku.action = '<%=URIAGE_YOSAN%>';f=document.frmKensaku; f.submit();">予算比／客数予算</a></p></td>
		    <td class="cell_field" align="right"><%=apstrBetuKyakuYosanSu%></td> <!-- 日計 -->
		    <td class="cell_field" align="center">％</td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiKyakuYosanSu%></td> <!-- 累計 -->
		    <td class="cell_field" align="center">％</td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=apstrBetuKyakuYosan%></td> <!-- 日計 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiKyakuYosan%></td> <!-- 累計 -->
		</tr>
		<tr>
		    <td class="cell_header" rowspan="11" style="width:3%"><p><a HREF="#" onClick="document.frmKensaku.action = '<%=URIAGE_UCHIWAKE%>';f=document.frmKensaku; f.submit();">支払内訳</a></p></td>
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
		    <td class="cell_header">&nbsp;<%=apstrBetuNinni1Su%></td>
		    <td class="cell_field" align="right"><%=apstrBetuNinni1Su%></td> <!-- 日計 -->
		    <td class="cell_field" align="center">件</td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiNinni1Su%></td> <!-- 累計 -->
		    <td class="cell_field" align="center">件</td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=apstrBetuNinni1%></td> <!-- 日計 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiNinni1%></td> <!-- 累計 -->
		</tr>
		<tr>
		    <td class="cell_header">&nbsp;<%=apstrBetuNinni2Su%></td>
		    <td class="cell_field" align="right"><%=apstrBetuNinni2Su%></td> <!-- 日計 -->
		    <td class="cell_field" align="center">件</td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiNinni2Su%></td> <!-- 累計 -->
		    <td class="cell_field" align="center">件</td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=apstrBetuNinni2%></td> <!-- 日計 -->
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
		    <td class="cell_header" colspan="2"><p>&nbsp;<a HREF="#" onClick="document.frmKensaku.action = '<%=URIAGE_UCHIWAKE%>';f=document.frmKensaku; f.submit();">戻し（一括取消）</a></p></td>
		    <td class="cell_field" align="right"><%=apstrBetuModosiSu%></td> <!-- 日計 -->
		    <td class="cell_field" align="center">件</td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiModosiSu%></td> <!-- 累計 -->
		    <td class="cell_field" align="center">件</td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=apstrBetuModosi%></td> <!-- 日計 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiModosi%></td> <!-- 累計 -->
		</tr>
		<tr>
		    <td class="cell_header" colspan="2"><p>&nbsp;<a HREF="#" onClick="document.frmKensaku.action = '<%=URIAGE_UCHIWAKE%>';f=document.frmKensaku; f.submit();">訂正（取消）</a></p></td>
		    <td class="cell_field" align="right"><%=apstrBetuTeiseiSu%></td> <!-- 日計 -->
		    <td class="cell_field" align="center">件</td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiTeiseiSu%></td> <!-- 累計 -->
		    <td class="cell_field" align="center">件</td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=apstrBetuTeisei%></td> <!-- 日計 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiTeisei%></td> <!-- 累計 -->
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
		    <td class="cell_header" colspan="2"><p>&nbsp;<a HREF="#" onClick="document.frmKensaku.action = '<%=URIAGE_UCHIWAKE%>';f=document.frmKensaku; f.submit();">入　金</a></p></td>
		    <td class="cell_field" align="right"><%=apstrBetuNyukinSu%></td> <!-- 日計 -->
		    <td class="cell_field" align="center">件</td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiNyukinSu%></td> <!-- 累計 -->
		    <td class="cell_field" align="center">件</td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=apstrBetuNyukin%></td> <!-- 日計 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiNyukin%></td> <!-- 累計 -->
		</tr>
		<tr>
		    <td class="cell_header" colspan="2"><p>&nbsp;<a HREF="#" onClick="document.frmKensaku.action = '<%=URIAGE_UCHIWAKE%>';f=document.frmKensaku; f.submit();">出　金</a></p></td>
		    <td class="cell_field" align="right"><%=apstrBetuShukinSu%></td> <!-- 日計 -->
		    <td class="cell_field" align="center">件</td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiShukinSu%></td> <!-- 累計 -->
		    <td class="cell_field" align="center">件</td> <!-- 単位 -->
		    <td class="cell_field" align="right"><%=apstrBetuShukin%></td> <!-- 日計 -->
		    <td class="cell_field" align="right"><%=agstrRuikeiShukin%></td> <!-- 累計 -->
		</tr>
		<tr>
		    <td class="cell_header" colspan="2"><p>&nbsp;<a HREF="#" onClick="document.frmKensaku.action = '<%=URIAGE_UCHIWAKE%>';f=document.frmKensaku; f.submit();">返　金</a></p></td>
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
		<tr>
		</tr>
		<tr>
		</tr>
	    <tr>
	    <td colspan="10" >

	</td>
	</tr>
	</table>
    <table width="50%" class="tbl_radius tbl_shadow tbl_border">
		<tr>
		    <td class="cell_header" style="width:46%" align="center">名称</td>
		    <td class="cell_header" style="width:27%" align="center">回数</td>
		    <td class="cell_header" style="width:27%" align="center">金額</td>
		</tr>
<% 
	xIdx = xIdxNow	
	if xIdx = 0 then
%>	
		<tr>
		    <td class="cell_field" align="left"><%=apMeisai(267,xIdx)%></td>
		    <td class="cell_field" align="right"><%=apMeisai(268,xIdx)%></td>
		    <td class="cell_field" align="right"><%=apMeisai(269,xIdx)%></td>
		</tr>
		<tr>
		    <td class="cell_field" align="left"><%=apMeisai(270,xIdx)%></td>
		    <td class="cell_field" align="right"><%=apMeisai(271,xIdx)%></td>
		    <td class="cell_field" align="right"><%=apMeisai(272,xIdx)%></td>
		</tr>
		<tr>
		    <td class="cell_field" align="left"><%=apMeisai(273,xIdx)%></td>
		    <td class="cell_field" align="right"><%=apMeisai(274,xIdx)%></td>
		    <td class="cell_field" align="right"><%=apMeisai(275,xIdx)%></td>
		</tr>
		<tr>
		    <td class="cell_field" align="left"><%=apMeisai(276,xIdx)%></td>
		    <td class="cell_field" align="right"><%=apMeisai(277,xIdx)%></td>
		    <td class="cell_field" align="right"><%=apMeisai(278,xIdx)%></td>
		</tr>
		<tr>
		    <td class="cell_field" align="left"><%=apMeisai(279,xIdx)%></td>
		    <td class="cell_field" align="right"><%=apMeisai(280,xIdx)%></td>
		    <td class="cell_field" align="right"><%=apMeisai(281,xIdx)%></td>
		</tr>	

<%
    xIdx = xIdx +1
	end if		
    Do Until apMeisai(8,xIdx-1) <> apMeisai(8,xIdx)
%>
		<tr>
		    <td class="cell_field" align="left"><%=apMeisai(267,xIdx)%></td>
		    <td class="cell_field" align="right"><%=apMeisai(268,xIdx)%></td>
		    <td class="cell_field" align="right"><%=apMeisai(269,xIdx)%></td>
		</tr>
		<tr>
		    <td class="cell_field" align="left"><%=apMeisai(270,xIdx)%></td>
		    <td class="cell_field" align="right"><%=apMeisai(271,xIdx)%></td>
		    <td class="cell_field" align="right"><%=apMeisai(272,xIdx)%></td>
		</tr>
		<tr>
		    <td class="cell_field" align="left"><%=apMeisai(273,xIdx)%></td>
		    <td class="cell_field" align="right"><%=apMeisai(274,xIdx)%></td>
		    <td class="cell_field" align="right"><%=apMeisai(275,xIdx)%></td>
		</tr>
		<tr>
		    <td class="cell_field" align="left"><%=apMeisai(276,xIdx)%></td>
		    <td class="cell_field" align="right"><%=apMeisai(277,xIdx)%></td>
		    <td class="cell_field" align="right"><%=apMeisai(278,xIdx)%></td>
		</tr>
		<tr>
		    <td class="cell_field" align="left"><%=apMeisai(279,xIdx)%></td>
		    <td class="cell_field" align="right"><%=apMeisai(280,xIdx)%></td>
		    <td class="cell_field" align="right"><%=apMeisai(281,xIdx)%></td>
		</tr>
		
   <%
    xIdx = xIdx +1
    Loop 
%>	
	</table>	
</div>

</form>
<script Language="JavaScript">
<!--
    //検索ページに画面遷移に必要なデータを設定
    asSetPage();

    //検索条件画面をサブミット
	function submit() {
	    alert("aaaaaa");
		document.frmKensaku.action = '../test/drilldownB.asp';
		document.frmKensaku.submit();
	}
    
//-->
</script>
<%
End Function
%>






