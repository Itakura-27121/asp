<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : const.asp
'*  ‹@”\ŠT—v    : ’è”‚¨‚æ‚ÑA’è”“I‚ÉŽg—p‚·‚éƒ‚ƒWƒ…[ƒ‹ƒOƒ[ƒoƒ‹•Ï”‚ÌéŒ¾
'*  ”õl        : 
'*  XV—š—ð    : Rev 13. 2. 1 V‹Kì¬ by ˆÀ“c
'*              : Rev 15.10.14 No.15_055 “`•[§Œä‚Ì‹æ•ª’Ç‰Á by ––‰i
'*              : Rev 16.2.22  No.15_015 HÞƒXƒe[ƒ^ƒXŠÇ— ‰æ–Ê‘JˆÚ§Œä’Ç‰Á by ––‰i
'*              : Rev 16.6.2   No.16_007 ƒzƒ“ƒ_ŠJ”­(#208) by “¡–{
'*              : Rev 18.6.15  No.18_029  yƒEƒIƒNƒj—l‘Î‰žŠÜ‚ÞzŽg—p“ú‘Î‰ž(s-856)‘Î‰ž by Îì
'************************************************************************

'yƒfƒoƒbƒOƒ‚[ƒhƒtƒ‰ƒOz
'  ƒtƒ‰ƒO‚ªTrue‚Ìê‡A•K—v‚É‰ž‚¶‚ÄƒfƒoƒbƒOƒƒO‚Ìo—Í‚ðs‚Á‚Ä‰º‚³‚¢B
'  iˆøŒp‚¬•Ï”’lASQL•¶Aajax‚ÌƒGƒ‰[HTMLA“™j
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True
'  ƒfƒoƒbƒOî•ñƒRƒŒƒNƒVƒ‡ƒ“
Dim apDebugInformation

'yƒ|[ƒ^ƒ‹ƒVƒXƒeƒ€IDz
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'yƒ^ƒCƒgƒ‹z
Const P_CON_TITLE_BROWSER = "Žd“ü“`•["	'ƒuƒ‰ƒEƒU‚Ìƒ^ƒCƒgƒ‹ƒo[‚É•\Ž¦‚³‚ê‚éƒ^ƒCƒgƒ‹
Dim apstrTitle

'yƒTƒuƒ^ƒCƒgƒ‹z
Const P_CON_SUB_TITLE_ID = 18001
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle
Dim apstrTitleColor

'y€–Úà–¾z
Set apDescriptionIdList = CreateObject("Scripting.Dictionary")
Call apDescriptionIdList.Add("Toria‚”ukaiSyokuzai", 1)
Call apDescriptionIdList.Add("OrderBookTourokuJokyo", 1)

'y—˜—pŽÒ‹æ•ªz
'1:CON_ASPITA2:CON_SIIREA3:CON_HONBUA4:CON_TENPOA5:CON_SVA6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))

Dim apintWkComType
apintWkComType = Trim(CStr(Session("Wk_ComType")))

'yƒƒOo—Í—p–¼Ìz
'AjaxŒÄoŽž‚Í“KØ‚ÉŽó‚¯“n‚·‚±‚Æ
Dim apstrLogName

'yFC‹æ•ªz
'0:G_CON_FC_MODE_NORMALA1:G_CON_FC_MODE_SEEA2:G_CON_FC_MODE_SERA3:G_CON_FC_MODE_SVR
Dim apintFcMode

'yƒƒOƒIƒ“Šé‹ÆCDz
Dim aplngLogonKigyoCd
aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'yƒƒOƒIƒ““X•ÜCDz
Dim aplngLogonTempoCd
aplngLogonTempoCd	= cfTryCLng(Trim(Session("wk_BrcCD")), 0)

'yƒƒOƒIƒ“ƒ†[ƒUz
Dim apstrLogonUserId
apstrLogonUserId	= Trim(Session("LogonId"))

'y‹N“®“úŽžz
Dim apstrStartUpDateTime

'y“X•Ü‹æ•ªz
'0:G_CON_TENPO_KBN_TENPOi“X•Üj
'1:G_CON_TENPO_KBN_TENPO_HONBUi“X•Ü+–{•”j
'2:G_CON_TENPO_KBN_TENPO_HAISOUi“X•Ü+”z‘—j
'3:G_CON_TENPO_KBN_HONBU_HAISOUi–{•”+”z‘—j
'4:G_CON_TENPO_KBN_HAISOUi”z‘—j
'9:G_CON_TENPO_KBN_ALLi‘S‚Äj
'¦“X•ÜŠÖ˜A‹¤’Ê•”•i‚Ì–¢Žg—pŽž‚Í•s—v
Dim apintTenpoKbn
apintTenpoKbn = G_CON_TENPO_KBN_ALL

'yˆ—ƒ‚[ƒhz
Const P_CON_SHORI_MODE_MEISAI	 = 1	'–¾×ŒŸõE•\Ž¦‰æ–Ê•\Ž¦
Const P_CON_SHORI_MODE_PATTERN	 = 2	'ƒpƒ^[ƒ“Ý’è
Const P_CON_SHORI_MODE_SAMPLE	 = 3	'‹¤’Ê•”•iŽg—pƒTƒ“ƒvƒ‹‰æ–Ê


'y‹æ•ª’lz
'ŒŸõðŒ
Const P_CON_MEISAI_KENSAKU_SUCCESS = 1	'ˆ—¬Œ÷
Const P_CON_MEISAI_KENSAKU_NONE    = 2	'ƒf[ƒ^–³‚µ
Const P_CON_MEISAI_KENSAKU_ERROR   = 3	'ˆ—ƒGƒ‰[
Const ERROR_COMMENT	= 4

'y”’lÝ’èz
'Ajaxƒ^ƒCƒ€ƒAƒEƒg(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'•\Ž¦Œ”‰Šú’l
Const P_CON_MAX_COUNT_DEFAULT = 10

'y•\Ž¦Œ”ƒŠƒXƒgz
Dim aparrMaxCount(4)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25

'y‰æ–ÊƒtƒF[ƒYz
Const CON_PHASE_TEISEI 	 = 0           '-- 0FŽd“ü“`•[ˆê——(“`•[”Ô†¸Ø¯¸)‚æ‚è‘JˆÚ
Const CON_PHASE_MIKENPIN = 1           '-- 1F–¢ŒŸ•iˆê——(“`•[”Ô†¸Ø¯¸)‚æ‚è‘JˆÚ
Const CON_PHASE_NEWHEN 	 = 2           '-- 2FÒÆ­°(•Ô•i“`•[“o˜^)‚æ‚èA“`•[“o˜^‚Ì•Ô•i“`•[“o˜^‚æ‚è‘JˆÚ
Const CON_PHASE_NEW_LIST = 3           '-- 3FŽd“ü“`•[ˆê——V‹K“o˜^‚æ‚è‘JˆÚ
Const CON_PHASE_HENPIN 	 = 4           '-- 4F“`•[’ù³‚Ì•Ô•i“`•[“o˜^‚æ‚è‘JˆÚ
Const CON_PHASE_SABUN	 = 5           '-- 5F“`•[’ù³‚Ì·•ª“`•[“o˜^‚æ‚è‘JˆÚ
Const CON_PHASE_KAIKAKE  = 6           '-- 6F”ƒŠ|–¾×Æ‡‚Ì“`•[’ù³‰Ÿ‰º‚æ‚è‘JˆÚ
Const CON_PHASE_NEW_MENU = 7           '-- 7FÒÆ­°(“`•[“o˜^)‚æ‚è‘JˆÚ


'yƒf[ƒ^ƒtƒF[ƒYz
Const CON_DATA_SHIIRE 	 		 = 0   '-- 0FyŽd“ü“`•[ˆê——“`•[”Ô†¸Ø¯¸‚æ‚è‘JˆÚz OR y”ƒŠ|–¾×Æ‡‚Ì“`•[’ù³‰Ÿ‰º‚æ‚è‘JˆÚz --- Žd“ü“`•[(”„ã“`•[)
Const CON_DATA_YOTEI 			 = 1   '-- 1Fy–¢ŒŸ•iˆê——“`•[”Ô†¸Ø¯¸‚æ‚è‘JˆÚz										     --- “üo‰×—\’è“`•[(”„ã“`•[)
Const CON_DATA_SHIIRE_SABUNHENPI = 2   '-- 2F–¢ŒŸ•iˆê——‚æ‚è‘JˆÚ‚Å·•ªE•Ô•i“`•[“o˜^ƒ{ƒ^ƒ“‰Ÿ‰º                               --- Žd“ü“`•[(”„ã“`•[)
Const CON_DATA_NONE 			 = 3   '-- 3FÒÆ­°(“`•[“o˜^)‚æ‚è‘JˆÚAŽd“ü“`•[ˆê——V‹K“o˜^‚æ‚è‘JˆÚ                           --- ƒf[ƒ^‚È‚µ(V‹K)
Const CON_DATA_YOTEI_SABUNHENPI  = 4   '-- 4FŽd“ü“`•[ˆê——‚æ‚è‘JˆÚ‚Å·•ªE•Ô•i“`•[“o˜^ƒ{ƒ^ƒ“‰Ÿ‰º                             --- “üo‰×—\’è“`•[


'yƒwƒbƒ_[•\Ž¦•”•ªz
Const CON_MODE_DENPYO_TOUROKU = 0         '“`•[“o˜^Žž
Const CON_MODE_TEISEI		  = 1         '“`•[’ù³
Const CON_MODE_HENPIN_SABUN = 2           '•Ô•i“`•[“o˜^ŽžA·•ª“`•[“o˜^Žž


'y“`•[•\Ž¦Indexz
Const CON_HEDDER_S_DENPYO_NUM 				  = 0	'(ŽQÆƒe[ƒuƒ‹)Šé‹Æ“`•[”Ô†
Const CON_HEDDER_S_MOTO_DENPYO_NUM 			  = 1	'(ŽQÆƒe[ƒuƒ‹)Œ³Šé‹Æ“`•[”Ô†
Const CON_HEDDER_S_DENPYO_KUBUN 			  = 2	'(ŽQÆƒe[ƒuƒ‹)“`•[‹æ•ª
Const CON_HEDDER_S_SHIHARAI_KUBUN 			  = 3	'(ŽQÆƒe[ƒuƒ‹)Žx•¥‹æ•ª
Const CON_HEDDER_S_SHIIRE_DAY 				  = 4	'(ŽQÆƒe[ƒuƒ‹)Žd“ü“ú
Const CON_HEDDER_S_SEISAN_SHIIRE_DAY		  = 5	'(ŽQÆƒe[ƒuƒ‹)¸ŽZŽd“ü“ú
Const CON_HEDDER_TENPO_CD					  = 6	'“X•ÜCD
Const CON_HEDDER_TENPO_NAME					  = 7	'“X•Ü–¼Ì
Const CON_HEDDER_BUMON_NAME					  = 8	'•”–å–¼Ì
Const CON_HEDDER_SHIIRESAKI_CD				  = 9	'Žd“üæCD
Const CON_HEDDER_SHIIRESAKI_RYAKU_NAME		  = 10	'Žd“üæ—ªÌ
Const CON_HEDDER_KAMOKU_NAME				  = 11	'‰È–Ú–¼Ì
Const CON_HEDDER_S_DENPYO_GOUKEI			  = 12	'(ŽQÆƒe[ƒuƒ‹)“`•[‡Œv‹àŠz
Const CON_HEDDER_S_DENPYO_SOTOZEI_TAISYO	  = 13	'(ŽQÆƒe[ƒuƒ‹)“`•[ŠOÅ‘ÎÛ‹àŠz
Const CON_HEDDER_S_DENPYO_SOTOZEI_SYOUHIZEI	  = 14	'(ŽQÆƒe[ƒuƒ‹)“`•[ŠOÅÁ”ïÅ‹àŠz
Const CON_HEDDER_GOUKEI_HASUU_KETA			  = 15	'‡Œv’[”Œ…”
Const CON_HEDDER_GOUKEI_HASUU_SYORI_KUBUN	  = 16	'‡Œv’[”ˆ—‹æ•ª
Const CON_HEDDER_SYOUHIZEI_HASUU_KETA		  = 17	'Á”ïÅ’[”Œ…”
Const CON_HEDDER_SYOUHIZEI_HASUU_SYORI_KUBUN  = 18	'Á”ïÅ’[”ˆ—‹æ•ª
Const CON_HEDDER_S_SHIIRESAKI_CD			  = 19	'(ŽQÆƒe[ƒuƒ‹)Žd“üæCD
Const CON_HEDDER_S_BUMON_CD					  = 20	'(ŽQÆƒe[ƒuƒ‹)•”–åCD
Const CON_HEDDER_S_KAMOKU_CD				  = 21	'(ŽQÆƒe[ƒuƒ‹)‰È–ÚCD
Const CON_HEDDER_TENPO_KUBUN				  = 22	'“X•Ü‹æ•ª
Const CON_HEDDER_GYOUTAI_KUBUN				  = 23	'‹Æ‘ÔCD
Const CON_HEDDER_S_TENPO_GOUKEI				  = 24	'(ŽQÆƒe[ƒuƒ‹)“X•Ü“`•[‡Œv‹àŠz
Const CON_HEDDER_S_TENPO_SOTOZEI_TAISYO		  = 25	'(ŽQÆƒe[ƒuƒ‹)“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz
Const CON_HEDDER_S_TENPO_SOTOZEI_SYOUHIZEI	  = 26	'(ŽQÆƒe[ƒuƒ‹)“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz
Const CON_HEDDER_S_KENPIN_KUBUN				  = 27	'(ŽQÆƒe[ƒuƒ‹)ŒŸ•i‹æ•ª
Const CON_HEDDER_S_SHIIRESAKI_EIGYOUSYO_CD	  = 28	'(ŽQÆƒe[ƒuƒ‹)Žd“üæ‰c‹ÆŠCD
Const CON_HEDDER_S_KOUSHIN_DAY				  = 29	'(ŽQÆƒe[ƒuƒ‹)XV“ú•t
Const CON_HEDDER_S_HACCHU_DAY				  = 30	'(ŽQÆƒe[ƒuƒ‹)”­’“ú
Const CON_HEDDER_S_SHIIRESAKI_DENPYO_NUM	  = 31	'(ŽQÆƒe[ƒuƒ‹)Žd“üæ“`•[”Ô†
Const CON_HEDDER_TENPO_TANKA_KUBUN			  = 32	'“X•Ü“K—p’P‰¿‹æ•ª
Const CON_HEDDER_DENPYO_SEIGYO_KUBUN		  = 33	'“`•[§Œä‹æ•ª
Const CON_HEDDER_KENPIN_SEIGYO_KUBUN		  = 34	'ŒŸ•i§Œä‹æ•ª
Const CON_HEDDER_JIDO_KENPIN_KUBUN			  = 35	'Ž©“®ŒŸ•i‹æ•ª
Const CON_HEDDER_SYUKKA_KAKUTEI_FLAG		  = 36	'o‰×Šm’èÌ×¸Þ
Const CON_HEDDER_ISAN_FLAG					  = 37	'ˆáŽZÌ×¸Þ
Const CON_HEDDER_S_BIKOU					  = 38	'(ŽQÆƒe[ƒuƒ‹)”õl
Const CON_HEDDER_BIKOU						  = 39	'”õl
Const CON_HEDDER_S_TEKIYOU_SETTEI			  = 40	'(ŽQÆƒe[ƒuƒ‹)“E—vÝ’è
Const CON_HEDDER_S_HAISOU_PATTERN_CD		  = 41	'(ŽQÆƒe[ƒuƒ‹»ÌÞ)”z‘—ÊßÀ°ÝCD
Const CON_HEDDER_HAISOU_PATTERN_NAME		  = 42	'”z‘—ÊßÀ°Ý–¼Ì
Const CON_HEDDER_SYOUHIZEI_RATE				  = 43	'(ŽQÆƒe[ƒuƒ‹»ÌÞ)Á”ïÅ—¦
Const CON_HEDDER_UTIZEI_SYOUHIZEI			  = 44	'(ŽQÆƒe[ƒuƒ‹»ÌÞ)“`•[“àÅÁ”ïÅ‹àŠz
Const CON_HEDDER_TENPO_UTIZEI_SYOUHIZEI		  = 45	'(ŽQÆƒe[ƒuƒ‹»ÌÞ)“X•Ü“`•[“àÅÁ”ïÅ‹àŠz
Const CON_HEDDER_KOUSHIN_DATE				  = 46	'(ŽQÆƒe[ƒuƒ‹)XV“ú•t
Const CON_HEDDER_HATYU_USESTARTDAY			  = 47	'(”­’ºÝÄÛ°Ù)Žg—pŠJŽn“ú
'¥CON_DATA_SHIRE‚Ìê‡‚Ì‚Ý
Const CON_HEDDER_URIAGE_DAY					  = 48	'(”„ã“`•[)”„ã“ú
Const CON_HEDDER_NOUHIN_DAY					  = 49	'(”„ã“`•[)”[•i“ú
Const CON_HEDDER_DENPYO_GOUKEI				  = 50	'(”„ã“`•[)“`•[‡Œv‹àŠz
Const CON_HEDDER_DENPYO_SOTOZEI_SYOUHIZEI	  = 51	'(”„ã“`•[)“`•[ŠOÅÁ”ïÅ‹àŠz
Const CON_HEDDER_TENPO_DENPYO_GOUKEI		  = 52	'(”„ã“`•[)“X•Ü“`•[‡Œv‹àŠz
Const CON_HEDDER_TENPO_DENPYO_SOTOZEI_SYOUHIZEI= 53	'(”„ã“`•[)“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz
Const CON_HEDDER_URIAGE_SYOUHIZEI_RATE		  = 54	'(”„ã“`•[»ÌÞ)Á”ïÅ—¦
Const CON_HEDDER_URIAGE_UTIZEI_SYOUHIZEI	  = 55	'(”„ã“`•[»ÌÞ)“`•[“àÅÁ”ïÅ‹àŠz
Const CON_HEDDER_URIAGE_TENPO_UTIZEI_SYOUHIZEI= 56	'(”„ã“`•[»ÌÞ)“X•Ü“`•[“àÅÁ”ïÅ‹àŠz
Const CON_HEDDER_SINKI_DENPYO_SEIGYO_KUBUN    = 57  '(Šé‹ÆŽd“üæ)V‹K“`•[“o˜^§Œä‹æ•ª
Const CON_HEDDER_HACCHUSHO_KEN_NOHINSHO_NO	  = 58	'”­’‘Œ“”[•i‘No.
Const CON_HEDDER_USING_DATE	                  = 59	'ŽÀŽ{“ú

'y–¾×•\Ž¦Indexz
Const CON_MEISAI_SYOKUZAI_CD 				=0 	'Šé‹ÆHÞCD"
Const CON_MEISAI_SYOKUZAI_NAME 				=1 	'Šé‹ÆHÞ–¼Ì"
Const CON_MEISAI_KIKAKU 					=2 	'‹KŠi"
Const CON_MEISAI_HACCHU_IRISUU	 			=3 	'”­’“ü”"
Const CON_MEISAI_HACCHU_QUANTITY			=4 	'”­’”—Ê"
Const CON_MEISAI_HACCHU_TANI_NAME 			=5 	'(”­’)’PˆÊ–¼Ì" 
Const CON_MEISAI_SHIIRE_NUM 				=6 	'Žd“ü”—Ê"
Const CON_MEISAI_ZAIKO_TANI_NAME 			=7 	'(ÝŒÉ)’PˆÊ–¼Ì"
Const CON_MEISAI_SHIIRE_TANKA 				=8 	'Žd“ü’P‰¿"
Const CON_MEISAI_SHIIRE_MONEY 				=9 'Žd“ü‹àŠz"
Const CON_MEISAI_GYO_NUM 					=10 's”Ô†" 
Const CON_MEISAI_SYOUHIZEI_KUBUN 			=11 'Á”ïÅ‹æ•ª"
Const CON_MEISAI_GYOUSYA_SYOKUZAI_CD 		=12 '‹ÆŽÒHÞCD"
Const CON_MEISAI_SYUKKA_QUANTITY			=13 'o‰×”—Ê"
Const CON_MEISAI_TENPO_SHIIRE_TANKA 		=14 '“X•ÜŽd“ü’P‰¿"
Const CON_MEISAI_TENPO_SHIIRE_MONEY 		=15 '“X•ÜŽd“ü‹àŠz"
Const CON_MEISAI_TENPO_BAIKA 				=16 '“X•Ü”„‰¿"
Const CON_MEISAI_HONBU_BAIKA 				=17 '–{•””„‰¿"
Const CON_MEISAI_SOUBA_KUBUN 				=18 '‘Šê•i‹æ•ª"
Const CON_MEISAI_SYOKUTI_KUBUN 				=19 '”Œû‹æ•ª"
Const CON_MEISAI_FC_KUBUN 					=20 'FC‹æ•ª"
Const CON_MEISAI_TENPO_TANKA_TEKIYOU_KUBUN 	=21 '“X•Ü’P‰¿“E—v‹æ•ª"
Const CON_MEISAI_TEKIYOU_CD 				=22 '“E—vCD "
Const CON_MEISAI_TEKIYOU_NAME 				=23 '“E—v–¼Ì"
Const CON_MEISAI_TEKIYOU_MONGON 			=24 '“E—v•¶Œ¾"
Const CON_MEISAI_SYOKUZAI_DELETE_FLAG 		=25 'HÞíœ”»’fÌ×¸Þ"
Const CON_MEISAI_VMTANKA_SHIYOU_FLAG 		=26 'VM’P‰¿‚ÌŽg—p”»’fÌ×¸Þ"
Const CON_MEISAI_VMTENPO_BAIKA 				=27 'VM“X•Ü”„‰¿"
Const CON_MEISAI_TENPO_TANKA_TEKIYOU_FLAG 	=28 '“X•Ü’P‰¿“K—pÌ×¸Þ"
Const CON_MEISAI_UP_RATE 					=29 'UP—¦"
Const CON_MEISAI_UP_MONEY 					=30 'UPŠz"
Const CON_MEISAI_HASUU_SYORI_KUBUN 			=31 '’[”ˆ—‹æ•ª"
Const CON_MEISAI_HASUU_KETA 				=32 '’[”Œ…”"
Const CON_MEISAI_TANKA_TANI					=33	'’P‰¿’PˆÊ
Const CON_MEISAI_SYOKUZAI_ID				=34 'HÞID
'¥CON_DATA_SHIRE‚Ìê‡‚Ì‚Ý
Const CON_MEISAI_URIAGE_NUM 				=35 '(”„ã“`•[)”„ã”—Ê"
Const CON_MEISAI_URIAGE_TANKA 				=36 '(”„ã“`•[)”„ã’P‰¿"
Const CON_MEISAI_URIAGE_MONEY 				=37 '(”„ã“`•[)”„ã‹àŠz"
Const CON_MEISAI_TENPO_URIAGE_TANKA			=38 '(”„ã“`•[)“X•Ü”„ã’P‰¿"
Const CON_MEISAI_TENPO_URIAGE_MONEY 		=39 '(”„ã“`•[)“X•Ü”„ã‹àŠz"

Const COL_MEISAI_SUBMF_JISSHI_DATE          = 40      'ŽÀŽ{“ú
Const COL_MEISAI_SUBMF_TEIKYO_TIME_CODE     = 41      '’ñ‹ŸŽžŠÔCD
Const COL_MEISAI_SUBMF_TEIKYO_TIME_NAME     = 42      '’ñ‹ŸŽžŠÔ–¼Ì
Const COL_MEISAI_SUBMF_SHOKUSYU             = 43      'HŽí
Const COL_MEISAI_SUBMF_RYORI_NAME           = 44      '—¿—–¼
Const COL_MEISAI_SUBMF_URIAGE_JISSHI_DATE   = 45      'ŽÀŽ{“ú(ˆáŽZî•ñ•\Ž¦—p)
Const COL_MEISAI_SUBMF_URIAGE_TEIKYO_TIME_CODE = 46   '’ñ‹ŸŽžŠÔCD(ˆáŽZî•ñ•\Ž¦—p)
Const COL_MEISAI_SUBMF_URIAGE_TEIKYO_TIME_NAME = 47   '’ñ‹ŸŽžŠÔ–¼Ì(ˆáŽZî•ñ•\Ž¦—p)
Const COL_MEISAI_SUBMF_URIAGE_SHOKUSYU      = 48      'HŽí(ˆáŽZî•ñ•\Ž¦—p)
Const COL_MEISAI_SUBMF_URIAGE_RYORI_NAME    = 49      '—¿—–¼(ˆáŽZî•ñ•\Ž¦—p)
Const COL_MEISAI_SUBMF_KOWAKENUM            = 50      '¬•ª‚¯s”Ô†

'yƒŒƒCƒ„[–¾×•\Ž¦Indexz
Const CON_LAYER_KIGYO_SYOKUZAI_CD 			= 0 'Šé‹ÆHÞCD
Const CON_LAYER_KIGYO_SYOKUZAI_NAME 		= 1 'Šé‹ÆHÞ–¼Ì
Const CON_LAYER_GYOUSYA_SYOKUZAI_CD 		= 2 '‹ÆŽÒHÞCD
Const CON_LAYER_SYOKUZAI_ID_NUM 			= 3 'HÞIDŽ}”Ô
Const CON_LAYER_HONBU_BAIKA 				= 4 '–{•””„‰¿
Const CON_LAYER_TENPO_BAIKA 				= 5 '“X•Ü”„‰¿
Const CON_LAYER_ZAIKO_TANI_NAME 			= 6 '(ÝŒÉ’PˆÊ)’PˆÊ–¼Ì
Const CON_LAYER_HACCHU_TANI_NAME	 		= 7 '(”­’’PˆÊ)’PˆÊ–¼Ì
Const CON_LAYER_SYOUHIZEI_KUBUN 			= 8 'Á”ïÅ‹æ•ª
Const CON_LAYER_HACCHU_IRISU			 	= 9 '”­’“ü”
Const CON_LAYER_KIKAKU 						= 10 '‹KŠi
Const CON_LAYER_SYOKUTI_KUBUN 				= 11 '”Œû‹æ•ª
Const CON_LAYER_SOUBA_KUBUN 				= 12 '‘Šê•i‹æ•ª
Const CON_LAYER_TENPO_TENKA_TEKIYOU_KUBUN 	= 13 '“X•Ü’P‰¿“K—p‹æ•ª
Const CON_LAYER_MOTO_TENPO_BAIKA 			= 14 'Œ³“X•Ü”„‰¿
Const CON_LAYER_VM_TEKIYOU_FLG 				= 15 'VM“K—pFLG
Const CON_LAYER_TENPO_TANKA_TKEIYOU_FLG 	= 16 '“X•Ü’P‰¿“K—pÌ×¸Þ
Const CON_LAYER_UP_RATE 					= 17 'UP—¦
Const CON_LAYER_UP_MONEY 					= 18 'UPŠz
Const CON_LAYER_HASU_SYORI_KUBUN 			= 19 '’[”ˆ—‹æ•ª
Const CON_LAYER_HASU_KERA 					= 20 '’[”Œ…”
Const CON_LAYER_SYOKUZAI_ID					= 21 'HÞID

'FC‹æ•ª”»’f
Const fckubun_1 = 1
'ƒRƒƒ“ƒgAŠm’èƒ{ƒ^ƒ“•\Ž¦”»’f
Const comment_none = 1

'ƒƒbƒZ[ƒW
Const P_CON_MEG_HENPIN_MINUS      = "•Ô•i“`•[“o˜^ŽžA”—Ê‚Ì|iƒ}ƒCƒiƒXj“ü—Í‚Í•s‰Â‚Å‚·B"

'’ñ‹ŸŽžŠÔŽæ“¾‚ÌÛ‚ÌIndex
Const P_CON_IDX_TEIKYO_TIME_CODE = 0
Const P_CON_IDX_TEIKYO_TIME_NAME = 1

'ƒ\ƒtƒƒŠ‘ÎÛŠé‹Æ‚ª‘¶Ý‚·‚é‚©‚Ç‚¤‚©(0:‘¶Ý‚µ‚È‚¢ 1:‘¶Ý)
Const P_CON_FLG_SOFTOMERIT_USE_KIGYO_NOTEXIST = 0
Const P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST    = 1

'Ajax‚ÅŽg—p‚·‚éˆ—ƒR[ƒh’l
Const P_CON_SHORI_KUBUN_CHANGE_SHIIRESAKI         = 1        'Žd“üæ•ÏXŽž
Const P_CON_SHORI_KUBUN_CHANGE_TENPO              = 2        '“X•Ü•ÏXŽž
Const P_CON_SHORI_KUBUN_CHANGE_SEISAN_SHIIRE_DATE = 3        '¸ŽZŽd“ü“ú•ÏXŽž

'Žg—p“ú—˜—p‹æ•ªƒtƒ‰ƒO(0:—˜—p‚µ‚È‚¢A1:—˜—p‚·‚éiŽw’è–³‚µ‚ð‹–‰ÂjA2:—˜—p‚·‚éiŽw’è–³‚µ‚ð‹–‰Â‚µ‚È‚¢)
Const P_CON_FLG_USINGDATE_NO_USE = 0
Const P_CON_FLG_USINGDATE_USE_ANY = 1
Const P_CON_FLG_USINGDATE_USE_REQUIRED = 2

'¬•ª‚¯“ü—Í—˜—p‹æ•ª (0:—˜—p‚µ‚È‚¢A1:HÞ–ˆ‚É—˜—pÝ’èA2:—˜—p‚·‚é)
Const P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_NOTUSE   = 0    '—˜—p‚µ‚È‚¢
Const P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_EACH     = 1    'HÞ–ˆ‚É—˜—pÝ’è
Const P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_USE      = 2    '—˜—p‚·‚é
%>
