<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : const.asp
'*  ‹@”\ŠT—v    : ’è”‚¨‚æ‚ÑA’è”“I‚ÉŽg—p‚·‚éƒ‚ƒWƒ…[ƒ‹ƒOƒ[ƒoƒ‹•Ï”‚ÌéŒ¾
'*  ”õl        : 
'*  XV—š—ð    : Rev 14. 3. 6 V‹Kì¬ byˆÀ“c
'*              : Rev 14.10.20 •”–å‚ª‘¶Ý‚·‚é“X•Ü‚Å•”–å:0“o˜^‚³‚ê‚é•s‹ï‡‘Î‰ž by ˆÀ“c
'*              : Rev 16.5.27  No.16_007 ƒzƒ“ƒ_ŠJ”­(#208) by “¡–{
'*              : Rev 16.9.16  No.16_043 ‰È–Úƒ`ƒFƒbƒN‹@”\‹­‰»(#623) by Žð“õ
'*              : Rev 17.9.25  No.17_040 ƒ}ƒXƒ^ŽQÆ‹æ•ª‚ð•ÏX by ¼”ö
'*              : Rev 18.6.13  No.18_029  yƒEƒIƒNƒj—l‘Î‰žŠÜ‚ÞzŽg—p“ú‘Î‰ž(s-856)‘Î‰ž by Îì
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
apintConst_SystemPortalId = SYS_PORTAL_ID_SHIIRE

'yƒ^ƒCƒgƒ‹z
Const P_CON_TITLE_BROWSER = "”„ã“`•["	'ƒuƒ‰ƒEƒU‚Ìƒ^ƒCƒgƒ‹ƒo[‚É•\Ž¦‚³‚ê‚éƒ^ƒCƒgƒ‹
Dim apstrTitle

'yƒTƒuƒ^ƒCƒgƒ‹z
Const P_CON_SUB_TITLE_ID = 10004
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle
Dim apstrTitleColor

'y€–Úà–¾z
Set apDescriptionIdList = CreateObject("Scripting.Dictionary")
Call apDescriptionIdList.Add("ToriatukaiSyokuzai", 1)
Call apDescriptionIdList.Add("OrderBookTourokuJokyo", 1)
Call apDescriptionIdList.Add("HaisouPattern", 1)


'y—˜—pŽÒ‹æ•ªz
'1:CON_ASPITA2:CON_SIIREA3:CON_HONBUA4:CON_TENPOA5:CON_SVA6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))

'yFC‹æ•ªz
'0:G_CON_FC_MODE_NORMALA1:G_CON_FC_MODE_SEEA2:G_CON_FC_MODE_SERA3:G_CON_FC_MODE_SVR
Dim apintFcMode

'yƒƒOo—Í—p–¼Ìz
'AjaxŒÄoŽž‚Í“KØ‚ÉŽó‚¯“n‚·‚±‚Æ
Dim apstrLogName

'yƒ}ƒXƒ^ŽQÆ‹æ•ªz
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION			iM_Šé‹Æ‘I‘ð‚ðŽQÆj
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI			iM_Šé‹ÆŽd“üæ‚ðŽQÆj
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO			iM_Žd“üæ‰c‹ÆŠÝ’è‚ðŽQÆj
'3:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION	iM_“X•ÜŽd“üæ‘I‘ð‚ðŽQÆj
'4:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO  i[M_“X•ÜŽd“üæ‘I‘ð]‚Æ[M_Žd“üæ‰c‹ÆŠÝ’è]‚ðŽQÆj
'5:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO  ([M_Šé‹ÆŽd“üæ]‚Æ[M_“X•ÜŽd“üæ‘I‘ð]‚Æ[M_Žd“üæ‰c‹ÆŠÝ’è]‚ðŽQÆ)
Dim apintMstReferType
apintMstReferType = G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO

'yƒƒ“ƒeƒiƒ“ƒXŠé‹ÆŒÀ’èƒtƒ‰ƒOz
Dim apblnFlagMaintenanceOnly
apblnFlagMaintenanceOnly = False

'yƒƒOƒIƒ“Žd“üæ/Šé‹ÆCDz
Dim aplngLogonShiiresakiKigyoCd
aplngLogonShiiresakiKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'yƒƒOƒIƒ“‰c‹ÆŠCDz
Dim apintLogonEigyoshoCd
apintLogonEigyoshoCd	= cfTryCLng(Trim(Session("wk_BrcCd")), 0)

'yƒƒOƒIƒ“ƒ†[ƒUz
Dim apstrLogonUserId
apstrLogonUserId	= Trim(Session("LogonId"))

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
Const CON_PHASE_NEW    		 = 0	'ÒÆ­°‚æ‚èV‹K“`•[ì¬
Const CON_PHASE_NOMAL   	 = 1	'o‰×Šm’èˆê——‚©‚ç‚Ì„ˆÚ(’ù³)
Const CON_PHASE_MISYUKKA	 = 2	'–¢o‰×ˆê——‚©‚ç‚Ì„ˆÚ(’ù³)
Const CON_PHASE_NEWLIST 	 = 3    'o‰×Šm’èˆê——‚©‚ç‚Ì‘JˆÚ(V‹K)F”„ã“`•[
Const CON_PHASE_NEWHENLIST 	 = 4    'o‰×Šm’èˆê——‚©‚ç‚Ì‘JˆÚ(V‹K)F•Ô•i“`•[
Const CON_PHASE_MINEWLIST 	 = 5    '–¢o‰×Šm’èˆê——‚©‚ç‚Ì‘JˆÚ(V‹K)F”„ã“`•[
Const CON_PHASE_MINEWHENLIST = 6    '–¢o‰×Šm’èˆê——‚©‚ç‚Ì‘JˆÚ(V‹K)F•Ô•i“`•[
Const CON_PHASE_NEWHEN  	 = 7	'•Ô•i“`•[ì¬(V‹K)	
Const CON_PHASE_HENPIN  	 = 8	'•Ô•i“`•[ì¬(Œ³“`)	
Const CON_PHASE_SABUN   	 = 9	'·•ª“`•[ì¬(Œ³“`)	
Const CON_PHASE_ISAN    	 = 10	'ˆáŽZÁ‚µž‚Ý		
Const CON_PHASE_ISAN_MI 	 = 11	'ˆáŽZÁ‚µž‚Ý(–¢o‰×)
Const CON_PHASE_URIKAGE		 = 12   '”„Š|Æ‡
Const CON_PHASE_UPDNEW		 = 13	'XVŒãu‘±‚¯‚ÄV‹K“`•[“o˜^‚ðs‚¤v


'’è”’è‹`iDataPhasej
Const CON_DATA_URIAGE   = 0		'”„ã“`•[
Const CON_DATA_YOTEI    = 1		'“üo‰×—\’è“`•[
Const CON_DATA_SHIIRE   = 2		'Žd“ü“`•[
Const CON_DATA_NONE     = 3		'ƒf[ƒ^‚È‚µ(V‹K)
Const CON_DATA_SHIIRE2  = 4		'Žd“ü“`•[(ˆê•”“üo‰×“`•[)

'y‹æ•ª’lz
'ŒŸõðŒ
Const P_CON_MEISAI_KENSAKU_SUCCESS = 1	'ˆ—¬Œ÷
Const P_CON_MEISAI_KENSAKU_NONE    = 2	'ƒf[ƒ^–³‚µ
Const P_CON_MEISAI_KENSAKU_ERROR   = 3	'ˆ—ƒGƒ‰[

'yƒwƒbƒ_[•\Ž¦•”•ªz
Const CON_MODE_DENPYO_TOUROKU = 0       '“`•[“o˜^Žž
Const CON_MODE_TEISEI		  = 1       '“`•[’ù³
Const CON_MODE_HENPIN_SABUN   = 2       '•Ô•i“`•[“o˜^ŽžA·•ª“`•[“o˜^Žž


'y”’lÝ’èz
'Ajaxƒ^ƒCƒ€ƒAƒEƒg(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'•\Ž¦Œ”‰Šú’l
Const P_CON_MAX_COUNT_DEFAULT = 5

'y•\Ž¦Œ”ƒŠƒXƒgz
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100


'yì¬“úŽžz
'AjaxŒÄoŽž‚Í“KØ‚ÉŽó‚¯“n‚·‚±‚Æ
Dim apstrDateTime


'y“`•[Í¯ÀÞ°î•ñIndexz
Const CON_HEDDER_S_DEN_NUM 				  	  = 0	'(ŽQÆƒe[ƒuƒ‹)Šé‹Æ“`•[”Ô†
Const CON_HEDDER_S_MOTO_DEN_NUM 			  = 1	'(ŽQÆƒe[ƒuƒ‹)Œ³Šé‹Æ“`•[”Ô†
Const CON_HEDDER_S_DEN_KUBUN 			      = 2	'(ŽQÆƒe[ƒuƒ‹)“`•[‹æ•ª
Const CON_HEDDER_S_SHIHARAI_KUBUN 			  = 3	'(ŽQÆƒe[ƒuƒ‹)Žx•¥‹æ•ª
Const CON_HEDDER_S_SYUKKA_DAY 				  = 4	'(ŽQÆƒe[ƒuƒ‹)o‰×“ú(Žd“ü“ú)
Const CON_HEDDER_S_URIAGE_DAY				  = 5	'(ŽQÆƒe[ƒuƒ‹)”„ã“ú(¸ŽZŽd“ü“ú)
Const CON_HEDDER_KIGYO_NAME					  = 6	'Šé‹Æ—ªÌ
Const CON_HEDDER_TENPO_NAME					  = 7	'“X•Ü–¼Ì
Const CON_HEDDER_BUMON_NAME					  = 8	'•”–å–¼Ì
Const CON_HEDDER_KAMOKU_NAME				  = 9	'‰È–Ú–¼Ì								©ŸŽè‚É’Ç‰Á
Const CON_HEDDER_S_TENPO_GOUKEI				  = 10	'(ŽQÆƒe[ƒuƒ‹)“X•Ü“`•[‡Œv‹àŠz
Const CON_HEDDER_S_TENPO_ZEI_TAISYO		  	  = 11	'(ŽQÆƒe[ƒuƒ‹)“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz
Const CON_HEDDER_S_TENPO_ZEI_SYOUHIZEI	  	  = 12	'(ŽQÆƒe[ƒuƒ‹)“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz
Const CON_HEDDER_S_DEN_GOUKEI			  	  = 13	'(ŽQÆƒe[ƒuƒ‹)“`•[‡Œv‹àŠz
Const CON_HEDDER_S_DEN_ZEI_TAISYO	  		  = 14	'(ŽQÆƒe[ƒuƒ‹)“`•[ŠOÅ‘ÎÛ‹àŠz
Const CON_HEDDER_S_DEN_ZEI_SYOUHIZEI	  	  = 15	'(ŽQÆƒe[ƒuƒ‹)“`•[ŠOÅÁ”ïÅ‹àŠz
Const CON_HEDDER_KIGYO_SHIIRESAKI_CD		  = 16	'Šé‹Æ/Žd“üæCD
Const CON_HEDDER_TENPO_INFO				  	  = 17	'FC‹æ•ª,“X•ÜCD,“X•ÜŽd“ü’P‰¿Ý’è‹æ•ª
Const CON_HEDDER_TENPO_CD				  	  = 18	'“X•ÜCD									©ŸŽè‚É’Ç‰Á
Const CON_HEDDER_BUMON_CD				  	  = 19	'•”–åCD
Const CON_HEDDER_SHIIRE_EIGYO_CD			  = 20	'Žd“üæ‰c‹ÆŠCD							©ŸŽè‚É’Ç‰Á
Const CON_HEDDER_S_SHIIRESAKI_DEN_NUM	  	  = 21	'(ŽQÆƒe[ƒuƒ‹)Žd“üæŠé‹Æ“`•[”Ô†
Const CON_HEDDER_S_KAMOKU_CD				  = 22	'(ŽQÆƒe[ƒuƒ‹)‰È–ÚCD
Const CON_HEDDER_S_HACCHU_DAY				  = 23	'(ŽQÆƒe[ƒuƒ‹)”­’“ú
Const CON_HEDDER_S_KOUSHIN_DATE				  = 24	'(ŽQÆƒe[ƒuƒ‹)XV“ú•t
Const CON_HEDDER_FC_KUBUN				  	  = 25	'FC‹æ•ª
Const CON_HEDDER_S_KOUSHIN_FLG				  = 26	'(ŽQÆƒe[ƒuƒ‹)XVÌ×¸Þ
Const CON_HEDDER_SEISAN_SHIIRE_DAY		  	  = 27	'(ŽQÆƒe[ƒuƒ‹)¸ŽZŽd“ü“ú
Const CON_HEDDER_S_KOUSHIN_DAY2				  = 28	'(ŽQÆƒe[ƒuƒ‹)XV“ú•t
Const CON_HEDDER_KENPIN_FLG			  	      = 29	'ŒŸ•iÌ×¸Þ
Const CON_HEDDER_ISAN_FLAG					  = 30	'ˆáŽZÌ×¸Þ
Const CON_HEDDER_KAIKAKESHIME_DATE			  = 31	'”ƒŠ|’÷”NŒŽ“ú
Const CON_HEDDER_KAIKAKE_DAY				  = 32	'”ƒŠ|“ú
Const CON_HEDDER_DEN_SEIGYO_KUBUN		  	  = 33	'“`•[§Œä‹æ•ª
Const CON_HEDDER_SYORI_KUBUN				  = 34  '‡Œv’[”ˆ—‹æ•ª, ‡Œv’[”Œ…”, Á”ïÅ’[”ˆ—‹æ•ª, Á”ïÅ’[”Œ…”, Šé‹ÆCD
Const CON_HEDDER_URIAGE_BIKOU				  = 35	'”„ã“`•[.”õl
Const CON_HEDDER_SHIIRE_BIKOU				  = 36	'Žd“ü“`•[.”õl(Šé‹Æ)
Const CON_HEDDER_S_TEKIYOU_SETTEI			  = 37	'(ŽQÆƒe[ƒuƒ‹)“E—vÝ’è
Const CON_HEDDER_M_TANKA_JIDO_HANEI_KBN		  = 38	'ƒ}ƒXƒ^’P‰¿Ž©“®”½‰f‹æ•ª
Const CON_HEDDER_SHIIRE_TENPO_GOUKEI		  = 39	'(Žd“ü“`•[)“X•Ü“`•[‡Œv‹àŠz
Const CON_HEDDER_SHIIRE_TENPO_ZEI_TAISYO  	  = 40	'(Žd“ü“`•[)“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz
Const CON_HEDDER_SHIIRE_TENPO_ZEI_SYOUHIZEI   = 41	'(Žd“ü“`•[)“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz
Const CON_HEDDER_SHIIRE_DEN_GOUKEI		  	  = 42	'(Žd“ü“`•[)“`•[‡Œv‹àŠz
Const CON_HEDDER_SHIIRE_DEN_ZEI_TAISYO 		  = 43	'(Žd“ü“`•[)“`•[ŠOÅ‘ÎÛ‹àŠz
Const CON_HEDDER_SHIIRE_DEN_ZEI_SYOUHIZEI	  = 44	'(Žd“ü“`•[)“`•[ŠOÅÁ”ïÅ‹àŠz
Const CON_HEDDER_SUB_PIKKING_DAY	  		  = 45	'(ŽQÆƒe[ƒuƒ‹»ÌÞ)Ëß¯·Ý¸Þ“ú
Const CON_HEDDER_SUB_SYOUHIZEI	  			  = 46	'(ŽQÆƒe[ƒuƒ‹»ÌÞ)Á”ïÅ—¦
Const CON_HEDDER_SUB_HAISOU_PATTERN_CD	  	  = 47	'(ŽQÆƒe[ƒuƒ‹»ÌÞ)”z‘—ÊßÀ°ÝCD
Const CON_HEDDER_SUB_UTIZEI_SYOUHIZEI	  	  = 48	'(ŽQÆƒe[ƒuƒ‹»ÌÞ)“`•[“àÅÁ”ïÅ‹àŠz
Const CON_HEDDER_SUB_TENPO_UTIZEI_SYOUHIZEI	  = 49	'(ŽQÆƒe[ƒuƒ‹»ÌÞ)“X•Ü“`•[“àÅÁ”ïÅ‹àŠz
Const CON_HEDDER_SHIIRE_SYOUHIZEI	 		  = 50	'(Žd“ü“`•[)Á”ïÅ—¦
Const CON_HEDDER_SHIIRE_HAISOU_PATTERN_CD	  = 51	'(Žd“ü“`•[)”z‘—ÊßÀ°ÝCD
Const CON_HEDDER_SHIIRE_UTI_SYOUHIZEI	  	  = 52	'(Žd“ü“`•[)“`•[“àÅÁ”ïÅ‹àŠz
Const CON_HEDDER_SHIIRE_TEN_UTI_SYOUHIZEI	  = 53	'(Žd“ü“`•[)“X•Ü“`•[“àÅÁ”ïÅ‹àŠz
Const CON_HEDDER_SHIIRE_KAMOKUCD			  = 54	'(Žd“ü“`•[)‰È–ÚCD
Const CON_HEDDER_HAISOUPATTERN_NAME			  = 55	'”z‘—ÊßÀ°Ý–¼Ì
Const CON_HEDDER_USE_STARTDAY				  = 56	'(”­’ºÝÄÛ°Ù)Žg—pŠJŽn“ú
Const CON_HEDDER_HACCHU_KIGYOCD				  = 57	'(”­’ºÝÄÛ°Ù)Šé‹ÆCD
Const CON_HEDDER_SYUKKAKAKUTEI				  = 58	'(“üo‰×—\’è“`•[)o‰×Šm’èÌ×¸Þ
Const CON_HEDDER_HACCHUSHO_KEN_NOHINSHO_NO	  = 59	'”­’‘Œ“”[•i‘No.
Const CON_HEDDER_USING_DATE	                  = 60	'ŽÀŽ{“ú

'y“`•[–¾×î•ñIndexz
Const COL_MEISAI_KSYOKUZAICD         = 0	'Šé‹ÆHÞCD
Const COL_MEISAI_GSYOKUZAINM         = 1	'‹ÆŽÒHÞ–¼Ì
Const COL_MEISAI_KIKAKU              = 2	'‹KŠi
Const COL_MEISAI_IRISU               = 3	'“ü”
Const COL_MEISAI_HATTYUSU            = 4	'”­’”—Ê
Const COL_MEISAI_HATTYUTANI          = 5	'”­’’PˆÊ–¼Ì
Const COL_MEISAI_SHIIRESU            = 6	'”„ã(Žd“ü)”—Ê
Const COL_MEISAI_ZAIKOTANI           = 7	'ÝŒÉ’PˆÊ(o‰×’PˆÊ)–¼Ì
Const COL_MEISAI_TANKA               = 8	'”„ã(Žd“ü)’P‰¿
Const COL_MEISAI_KINGAKU             = 9	'”„ã(Žd“ü)‹àŠz
Const COL_MEISAI_GYONO               = 10	's”Ô†
Const COL_MEISAI_ZEIKBN              = 11	'Å‹æ•ª
Const COL_MEISAI_GSYOKUZAICD         = 12	'‹ÆŽÒHÞCD
Const COL_MEISAI_SYUKKASU            = 13	'o‰×”—Ê
Const COL_MEISAI_TENTANKA            = 14	'“X•ÜŽd“ü’P‰¿
Const COL_MEISAI_TENKINGAKU          = 15	'“X•ÜŽd“ü‹àŠz
Const COL_MEISAI_MTENTANKA           = 16	'ƒ}ƒXƒ^“X•Ü’P‰¿(“X•Ü”„‰¿)
Const COL_MEISAI_MTANKA              = 17	'ƒ}ƒXƒ^’P‰¿(–{•””„‰¿)
Const COL_MEISAI_SOUBAKBN            = 18	'‘Šê•i‹æ•ª
Const COL_MEISAI_SYOKUCHI            = 19	'”Œû‹æ•ª
Const COL_MEISAI_STANKA              = 20	'Žd“ü’P‰¿
Const COL_MEISAI_SKINGAKU            = 21	'Žd“ü‹àŠz
Const COL_MEISAI_HBAIKA              = 22	'‹Œ–{•””„‰¿
Const COL_MEISAI_NEWHBAIKA           = 23	'V–{•””„‰¿
Const COL_MEISAI_GHBAIKA             = 24	'‹ÆŽÒ‹Œ–{•””„‰¿
Const COL_MEISAI_GNEWHBAIKA          = 25	'‹ÆŽÒV–{•””„‰¿
Const COL_MEISAI_ZENHBAIKA           = 26	'‘O‰ñ‹Œ–{•””„‰¿
Const COL_MEISAI_ZENNEWHBAIKA        = 27	'‘O‰ñV–{•””„‰¿
Const COL_MEISAI_ZENGHBAIKA          = 28	'‘O‰ñ‹ÆŽÒ‹Œ–{•””„‰¿
Const COL_MEISAI_ZENGNEWHBAIKA       = 29	'‘O‰ñ‹ÆŽÒV–{•””„‰¿
Const COL_MEISAI_DENTENTANKA         = 30	'“`•[“X•ÜŽd“ü’P‰¿
Const COL_MEISAI_DENTENKINGAKU       = 31	'“`•[“X•ÜŽd“ü‹àŠz
Const COL_MEISAI_TENTANKATEKIYO      = 32	'“X•Ü’P‰¿“K—p‹æ•ª
Const COL_MEISAI_TENMOTOTANKA222     = 33	'Œ³“X•Ü”„‰¿(ƒ}ƒXƒ^’P‰¿)
Const COL_MEISAI_TENMOTOTANKA        = 34	'Œ³“X•Ü‹Œ”„‰¿(UP—¦,UPŠz,ŒÅ’èŠz)?
Const COL_MEISAI_TENOLDTANKA_KBN     = 35	'“X•Ü‹Œ’P‰¿“K—p‹æ•ª
Const COL_MEISAI_MOTOTEN_NEWTANKA    = 36	'Œ³“X•ÜV”„‰¿
Const COL_MEISAI_TENNEWTANKA_KBN     = 37	'“X•ÜV’P‰¿“K—p‹æ•ª
Const COL_MEISAI_GYOTEN_OLDBAIKA     = 38	'‹ÆŽÒ“X•Ü‹Œ”„‰¿
Const COL_MEISAI_GYOTEN_OLDTANKA_KBN = 39	'‹ÆŽÒ“X•Ü‹Œ’P‰¿“K—p‹æ•ª
Const COL_MEISAI_GYOTEN_NEWBAIKA     = 40	'‹ÆŽÒ“X•ÜV”„‰¿
Const COL_MEISAI_GYOTEN_NEWTANKA_KBN = 41	'‹ÆŽÒ“X•ÜV’P‰¿“K—p‹æ•ª
Const COL_MEISAI_ZENTEN_OLDBAIKA     = 42	'‘O‰ñ“X•Ü‹Œ”„‰¿
Const COL_MEISAI_ZENTEN_NEWBAIKA     = 43	'‘O‰ñ“X•ÜV”„‰¿
Const COL_MEISAI_GYOZENTEN_OLDBAIKA  = 44	'‹ÆŽÒ‘O‰ñ“X•Ü‹Œ”„‰¿
Const COL_MEISAI_GYOZENTEN_NEWBAIKA  = 45	'‹ÆŽÒ‘O‰ñ“X•ÜV”„‰¿
Const COL_MEISAI_TEKIYOCD            = 46	'“E—vCD
Const COL_MEISAI_TEKIYOMEISYO        = 47	'“E—v–¼Ì
Const COL_MEISAI_TEKIYOMONGON        = 48	'“E—v•¶Œ¾
Const COL_MEISAI_SHOKUZAIDEL         = 49	'HÞíœ”»’fÌ×¸Þ
Const COL_MEISAI_TSTANKA_FLAG        = 50	'“X•ÜŽd“ü’P‰¿“K—pÌ×¸Þ
Const COL_MEISAI_VMTANKA_USEFLAG     = 51	'VM’P‰¿‚ÌŽg—p”»’fÌ×¸Þ
Const COL_MEISAI_TSTANKA_UP_RATE     = 52	'“X•ÜŽd“ü’P‰¿UP—¦
Const COL_MEISAI_TSTANKA_UP_GAKU     = 53	'“X•ÜŽd“ü’P‰¿UPŠz
Const COL_MEISAI_TSTANKA_HASU_KBN    = 54	'“X•ÜŽd“ü’P‰¿’[”ˆ—‹æ•ª
Const COL_MEISAI_TSTANKA_HASU_KETA   = 55	'“X•ÜŽd“ü’P‰¿’[”ˆ—Œ…”
Const COL_MEISAI_SYOKUZAI_ID	     = 56	'HÞID
Const COL_MEISAI_MSHIIRESU 		     = 57	'Žd“ü”—Ê
Const COL_MEISAI_MSHIIRETANKA        = 58	'Žd“ü’P‰¿
Const COL_MEISAI_MSHIIREKINGAKU      = 59	'Žd“ü‹àŠz
Const COL_MEISAI_MTENPOTANKA         = 60	'“X•Ü’P‰¿
Const COL_MEISAI_MTENPOKINGAKU       = 61	'“X•Ü‹àŠz
Const COL_MEISAI_SUBMF_JISSHI_DATE   = 62   'ŽÀŽ{“ú
Const COL_MEISAI_SUBMF_TEIKYO_TIME_CODE = 63   '’ñ‹ŸŽžŠÔCD
Const COL_MEISAI_SUBMF_TEIKYO_TIME_NAME = 64   '’ñ‹ŸŽžŠÔ–¼Ì
Const COL_MEISAI_SUBMF_SHOKUSYU      = 65   'HŽí
Const COL_MEISAI_SUBMF_RYORI_NAME    = 66   '—¿—–¼
Const COL_MEISAI_SUBMF_HATTYUSHA    = 67    '”­’ŽÒ
Const COL_MEISAI_SUBMF_SEKININSHA   = 68    'Ó”CŽÒ
Const COL_MEISAI_SUBMF_KOWAKENUM    = 69    '¬•ª‚¯s”Ô†

Const COL_MEISAI_SUBMF_SHIIRE_JISSHI_DATE   = 70      'ŽÀŽ{“ú(ˆáŽZî•ñ•\Ž¦—p)
Const COL_MEISAI_SUBMF_SHIIRE_TEIKYO_TIME_CODE = 71   '’ñ‹ŸŽžŠÔCD(ˆáŽZî•ñ•\Ž¦—p)
Const COL_MEISAI_SUBMF_SHIIRE_TEIKYO_TIME_NAME = 72   '’ñ‹ŸŽžŠÔ–¼Ì(ˆáŽZî•ñ•\Ž¦—p)
Const COL_MEISAI_SUBMF_SHIIRE_SHOKUSYU      = 73      'HŽí(ˆáŽZî•ñ•\Ž¦—p)
Const COL_MEISAI_SUBMF_SHIIRE_RYORI_NAME    = 74      '—¿—–¼(ˆáŽZî•ñ•\Ž¦—p)



'yHÞÚ²Ô°î•ñIndexz
Const COL_LAYER_KSYOKUZAICD      	= 0		'Šé‹ÆHÞCD
Const COL_LAYER_GSYOKUZAINM      	= 1		'‹ÆŽÒHÞ–¼Ì
Const COL_LAYER_GSYOKUZAICD      	= 2		'‹ÆŽÒHÞCD
Const COL_LAYER_TBAIKA           	= 3		'“X•Ü”„‰¿
Const COL_LAYER_HBAIKA      		= 4		'–{•””„‰¿
Const COL_LAYER_SYUKKATANI      	= 5		'o‰×’PˆÊ
Const COL_LAYER_JUCHUTANI      		= 6		'Žó’’PˆÊ
Const COL_LAYER_ZEI_KBN      		= 7		'Á”ïÅ‹æ•ª
Const COL_LAYER_IRISU            	= 8		'“ü”
Const COL_LAYER_KIKAKU      		= 9		'‹KŠi
Const COL_LAYER_SOUBAKBN			= 10	'‘Šê•i‹æ•ª
Const COL_LAYER_SYOKUCHI         	= 11	'”Œû‹æ•ª
Const COL_LAYER_OLDHBAIKA           = 12	'‹Œ–{•””„‰¿
Const COL_LAYER_NEWHBAIKA        	= 13	'V–{•””„‰¿
Const COL_LAYER_GHBAIKA          	= 14	'‹ÆŽÒ‹Œ–{•””„‰¿
Const COL_LAYER_GNEWHBAIKA       	= 15	'‹ÆŽÒV–{•””„‰¿
Const COL_LAYER_ZENHBAIKA        	= 16	'‘O‰ñ‹Œ–{•””„‰¿
Const COL_LAYER_ZENNEWHBAIKA     	= 17	'‘O‰ñV–{•””„‰¿
Const COL_LAYER_ZENGHBAIKA       	= 18	'‘O‰ñ‹ÆŽÒ‹Œ–{•””„‰¿
Const COL_LAYER_ZENGNEWHBAIKA       = 19	'‘O‰ñ‹ÆŽÒV–{•””„‰¿
Const COL_LAYER_TENTANKATEKIYO      = 20	'“X•Ü’P‰¿“K—p‹æ•ª
Const COL_LAYER_MOTOTEN_BAIKA       = 21	'Œ³“X•Ü”„‰¿
Const COL_LAYER_GYOTEN_OLDBAIKA     = 22	'‹ÆŽÒ“X•Ü‹Œ”„‰¿
Const COL_LAYER_GYOTEN_OLDTANKA_KBN = 23	'‹ÆŽÒ“X•Ü‹Œ’P‰¿“K—p‹æ•ª
Const COL_LAYER_GYOTEN_NEWBAIKA     = 24	'‹ÆŽÒ“X•ÜV”„‰¿
Const COL_LAYER_GYOTEN_NEWTANKA_KBN = 25	'‹ÆŽÒ“X•ÜV’P‰¿“K—p‹æ•ª
Const COL_LAYER_MOTOTEN_OLDBAIKA    = 26	'Œ³“X•Ü‹Œ”„‰¿
Const COL_LAYER_TENOLDTANKA_KBN     = 27	'“X•Ü‹Œ’P‰¿“K—p‹æ•ª
Const COL_LAYER_MOTOTEN_NEWTANKA    = 28	'Œ³“X•ÜV”„‰¿
Const COL_LAYER_TENNEWTANKA_KBN     = 29	'“X•ÜV’P‰¿“K—p‹æ•ª
Const COL_LAYER_ZENTEN_OLDBAIKA     = 30	'‘O‰ñ“X•Ü‹Œ”„‰¿
Const COL_LAYER_ZENTEN_NEWBAIKA     = 31	'‘O‰ñ“X•ÜV”„‰¿
Const COL_LAYER_GYOZENTEN_OLDBAIKA  = 32	'‹ÆŽÒ‘O‰ñ“X•Ü‹Œ”„‰¿
Const COL_LAYER_GYOZENTEN_NEWBAIKA  = 33	'‹ÆŽÒ‘O‰ñ“X•ÜV”„‰¿
Const COL_LAYER_TSTANKA_FLAG      	= 34	'“X•ÜŽd“ü’P‰¿“K—pÌ×¸Þ
Const COL_LAYER_VMTANKA_USEFLAG     = 35	'VM’P‰¿‚ÌŽg—p”»’fÌ×¸Þ
Const COL_LAYER_TSTANKA_UP_RATE   	= 36	'“X•ÜŽd“ü’P‰¿UP—¦
Const COL_LAYER_TSTANKA_UP_GAKU   	= 37	'“X•ÜŽd“ü’P‰¿UPŠz
Const COL_LAYER_TSTANKA_HASU_KBN  	= 38	'“X•ÜŽd“ü’P‰¿’[”ˆ—‹æ•ª
Const COL_LAYER_TSTANKA_HASU_KETA 	= 39	'“X•ÜŽd“ü’P‰¿’[”ˆ—Œ…”
Const COL_LAYER_SYOKUZAI_ID 		= 40	'HÞID
Const COL_LAYER_KAMOKU_CD 		    = 41	'‰È–ÚCD
Const COL_LAYER_KAMOKU_NAME		    = 42	'‰È–Ú–¼Ì

'“`•[Å‘åŒ”
Const COL_MAXDEN	= 6

'ƒƒbƒZ[ƒW
Const COL_MEG_HENPIN_MINUS      = "•Ô•i“`•[“o˜^ŽžA”—Ê‚Ì|iƒ}ƒCƒiƒXj“ü—Í‚Í•s‰Â‚Å‚·B"

'•”–åƒZƒŒƒNƒgƒGƒ‰[Žž’è”
Const COL_BUMONERR = -500

'Ajax‚ÅŽg—p‚·‚éˆ—ƒR[ƒh’l
Const P_CON_SHORI_KUBUN_FC_JUDGE                     = 1        'FC‹æ•ª”»’f
Const P_CON_SHORI_KUBUN_BIKO_DISP_CONTROL            = 2        '”õl•\Ž¦§Œä
Const P_CON_SHORI_KUBUN_KAKUTEI_COMMENT_DISP_CONTROL = 3        'Šm’èƒ{ƒ^ƒ“EƒRƒƒ“ƒg•\Ž¦§Œä
Const P_CON_SHORI_KUBUN_SOFTOMERIT_DISP_CONTROL      = 4        'ƒ\ƒtƒgƒƒŠƒbƒg•\Ž¦€–Ú‚Ì•\Ž¦§Œä
Const P_CON_SHORI_KUBUN_TEIKYO_TIME_BOX_CREATE       = 5        '’ñ‹ŸŽžŠÔƒZƒŒƒNƒg¶¬
Const P_CON_SHORI_KUBUN_KAMOKUHININKUBUN_CHECK       = 6        '‰È–ÚDisabled”»’è

'’ñ‹ŸŽžŠÔŽæ“¾‚ÌÛ‚ÌIndex
Const P_CON_IDX_TEIKYO_TIME_CODE = 0
Const P_CON_IDX_TEIKYO_TIME_NAME = 1

'ƒ\ƒtƒƒŠ‘ÎÛŠé‹Æ‚ª‘¶Ý‚·‚é‚©‚Ç‚¤‚©(0:‘¶Ý‚µ‚È‚¢ 1:‘¶Ý)
Const P_CON_FLG_SOFTOMERIT_USE_KIGYO_NOTEXIST = 0
Const P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST    = 1

'Žg—p“ú—˜—p‹æ•ªƒtƒ‰ƒO(0:—˜—p‚µ‚È‚¢A1:—˜—p‚·‚éiŽw’è–³‚µ‚ð‹–‰ÂjA2:—˜—p‚·‚éiŽw’è–³‚µ‚ð‹–‰Â‚µ‚È‚¢)
Const P_CON_FLG_USINGDATE_NO_USE = 0
Const P_CON_FLG_USINGDATE_USE_ANY = 1
Const P_CON_FLG_USINGDATE_USE_REQUIRED = 2

'¬•ª‚¯“ü—Í—˜—p‹æ•ª (0:—˜—p‚µ‚È‚¢A1:HÞ–ˆ‚É—˜—pÝ’èA2:—˜—p‚·‚é)
Const P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_NOTUSE   = 0    '—˜—p‚µ‚È‚¢
Const P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_EACH     = 1    'HÞ–ˆ‚É—˜—pÝ’è
Const P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_USE      = 2    '—˜—p‚·‚é

%>
