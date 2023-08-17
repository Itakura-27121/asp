<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : const.asp
'*  ‹@”\ŠT—v    : ’è”‚¨‚æ‚ÑAŽÀŽ¿“I‚É’è”‚Å‚ ‚éƒ‚ƒWƒ…[ƒ‹ƒOƒ[ƒoƒ‹•Ï”‚ÌéŒ¾
'*  ”õl        : 
'*  XV—š—ð    : Rev 15.02.20 V‹Kì¬ by “c’†
'*  @@@@    : Rev 16.03.01 No.15_068 ”z‘—•”–å‚ÌU‘Ö“`•[§Œä by ]è
'*  @@@@    : Rev 16.05.09 No.16_009 ’I‰µ“ü—ÍŒŸõðŒ(”¼»•ij’Ç‰Á by ]è
'*  @@@@    : Rev 16.05.30 No.16_007 ƒzƒ“ƒ_ŠJ”­(•a‰@‹‹H) ”õl’Ç‰Á by ²“¡
'*              : Rev 19.9.4 No.19_018  ŒŽ––’I‰µ‚ðs‚¤Û‚Ì–¢—ˆ“úƒ`ƒFƒbƒN‚ÉŠÖ‚·‚é‰üC‚ÌŒ(s-958) by “c’†()
'*              : Rev 22.2.22 No.240  ’I‰µ“ü—Í‚É‚¨‚¯‚é”¼»•i‚Ì•]‰¿’P‰¿Ž©“®XVis-1100j by ìã
'*              : Rev 23.8.16 No.281  ÝŒÉ’P‰¿ŒvŽZ•û–@‚É”N•Ê‘•½‹Ï–@‚ð’Ç‰Áis-1110jby ëŽR
'************************************************************************

'yƒ|[ƒ^ƒ‹ƒVƒXƒeƒ€IDz
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'yCSSƒtƒ@ƒCƒ‹EJSƒtƒ@ƒCƒ‹E‹¤’ÊƒXƒ^ƒCƒ‹z
Dim apstrSystemCss                          '‹@”\•ÊƒXƒ^ƒCƒ‹CSS'
Dim apstrProgramCss                         'ƒvƒƒOƒ‰ƒ€ŒÅ—LCSS'
Dim apstrProgramJs                          'ƒvƒƒOƒ‰ƒ€ŒÅ—LJS'
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PCˆÈŠO‚Å‚Ìƒwƒbƒ_•”‚Ì•(100%‚É‚·‚é‚Æ•s‹ï‡‚ªo‚é‚½‚ß)'
    apstrSystemCss = TM_CSS '‰æ–Ê‚É‡‚í‚¹‚Ä'
    apstrProgramCss = "../tmf850/default.css?20141211a"
    apstrProgramJs  = "../tmf850/default.js?20191001a"


'yƒ^ƒCƒgƒ‹z
Const P_CON_TITLE_BROWSER = "ÝŒÉŠî–{ƒ}ƒXƒ^"  'ƒuƒ‰ƒEƒU‚Ìƒ^ƒCƒgƒ‹ƒo[‚É•\Ž¦‚³‚ê‚éƒ^ƒCƒgƒ‹

'yƒTƒuƒ^ƒCƒgƒ‹z
Const P_CON_SUB_TITLE_ID = 13039
Const P_CON_SUB_TITLE_NO = 0

'y—˜—pŽÒ‹æ•ªz
'1:CON_ASPITA2:CON_SIIREA3:CON_HONBUA4:CON_TENPOA5:CON_SVA6:CON_MAKERKBN
Dim apstrComType
Dim apstrWkComType
Dim apblnIsAspit    'AspitŠÇ—ŽÒ‚Ìê‡Truei”N‚ÌƒeƒLƒXƒg•\Ž¦”»’è‚È‚Çj
Dim apblnIsTenpo    '“X•Üƒ†[ƒUƒƒOƒCƒ“‚Ìê‡True
apstrComType    = Trim(Session("ComType"))
apstrWkComType  = Trim(Session("wk_ComType"))
apblnIsAspit    = (apstrComType = CON_ASPIT)

'yƒƒOƒIƒ“Šé‹ÆCDz
Dim aplngLogonKigyoCd
aplngLogonKigyoCd   = cfTryCLng(Trim(Session("wk_ComCd")), 0)

'yƒƒOƒIƒ““X•ÜCDz
Dim apintLogonTenpoCd
apintLogonTenpoCd   = cfTryCLng(Trim(Session("wk_BrcCd")), 0)

'yƒƒOƒIƒ“ƒ†[ƒUz
Dim apstrLogonUserId
apstrLogonUserId    = Trim(Session("LogonId"))

'yƒT[ƒo[–¼z
Dim apstrServerName
apstrServerName     = cfGetServerName()

'y“X•Ü‹æ•ªz
Dim apintTenpoKbn
apintTenpoKbn = G_CON_TENPO_KBN_ALL

'yˆ—ƒ‚[ƒhz
Const P_CON_SHORI_MODE_ZAIKO    = 1    '“o˜^XV‰æ–Ê

'y’I‰µ–¢“ü—ÍHÞ‚ÌŠÇ—•û–@z
Const G_CON_TANAOROSI_ZERO_VALUE = 0
Const G_CON_TANAOROSI_THEORY_VALUE = 1

'yŒo”ï‰È–ÚÝŒÉŒvã‹æ•ªz
Const G_CON_NOT_KEIJO_VALUE = 0
Const G_CON_KEIJO_VALUE = 1

'y’P‰¿ŒvŽZ’PˆÊz
Const G_CON_TANKA_BUMON_VALUE = 0
Const G_CON_TANKA_TENPO_VALUE = 1

'y’P‰¿ŒvŽZ‹æ•ª(HÞ)z
Const G_CON_TANKA_LAST_SHIIRE_VALUE = 0
Const G_CON_TANKA_MONTH_AVG_VALUE = 1
Const G_CON_TANKA_MASTER_VALUE = 2
Const G_CON_TANKA_SAKIIRE_SAKIDASHI_VALUE = 3

'y’P‰¿ŒvŽZ‹æ•ª(”¼»•i)z
Const G_CON_TANKA_HANSEIHIN_SYOKUZAI_VALUE = 1
Const G_CON_TANKA_HANSEIHIN_MASTER_VALUE = 2

'y’P‰¿ŒvŽZÚ×iˆøŒpŠúŠÔjz
Const G_CON_TANKA_NOSET_VALUE = 0
Const G_CON_TANKA_PASTMONTH_VALUE = 1

'y’I‰µŽÀŽ{’PˆÊz
Const G_CON_TANAOROSI_IMPUNIT_BUMON_VALUE = 1
Const G_CON_TANAOROSI_IMPUNIT_TENPO_VALUE = 2

'y’I‰µŽÀŽ{‹æ•ªz
Const G_CON_TANAOROSI_IMPKUBUN_SHOKUZAI_VALUE = 0
Const G_CON_TANAOROSI_IMPKUBUN_HACHUBUNRUI_VALUE = 1

'y’I‰µƒJƒŒƒ“ƒ_[Žg—p‹æ•ªz
Const P_CON_TANAOROSI_CALENDAR_NOTUSE_VALUE = 0
Const P_CON_TANAOROSI_CALENDAR_KIGYOUSE_VALUE = 1
Const P_CON_TANAOROSI_CALENDAR_TENPOUSE_VALUE = 2

'yŒŽ––’I‰µ‹æ•ªz
Const P_CON_TANAOROSI_ENDMONTH_NOTPERFORM_VALUE = 0
Const P_CON_TANAOROSI_ENDMONTH_PERFORM_VALUE = 1

'yŒŽ––‚Ì‚ÝŽÀŽ{z
Const P_CON_TANAOROSI_ENDMONTH_ONLY_NOTPERFORM_VALUE = 0
Const P_CON_TANAOROSI_ENDMONTH_ONLY_PERFORM_VALUE = 1


'yT’I‰µ‹æ•ªz
Const P_CON_TANAOROSI_WEEK_NOTSHITEI_VALUE = 0
Const P_CON_TANAOROSI_WEEK_KOTEI_VALUE = 1
Const P_CON_TANAOROSI_WEEK_NINI_VALUE = 2

'y’I‰µ“ú•\Ž¦‹æ•ªz
Const G_CON_TANAOROSI_NOTDISP_VALUE = 0
Const G_CON_TANAOROSI_DISP_VALUE = 1
Const G_CON_TANAOROSI_DISP_ZENJITU_VALUE = 0
Const G_CON_TANAOROSI_DISP_TOJITU_VALUE = 1

'y’I‰µ“ü—Í•K{HÞðŒz
Const G_CON_TANAOROSI_REQUIRED_NOTSHITEI_VALUE = 0
Const G_CON_TANAOROSI_REQUIRED_SHITEI_VALUE = 1

'y’I‰µ“ü—Í”‘Ã“–«Áª¯¸‹@”\z
Const G_CON_TANAOROSI_VALIDCHK_NOTUSE_VALUE = 0
Const G_CON_TANAOROSI_VALIDCHK_USE_VALUE = 1

'y”z‘—•”–å”­’‚ÌŽ©“®U‘Ö‹@”\z
Const G_CON_HAISOFURIKAE_NOTUSE_VALUE = 0
Const G_CON_HAISOFURIKAE_USE_VALUE = 1

'y”z‘—•”–å‚ÌU‘Ö“X•Ü§Œä‹@”\z
Const G_CON_HAISOFURIKAE_TENPOCONTROL_NOTUSE_VALUE = 0
Const G_CON_HAISOFURIKAE_TENPOCONTROL_USE_VALUE = 1

'y”z‘—•”–å‚ÌU‘ÖHÞ§Œä‹@”\z
Const G_CON_HAISOFURIKAE_SYOKUZAICONTROL_NOTUSE_VALUE = 0
Const G_CON_HAISOFURIKAE_SYOKUZAICONTROL_USE_VALUE = 1

'y“X•Ü‚Å‚Ì”¼»•i’I‰µ“ü—Í§Œäz
Const G_CON_TENPO_HANSEIHIN_CONTROL_NOTUSE_VALUE = 0
Const G_CON_TENPO_HANSEIHIN_CONTROL_USE_VALUE = 1

'y”õlz
Const G_CON_BIKO_NOTDISP_VALUE = 0
Const G_CON_BIKO_DISP_VALUE = 1

'y“–ŒŽ––’I‰µ–¢—ˆ“ú‹–‰ÂÌ×¸Þz
Const P_CON_TANAOROSI_ENDMONTH_FUTUREDAY_NOTPERMISSION_VALUE = 0
Const P_CON_TANAOROSI_ENDMONTH_FUTUREDAY_PERMISSION_VALUE = 1

'yL_ƒƒO—pz
CONST P_CON_INS_UPD_DEL = 1				 '“o˜^EXVEíœ

'y”’lÝ’èz
'Ajaxƒ^ƒCƒ€ƒAƒEƒg(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'ƒR[ƒh“ü—ÍÅ‘å’l
Const P_CON_MAX_CODE_MULTIPLE = 200
'•\Ž¦Œ”‰Šú’l
Const P_CON_MAX_COUNT_DEFAULT = 15
'”NÅ¬’lEÅ‘å’l
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-2)
P_CON_MAX_YEAR = (Year(Now)+1)

'y‰æ‘œƒpƒXz
'ŒŸõðŒŠJ•Âƒ{ƒ^ƒ“
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA

'yƒƒbƒZ[ƒWz
Const P_CON_MSG_DATA_TRANSEFER1 = "€–Ú‚ª’Ç‰Á‚³‚ê‚Ä‚¢‚Ü‚·‚Ì‚ÅA“à—e‚ðŠm”F‚Ì‚¤‚¦XVƒ{ƒ^ƒ“‚ð‰Ÿ‚µ‚Ä‚­‚¾‚³‚¢B"
Const P_CON_MSG_DATA_TRANSEFER2 = "•ÏX‚ª‚È‚¢ê‡‚àˆÚsˆ—‚ðs‚¤‚½‚ß‚ÉXVƒ{ƒ^ƒ“‚ð‰Ÿ‚µ‚Ä‚­‚¾‚³‚¢B"

%>
