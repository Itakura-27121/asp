<!-- common_vbs -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : common_vbs.asp
'*  ‹@”\ŠT—v    : ‹Î‘Ó’÷F‹¤’ÊVBScript
'*  ”õl        : 
'*  XV—š—ð    : Rev 11.12.22 V‹Kì¬ by ‚–Ø
'*              : Rev 15.1.26  includeC³•ƒR[ƒhƒ`ƒFƒbƒN‘Î‰ž by ‹g‘º
'*              : Rev 15.8.31  ‡‚15_035 “X•Ü‚²‚Æ‚É•”ì¬EŽžŠÔ•\‹L‘Î‰ž by •Ÿ‰ª
'*				: Rev 15.11.13 No15-053 ‹Î‘Ó‹­§XV by —Í‹v
'************************************************************************
'¡’è”éŒ¾

'¡•Ï”éŒ¾
Dim apstrID		
Dim apstrUserId			'--- Õ°»ÞID
Dim apstrTenpoCd		'--- “X•ÜCD
Dim apintFcKbn			'--- FC‹æ•ª(0:’ÊíA1:¼Þ°Šé‹Æ–{•”A2:»Þ°Šé‹Æ–{•”A3:SVR)
Dim apintTenpoKbn		'--- “X•Ü‹æ•ª(0:“X•ÜA1:“X•Ü+–{•”A2:“X•Ü+”z‘—A3:–{•”+”z‘—A4:”z‘—A9:‘S‚Ä)
Dim apstrKitenbi		'--- •Â“X‚ÌŠî“_“ú
Dim apintKintaiMstFlg	'--- Û¸Þ²ÝŠé‹Æ‚Ì‹Î‘ÓŠî–{Ï½À‚Ì—L–³Ì×¸Þi0:Ï½À‚ ‚èA1:Ï½À‚È‚µj
Dim apintKintaiChkKbnFlg'--- ƒeƒ“ƒ|Šm”Fó‹µ‚Ì•\Ž¦Ì×¸Þi0:•\Ž¦‚È‚µA1:•\Ž¦‚ ‚èj


Dim apstrMessage		
Dim apintErrCd
Dim apstrDetail




Function afGetHiduke()
'************************************************************************
'*  ŠÖ”–¼@@		: Function afGetHiduke() 
'*  ‹@”\ŠT—v@		: ŒˆŽZ“úŽæ“¾
'*  ˆø”@@@		: –³‚µ
'*  –ß‚è’l@@		: –³‚µ
'*  ”õl@@@		:
'*  XV—š—ð@		: Rev 11.12.22 V‹Kì¬ by ‚–Ø
'*                  : Rev 15.8.31  ‡‚15_035 “X•Ü‚²‚Æ‚É•”ì¬EŽžŠÔ•\‹L‘Î‰ž by •Ÿ‰ª
'*				    : Rev 15.11.13 No15-053 ‹Î‘Ó‹­§XV by —Í‹v
'************************************************************************
Dim xSql		'SQL•¶Žš—ñ
Dim xCnt		'Œ”
Dim xData()		'ŒˆŽZÃÞ°À
Dim xKessanD	'ŒˆŽZ“ú
Dim xKessanM	'ŒˆŽZŒŽ
Dim xNendoFlg	'”N“xÌ×¸Þ
Dim xGetudoFlg  'ŒŽ“xÌ×¸Þ
Dim xNendo		'”N“x
Dim xDefMonth	'ŒŽ“x
Dim xTo
Dim xstrSysDate
Dim xResultCode
    
    '¼½ÃÑ“ú•tŽæ“¾(yyyy/mm/dd)
	xstrSysDate=left(cfSetDatetime(),10)
	
	'ŒˆŽZŒŽEŒˆŽZ“ú‚ð’Šo
	xSql = " SELECT ŒˆŽZŒŽ,ŒˆŽZ“ú,”N“xÌ×¸Þ,ŒŽ“xÌ×¸Þ FROM M_Šé‹Æ" & _
			   " WHERE Šé‹ÆCD=" & aplngKigyoCd

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetHiduke(0common_vbscript.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		    apstrMessage = MSG_ERR001
		    Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
		
	'ŒˆŽZ“ú‚ð‹‚ß‚é
	xKessanD = right("00" & xData(1,0),2)	'ŒˆŽZ“ú
	xKessanM = right("00" & xData(0,0),2)	'ŒˆŽZŒŽ
	xNendoFlg = CLng(xData(2,0))			'”N“xÌ×¸Þ
	xGetudoFlg = CLng(xData(3,0))			'ŒŽ“xÌ×¸Þ
	
	'ŒŽ“x‚ðŒŸõ
	Call csGetGetudo(xstrSysDate, xKessanD, xGetudoFlg, xDefMonth)
	'”N“x‚ðŒŸõ
	Call csGetGetudoDate(xDefMonth,xKessanD,xGetudoFlg,apstrKitenbi,xTo)
	'”N“x‚ðŒŸõ
	xNendo = cfGetTaisyoNendo(xDefMonth,xKessanM,xKessanD,xNendoFlg,xGetudoFlg)
	
	afGetHiduke = True

End Function
%>

<%
Function afGetKigyoSql(vSelKigyo,vSelFCOwner)
'************************************************************************
'*  ŠÖ”–¼@@		: Function afGetKigyoSql() 
'*  ‹@”\ŠT—v@		: Šé‹ÆÃÞ°À‚ÌŽæ“¾‚ÌSqlì¬
'*  ˆø”@@@		: vSelKigyo		‘I‘ðŠé‹ÆCD
'*		@@@		: vSelFCOwner	‘I‘ðFCµ°Å°Šé‹ÆCD
'*  –ß‚è’l@@		: Sql•¶
'*  ”õl@@@		: •Â“X“X•Ü‘Î‰ž‚Ì‚½‚ß‚Ìˆø”‚ª•K—v
'*  XV—š—ð@		: Rev 11.12.22 V‹Kì¬ by ‚–Ø
'************************************************************************
Dim xSql		'SQL•¶Žš—ñ

	afGetKigyoSql = ""

	xSql = " SELECT M_Šé‹Æ.Šé‹ÆCD,M_Šé‹Æ.Šé‹Æ—ªÌ"
	xSql = xSql & " FROM M_Šé‹Æ"
	xSql = xSql & " INNER JOIN (SELECT"
	xSql = xSql & "					M_“X•Ü.Šé‹ÆCD" 
	xSql = xSql & "					,M_“X•Ü.FCµ°Å°Šé‹ÆCD" 
	xSql = xSql & "             FROM M_“X•Ü" 
	'--- •Â“X“X•Ü‘Î‰ž
	xSql = xSql &			" INNER JOIN"
	xSql = xSql &			"       (" & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrUserId, apintTenpoKbn, apstrKitenbi, vSelKigyo, 0)
	xSql = xSql &			"       ) WK_Šé‹Æ"
	xSql = xSql &			"    ON M_“X•Ü.Šé‹ÆCD = WK_Šé‹Æ.Šé‹ÆCD"
	xSql = xSql &			"   AND M_“X•Ü.“X•ÜCD = WK_Šé‹Æ.“X•ÜCD ) FC_“X•Ü"
	if apintFcKbn = 1 then
		xSql = xSql & " ON M_Šé‹Æ.Šé‹ÆCD=FC_“X•Ü.Šé‹ÆCD"
	else
		xSql = xSql & " ON M_Šé‹Æ.Šé‹ÆCD=FC_“X•Ü.FCµ°Å°Šé‹ÆCD"
		if vSelFCOwner > 0 then
			xSql = xSql & " WHERE M_Šé‹Æ.Šé‹ÆCD = " & vSelFCOwner
		end if
	end if
	xSql = xSql & " GROUP BY M_Šé‹Æ.Šé‹ÆCD,M_Šé‹Æ.Šé‹Æ—ªÌ"
	xSql = xSql & " ORDER BY M_Šé‹Æ.Šé‹ÆCD"

	afGetKigyoSql = xSql
	
end function
%>

<%
Function afGetKintaiChkSql(vSelKigyo,vSelFCOwner)
'************************************************************************
'*  ŠÖ”–¼@@		: Function afGetKintaiChkSql() 
'*  ‹@”\ŠT—v@		: ‹Î‘ÓŠm”F‹æ•ª‚ÌŽæ“¾‚ÌSqlì¬
'*  ˆø”@@@		: vSelKigyo		‘I‘ðŠé‹ÆCD
'*		@@@		: vSelFCOwner	‘I‘ðFCµ°Å°Šé‹ÆCD
'*  –ß‚è’l@@		: Sql•¶
'*  ”õl@@@		: •Â“X“X•Ü‘Î‰ž‚Ì‚½‚ß‚Ìˆø”‚ª•K—v
'*  XV—š—ð@		: Rev 11.12.22 V‹Kì¬ by ‚–Ø
'************************************************************************
Dim xSql		'SQL•¶Žš—ñ

	afGetKintaiChkSql = ""
	
	xSql = xSql & " SELECT"
	xSql = xSql & "     WK_“X•Ü.Šé‹ÆCD"
	xSql = xSql & "     ,WK_“X•Ü.FCµ°Å°Šé‹ÆCD"
	xSql = xSql & "     ,WK_“X•Ü.“X•ÜCD"
	if apintFcKbn = 1 then	
		xSql = xSql & "     ,CASE WHEN WK_FCŠé‹ÆC³.FC“X•ÜÝ’è = 1 THEN WK_FCŠé‹ÆC³.‹Î‘ÓŠm”F‹æ•ª"
		xSql = xSql & "     ELSE"
		xSql = xSql & "     ISNULL( M_Šé‹ÆC³.‹Î‘ÓŠm”F‹æ•ª , WK_FCŠé‹ÆC³.‹Î‘ÓŠm”F‹æ•ª )"
		xSql = xSql & "     END AS ‹Î‘ÓŠm”F‹æ•ª"
	else
		xSql = xSql & "     ,CASE WHEN WK_“X•Ü.FCµ°Å°Šé‹ÆCD = 0 THEN M_Šé‹ÆC³.‹Î‘ÓŠm”F‹æ•ª"
		xSql = xSql & "     ELSE"
		xSql = xSql & "     CASE"
		xSql = xSql & "     WHEN WK_FCŠé‹ÆC³.FC“X•ÜÝ’è = 1 THEN WK_FCŠé‹ÆC³.‹Î‘ÓŠm”F‹æ•ª"
		xSql = xSql & "     ELSE"
		xSql = xSql & "     M_Šé‹ÆC³.‹Î‘ÓŠm”F‹æ•ª"
		xSql = xSql & "     END"
		xSql = xSql & "     END AS ‹Î‘ÓŠm”F‹æ•ª"
	end if
	xSql = xSql & "     ,ISNULL(WK_FCŠé‹ÆC³.FC“X•ÜÝ’è,M_Šé‹ÆC³.FC“X•ÜÝ’è) AS FC“X•ÜÝ’è"
	xSql = xSql & "     ,CASE WHEN ISNULL( WK_FCŠé‹ÆC³.FC“X•ÜÝ’è , M_Šé‹ÆC³.FC“X•ÜÝ’è ) = 0 THEN 0"
	xSql = xSql & "     ELSE"
	xSql = xSql & "     WK_“X•Ü.FCµ°Å°Šé‹ÆCD"
	xSql = xSql & "     END AS Ý’è‘ÎÛŠé‹ÆCD"
	xSql = xSql & " FROM"
	xSql = xSql & "     ("
	xSql = xSql & "         SELECT"
	xSql = xSql & "             M_“X•Ü.*"
	xSql = xSql & "         FROM"
	xSql = xSql & "             M_“X•Ü"
	'--- •Â“X“X•Ü‘Î
	xSql = xSql & "				INNER JOIN"
	xSql = xSql & "				(" & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngKigyoCd, apstrUserId, apintTenpoKbn, apstrKitenbi, vSelKigyo, 0)
	xSql = xSql & "				) WK_Šé‹Æ"
	xSql = xSql & "				ON"
	xSql = xSql & "					M_“X•Ü.Šé‹ÆCD = WK_Šé‹Æ.Šé‹ÆCD"
	xSql = xSql & "				AND M_“X•Ü.“X•ÜCD = WK_Šé‹Æ.“X•ÜCD"
	xSql = xSql & "     )"
	xSql = xSql & "     WK_“X•Ü"
	xSql = xSql & "     LEFT JOIN"
	xSql = xSql & "     M_Šé‹ÆC³"
	xSql = xSql & "     ON"
	xSql = xSql & "         WK_“X•Ü.Šé‹ÆCD = M_Šé‹ÆC³.Šé‹ÆCD"
	xSql = xSql & "     LEFT JOIN"
	xSql = xSql & "     M_Šé‹ÆC³"
	xSql = xSql & "     WK_FCŠé‹ÆC³"
	xSql = xSql & "     ON"
	xSql = xSql & "         WK_“X•Ü.FCµ°Å°Šé‹ÆCD = WK_FCŠé‹ÆC³.Šé‹ÆCD"
	if apintFcKbn = 0 and vSelFCOwner <> 0 then
		xSql = xSql & "     WHERE"
		xSql = xSql & "         WK_“X•Ü.FCµ°Å°Šé‹ÆCD = " & vSelFCOwner
	end if
		
	afGetKintaiChkSql = xSql
	
end function
%>