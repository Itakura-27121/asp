<!-- kensaku_ajax.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<%
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼	: kensaku_ajax.asp
'*  ‹@”\ŠT—v	: ÄŒvŽZƒ{ƒ^ƒ“AŒŸõ•”ƒƒbƒZ[ƒW‚Ì•\Ž¦§Œä
'*  ”õl		:
'*  XV—š—ð	: Rev 12.6.4 V‹Î‘ÓŠÇ—4ŽŸƒtƒF[ƒY‘Î‰ž by ’r¼
'************************************************************************
Dim xSql
Dim xCnt
Dim xArr()
Dim xRequiredWorkerKbn

Dim xTenpoIdx
Dim xFcKbn
Dim xLogonKigyoCd
Dim xLogonTenpoCd
Dim xLogonId
Dim xKiten
	
	'Requestƒpƒ‰ƒ[ƒ^Žæ“¾
	xTenpoIdx     = Request("selTenpoIndex")
	xFcKbn        = Request("fcKbn")
	xLogonKigyoCd = Request("logonKigyoCd")
	xLogonTenpoCd = Request("logonTenpoCd")
	xLogonId      = Request("logonId")
	xKiten        = Request("kiten")
	
	'SQLì¬
	xSql =        "SELECT "
	xSql = xSql & " •K—vl”‹æ•ª FROM VM_“X•Ü•Ê‹Î‘ÓÝ’è "
	xSql = xSql & "INNER JOIN M_“X•Ü ON "
	xSql = xSql & "       M_“X•Ü.Šé‹ÆCD = VM_“X•Ü•Ê‹Î‘ÓÝ’è.Šé‹ÆCD "
	xSql = xSql & "  AND  M_“X•Ü.“X•ÜCD = VM_“X•Ü•Ê‹Î‘ÓÝ’è.“X•ÜCD "
	'“X•Üi‚èž‚ÝSQL
	xSql = xSql & " INNER JOIN ("
	xSql = xSql &   cfGetSelectedTenpoSubQuery(xFcKbn, xLogonKigyoCd, xLogonTenpoCd, 9, xKiten, xLogonKigyoCd, xTenpoIdx)
	xSql = xSql & " ) WK_‘I‘ð“X•Ü "
	xSql = xSql & "ON "
	xSql = xSql & " M_“X•Ü.Šé‹ÆCD = WK_‘I‘ð“X•Ü.Šé‹ÆCD AND M_“X•Ü.“X•ÜCD = WK_‘I‘ð“X•Ü.“X•ÜCD "
	xSql = xSql & "WHERE VM_“X•Ü•Ê‹Î‘ÓÝ’è.Šé‹ÆCD = " & xLogonKigyoCd
	
	'SQLŽÀs
	Select Case cfGetSearchData(xSql,xRequiredWorkerKbn, True)
		Case SQL_NG, SQL_DATA_NONE
			'ƒf[ƒ^–¢Žæ“¾Žž‚Í‹ó•¶Žš‚ðÝ’è
			xRequiredWorkerKbn = ""
	End Select

	'--------------------------------------------------------
	' HTMLì¬
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	Select Case xRequiredWorkerKbn
		Case "0", "1", "3"
			Response.Write "”„ãŽÀÑ‹àŠz‚É‘Î‚·‚é•K—vl”“ü—Í"
		Case "2"
			Response.Write "Šm’èl”“ü—Í"
		Case Else
			Response.Write ""
	End Select
%>

<script Language="JavaScript">
<!--
	// ÄŒvŽZƒ{ƒ^ƒ“‚Ì•\Ž¦§Œä‚ðs‚¤
	if ('<%=xRequiredWorkerKbn%>' == '0' || '<%=xRequiredWorkerKbn%>' == '1' || '<%=xRequiredWorkerKbn%>' == '3'){
		$("#imgRecalc").show();
	}else{
		$("#imgRecalc").hide();
	}
-->
</script>