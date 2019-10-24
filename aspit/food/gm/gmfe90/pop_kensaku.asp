<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名      : pop_kensaku.asp
'*  版数            : 001
'*  機能概要        : 検索画面を表示
'*  備考            :
'*  更新履歴	　: 2009/06/25 Rev 9.6.25 新規作成(PF2次フェーズ対応) by 土井
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<%

'変数宣言
Dim aglngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aglngSikibetuCd				'ﾁﾗｼ識別番号
Dim agintSetteiTaisyo			'設定対象区分
Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ
Dim agstrSysDate				'ｼｽﾃﾑ日付
Dim agstrSessionID				'セッションID

Dim agintIndex					'ｶｳﾝﾀ
Dim agintMeisaiCnt	
Dim agintTenpoKbn				'店舗区分

Dim agstrTenpoTbl()				'店舗保存配列
Dim agintTenpoCnt				'店舗保存配列・件数
Dim agstrAllTenpoCd				'全店舗ｺｰﾄﾞ格納文字列

Dim agstrGyotaiTbl()			'業態保存配列
Dim agintGyotaiCnt				'業態保存配列・件数
Dim agstrAllGyotaiCd			'全業態ｺｰﾄﾞ格納文字列

Dim apstrBaseDate               '閉店非表示基点日

%>
<script Language="JavaScript">
<!--
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
	

//-->
</script>
</head>

<%
	call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名      : Sub asMain() 
'*  版数        : 001
'*  機能概要    : ﾒｲﾝ処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/06/25 Ver 9.5.25 新規作成 By 土井
'************************************************************************

	aglngKigyoCd   = Session("wk_ComCD")
	aglngSikibetuCd = Request("hidSikibetuCd")
	agintSetteiTaisyo = Request("hidSetteiTaisyo")
	agstrSessionID = session.SessionID
	
	'システム日付取得
	agstrSysDate=cfSetDatetime

	'ＤＢ接続
	if cfConnectDatabase = false then exit sub	
	
	'検索条件の店舗ﾃﾞｰﾀ取得
	if (afGetTenpo=false) then
		call asErrorHTML
		exit sub
	end if
	
	'業態名を取得	
	if (afGetGyotai=false) then
		call asErrorHTML
		exit sub
	end if
	
	'HTML作成
	call asEditHtml
	
	'innerHTML作成
	call asEditInnerHtml
	
	'ＤＢ切断
	call cfCloseDatabase	

End Sub
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名      : function afGetTenpo() 
'*  版数        : 001
'*  機能概要    : 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/06/25 Ver 9.6.25 新規作成 By 土井
'************************************************************************
Dim xSql     		'SQL文
Dim xIdx    		'ﾙｰﾌﾟｶｳﾝﾀ
Dim xTempDay
Dim xTempData()
Dim xTemp
Dim xTempGatsudo

	afGetTenpo = false

	'本日月度の最終日取得(決算日より求める)
	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
	select case cfMkArraySearchData(xSql,xTemp,xTempData,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetTenpo(pop_kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfe90")
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
		apstrBaseDate = format(Now(),"yyyy/mm/dd")
	case SQL_SUCCESS
		call csGetGetudo(format(Now(),"yyyy/mm/dd"),xTempData(0,0),xTempData(1,0),xTempGatsudo)	'月度取得
		call csGetGetudoDate(xTempGatsudo,xTempData(0,0),xTempData(1,0),apstrBaseDate,xTempDay)
	end select

	'店舗データ取得(閉店店舗対応)
	xSql = "SELECT M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗"
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
    xSql = xSql & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrBaseDate & "'"
	xSql = xSql & " AND M_店舗.企業CD = " & aglngKigyoCd & " AND M_店舗.店舗区分 = 0"
	xSql = xSql & " ORDER BY M_店舗.店舗CD"
	select case cfMkArraySearchData(xSql,agintTenpoCnt,agstrTenpoTbl,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetTenpo(pop_kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfe90")
		agintError = SQL_NG
		exit function
	case SQL_DATA_DEL,SQL_DATA_NONE
		agintError = 2
		exit function
	case SQL_SUCCESS
	end select

	'選択無し対応のため、全店舗分の店舗ｺｰﾄﾞも変数にもっておく
	for xIdx = 0 to agintTenpoCnt-1
		if xIdx = 0 then
			agstrAllTenpoCd = agstrTenpoTbl(0,xIdx)
		else
			agstrAllTenpoCd =  agstrAllTenpoCd &", "& agstrTenpoTbl(0,xIdx)
		end if		
	next

	afGetTenpo = true

End function
%>

<%
function afGetGyotai()
'************************************************************************
'*  関数名      : function afGetGyotai() 
'*  版数        : 001
'*  機能概要    : 検索条件の業態を取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/06/25 Ver 9.6.25 新規作成 By 土井
'************************************************************************
Dim xSql
Dim xResult
Dim xIdx

	afGetGyotai = false
	
	xSql = "select 業態CD, 業態名称 "
	xSql = xSql & " from M_業態 where 企業CD = " & aglngKigyoCd 
	xSql = xSql & " order by 業態CD"
	xResult = cfMkArraySearchData(xSql,agintGyotaiCnt,agstrGyotaiTbl,false)
		
	select case xResult
	case SQL_NG
	'エラー
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetGyotai(pop_kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfe90")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 5
		exit function
	end select
	
	'全業態コード格納（カンマ編集値）
	for xIdx = 0 to agintGyotaiCnt-1
		if xIdx = 0 then
			agstrAllGyotaiCd = agstrGyotaiTbl(0,xIdx)
		else
			agstrAllGyotaiCd =  agstrAllGyotaiCd &", "& agstrGyotaiTbl(0,xIdx)
		end if		
	next
	
	afGetGyotai = true
	
end function
%>

<%
Sub asEditHtml()
'************************************************************************
'*  関数名      : Sub asEditHtml() 
'*  版数        : 001
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/06/25 Ver 9.6.25 新規作成 By 土井
'************************************************************************
Dim xIdx
Dim xDisableG
Dim xDisableT
Dim xDisableA
Dim xCheckG
Dim xCheckT
Dim xCheckA

	'設定対象区分の設定
	select case agintSetteiTaisyo
	case 0	'業態
		xIdx = 0
		xDisableG = ""
		xDisableT = ""
		xDisableA = "disabled"
		xCheckG = "checked"
		xCheckT = ""
		xCheckA = ""
	case 1	'店舗
		xIdx = 1
		xDisableG = "disabled"
		xDisableT = ""
		xDisableA = "disabled"
		xCheckG = ""
		xCheckT = "checked"
		xCheckA = ""
	case 2	'全店
		xIdx = 0
		xDisableG = ""
		xDisableT = ""
		xDisableA = ""
		xCheckG = "checked"
		xCheckT = ""
		xCheckA = ""		
	end select

%>
<!--HTML本文開始-->
<body onload="afjList(<%=xIdx%>);" onunload="afjWinClose();">
<form action="pop_meisai.asp?hidSetteiTaisyoSyoki=<%=Request("hidSetteiTaisyo")%>" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisaiPop">
<br>
<table align="center" width="600px" height=100%><tr align="center"><td align="center" VALIGN="top">
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH=100% BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
			bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<!--設定対象-->
	<tr>
		<td WIDTH="100px" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">設定対象</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="radio" name="rdoSetteiTaisyo" value="0" onclick="afjList(0);hidSetteiTaisyo.value=this.value" <%=xDisableG%> <%=xCheckG%>>業態&nbsp;
			<input type="radio" name="rdoSetteiTaisyo" value="1" onclick="afjList(1);hidSetteiTaisyo.value=this.value" <%=xDisableT%> <%=xCheckT%>>店舗&nbsp;
			<input type="radio" name="rdoSetteiTaisyo" value="2" onclick="afjList(2);hidSetteiTaisyo.value=this.value" <%=xDisableA%> <%=xCheckA%>>全店&nbsp;
			<input type="hidden" name="hidSetteiTaisyo" value="<%=xIdx%>">
		</td>
	</tr>
	</table>
	<!--innerHTML表示-->
	<div id="divSentaku"></div>
		<input type="hidden" name="hidSessionId" value="<% = agstrSessionID %>">
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidSikibetuCd" value="<% = aglngSikibetuCd %>">
		<input type="hidden" name="hidAllTenpoCd" value="<% = agstrAllTenpoCd %>">
		<input type="hidden" name="hidAllGyotaiCd" value="<% = agstrAllGyotaiCd %>">	
		<input type="hidden" name="hidPhase" value="0">	
		<input type="hidden" name="hidSetteiTaisyoSyoki" value="<%=xIdx%>">
		<input type="hidden" name="hidGyotaiCDMoto" value="<%=Request("hidGyotaiCD")%>">
		<input type="hidden" name="hidTenpoCDMoto" value="<%=Request("hidTenpoCD")%>">
	</td>
	</tr>
</table>		
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asEditInnerHtml()
'************************************************************************
'*  関数名      : Sub asEditInnerHtml() 
'*  版数        : 001
'*  機能概要    : innerHTML作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/06/25 Ver 9.6.25 新規作成 By 土井
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--
function afjList(xFlg){
	var xHTML;

	switch(xFlg){
//業態選択時
	case 0:
		xHTML = "<table ALIGN='center' WIDTH='100%' BORDER='1' CELLSPACING='1' CELLPADDING='2' bordercolor='<% = MASTER_TABLE_BORDERCOLOR %>' bordercolordark='<% = MASTER_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = MASTER_TABLE_BORDERCOLORLIGHT %>'>"
		xHTML = xHTML + "<tr>"
		xHTML = xHTML + "<td WIDTH='100px' bgcolor='<% = MASTER_TABLE_TITLE %>'rowspan='2'>"
		xHTML = xHTML + "<font color='white'>複写先業態名</font>"
		xHTML = xHTML + "</td>"
		xHTML = xHTML + "<td  bgcolor='<% = MASTER_TABLE_FIELD %>'>"
		xHTML = xHTML + "<select name='selMeisaiList' style='WIDTH: 100%' multiple size='5'>"
	<% for apintIdx=0 to agintGyotaiCnt-1 %>
		xHTML = xHTML + "<option value='<% = agstrGyotaiTbl(0,apintIdx)%>'><% = agstrGyotaiTbl(1,apintIdx) %></option>"
	<% next %>
		xHTML = xHTML + "</select>"
		xHTML = xHTML + "</td>"
		xHTML = xHTML + "</tr>"
		xHTML = xHTML + "</table>"
		xHTML = xHTML + "<input type='hidden' name='btnTenpoSubWin'>"
			
		divSentaku.innerHTML=xHTML;
		
		frmKensaku.hidSetteiTaisyo.value=xFlg;
		
		//店舗ｻﾌﾞｳｨﾝﾄﾞｳCLOSE
		afjWinClose()
		return true;
		
//店舗選択時
	case 1:
		xHTML = "<table ALIGN='center' WIDTH='100%' BORDER='1' CELLSPACING='1' CELLPADDING='2' bordercolor='<% = MASTER_TABLE_BORDERCOLOR %>' bordercolordark='<% = MASTER_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = MASTER_TABLE_BORDERCOLORLIGHT %>'>"
		xHTML = xHTML + "<tr>"
		xHTML = xHTML + "<td WIDTH='100px' bgcolor='<% = MASTER_TABLE_TITLE %>'>"
		xHTML = xHTML + "<font color='white'>複写先店舗名</font>"
		xHTML = xHTML + "</td>"
		xHTML = xHTML + "<td  bgcolor='<% = MASTER_TABLE_FIELD %>'>"
		xHTML = xHTML + "<select name='selMeisaiList' style='WIDTH: 100%' multiple size='5'>"
	<% for apintIdx=0 to agintTenpoCnt-1 %>
		xHTML = xHTML + "<option value='<% = agstrTenpoTbl(0,apintIdx)%>'><% = agstrTenpoTbl(1,apintIdx) %></option>"
	<% next %>
		xHTML = xHTML + "</select>"
		xHTML = xHTML + "</td>"
		xHTML = xHTML + "<td WIDTH='70px'  bgcolor='<% = SELL_TABLE_FIELD %>'>"
		xHTML = xHTML + "<input type='button' value='店舗検索' style='width:100%' name='btnTenpoSubWin' "
		xHTML = xHTML + "  onclick=csOpenTenpoSubWinS_multiChk('frmKensaku.selMeisaiList',<%=aglngKigyoCd%>,'<%=apstrBaseDate%>',0,0)>"
		xHTML = xHTML + "</td>"		
		xHTML = xHTML + "</tr>"
		xHTML = xHTML + "</table>"
			
		divSentaku.innerHTML=xHTML;
		
		frmKensaku.hidSetteiTaisyo.value=xFlg;
		return true;
	
//全店選択時
	case 2:
		//セレクトボックスを選択不可に
		//frmKensaku.selMeisaiList.value ="NOSELECT";
		frmKensaku.selMeisaiList.disabled = true;
		frmKensaku.btnTenpoSubWin.disabled = true;
		frmKensaku.hidSetteiTaisyo.value= xFlg;

		//店舗ｻﾌﾞｳｨﾝﾄﾞｳCLOSE
		afjWinClose();
		
		return true;
	}
}
	
//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}	
-->
</script>
<%
	'複数店舗選択用ｻﾌﾞｳｨﾝﾄﾞｳOPEN関数書き出し
	call csOpenTenpoSubWinS_multiChk()

end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名      : Sub asErrorHTML() 
'*  版数        : 001
'*  機能概要    : ｴﾗｰHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/06/25 Ver 9.6.25 新規作成 By 土井
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "pop_error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>