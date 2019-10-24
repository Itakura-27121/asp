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
'*  ファイル名　  : search.asp
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2007/11/30 Rev 7.11.30 新規作成 by 田村
'*  更新履歴　	  : 2009/07/10 Rev 9.7.10 複数店舗検索対応､閉店非表示対応､店舗ﾛｸﾞｲﾝ時ﾊﾟﾀｰﾝ表示条件変更対応 by 大庭
'*				  : Rev 12.12.13 SVRﾛｸﾞｲﾝ時の店舗検索にて検索実行ｴﾗｰのﾊﾞｸﾞ修正 by 高木
'*				  : Rev 15.6.1   PF売上実績DLの原価表示対応 by 八太
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function afReset(){
	if (frmSearch.selGyotai != null){
		frmSearch.selGyotai.selectedIndex='NOSELECT'
	}
	if (frmSearch.selTiku != null){
		frmSearch.selTiku.selectedIndex='NOSELECT'
	}
	if (frmSearch.selTenpo != null){
		frmSearch.selTenpo.selectedIndex='NOSELECT'
	}
	afInnerHTML(frmSearch.hidKikanFlg.value);
}
//-->
</script>

</head>

<%

'変数宣言
Dim agstrJiKigyoNm				'ﾛｸﾞｲﾝ企業略称
Dim aglngKigyoCd				'所属企業コード
Dim aglngTenpoCd				'所属店舗コード
Dim agstrSessionID				'セッションID
Dim agintComType				'(0:共通,1:管理者,2:業者,3:企業本部,4:店舗,5:SVR)
Dim agGyotaiTotal				'業態ﾃﾞｰﾀ総数
Dim agGyotaiTblData()			'業態ﾃﾞｰﾀ配列
Dim agTikuTotal					'地区ﾃﾞｰﾀ総数
Dim agTikuTblData()				'地区ﾃﾞｰﾀ配列
Dim agTenpoTotal				'店舗ﾃﾞｰﾀ総数
Dim agTenpoTblData()			'店舗ﾃﾞｰﾀ配列
Dim agstrPrcID                  'プロシージャID（GAF670;通常 or GAF673;SVR）
Dim agvalTblData()				'検索結果データ
Dim agvalTblCnt					'検索結果件数
Dim agintError					'エラー処理コード
Dim agstrSysDate				'システム日付
Dim xstrYear					'年度
Dim xstrMonth					'月度
Dim xstrStartDate				'月度開始日
Dim xstrEndDate					'月度終了日
Dim agintTenpoKbn				'店舗区分（0:店舗 1:本部）



	call asMain()

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'************************************************************************


	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ログイン情報から変数に格納
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	agstrPrcID	   = Session("PROCID")
	agintComType   = Session("wk_ComType")
	
	'システム日付取得
	agstrSysDate=cfSetDatetime

	'日付データ取得
	if not (afGetGatudo()) then
		exit sub
	end if

	if cint(agintComType)<>4 then
		'業態ﾃﾞｰﾀ取得
		if not (afGetGyotai()) then
			exit sub
		end if
			
		'地区ﾃﾞｰﾀ取得
		if not (afGetTiku()) then
			exit sub
		end if
			
		'店舗ﾃﾞｰﾀ取得
		if not (afGetTenpo()) then
			exit sub
		end if	
	end if

					
	'対象日付部HTML作成
	call asTaisyoKikanSet

	'HTML作成
	call asEditHTML
	
End Sub
%>

<%
	
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'*			　: Rev 12.12.13 SVRﾛｸﾞｲﾝ時の店舗検索にて検索実行ｴﾗｰのﾊﾞｸﾞ修正 by 高木
'************************************************************************	
	Dim xIdx
	
%>

<!--HTML本文開始-->
	<body onload="afInnerHTML(0);" onunload="afjWinClose()">
		<form action="search.asp" method="POST" name="frmSearch" onsubmit="return false" target="fraSearch">
			<table ALIGN="center" WIDTH="100%" BORDER="1" CELLSPACING="1" CELLPADDING="1" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<colgroup width="10%"></colgroup>
				<colgroup width="38%"></colgroup>
				<colgroup width="10%"></colgroup>
				<colgroup width="38%"></colgroup>
				<colgroup width="4%"></colgroup>
				<tr>
					<td NOWRAP height="25px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="5">
						<table width="100%" CELLSPACING="0" CELLPADDING="0">
							<tr>
								<td width="*" align="center">
									<font color="white">検索条件</font>						
								</td>
								<td width="80px" NOWRAP height="25px" align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" >
									<input type="button" align="right" value="入力リセット" style="HEIGHT: 20px; WIDTH: 80px" id="reset1" name="reset1" onclick="afReset();afjWinClose()" >
								</td>
							</tr>
						</table>
					</td>
				</tr>
<%				if cint(agintComType)<>4 then	%>
					<tr height="68px">
						<td align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="1">
							<font color="white">業態名</font>
						</td>
						<td align="center" bgcolor="<% = MASTER_TABLE_FIELD %>"  colspan="1">
							<select name="selGyotai" size="3" multiple style="width:100%;height:100%;">
								<option value="NOSELECT" selected>選択なし</option>
							<% for xIdx=0 to agGyotaiTotal-1	%>
								<option value="<%=agGyotaiTblData(0,xIdx)%>"><%=agGyotaiTblData(1,xIdx)%></option>
							<% next	%>
							</select>
						</td>
						<td align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="2"  colspan="1">
							<font color="white">店舗名</font>
<%
		if ucase(agstrPrcID)<>"GAF673" then
%>
					<br><br>
					<input type="button" align="center" value="店舗検索" style="HEIGHT: 23px; WIDTH: 80px" name="btnSearchTenpo" onclick="csOpenTenpoSubWinS_multiChk('frmSearch.selTenpo',<%=aglngKigyoCd%>,'<%=xstrStartDate%>',0,0)">
<%
		else
%>	
					<br><br>
					<input type="button" align="center" value="店舗検索" style="HEIGHT: 23px; WIDTH: 80px" name="btnSearchTenpo" onclick="csOpenTenpoSubWinS_multiChk('frmSearch.selTenpo',<%=aglngKigyoCd%>,'<%=xstrStartDate%>',0,3,'',undefined,12)">
<%
		end if
%>							
							
						</td>
						<td  align="center" bgcolor="<% = MASTER_TABLE_FIELD %>" rowspan="2" colspan="2">
							<select name="selTenpo" size="7" multiple style="width:100%;height:100%;">
								<option value="NOSELECT" selected>選択なし</option>
							<% for xIdx=0 to agTenpoTotal-1	%>
								<option value="<%=agTenpoTblData(0,xIdx)%>"><%=agTenpoTblData(1,xIdx)%></option>
							<% next	%>
							</select>
						</td>								
					</tr>
					<tr height="68px">
						<td align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"  colspan="1">
							<font color="white">地区名</font>
						</td>
						<td align="center" bgcolor="<% = MASTER_TABLE_FIELD %>"  colspan="1">
							<select name="selTiku" size="3" multiple style="width:100%;height:100%;">
								<option value="NOSELECT" selected>選択なし</option>
							<% for xIdx=0 to agTikuTotal-1	%>
								<option value="<%=agTikuTblData(0,xIdx)%>"><%=agTikuTblData(1,xIdx)%></option>
							<% next	%>
							</select>
						</td>
					</tr>
<%				end if	%>
				<tr height="25px">
					<td align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" >
						<font color="white">対象期間</font>
					</td>
					<td colspan="4" id="TaisyoKikan" bgcolor="<% = MASTER_TABLE_FIELD %>">									
					</td>
				</tr>
				<input type="hidden" name="hidKikanFlg" value="0">
			</table>
		</form>
	</body>
</html>
<%	
call csOpenTenpoSubWinS_multiChk

End Sub
%>

<%
function afGetGyotai()
'************************************************************************
'*  関数名　　: function afGetGyotai() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の業態データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'************************************************************************
Dim xStr	'SQL文
Dim xIdx

	afGetGyotai=false
	
	if agstrPrcID<>"GAF673" then
		xStr = "select 業態CD,業態名称 "
		xStr = xStr & " from M_業態 "
		xStr = xStr & " where 企業CD=" & aglngKigyoCd
		xStr = xStr & " group by  業態CD,業態名称 "
	else
		xStr = "select M_業態.業態CD, "
		xStr = xStr & " 業態名称, "
		xStr = xStr & " case when M_業態.企業CD = " &  aglngKigyoCd 
		xStr = xStr & "   then 0  "
		xStr = xStr & "   else M_業態.企業CD end as 企業CD"
		xStr = xStr & " from M_業態"
		xStr = xStr & " inner join M_店舗 "
		xStr = xStr & " on M_業態.企業CD = M_店舗.企業CD"
		xStr = xStr & " and M_業態.業態CD = M_店舗.業態CD"
		xStr = xStr & " inner join "
		xStr = xStr & "  (select 企業CD,店舗CD from M_SVR担当店舗 "
		xStr = xStr & " where ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd 
		xStr = xStr & " and ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") & "'"
		xStr = xStr & " ) as M_SVR担当店舗"
		xStr = xStr & " on M_SVR担当店舗.企業CD = M_店舗.企業CD"
		xStr = xStr & " and M_SVR担当店舗.店舗CD = M_店舗.店舗CD"
		xStr = xStr & " group by M_業態.業態CD, 業態名称,M_業態.企業CD"
		xStr = xStr & " order by 企業CD,M_業態.業態CD"
	end if
		
	select case cfMkArraySearchData(xStr,agGyotaiTotal,agGyotaiTblData,True)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetGyotai(search.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		agintError = 99
		call asErrorHTML
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 3
		call asErrorHTML
		exit function
	case SQL_SUCCESS
	end select
	
	afGetGyotai=true

end function
%>
<%
function afGetTiku()
'************************************************************************
'*  関数名　　: function afGetTiku() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の地区データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'************************************************************************
Dim xStr	'SQL文
Dim xIdx

	afGetTiku=false
	if agstrPrcID<>"GAF673" then
		xStr = "select 地区CD,地区名称 from M_地区 where 企業CD=" & aglngKigyoCd
	else
		xStr = "select M_地区.地区CD, "
		xStr = xStr & " 地区名称, "
		xStr = xStr & " case when M_地区.企業CD = " &  aglngKigyoCd 
		xStr = xStr & "   then 0  "
		xStr = xStr & "   else M_地区.企業CD end as 企業CD"
		xStr = xStr & " from M_地区"
		xStr = xStr & " inner join M_店舗 "
		xStr = xStr & " on M_地区.企業CD = M_店舗.企業CD"
		xStr = xStr & " and M_地区.地区CD = M_店舗.地区CD"
		xStr = xStr & " inner join "
		xStr = xStr & "  (select 企業CD,店舗CD from M_SVR担当店舗 "
		xStr = xStr & " where ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd 
		xStr = xStr & " and ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") & "'"
		xStr = xStr & " ) as M_SVR担当店舗"
		xStr = xStr & " on M_SVR担当店舗.企業CD = M_店舗.企業CD"
		xStr = xStr & " and M_SVR担当店舗.店舗CD = M_店舗.店舗CD"
		xStr = xStr & " group by M_地区.地区CD, 地区名称,M_地区.企業CD"
		xStr = xStr & " order by 企業CD,M_地区.地区CD"
	end if
	
	select case cfMkArraySearchData(xStr,agTikuTotal,agTikuTblData,True)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTiku(search.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		agintError = 99
		call asErrorHTML
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 4
		call asErrorHTML
		exit function
	case SQL_SUCCESS
	end select
	
	afGetTiku=true

end function
%>
<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'*			　: Rev 12.12.13 SVRﾛｸﾞｲﾝ時の店舗検索にて検索実行ｴﾗｰのﾊﾞｸﾞ修正 by 高木
'************************************************************************
Dim xStr	'SQL文
Dim xIdx

	afGetTenpo = false


	'店舗マスタからデータ取得	
	if agstrPrcID<>"GAF673" then
			xStr = "select M_店舗.店舗CD,店舗名称 from M_店舗 "
			xStr = xStr & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
			xStr = xStr & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD "
			xStr = xStr & " where M_店舗.企業CD=" & aglngKigyoCd
			xStr = xStr & " and 店舗区分=0 "
			xStr = xStr & " and (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "			
			xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
			xStr = xStr & " ELSE '9999/99/99' END)>='" & xstrStartDate & "' "			
	else	           'SVR
			xStr = ""
			'-- SVRﾛｸﾞｲﾝ時は企業CD+店舗CDを取得する
			xStr = xStr & "SELECT Right('0000000' + Convert(Varchar, M_店舗.企業CD), 8)"
			xStr = xStr & "       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) AS 店舗CD"
			xStr = xStr & ", CASE WHEN M_店舗.企業CD = M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD " 
			xStr = xStr & "   THEN M_店舗.店舗名称 "
			xStr = xStr & "   ELSE M_店舗.店舗名称 + '(' +M_企業.企業略称+')' end "
			xStr = xStr & ", CASE WHEN M_店舗.企業CD = M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD "
			xStr = xStr & "   THEN 0 "
			xStr = xStr & "   ELSE M_店舗.企業CD END  AS ORD企業CD " 
			xStr = xStr & ", M_企業.企業略称 " 
			xStr = xStr & " FROM M_店舗 "
			xStr = xStr & " INNER JOIN M_SVR担当店舗 "
			xStr = xStr & "   ON  M_店舗.企業CD = M_SVR担当店舗.企業CD AND "
			xStr = xStr & "       M_店舗.店舗CD = M_SVR担当店舗.店舗CD "
			xStr = xStr & " INNER JOIN M_企業 "
			xStr = xStr & "   ON  M_企業.企業CD = M_SVR担当店舗.企業CD "
			
			xStr = xStr & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
			xStr = xStr & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD "
			xStr = xStr & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "			
			xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
			xStr = xStr & " ELSE '9999/99/99' END)>='" & xstrStartDate & "' "	

			xStr = xStr & " AND M_店舗.店舗区分 = 0  "
			xStr = xStr & " AND M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd & "  "
			xStr = xStr & " AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") &"' "			
			xStr = xStr & " ORDER BY ORD企業CD, M_店舗.店舗CD "
	end if

	
	select case cfMkArraySearchData(xStr,agTenpoTotal,agTenpoTblData,True)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		agintError = 99
		call asErrorHTML
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 5
		call asErrorHTML
		exit function
	case SQL_SUCCESS
	end select
	
	afGetTenpo = true
	
End function
%>
<%
function afGetGatudo()
'************************************************************************
'*  関数名　　: function afGetGatudo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の月度取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'************************************************************************
Dim xIdx
Dim xStr 
Dim xstrTemp()
Dim xintTemp
Dim xstrTempDay
	
	afGetGatudo = false
	
	'決算日・月度ﾌﾗｸﾞ取得
	xStr = "SELECT 決算日,月度ﾌﾗｸﾞ,決算月 ,年度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(xStr,xintTemp,xstrTemp,true)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetGatudo(search.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		agintError = 99
		call asErrorHTML
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 2
		call asErrorHTML
		exit function
	end select
	
	call csGetGetudo(agstrSysDate,xstrTemp(0,0),xstrTemp(1,0),xstrMonth)					'対象月度取得
	call csGetGetudoDate(xstrMonth,xstrTemp(0,0),xstrTemp(1,0),xstrStartDate,xstrEndDate)	'対象日取得

	afGetGatudo = true
	

end function
%>
<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub

Sub asTaisyoKikanSet()
'************************************************************************
'*  関数名    : Sub asTaisyoKikanSet() 
'*  版数      : 001
'*  機能概要  : 日付HTML作成
'*  引数      : 無し
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--
function afInnerHTML(apFlg){
var apstrHTML;
var apstrHTML_S;
var apstrHTML_E;
var apOnclick;


//対象期間開始日付
	//月度	
	if (apFlg==1){
		apstrHTML_S = "<select name='selYear_S' size='1' " + apOnclick + ">";
<%		for apintIdx = cint(Datepart("yyyy",xstrMonth)) - 3 to cint(Datepart("yyyy",xstrMonth))
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_S = apstrHTML_S + "</select> 年 ";
		apstrHTML_S = apstrHTML_S + "<select name='selMonth_S' size='1' " + apOnclick + ">";
<%		for apintIdx = 1 to 12
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_S = apstrHTML_S + "</select> 月度 ";
	}
	//日
	if (apFlg==0){
		apstrHTML_S = "<select name='selYear_S' size='1' " + apOnclick + ">";
<%		for apintIdx = cint(Datepart("yyyy",agstrSysDate)) - 3 to cint(Datepart("yyyy",agstrSysDate))
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_S = apstrHTML_S + "</select> 年 ";
		apstrHTML_S = apstrHTML_S + "<select name='selMonth_S' size='1' " + apOnclick + ">";
<%		for apintIdx = 1 to 12
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_S = apstrHTML_S + "</select> 月 ";
		apstrHTML_S = apstrHTML_S + "<select name='selDay_S' size='1'>";
<%		for apintIdx = 1 to 31
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_S = apstrHTML_S + "</select> 日 &nbsp;";
	}
	
//対象期間終了日付(システム日付)	
	apstrHTML_E = "<select name='selYear_E' size='1' " + apOnclick + ">";
	if (apFlg==1){
<%		for apintIdx = cint(Datepart("yyyy",xstrMonth)) - 3 to cint(Datepart("yyyy",xstrMonth))
%>			apstrHTML_E = apstrHTML_E + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_E = apstrHTML_E + "</select> 年 ";
		apstrHTML_E = apstrHTML_E + "<select name='selMonth_E' size='1' " + apOnclick + ">";
<%		for apintIdx = 1 to 12
%>			apstrHTML_E = apstrHTML_E + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_E = apstrHTML_E + "</select> 月度 ";
	}
	if (apFlg==0){
<%		for apintIdx = cint(Datepart("yyyy",agstrSysDate)) - 3 to cint(Datepart("yyyy",agstrSysDate))
%>			apstrHTML_E = apstrHTML_E + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_E = apstrHTML_E + "</select> 年 ";
		apstrHTML_E = apstrHTML_E + "<select name='selMonth_E' size='1' " + apOnclick + ">";
<%		for apintIdx = 1 to 12
%>			apstrHTML_E = apstrHTML_E + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next
%>			apstrHTML_E = apstrHTML_E + "</select> 月 ";
			apstrHTML_E = apstrHTML_E + "<select name='selDay_E' size='1'>";
<%			for apintIdx = 1 to 31
%>				apstrHTML_E = apstrHTML_E + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%			next
%>			apstrHTML_E = apstrHTML_E + "</select> 日 &nbsp;";
	}
	
		
	apstrHTML = apstrHTML_S + "   ～ " + apstrHTML_E;
	TaisyoKikan.innerHTML=apstrHTML;

//デフォルト値セット
	//対象期間開始日付
	if (apFlg==1){
		frmSearch.selYear_S.value=<% = Datepart("yyyy",xstrMonth)%>;
		frmSearch.selMonth_S.selectedIndex=<% = Datepart("m",xstrMonth)%>-1;
	}
	if (apFlg==0){
		frmSearch.selYear_S.value=<% = Datepart("yyyy",xstrStartDate)%>;
		frmSearch.selMonth_S.selectedIndex=<% = Datepart("m",xstrStartDate)%>-1;
		frmSearch.selDay_S.selectedIndex=<% = Datepart("d",xstrStartDate)%>-1;
	}
	//対象期間終了日付(システム日付)

	if (apFlg==1){
		frmSearch.selYear_E.value=<% = Datepart("yyyy",xstrMonth)%>;
		frmSearch.selMonth_E.selectedIndex=<% = Datepart("m",xstrMonth)%>-1;
	}
	if (apFlg==0){
		frmSearch.selYear_E.value=<% = Datepart("yyyy",agstrSysDate)%>;
		frmSearch.selMonth_E.selectedIndex=<% = Datepart("m",agstrSysDate)%>-1;
		frmSearch.selDay_E.selectedIndex=<% = Datepart("d",agstrSysDate)%>-1;
	}
}

//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}	

//-->
</script>
<%
end sub
%>
