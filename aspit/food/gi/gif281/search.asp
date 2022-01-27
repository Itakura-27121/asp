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
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'*  更新履歴	  : 2009/06/15 Rev 9.6.15 PF2次フェーズ by 片平
'*                : Rev 22.1.25 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）・No1 by 川上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();


<% call csFuncToHankaku%>
<% call csFuncChkLength%>

function ajHankaku(xVal){
	//全角から半角へ変更
	switch (xVal){
		case(0):	//郵便番号(前)
			<% csToHankaku "frmSearch.txtYubinHead" %>
			if (frmSearch.txtYubinHead.value!=''){
				if (frmSearch.txtYubinHead.value.length!=3){	
					alert("正しい郵便番号を入力してください")
					frmSearch.txtYubinHead.focus();
					frmSearch.txtYubinHead.value = "";
					return false;
				}
			}
			for (i=0; i<frmSearch.txtYubinHead.value.length; i++)
			{
				if ("0123456789".indexOf(frmSearch.txtYubinHead.value.charAt(i),0) < 0){
					alert("正しい数値を入力してください");
					frmSearch.txtYubinHead.focus();
					frmSearch.txtYubinHead.value = "";
					return false;
				}
			}
			break;
		case(1):	//郵便番号(後)
			<% csToHankaku "frmSearch.txtYubinTail" %>
			if (frmSearch.txtYubinTail.value!=''){
				if (frmSearch.txtYubinTail.value!=''){
					if (frmSearch.txtYubinTail.value.length!=4){
						alert("正しい郵便番号を入力してください")
						frmSearch.txtYubinTail.focus();
						frmSearch.txtYubinTail.value = "";
						return false;
					}
				}
			}
			for (i=0; i<frmSearch.txtYubinTail.value.length; i++)
			{
				if ("0123456789".indexOf(frmSearch.txtYubinTail.value.charAt(i),0) < 0){
					alert("正しい数値を入力してください");
					frmSearch.txtYubinTail.focus();
					frmSearch.txtYubinTail.value = "";
					return false;
				}
			}

			break;
		case(2):	//市区町村
			if (csFuncChkLength(frmSearch.txtSikutyouson,255)==false){return false;}	
			break;
		case(3):	//町域
			if (csFuncChkLength(frmSearch.txtTyouiki,255)==false){return false;}	
			break;
	}
}
		
//マイナス値チェック
function ChkMinus(xTxt){
	if (eval(xTxt.value) < 0){
		alert("マイナス値は入力できません");xTxt.focus();
		return false;}
	return true;
}
//企業セレクトボックス onchange
function afChangSelKigyo(){
	csChgSecondListValue(frmSearch.selTiku,frmSearch.selKigyo.selectedIndex,null,true,true,valTiku,txtTiku,cntTiku)
	csChgSecondListValue(frmSearch.selGyotai,frmSearch.selKigyo.selectedIndex,null,true,true,valGyotai,txtGyotai,cntGyotai)
	csChgSecondListValue(frmSearch.selTenpo,frmSearch.selKigyo.selectedIndex,null,true,true,valTenpo,txtTenpo,cntTenpo)
	csChgSecondListValue(frmSearch.selKenmei,frmSearch.selKigyo.selectedIndex,null,true,true,valKenmei,txtKenmei,cntKenmei)
}
//リセット
function ajReset(){
	frmSearch.reset();
	ajSetHTML(frmSearch.hidKikanFlg.value);
}

//2009/06/15:ADD-start by katahira	
var subWin
//ｻﾌﾞｳｨﾝﾄﾞｳのｸﾛｰｽﾞ
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}

function ajDisable()
{
	if(frmSearch.selKigyo.value=="NOSELECT"){
		frmSearch.btnSearchTenpo.disabled=true;
	}else{
		frmSearch.btnSearchTenpo.disabled=false;
	}	
}
//2009/06/15:ADD-end by katahira


-->
</script>

</head>

<%
Dim aplngKigyoCd				'ﾛｸﾞｲﾝ企業CD
Dim apintTenpoCD				'ﾛｸﾞｲﾝ店舗CD
Dim apstrPrcID					'ﾌﾟﾛｸﾞﾗﾑID
Dim apintComType				'(0:共通,1:管理者,2:業者,3:企業本部,4:店舗,5:SVR)
Dim apstrSysDate				'システム日付

Dim apKigyoTotal				'企業ﾃﾞｰﾀ総数
Dim apKigyoTblData()			'企業ﾃﾞｰﾀ配列
Dim apKigyoResult				'企業ﾃﾞｰﾀ取得結果
Dim apGyotaiTotal				'業態ﾃﾞｰﾀ総数
Dim apGyotaiTblData()			'業態ﾃﾞｰﾀ配列
Dim apGyotaiResult				'業態ﾃﾞｰﾀ取得結果
Dim apTikuTotal					'地区ﾃﾞｰﾀ総数
Dim apTikuTblData()				'地区ﾃﾞｰﾀ配列
Dim apTikuResult				'地区ﾃﾞｰﾀ取得結果
Dim apTenpoTotal				'店舗ﾃﾞｰﾀ総数
Dim apTenpoTblData()			'店舗ﾃﾞｰﾀ配列
Dim apTenpoResult				'店舗ﾃﾞｰﾀ取得結果
Dim apKenmeiTotal				'都道府県総件数
Dim apKenmeiData()				'都道府県ﾃﾞｰﾀ配列
Dim apKenmeiResult				'都道府県ﾃﾞｰﾀ取得結果
Dim apstrMonth					'月度開始月
Dim apstrStartDate				'月度開始日付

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
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'*  更新履歴  : 2009/06/15 Rev 9.6.15 PF2次フェーズ by 片平
'************************************************************************

	'ログイン情報から変数に格納
	aplngKigyoCd   = Session("wk_ComCD")
	apintTenpoCD   = Session("wk_BrcCD")
	apstrPrcID	   = Session("PROCID")
	apintComType   = Session("wk_ComType")

	'システム日付取得
	apstrSysDate=cfSetDatetime


	'データベース接続
	if not(cfConnectDatabase) then
		exit sub
	end if

	'企業ﾃﾞｰﾀ取得
	if not (afGetKigyo()) then
		exit sub
	end if
	
	'業態ﾃﾞｰﾀ取得
	if not (afGetData(0,"業態",apGyotaiTotal,apGyotaiTblData,apGyotaiResult)) then
		exit sub
	end if
			
	'地区ﾃﾞｰﾀ取得
	if not (afGetData(1,"地区",apTikuTotal,apTikuTblData,apTikuResult)) then
		exit sub
	end if
		
	'店舗ﾃﾞｰﾀ取得
	if not (afGetData(2,"店舗",apTenpoTotal,apTenpoTblData,apTenpoResult)) then
		exit sub
	end if
	
	'都道府県ﾃﾞｰﾀ取得
	if not (afGetKenmei()) then
		exit sub
	end if

	'日付データ取得
	if not (afGetGatudo()) then
		exit sub
	end if
					
	'対象日付部HTML作成
	call asTaisyoKikanSet

'2009/06/15:ADD-start by katahira	
	call csOpenTenpoSubWinS_multiChk()
'2009/06/15:ADD-end by katahira

	call asEditHTML

end sub


%>

<%
function afGetKigyo()
'************************************************************************
'*  関数名　　	: afGetKigyo() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: FCｵｰﾅｰ企業を検索
'*  更新履歴　  : 2007/12/11 Rev 7.12.11 新規作成 by 田村
'************************************************************************
Dim xStr 
Dim xIdx
	
	afGetKigyo = false	'戻値初期化
	
	'SQL文作成
	xStr = ""
'	xStr = xStr & "SELECT M_企業.企業CD"
'	xStr = xStr & "     , '(自企業)'"
'	xStr = xStr & "     , 0"
'	xStr = xStr & "     , M_企業.企業略称"
'	xStr = xStr & "  FROM M_企業" 
'	xStr = xStr & " WHERE M_企業.企業CD = " & aplngKigyoCd
'	xStr = xStr & " UNION "
	xStr = xStr & "SELECT M_企業.企業CD"
	xStr = xStr & "     , M_企業.企業略称"
	xStr = xStr & "     , M_企業.企業CD"
	xStr = xStr & "     , M_企業.企業略称"
	xStr = xStr & "  FROM M_企業"
	xStr = xStr & " INNER JOIN"
	xStr = xStr & "       (SELECT M_店舗.企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & aplngKigyoCd & ") FC_店舗"
	xStr = xStr & "    ON M_企業.企業CD = FC_店舗.企業CD "
	xStr = xStr & " GROUP BY M_企業.企業CD,M_企業.企業略称 "
	xStr = xStr & " ORDER BY 3" 

	'検索データの取得
	Select Case cfMkArraySearchData(xStr,apKigyoTotal,apKigyoTblData,false)
		case SQL_NG
			'Dbエラー時処理
			call csOutputLogTxt(err.number, "afGetKigyo(search.asp):" & err.Description & "【SQL】" & xStr, "Error","gif281")
			call asErrorHTML(99)
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			call asErrorHTML(2)
			exit function
	end select
	
	afGetKigyo = true	'戻値セット

end function
%>
<%
function afGetData(apintKoumokuId,apstrKoumokuNm,apGetTotal,apGetTblData,apResult)
'************************************************************************
'*  関数名　　: function afGetData() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の業態・地区・店舗データ取得
'*  引数　　　: apintKoumokuId   ﾃｰﾌﾞﾙ項目ID (0:業態 , 1:地区 , 2:店舗)
'*				apstrKoumokuNm   ﾃｰﾌﾞﾙ項目名称 (業態 or 地区 or 店舗)
'*  戻り値　　: apGetTotal		 ﾃﾞｰﾀ項目総数
'*				apGetTblData	 ﾃﾞｰﾀ配列
'*				apResult		 結果ﾌﾗｸﾞ
'*  備考　　　: 
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'*  更新履歴  : 2009/06/15 Rev 9.6.15 PF2次フェーズ by 片平
'************************************************************************
Dim xStr	'SQL文
Dim xIdx

	afGetData=false

'	xStr = "select M_" & apstrKoumokuNm & "." & apstrKoumokuNm & "CD "
'	xStr = xStr & "," & apstrKoumokuNm & "名称 "
'	xStr = xStr & ",0 "
'	xStr = xStr & " from M_" & apstrKoumokuNm
''2009/06/15:UPD-start by katahira
''	xStr = xStr & " where 企業CD=" & aplngKigyoCd
''	if apintKoumokuId=2 then
''	xStr = xStr & " and 店舗区分=0 "
''	end if
'
'	if apintKoumokuId=2 then
'		xStr = xStr & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
'		xStr = xStr & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD "
'		xStr = xStr & " where "
'		xStr = xStr & " (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "			
'		xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
'		xStr = xStr & " ELSE '9999/99/99' END)>='" & format(now(),"yyyy/mm/dd") & "' "			
'		xStr = xStr & " AND M_店舗.企業CD=" & aplngKigyoCd
'		xStr = xStr & " and 店舗区分=0 "
'	else
'		xStr = xStr & " where 企業CD=" & aplngKigyoCd	
'	end if
''2009/06/15:UPD-end by katahira		
'
'	xStr = xStr & " union "
	xStr = xStr & " select distinct M_" & apstrKoumokuNm & "." & apstrKoumokuNm & "CD "
	xStr = xStr & " ,M_" & apstrKoumokuNm & "." & apstrKoumokuNm & "名称 "
	xStr = xStr & " ,M_" & apstrKoumokuNm & ".企業CD "
	xStr = xStr & " from M_" & apstrKoumokuNm
	if apintKoumokuId<>2 then
		xStr = xStr & " left join M_店舗 "
		xStr = xStr & " on M_" & apstrKoumokuNm & ".企業CD=M_店舗.企業CD "
		xStr = xStr & " and M_" & apstrKoumokuNm & "." & apstrKoumokuNm & "CD=M_店舗." & apstrKoumokuNm & "CD "
		xStr = xStr & " where FCｵｰﾅｰ企業CD=" & aplngKigyoCd 
	else
'2009/06/15:UPD-start by katahira
'		xStr = xStr & " where FCｵｰﾅｰ企業CD=" & aplngKigyoCd 
'		xStr = xStr & " and 店舗区分=0 "

		xStr = xStr & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
		xStr = xStr & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD "
		xStr = xStr & " where "
		xStr = xStr & " (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "			
		xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xStr = xStr & " ELSE '9999/99/99' END)>='" & format(now(),"yyyy/mm/dd") & "' "			
		xStr = xStr & " AND M_店舗.FCｵｰﾅｰ企業CD=" & aplngKigyoCd
		xStr = xStr & " and 店舗区分=0 "

'2009/06/15:UPD-end by katahira	

	end if	
	xStr = xStr & " order by 3 "

	select case cfMkArraySearchData(xStr,apGetTotal,apGetTblData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetData(search.asp):" & err.Description & "【SQL】" & xStr, "Error","gif281")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(3)
		exit function
	case SQL_SUCCESS
	end select

	afGetData=true

end function
%>
<%
function afGetKenmei()
'************************************************************************
'*  関数名　　: function afGetKenmei() 
'*  版数　　　: 001
'*  機能概要　: 都道府県データ取得
'*  引数　　　: 無し
'*　戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'************************************************************************
Dim xstr

	afGetKenmei = false

	
	xstr = "select left(着店CD,2)as 県CD,県名,0 "
	xstr = xstr & "  from (select 着店CD,"
	xstr = xstr & "  case when right(left(上位住所,4),1)='県' then left(上位住所,4) else left(上位住所,3) end as 県名, "
	xstr = xstr & "  新郵便番号 "
	xstr = xstr & "  from M_住所) as WM_住所 "
	xstr = xstr & "  left join M_店舗住所 "
	xstr = xstr & "  on WM_住所.新郵便番号=M_店舗住所.郵便番号 "
	xstr = xstr & "  where 企業CD=" & aplngKigyoCd
	xstr = xstr & "	group by 企業CD,left(着店CD,2),県名 "
	xstr = xstr & " union "
	xstr = xstr & " select left(着店CD,2)as 県CD,県名,M_店舗住所.企業CD "
	xstr = xstr & " from (select 着店CD,"
	xstr = xstr & " case when right(left(上位住所,4),1)='県' then left(上位住所,4) else left(上位住所,3) end as 県名, "
	xstr = xstr & " 新郵便番号 "
	xstr = xstr & " from M_住所) as WM_住所 "
	xstr = xstr & " left join M_店舗住所 "
	xstr = xstr & " on WM_住所.新郵便番号=M_店舗住所.郵便番号 "
	xstr = xstr & " left join M_店舗 "
	xstr = xstr & " on M_店舗.企業CD=M_店舗住所.企業CD "
	xstr = xstr & " and M_店舗.店舗CD=M_店舗住所.店舗CD	"
	xstr = xstr & " where FCｵｰﾅｰ企業CD=" & aplngKigyoCd
	xstr = xstr & " order by 3,1"

	apKenmeiResult=cfMkArraySearchData(xstr,apKenmeiTotal,apKenmeiData,false)
	select case  apKenmeiResult
		case SQL_DATA_NONE
			call asErrorHTML(7)
			exit function
		case SQL_NG
			'エラーログ
			call asErrorHTML(99)
			call csOutputLogTxt(err.number, "afGetKenmei(meisai.asp):" & err.Description & "【SQL】" & xstr, "Error","gif281")
			exit function
	end select

	
	afGetKenmei = true
	
end function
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
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'************************************************************************
Dim xStr 
Dim xstrTemp()
Dim xintTemp
Dim xstrEndDate
	
	afGetGatudo = false
	
	'決算日・月度ﾌﾗｸﾞ取得
	xStr = "SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & aplngKigyoCd
	select case cfMkArraySearchData(xStr,xintTemp,xstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetGatudo(search.asp):" & err.Description & "【SQL】" & xStr, "Error","gif281")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し		
		call asErrorHTML(2)
		exit function
	end select
	
	call csGetGetudo(apstrSysDate,xstrTemp(0,0),xstrTemp(1,0),apstrMonth)					'対象月度取得
	call csGetGetudoDate(apstrMonth,xstrTemp(0,0),xstrTemp(1,0),apstrStartDate,xstrEndDate)	'対象日取得

	afGetGatudo = true
	

end function
%>
<%
Sub asTaisyoKikanSet()
'************************************************************************
'*  関数名    : Sub asTaisyoKikanSet() 
'*  版数      : 001
'*  機能概要  : 日付HTML作成
'*  引数      : 無し
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--
function ajSetHTML(apFlg){
var apstrHTML;
var apstrHTML_S;
var apstrHTML_E;
var apOnclick;


//対象期間開始日付
		apstrHTML_S = "<select name='selYear_S' size='1' " + apOnclick + ">";
<%		for apintIdx = cint(Datepart("yyyy",apstrSysDate)) - 2 to cint(Datepart("yyyy",apstrSysDate)) + 1
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_S = apstrHTML_S + "</select> 年 ";
		apstrHTML_S = apstrHTML_S + "<select name='selMonth_S' size='1' " + apOnclick + ">";
<%		for apintIdx = 1 to 12
%>			apstrHTML_S = apstrHTML_S + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next
%>		if (apFlg==1){
			apstrHTML_S = apstrHTML_S + "</select> 月度 ";			
		}else{
			apstrHTML_S = apstrHTML_S + "</select> 月 ";
			apstrHTML_S = apstrHTML_S + "<select name='selDay_S' size='1'>";
<%			for apintIdx = 1 to 31
%>				apstrHTML_S = apstrHTML_S + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%			next
%>			apstrHTML_S = apstrHTML_S + "</select> 日 &nbsp;";
		}
	
//対象期間終了日付(システム日付)	
		apstrHTML_E = "<select name='selYear_E' size='1' " + apOnclick + ">";
	
<%		for apintIdx = cint(Datepart("yyyy",apstrMonth)) - 2 to cint(Datepart("yyyy",apstrMonth)) + 1
%>			apstrHTML_E = apstrHTML_E + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		next
%>		apstrHTML_E = apstrHTML_E + "</select> 年 ";
		apstrHTML_E = apstrHTML_E + "<select name='selMonth_E' size='1' " + apOnclick + ">";
<%		for apintIdx = 1 to 12
%>			apstrHTML_E = apstrHTML_E + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next
%>		if (apFlg==1){
			apstrHTML_E = apstrHTML_E + "</select> 月度 ";
		}else{
			apstrHTML_E = apstrHTML_E + "</select> 月 ";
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
		frmSearch.selYear_S.value=<% = Datepart("yyyy",apstrMonth)%>;
		frmSearch.selMonth_S.selectedIndex=<% = Datepart("m",apstrMonth)%>-1;
	}
	if (apFlg==0){
		frmSearch.selYear_S.value=<% = Datepart("yyyy",apstrStartDate)%>;
		frmSearch.selMonth_S.selectedIndex=<% = Datepart("m",apstrStartDate)%>-1;
		frmSearch.selDay_S.selectedIndex=<% = Datepart("d",apstrStartDate)%>-1;
	}
	//対象期間終了日付(システム日付)

	if (apFlg==1){
		frmSearch.selYear_E.value=<% = Datepart("yyyy",apstrMonth)%>;
		frmSearch.selMonth_E.selectedIndex=<% = Datepart("m",apstrMonth)%>-1;
	}
	if (apFlg==0){
		frmSearch.selYear_E.value=<% = Datepart("yyyy",apstrSysDate)%>;
		frmSearch.selMonth_E.selectedIndex=<% = Datepart("m",apstrSysDate)%>-1;
		frmSearch.selDay_E.selectedIndex=<% = Datepart("d",apstrSysDate)%>-1;
	}
}


//-->
</script>
<%
end sub
%>
<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'************************************************************************	
Dim xIdx

' 企業 - 店舗セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valTenpo"				'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"					'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"				'店舗リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apKigyoTblData,cgintFirst)						'配列セット(企業)
	call csMoveArray(apTenpoTblData,cgintSecond)						'配列セット(店舗)
	call csMakeSecondArray(apTenpoResult,apKigyoTotal,2,2,0,1)	'Java配列セット

' 企業 - 地区セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valTiku"				'地区リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTiku"					'地区リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTiku"				'地区リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apKigyoTblData,cgintFirst)						'配列セット(企業)
	call csMoveArray(apTikuTblData,cgintSecond)						'配列セット(地区)
	call csMakeSecondArray(apTikuResult,apKigyoTotal,2,2,0,1)	'Java配列セット
	
' 企業 - 業態セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valGyotai"				'業態リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtGyotai"					'業態リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntGyotai"				'業態リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apKigyoTblData,cgintFirst)						'配列セット(企業)
	call csMoveArray(apGyotaiTblData,cgintSecond)					'配列セット(業態)
	call csMakeSecondArray(apGyotaiResult,apKigyoTotal,2,2,0,1)	'Java配列セット
	
' 企業 - 都道府県セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valKenmei"				'都道府県リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtKenmei"					'都道府県リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntKenmei"				'都道府県リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apKigyoTblData,cgintFirst)						'配列セット(企業)
	call csMoveArray(apKenmeiData,cgintSecond)					'配列セット(都道府県)
	call csMakeSecondArray(apKenmeiResult,apKigyoTotal,2,2,1,1)	'Java配列セット
	

	call csChgSecondListValue
	
	
%>

<!--HTML本文開始-->
<body onload="ajSetHTML(0);ajDisable();" onunload="asWindowClose();">
	<form action="search.asp" method="POST" name="frmSearch" onsubmit="return false" target="fraSearch">
	<table ALIGN="center" WIDTH="100%" BORDER="1" CELLSPACING="1" CELLPADDING="1" BORDERCOLOR="<% = GI_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = GI_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = GI_TABLE_BORDERCOLORLIGHT %>">
	<colgroup width="10%"></colgroup>
	<colgroup width="15%"></colgroup>
	<colgroup width="10%"></colgroup>
	<colgroup width="15%"></colgroup>
	<colgroup width="10%"></colgroup>
	<colgroup width="10%"></colgroup>
	<colgroup width="30%"></colgroup>
		<tr height="25px">
			<td NOWRAP width="100%" align="center" bgcolor="<% = GI_TABLE_TITLE %>" colspan="7">
				<table width="100%" CELLSPACING="0" CELLPADDING="0">
					<tr>
						<td width="*" align="center">
							<font color="white">検索条件</font>
						</td>
						<td width="100px" align="center">
							<input type="button" align="center" value="入力リセット" style="HEIGHT: 23px; WIDTH: 80px" name="reset1" onclick="ajReset();frmSearch.btnSearchTenpo.disabled=true;">
						</td>
					</tr>
				</table>
			</td>
		</tr>
		<tr height="25px">
			<td width="10%" align="center" bgcolor="<% = GI_TABLE_TITLE %>">
				<font color="white">企業名(R)</font>
			</td>
			<td NOWRAP width="100%" align="center" bgcolor="<% = GI_TABLE_FIELD %>" colspan="4">
				<select name="selKigyo"  size="1" style="width:100%;height:100%;" onchange="afChangSelKigyo();asWindowClose();ajDisable();">
					<%call csMakeList(apKigyoTblData,0,1,"NOSELECT",true,apKigyoTotal)%>
				</select>
			</td>
			<td NOWRAP bgcolor="<% = GI_TABLE_FIELD %>" colspan="2">
				&nbsp;
			</td>
		</tr>
		<tr height="68px">
			<td width="10%" align="center" bgcolor="<% = GI_TABLE_TITLE %>">
				<font color="white">業態名</font>
			</td>
			<td width="40%" align="center" bgcolor="<% = GI_TABLE_FIELD %>" colspan="3">
				<select name="selGyotai" size="4" multiple style="width:100%;height:100%;">
					<option value="NOSELECT">選択なし</option>
				</select>
			</td>
			<td width="10%" align="center" bgcolor=<% = GI_TABLE_TITLE %>>
				<font color="white"> 都道府県名</font>
			</td>
			<td width="40%" bgcolor=<% = GI_TABLE_FIELD %> colspan="2">
				<select name="selKenmei"  size="4" multiple style="width:100%;height:100%;">
					<option value="NOSELECT">選択なし</option>
				</select>	
			</td>
		</tr>
		<tr height="68px">
			<td align="center" bgcolor="<% = GI_TABLE_TITLE %>">
				<font color="white">地区名</font>
			</td>
			<td align="center" bgcolor="<% = GI_TABLE_FIELD %>" colspan="3">
				<select name="selTiku" size="4" multiple style="width:100%;height:100%;">
					<option value="NOSELECT">選択なし</option>
				</select>
			</td>	
			<td width="10%" align="center" bgcolor="<% = GI_TABLE_TITLE %>">
				<font color="white">店舗名</font>
<%
'2009/06/15:ADD-start by katahira
%>
				<br>
				<input type="button" align="center" value="店舗検索" style="HEIGHT: 23px; WIDTH: 80px" name="btnSearchTenpo" onclick="csOpenTenpoSubWinS_multiChk('frmSearch.selTenpo',<%=aplngKigyoCd%>,'<%=apstrStartDate%>',0,1,frmSearch.selKigyo.value)">

<%
'2009/06/15:ADD-end by katahira
%>					
			</td>
			<td align="center" bgcolor="<% = GI_TABLE_FIELD %>"  colspan="2" >
				<select name="selTenpo" size="4" multiple style="width:100%;height:100%;">
					<option value="NOSELECT">選択なし</option>
				</select>
			</td>
		</tr>
		<tr height="25px">
			<td align="left" bgcolor="<% = GI_TABLE_TITLE %>" colspan="2" rowspan="2">
				&nbsp;<font color="white">ピンポイント検索</font>
			</td>
			<td align="left" bgcolor="<% = GI_TABLE_TITLE %>">
				&nbsp;<font color="white">郵便番号</font>
			</td>
			<td nowrap align="left" bgcolor="<% = GI_TABLE_FIELD %>" colspan="4">
				<input type="text" name="txtYubinHead" onblur="ajHankaku(0);" style="width:35px;height:22px;text-align:right;" maxlength="3">&nbsp;―&nbsp;
				<input type="text" name="txtYubinTail" onblur="ajHankaku(1);" style="width:43px;height:22px;text-align:right;" maxlength="4">
			</td>
		</tr>
		<tr height="25px">
			<td align="left" bgcolor="<% = GI_TABLE_TITLE %>">
				&nbsp;<font color="white">市区町村</font>
			</td>
			<td nowrap align="center" bgcolor="<% = GI_TABLE_FIELD %>" colspan="2">						
				＊<input type="text" name="txtSikutyouson" onblur="ajHankaku(2);" style="width:85%;height:22px;text-align:left;" maxlength="255">＊						
			</td>
			<td align="left" bgcolor="<% = GI_TABLE_TITLE %>">
				&nbsp;<font color="white">町域</font>
			</td>
			<td nowrap align="center" bgcolor="<% = GI_TABLE_FIELD %>">						
				＊<input type="text" name="txtTyouiki" onblur="ajHankaku(3);" style="width:85%;height:22px;text-align:left;" maxlength="255">＊						
			</td>
		</tr>
		<tr height="25px">
			<td align="center" bgcolor="<% = GI_TABLE_TITLE %>" >
				<font color="white">対象期間</font>
			</td>
			<td nowrap colspan="6" id="TaisyoKikan" bgcolor="<% = GI_TABLE_FIELD %>">									
			</td>
		</tr>
		<input type="hidden" name="hidKikanFlg" value="0">
	</table>
	</form>
</body>
</html>





<%
end sub
%>
<%
Sub asErrorHTML(vErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: vErr ｴﾗｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError(){
	top.location.href = "../gif280/error.asp?errorCd=<% = vErr %>";
}
//-->
</script>
<body OnLoad="GotoError();"></body>
<%
End Sub
%>
