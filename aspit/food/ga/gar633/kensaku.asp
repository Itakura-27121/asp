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
'*  ファイル名      : kensaku.asp
'*  版数            : 001
'*  機能概要        : 検索画面を表示
'*  備考            : SVR(スーパーバイザー)機能
'*  更新履歴        : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'*  更新履歴        : 2009/06/11 Ver 9.6.11 複数店舗選択機能追加、閉店店舗非表示対応 By 大庭
'*            　    : 2012/05/11 Rev 12.5.11 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
%>
<%
'変数宣言
Dim aglngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aplngTenpoCd				'店舗ｺｰﾄﾞ
Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ
Dim agstrSysDate				'ｼｽﾃﾑ日付
Dim agstrSessionID				'セッションID

Dim agintIndex					'ｶｳﾝﾀ
Dim agintMeisaiCnt	

Dim agstrMenuGrpTbl()			'ﾒﾆｭｰｸﾞﾙｰﾌﾟ保存配列
Dim agstrMenuGrpCnt				'ﾒﾆｭｰｸﾞﾙｰﾌﾟ保存配列・件数

Dim agstrMenuBmnTbl()			'ﾒﾆｭｰ部門保存配列
Dim agstrMenuBmnCnt				'ﾒﾆｭｰ部門保存配列・件数
Dim apstrMBmnResult             'ﾒﾆｭｰ部門 検索結果ﾌﾗｸﾞ

Dim agstrTenpoTbl()				'店舗保存配列
Dim agintTenpoCnt				'店舗保存配列・件数
Dim agstrAllKigyoCd				'全企業ｺｰﾄﾞ格納文字列
Dim agstrAllKigyoTenpoCd		'全企業ｺｰﾄﾞ + 店舗CD格納文字列

Dim agstrChikuTbl()				'地区保存配列
Dim agintChikuCnt				'地区保存配列・件数

Dim agstrGyotaiTbl()			'業態保存配列
Dim agintGyotaiCnt				'業態保存配列・件数

Dim apstrBaseDate               '閉店非表示基点日


%>


<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
	
function asjPreCheck(){

//ﾒﾆｭｰCD妥当性チェック
	//from
	//全角から半角へ変更(txtMemiMoFr)
	<% csToHankaku "document.frmKensaku.txtMenuNoFr" %>
	if (document.frmKensaku.txtMenuNoFr.value != ""){
		<% csChkMenuCd "document.frmKensaku.txtMenuNoFr","コード検索(From)" %>
	}
	//to
	//全角から半角へ変更(txtMemiMoTo)
	<% csToHankaku "document.frmKensaku.txtMenuNoTo" %>
	if (document.frmKensaku.txtMenuNoTo.value != ""){
		<% csChkMenuCd "document.frmKensaku.txtMenuNoTo","コード検索(To)" %>
	}
	//from<to
	if ((document.frmKensaku.txtMenuNoFr.value > document.frmKensaku.txtMenuNoTo.value) && (document.frmKensaku.txtMenuNoTo.value != "")){
		document.frmKensaku.txtMenuNoFr.focus();
		alert("ﾒﾆｭｰCDの範囲指定が誤っています");return false;}

//出力単位選択チェック
	if (document.frmKensaku.chkMenuGrp.checked == false){
		if (document.frmKensaku.chkMenuBmn.checked == false){
			if (document.frmKensaku.chkMenu.checked == false){
				alert("出力単位を1つ以上選択してください");
				return false;
			}	
		}
	}
	return true;
}
//ﾒﾆｭｰ部門iframeをリロード
function asReloadifra(){
	document.frmMenuBmn.hidMenuGrpCd.value = document.frmKensaku.selMenuGrpList.value;
	frmMenuBmn.submit();
}

//クッキー保存
function asjSetCookie(){
	csSetCookie("MenuGrp",frmKensaku.chkMenuGrp.checked)
	csSetCookie("MenuBmn",frmKensaku.chkMenuBmn.checked)	
	csSetCookie("MenuCD",frmKensaku.chkMenu.checked)	
	csSetCookie("Joken",frmKensaku.hidJoken.value)	
	csSetCookie("Tani",frmKensaku.hidTani.value)	
}

//クッキー保存値取得
function asjGetCookie(){
	var xMenuGrp = csGetCookie("MenuGrp");
	if (xMenuGrp == "false"){
		frmKensaku.chkMenuGrp.checked = false;
	}else{
		frmKensaku.chkMenuGrp.checked = true;
	}

	var xMenuBmn = csGetCookie("MenuBmn");
	if (xMenuBmn == "false"){
		frmKensaku.chkMenuBmn.checked = false;
	}else{
		frmKensaku.chkMenuBmn.checked = true;
	}

	var xMenu = csGetCookie("MenuCD");
	if (xMenu == "false"){
		frmKensaku.chkMenu.checked = false;
	}else{
		frmKensaku.chkMenu.checked = true;
	}

	var xJoken = csGetCookie("Joken");
	if (xJoken == ""){xJoken = 0;}
	frmKensaku.rdoJoken[parseInt(xJoken)].checked = true;
	frmKensaku.hidJoken.value = xJoken;
	
	var xTani = csGetCookie("Tani");
	if (xTani == ""){xTani = '2';}
	frmKensaku.rdoTani[parseInt(xTani)].checked = true;
	frmKensaku.hidTani.value = xTani;
	if (xTani == '3'){	
		afjList(2);afjList(parseInt(xTani));
	}else{
		afjList(parseInt(xTani));
	}
}	
//-->
</script>
</head>

<%

call csSetCookie
call csGetCookie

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
'*  更新履歴    : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'************************************************************************
	
	aglngKigyoCd = Session("wk_ComCD")
	aplngTenpoCd = Session("wk_BrcCD")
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
	
	'検索条件のメニューグループ取得
	if (afGetMenuGrp=false) then
		call asErrorHTML
		exit sub
	end if
	
	'地区名を取得	
	if (afGetChiku=false) then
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
'*  更新履歴    : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'*  更新履歴    : 2009/06/11 Ver 9.6.11 複数店舗選択機能追加、閉店店舗非表示対応 By 大庭
'************************************************************************
Dim xSql     		'SQL文
Dim xIdx    		'ﾙｰﾌﾟｶｳﾝﾀ
Dim xOldKigyoCd

Dim xTempDay
Dim xTempData()
Dim xTemp
Dim xTempGatsudo
	
	afGetTenpo = false		'戻り値初期化

	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
	select case cfMkArraySearchData(xSql,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar633")
		agintError = SQL_NG
		exit function
	end select

	call csGetGetudo(agstrSysDate,xTempData(0,0),xTempData(1,0),xTempGatsudo)	'月度取得
	call csGetGetudoDate(xTempGatsudo,xTempData(0,0),xTempData(1,0),apstrBaseDate,xTempDay) '月度開始日取得
	
	'店舗ﾏｽﾀ・SVR担当ﾏｽﾀからﾃﾞｰﾀ取得
	xSql = "SELECT right('000000' + convert(varchar,M_店舗.企業CD),8) +  right('0000' + convert(varchar,M_店舗.店舗CD),4), "
	xSql = xSql & " CASE WHEN M_店舗.企業CD = M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD " 
	xSql = xSql & "   THEN M_店舗.店舗名称 "
	xSql = xSql & "   ELSE M_店舗.店舗名称 + '(' +M_企業.企業略称+')' end, "
	xSql = xSql & " CASE WHEN M_店舗.企業CD = M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD "
	xSql = xSql & "   THEN 0 "
	xSql = xSql & "   ELSE M_店舗.企業CD END  AS ORD企業CD, "
	xSql = xSql & " M_店舗.企業CD "
	xSql = xSql & " FROM M_店舗 "
	xSql = xSql & " INNER JOIN M_SVR担当店舗 "
	xSql = xSql & "   ON  M_店舗.企業CD = M_SVR担当店舗.企業CD AND "
	xSql = xSql & "       M_店舗.店舗CD = M_SVR担当店舗.店舗CD "
	xSql = xSql & " INNER JOIN M_企業 "
	xSql = xSql & "   ON  M_企業.企業CD = M_SVR担当店舗.企業CD "
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"	
	xSql = xSql & " WHERE M_店舗.店舗区分 = 0 AND "
	xSql = xSql & "       M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd & " AND "
	xSql = xSql & "       M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") &"' "
	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrBaseDate & "'"	
	xSql = xSql & " ORDER BY ORD企業CD, M_店舗.店舗CD "
	
	select case cfMkArraySearchData(xSql,agintTenpoCnt,agstrTenpoTbl,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar633")
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 7
		exit function
	case SQL_SUCCESS
	end select
	
	'全企業分の企業ｺｰﾄﾞ＋店舗CDを格納(カンマ編集値)
	for xIdx = 0 to agintTenpoCnt-1
		if xIdx = 0 then
			agstrAllKigyoTenpoCd = agstrTenpoTbl(0,xIdx)
		else
			agstrAllKigyoTenpoCd =  agstrAllKigyoTenpoCd &", "& agstrTenpoTbl(0,xIdx)
		end if		
	next
	
	'全企業分の企業ｺｰﾄﾞを格納(カンマ編集値)
	for xIdx = 0 to agintTenpoCnt-1
		if xIdx = 0 then
			agstrAllKigyoCd = agstrTenpoTbl(3,xIdx)
			xOldKigyoCd = agstrTenpoTbl(3,xIdx)
		end if 
		if ccur(xOldKigyoCd) <> ccur(agstrTenpoTbl(3,xIdx)) then
			agstrAllKigyoCd =  agstrAllKigyoCd &", "& agstrTenpoTbl(3,xIdx)
			xOldKigyoCd = agstrTenpoTbl(3,xIdx)
		end if		
	next

	afGetTenpo = true

End function
%>
<%
function afGetMenuGrp
'************************************************************************
'*  関数名      : function afGetMenuGrp() 
'*  版数        : 001
'*  機能概要    : 検索条件のメニューグループ取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'************************************************************************
Dim xSql

	afGetMenuGrp = false
	
	xSql = "select  ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, " 
	xSql = xSql & "'(' + convert(varchar,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD) + ')' + ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
	xSql = xSql & " from M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ " 
	xSql = xSql & " where 企業CD in (" & agstrAllKigyoCd & ")"
	xSql = xSql & " group by  ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
	xSql = xSql & " order by ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
	
	select case cfMkArraySearchData(xSql,agstrMenuGrpCnt,agstrMenuGrpTbl,false)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetMenuGrp(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar633")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 6
		exit function
	case SQL_SUCCESS
	end select
	
	afGetMenuGrp = true
	
end function
%>
<%
function afGetChiku()
'************************************************************************
'*  関数名      : function afGetChiku() 
'*  版数        : 001
'*  機能概要    : 検索条件の地区を取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'************************************************************************
Dim xSql
Dim xResult
Dim xIdx
Dim xKigyoTbl

	afGetChiku = false

	xSql = "select right('0000000' + convert(varchar,M_地区.企業CD),8) + right('000'+convert(varchar,M_地区.地区CD),4) as 地区CD, "
	xSql = xSql & " 地区名称, "
	xSql = xSql & " case when M_地区.企業CD = " &  aglngKigyoCd 
	xSql = xSql & "   then 0  "
	xSql = xSql & "   else M_地区.企業CD end as 企業CD"
	xSql = xSql & " from M_地区"
	xSql = xSql & " inner join M_店舗 "
	xSql = xSql & " on M_地区.企業CD = M_店舗.企業CD"
	xSql = xSql & " and M_地区.地区CD = M_店舗.地区CD"
	xSql = xSql & " inner join "
	xSql = xSql & "  (select 企業CD,店舗CD from M_SVR担当店舗 "
	xSql = xSql & " where ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd 
	xSql = xSql & " and ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") & "'"
	xSql = xSql & " ) as M_SVR担当店舗"
	xSql = xSql & " on M_SVR担当店舗.企業CD = M_店舗.企業CD"
	xSql = xSql & " and M_SVR担当店舗.店舗CD = M_店舗.店舗CD"
	xSql = xSql & " group by M_地区.地区CD, 地区名称, M_地区.企業CD"
	xSql = xSql & " order by 企業CD,M_地区.地区CD"
	
	xResult = cfMkArraySearchData(xSql,agintChikuCnt,agstrChikuTbl,false)
	
	select case xResult	
	case SQL_NG
	'エラー
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetChiku(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar633")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 4
		exit function
	end select
	
	afGetChiku = true
	
end function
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
'*  更新履歴    : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'************************************************************************
Dim xSql
Dim xResult
Dim xIdx

	afGetGyotai = false
	
	xSql = "select right('0000000' + convert(varchar,M_業態.企業CD),8) + right('000'+convert(varchar,M_業態.業態CD),4) as 業態CD, "
	xSql = xSql & " 業態名称, "
	xSql = xSql & " case when M_業態.企業CD = " &  aglngKigyoCd 
	xSql = xSql & "   then 0  "
	xSql = xSql & "   else M_業態.企業CD end as 企業CD"
	xSql = xSql & " from M_業態"
	xSql = xSql & " inner join M_店舗 "
	xSql = xSql & " on M_業態.企業CD = M_店舗.企業CD"
	xSql = xSql & " and M_業態.業態CD = M_店舗.業態CD"
	xSql = xSql & " inner join "
	xSql = xSql & "  (select 企業CD,店舗CD from M_SVR担当店舗 "
	xSql = xSql & " where ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd 
	xSql = xSql & " and ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") & "'"
	xSql = xSql & " ) as M_SVR担当店舗"
	xSql = xSql & " on M_SVR担当店舗.企業CD = M_店舗.企業CD"
	xSql = xSql & " and M_SVR担当店舗.店舗CD = M_店舗.店舗CD"
	xSql = xSql & " group by M_業態.業態CD, 業態名称, M_業態.企業CD"
	xSql = xSql & " order by 企業CD,M_業態.業態CD"
	xResult = cfMkArraySearchData(xSql,agintGyotaiCnt,agstrGyotaiTbl,false)
		
	select case xResult
	case SQL_NG
	'エラー
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetGyotai(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar633")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 5
		exit function
	end select
	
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
'*  更新履歴    : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'*  更新履歴    : 2009/06/11 Ver 9.6.11 複数店舗選択機能追加、閉店店舗非表示対応 By 大庭
'*              : 2012/05/11 Rev 12.5.11 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xIdx
Dim xSql
Dim xintTemp
Dim xstrTemp()
Dim xstrGatsudo

'決算日・月度ﾌﾗｸﾞ取得
	xSql = "SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(xSql,xintTemp,xstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asEditHTML(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar633")
		agintError = 99
		call asErrorHTML
		exit sub
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		call asErrorHTML
		exit sub
	end select
	
	call csGetGetudo(agstrSysDate,xstrTemp(0,0),xstrTemp(1,0),xstrGatsudo)	'月度取得

%>
	<!--HTML本文開始-->
	<body onload="asjGetCookie();" onunload="afjWinClose();">	
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<table align="center" width=600px height=100%><tr align="center"><td align="center" VALIGN="top">
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="100%" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	
<!--対象期間-->
	<tr>
		<td WIDTH="70px" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">対象期間</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>">
			<select size="1" name="selTaisyoY" style="HEIGHT:20px;WIDTH:55px">
		<% for xIdx = datepart("yyyy",agstrSysDate)-2 to  datepart("yyyy",agstrSysDate)	%>
			<% if ( xIdx = datepart("yyyy",xstrGatsudo)) then	%>
				<option value='<%=xIdx%>' selected><%=xIdx%></option>
			<%else%>
				<option value='<%=xIdx%>'><%=xIdx%></option>
			<% end if %>		
		<% next %>
			</select> 年 
			<select size='1' name='selTaisyoM' style='HEIGHT:20px; WIDTH:40px'>
		<% for xIdx = 1 to 12	%>
			<% if (xIdx = datepart("m",xstrGatsudo) ) then %>
				<option value='<%=xIdx%>' selected><%=xIdx%></option>
			<%else%>
				<option value='<%=xIdx%>'><%=xIdx%></option>
			<% end if %>		
		<% next %>
			</select> 月 ～ 12ヶ月
		</td>
		<td align="center" bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="button" value="入力リセット" name="btnReset"onclick="reset();asjGetCookie();asReloadifra();afjWinClose();">
		</td>
	</tr>					
<!--ﾒﾆｭｰｸﾞﾙｰﾌﾟ-->	
	<tr>	
		<td WIDTH="70px" height="28px" bgcolor="<% = SELL_TABLE_TITLE %>">		
			<font color="white">ﾒﾆｭｰｸﾞﾙｰﾌﾟ</font>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<select size="1" name="selMenuGrpList" style="WIDTH:100%" align="left"
					onchange="asReloadifra();">
<%          call csMakeList(agstrMenuGrpTbl,0,1,null,true,agstrMenuGrpCnt)
%>			</select>
		</td>
	</tr>
<!--ﾒﾆｭｰ部門-->
	<tr>
		<td WIDTH="70px" height="28px" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">ﾒﾆｭｰ部門</font>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<iframe src="./ifra_MenuBmn.asp" name="ifra_MenuBmn" 
			 scrolling="no" frameborder="0" width=100% height=100% marginheight=0 marginwidth=0 framespacing=0>
			</iframe>
			<input type="hidden" name="selMenuBmnList" value="NOSELECT">
		</td>
	</tr>
<!--ﾒﾆｭｰ名称-->
	<tr>
		<td WIDTH="70px" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">ﾒﾆｭｰ名称</font>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<input type="text" style="WIDTH:110px" name="txtMenuNoFr" maxlength=14> ～
			<input type="text" style="WIDTH:110px" name="txtMenuNoTo" maxlength=14>&nbsp;&nbsp;&nbsp;
			＊<input type="text" style="WIDTH:135px" name="txtMenuName">＊
		</td>
	</tr>
<!--出力単位-->
	<tr>
		<td WIDTH="70px" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">出力単位</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<input type="checkbox" value="1" name="chkMenuGrp">ﾒﾆｭｰｸﾞﾙｰﾌﾟ
			<input type="checkbox" value="1" name="chkMenuBmn">ﾒﾆｭｰ部門
			<input type="checkbox" value="1" name="chkMenu">ﾒﾆｭｰ
		</td>	
	</tr>
<!--出力区分-->
	<tr>
		<td WIDTH="70px" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2">
			<font color="white">出力区分</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<input type="radio" value="1" name="rdoJoken"onclick="hidJoken.value='0'"  checked>金額
			<input type="radio" value="2" name="rdoJoken"onclick="hidJoken.value='1'" >数量
			<input type="hidden" name="hidJoken">
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">		
			<input type="radio" value="1" name="rdoTani" onclick="afjList(0);hidTani.value='0';">地区別
			<input type="radio" value="2" name="rdoTani" onclick="afjList(1);hidTani.value='1';">業態別
			<input type="radio" value="3" name="rdoTani" onclick="afjList(2);hidTani.value='2';" checked>店舗別
			<input type="radio" value="4" name="rdoTani" onclick="afjList(3);hidTani.value='3';">総合計
			<input type="hidden" name="hidTani">
		</td>
	</tr>
	</table>
<!--innerHTML表示-->
	<div id="divSentaku"></div>
	
		<input type="hidden" name="hidSessionId" value="<% = agstrSessionID %>">
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidSentakuKbn" value="2">
		<input type="hidden" name="hidPrevFlg">
		<input type="hidden" name="hidAllKigyoCd" value="<% = agstrAllKigyoCd %>">	
		<input type="hidden" name="hidAllKigyoTenpoCd" value="<% = agstrAllKigyoTenpoCd %>">			
	</form>
<!--iframe-->
	<form action="./ifra_menuBmn.asp" method="POST" name="frmMenuBmn" onsubmit="return false" target="ifra_MenuBmn">
		<input type="hidden" name="hidMenuGrpCd" >
		<input type="hidden" name="hidKigyoCd" value="<%=agstrAllKigyoCd%>">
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
'*  更新履歴    : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'*  更新履歴    : 2009/06/11 Ver 9.6.11 複数店舗選択機能追加、閉店店舗非表示対応 By 大庭
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--
function afjList(xFlg){
	var xHTML;

	switch(xFlg){
	//地区別選択時
	case 0:
		xHTML = "<table ALIGN='center' WIDTH='100%' BORDER='1' CELLSPACING='1' CELLPADDING='2' bordercolor='<% = BUYING_TABLE_BORDERCOLOR %>' bordercolordark='<% = SELL_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = SELL_TABLE_BORDERCOLORLIGHT %>'>"
		xHTML = xHTML + "<tr>"
		xHTML = xHTML + "<td WIDTH='70px' bgcolor='<% = SELL_TABLE_TITLE %>'rowspan='2'>"
		xHTML = xHTML + "<font color='white'>地区名</font>"
		xHTML = xHTML + "</td>"
		xHTML = xHTML + "<td  bgcolor='<% = SELL_TABLE_FIELD %>'>"
		xHTML = xHTML + "<select name='selMeisaiList' style='WIDTH: 100%' multiple size='3'>"
		xHTML = xHTML + "<option selected value='NOSELECT'>選択なし</option>"
	<% for apintIdx=0 to agintChikuCnt-1 %>
		xHTML = xHTML + "<option value='<% = agstrChikuTbl(0,apintIdx)%>'><% = agstrChikuTbl(1,apintIdx) %></option>"
	<% next %>
		xHTML = xHTML + "</select>"
		xHTML = xHTML + "</td>"
		xHTML = xHTML + "</tr>"
		xHTML = xHTML + "<tr>"
		xHTML = xHTML + "<td  bgcolor='<% = SELL_TABLE_FIELD %>'>"
		xHTML = xHTML + "<input type='radio' value='0' name='rdoList' checked>店舗明細"
		xHTML = xHTML + "<input type='radio' value='1' name='rdoList' >地区計"
		xHTML = xHTML + "</td>"
		xHTML = xHTML + "</tr>"
		xHTML = xHTML + "</table>"
			
		divSentaku.innerHTML=xHTML;
		
		//店舗ｻﾌﾞｳｨﾝﾄﾞｳCLOSE
		afjWinClose();		
		
		frmKensaku.hidSentakuKbn.value=xFlg;
		return true;
		
	//業態選択時
	case 1:
	
		xHTML = "<table ALIGN='center' WIDTH='100%' BORDER='1' CELLSPACING='1' CELLPADDING='2' bordercolor='<% = BUYING_TABLE_BORDERCOLOR %>' bordercolordark='<% = SELL_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = SELL_TABLE_BORDERCOLORLIGHT %>'>"
		xHTML = xHTML + "<tr>"
		xHTML = xHTML + "<td WIDTH='70px' bgcolor='<% = SELL_TABLE_TITLE %>'rowspan='2'>"
		xHTML = xHTML + "<font color='white'>業態名</font>"
		xHTML = xHTML + "</td>"
		xHTML = xHTML + "<td  bgcolor='<% = SELL_TABLE_FIELD %>'>"
		xHTML = xHTML + "<select name='selMeisaiList' style='WIDTH: 100%' multiple size='3'>"
		xHTML = xHTML + "<option selected value='NOSELECT'>選択なし</option>"
	<% for apintIdx=0 to agintGyotaiCnt-1 %>
		xHTML = xHTML + "<option value='<% = agstrGyotaiTbl(0,apintIdx)%>'><% = agstrGyotaiTbl(1,apintIdx) %></option>"
	<% next %>
		xHTML = xHTML + "</select>"
		xHTML = xHTML + "</td>"
		xHTML = xHTML + "</tr>"
		xHTML = xHTML + "<tr>"
		xHTML = xHTML + "<td  bgcolor='<% = SELL_TABLE_FIELD %>'>"
		xHTML = xHTML + "<input type='radio' value='0' name='rdoList' checked>店舗明細"
		xHTML = xHTML + "<input type='radio' value='1' name='rdoList' >業態計"
		xHTML = xHTML + "</td>"
		xHTML = xHTML + "</tr>"		
		xHTML = xHTML + "</table>"
			
		divSentaku.innerHTML=xHTML;

		//店舗ｻﾌﾞｳｨﾝﾄﾞｳCLOSE
		afjWinClose();
			
		frmKensaku.hidSentakuKbn.value=xFlg;
		return true;
		
	//店舗選択時
	case 2:
	
		xHTML = "<table ALIGN='center' WIDTH='100%' BORDER='1' CELLSPACING='1' CELLPADDING='2' bordercolor='<% = BUYING_TABLE_BORDERCOLOR %>' bordercolordark='<% = SELL_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = SELL_TABLE_BORDERCOLORLIGHT %>'>"
		xHTML = xHTML + "<tr>"
		xHTML = xHTML + "<td WIDTH='70px' bgcolor='<% = SELL_TABLE_TITLE %>'>"
		xHTML = xHTML + "<font color='white'>店舗名</font>"
		xHTML = xHTML + "</td>"
		xHTML = xHTML + "<td  bgcolor='<% = SELL_TABLE_FIELD %>'>"
		xHTML = xHTML + "<select name='selMeisaiList' style='WIDTH: 100%' multiple size='3'>"
		xHTML = xHTML + "<option selected value='NOSELECT'>選択なし</option>"
	<% for apintIdx=0 to agintTenpoCnt-1 %>
		xHTML = xHTML + "<option value='<% = agstrTenpoTbl(0,apintIdx)%>'><% = agstrTenpoTbl(1,apintIdx) %></option>"
	<% next %>
		xHTML = xHTML + "</select>"
		xHTML = xHTML + "</td>"
		xHTML = xHTML + "<td WIDTH='70px'  bgcolor='<% = SELL_TABLE_FIELD %>'>"
		xHTML = xHTML + "<input type='button' value='店舗検索' style='width:100%' name='btnTenpoSubWin' "
		xHTML = xHTML + "  onclick=csOpenTenpoSubWinS_multiChk('frmKensaku.selMeisaiList',<%=aglngKigyoCd%>,'<%=apstrBaseDate%>',0,3,'',undefined,12)>"
		xHTML = xHTML + "</td>"	
		xHTML = xHTML + "</tr>"
		xHTML = xHTML + "</table>"
			
		divSentaku.innerHTML=xHTML;
		
		frmKensaku.hidSentakuKbn.value=xFlg;
		return true;
	
	//総合計選択時
	case 3:
		if(frmKensaku.hidSentakuKbn.value==2){
			//店舗選択不可
			frmKensaku.selMeisaiList.value ="NOSELECT";
			frmKensaku.selMeisaiList.disabled = true;
			frmKensaku.btnTenpoSubWin.disabled = true;
		}else if(frmKensaku.hidSentakuKbn.value<2){
			frmKensaku.selMeisaiList.value ="NOSELECT";
			frmKensaku.selMeisaiList.disabled = true;
			//帳票選択を押下不可に
			frmKensaku.rdoList[0].disabled =true;
			frmKensaku.rdoList[1].disabled =true;
		}
		frmKensaku.hidSentakuKbn.value= eval(frmKensaku.hidSentakuKbn.value) + xFlg;

		//店舗ｻﾌﾞｳｨﾝﾄﾞｳCLOSE
		afjWinClose();
				
		return true;
	}}
//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}
//-->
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
'*  更新履歴    : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gar630/error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>