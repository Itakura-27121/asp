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
'*  備考            :
'*  更新履歴        : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'*  更新履歴        : 2009/06/11 Ver 9.6.11 複数店舗選択機能追加、閉店店舗非表示対応 By 大庭
'*            　    : 2012/05/11 Rev 12.5.11 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<%

'変数宣言
Dim aglngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aplngTenpoCd				'店舗ｺｰﾄﾞ
Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ
Dim agstrSysDate				'ｼｽﾃﾑ日付
Dim agstrSessionID				'セッションID

Dim agintIndex					'ｶｳﾝﾀ
Dim agintMeisaiCnt	
Dim agintTenpoKbn				'店舗区分

Dim agstrMenuGrpTbl()			'ﾒﾆｭｰｸﾞﾙｰﾌﾟ保存配列
Dim agstrMenuGrpCnt				'ﾒﾆｭｰｸﾞﾙｰﾌﾟ保存配列・件数

Dim agstrTenpoTbl()				'店舗保存配列
Dim agintTenpoCnt				'店舗保存配列・件数
Dim agstrAllTenpoCd				'全店舗ｺｰﾄﾞ格納文字列

Dim agstrChikuTbl()				'地区保存配列
Dim agintChikuCnt				'地区保存配列・件数
Dim agstrAllChikuCd				'全地区ｺｰﾄﾞ格納文字列

Dim agstrGyotaiTbl()			'業態保存配列
Dim agintGyotaiCnt				'業態保存配列・件数
Dim agstrAllGyotaiCd			'全業態ｺｰﾄﾞ格納文字列

Dim apstrBaseDate               '閉店非表示基点日


%>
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
	if(frmKensaku.hidTenpoKbn.value == "1"){ 
		csSetCookie("Tani",frmKensaku.hidTani.value)	
	}
}

//クッキー保存値取得
function asjGetCookie(xTenpoKbn){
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
	
	if(xTenpoKbn == "1"){ 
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
}
//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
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
	
	aglngKigyoCd   = Session("wk_ComCD")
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
	
'地区名,業態名を取得	
	if (afGetTikuGyo=false) then
		call asErrorHTML
		exit sub
	end if
	
'HTML作成
	call asEditHtml
	
'innerHTML作成(本部ログイン時のみ)
	if agintTenpoKbn then 
		call asEditInnerHtml
	end if
	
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
Dim xTempDay
Dim xTempData()
Dim xTemp
Dim xTempGatsudo

	afGetTenpo = false
	
'ログイン店舗の店舗区分取得（0:店舗 1:本部 2:配送部門）
	xSql = "SELECT 店舗区分 FROM M_店舗" 
	xSql = xSql & " WHERE 店舗CD = " & aplngTenpoCd 
	xSql = xSql & " and 企業CD = " & aglngKigyoCd 
 
	Select Case cfGetSearchData(xSql,agintTenpoKbn,false)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar630")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 2
		exit function
	case SQL_SUCCESS
	end select
	
	
	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
	select case cfMkArraySearchData(xSql,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar630")
		agintError = SQL_NG
		exit function
	end select

	call csGetGetudo(agstrSysDate,xTempData(0,0),xTempData(1,0),xTempGatsudo)	'月度取得
	call csGetGetudoDate(xTempGatsudo,xTempData(0,0),xTempData(1,0),apstrBaseDate,xTempDay) '月度開始日取得
	
	'店舗M検索
	xSql = "SELECT M_店舗.店舗CD,M_店舗.店舗名称,業態CD FROM M_店舗"
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.企業CD = " & aglngKigyoCd
	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrBaseDate & "'"
	xSql = xSql & " AND 店舗区分 = 0"	'店舗区分が「店舗」のみ抽出	

	'自店舗の店舗区分が「店舗」の場合のみ自店舗のみ表示
	if agintTenpoKbn = "0" then
		xSql = xSql & " AND M_店舗.店舗CD=" & aplngTenpoCd
	end if	
	xSql = xSql & " ORDER BY M_店舗.企業CD,M_店舗.店舗CD"	
		
	select case cfMkArraySearchData(xSql,agintTenpoCnt,agstrTenpoTbl,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar630")
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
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
	xSql = xSql & " where M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = " & aglngKigyoCd
	if agintTenpoKbn ="0" then
		'店舗ログイン時
		xSql = xSql & " AND 業態CD IN (SELECT 業態CD FROM M_店舗  "
		xSql = xSql & "                WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aplngTenpoCd & ")"
	end if
	
	xSql = xSql & " group by  ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
	xSql = xSql & " order by ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
	
	select case cfMkArraySearchData(xSql,agstrMenuGrpCnt,agstrMenuGrpTbl,false)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetMenuGrp(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar630")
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
function afGetTikuGyo()
'************************************************************************
'*  関数名      : function afGetTikuGyo() 
'*  版数        : 001
'*  機能概要    : 検索条件の地区と業態を取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'************************************************************************
Dim xSql
Dim xResult
Dim xIdx

	afGetTikuGyo = false
	
	for xIdx = 0 to 1
	
		select case xIdx
		case 0		'地区
			xSql = "select 地区CD, 地区名称" 
	        xSql = xSql & " from M_地区 where 企業CD = " & aglngKigyoCd 
	        xSql = xSql & " order by 地区CD"
			xResult = cfMkArraySearchData(xSql,agintChikuCnt,agstrChikuTbl,false)
		case 1		'業態
			xSql = "select 業態CD, 業態名称 "
			xSql = xSql & " from M_業態 where 企業CD = " & aglngKigyoCd 
			xSql = xSql & " order by 業態CD"
			xResult = cfMkArraySearchData(xSql,agintGyotaiCnt,agstrGyotaiTbl,false)
		end select
			
		select case xResult
		case SQL_NG
		'エラー
			agintError = SQL_NG
			call csOutputLogTxt(err.number, "afGetTikuGyo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar630")
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			select case xIdx
			case 0
				agintError = 4
				exit function
			case 1
				agintError = 5
				exit function
			end select
		end select
	next
	
	'全地区コード格納（カンマ編集値）
	for xIdx = 0 to agintChikuCnt-1
		if xIdx = 0 then
			agstrAllChikuCd = agstrChikuTbl(0,xIdx)
		else
			agstrAllChikuCd =  agstrAllChikuCd &", "& agstrChikuTbl(0,xIdx)
		end if		
	next
	'全業態コード格納（カンマ編集値）
	for xIdx = 0 to agintGyotaiCnt-1
		if xIdx = 0 then
			agstrAllGyotaiCd = agstrGyotaiTbl(0,xIdx)
		else
			agstrAllGyotaiCd =  agstrAllGyotaiCd &", "& agstrGyotaiTbl(0,xIdx)
		end if		
	next
	
	afGetTikuGyo = true
	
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
'*  更新履歴    : 2012/05/11 Rev 12.5.11 ﾒﾆｭｰCD型・桁数変更対応 by tamura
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
		call csOutputLogTxt(err.number, "asEditHTML(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar630")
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

	<body onload="asjGetCookie('<%=agintTenpoKbn%>');" onunload="afjWinClose();">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<table align="center" width="540px" height=100%><tr align="center"><td align="center" VALIGN="top">
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH=100% BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	
<!--対象期間-->
	<tr>
		<td WIDTH="70px" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">対象期間</font>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" >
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
	<%	if agintTenpoKbn = "1" then	%>
			<input type="button" value="入力リセット" name="btnReset"onclick="reset();asjGetCookie('1');asReloadifra();afjWinClose();">
	<%	else%>
			<input type="button" value="入力リセット" name="btnReset"onclick="reset();asjGetCookie('0');asReloadifra();afjWinClose();">
	<%	end if%>
		</td>
	</tr>			
	<tr>		
<!--ﾒﾆｭｰｸﾞﾙｰﾌﾟ-->		
		<td WIDTH="70px"  height="28px" bgcolor="<% = SELL_TABLE_TITLE %>">		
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
			<input type="text" style="WIDTH:110px" name="txtMenuNoFr" maxlength="14" > ～
			<input type="text" style="WIDTH:110px" name="txtMenuNoTo" maxlength="14" >&nbsp;&nbsp;&nbsp;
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
	<% if agintTenpoKbn = "1" then %>
		<td WIDTH="70px" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2">
			<font color="white">出力区分</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<input type="radio" value="1" name="rdoJoken" onclick="hidJoken.value='0'" checked>金額
			<input type="radio" value="2" name="rdoJoken" onclick="hidJoken.value='1'" >数量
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
	<% else %>
		<td WIDTH="70px" bgcolor="<% = SELL_TABLE_TITLE %>" >
			<font color="white">出力区分</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<input type="radio" value="1" name="rdoJoken" onclick="hidJoken.value='0'" checked>金額
			<input type="radio" value="2" name="rdoJoken" onclick="hidJoken.value='1'">数量
			<input type="hidden" name="hidJoken">
		</td>
	<% end if%>
	</tr>
	</table>
<!--innerHTML表示-->
	<div id="divSentaku"></div>
		<input type="hidden" name="hidSessionId" value="<% = agstrSessionID %>">
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidAllTenpoCd" value="<% = agstrAllTenpoCd %>">
		<input type="hidden" name="hidAllChikuCd" value="<% = agstrAllChikuCd %>">			
		<input type="hidden" name="hidAllGyotaiCd" value="<% = agstrAllGyotaiCd %>">	
		<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
		<input type="hidden" name="hidSentakuKbn" value="2">
		</td></tr>
	</table>		
	</form>
<!--iframe-->
	<form action="./ifra_menuBmn.asp" method="POST" name="frmMenuBmn" onsubmit="return false" target="ifra_MenuBmn">
		<input type="hidden" name="hidMenuGrpCd" >
		<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
		<input type="hidden" name="hidTenpoKbn" value="<%=agintTenpoKbn%>">
		<input type="hidden" name="hidTenpoCd" value="<%=aplngTenpoCd%>">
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
		afjWinClose()
				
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
		
		frmKensaku.hidSentakuKbn.value=xFlg;
		
		//店舗ｻﾌﾞｳｨﾝﾄﾞｳCLOSE
		afjWinClose()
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
		xHTML = xHTML + "  onclick=csOpenTenpoSubWinS_multiChk('frmKensaku.selMeisaiList',<%=aglngKigyoCd%>,'<%=apstrBaseDate%>',0,0)>"
		xHTML = xHTML + "</td>"		
		xHTML = xHTML + "</tr>"
		xHTML = xHTML + "</table>"
			
		divSentaku.innerHTML=xHTML;
		
		frmKensaku.hidSentakuKbn.value=xFlg;
		return true;
	
//総合計選択時
	case 3:
		if(frmKensaku.hidSentakuKbn.value==2){
		//セレクトボックスを選択不可に
			frmKensaku.selMeisaiList.value ="NOSELECT";
			frmKensaku.selMeisaiList.disabled = true;
			frmKensaku.btnTenpoSubWin.disabled= true;
		}else if(frmKensaku.hidSentakuKbn.value<2){
		//セレクトボックスを選択不可に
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
'*  更新履歴    : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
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
%>