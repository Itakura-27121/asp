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
'*  備考            : FCザー機能
'*  更新履歴        : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'*  更新履歴        : 2009/06/11 Ver 9.6.11 複数店舗選択機能追加、閉店店舗非表示対応 By 大庭
'*            　    : 2012/05/11 Rev 12.5.11 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
%>
<%
'変数宣言
Dim apFcZerKigyoCd				'所属企業ｺｰﾄﾞ
Dim aplngTenpoCd				'店舗ｺｰﾄﾞ
Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ
Dim agstrSysDate				'ｼｽﾃﾑ日付
Dim agstrSessionID				'セッションID

Dim agstrMenuGrpTbl()			'ﾒﾆｭｰｸﾞﾙｰﾌﾟ保存配列
Dim agstrMenuGrpCnt				'ﾒﾆｭｰｸﾞﾙｰﾌﾟ保存配列・件数

Dim agstrMenuBmnTbl()			'ﾒﾆｭｰ部門保存配列
Dim agstrMenuBmnCnt				'ﾒﾆｭｰ部門保存配列・件数
Dim apstrMBmnResult             'ﾒﾆｭｰ部門 検索結果ﾌﾗｸﾞ

Dim apstrKigyoTbl()				'FCザー企業保存配列
Dim aglngKigyoCnt				'FCザー企業保存配列・件数
Dim apstrKigyoResult			'FCザー企業 検索結果ﾌﾗｸﾞ
Dim agstrAllKigyoCd				'全企業ｺｰﾄﾞ格納文字列

Dim agstrTenpoTbl()				'店舗保存配列
Dim agintTenpoCnt				'店舗保存配列・件数
Dim apstrTenpoResult			'店舗 検索結果ﾌﾗｸﾞ
Dim agstrAllTenpoCd				'全店舗ｺｰﾄﾞ格納文字列

Dim agstrChikuTbl()				'地区保存配列
Dim agintChikuCnt				'地区保存配列・件数
Dim agstrChikuResult			'地区 検索結果ﾌﾗｸﾞ

Dim agstrGyotaiTbl()			'業態保存配列
Dim agintGyotaiCnt				'業態保存配列・件数
Dim agstrGyotaiResult			'業態 検索結果ﾌﾗｸﾞ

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

//企業ｾﾚｸﾄ変更時
function asjOnKigyoChg(){

	switch(frmKensaku.hidSentakuKbn.value){
	case "0":  //地区
		csChgSecondListValue(frmKensaku.selMeisaiList,frmKensaku.selKigyoList.selectedIndex,null,false,true,valChiku,txtChiku,cntChiku)
		break;
	case "1":  //業態
		csChgSecondListValue(frmKensaku.selMeisaiList,frmKensaku.selKigyoList.selectedIndex,null,false,true,valGyotai,txtGyotai,cntGyotai)
		break;
	case "2":  //店舗
		csChgSecondListValue(frmKensaku.selMeisaiList,frmKensaku.selKigyoList.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo)
		break;
	}
	//店舗ｻﾌﾞｳｨﾝﾄﾞｳCLOSE
	afjWinClose();		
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
	
	apFcZerKigyoCd   = Session("wk_ComCD")
	aplngTenpoCd = Session("wk_BrcCD")
	agstrSessionID = session.SessionID
	
	'システム日付取得
	agstrSysDate=cfSetDatetime

	'ＤＢ接続
	if cfConnectDatabase = false then exit sub		

	'検索条件の企業ﾃﾞｰﾀ取得
	if (afGetKigyo=false) then
		call asErrorHTML
		exit sub
	end if
	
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
function afGetKigyo()
'************************************************************************
'*  関数名　　	: afGetKigyo() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: FCジー企業を検索
'*  更新履歴　  : 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'************************************************************************
Dim xSql 
Dim xIdx
	
	afGetKigyo = false	'戻値初期化
	
	'SQL文作成
	
	xSql = "SELECT -99 as ORD企業CD, '選択なし', -99 FROM M_企業 "
	xSql = xSql & " union "
	xSql = xSql & " SELECT 0 as ORD企業CD, '(自企業)' as 企業略称,企業CD FROM M_企業"
	xSql = xSql & " where M_企業.企業CD = " & apFcZerKigyoCd
	xSql = xSql & " union "
	xSql = xSql & " SELECT M_企業.企業CD as ORD企業CD ,M_企業.企業略称,M_企業.企業CD  FROM M_企業"
	xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & apFcZerKigyoCd 
	xSql = xSql & "  and 店舗区分 = 0 ) FC_店舗"
	xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD"
	xSql = xSql & " GROUP BY "
	xSql = xSql & " M_企業.企業CD,M_企業.企業略称"
	xSql = xSql & " ORDER BY ORD企業CD" 

	'検索データの取得
	apstrKigyoResult = cfMkArraySearchData(xSql,aglngKigyoCnt,apstrKigyoTbl,false)
	Select Case apstrKigyoResult
		case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
			agintError = 1
			exit function
		case SQL_NG
			'Dbエラー時処理
			call csOutputLogTxt(err.number, "afGetKigyoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar632")
			agintError = SQL_NG
			exit function
	end select

	'全企業分の企業ｺｰﾄﾞ格納(カンマ編集値)
	for xIdx = 1 to aglngKigyoCnt-1
		if xIdx = 1 then
			agstrAllKigyoCd = apstrKigyoTbl(2,1)
		else
			agstrAllKigyoCd =  agstrAllKigyoCd &", "& apstrKigyoTbl(2,xIdx)
		end if		
	next

	afGetKigyo = true	'戻値セット

end function
%>
<%
function afGetTenpo()
'************************************************************************
'*  関数名　　	: afGetTenpo() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の店舗データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴　  : 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'*  更新履歴    : 2009/06/11 Ver 9.6.11 複数店舗選択機能追加、閉店店舗非表示対応 By 大庭
'************************************************************************
Dim xSql	
Dim xIdx
	
Dim xTempDay
Dim xTempData()
Dim xTemp
Dim xTempGatsudo
	
	afGetTenpo = false		'戻り値初期化

	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & apFcZerKigyoCd
	select case cfMkArraySearchData(xSql,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar632")
		agintError = SQL_NG
		exit function
	end select

	call csGetGetudo(agstrSysDate,xTempData(0,0),xTempData(1,0),xTempGatsudo)	'月度取得
	call csGetGetudoDate(xTempGatsudo,xTempData(0,0),xTempData(1,0),apstrBaseDate,xTempDay) '月度開始日取得
	
	xSql = "select -99 as ord企業CD, "
	xSql = xSql & " case when  M_店舗.企業CD = " & apFcZerKigyoCd
	xSql = xSql & "		then '00000000'+ right('000' + convert(varchar,M_店舗.店舗CD),4)  "
	xSql = xSql & "		else right('0000000'+ convert(varchar,M_店舗.企業CD),8)+ right('000' + convert(varchar,M_店舗.店舗CD),4) end as 店舗CD, "
	xSql = xSql & " 店舗名称 "
	xSql = xSql & " from M_店舗 "
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"	
	xSql = xSql & " where (M_店舗.企業CD=" & apFcZerKigyoCd & " or FCｻﾞｰ企業CD=" & apFcZerKigyoCd & ") and 店舗区分=0 "
	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrBaseDate & "'"	
	xSql = xSql & " union "
	xSql = xSql & " select 0 as ord企業CD, "
	xSql = xSql & "'00000000'+ right('000' + convert(varchar,M_店舗.店舗CD),4) as 店舗CD, "
	xSql = xSql & " 店舗名称 "
	xSql = xSql & " from M_店舗  "
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"		
	xSql = xSql & " where M_店舗.企業CD=" & apFcZerKigyoCd & " and 店舗区分=0  "
	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrBaseDate & "'"
	xSql = xSql & " union "
	xSql = xSql & " select M_店舗.企業CD as ord企業CD, "
	xSql = xSql & " right('0000000'+ convert(varchar,M_店舗.企業CD),8)+ right('000' + convert(varchar,M_店舗.店舗CD),4) as 店舗CD, "
	xSql = xSql & " 店舗名称 "
	xSql = xSql & " from M_店舗 "
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"	
	xSql = xSql & " where FCｻﾞｰ企業CD=" & apFcZerKigyoCd & " and 店舗区分=0 "
	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrBaseDate & "'"	
	xSql = xSql & " order by ord企業CD,店舗CD"
	
	'検索データの取得
	apstrTenpoResult = cfMkArraySearchData(xSql,agintTenpoCnt,agstrTenpoTbl,false)		
	select case apstrTenpoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		agintError = 2
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar632")
		agintError = SQL_NG
		exit function
	end select

	afGetTenpo = true		'戻り値セット
	
end function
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
		call csOutputLogTxt(err.number, "afGetMenuGrp(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar632")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 3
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

	afGetChiku = false

	xSql = "select -99 as 企業CD, "
	xSql = xSql & " case when 企業CD = " & apFcZerKigyoCd
	xSql = xSql & "   then '0000000' + right('000'+convert(varchar,地区CD),4)"
	xSql = xSql & "   else right('0000000' + convert(varchar,企業CD),8) + right('000'+convert(varchar,地区CD),4) end as 地区CD , "
	xSql = xSql & " 地区名称 "
	xSql = xSql & " from M_地区 where 企業CD in ( " & agstrAllKigyoCd & " )"
	xSql = xSql & " union "
	xSql = xSql & " select case when 企業CD = " & apFcZerKigyoCd 
	xSql = xSql & "		then 0 "
	xSql = xSql & "		else 企業CD end as 企業CD, "
	xSql = xSql & " case when 企業CD = " & apFcZerKigyoCd 
	xSql = xSql & "		then '00000000'+ right('000'+convert(varchar,地区CD),4) "
	xSql = xSql & "		else right('0000000' + convert(varchar,企業CD),8) + right('000'+convert(varchar,地区CD),4) end as 地区CD, "
	xSql = xSql & " 地区名称 "
	xSql = xSql & " from M_地区 where 企業CD in ( " & agstrAllKigyoCd & " )"
	xSql = xSql & " order by 企業CD, 地区CD"
	        
	agstrChikuResult = cfMkArraySearchData(xSql,agintChikuCnt,agstrChikuTbl,false)
			
	select case agstrChikuResult
	case SQL_NG
	'エラー
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetChiku(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar632")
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
	
	xSql = "select -99 as 企業CD, "
	xSql = xSql & " case when 企業CD = " & apFcZerKigyoCd
	xSql = xSql & "	    then '0000000' + right('000'+convert(varchar,業態CD),4)"
	xSql = xSql & "     else right('0000000' + convert(varchar,企業CD),8) + right('000'+convert(varchar,業態CD),4) end as 業態CD , "
	xSql = xSql & " 業態名称 "
	xSql = xSql & " from M_業態 where 企業CD in ( " & agstrAllKigyoCd & " )"
	xSql = xSql & " union "
	xSql = xSql & " select case when 企業CD = " & apFcZerKigyoCd 
	xSql = xSql & "		then 0 "
	xSql = xSql & "		else 企業CD end as 企業CD, "
	xSql = xSql & " case when 企業CD = " & apFcZerKigyoCd 
	xSql = xSql & "		then '00000000'+ right('000'+convert(varchar,業態CD),4) "
	xSql = xSql & "		else right('0000000' + convert(varchar,企業CD),8) + right('000'+convert(varchar,業態CD),4) end as 業態CD, "
	xSql = xSql & " 業態名称 "
	xSql = xSql & " from M_業態 where 企業CD in ( " & agstrAllKigyoCd & " )"
	xSql = xSql & " order by 企業CD, 業態CD"
	
	agstrGyotaiResult = cfMkArraySearchData(xSql,agintGyotaiCnt,agstrGyotaiTbl,false)
			
	select case agstrGyotaiResult
	case SQL_NG
	'エラー
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetGyotai(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar632")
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

' 企業 - 店舗セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valTenpo"				'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"					'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"				'店舗リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apstrKigyoTbl,cgintFirst)						'配列セット(企業)
	call csMoveArray(agstrTenpoTbl,cgintSecond)						'配列セット(店舗)
	call csMakeSecondArray(apstrTenpoResult,aglngKigyoCnt,0,0,1,2)	'Java配列セット

' 企業 - 地区セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valChiku"				'地区リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtChiku"					'地区リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntChiku"				'地区リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apstrKigyoTbl,cgintFirst)						'配列セット(企業)
	call csMoveArray(agstrChikuTbl,cgintSecond)						'配列セット(地区)
	call csMakeSecondArray(agstrChikuResult,aglngKigyoCnt,0,0,1,2)	'Java配列セット
	
' 企業 - 業態セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valGyotai"				'業態リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtGyotai"					'業態リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntGyotai"				'業態リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apstrKigyoTbl,cgintFirst)						'配列セット(企業)
	call csMoveArray(agstrGyotaiTbl,cgintSecond)					'配列セット(業態)
	call csMakeSecondArray(agstrGyotaiResult,aglngKigyoCnt,0,0,1,2)	'Java配列セット

	call csChgSecondListValue
	
'決算日・月度ﾌﾗｸﾞ取得
	xSql = "SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & apFcZerKigyoCd
	select case cfMkArraySearchData(xSql,xintTemp,xstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asEditHTML(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar632")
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
<!--FCｻﾞｰ企業-->	
	<tr>
		<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">企業名(E)</font>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<select size="1" id="selKigyoListid" name="selKigyoList" style="WIDTH:100%" align="left"
				 onchange="asjOnKigyoChg();">
<%          call csMakeList(apstrKigyoTbl,0,1,null,false,aglngKigyoCnt)
%>			</select>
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
			<input type="radio" value="1" name="rdoJoken" onclick="hidJoken.value='0'" checked>金額
			<input type="radio" value="2" name="rdoJoken" onclick="hidJoken.value='1'">数量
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
		</td>
	</tr>
	</table>	
	
		<input type="hidden" name="hidSessionId" value="<% = agstrSessionID %>">
		<input type="hidden" name="hidSentakuKbn" value="2"> <%'→0;地区別 1;業態別 2;店舗別 3;総合計%>
		<input type="hidden" name="hidAllKigyoCd" value="<% = agstrAllKigyoCd %>">	
		<input type="hidden" name="hidKigyoCd" value="<% = apFcZerKigyoCd %>">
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
		csChgSecondListValue(frmKensaku.selMeisaiList,frmKensaku.selKigyoList.selectedIndex,null,false,true,valChiku,txtChiku,cntChiku);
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
		csChgSecondListValue(frmKensaku.selMeisaiList,frmKensaku.selKigyoList.selectedIndex,null,false,true,valGyotai,txtGyotai,cntGyotai);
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
		xHTML = xHTML + "</select>"
		xHTML = xHTML + "</td>"
		xHTML = xHTML + "<td WIDTH='70px'  bgcolor='<% = SELL_TABLE_FIELD %>'>"
		xHTML = xHTML + "<input type='button' value='店舗検索' style='width:100%' name='btnTenpoSubWin' "
		xHTML = xHTML + "  onclick=asOpenTenpoSubWinS_multiChk()>"
		xHTML = xHTML + "</td>"		
		xHTML = xHTML + "</tr>"
		xHTML = xHTML + "</table>"
			
		divSentaku.innerHTML=xHTML;
		
		frmKensaku.hidSentakuKbn.value=xFlg;
		csChgSecondListValue(frmKensaku.selMeisaiList,frmKensaku.selKigyoList.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);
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
	
//店舗検索ｻﾌﾞｳｲﾝﾝﾄﾞｳOPEN	
function asOpenTenpoSubWinS_multiChk(){

	var jKigyoCd
	switch(Number(frmKensaku.selKigyoList.value)){
	case -99:
		jKigyoCd='';
		break;
	case 0:
		jKigyoCd=<%=apFcZerKigyoCd%>;
		break;
	default:
		jKigyoCd=frmKensaku.selKigyoList.value;
		break;
	}

	csOpenTenpoSubWinS_multiChk('frmKensaku.selMeisaiList',<%=apFcZerKigyoCd%>,'<%=apstrBaseDate%>',0,2,jKigyoCd,undefined,12)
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