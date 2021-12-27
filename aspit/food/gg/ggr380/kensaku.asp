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
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索画面を表示
'*  備考        :
'*  更新履歴    : 2011/04/07 Ver 001 版数を001とする  by oisi
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
    '■物流センター利用企業CD
    Const P_CON_BUTSURYU_KIGYO_CODE = "92005000"

	'■変数宣言
	Dim agintButsuCenCd				'物流ｾﾝﾀｰCD
	Dim agintDefButsuCenCd			'初期選択物流センターCD
	Dim agintDaibunruiCd			'大分類CD
	Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ
	Dim agstrSysDate				'ｼｽﾃﾑ日付
	Dim agstrSysDate2weeksAgo		'2週間前日付
	
	'SELECT用 - 物流センター
	Dim agstrButsuryuTbl()			'物流センター保存配列
	Dim agintButsuryuCnt			'物流センター保存件数
	Dim agstrButsuryuFlg            '戻り値
	'SELECT用 - 取扱商品グループ
	Dim agstrGroupTbl()				'取扱商品グループ保存配列
	Dim agintGroupCnt	    		'取扱商品グループ保存件数
	Dim agstrGroupFlg				'戻り値
	'SELECT用 - 仕入先
	Dim agstrShiiresakiTbl()		'仕入先保存配列
	Dim agintShiiresakiCnt			'仕入先保存件数
	Dim agstrShiiresakiFlg          '戻り値


%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">

<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/calender.js"></script>
<script Language="JavaScript">
<!--
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
	
window.onload=function() {
	afGetYoubi();
	asGetDefault();
}
window.onunload=function() {
	if (Win!=null){
		if (Win.closed==false){
			Win.close();
		}
	}
}
//検索条件をクッキー保存
function asSetDefault()
{
	var jValue
	csSetCookie("Taisho",$("#hidTaisho").val());
	csSetCookie("Shibori",$("#hidShibori").val());
	jValue = $("#txtJoken20").val();
	if (jValue=="") {jValue=" "}
	csSetCookie("Joken20",jValue);
	jValue = $("#txtJoken21").val();
	if (jValue=="") {jValue=" "}
	csSetCookie("Joken21",jValue);
	jValue = $("#txtJoken30").val();
	if (jValue=="") {jValue=" "}
	csSetCookie("Joken30",jValue);
	jValue = $("#txtJoken31").val();
	if (jValue=="") {jValue=" "}
	csSetCookie("Joken31",jValue);
	if ($("#rdoShibori4").attr("checked") == true) {
		if ($("#rdoJoken40").attr("checked") == true) {
			jValue = "0";
		} else {
			jValue = "1";
		}
	} else {
		jValue = " ";
	}
	$("#hidJoken4").val(jValue);
	csSetCookie("Joken4",jValue);
}
//デフォルト表示設定
function asGetDefault()
{
	var jValue
	//対象期間
	jValue = csGetCookie("Taisho");
	if (jValue=="" || jValue=="undefined"){jValue=1}
	if (jValue==0) {
		$("input[name=rdoTaisho]")[0].checked = true;
		$("#hidTaisho").val(0);
		asjChangeTaisho(0);
	} else {
		$("input[name=rdoTaisho]")[1].checked = true;
		$("#hidTaisho").val(1);
		asjChangeTaisho(1);
	}
	//絞込み条件
	jValue = csGetCookie("Shibori");
	if (jValue=="" || jValue=="undefined"){jValue=0}
	if (jValue==0) {
		$("input[name=rdoShibori]")[0].checked = true;
		$("#hidShibori").val(0);
		asjChangeShiboriJoken(0);
	} else if (jValue==1) {
		$("input[name=rdoShibori]")[1].checked = true;
		$("#hidShibori").val(1);
		asjChangeShiboriJoken(1);
	} else if (jValue==2) {
		$("input[name=rdoShibori]")[2].checked = true;
		$("#hidShibori").val(2);
		asjChangeShiboriJoken(2);
		//絞込み2
		jValue = csGetCookie("Joken20");
		if (jValue=="" || jValue=="undefined" || jValue==" "){$("#txtJoken20").val("")}
		else {$("#txtJoken20").val(jValue)};
		jValue = csGetCookie("Joken21");3
		if (jValue=="" || jValue=="undefined" || jValue==" "){$("#txtJoken21").val("")}
		else{$("#txtJoken21").val(jValue)};
	} else if (jValue==3) {
		$("input[name=rdoShibori]")[3].checked = true;
		$("#hidShibori").val(3);
		asjChangeShiboriJoken(3);
		//絞込み3
		jValue = csGetCookie("Joken30");
		if (jValue=="" || jValue=="undefined" || jValue==" "){$("#txtJoken30").val("")}
		else{$("#txtJoken30").val(jValue)};
		jValue = csGetCookie("Joken31");
		if (jValue=="" || jValue=="undefined" || jValue==" "){$("#txtJoken31").val("")}
		else{$("#txtJoken31").val(jValue)};
	} else if (jValue==4) {
		$("input[name=rdoShibori]")[4].checked = true;
		$("#hidShibori").val(4);
		asjChangeShiboriJoken(4);
		//絞込み4
		jValue = csGetCookie("Joken4");
		if (jValue=="" || jValue=="undefined" || jValue==" "){jValue=0}
		$("input[name=rdoJoken4]")[jValue].checked = true;
		$("#hidJoken4").val(jValue);
	}
	afGetYoubi();
}
//合算値チェック時の制御
function asjGassan(apKubun) {
	if (apKubun==0) {
		$("#chkGassan").val(0);
		$("#chkGassan")[0].checked = false;
		//改ページ条件(物流センター毎)を使用不可にする
		$("#chkJokenPage1")[0].disabled = true;
		//その他
		$(".target_disabled").removeAttr("disabled");
		$(".target_disabled").removeClass("txtDisabled");
		asjChangeShiboriJoken(0);
	} else {
		$("#chkGassan").val(1);
		$("#chkGassan")[0].checked = true;
		//絞込み条件を指定なしにする
		$("#rdoShibori0")[0].checked = true;
		//改ページ条件(物流センター毎)を使用可にする
		$("#chkJokenPage1")[0].disabled = false;
		//その他
		$(".target_disabled").attr("disabled", true);
		$(".target_disabled").addClass("txtDisabled");
		asjChangeShiboriJoken(0);
	}
}
//絞込条件変更
function asjChangeShiboriJoken(jValue) {
	$('#hidShibori').val(jValue);
	$(".target_disabled_JokenNashi").attr("disabled", true);
	$(".target_disabled_JokenNashi").addClass("txtDisabled");
	$(".target_disabled_JokenKankokusu").attr("disabled", true);
	$(".target_disabled_JokenKankokusu").addClass("txtDisabled");
	$(".target_disabled_JokenPercent").attr("disabled", true);
	$(".target_disabled_JokenPercent").addClass("txtDisabled");
	$(".target_disabled_JokenSuryo").attr("disabled", true);
	$(".target_disabled_JokenSuryo").addClass("txtDisabled");
	$(".target_disabled_JokenShoka").attr("disabled", true);
	$(".target_disabled_JokenShoka").addClass("txtDisabled");
	$("#calShoka").hide();
	$("#calShoka_disabled").show();
	
	if (jValue=="0") {
		$(".target_disabled_JokenNashi").removeAttr("disabled");
		$(".target_disabled_JokenNashi").removeClass("txtDisabled");
	} else if (jValue=="1") {
		$(".target_disabled_JokenKankokusu").removeAttr("disabled");
		$(".target_disabled_JokenKankokusu").removeClass("txtDisabled");
	} else if (jValue=="2") {
		$(".target_disabled_JokenPercent").removeAttr("disabled");
		$(".target_disabled_JokenPercent").removeClass("txtDisabled");
	} else if (jValue=="3") {
		$(".target_disabled_JokenSuryo").removeAttr("disabled");
		$(".target_disabled_JokenSuryo").removeClass("txtDisabled");
	} else if (jValue=="4") {
		$(".target_disabled_JokenShoka").removeAttr("disabled");
		$(".target_disabled_JokenShoka").removeClass("txtDisabled");
		$("#calShoka").show();
		$("#calShoka_disabled").hide();
	}
}
//大分類取得
function asReloadDaibunrui(jDbunrui) {
	var v = "0";
	for (i = 1; i < $("#selButsuryu")[0].length; i++) {
	    if ($("#selButsuryu")[0].options[i].selected) {
		v = v + "," + $("#selButsuryu")[0].options[i].value;
        }
    }
	// 現在選択中の物流ｾﾝﾀｰCDを設定。大分類CDは強制的に選択なし
	frmDaibunrui.hidButuCd.value = v;
	//入力値が無い場合は選択無し
	if (jDbunrui==''){
		frmDaibunrui.hidDaibunruiCd.value = 0;
	//支店CDが入力されていたら、入力値を与える
	} else {
		frmDaibunrui.hidDaibunrui.value = jDbunrui;
	}

	frmDaibunrui.submit();
}
//iframeのselectboxの可視・不可視の設定
function asIfraSelectDisplay(vStyle){
	document.ifradaibunrui.frmDbr.selDaibunrui.style.display = vStyle;
}
//Calender表示後の関数
function asCalenderAfterFunc(){
	//afGetYoubi();
	asIfraSelectDisplay('inline');
}
//CalenderCloseButtonｸﾘｯｸ処理
function asLoadCalender(){
	$('.CalenderClose').click(function(){
		asIfraSelectDisplay('inline');
	});
}
function asjClearJoken() {
	//条件を指定なしにする
	$("#rdoShibori0")[0].checked=true;
	//入力項目をクリア
	$(".ClearTarget").val('');
	var d = new Date();
	$("#Shoka_Year").val(d.getFullYear());
	$("#Shoka_Month").val(cfRight("0"+(d.getMonth()+1),2));
	$("#Shoka_Day").val(cfRight("0"+d.getDate(),2));
	$("#rdoJoken40")[0].checked=true;
	asjChangeShiboriJoken(0);
}

-->
</script>

</head>

<%

	Call csGetCookie
	Call csSetCookie
	
	'主処理
	Call asMain()

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/07 Rev 11.4.7 新規作成  by oisi
'************************************************************************
	
	'日付ﾃﾞｰﾀ取得
	If Not afGetHiduke() Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'検索条件の物流センターﾃﾞｰﾀ取得
	If Not afGetButsuryuCenter() Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'検索条件の仕入先ﾃﾞｰﾀ取得
	If Not afGetShiiresaki() Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'検索条件の取扱商品グループﾃﾞｰﾀ取得
	If Not afGetGroup() Then
		Call asErrorHTML
		Exit Sub
	End If
	
	Call asMakeMonth
	
	'HTML作成
	Call asMakeHTML
	
End Sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/07 Rev 11.4.7 新規作成  by oisi
'************************************************************************
    
    afGetHiduke = false
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	agstrSysDate2weeksAgo = CStr(Dateadd("d",-14,agstrSysDate))
	
	afGetHiduke = true

End function
%>

<%
function afGetButsuryuCenter()
'************************************************************************
'*  関数名　　: function afGetButsuryuCenter()
'*  版数　　　: 001
'*  機能概要　: 検索条件の物流センターﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/07 Rev 11.4.7 新規作成  by oisi
'*            : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
	Dim apstrSql		'SQL文

	afGetButsuryuCenter = false
	
	If (CStr(Session("Wk_ComType")) = CStr(CON_SIIRE)) And (CStr(Session("wk_BrcCD")) <> "0") Then
		'仕入先で営業所選択ありの場合
		'初期選択物流センターCDを取得
		'デフォルト選択のためM_物流ｾﾝﾀｰ営業所店舗関連→M_物流ｾﾝﾀｰ営業所関連
		apstrSql = ""
		apstrSql = apstrSql & " SELECT "
		apstrSql = apstrSql & "		 Right('0000' + Convert(varchar,M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD),4) + Right('00000000' + Convert(varchar,M_物流ｾﾝﾀｰ.仕入先CD),8) AS 物流ｾﾝﾀｰCD "
		apstrSql = apstrSql & "		,M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰ名称 "
		apstrSql = apstrSql & " FROM M_物流ｾﾝﾀｰ営業所関連 "
		apstrSql = apstrSql & "	LEFT JOIN M_物流ｾﾝﾀｰ "
		apstrSql = apstrSql & "	ON  M_物流ｾﾝﾀｰ営業所関連.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD "
		apstrSql = apstrSql & "	AND M_物流ｾﾝﾀｰ営業所関連.仕入先CD = M_物流ｾﾝﾀｰ.仕入先CD "
		apstrSql = apstrSql & " WHERE (1=1) "
		apstrSql = apstrSql & " AND M_物流ｾﾝﾀｰ営業所関連.仕入先CD = " & CStr(Session("wk_ComCD"))
		apstrSql = apstrSql & " AND 営業所CD = " & CStr(Session("wk_BrcCD"))
		apstrSql = apstrSql & " GROUP BY M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD,M_物流ｾﾝﾀｰ.仕入先CD,M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰ名称 "
		apstrSql = apstrSql & " ORDER BY M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD,M_物流ｾﾝﾀｰ.仕入先CD "
		'SQL実行
		agstrButsuryuFlg = cfMkArraySearchData(apstrSql,agintButsuryuCnt,agstrButsuryuTbl,true)
		select case agstrButsuryuFlg
			case SQL_NG
				agintError = SQL_NG
				call csOutputLogTxt(Err.Number,"afGetButsuryuCenter(kensaku.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", "ggf370")
				exit function
			case SQL_DATA_NONE
				agintError = 6
				exit function
				agintDefButsuCenCd = "NOSELECT"
			case SQL_SUCCESS
				agintDefButsuCenCd =  agstrButsuryuTbl(0,0)
		end select
	Else
		agintDefButsuCenCd = "NOSELECT"
	End If
	
	'物流センターﾏｽﾀからﾃﾞｰﾀ取得
	apstrSql = ""
	apstrSql = apstrSql & " SELECT "
	apstrSql = apstrSql & "		 Right('0000' + Convert(varchar,M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD),4) + Right('00000000' + Convert(varchar,M_物流ｾﾝﾀｰ.仕入先CD),8) AS 物流ｾﾝﾀｰCD "
	apstrSql = apstrSql & "		,M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰ名称 "
	apstrSql = apstrSql & " FROM M_物流ｾﾝﾀｰ営業所店舗関連 "
	apstrSql = apstrSql & "	LEFT JOIN M_物流ｾﾝﾀｰ "
	apstrSql = apstrSql & "	ON  M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD "
	apstrSql = apstrSql & "	AND M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = M_物流ｾﾝﾀｰ.仕入先CD "
	apstrSql = apstrSql & " WHERE (1=1) "
	
 	If CStr(Session("Wk_ComType")) = CStr(CON_SIIRE) then
		'仕入先ログイン時
		apstrSql = apstrSql & " AND M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = " & CStr(Session("wk_ComCD"))
		'営業所選択ありの場合
		'if CStr(Session("wk_BrcCD")) <> 0 then
		'	apstrSql = apstrSql & " AND 営業所CD = " & CStr(Session("wk_BrcCD"))
	 	'end if
 	Else
		'企業ログイン時
        If CStr(Session("wk_ComCD")) = P_CON_BUTSURYU_KIGYO_CODE Then
            apstrSql = apstrSql & " AND 企業CD IN (SELECT DISTINCT 新企業CD "
            apstrSql = apstrSql & "                  FROM MNT_物流ｾﾝﾀｰ利用企業CD切替 WITH(NOLOCK) "
            apstrSql = apstrSql & "               ) "
        Else
            apstrSql = apstrSql & " AND 企業CD = " & CStr(Session("wk_ComCD"))
        End If
	End If
	apstrSql = apstrSql & " GROUP BY M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD,M_物流ｾﾝﾀｰ.仕入先CD,M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰ名称 "
	apstrSql = apstrSql & " ORDER BY M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD,M_物流ｾﾝﾀｰ.仕入先CD "
	'SQL実行
	agstrButsuryuFlg = cfMkArraySearchData(apstrSql,agintButsuryuCnt,agstrButsuryuTbl,true)
	select case agstrButsuryuFlg
		case SQL_NG
			agintError = SQL_NG
			call csOutputLogTxt(Err.Number,"afGetButsuryuCenter(kensaku.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", "ggf370")
			exit function
		case SQL_DATA_NONE
			agintError = 6
			exit function
	end select

	afGetButsuryuCenter = true

End function
%>

<%
function afGetShiiresaki()
'************************************************************************
'*  関数名　　: function afGetShiiresaki() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の仕入先ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/07 Rev 11.4.7 新規作成  by oisi
'*            : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
	Dim xSql

	afGetShiiresaki = False
		
	'企業仕入先ﾏｽﾀ、小口仕入先ﾏｽﾀからﾃﾞｰﾀ取得
	xSql = ""
	xSql = xSql & "SELECT '0' + Right('00000000' + Convert(varchar,仕入先CD),8) AS 仕入先CD"
	xSql = xSql & "     , 仕入先略称"
	xSql = xSql & "  FROM M_企業仕入先"
 	if CStr(Session("Wk_ComType")) = CStr(CON_SIIRE) then
		'仕入先ログイン時
		xSql = xSql & " WHERE 仕入先CD <> " & CStr(Session("wk_ComCD"))
		xSql = xSql & "   AND 企業CD IN (SELECT 企業CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 仕入先CD = " & CStr(Session("wk_ComCD")) & ") "
 	else
		'企業ログイン時
		xSql = xSql & " WHERE 企業CD = " & CStr(Session("wk_ComCD"))
		If CStr(Session("wk_ComCD")) = P_CON_BUTSURYU_KIGYO_CODE Then
			xSql = xSql & "   AND 仕入先CD NOT IN ( SELECT 仕入先CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 企業CD IN (SELECT DISTINCT 新企業CD "
			xSql = xSql & "                                                                                          FROM MNT_物流ｾﾝﾀｰ利用企業CD切替 WITH(NOLOCK) "
			xSql = xSql & "                                                                                       ) "
			xSql = xSql & "                       ) "
		Else
			xSql = xSql & "   AND 仕入先CD NOT IN ( SELECT 仕入先CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 企業CD = " & CStr(Session("wk_ComCD")) & ") "
		End If
	end if
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT '1' + Right('00000000' + Convert(varchar,小口仕入先CD),8) AS 仕入先CD"
	xSql = xSql & "     , 小口仕入先名称 AS 仕入先略称"
	xSql = xSql & "  FROM M_小口仕入先"
 	if CStr(Session("Wk_ComType")) = CStr(CON_SIIRE) then
		'仕入先ログイン時
		xSql = xSql & " WHERE 小口仕入先CD <> " & CStr(Session("wk_ComCD"))
		xSql = xSql & "   AND 企業CD IN (SELECT 企業CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 仕入先CD = " & CStr(Session("wk_ComCD")) & ")"
 	else
		'企業ログイン時
		xSql = xSql & " WHERE 企業CD = " & CStr(Session("wk_ComCD"))
		If CStr(Session("wk_ComCD")) = P_CON_BUTSURYU_KIGYO_CODE Then
			xSql = xSql & "   AND 小口仕入先CD NOT IN ( SELECT 仕入先CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 企業CD IN (SELECT DISTINCT 新企業CD "
			xSql = xSql & "                                                                                              FROM MNT_物流ｾﾝﾀｰ利用企業CD切替 WITH(NOLOCK) "
			xSql = xSql & "                                                                                           ) "
			xSql = xSql & "                           ) "
		Else
			xSql = xSql & "   AND 小口仕入先CD NOT IN ( SELECT 仕入先CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 企業CD = " & CStr(Session("wk_ComCD")) & ") "
		End If
	end if
	xSql = xSql & " ORDER BY 1 "
	'SQL実行
	agstrShiiresakiFlg = cfMkArraySearchData(xSql, agintShiiresakiCnt, agstrShiiresakiTbl, True)
	Select Case agstrShiiresakiFlg
		Case SQL_NG
			agintError = SQL_NG
			Call csOutputLogTxt(Err.Number,"afGetShiiresaki(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error", "ggr380")
			Exit Function
		Case SQL_DATA_NONE
			agintError = 3
			Exit Function
	End Select
	
	'正常終了
	afGetShiiresaki = True

End Function
%>

<%
function afGetGroup()
'************************************************************************
'*  関数名　　: function afGetGroup() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の取扱商品グループﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/30 Rev 11.6.30 新規作成  by oisi
'*            : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
	Dim xSql

	afGetGroup = False
	
	'仕分ｸﾞﾙｰﾌﾟﾏｽﾀからﾃﾞｰﾀ取得
	xSql = ""
	xSql = xSql & "SELECT 'NOSELECT' AS CD"
	xSql = xSql & "     , '選択なし' AS 名称"
	xSql = xSql & "     , 0 AS 表示順1"
	xSql = xSql & "     , 0 AS 表示順2"
	xSql = xSql & "     , 0 AS 表示順3"
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT RIGHT('0000' + CONVERT(VARCHAR,M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD),4) "
	xSql = xSql & "       + RIGHT('00000000' + CONVERT(VARCHAR,M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰ仕入先CD),8) "
	xSql = xSql & "       + RIGHT('0000' + CONVERT(VARCHAR,M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟCD),4) AS CD"
	xSql = xSql & "     , M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟ名称 AS 名称"
	xSql = xSql & "     , 1 AS 表示順1"
	xSql = xSql & "     , CASE WHEN M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD = 0 THEN 1 ELSE 0 END AS 表示順2"
	xSql = xSql & "     , M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟCD AS 表示順3"
	xSql = xSql & "  FROM M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫 "
	xSql = xSql & "	INNER JOIN"
 	If CStr(Session("Wk_ComType")) = CStr(CON_SIIRE) Then
		xSql = xSql & "	      (SELECT *"
		xSql = xSql & "	         FROM M_物流ｾﾝﾀｰ営業所関連"
		'仕入先ログイン時
		xSql = xSql & " WHERE M_物流ｾﾝﾀｰ営業所関連.仕入先CD = " & CStr(Session("wk_ComCD"))
		If CStr(Session("wk_BrcCD")) <> 0 And agintDefButsuCenCd <> "NOSELECT" Then
			'営業所選択あり
			xSql = xSql & "   AND M_物流ｾﾝﾀｰ営業所関連.営業所CD = " & CStr(Session("wk_BrcCD"))
	 	End If
 	Else
		'企業ログイン時
		xSql = xSql & "	      (SELECT *"
		xSql = xSql & "	         FROM M_物流ｾﾝﾀｰ営業所店舗関連"
		If CStr(Session("wk_ComCD")) = P_CON_BUTSURYU_KIGYO_CODE Then
			xSql = xSql & " WHERE M_物流ｾﾝﾀｰ営業所店舗関連.企業CD IN (SELECT DISTINCT 新企業CD "
			xSql = xSql & "                                             FROM MNT_物流ｾﾝﾀｰ利用企業CD切替 WITH(NOLOCK) "
			xSql = xSql & "                                          ) "
		Else
			xSql = xSql & " WHERE M_物流ｾﾝﾀｰ営業所店舗関連.企業CD = " & CStr(Session("wk_ComCD"))
		End If
	End If
	xSql = xSql & "       ) M_物流ｾﾝﾀｰ営業所店舗関連 "
	xSql = xSql & "	   ON ( M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD = 0"
	If CStr(Session("Wk_ComType")) = CStr(CON_SIIRE) And CStr(Session("wk_BrcCD")) <> 0 And agintDefButsuCenCd <> "NOSELECT" Then
		xSql = xSql & "        OR M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD"
	End If
	xSql = xSql & "       )"
	xSql = xSql & "   AND M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰ仕入先CD = M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       表示順1"
	If CStr(Session("Wk_ComType")) = CStr(CON_SIIRE) And CStr(Session("wk_BrcCD")) <> 0 And agintDefButsuCenCd <> "NOSELECT" Then
		xSql = xSql & "     , 表示順2"
	End If
	xSql = xSql & "     , 表示順3"
	'SQL実行
	agstrGroupFlg = cfMkArraySearchData(xSql, agintGroupCnt, agstrGroupTbl, True)
	Select Case agstrGroupFlg
		Case SQL_NG
			agintError = SQL_NG
			Call csOutputLogTxt(Err.Number,"afGetGroup(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error", "ggr380")
			Exit Function
	End Select
	
	'正常終了
	afGetGroup = True
	
End Function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名      : Sub asMakeHTML() 
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2011/04/07 Rev 11.4.7 新規作成  by oisi
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
Dim xIdx
%>
<!--HTML本文開始-->
<body>

<%'*****カレンダーページ*******************************************%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();asIfraSelectDisplay('inline');">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="z-index:3;position:absolute; top:0px; left:0px; background-color:white; width:350px; display:none;">
</div>

<div id="divMeisai" style="width: 700px; margin: 0 auto;">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false">
		<label style="font-size:100%;font-weight:bold;">■出力条件指定</label>
		<!--検索条件ヘッダ-->
		<table ALIGN="center" WIDTH="700px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		<colgroup>
			<col width="110px">
			<col width="490px">
			<col width="100px">
		</colgroup>
		<%'対象期間%>
		<tr HEIGHT="23px">
			<td bgcolor="<% = GG_TABLE_TITLE %>" rowspan="2">
				<font color="white">対象期間</font>
			</td>
			<td HEIGHT="23px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="1">
				<input type="radio" id="rdoTaisho0" name="rdoTaisho" value="0" onclick="asjChangeTaisho(this.value);">
					<label for="rdoTaisho0">月指定</label>
				</input>
				<input type="radio" id="rdoTaisho1" name="rdoTaisho" value="1" onclick="asjChangeTaisho(this.value);" checked>
					<label for="rdoTaisho1">日指定</label>
				</input>
				<input type="hidden" id="hidTaisho" name="hidTaisho">
			</td>
			<td nowrap align="center" bgcolor="<% = GG_TABLE_FIELD %>">
				<input type="button" value="入力リセット" style="WIDTH: 100px" id="reset1" name="btnReset"
					onclick="asjGassan(0);asReloadDaibunrui(0);reset();asGetDefault();">
			</td>
		</tr>
		<tr>
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
				<select id="Taisho_Year" name="Taisho_Year" onchange="afGetTaishoYoubi();">
				<%For xIdx = 0 To 3%>
					<option <%If CStr(Clng(Left(agstrSysDate,4))+xIdx-2)=Left(agstrSysDate2weeksAgo,4) Then Response.Write "selected"%>
						value="<%=CStr(Clng(Left(agstrSysDate,4))+xIdx-2)%>"><%=CStr(Clng(Left(agstrSysDate,4))+xIdx-2)%></option>
				<%Next%>
				</select>年
				<select id="Taisho_Month" name="Taisho_Month" onchange="afGetTaishoYoubi();">
				<%For xIdx = 1 To 12%>
					<option <%If Right("0" & CStr(xIdx),2)=Mid(agstrSysDate2weeksAgo,6,2) Then Response.Write "selected"%>
						value="<%=Right("0" & CStr(xIdx),2)%>"><%=xIdx%></option>
				<%Next%>
				</select>月
				<span class="spnTaisho">
				<select id="Taisho_Day" name="Taisho_Day" onchange="afGetTaishoYoubi();">
				<%For xIdx = 1 To 31%>
					<option <%If Right("0" & CStr(xIdx),2)=Mid(agstrSysDate2weeksAgo,9,2) Then Response.Write "selected"%>
						value="<%=Right("0" & CStr(xIdx),2)%>"><%=xIdx%></option>
				<%Next%>
					日
				</select>
				<label nowrap bgcolor="<% = GG_TABLE_FIELD %>" id="Taisho_Youbi" name="Taisho_Youbi" style="width:2em;">　</label>
				<label nowrap bgcolor="<% = GG_TABLE_FIELD %>" id="Taisho_Calender" name="Taisho_Calender">
				<img src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します" WIDTH="15" HEIGHT="14"
				 onclick="csSetCalender('Taisho_Year','Taisho_Month','Taisho_Day','対象日',null,afGetTaishoYoubi,
					'<%=Clng(Left(agstrSysDate2weeksAgo,4))-2%>','<%=Clng(Left(agstrSysDate2weeksAgo,4))+1%>',10,200);
					csSetCloseCalender(asCalenderAfterFunc);
					asIfraSelectDisplay('none');asLoadCalender();">　～ 1か月
				</label>
				</span>
			</td>
		</tr>
		<%'物流センター名%>
		<tr HEIGHT="23px">
			<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
				<font color="white">物流センター名</font></td>
			<td bgcolor="<% = GG_TABLE_FIELD %>" colspan="1">
				<select class="target_disabled" id="selButsuryu" name="selButsuryu" style="WIDTH: 100%" size="5" multiple>
					<%call csMakeList(agstrButsuryuTbl,0,1,agintDefButsuCenCd,true,agintButsuryuCnt)%>
				</select>
			</td>
			<td HEIGHT="23px" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
				<input type="checkbox" id="chkGassan" name="chkGassan" value="0"
					onclick="if(this.value==0){this.value=1}else{this.value=0};asjGassan(this.value);">
					<label for="chkGassan">合算値表示</label>
				</input>
			</td>
		</tr>
		<%'基準日%>
		<tr HEIGHT="23px">
			<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
				<font color="white">基準日</font>
			</td>
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
				<select id="Kijun_Year" name="Kijun_Year" onchange="afGetKijunYoubi();">
				<%For xIdx = 0 To 3%>
					<option <%If CStr(Clng(Left(agstrSysDate,4))+xIdx-2)=Left(agstrSysDate,4) Then Response.Write "selected"%>
						value="<%=CStr(Clng(Left(agstrSysDate,4))+xIdx-2)%>"><%=CStr(Clng(Left(agstrSysDate,4))+xIdx-2)%></option>
				<%Next%>
				</select>年
				<select id="Kijun_Month" name="Kijun_Month" onchange="afGetKijunYoubi();">
				<%For xIdx = 1 To 12%>
					<option <%If Right("0" & CStr(xIdx),2)=Mid(agstrSysDate,6,2) Then Response.Write "selected"%>
						value="<%=Right("0" & CStr(xIdx),2)%>"><%=xIdx%></option>
				<%Next%>
				</select>月
				<select id="Kijun_Day" name="Kijun_Day" onchange="afGetKijunYoubi();">
				<%For xIdx = 1 To 31%>
					<option <%If Right("0" & CStr(xIdx),2)=Mid(agstrSysDate,9,2) Then Response.Write "selected"%>
						value="<%=Right("0" & CStr(xIdx),2)%>"><%=xIdx%></option>
				<%Next%>
				</select>日
				<label nowrap bgcolor="<% = GG_TABLE_FIELD %>" id="Kijun_Youbi" name="Kijun_Youbi" style="width:2em;">　</label>
				<img src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します" WIDTH="15" HEIGHT="14"
				 onclick="csSetCalender('Kijun_Year','Kijun_Month','Kijun_Day','基準日',null,afGetKijunYoubi,
					'<%=Clng(Left(agstrSysDate,4))-2%>','<%=Clng(Left(agstrSysDate,4))+1%>',100,200);
					csSetCloseCalender(asCalenderAfterFunc);
					asIfraSelectDisplay('none');asLoadCalender();">
			</td>
		</tr>
		<%'取扱商品グループ%>
		<tr HEIGHT="23px">
			<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
				<font color="white">取扱商品ｸﾞﾙｰﾌﾟ</font></td>
			<td bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
			<select name="selGroup" style="WIDTH: 100%">
				<%call csMakeList(agstrGroupTbl,0,1,null,false,agintGroupCnt)%>
			</select></td>
		</tr>
		<%'仕入先名%>
		<tr HEIGHT="23px">
			<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
				<font color="white">仕入先名</font></td>
			<td bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
			<select name="selShiiresaki" style="WIDTH: 100%">
				<%call csMakeList(agstrShiiresakiTbl,0,1,null,true,agintShiiresakiCnt)%>
			</select></td>
		</tr>
		<%'大分類名%>
		<tr HEIGHT="23px">
			<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
				<font color="white">大分類名</font></td>
			<td bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
				<iframe src="./iframe_daibunrui.asp?hidButuCd=<%=agintButsuCenCd%>&hidDaibunruiCd=<%=agintDaibunruiCd%>"
					name="ifradaibunrui" height="75px" width="450px" scrolling="no" frameborder="0" align="top">
				</iframe>
			</td>
		</tr>
		<%'食材ｺｰﾄﾞ%>
		<tr height="23px">
			<td nowrap BGCOLOR="<% =GG_TABLE_TITLE %>" nowrap>
				<font color="white">食材コード</font>
			</td>
			<td nowrap colspan="2" BGCOLOR="<% =GG_TABLE_FIELD %>">
				<input type="text" name="txtSyokuzaiCdFrom" style="width:130px;text-align:right;ime-mode:disabled;" maxlength="13">～
				<input type="text" name="txtSyokuzaiCdTo" style="width:130px;text-align:right;ime-mode:disabled;" maxlength="13">
			</td>
		</tr>
		<%'食材名%>
		<tr height="23px">
			<td nowrap BGCOLOR="<% =GG_TABLE_TITLE %>" nowrap>
				<font color="white">食材名</font>
			</td>
			<td nowrap colspan="2" BGCOLOR="<% =GG_TABLE_FIELD %>">
				＊<input type="text" name="txtSyokuzaiName" style="width:400px" maxlength="50">＊
			</td>
		</tr>
		<%'絞り込み条件%>
		<tr HEIGHT="23px">
			<td bgcolor="<% = GG_TABLE_TITLE %>" rowspan="4">
				<font color="white">要確認食材<br>絞り込み条件</font>
				<input type="button" class="target_disabled" value="条件クリア" alt="条件クリア" style="WIDTH: 100px" id="btnClearJoken" name="btnClearJoken"
					onclick="asjClearJoken();">
			</td>
			<td nowrap HEIGHT="23px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
				<input type="radio" id="rdoShibori0" name="rdoShibori" value="0" onclick="asjChangeShiboriJoken(this.value);" checked>
					<label for="rdoShibori0" class="target_disabled target_disabled_JokenNashi">指定なし</label>
				</input>
			</td>
		</tr>
		<tr>
			<td nowrap class="target_disabled" HEIGHT="23px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
				<input type="radio" id="rdoShibori1" name="rdoShibori" value="1" onclick="asjChangeShiboriJoken(this.value);">
					<label for="rdoShibori1" class="target_disabled target_disabled_JokenKankokusu">基準日時点で発注勧告数を割る食材のみ表示</label>
				</input>
			</td>
		</tr>
		<input type="hidden" id="rdoShibori2" name="rdoShibori" value="2">
		<!--
		<tr>
			<td nowrap class="target_disabled" HEIGHT="23px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
				<input type="radio" id="rdoShibori2" name="rdoShibori" value="2" onclick="asjChangeShiboriJoken(this.value);">
					<label for="rdoShibori2" class="target_disabled target_disabled_JokenPercent">
						基準日を含む過去
						<input type="text" class="target_disabled ClearTarget target_disabled_JokenPercent" id="txtJoken20" name="txtJoken2" maxlength="2"
							style="width:2em;text-align:right;ime-mode:disabled;"></input>
						日間の平均出荷数が全体の平均出荷数の
						<input type="text" class="target_disabled ClearTarget target_disabled_JokenPercent" id="txtJoken21" name="txtJoken2" maxlength="3"
							style="width:2em;text-align:right;ime-mode:disabled;"></input>
						％以下の食材のみ表示
					</label>
				</input>
			</td>
		</tr>
		-->
		<tr>
			<td nowrap class="target_disabled" HEIGHT="23px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
				<input type="radio" id="rdoShibori3" name="rdoShibori" value="3" onclick="asjChangeShiboriJoken(this.value);">
					<label for="rdoShibori3" class="target_disabled ClearTarget target_disabled_JokenSuryo">
						基準日を含む過去
						<input type="text" class="target_disabled ClearTarget target_disabled_JokenSuryo" id="txtJoken30" name="txtJoken3" maxlength="2"
							style="width:2em;text-align:right;ime-mode:disabled;"></input>
						日間の平均出荷数が
						<input type="text" class="target_disabled ClearTarget target_disabled_JokenSuryo" id="txtJoken31" name="txtJoken3" maxlength="4"
							style="width:3em;text-align:right;ime-mode:disabled;"></input>
						以下の食材のみ表示
					</label>
				</input>
			</td>
		</tr>
		<tr>
			<td nowrap class="target_disabled" HEIGHT="23px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
				<input type="radio" id="rdoShibori4" name="rdoShibori" value="4" onclick="asjChangeShiboriJoken(this.value);">
					<label id="lblShoka" for="rdoShibori4" class="target_disabled_JokenShoka">
						消化日が
						<select id="Shoka_Year" name="Shoka_Year" onchange="afGetShokaYoubi();">
						<%For xIdx = 0 To 1%>
							<option <%If CStr(Clng(Left(agstrSysDate,4))+xIdx-1)=Left(agstrSysDate,4) Then Response.Write "selected"%>
								value="<%=CStr(Clng(Left(agstrSysDate,4))+xIdx-1)%>"><%=CStr(Clng(Left(agstrSysDate,4))+xIdx-1)%></option>
						<%Next%>
						</select>年
						<select id="Shoka_Month" name="Shoka_Month" onchange="afGetShokaYoubi();">
						<%For xIdx = 1 To 12%>
							<option <%If Right("0" & CStr(xIdx),2)=Mid(agstrSysDate,6,2) Then Response.Write "selected"%>
								value="<%=Right("0" & CStr(xIdx),2)%>"><%=xIdx%></option>
						<%Next%>
						</select>月
						<select id="Shoka_Day" name="Shoka_Day" onchange="afGetShokaYoubi();">
						<%For xIdx = 1 To 31%>
							<option <%If Right("0" & CStr(xIdx),2)=Mid(agstrSysDate,9,2) Then Response.Write "selected"%>
								value="<%=Right("0" & CStr(xIdx),2)%>"><%=xIdx%></option>
						<%Next%>
						</select>日
						<label nowrap bgcolor="<% = GG_TABLE_FIELD %>" id="Shoka_Youbi" name="Shoka_Youbi" style="width:2em;">　</label>
						<img src="../images/calender.gif" id="calShoka" valign="middle" class="point imgCalender target_disabled" alt="カレンダーを表示します" WIDTH="15" HEIGHT="14"
						 onclick="csSetCalender('Shoka_Year','Shoka_Month','Shoka_Day','消化日',null,afGetShokaYoubi,
							'<%=Clng(Left(agstrSysDate,4))-1%>','<%=Clng(Left(agstrSysDate,4))%>',200,200);
							csSetCloseCalender(asCalenderAfterFunc);
							asIfraSelectDisplay('none');asLoadCalender();" style="display:none;">
						<img src="../images/calender_disabled.gif" id="calShoka_disabled" valign="middle" class="imgCalender" WIDTH="15" HEIGHT="14" style="cursor:default;">
						(
						<input type="radio" id="rdoJoken40" name="rdoJoken4" value="0"
							onfocus="$('#hidJoken4').val(this.value);" checked>
							<label for="rdoJoken40">以前</label>
						</input>
						<input type="radio" id="rdoJoken41" name="rdoJoken4" value="1"
							onfocus="$('#hidJoken4').val(this.value);">
							<label for="rdoJoken41">以降</label>
						</input>
						)の食材のみ表示
						<input type="hidden" id="hidJoken4" name="hidJoken4">
					</label>
				</input>
			</td>
			<input type="hidden" id="hidShibori" name="hidShibori">
		</tr>
		<%'出荷予測反映設定%>
		<tr HEIGHT="23px">
			<td nowrap bgcolor="<% = GG_TABLE_TITLE %>">
				<font color="white">出荷予測反映設定</font>
			</td>
			<td nowrap HEIGHT="23px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
				<select id="selShukkayosoku" name="selShukkayosoku">
					<option value="0">当日</option>
					<option value="1">翌日</option>
					<option value="2">2日後</option>
					<option value="3">3日後</option>
					<option value="4">4日後</option>
					<option value="5">5日後</option>
					<option value="6">6日後</option>
					<option value="7">7日後</option>
				</select>
				<label for="chkJokenHyoji">以降の出荷数に出荷予測数を反映する</label>
			</td>
		</tr>
		<%'改ページ条件%>
		<tr HEIGHT="23px">
			<td bgcolor="<% = GG_TABLE_TITLE %>">
				<font color="white">改ページ条件</font>
			</td>
			<td nowrap HEIGHT="23px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
				<input type="checkbox" id="chkJokenPage0" name="chkJokenPage0" value="0">
					<label for="chkJokenPage0">食材単位で改ページ</label>
				</input>
				<input type="checkbox" id="chkJokenPage1" name="chkJokenPage1" value="0" disabled>
					<label for="chkJokenPage1">物流センター単位で改ページ</label>
				</input>
			</td>
		</tr>
		</table>
		<div style="margin:10px 0 0 0; text-align: center;">
			<input type="button" value="プレビュー" alt="プレビュー" style="WIDTH: 100px;" id="btnPreview" name="btnRunBatch" onclick="if(afChkPreview()){afPreview();}">
			&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			<input type="button" class="target_disabled" value="CSVダウンロード" alt="CSVダウンロード" style="WIDTH: 100px;" id="btnDownload" name="btnRunBatch" onclick="if(afChkPreview()){afDownload();}">
		</div>
		<input type="hidden" name="hidKigyoCd" value="<% = CStr(Session("wk_ComCD")) %>">
		<input type="hidden" name="hidDaibunruiCd" value="<%=agintDaibunruiCd%>">
		<input type="hidden" id="hidTaishoLimit" name="hidTaishoLimit" value="<%=Replace(Left(CStr(DateAdd("m",1,agstrSysDate)),8) & "01","/","")%>">
	</form>
	<form name="frmDaibunrui" action="iframe_daibunrui.asp" method="post" target="ifradaibunrui" onsubmit="return false;">
		<input type="hidden" name="hidButuCd">
		<input type="hidden" name="hidDaibunruiCd" value="<%=agintDaibunruiCd%>">
	</form>
</div>

</body>
</html>
<%
End Sub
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
'*  更新履歴　: 2011/04/07 Rev 11.4.7 新規作成  by oisi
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

<%
Sub asMakeMonth()
'************************************************************************
'*  関数名　　: Sub asMakeMonth() 
'*  版数　　　: 001
'*  機能概要　: 日付HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/07 Rev 11.4.7 新規作成  by oisi
'************************************************************************
%>
<script Language="JavaScript">
<!--
<%
	Call csFuncIsBlank
	Call csFuncIsCode
	Call csFuncChkSyokuzaiCd
%>
function afNumChk(pObj)
{
	if (csFuncIsCode(pObj,0)==false) {
		return false;
	}
	return true;
}
var agstrSysDate = "" + <%=left(agstrSysDate,4)%> + <%=mid(agstrSysDate,6,2)%> + <%=right(agstrSysDate,2)%>;

//曜日名表示
function afGetYoubi(){
	afGetTaishoYoubi();
	afGetKijunYoubi();
	afGetShokaYoubi();
}
function asjChangeTaisho(pValue)
{
	if (pValue==0) {
		$("#hidTaisho").val(0);
		//$("#Taisho_Day").hide();
		//$("#Taisho_Youbi").hide();
		//$("#Taisho_Calender").hide();
		$(".spnTaisho").hide();
		$("#Taisho_Year").val("<%=Left(agstrSysDate,4)%>");
		$("#Taisho_Month").val("<%=Mid(agstrSysDate,6,2)%>");
	} else {
		$("#hidTaisho").val(1);
		//$("#Taisho_Day").show();
		//$("#Taisho_Youbi").show();
		//$("#Taisho_Calender").show();
		$(".spnTaisho").show();
		$("#Taisho_Year").val("<%=Left(agstrSysDate2weeksAgo,4)%>");
		$("#Taisho_Month").val("<%=Mid(agstrSysDate2weeksAgo,6,2)%>");
		$("#Taisho_Day").val("<%=Right(agstrSysDate2weeksAgo,2)%>");
	}
	afGetTaishoYoubi();
}
function afGetTaishoYoubi()
{
	if ($("#rdoTaisho1")[0].checked==true) {
		<% csGetDayname "document.frmKensaku.Taisho_Year", _
						"document.frmKensaku.Taisho_Month", _
						"document.frmKensaku.Taisho_Day","Taisho_Youbi" %>
	}
	return true;
}
function afGetKijunYoubi()
{
	<% csGetDayname "document.frmKensaku.Kijun_Year", _
					"document.frmKensaku.Kijun_Month", _
					"document.frmKensaku.Kijun_Day","Kijun_Youbi" %>
	return true;
}
function afGetShokaYoubi()
{
	<% csGetDayname "document.frmKensaku.Shoka_Year", _
					"document.frmKensaku.Shoka_Month", _
					"document.frmKensaku.Shoka_Day","Shoka_Youbi" %>
	return true;
}
//カレンダー表示
function afCalender()
{
	return true;
}

//対象年月日妥当チェック
function afTaishobiChk()
{
	if ($("#hidTaisho").val()=="0") {return true;}
		<% csChkDate "frmKensaku.Taisho_Year", "frmKensaku.Taisho_Month", "frmKensaku.Taisho_Day" %>
	return true;
}
function afKijunbiChk()
{
	<% csChkDate "frmKensaku.Kijun_Year", "frmKensaku.Kijun_Month", "frmKensaku.Kijun_Day" %>
	return true;
}
function afShokabiChk()
{
	<% csChkDate "frmKensaku.Shoka_Year", "frmKensaku.Shoka_Month", "frmKensaku.Shoka_Day" %>
	return true;
}

//入力チェック処理
function afChkPreview()
{
	var apTaisho
	var apTaisho2
	var apKijun
	//物流ｾﾝﾀｰ選択チェック
	if ($("#chkGassan")[0].checked == false) {
		if ($("#selButsuryu").val()==null) {
			alert("物流センターを選択してください");
			return false;
		}
	}
	//対象年月日妥当チェック
	if (afTaishobiChk()==false){return false};
	if (afKijunbiChk()==false){return false};
	//対象日付範囲チェック
	if ($("#hidTaisho").val()=="0") {
		apTaisho = $("#Taisho_Year").val() + $("#Taisho_Month").val() + "01";
		if (apTaisho>$("#hidTaishoLimit").val()){
			alert("対象期間は翌月まで指定可能です");
			$("#Taisho_Year").focus();
			return false;
		}
		apKijun = $("#Kijun_Year").val() + $("#Kijun_Month").val() + "01";
		if (apTaisho!=apKijun){
			alert("基準日は対象年月内の日付にしてください");
			$("#Kijun_Year").focus();
			return false;
		}
	} else {
		apTaisho = $("#Taisho_Year").val() + $("#Taisho_Month").val() + $("#Taisho_Day").val();
		if (apTaisho>$("#hidTaishoLimit").val()){
			alert("対象期間は翌月１日まで指定可能です");
			$("#Taisho_Year").focus();
			return false;
		}
		if ($("#Taisho_Month").val()=="12") {
			apTaisho2 = (Number($("#Taisho_Year").val())+1) + "01" + $("#Taisho_Day").val();
		} else {
			apTaisho2 = $("#Taisho_Year").val() + cfRight("0"+(Number($("#Taisho_Month").val())+1),2) + $("#Taisho_Day").val();
		}
		apKijun = $("#Kijun_Year").val() + $("#Kijun_Month").val() + $("#Kijun_Day").val();
		if (apTaisho>apKijun || apTaisho2<=apKijun){
			alert("基準日は対象年月内の日付にしてください");
			$("#Kijun_Year").focus();
			return false;
		}
	}
	//食材コードチェック
	if(document.frmKensaku.txtSyokuzaiCdFrom.value != ""){
		//--- 英数字チェック
		if (csFuncChkSyokuzaiCd(document.frmKensaku.txtSyokuzaiCdFrom,"食材コード(From)",true)==false){return false;}
		//--- 桁数チェック
		<% csChkLength "frmKensaku.txtSyokuzaiCdFrom", 13 %>
	}
	if(document.frmKensaku.txtSyokuzaiCdTo.value != ""){
		//--- 英数字チェック
		if (csFuncChkSyokuzaiCd(document.frmKensaku.txtSyokuzaiCdTo,"食材コード(From)",true)==false){return false;}
		//--- 桁数チェック
		<% csChkLength "frmKensaku.txtSyokuzaiCdTo", 13 %>
	}
	if(document.frmKensaku.txtSyokuzaiCdFrom.value != "" & document.frmKensaku.txtSyokuzaiCdTo.value != ""){
		//--- 大小チェック
		<% csNumcompare "frmKensaku.txtSyokuzaiCdFrom","frmKensaku.txtSyokuzaiCdTo" %>
	}
	//食材名称チェック
	if(document.frmKensaku.txtSyokuzaiName.value != ""){
		//食材名Byteチェック
		<% csChkLength "frmKensaku.txtSyokuzaiName", 50 %>
		//食材名Sqlチェック
		<% csChkSQL "frmKensaku.txtSyokuzaiName" %>
	}
	//絞込み条件チェック
	if ($("#hidShibori").val()=="2") {
		if (csFuncIsBlank(document.getElementById("txtJoken20"),'日数')==false) {return false;}
		if (csFuncIsBlank(document.getElementById("txtJoken21"),'出荷数の割合')==false) {return false;}
		if (csFuncIsCode(document.getElementById("txtJoken20"),0)==false) {return false;}
		if (csFuncIsCode(document.getElementById("txtJoken21"),0)==false) {return false;}
		if ($("#txtJoken20").val()<1 || $("#txtJoken20").val()>30) {
			alert("日数は1～30の範囲で設定してください。");
			$("#txtJoken20").focus();
			return false;
		}
		if ($("#txtJoken21").val()<0 || $("#txtJoken21").val()>100) {
			alert("出荷数の割合は0～100の範囲で設定してください。");
			$("#txtJoken21").focus();
			return false;
		}
	} else if ($("#hidShibori").val()=="3") {
		if (csFuncIsBlank(document.getElementById("txtJoken30"),'日数')==false) {return false;}
		if (csFuncIsBlank(document.getElementById("txtJoken31"),'出荷数')==false) {return false;}
		if (csFuncIsCode(document.getElementById("txtJoken30"),0)==false) {return false;}
		if (csFuncIsCode(document.getElementById("txtJoken31"),0)==false) {return false;}
		if ($("#txtJoken30").val()<1 || $("#txtJoken30").val()>30) {
			alert("日数は1～30の範囲で設定してください。");
			$("#txtJoken30").focus();
			return false;
		}
		if ($("#txtJoken31").val()<0 || $("#txtJoken31").val()>9999) {
			alert("出荷数は0～9999の範囲で設定してください。");
			$("#txtJoken31").focus();
			return false;
		}
	} else if ($("#hidShibori").val()=="4") {
		if (afShokabiChk()==false){return false};
	}
	return true;
}
function afPreview()
{
	if (Win!=null){
		if (Win.closed==false){
			Win.close();
		}
	}
	asSetDefault();
	//document.frmKensaku.btnPreview.disabled=true;
	//document.frmKensaku.btnDownload.disabled=true;
	//発行
	Win = window.open("","RptFrame","toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
	document.frmKensaku.action = 'crw.asp?hidEditFlg=1';
	document.frmKensaku.target = "RptFrame";
	document.frmKensaku.submit();
}
function afDownload()
{
	if (Win!=null){
		if (Win.closed==false){
			Win.close();
		}
	}
	asSetDefault();
	//Win = window.open("","_blank","toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
	document.frmKensaku.action='crw.asp?hidEditFlg=2';
	document.frmKensaku.target = "fraBatch";
	document.frmKensaku.submit();
}

var Win;
//出力用aspをオープンする
function asOpenRpt(){
	//RptWinは第3ｳｲﾝﾄﾞｳの名前
	Win = window.open("","RptFrame","toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
	frmKensaku.submit();	
}

//-->
</script>
<%
End Sub
%>
