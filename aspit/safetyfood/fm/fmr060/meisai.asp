<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2008/12/02 Ver 8.12.2 新規作成  by M.Iiduka
'*              : 2009/04/14 Ver 9.4.14 商品情報検索追加、半製品情報表示対応  by 鈴木
'*              : 2009/05/20 Ver 9.5.20 原材料・原材料原産地のあいまい検索への複数入力対応  by 鈴木
'*              : 2010/01/13 Ver 10.1.13 CSVﾌｧｲﾙ出力対応 by 池松
'*              : 2012/06/14 Rev 12.6.14 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*              : Rev 14.7.18   No.14_004 食の安心情報 カレンダー追加対応 by 吉村
'*				: Rev 15.8.3	業態検索追加 by 末永
'*              : Rev19.1.25 No.18_058 食の安心の改善要件(s-902)ｱﾚﾙｹﾞﾝ情報に*:後日登録を追加 by 酒匂
'************************************************************************
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<LINK rel="StyleSheet" type="text/css" href="../../common/calender.css">
<BASE target="_top">
</HEAD>
<%
	Call csFixKeyCookie
%>
<SCRIPT language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//画面ロード時にサブウィンドウが開いていたら閉じる
function asOnload()
{
    if(window.subWin)subWin.close();
}

// 『出力』ボタン押下時の処理
function afOnclickOutput()
{
	// サブウィンドウが開いていたら閉じる
    if(window.subWin)subWin.close();
    
	// ◆入力チェック
	//メニューグループ - 必須チェック
	if (!document.frmMeisai.txtMenuGroup.value) {
		alert("メニューグループを選択してください");
		document.frmMeisai.txtMenuGroup.focus();
		return;
	}
	//メニュー部門 - 必須チェック
	if (!document.frmMeisai.txtMenuBumon.value) {
		alert("メニュー部門を選択してください");
		document.frmMeisai.txtMenuBumon.focus();
		return;
	}
	//メニュー分類１ - 必須チェック
	if (!document.frmMeisai.txtMenuBunrui1.value) {
		alert("メニュー分類１を選択してください");
		document.frmMeisai.txtMenuBunrui1.focus();
		return;
	}
	//メニュー分類２ - 必須チェック
	if (!document.frmMeisai.txtMenuBunrui2.value) {
		alert("メニュー分類２を選択してください");
		document.frmMeisai.txtMenuBunrui2.focus();
		return;
	}
	//全角から半角へ変更(txtFrom)
	<% csToHankaku "document.frmMeisai.txtMenuCdFrom" %>
	if (document.frmMeisai.txtMenuCdFrom.value != ""){
		<% csChkMenuCd "document.frmMeisai.txtMenuCdFrom","コード検索(From)" %>
	}
	<% csChkLength "document.frmMeisai.txtMenuCdFrom",14 %>
	//全角から半角へ変更(txtTo)
	<% csToHankaku "document.frmMeisai.txtMenuCdTo" %>	
	if (document.frmMeisai.txtMenuCdTo.value != ""){
		<% csChkMenuCd "document.frmMeisai.txtMenuCdTo","コード検索(To)" %>
	}
	<% csChkLength "document.frmMeisai.txtMenuCdTo",14 %>
	
	// メニューコード(From/To) -- 大小比較チェック
	<% csStrcompare "document.frmMeisai.txtMenuCdFrom","document.frmMeisai.txtMenuCdTo" %>
	// メニュー名称 -- 名称検索SQLチェック
	<% csChkSQL "document.frmMeisai.txtMenuName" %>
	// メニュー名称 -- 文字数チェック
	<% csChkLength "document.frmMeisai.txtMenuName", 50 %>	
	// 基準日 -- 妥当性チェック
	if (csFuncChkDate(frmMeisai.selDateY, frmMeisai.selDateM, frmMeisai.selDateD) == false) {
		frmMeisai.selDateY.focus();
		return;
	}
	// 商品名称 -- 名称検索SQLチェック
	<% csChkSQL "document.frmMeisai.txtShohinName" %>
	// 商品名称 -- 文字数チェック
	<% csChkLength "document.frmMeisai.txtShohinName",120 %>
	// 原産国 -- 名称検索SQLチェック
	<% csChkSQL "document.frmMeisai.txtGensanCu" %>
	// 原産国 -- 文字数チェック
	<% csChkLength "document.frmMeisai.txtGensanCu",200 %>
	// 原材料 -- 名称検索SQLチェック
	<% csChkSQL "document.frmMeisai.txtGenzairyo" %>
	// 原材料 -- 文字数チェック
	<% csChkLength "document.frmMeisai.txtGenzairyo",200 %>
	// 原材料原産地 -- 名称検索SQLチェック
	<% csChkSQL "document.frmMeisai.txtGenzairyoGensanCu" %>
    // 原材料原産地 -- 文字数チェック
	<% csChkLength "document.frmMeisai.txtGenzairyoGensanCu",200 %>
	
	// ◆入力値をフォーム部品にセット
	// メーカー名のリストボックス内容をすべて配列に格納
 	var renMakerName = frmMeisai.selMakerName.length;
    var arrayMakerName = new Array();
	for (i = 0 ; i < renMakerName ; i++) {
		arrayMakerName[i] = frmMeisai.selMakerName.options[i].text;
    }
    frmMeisai.hidMakerName.value = arrayMakerName;
    // JICFSのリストボックス内容をすべて配列に格納
 	var ren = frmMeisai.selJICFS.length;
    var array = new Array();
    var arrayname = new Array();
	for (i = 0 ; i < ren ; i++) {
		array[i] = frmMeisai.selJICFS.options[i].value;
        arrayname[i]=frmMeisai.selJICFS.options[i].text;
    }
    frmMeisai.hidJICFS.value = array;
    frmMeisai.hidJICFSName.value = arrayname;
	
	return true;
}

// 『選択』ボタン押下時、検索ポップアップ表示処理
function asjMakerSubWinOpen(Btn_flg)
{
	var url
	var option
	
	// フラグ毎の設定
	switch (Btn_flg) {
		case "1":	// メーカー名
			url = '../fmf050/maker/popMaker.asp?hidKbn=0';
			option = 'width=350,height=550,';
			break;
		case "2":	// JICFSカテゴリ
			url = '../fmf050/popJicfs.asp';
	    option = 'width=450,height=450,';
			break;
	}
    // 共通の設定
	var xLeft=window.screenLeft + 450
	var xTop=window.screenTop 
	option = option + 'toolbar=no,menubar=no,scrollbars=no,'
	option = option + 'status=no,location=no,resizable=yes,left='+ xLeft + ',top=' + xTop
	
	// サブウィンドウ表示
    if(window.subWin)subWin.close();
	subWin = window.open(url,'subWindow',option)
}

// 『削除』ボタン押下時処理
function OptionDelete(Btn_flg)
{
	var count = 0;
	var len   = 0;
	var obj   = null;
	
	// フラグ毎の設定
	switch (Btn_flg) {
		case "1":	// メーカー名
			len = frmMeisai.selMakerName.length;
			obj = frmMeisai.selMakerName;
			break;
		case "2":	// JICFSカテゴリ
			len = frmMeisai.selJICFS.length;
			obj = frmMeisai.selJICFS;
			break;
	}
	
	// 項目削除処理
	if (len != 0) {
		for (var i = 0 ; i <= (len-1) ; i++) {    
	        if(obj.options[i].selected==true){      
	 			// optionsの配列番号にnullを入れることでデータが削除されます。
	 			obj.options[i] = null;
				count = 1;
	 			len   = len - 1;
	 			i     = i - 1;
	        }
	    }
	}
	
	// 削除項目がなかった場合、警告メッセージ
	if (count == 0) {
		alert("削除する項目を選択してください");
	}
}

// 『すべてチェック』(アレルゲン)押下時処理
function afCheckAllergen()
{
	for (xIdx = 0; xIdx < frmMeisai.checkAllergen.length; xIdx++) {
		if (frmMeisai.chkAllergen.checked == true){
			frmMeisai.checkAllergen[xIdx].checked = true
		}else{
			frmMeisai.checkAllergen[xIdx].checked = false
		}
	}
}

//---- add-sta 2010/1/22 by y.ikematsu ---
// アレルゲン選択変更時処理
function afOnChangeSelAllergen(vobj) {
	// 選択値に応じてコンタミ注意喚起チェックボックスのdisabledを制御
	if ((vobj.value == '1') || (vobj.value == '2'))
	{
		//　『含む』、『含まない』の場合、利用可
		frmMeisai.chkAllergenCont.disabled = false;
	}
	else
	{
		// 上記以外の場合、利用不可
		frmMeisai.chkAllergenCont.checked = false;
		frmMeisai.chkAllergenCont.disabled = true;
	}
}
//---- add-end 2010/1/22 by y.ikematsu ---

//表示単位変更時処理
function asChangeHyojiTani() {
	var xValue = $("input[name=rdoHyojiKbn]:checked").val();
	var xIndex;
	if (xValue == "1") {
		$("input[name=btnOutput3]").css("visibility","hidden");
		$("input[name=btnOutput4]").css("visibility","hidden");	
		$("#trTenpo").hide();
		$("#trGyotai").show();
		<% 	If Trim(Session("wk_ComType")) = CON_TENPO Then %>
			xIndex = 0
		<% Else %>
			xIndex = frmMeisai.txtGyotai.selectedIndex
		<% End If %>
			csChgSecondListValue(frmMeisai.txtMenuBumon,xIndex,null,false,true,valMenuBumon_Gyotai,lstMenuBumon_Gyotai,cntMenuBumon_Gyotai);
	} else { 
		$("input[name=btnOutput3]").css("visibility","visible");
		$("input[name=btnOutput4]").css("visibility","visible");
		$("#trTenpo").show();
		$("#trGyotai").hide();
		<% 	If Trim(Session("wk_ComType")) = CON_TENPO Then %>
			xIndex = 0
		<% Else %>
			xIndex = frmMeisai.txtTenpo.selectedIndex
		<% End If %>
		csChgSecondListValue(frmMeisai.txtMenuBumon,xIndex,null,false,true,valMenuBumon_Tenpo,lstMenuBumon_Tenpo,cntMenuBumon_Tenpo);
	}
}

	//表示単位セット
	function asSetHyojiKbn()
	{
		csSetCookie("HyojiKbn", $("input[name=rdoHyojiKbn]:checked").val());
	}

	//デフォルト表示単位の取得
	function asGetHyojiKbn()
	{
		var xValue;
		xValue = asGetCookieWithDefault("HyojiKbn", "2");
		$("input[name=rdoHyojiKbn]").val([xValue]);
	}

	function asGetCookieWithDefault(vKey, vDefault) {
		var xValue = csGetCookie(vKey);
		return ((xValue == "" || xValue == "undefined") ? vDefault : xValue);
	}

	<% Call csFuncChkDate%>

	//-->
</SCRIPT>
<%
	'■変数宣言
	Dim agPhase						'ﾌｪｰｽﾞ
	Dim xSql						'SQL文
	Dim agintKigyoCd				'ログイン企業CD
	Dim agintTenpoCd				'ログイン店舗CD
	Dim agstrDateF
	Dim agstrDateTime				'現在日時
	Dim agstrSessionID				'ｾｯｼｮﾝID
	'セレクトボックス用変数
	Dim aglngTenpoCnt				'店舗配列カウント
	Dim agstrTenpo()				'店舗配列
	Dim aglngGyotaiCnt				'業態配列カウント
	Dim agstrGyotai()				'業態配列
	Dim agintKbn					'店舗区分
	Dim aglngMenuGroupCnt			'ﾒﾆｭｰｸﾞﾙｰﾌﾟ配列カウント
	Dim agstrMenuGroup()			'ﾒﾆｭｰｸﾞﾙｰﾌﾟ配列
	Dim agstrMenuBumonResult_Tenpo	'店舗選択時ﾒﾆｭｰ部門配列取得結果
	Dim aglngMenuBumonCnt_Tenpo		'店舗選択時ﾒﾆｭｰ部門配列カウント
	Dim agstrMenuBumonResult_Gyotai	'業態選択時ﾒﾆｭｰ部門配列取得結果
	Dim aglngMenuBumonCnt_Gyotai	'業態選択時ﾒﾆｭｰ部門配列カウント

	Dim agstrMenuBumon_Tenpo()		'店舗選択時ﾒﾆｭｰ部門配列
	Dim agstrMenuBumon_Gyotai()		'業態選択時ﾒﾆｭｰ部門配列
	Dim aglngMenuBunrui1Cnt			'ﾒﾆｭｰ分類1配列カウント
	Dim agstrMenuBunrui1()			'ﾒﾆｭｰ分類1配列
	Dim aglngMenuBunrui2Cnt			'ﾒﾆｭｰ分類2配列カウント
	Dim agstrMenuBunrui2()			'ﾒﾆｭｰ分類2配列
	Dim apintOrignCntryCnt			'原産国件数
	Dim apstrOrignCntryTbl()		'原産国名称格納配列
    Dim apintAllergenCnt			'アレルゲン件数
	Dim apstrAllergenTbl()			'アレルゲン名称格納配列
	Dim aglngTemplateCnt			'出力パターン配列カウント
	Dim agstrTemplate()				'出力パターン配列
	
	'主処理
	Call Main()
	
	'データベース接続解除
	Call cfCloseDatabase	
	
Sub Main()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	'引数取得
	agstrSessionID = session.SessionID		'ｾｯｼｮﾝID
	agstrDateTime  = cfSetDatetime			'現在日時
	agPhase        = Request("hidPhase")
	agstrDateF     = Request("hidDateF")
	agintKigyoCd   = Session("wk_ComCd")	'ログイン企業CD
	agintTenpoCd   = Session("wk_BrcCD")	'ログイン店舗CD
	
	'データベース接続
    If Not cfConnectDatabase() Then
		Call asDisplayMsg(99)
		Exit Sub
    End If
    
    '店舗検索ウィンドウ
    Call csOpenTenpoSubWin()

	'店舗情報の取得
	If Not (afGetTenpoData()) Then Exit Sub
	'業態情報の取得
	If Not (afGetGyotaiData()) Then Exit Sub
	'メニューグループ情報の取得
	If Not (afGetMenuGroupData()) Then Exit Sub
	'メニュー部門情報の取得
	If Not (afGetMenuBumonData()) Then Exit Sub
	'メニュー分類1情報の取得
	If Not (afGetMenuBunrui1Data()) Then Exit Sub
	'メニュー分類2情報の取得
	If Not (afGetMenuBunrui2Data()) Then Exit Sub
	'アレルゲン取得
	If Not (afGetAllergen()) Then Exit Sub
	'原産国取得
	If Not (afGetOrignCntry()) Then Exit Sub
	'出力パターン情報の取得
	If Not(afGetTemplateData()) Then Exit Sub
		
	'項目表示
	Call asKensakuHTML

end Sub


Function afGetTenpoData()
'************************************************************************
'*  関数名      : asGetTenpoData
'*  機能概要    : 店舗情報の取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : 2008/12/04 Ver 001 新規登録 by M.Iiduka
'************************************************************************
	Dim xTemp
	Dim xTempData()
	Dim apstrTempDay
	Dim apstrMonth
	Dim apstrDateF      '決算日より求めた月度初日
	Dim apstrDateT      '決算日より求めた月度最終日

	afGetTenpoData = false

	'店舗区分取得
	xStr = "SELECT 店舗区分 FROM M_店舗 WHERE 企業CD = " & agintKigyoCd & " AND 店舗CD = " & agintTenpoCd
	call cfGetSearchData(xStr,agintKbn,false)
	
	
	'本日月度の最終日取得(決算日より求める)
	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & agintKigyoCd
	select case cfMkArraySearchData(xSql,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetTenpoData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmr060")
		call asDisplayMsg(99)
		exit function
	end select
	
	apstrTempDay=cfSetDatetime

	call csGetGetudo(apstrTempDay,xTempData(0,0),xTempData(1,0),apstrMonth)	'月度取得
	call csGetGetudoDate(apstrMonth,xTempData(0,0),xTempData(1,0),apstrDateF,apstrDateT) '月度開始日取得
	agstrDateF = apstrDateF

	'店舗情報取得
	xSql = " SELECT "
	xSql = xSql & " M_店舗.店舗CD,M_店舗.店舗名称 "
	xSql = xSql & " FROM M_店舗 "
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.企業CD=" & agintKigyoCd
	xSql = xSql & " AND M_店舗.店舗区分=0" 
	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrDateF & "'"
	if cint(agintKbn)<>1 then
		xSql = xSql & " AND M_店舗.店舗CD=" & agintTenpoCd
	end if
	xSql = xSql & " GROUP BY M_店舗.店舗CD,M_店舗.店舗名称"
	xSql = xSql & " ORDER BY M_店舗.店舗CD"

	'SQL実行 
	select case cfMkArraySearchData(xSql,aglngTenpoCnt,agstrTenpo,false)
	case SQL_DATA_NONE
		call asDisplayMsg(1)
		exit function
	case SQL_NG
		call csOutputLogTxt(err.number, "asGetTenpoData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmr060")
		call asDisplayMsg(99)
		exit function
	case else

	end select

	afGetTenpoData = true

End Function

Function afGetGyotaiData()
'************************************************************************
'*  関数名      : asGetGyotaiData
'*  機能概要    : 業態情報の取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 2015.8.3 業態検索追加 by 末永
'************************************************************************

	afGetGyotaiData = false

	'店舗情報取得
	xSql = " SELECT "
	xSql = xSql & " M_業態.業態CD,M_業態.業態名称 "
	xSql = xSql & " FROM M_業態 "
	if cint(agintKbn)<>1 then
		xSql = xSql & " LEFT JOIN M_店舗 "
		xSql = xSql & " ON M_業態.企業CD = M_店舗.企業CD "
		xSql = xSql & " AND M_業態.業態CD = M_店舗.業態CD "
	end if
	xSql = xSql & " WHERE M_業態.企業CD=" & agintKigyoCd
	if cint(agintKbn)<>1 then
		xSql = xSql & " AND M_店舗.店舗CD=" & agintTenpoCd
	end if
	xSql = xSql & " ORDER BY M_業態.企業CD"

	'SQL実行 
	select case cfMkArraySearchData(xSql,aglngGyotaiCnt,agstrGyotai,false)
	case SQL_DATA_NONE
		call asDisplayMsg(1)
		exit function
	case SQL_NG
		call csOutputLogTxt(err.number, "asGetTenpoData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmr060")
		call asDisplayMsg(99)
		exit function
	case else
	end select

	afGetGyotaiData = true

End Function


Function afGetMenuGroupData()
'************************************************************************
'*  関数名      : afGetMenuGroupData
'*  機能概要    : メニューグループ情報の取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : 2008/12/08 Ver 001 新規登録 by M.Iiduka
'************************************************************************

	afGetMenuGroupData = false

	'ﾒﾆｭｰｸﾞﾙｰﾌﾟ情報取得
	xSql = "SELECT M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
	xSql = xSql & " FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
	xSql = xSql & " WHERE 企業CD=" & agintKigyoCd 

	'SQL実行
	select case cfMkArraySearchData(xSql,aglngMenuGroupCnt,agstrMenuGroup,false)
	case SQL_DATA_NONE
		call asDisplayMsg(2)
		exit function
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetMenuGroupData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmr060")
		call asDisplayMsg(99)
		exit function
	case else

	end select

	afGetMenuGroupData = true

End Function


Function afGetMenuBumonData()
'************************************************************************
'*  関数名      : afGetMenuBumonData
'*  機能概要    : メニュー部門情報の取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : 2008/12/08 Ver 001 新規登録 by M.Iiduka
'*				: Rev 15.8.3	業態検索追加 by 末永
'************************************************************************
Dim xTable

	afGetMenuBumonData = false


	'ﾒﾆｭｰ部門情報取得(業態選択時)
	xSql = "SELECT M_ﾒﾆｭｰ部門.業態CD, M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD,M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称 "
	xSql = xSql & " FROM  M_ﾒﾆｭｰ部門 "
	xSql = xSql & " WHERE M_ﾒﾆｭｰ部門.企業CD=" & agintKigyoCd 



	agstrMenuBumonResult_Gyotai = cfMkArraySearchData(xSql,aglngMenuBumonCnt_Gyotai,agstrMenuBumon_Gyotai,false)
	select case agstrMenuBumonResult_Gyotai
	case SQL_DATA_NONE
		
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetMenuBumonData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmr060")
		call asDisplayMsg(99)
		exit function
	case else

	end select

	xTable = "(SELECT M_店舗.企業CD,M_店舗.店舗CD,M_店舗.業態CD FROM M_店舗 "
	xTable = xTable & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
	xTable = xTable & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD "
	xTable = xTable & " WHERE M_店舗.企業CD=" & agintKigyoCd 
	xTable = xTable & " AND M_店舗.店舗区分=0"
	xTable = xTable & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xTable = xTable & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xTable = xTable & " ELSE '9999/99/99' END)>='" & agstrDateF & "'"
	xTable = xTable & " GROUP BY M_店舗.企業CD,M_店舗.店舗CD,M_店舗.店舗名称,M_店舗.業態CD) M_店舗SUB"


	'ﾒﾆｭｰ部門情報取得(店舗選択時)
	xSql = "(SELECT M_店舗SUB.店舗CD,M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD,M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称 "
	xSql = xSql & " FROM " & xTable & " INNER JOIN M_ﾒﾆｭｰ部門 "
	xSql = xSql & " ON M_店舗SUB.企業CD = M_ﾒﾆｭｰ部門.企業CD "
	xSql = xSql & " AND M_店舗SUB.業態CD = M_ﾒﾆｭｰ部門.業態CD "
	xSql = xSql & " WHERE M_店舗SUB.企業CD=" & agintKigyoCd 
	xSql = xSql & " AND 店舗CD NOT IN (SELECT 店舗CD FROM M_店舗ﾒﾆｭｰ WHERE 企業CD=" & agintKigyoCd & " GROUP BY 店舗CD) "
	If Trim(Session("wk_ComType")) = CON_TENPO Then
		xSql = xSql & " AND M_店舗SUB.店舗CD = " & agintTenpoCd
	End If
	xSql = xSql & " UNION "
	xSql = xSql & " SELECT M_店舗SUB.店舗CD,M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD,M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称 "
	xSql = xSql & " FROM " & xTable & " INNER JOIN M_店舗ﾒﾆｭｰ部門 "
	xSql = xSql & " ON M_店舗SUB.企業CD = M_店舗ﾒﾆｭｰ部門.企業CD "
	xSql = xSql & " AND M_店舗SUB.店舗CD = M_店舗ﾒﾆｭｰ部門.店舗CD "
	xSql = xSql & " WHERE M_店舗SUB.企業CD=" & agintKigyoCd 
	xSql = xSql & " AND M_店舗SUB.店舗CD IN (SELECT 店舗CD FROM M_店舗ﾒﾆｭｰ WHERE 企業CD=" & agintKigyoCd & " GROUP BY 店舗CD) "
	If Trim(Session("wk_ComType")) = CON_TENPO Then
		xSql = xSql & " AND M_店舗SUB.店舗CD = " & agintTenpoCd
	End If
	xSql = xSql & " )"
	xSql = xSql & " ORDER BY 1,2 "

	agstrMenuBumonResult_Tenpo = cfMkArraySearchData(xSql,aglngMenuBumonCnt_Tenpo,agstrMenuBumon_Tenpo,false)
	select case agstrMenuBumonResult_Tenpo
	case SQL_DATA_NONE
		call asDisplayMsg(3)
		exit function
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetMenuBumonData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmr060")
		call asDisplayMsg(99)
		exit function
	case else

	end select

	afGetMenuBumonData = true

End Function


Function afGetMenuBunrui1Data()
'************************************************************************
'*  関数名      : afGetMenuBunrui1Data
'*  機能概要    : メニュー分類1情報の取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : 2008/12/08 Ver 001 新規登録 by M.Iiduka
'************************************************************************

	afGetMenuBunrui1Data = false

	'ﾒﾆｭｰｸﾞﾙｰﾌﾟ情報取得
	xSql = "SELECT ﾒﾆｭｰ分類CD,ﾒﾆｭｰ分類名称 "
	xSql = xSql & " FROM M_ﾒﾆｭｰ分類 "
	xSql = xSql & " WHERE 企業CD=" & agintKigyoCd 
	xSql = xSql & " AND ﾒﾆｭｰ分類区分 = 1"
	xSql = xSql & " ORDER BY ﾒﾆｭｰ分類CD"

	select case cfMkArraySearchData(xSql,aglngMenuBunrui1Cnt,agstrMenuBunrui1,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetMenuBunrui1Data(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmr060")
		call asDisplayMsg(99)
		exit function
	case else

	end select

	afGetMenuBunrui1Data = true

End Function


Function afGetMenuBunrui2Data()
'************************************************************************
'*  関数名      : afGetMenuBunrui2Data
'*  機能概要    : メニュー分類2情報の取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : 2008/12/08 Ver 001 新規登録 by M.Iiduka
'************************************************************************

	afGetMenuBunrui2Data = false

	'ﾒﾆｭｰｸﾞﾙｰﾌﾟ情報取得
	xSql = "SELECT ﾒﾆｭｰ分類CD,ﾒﾆｭｰ分類名称 "
	xSql = xSql & " FROM M_ﾒﾆｭｰ分類 "
	xSql = xSql & " WHERE 企業CD=" & agintKigyoCd 
	xSql = xSql & " AND ﾒﾆｭｰ分類区分 = 2"
	xSql = xSql & " ORDER BY ﾒﾆｭｰ分類CD"

	select case cfMkArraySearchData(xSql,aglngMenuBunrui2Cnt,agstrMenuBunrui2,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetMenuBunrui2Data(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmr060")
		call asDisplayMsg(99)
		exit function
	case else

	end select

	afGetMenuBunrui2Data = true

End Function


Function afGetAllergen()
'************************************************************************
'*  関数名      : function afGetAllergen()
'*  機能概要    : アレルゲン取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : 2009/04/13 Ver 001 新規登録 by 鈴木
'*              : 2010/01/21 Rev 10.1.13 ｱﾚﾙｹﾞﾝ項目変更対応(並び順変更、魚介類削除)
'************************************************************************
	afGetAllergen = False

	'アレルゲンマスタからデータ取得
	xSql = ""
	xSql = xSql & "SELECT アレルゲンID"
	xSql = xSql & "     , アレルゲン名称"
	xSql = xSql & "  FROM M_FDBアレルゲン"
	xSql = xSql & " ORDER BY"
'---- upd-sta (Rev9.1.13) by y.ikematsu ----
	'xSql = xSql & "       アレルゲンID"
	xSql = xSql & "       表示順"
'---- upd-end (Rev9.1.13) by y.ikematsu ----
	Select Case cfMkArraySearchData(xSql, apintAllergenCnt, apstrAllergenTbl, False)
		Case SQL_NG	'エラー
			Call csOutputLogTxt(Err.Number, "afGetAllergen(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error","fmr060")
			Call asDisplayMsg(99)
			Exit Function
	End Select
	
	afGetAllergen = True
	
End Function


function afGetOrignCntry()
'************************************************************************
'*  関数名      : function afGetOrignCntry()
'*  機能概要    : 原産国取得
'*  引数        : 無し
'*  戻り値      : true 成功 / false 失敗
'*  備考        :
'*  更新履歴    : 2009/04/13 Ver 001 新規登録 by 鈴木
'************************************************************************
	Dim xSql	'SQL文

	afGetOrignCntry = False
	
	'原産国名称取得
	xSql = ""
	xSql = xSql & "SELECT M_FDBマスタコードリスト.コード値"
	xSql = xSql & "     , M_FDBマスタコードリスト.コード名称"
	xSql = xSql & "  FROM M_FDBマスタコードリスト"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_FDBマスタ項目名管理 "
	xSql = xSql & "    ON M_FDBマスタコードリスト.ﾏｽﾀ識別CD = M_FDBマスタ項目名管理.ﾏｽﾀ識別CD"
	xSql = xSql & "   AND M_FDBマスタコードリスト.項目連番  = M_FDBマスタ項目名管理.項目連番"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDBマスタコードリスト優先順位"
	xSql = xSql & "    ON M_FDBマスタコードリスト.ﾏｽﾀ識別CD = M_FDBマスタコードリスト優先順位.ﾏｽﾀ識別CD"
	xSql = xSql & "   AND M_FDBマスタコードリスト.項目連番  = M_FDBマスタコードリスト優先順位.項目連番"
	xSql = xSql & "   AND M_FDBマスタコードリスト.ｺｰﾄﾞ値    = M_FDBマスタコードリスト優先順位.ｺｰﾄﾞ値"
	xSql = xSql & " WHERE M_FDBマスタ項目名管理.項目名 = '原産国コード' "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       ISNULL(M_FDBマスタコードリスト優先順位.優先順位, 9999)"
	xSql = xSql & "     , M_FDBマスタコードリスト.コード名称"
	
	Select case cfMkArraySearchData(xSql,apintOrignCntryCnt,apstrOrignCntryTbl,False)
		Case SQL_NG
			'エラー
			Call csOutputLogTxt(Err.Number, "afGetOrignCntry(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error","fmr060")
			Call asErr_HTML("データベースエラー(管理者に問い合わせてください)", False)
			Exit Function
	End Select
	
	afGetOrignCntry = True
	
End Function


function afGetTemplateData()
'************************************************************************
'*  関数名      : afGetTemplateData
'*  機能概要    : 出力パターン情報の取得
'*  引数        : 無し
'*  戻り値      : True:成功,False:失敗
'*  備考        :
'*  更新履歴    : 2008/12/10 Ver 001 新規登録 by M.Iiduka
'************************************************************************
	Dim xSql
	
	afGetTemplateData = false
	
	'ﾌｧｲﾙﾃﾝﾌﾟﾚｰﾄ取得
	xSql = "SELECT ﾃﾝﾌﾟﾚｰﾄID,ﾃﾝﾌﾟﾚｰﾄ名称 FROM M_FDBﾌｧｲﾙﾃﾝﾌﾟﾚｰﾄ "
	xSql = xSql & " WHERE 企業CD = " & agintKigyoCd
	xSql = xSql & " AND ﾌｧｲﾙ区分 = 1"
	xSql = xSql & " ORDER BY ﾃﾝﾌﾟﾚｰﾄID"

	Select Case cfMkArraySearchData(xSql,aglngTemplateCnt,agstrTemplate,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetTemplateData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmr060")
		call asDisplayMsg(5)
		exit function
	case SQL_DATA_NONE
		xSql = "SELECT ﾃﾝﾌﾟﾚｰﾄID,ﾃﾝﾌﾟﾚｰﾄ名称 FROM M_FDBﾌｧｲﾙﾃﾝﾌﾟﾚｰﾄ "
		xSql = xSql & " WHERE 企業CD = 0"
		xSql = xSql & " AND ﾌｧｲﾙ区分 = 1"
		xSql = xSql & " ORDER BY ﾃﾝﾌﾟﾚｰﾄID"

		Select Case cfMkArraySearchData(xSql,aglngTemplateCnt,agstrTemplate,false)
		case SQL_NG
			call csOutputLogTxt(err.number, "afGetTemplateData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmr060")
			call asDisplayMsg(99)
			exit function
		case SQL_DATA_NONE
			call asDisplayMsg(5)
			exit function			
		end select
	end select
	
	afGetTemplateData = true
	
end function


sub asKensakuHTML()
'************************************************************************
'*  関数名      : asKensakuHTML()
'*  機能概要    : 検索条件画面表示
'*  引数        : なし
'*  戻り値      : なし
'*  備考        :
'*  更新履歴    : 2008/12/02 Ver 8.12.2 新規作成  by M.Iiduka
'*              : 2009/04/14 Ver 9.4.14 商品情報検索追加、半製品情報表示対応  by 鈴木
'*              : 2009/11/13 Ver 9.11.13 レイアウト変更、ｱﾚﾙｹﾞﾝｺﾝﾀﾐﾁｪｯｸﾎﾞｯｸｽ追加  by 池松
'*              : 2010/01/13 Ver 10.1.13 CSVﾌｧｲﾙ出力対応 by 池松
'*              : Rev 14.7.18   No.14_004 食の安心情報 カレンダー追加対応 by 吉村
'*				: Rev 15.8.3	業態検索追加 by 末永
'*              : Rev19.1.25 No.18_058 食の安心の改善要件(s-902)ｱﾚﾙｹﾞﾝ情報に*:後日登録を追加 by 酒匂
'************************************************************************
	Dim xTemp()
	Dim xTempCnt
	Dim xIdx
	Dim xJdx
	Dim xKdx
	Dim xselMakerName		'メーカー名コンボ作業用変数
	Dim xselhidJICFS		'JICFSカテゴリーコンボ作業用変数
	Dim xselhidJICFSName	'JICFSカテゴリーコンボ作業用変数
	Dim xcheckAllergen		'アレルゲンチェックボックス作業用変数
	Dim blnAlrgChkFlg		'アレルゲンチェックボックス作業用フラグ

	'業態選択時配列準備
	cgstrSecondValueNm	= "valMenuBumon_Gyotai"						'ﾒﾆｭｰ部門リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "lstMenuBumon_Gyotai"							'ﾒﾆｭｰ部門リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntMenuBumon_Gyotai"						'店舗毎ﾒﾆｭｰ部門リストカウント JAVA格納配列名
	Call csMoveArray(agstrGyotai,cgintFirst)				        '配列セット(店舗)
	Call csMoveArray(agstrMenuBumon_Gyotai,cgintSecond)			    '配列セット(ﾒﾆｭｰ部門)

	Call csMakeSecondArray(agstrMenuBumonResult_Gyotai,aglngGyotaiCnt,0,0,1,2)	'Java配列セット
	
	Call csChgSecondListValue

	'店舗選択時配列準備
	cgstrSecondValueNm	= "valMenuBumon_Tenpo"						'ﾒﾆｭｰ部門リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "lstMenuBumon_Tenpo"							'ﾒﾆｭｰ部門リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntMenuBumon_Tenpo"						'店舗毎ﾒﾆｭｰ部門リストカウント JAVA格納配列名
	Call csMoveArray(agstrTenpo,cgintFirst)				        '配列セット(店舗)
	Call csMoveArray(agstrMenuBumon_Tenpo,cgintSecond)			    '配列セット(ﾒﾆｭｰ部門)	
	
	Call csMakeSecondArray(agstrMenuBumonResult_Tenpo,aglngTenpoCnt,0,0,1,2)	'Java配列セット	
	
	Call csChgSecondListValue
%>
<BODY onLoad="asGetHyojiKbn();asChangeHyojiTani();asOnload();afGetYoubi();" onUnLoad="asOnload();">
<FORM name="frmMeisai" action="crw.asp" method="post" target="fraResult">
<BR>
<CENTER>
<TABLE>
	<% '▼▼▼▼▼▼▼▼▼ 操作ボタン ▼▼▼▼▼▼▼▼▼ %>
	<TR>
		<TD>
			<INPUT type="button" style="width:150px;height:25px;background-color:tomato;color:white;font-size:10pt;font-weight:bold;" 
				   onclick="asOnload();frmMeisai.reset();asGetHyojiKbn();frmMeisai.action='meisai.asp';frmMeisai.target='fraMeisai';frmMeisai.submit();" value="リセット" name="tnReset1"></TD>
		<TD width="50px"></TD>
		<TD>

			<INPUT type="button" style="width:150px;height:25px;background-color:tomato;color:white;font-size:10pt;font-weight:bold;" 
				   onclick="if(afOnclickOutput()){frmMeisai.hidPhase.value='1';asSetHyojiKbn();frmMeisai.hidTemplate.value=frmMeisai.txtTemplate.value;frmMeisai.submit();}" value="Excel出力" name="btnOutput1"></TD>
		<TD width="50px"></TD>
		<TD>
		<INPUT type="button" style="width:150px;height:25px;background-color:tomato;color:white;font-size:10pt;font-weight:bold;" 
				   onclick="if(afOnclickOutput()){frmMeisai.hidPhase.value='2';asSetHyojiKbn();frmMeisai.hidTemplate.value=frmMeisai.txtTemplate.value;frmMeisai.submit();}" value="CSV出力" name="btnOutput3"></TD>
	</TR>
</TABLE>
	 <TABLE  width="900px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="black">

	<% '▼▼▼▼▼▼▼▼▼ メニュー情報 ▼▼▼▼▼▼▼▼▼ %>
	<TR height="22px">
		<TD class="tdHead" colspan=4 align="center">
			<FONT class="font01">メニュー情報</FONT></TD>
	</TR>
	<% '========== 表示単位 ==========%>
	<TR>
		<TD class="tdHead" width="150px">
			<FONT class="font01">&nbsp;&nbsp;表示単位</FONT></TD>
		<TD colspan="3">
			<LABEL for="rdoHyojiKbn_1"><INPUT type="radio" name="rdoHyojiKbn" id="rdoHyojiKbn_1" value="1" onclick="asChangeHyojiTani();"/>業態</LABEL>
			<LABEL for="rdoHyojiKbn_2"><INPUT type="radio" name="rdoHyojiKbn" id="rdoHyojiKbn_2" value="2" onclick="asChangeHyojiTani();"/>店舗</LABEL></TD>
	</TR>
	<% '=========== 店舗名 =========== %>
	<%If (CInt(agintKbn) = 1) Then%>
	<TR id="trGyotai" height="22px" style="display:none">
		<TD class="tdHead" width="150px">
			<FONT class="font01">&nbsp;&nbsp;業態名</FONT></TD>
		<TD colspan=3 width="750px">
			<SELECT size="1" id="GyotaiList" name="txtGyotai" style="HEIGHT: 22px; WIDTH: 650px"
					onchange="csChgSecondListValue(frmMeisai.txtMenuBumon,this.selectedIndex,null,false,true,valMenuBumon_Gyotai,lstMenuBumon_Gyotai,cntMenuBumon_Gyotai);">
				<% Call csMakeList(agstrGyotai,0,1,0,false,aglngGyotaiCnt) %>
			</SELECT>
		</TD>

	</TR>
	<TR id="trTenpo" height="22px" style="display:none">
		<TD class="tdHead" width="150px">
			<FONT class="font01">&nbsp;&nbsp;店舗名</FONT></TD>
		<TD colspan=3 width="750px">
			<TABLE border="0" cellspacing="0" cellpadding="0" width="100%">
				<TR>
					<TD>
						<SELECT size="1" id="TenpoList" name="txtTenpo" style="HEIGHT: 22px; WIDTH: 650px"
							    onchange="csChgSecondListValue(frmMeisai.txtMenuBumon,this.selectedIndex,null,false,true,valMenuBumon_Tenpo,lstMenuBumon_Tenpo,cntMenuBumon_Tenpo);">
							<% Call csMakeList(agstrTenpo,0,1,0,false,aglngTenpoCnt) %>			
						</SELECT></TD>
					<TD align="right" width="100px">
						<INPUT type="button" name="btnTenpoSearch" value="検索" style="width:100%;background-color:tomato;color:white;" 
							   onclick="csOpenTenpoOnlySubWinS('frmMeisai.txtTenpo',<%=agintKigyoCd%>,'<%=agstrDateF%>','afChgTenpo()','0')"></TD>	   
				</TR>
			</TABLE></TD>		
	</TR>

	<%Else%>
	<TR id="trGyotai" height="22px">
		<TD class="tdHead" width="150px">
			<FONT class="font01">&nbsp;&nbsp;業態名</FONT></TD>
		<TD colspan=3><%=agstrGyotai(1,0)%></TD>
		<INPUT type="hidden" name="txtGyotai" value="<%=agstrGyotai(0,0)%>">
	</TR>
	<TR id="trTenpo" height="22px">
		<TD class="tdHead" width="150px">
			<FONT class="font01">&nbsp;&nbsp;店舗名</FONT></TD>
		<TD colspan=3><%=agstrTenpo(1,0)%></TD>
		<INPUT type="hidden" name="txtTenpo" value="<%=agstrTenpo(0,0)%>">
	</TR>
	<%End if%>
	<% '=========== メニューグループ、メニュー部門 =========== %>
	<TR>
		<TD class="tdHead" width="150px">
			<FONT class="font01">&nbsp;&nbsp;メニューグループ</FONT></TD>
		<TD width="300px">
			<SELECT multiple size="3" id="MenuGoupList" name="txtMenuGroup" style="width:100%;">
				<% Call csMakeList(agstrMenuGroup,0,1,"NOSELECT",True,aglngMenuGroupCnt) %>			
			</SELECT></TD>
		<TD class="tdHead" width="150px">
			<FONT class="font01">&nbsp;&nbsp;メニュー部門</FONT></TD>
		<TD width="300px">
			<SELECT multiple size="3" id="MenuBumonList" name="txtMenuBumon" style="width:100%;">
				<% Call csMakeList(xTemp,1,2,"NOSELECT",true,xTempCnt) %>			
			</SELECT></TD>
	</TR>
	<% '=========== メニュー分類１、メニュー分類２ =========== %>
	<TR>
		<TD class="tdHead" width="150px">
			<FONT class="font01">&nbsp;&nbsp;メニュー分類1</FONT></TD>
		<TD width="300px">
			<SELECT multiple size="3" id="MenuBunrui1List" name="txtMenuBunrui1" style="width:100%;">
				<% Call csMakeList(agstrMenuBunrui1,0,1,"NOSELECT",true,aglngMenuBunrui1Cnt) %>			
			</SELECT></TD>
		<TD class="tdHead" width="150px">
			<FONT class="font01">&nbsp;&nbsp;メニュー分類2</FONT></TD>
		<TD width="300px">
			<SELECT multiple size="3" id="MenuBunrui2List" name="txtMenuBunrui2" style="width:100%;">
				<% Call csMakeList(agstrMenuBunrui2,0,1,"NOSELECT",true,aglngMenuBunrui2Cnt)%>			
			</SELECT></TD>
	</TR>
	<% '=========== メニューコード、メニュー名称 =========== %>
	<TR height="22px">
		<TD class="tdHead" width="150px">
			<FONT class="font01">&nbsp;&nbsp;メニューコード</FONT></TD>
		<TD width="300px">
			<INPUT type="text" name="txtMenuCdFrom" style="width:130px;" maxlength="14" style="text-align:right">
			～
			<INPUT type="text" name="txtMenuCdTo" style="width:130px;" maxlength="14" style="text-align:right"></TD>
		<TD class="tdHead" width="150px">
			<FONT class="font01">&nbsp;&nbsp;メニュー名称</FONT></TD>
		<TD width="300px" align="left">
			＊<INPUT type="text" name="txtMenuName" style="width:150px;" maxlength="50">＊</TD>
	</TR>
	<% '=========== 基準日 =========== %>
	<TR height="22px">
		<TD class="tdHead" width="150px">
			<FONT class="font01">&nbsp;&nbsp;基準日</FONT></TD>
		<TD colspan="3">
			<SELECT size='1' name='selDateY' id='idSelYear' style='HEIGHT:20px; WIDTH:55px' onchange="afGetYoubi();">
			<%For xIdx = datepart("yyyy",agstrDateTime)-2 To datepart("yyyy",agstrDateTime)+2%>
				<OPTION value='<%=xIdx%>'<%If (xIdx = datepart("yyyy",agstrDateTime)) Then Response.Write(" selected") End If%>><%=xIdx%></OPTION>
			<%Next%>
			</SELECT>年
			<SELECT size='1' name='selDateM' id='idSelMonth' style='HEIGHT:20px; WIDTH:40px' onchange="afGetYoubi();">
			<%For xIdx = 1 To 12%>
				<OPTION value='<%=Right("0" & xIdx, 2)%>'<%If (xIdx = datepart("m",agstrDateTime)) Then Response.Write(" selected") End If%>><%=xIdx%></OPTION>
			<%Next%>
			</SELECT>月 	
			<SELECT size='1' name='selDateD' id='idSelDay' style='HEIGHT:20px; WIDTH:40px' onchange="afGetYoubi();">
			<%For xIdx = 1 To 31 %>
				<OPTION value='<%=Right("0" & xIdx, 2)%>'<%If (xIdx = datepart("d",agstrDateTime)) Then Response.Write(" selected") End If%>><%=xIdx%></OPTION>
			<%Next %>
			</SELECT>日
			<FONT id='idYoubi'></FONT>
			<img src="../../../food/common_t/images/calender/calender.gif" class="point imgCalender" style="vertical-align:middle"
			 alt="カレンダーを表示します" title="カレンダーを表示します" onclick="asShowCalendar()">
		</TD>
	</TR>
	<% '▼▼▼▼▼▼▼▼▼ 商品情報 ▼▼▼▼▼▼▼▼▼ %>
	<TR height="22px">
		<TD class="tdHead" colspan=4 align="center">
			<FONT class="font01">商品情報</FONT></TD>
	</TR>
	<% '=========== 商品名称 =========== %>
	<TR height="22px">
		<TD class="tdHead" width="150px">
			<FONT class="font01">&nbsp;&nbsp;商品名称</FONT></TD>
	    <TD colspan="3">
	        ＊<INPUT type="text" name="txtShohinName" style="width:400px;" maxlength="120" value="<%=request("txtShohinName")%>">＊</TD>
	</TR>
	<% '=========== メーカー名 =========== %>
	<TR>
		<TD nowrap class="tdHead" height="100%" align="left" width="15%">
			<TABLE style="width:100%; height:100%; vertical-align:middle;" border="0" cellspacing="0" cellpadding="0">
				<TR style="height:100%;vertical-align:middle;">
					<TD nowrap>
						<FONT color="white">&nbsp;&nbsp;メーカー名</FONT>
					</TD>
					<TD width="60px" style="text-align:right;">
						<TABLE width="100%" height="100%" align="center" border="0" cellspacing="0" cellpadding="0">
							<TR>
								<TD align="right">
									<INPUT type="button" value="選択" style="Width:60px;background-color:tomato;color:white" id="btnSelMaker" name="rstSelMaker" 
									   onclick="asjMakerSubWinOpen('1');">
								</TD>
							</TR>
							<TR>
								<TD align="right">
									<INPUT type="button" value="削除" style="Width:60px;background-color:tomato;color:white" id="btnDelMaker" name="rstDelMaker" 
									       onclick="OptionDelete('1');">
								</TD>
							</TR>
						</TABLE>
					</TD>
				</TR>
			</TABLE>
		</TD>
	    <TD nowrap width="35%">
			<SELECT size=4 style="width:100%;" id="selMakerName" name="selMakerName" multiple>
				<%If Request("hidMakerName") <> "" Then 
				    xselMakerName = split(request("hidMakerName"),",")%>					
					<%For xIdx=0 To Ubound(xselMakerName)%>
					<OPTION value="<%= xselMakerName(xIdx) %>"><%= xselMakerName(xIdx) %></OPTION>
					<%Next%>
				<%End If%>
			</SELECT>
	    </TD>

	<% '=========== JICFSカテゴリ =========== %>

		<TD nowrap class="tdHead" height="100%" align="left" width="15%">
			<TABLE style="width:100%; height:100%; vertical-align:middle;" border="0" cellspacing="0" cellpadding="0">
				<TR style="height:100%;vertical-align:middle;">
					<TD nowrap>
						<FONT color="white">&nbsp;&nbsp;JICFSカテゴリ</FONT>
					</TD>
					<TD width="60px" style="text-align:right;">
						<TABLE width="100%" height="100%" align="center" border="0" cellspacing="0" cellpadding="0">
							<TR>
								<TD align="right">
									<INPUT type="button" value="選択" style="Width:60px;background-color:tomato;color:white" id="btnSelJICFS" name="rstSelJICFS" 
										   onclick="asjMakerSubWinOpen('2');">
								</TD>
							</TR>
							<TR>
								<TD align="right">
									<INPUT type="button" value="削除" style="Width:60px;background-color:tomato;color:white" id="btnDelJICFS" name="rstDelJICFS" 
										   onclick="OptionDelete('2');">
								</TD>
							</TR>
						</TABLE>
					</TD>
				</TR>
			</TABLE>
		</TD>
	    <TD nowrap width="35%">
			<SELECT size=4 style="width:100%;" id="selJICFS" name="selJICFS" multiple>
				<%If request("hidJICFS") <> "" Then 
				    xselhidJICFS = split(request("hidJICFS"),",")
				    xselhidJICFSName = split(request("hidJICFSName"),",")%>
					<%For xIdx=0 To Ubound(xselhidJICFS)%>
					<OPTION value="<%= xselhidJICFS(xIdx) %>"><%= xselhidJICFSName(xIdx) %></OPTION>
					<%Next%>
				<%End If%>		    
			</SELECT>
	    </TD>
	</TR>

	<% '=========== アレルゲン情報 =========== %>
	<TR>
		<TD class="tdHead" width="150px" rowspan="2">
			<FONT class="font01">&nbsp;&nbsp;アレルゲン情報</FONT></TD>
		<TD colspan="3" rowspan="1">
			<SELECT name="selAllergen" size="1" style="width:20%;" onchange="afOnChangeSelAllergen(this);">	
			    <OPTION value="" selected>全て</OPTION>
			    <OPTION value="1"<%If CStr(request("selAllergen")) = "1" Then Response.Write(" selected") End If%>>1:含む</OPTION>
			    <OPTION value="2"<%If CStr(request("selAllergen")) = "2" Then Response.Write(" selected") End If%>>2:含まない</OPTION>
			    <OPTION value="0"<%If CStr(request("selAllergen")) = "0" Then Response.Write(" selected") End If%>>0:未入力</OPTION>
			    <OPTION value="*"<%If CStr(request("selAllergen")) = "*" Then Response.Write(" selected") End If%>>*:後日登録</OPTION>
			</SELECT>
			<label for="chkAllergen">
				<INPUT type="checkbox" id="chkAllergen" name="chkAllergen" onclick="afCheckAllergen()"
				 value="ON"
				 <%If CStr(request("chkAllergen")) = "ON" Then Response.Write(" checked") End If%>
				 />全てチェック
			</label>
			&nbsp;&nbsp;
			<label for="chkAllergenCont">
				<INPUT type="checkbox" id="chkAllergenCont" name="chkAllergenCont"
				 value="ON"
				 <%If CStr(request("chkAllergenCont")) = "ON" Then Response.Write(" checked") End If%>
				 <%If CStr(Request("selAllergen")) <> "1" then Response.Write(" disabled")%>
				 />製造工場のｱﾚﾙｹﾞﾝｺﾝﾀﾐ注意喚起を含む
			</label>
		</TD>
	</TR>
	<TR>
        <TD colspan="3" rowspan="1">
			<TABLE border="0" cellspacing="0" cellpadding="0" width="100%">
				<%xIdx = 0%>
				<%Do While 1%>
				<TR>
					<%For xJdx = 1 To 7 %>
 	                <TD width="14%" align="left">
 						<%
 						'チェックするかどうか判断
 						blnAlrgChkFlg = False
 						If CStr(request("checkAllergen")) <> "" Then
							xcheckAllergen = split(request("checkAllergen"),", ")
							For xKdx=0 To Ubound(xcheckAllergen)
	                            If Cstr(apstrAllergenTbl(1,xIdx)) = xcheckAllergen(xKdx) then
									blnAlrgChkFlg = True
 								End If
 							Next
 						End If
 						%>
						<label for="checkAllergen_<% = xIdx %>">
							<INPUT type="checkbox" id="checkAllergen_<% = xIdx %>" name="checkAllergen"
							 value="<%= apstrAllergenTbl(1,xIdx) %>"
							 <%If blnAlrgChkFlg Then Response.Write(" checked") End If%>
							 /><%= apstrAllergenTbl(1,xIdx) %>
						</label>
					</TD>
						<%
						'すべての項目を出力したらループを抜ける
				        xIdx=xIdx+1
                        If apintAllergenCnt-1 < xIdx Then
                            Exit Do
                        End If
						%>
				    <%Next%>
				</TR>
				<%Loop%>
			</TABLE></TD>
	</TR>
	<% '=========== 原産国 =========== %>
	<TR height="22px">
		<TD class="tdHead" width="150px">
			<FONT class="font01">&nbsp;&nbsp;原産国</FONT></TD>
	    <TD colspan="3">
	        <SELECT name="selGensanCu" size="1">	
				<OPTION value="" selected>全て</OPTION>
				<%For xIdx = 0 To apintOrignCntryCnt - 1 %>
				<OPTION value="<%= apstrOrignCntryTbl(0,xIdx) %>"<%If CStr(request("selGensanCu")) = CStr(apstrOrignCntryTbl(0,xIdx)) Then Response.Write(" selected") End If%>><%= apstrOrignCntryTbl(1,xIdx) %></OPTION>
				<%Next%>
				<OPTION value="NULL"<%If CStr(request("selGensanCu")) = "NULL" Then Response.Write(" selected") End If%>>未入力</OPTION>
			</SELECT>
			＊<INPUT type="text" name="txtGensanCu" style="width:400px;" maxlength="200" value="<%=request("txtGensanCu")%>">＊
			<label for="chkGensanCu">
				<INPUT type="checkbox" id="chkGensanCu" name="chkGensanCu"
				 onfocus="this.focus();"
				 <%If request("chkGensanCu") = "on" Then Response.Write("checked")%>
				 />含まない
			</label>
		</TD>
	</TR>
	<% '=========== 原材料 =========== %>
	<TR height="22px">
		<TD class="tdHead" width="150px">
			<FONT class="font01">&nbsp;&nbsp;原材料</FONT></TD>
	    <TD colspan="3">
			＊<INPUT type="text" name="txtGenzairyo" style="width:600px;" maxlength="200" value="<%=request("txtGenzairyo")%>">＊
			<label for="rdoGenzairyo_0">
				<INPUT type="radio" id="rdoGenzairyo_0" name="rdoGenzairyo" onfocus="this.focus();" value="0">AND
			</label>
			<label for="rdoGenzairyo_1">
			    <INPUT type="radio" id="rdoGenzairyo_1" name="rdoGenzairyo" onfocus="this.focus();" value="1" checked>OR
			</label>
		</TD>
	</TR>
	<% '=========== 原材料原産地 =========== %>
	<TR height="22px">
		<TD class="tdHead" width="150px">
			<FONT class="font01">&nbsp;&nbsp;原材料原産地</FONT></TD>
	    <TD colspan="3">
			＊<INPUT type="text" name="txtGenzairyoGensanCu" style="width:550px;" maxlength="200" value="<%=request("txtGenzairyoGensanCu")%>">＊

			<label for="rdoGenzairyoGensanCu_0">
				<INPUT type="radio" id="rdoGenzairyoGensanCu_0" name="rdoGenzairyoGensanCu" onfocus="this.focus();"
				 value="0"
				 />AND
			</label>
			<label for="rdoGenzairyoGensanCu_1">
			    <INPUT type="radio" id="rdoGenzairyoGensanCu_1" name="rdoGenzairyoGensanCu" onfocus="this.focus();"
			     value="1"
			     checked
			     />OR
			</label>
			<label for="rdoGenzairyoGensanCu_2">
				<INPUT type="radio" id="rdoGenzairyoGensanCu_2" name="rdoGenzairyoGensanCu" onfocus="this.focus();"
				 value="2"
				 />含まない
			</label>
		</TD>
	</TR>
	<% '=========== 主原料の遺伝子 =========== %>
	<TR height="22px">
		<TD class="tdHead" width="150px">
			<FONT class="font01">&nbsp;&nbsp;主原料の遺伝子</FONT></TD>
	    <TD colspan="3">
			<SELECT name="selShgenryo" size="1">
				<OPTION value="" selected>全て</OPTION>
				<OPTION value="1"<%If CStr(request("selShgenryo")) = "1" Then Response.Write(" selected") End If%>>1:GMO</OPTION>
				<OPTION value="2"<%If CStr(request("selShgenryo")) = "2" Then Response.Write(" selected") End If%>>2:NONGMO</OPTION>
				<OPTION value="3"<%If CStr(request("selShgenryo")) = "3" Then Response.Write(" selected") End If%>>3:不分別</OPTION>
				<OPTION value="4"<%If CStr(request("selShgenryo")) = "4" Then Response.Write(" selected") End If%>>4:対象外</OPTION>
				<OPTION value="null"<%If CStr(request("selShgenryo")) = "null" Then Response.Write(" selected") End If%>>null:未入力</OPTION>
			</SELECT></TD>
	</TR>
	<% '▼▼▼▼▼▼▼▼▼ 出力情報 ▼▼▼▼▼▼▼▼▼ %>
	<TR height="22px">
		<TD class="tdHead" colspan=4 align="center">
			<FONT class="font01">出力情報</FONT></TD>
	</TR>
	<% '=========== 出力パターン、レシピ展開表示 =========== %>
	<TR height="22px">
		<TD class="tdHead" width="150px">
			<FONT class="font01">&nbsp;&nbsp;出力パターン</FONT></TD>
		<TD colspan="1">
			<SELECT size="1" id="TemplateList" name="txtTemplate" style="width:100%;">
				<%Call csMakeList(agstrTemplate,0,1,Null,False,aglngTemplateCnt)%>
			</SELECT></TD>
		<TD class="tdHead" width="150px">
			<FONT class="font01">&nbsp;&nbsp;レシピ展開</FONT></TD>
		<TD>
			<label for="rdoHanseihin_2">
				<INPUT type="radio" value="2" id="rdoHanseihin_2" name="rdoHanseihin" checked>全て
			</label>
			<label for="rdoHanseihin_1">
				<INPUT type="radio" value="1" id="rdoHanseihin_1" name="rdoHanseihin">2階層
			</label>
			<label for="rdoHanseihin_0">
				<INPUT type="radio" value="0" id="rdoHanseihin_0" name="rdoHanseihin">1階層
			</label>
			<label for="rdoHanseihin_3">
				<INPUT type="radio" value="3" id="rdoHanseihin_3" name="rdoHanseihin">ﾒﾆｭｰのみ
			</label>
		</TD>
	</TR>

</TABLE>
<TABLE>
	<% '▼▼▼▼▼▼▼▼▼ 操作ボタン ▼▼▼▼▼▼▼▼▼ %>
	<TR>
		<TD>
			<INPUT type="reset" style="width:150px;height:25px;background-color:tomato;color:white;font-size:10pt;font-weight:bold;" 
				   onclick="asOnload();frmMeisai.reset();frmMeisai.action='meisai.asp';frmMeisai.target='fraMeisai';frmMeisai.submit();" value="リセット" name="tnReset2"></TD>
		<TD width="50px"></TD>
		<TD>
			<INPUT type="button" style="width:150px;height:25px;background-color:tomato;color:white;font-size:10pt;font-weight:bold;" 
				   onclick="if(afOnclickOutput()){frmMeisai.hidPhase.value='1';frmMeisai.hidTemplate.value=frmMeisai.txtTemplate.value;frmMeisai.submit();}" value="Excel出力" name="btnOutput2"></TD>
		<TD width="50px"></TD>
		<TD>
		<INPUT type="button" style="width:150px;height:25px;background-color:tomato;color:white;font-size:10pt;font-weight:bold;" 
				   onclick="if(afOnclickOutput()){frmMeisai.hidPhase.value='2';frmMeisai.hidTemplate.value=frmMeisai.txtTemplate.value;frmMeisai.submit();}" value="CSV出力" name="btnOutput4"></TD>
	</TR>
</TABLE>
<INPUT type ="hidden" name="hidPhase" value=1>
<INPUT type ="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
<INPUT type ="hidden" name="hidDateTime" value="<%=agstrDateTime%>">
<INPUT type ="hidden" name="hidTemplate" value="">
<INPUT type ="hidden" name="hidJICFS">
<INPUT type ="hidden" name="hidJICFSName">
<INPUT type ="hidden" name="hidMakerName">
</CENTER>
</FORM>
<%'*****カレンダー用*******************************************'%>
<div id="divCalenderBack" onclick="csCloseCalender();">&nbsp;</div>
<div id="divCalender" height="100%" align="center" style=""></div>
<script src="../../../food/common/javascript/jquery.js"></script>
<script src="../../../safetyfood/common/calender.js"></script>
<script language="javascript">
<!--
//カレンダー表示
function asShowCalendar() {
	csSetCalender('idSelYear','idSelMonth','idSelDay','基準日', null, afGetYoubi,'<% = datepart("yyyy",agstrDateTime)-2 %>','<% = datepart("yyyy",agstrDateTime)+2 %>', 10, 10);
}
//-->
</script>
<%'*****カレンダー用ここまで***********************************'%>
</BODY>
</HTML>

<%
End Sub
%>

<%'JAVA SCRIPT%>
<SCRIPT language="javascript">
<!--
//終了日 曜日セット
function afGetYoubi()
{
	<% csGetDayname "frmMeisai.selDateY", "frmMeisai.selDateM", "frmMeisai.selDateD","idYoubi" %>
}
//店舗変更時
function afChgTenpo()
{
	<%if agintKbn = "1" then  %>
    //親子コンボ
    csChgSecondListValue(frmMeisai.txtMenuBumon,frmMeisai.txtTenpo.selectedIndex,null
        ,false,true,valMenuBumon_Tenpo,lstMenuBumon_Tenpo,cntMenuBumon_Tenpo);
    <%end if%>
}
//-->
</SCRIPT>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  機能概要    : ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数        : apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2008/12/02 Ver 8.12.2 新規作成  by M.Iiduka
'************************************************************************
Dim apstrMsg	'ﾒｯｾｰｼﾞ

	select case apintMsgCd
	case 1
		apstrMsg = "対象店舗がありません"
	case 2
		apstrMsg = "メニューグループマスタを登録してください"
	case 3
		apstrMsg = "メニュー部門マスタを登録してください"
	case 4
		apstrMsg = "ファイルダウンロードに失敗しました"	
	case 5
		apstrMsg = "出力パターンを登録してください"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	case 100
		apstrMsg = "正常に終了しました"	
	end select	

	'HTML作成
%>	
<BODY>
<CENTER>
<TABLE border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<TR align="center">
	<TD nowrap align="center">
		<FONT color="red"><STRONG><% = apstrMsg %><STRONG></FONT></TD>
</TR>
</TABLE>
</CENTER>
</BODY>
</HTML>
<%
End sub
%>