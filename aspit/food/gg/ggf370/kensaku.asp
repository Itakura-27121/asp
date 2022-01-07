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
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  機能概要	: 検索画面を表示
'*  備考		:
'*  更新履歴	: Rev 11.3.31 新規作成 by 宮本
'*				: Rev 11.6.23 取扱商品グループ、出力順を条件に追加 by 鈴木
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
    '■ 物流センター利用企業CD
    Const P_CON_BUTSURYU_KIGYO_CODE = "92005000"
    Const P_CON_BUTSURYU_SHIIRESAKI_CODE = "11101692"

	'■ 変数宣言
	Dim apintErrorCd			'エラー処理コード
	Dim apblnShiiresakiFlag		'仕入先ユーザフラグ
	Dim apstrSysDate			'システム日付
	'前画面情報保持変数
	Dim apblnFlgReload			'再読込みフラグ
	Dim apstrShiireButsuryuCd	'選択仕入先+物流センターCD
	Dim aplngSelShiireCd		'選択仕入先CD
	Dim apintSelButuryuCd		'選択物流センターCD
	'SELECT配列 - 物流センター
	Dim agstrButsuryuTbl()		'物流センター保存配列
	Dim aglngButsuryuCnt		'物流センター保存件数
	Dim agstrButsuryuFlg		'戻り値
	'SELECT配列 - 入力区分
	Dim agstrNyuryokuTbl()		'配列
	Dim aglngNyuryokuCnt		'件数
	Dim agstrNyuryokuFlg		'戻り値
	'SELECT配列 - 入出庫区分
	Dim agstrNyusyukkoTbl()		'配列
	Dim aglngNyusyukkoCnt		'件数
	Dim agstrNyusyukkoFlg		'戻り値
	'SELECT配列 - 移動先
	Dim agstrIdousakiTbl()		'配列
	Dim aglngIdousakiCnt		'件数
	Dim agstrIdousakiFlg		'戻り値
	'SELECT配列 - 取扱商品グループデータ
	Dim agstrToriatsukaiTbl()	'配列
	Dim aglngToriatsukaiCnt		'件数
	Dim agstrToriatsukaiFlg		'戻り値
	'SELECT配列 - 仕入先
	Dim agstrShiiresakiTbl()	'配列
	Dim aglngShiiresakiCnt		'件数
	Dim agstrShiiresakiFlg		'戻り値
	'SELECT配列 - ロケーション
	Dim agstrLocationTbl()		'配列
	Dim aglngLocationCnt		'件数
	Dim agstrLocationFlg		'戻り値
	'SELECT配列 - 大分類
	Dim agstrDaibunruiTbl()		'配列
	Dim aglngDaibunruiCnt		'件数
	Dim agstrDaibunruiFlg		'戻り値


%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/tablet.js"></script>
<script src="../../common/javascript/calender.js"></script>

<script Language="JavaScript">
<!--
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
	
<%
	Call csFuncChkSyokuzaiCd
%>
//クッキーセット
function asSetDispCnt()
{
	csSetCookie("DefaultKensu",frmKensaku.hidHyoujiKensu.value);
	csSetCookie("DefaultNyuryoku",frmKensaku.hidNyuryoku.value);
	csSetCookie("DefaultNyusyukko",frmKensaku.selNyusyukko.value);
	csSetCookie("DefaultOrder",frmKensaku.hidOrder.value);
}
//入力チェック処理
function afChkSearch()
{
  //食材コードチェック
	if(document.frmKensaku.txtSyokuFrom.value != ""){
		//--- 不正文字チェック
	    if (csFuncChkSyokuzaiCd(document.frmKensaku.txtSyokuFrom,"食材コード(From)",true)==false){return false;}
		//--- 桁数チェック
		<% csChkLength "frmKensaku.txtSyokuFrom", 13 %>
	}
	if(document.frmKensaku.txtSyokuTo.value != ""){
		//--- 不正文字チェック
	    if (csFuncChkSyokuzaiCd(document.frmKensaku.txtSyokuTo,"食材コード(To)",true)==false){return false;}
		//--- 桁数チェック
		<% csChkLength "frmKensaku.txtSyokuTo", 13 %>
	}
	if(document.frmKensaku.txtSyokuFrom.value != "" & document.frmKensaku.txtSyokuTo.value != ""){
		//--- 大小チェック
		<% csNumcompare "frmKensaku.txtSyokuFrom","frmKensaku.txtSyokuTo" %>
	}
  //食材名称チェック
	if(document.frmKensaku.txtSyokuNm.value != ""){
		//食材名Byteチェック
		<% csChkLength "frmKensaku.txtSyokuNm", 50 %>
		//食材名Sqlチェック
		<% csChkSQL "frmKensaku.txtSyokuNm" %>
	}
	return true;
}

//デフォルト表示順設定
function asSetKensu(xFlg)
{
	//表示件数
	var jchkNo
	jchkNo = csGetCookie("DefaultKensu");
	if (jchkNo==""){jchkNo=15}
	//カレンダー
	if (xFlg == 1){
		document.getElementById('idCalender').style.display='block'
	}
	if 	(xFlg == 1){
		//物流ｾﾝﾀｰ
		//入力リセット時に再設定
		frmKensaku.selButsuryu.value=frmKensaku.hidaplngReloadButsuryuCd.value;
	}
	frmKensaku.hidHyoujiKensu.value=jchkNo;
	//入力区分
	var jradNyuryoku
	jradNyuryoku = frmKensaku.hidNyuryoku.value;
	switch(Number(jradNyuryoku)){
	case 1:
		//実在庫選択時、入出庫区分：選択不可、移動先リスト：選択不可
	    document.frmKensaku.selNyusyukko.setAttribute("disabled", true);
	    document.frmKensaku.selIdousaki.setAttribute("disabled", true);
		if (document.frmKensaku.selIdousaki.value !=""){
			frmKensaku.selIdousaki[0].selected = false
		}
		csChgSecondListValue(frmKensaku.selNyusyukko,frmKensaku.radNyuryoku[0].value,null,true,false,valNyusyukko,txtNyusyukko,cntNyusyukko);
		break;
	case 2:
		//入庫選択時、入出庫区分：選択可、移動先リスト：選択不可
	    document.frmKensaku.selNyusyukko.removeAttribute("disabled");
		document.frmKensaku.selIdousaki.setAttribute("disabled", true);
		if (document.frmKensaku.selIdousaki.value !=""){
			frmKensaku.selIdousaki[0].selected = false
		}
		csChgSecondListValue(frmKensaku.selNyusyukko,frmKensaku.radNyuryoku[1].value,null,true,true,valNyusyukko,txtNyusyukko,cntNyusyukko);
		break;
	case 3:
		//出庫選択時、入出庫区分：選択可、移動先リスト：選択不可
	    document.frmKensaku.selNyusyukko.removeAttribute("disabled");
		document.frmKensaku.selIdousaki.setAttribute("disabled", true);
		if (document.frmKensaku.selIdousaki.value !=""){
			frmKensaku.selIdousaki[0].selected = false
		}
		csChgSecondListValue(frmKensaku.selNyusyukko,frmKensaku.radNyuryoku[2].value,null,true,true,valNyusyukko,txtNyusyukko,cntNyusyukko);
		break;
	case 4:
		//移動選択時、入出庫区分：選択不可、移動先リスト：選択可
	    document.frmKensaku.selNyusyukko.setAttribute("disabled", true);
	    document.frmKensaku.selIdousaki.removeAttribute("disabled");
		if (document.frmKensaku.selIdousaki.value !=""){
			frmKensaku.selIdousaki[0].selected = true
		}
		csChgSecondListValue(frmKensaku.selNyusyukko,frmKensaku.radNyuryoku[3].value,null,true,false,valNyusyukko,txtNyusyukko,cntNyusyukko);
		break;
	case 5:
		//指定なし選択時、入出庫区分：選択不可、移動先リスト：選択不可
	    document.frmKensaku.selNyusyukko.setAttribute("disabled", true);
	    document.frmKensaku.selIdousaki.setAttribute("disabled", true);
		if (document.frmKensaku.selIdousaki.value !=""){
			frmKensaku.selIdousaki[0].selected = false
		}
		csChgSecondListValue(frmKensaku.selNyusyukko,frmKensaku.radNyuryoku[4].value,null,true,false,valNyusyukko,txtNyusyukko,cntNyusyukko);
		break;
	}
	document.frmKensaku.hidNyuryoku.value=jradNyuryoku;
}

// 入力区分押下時処理
function afOnClickNyuryokuKubun(apKubun)
{
	switch(Number(apKubun)){
		case 1:
			//実在庫選択時、入出庫区分：選択不可、移動先リスト：選択不可
		    document.frmKensaku.selNyusyukko.setAttribute("disabled", true);
		    document.frmKensaku.selIdousaki.setAttribute("disabled", true);
			if (document.frmKensaku.selIdousaki.value !=""){
				frmKensaku.selIdousaki[0].selected = false
			}
			csChgSecondListValue(frmKensaku.selNyusyukko,frmKensaku.radNyuryoku[0].value,null,true,false,valNyusyukko,txtNyusyukko,cntNyusyukko);
			break;
		case 2:
			//入庫選択時、入出庫区分：選択可、移動先リスト：選択不可
		    document.frmKensaku.selNyusyukko.removeAttribute("disabled");
			document.frmKensaku.selIdousaki.setAttribute("disabled", true);
			if (document.frmKensaku.selIdousaki.value !=""){
				frmKensaku.selIdousaki[0].selected = false
			}
			csChgSecondListValue(frmKensaku.selNyusyukko,frmKensaku.radNyuryoku[1].value,null,true,true,valNyusyukko,txtNyusyukko,cntNyusyukko);
			break;
		case 3:
			//出庫選択時、入出庫区分：選択可、移動先リスト：選択不可
		    document.frmKensaku.selNyusyukko.removeAttribute("disabled");
			document.frmKensaku.selIdousaki.setAttribute("disabled", true);
			if (document.frmKensaku.selIdousaki.value !=""){
				frmKensaku.selIdousaki[0].selected = false
			}
			csChgSecondListValue(frmKensaku.selNyusyukko,frmKensaku.radNyuryoku[2].value,null,true,true,valNyusyukko,txtNyusyukko,cntNyusyukko);
			break;
		case 4:
			//移動選択時、入出庫区分：選択不可、移動先リスト：選択可
		    document.frmKensaku.selNyusyukko.setAttribute("disabled", true);
		    document.frmKensaku.selIdousaki.removeAttribute("disabled");
			for (i=0; i<frmKensaku.selIdousaki.length; i++) {
				frmKensaku.selIdousaki[i].selected = (i==0);
			}
			csChgSecondListValue(frmKensaku.selNyusyukko,frmKensaku.radNyuryoku[3].value,null,true,false,valNyusyukko,txtNyusyukko,cntNyusyukko);
			break;
		case 5:
			//指定なし選択時、入出庫区分：選択不可、移動先リスト：選択不可
		    document.frmKensaku.selNyusyukko.setAttribute("disabled", true);
		    document.frmKensaku.selIdousaki.setAttribute("disabled", true);
			if (document.frmKensaku.selIdousaki.value !=""){
				frmKensaku.selIdousaki[0].selected = false
			}
			csChgSecondListValue(frmKensaku.selNyusyukko,frmKensaku.radNyuryoku[4].value,null,true,false,valNyusyukko,txtNyusyukko,cntNyusyukko);
			break;
	}
	document.frmKensaku.hidNyuryoku.value = apKubun;
	
}

// 表示条件押下時処理
function afOnClickHyojiJyoken(apKubun)
{
	document.frmKensaku.radHyoujiJouken.value = apKubun;
	document.frmKensaku.hidHyoujiJouken.value = apKubun;
}

// 入力リセットボタン押下処理
function afOnClickResetBtn()
{
	afInnerHTML(0);
	frmKensaku.reset();
	frmKensaku.hidReset.value=1;
	asSetKensu(1);
	// 画面更新
	frmKensaku.action='kensaku.asp';
	frmKensaku.target='fraKensaku';
	frmKensaku.selButsuryu[0].selected = true;
	frmKensaku.selButsuryu.onchange();
	//frmKensaku.submit();
}

//対象年月チェックボックス押下処理
function afCheck_Taisyo()
{
	if(document.frmKensaku.hidDayOnOffFlg.value == 0){
	//カレンダー非表示
		document.frmKensaku.hidDayOnOffFlg.value = 1;
		document.getElementById('idCalender').style.display='none';
	}else{
	//カレンダー表示
		document.frmKensaku.hidDayOnOffFlg.value = 0;
		document.getElementById('idCalender').style.display='block';
	}
	//hiddenに一旦格納
	//対象日付YEAR
	document.frmKensaku.hidTaisyoFrom_Year.value = document.frmKensaku.TaisyoFrom_Year.value;
	//対象日付MONTH
	document.frmKensaku.hidTaisyoFrom_Month.value = document.frmKensaku.TaisyoFrom_Month.value;
	//対象日付DAY
	document.frmKensaku.hidTaisyoFrom_Day.value = document.frmKensaku.TaisyoFrom_Day.value;
}

//対象年月チェックボックス押下時対象日付設定処理
function afSet_Taisyo()
{
	//hiddenより取得
	//対象日付YEAR
	document.frmKensaku.TaisyoFrom_Year.value = document.frmKensaku.hidTaisyoFrom_Year.value;
	//対象日付MONTH
	document.frmKensaku.TaisyoFrom_Month.value = document.frmKensaku.hidTaisyoFrom_Month.value;
	//対象日付DAY
	document.frmKensaku.TaisyoFrom_Day.value = document.frmKensaku.hidTaisyoFrom_Day.value;
	if(document.frmKensaku.hidDayOnOffFlg.value == 0){
	//カレンダー表示
		//日付設定後曜日を設定する
		//日付が非表示の場合は曜日を設定しない
		afGetYoubiFrom();
	}
}

// 物流ｾﾝﾀｰ変更時、値再設定処理
function asSetHiddenData()
{
	//対象年月チェックボックス
	if(document.frmKensaku.hidchkHyouji.value == 1){
		document.frmKensaku.chkHyouji.checked = true
		document.getElementById('idCalender').style.display='none';
	}else{
		document.frmKensaku.chkHyouji.checked = false
		document.getElementById('idCalender').style.display='block';
	}
	afInnerHTML(1);
	//対象日付YEAR
	document.frmKensaku.TaisyoFrom_Year.value = document.frmKensaku.hidTaisyoFrom_Year.value;
	//対象日付MONTH
	document.frmKensaku.TaisyoFrom_Month.value = document.frmKensaku.hidTaisyoFrom_Month.value;
	//対象日付DAY
	document.frmKensaku.TaisyoFrom_Day.value = document.frmKensaku.hidTaisyoFrom_Day.value;
	//入出庫区分
	document.frmKensaku.selNyusyukko.value = document.frmKensaku.hidNyusyukko.value;
	//仕入先名
	document.frmKensaku.selShiiresaki.value = document.frmKensaku.hidShiiresaki.value;
	if(document.frmKensaku.hidComType.value != 2){
	//企業本部ログイン時
		//大分類名
		document.frmKensaku.selDaibunrui.value = document.frmKensaku.hidDaibunrui.value;
	}
	//食材コードFROM
	document.frmKensaku.txtSyokuFrom.value = document.frmKensaku.hidSyokuFrom.value;
	//食材コードTO
	document.frmKensaku.txtSyokuTo.value = document.frmKensaku.hidSyokuTo.value;
	//食材名
	document.frmKensaku.txtSyokuNm.value = document.frmKensaku.hidSyokuNm.value;
	
	if(document.frmKensaku.hidchkHyouji.value == 0){
		//日付設定後曜日を設定する
		//日付が非表示の場合は曜日を設定しない
		afGetYoubiFrom();
	}
}


-->
</script>
</head>

<%

	Call csGetCookie
	Call csSetCookie
	
	Call asMain()
	
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.3.31 新規作成  by 宮本
'************************************************************************
	
	'システム・セッション値セット
	apintErrorCd        = 0
	apblnShiiresakiFlag = (Trim(CStr(Session("Wk_ComType"))) = CStr(CON_SIIRE))
	apstrSysDate        = Left(cfSetDatetime(), 10)
	
	'物流センター変更による再読込みかどうかをチェック
	apblnFlgReload = False
	If Trim(CStr(Request("selButsuryu"))) <> "" Then
		apblnFlgReload        = True
		apstrShiireButsuryuCd = Trim(CStr(Request("selButsuryu")))
		aplngSelShiireCd      = CLng(Left(apstrShiireButsuryuCd, 8))
		apintSelButuryuCd     = CInt(Right(apstrShiireButsuryuCd, 4))
	End If
	
	'検索条件の物流センターﾃﾞｰﾀ取得
	If Not afGetButsuryuCenter() Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'検索条件の入力区分ﾃﾞｰﾀ取得
	If Not afGetNyuryoku() Then
		Call asErrorHTML
		Exit Sub
	End If

	'検索条件の入出庫区分ﾃﾞｰﾀ取得
	If Not afGetNyusyukko() Then
		Call asErrorHTML
		Exit Sub
	End If

	'検索条件の移動先ﾃﾞｰﾀ取得
	If Not afGetIdousaki() Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'検索条件の取扱商品ｸﾞﾙｰﾌﾟﾃﾞｰﾀ取得
	If Not afGetToriatsukai() Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'仕入先ログイン以外時
 	If apblnShiiresakiFlag = False Then
		'検索条件の仕入先ﾃﾞｰﾀ取得
		If Not afGetShiiresaki() Then
			Call asErrorHTML
			Exit Sub
		End If
	End If

	'検索条件のﾛｹｰｼｮﾝ名ﾃﾞｰﾀ取得
	If Not afGetLocation() Then
		Call asErrorHTML
		Exit Sub
	End If

	'検索条件の大分類ﾃﾞｰﾀ取得
	If Not afGetDaibunrui() Then
		Call asErrorHTML
		Exit Sub
	End If
	
	Call asMakeMonth

	'HTML作成
	Call asMakeHTML
	
End Sub
%>

<%
Function afGetButsuryuCenter()
'************************************************************************
'*  関数名　　: function afGetButsuryuCenter() 
'*  機能概要　: 検索条件の物流センターﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.3.31 新規作成  by 宮本
'************************************************************************
	Dim xSql

	afGetButsuryuCenter = False
		
	xSql = ""
	xSql = xSql & "SELECT Right('0000000' + Convert(varchar,M_物流ｾﾝﾀｰ.仕入先CD),8) + Right('000' + Convert(varchar,M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD),4) AS 物流ｾﾝﾀｰCD"
	xSql = xSql & "     , M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰ名称"
	xSql = xSql & "  FROM M_物流ｾﾝﾀｰ"
	xSql = xSql & " INNER JOIN"
 	If apblnShiiresakiFlag = True then
		xSql = xSql & "       (SELECT DISTINCT 物流ｾﾝﾀｰCD"
		xSql = xSql & "             , 仕入先CD"
		xSql = xSql & "          FROM M_物流ｾﾝﾀｰ営業所関連"
		xSql = xSql & "         WHERE 仕入先CD = " & Trim(CStr(Session("wk_ComCD")))
	 	If Trim(CStr(Session("wk_BrcCD"))) <> "0" Then
			xSql = xSql & "           AND 営業所CD = " & Trim(CStr(Session("wk_BrcCD")))
	 	End If
		xSql = xSql & "       ) WK_物流ｾﾝﾀｰ関連"
	Else
		xSql = xSql & "       (SELECT DISTINCT 物流ｾﾝﾀｰCD"
		xSql = xSql & "             , 仕入先CD"
		xSql = xSql & "          FROM M_物流ｾﾝﾀｰ営業所店舗関連"
		If Trim(CStr(Session("wk_ComCD"))) = P_CON_BUTSURYU_KIGYO_CODE Then
            xSql = xSql & " WHERE 企業CD IN (SELECT DISTINCT 新企業CD "
            xSql = xSql & "                    FROM MNT_物流ｾﾝﾀｰ利用企業CD切替 WITH(NOLOCK) "
            xSql = xSql & "                 ) "
        Else
            xSql = xSql & " WHERE 企業CD = " & CStr(Session("wk_ComCD"))
        End If
		xSql = xSql & "       ) WK_物流ｾﾝﾀｰ関連"
	End If
	xSql = xSql & "    ON M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD = WK_物流ｾﾝﾀｰ関連.物流ｾﾝﾀｰCD"
	xSql = xSql & "   AND M_物流ｾﾝﾀｰ.仕入先CD   = WK_物流ｾﾝﾀｰ関連.仕入先CD"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD"
	'SQL実行
	agstrButsuryuFlg = cfMkArraySearchData(xSql, aglngButsuryuCnt, agstrButsuryuTbl, True)
	Select Case agstrButsuryuFlg
		Case SQL_NG
			apintErrorCd = SQL_NG
			Call csOutputLogTxt(Err.Number,"afGetButsuryuCenter(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error", "ggf370")
			Exit Function
		Case SQL_DATA_NONE
			apintErrorCd = 1
			Exit Function
	End Select
	
	'初期表示の場合、選択CDを初期化
	If apblnFlgReload = False Then
		apstrShiireButsuryuCd = Trim(CStr(agstrButsuryuTbl(0,0)))
		aplngSelShiireCd      = CLng(Left(apstrShiireButsuryuCd, 8))
		apintSelButuryuCd     = CLng(Right(apstrShiireButsuryuCd, 4))
	End If
	
	'正常終了
	afGetButsuryuCenter = True

End Function
%>

<%
Function afGetNyuryoku()
'************************************************************************
'*  関数名　　: function afGetNyuryoku() 
'*  機能概要　: 検索条件の入力ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.3.31 新規作成  by 宮本
'************************************************************************
	Dim xSql

	afGetNyuryoku = False
	
	xSql = ""
	xSql = xSql & "SELECT 入力区分"
	xSql = xSql & "  FROM M_入出庫区分"
	xSql = xSql & " GROUP BY 入力区分"
	'SQL実行
	agstrNyuryokuFlg = cfMkArraySearchData(xSql, aglngNyuryokuCnt, agstrNyuryokuTbl, True)
	Select Case agstrNyuryokuFlg
		Case SQL_NG
			apintErrorCd = SQL_NG
			Call csOutputLogTxt(Err.Number,"afGetNyuryoku(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error", "ggf370")
			Exit Function
		Case SQL_DATA_NONE
			apintErrorCd = 2
			Exit Function
	End Select
	
	'正常終了
	afGetNyuryoku = True

End Function
%>

<%
Function afGetNyusyukko()
'************************************************************************
'*  関数名　　: function afGetNyusyukko() 
'*  機能概要　: 検索条件の入出庫ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.3.31 新規作成  by 宮本
'************************************************************************
	Dim xSql

	afGetNyusyukko = False
	
	xSql = ""
	xSql = xSql & "SELECT 入力区分"
	xSql = xSql & "     , 入出庫区分"
	xSql = xSql & "     , 入出庫区分名"
	xSql = xSql & "     , 入出庫符号"
	xSql = xSql & "  FROM M_入出庫区分"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       入力区分"
	xSql = xSql & "     , 入出庫区分"
	'SQL実行
	agstrNyusyukkoFlg = cfMkArraySearchData(xSql, aglngNyusyukkoCnt, agstrNyusyukkoTbl, True)
	Select Case agstrNyusyukkoFlg
		Case SQL_NG
			apintErrorCd = SQL_NG
			Call csOutputLogTxt(Err.Number,"afGetNyusyukko(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error", "ggf370")
			Exit Function
		Case SQL_DATA_NONE
			apintErrorCd = 2
			Exit Function
	End Select
	
	'正常終了
	afGetNyusyukko = True

End Function
%>

<%
Function afGetIdousaki()
'************************************************************************
'*  関数名　　: function afGetIdousaki() 
'*  機能概要　: 検索条件の移動先ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.3.31 新規作成  by 宮本
'************************************************************************
	Dim xSql

	afGetIdousaki = False
		
	xSql = ""
	xSql = xSql & "SELECT Right('0000000' + Convert(varchar,仕入先CD),8) + Right('000' + Convert(varchar,物流ｾﾝﾀｰCD),4) AS 物流ｾﾝﾀｰCD"
	xSql = xSql & "     , 物流ｾﾝﾀｰ名称"
	xSql = xSql & "  FROM M_物流ｾﾝﾀｰ"
	xSql = xSql & " WHERE 仕入先CD = " & aplngSelShiireCd
	xSql = xSql & "   AND 物流ｾﾝﾀｰCD <> " & apintSelButuryuCd
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       仕入先CD"
	xSql = xSql & "     , 物流ｾﾝﾀｰCD"
	'SQL実行
	agstrIdousakiFlg = cfMkArraySearchData(xSql, aglngIdousakiCnt, agstrIdousakiTbl, True)
	Select Case agstrIdousakiFlg
		Case SQL_NG
			apintErrorCd = SQL_NG
			Call csOutputLogTxt(Err.Number,"afGetIdousaki(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error", "ggf370")
			Exit Function
		Case SQL_DATA_NONE
			'移動先が無くてもエラーとはしない
		Case SQL_SUCCESS
	End Select
	
	'正常終了
	afGetIdousaki = True

End Function
%>

<%
Function afGetToriatsukai()
'************************************************************************
'*  関数名　　: function afGetToriatsukai() 
'*  機能概要　: 検索条件の取扱商品ｸﾞﾙｰﾌﾟﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.6.23 新規作成 by 鈴木
'************************************************************************
	Dim xSql

	afGetToriatsukai = False
		
	xSql = ""
	xSql = xSql & "SELECT Right('0000000' + Convert(varchar, 物流ｾﾝﾀｰ仕入先CD), 8)"
	xSql = xSql & "       + Right('000' + Convert(varchar, 物流ｾﾝﾀｰCD), 4)"
	xSql = xSql & "       + Right('000' + Convert(varchar, 仕分ｸﾞﾙｰﾌﾟCD), 4) AS 仕分ｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , 仕分ｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "     , CASE WHEN 物流ｾﾝﾀｰCD = 0 THEN 1 ELSE 0 END AS 表示順"
	xSql = xSql & "  FROM M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫"
	xSql = xSql & " WHERE 物流ｾﾝﾀｰ仕入先CD = " & aplngSelShiireCd
	xSql = xSql & "   AND (   物流ｾﾝﾀｰCD = 0"
	xSql = xSql & "        OR 物流ｾﾝﾀｰCD = " & apintSelButuryuCd
	xSql = xSql & "       )"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       表示順"
	xSql = xSql & "     , 仕分ｸﾞﾙｰﾌﾟCD"
	'SQL実行
	agstrToriatsukaiFlg = cfMkArraySearchData(xSql, aglngToriatsukaiCnt, agstrToriatsukaiTbl, True)
	Select Case agstrToriatsukaiFlg
		Case SQL_NG
			apintErrorCd = SQL_NG
			Call csOutputLogTxt(Err.Number,"afGetToriatsukai(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error", "ggf370")
			Exit Function
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
	End Select
	
	'正常終了
	afGetToriatsukai = True

End Function
%>

<%
Function afGetShiiresaki()
'************************************************************************
'*  関数名　　: function afGetShiiresaki() 
'*  機能概要　: 検索条件の仕入先ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.3.31 新規作成  by 宮本
'************************************************************************
	Dim xSql

	afGetShiiresaki = False
	
	xSql = ""
	xSql = xSql & "SELECT '0' + Right('0000000' + Convert(varchar,仕入先CD),8) AS 仕入先CD"
	xSql = xSql & "     , 仕入先略称"
	xSql = xSql & "  FROM M_企業仕入先"
	xSql = xSql & " WHERE 企業CD = " & Trim(CStr(Session("wk_ComCD")))
	xSql = xSql & "   AND 仕入先CD <> " & aplngSelShiireCd
	xSql = xSql & " UNION ALL "
	xSql = xSql & "SELECT '1' + Right('0000000' + Convert(varchar,小口仕入先CD),8) AS 仕入先CD"
	xSql = xSql & "     , 小口仕入先名称 AS 仕入先略称"
	xSql = xSql & "  FROM M_小口仕入先"
	xSql = xSql & " WHERE 企業CD = " & Trim(CStr(Session("wk_ComCD")))
	'xSql = xSql & "   AND 小口仕入先CD <> " & Trim(CStr(Session("wk_ComCD")))
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       仕入先CD"
	'SQL実行
	agstrShiiresakiFlg = cfMkArraySearchData(xSql, aglngShiiresakiCnt, agstrShiiresakiTbl, True)
	Select Case agstrShiiresakiFlg
		Case SQL_NG
			apintErrorCd = SQL_NG
			Call csOutputLogTxt(Err.Number,"afGetShiiresaki(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error", "ggf370")
			Exit Function
		Case SQL_DATA_NONE
			apintErrorCd = 3
			Exit Function
	End Select
	
	'正常終了
	afGetShiiresaki = True

End Function
%>

<%
Function afGetLocation()
'************************************************************************
'*  関数名　　: function afGetLocation() 
'*  機能概要　: 検索条件のﾛｹｰｼｮﾝﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.3.31 新規作成  by 宮本
'************************************************************************
	Dim xSql

	afGetLocation = False
		
	xSql = ""
	xSql = xSql & "SELECT Right('0000000' + Convert(varchar,仕入先CD),8) + Right('00' + Convert(varchar,営業所CD),3) + Right('000' + Convert(varchar,棚番),4) AS ﾛｹｰｼｮﾝCD"
	xSql = xSql & "     , ﾛｹｰｼｮﾝ名称"
	xSql = xSql & "  FROM M_ﾛｹｰｼｮﾝ"
	xSql = xSql & " WHERE 仕入先CD = " & aplngSelShiireCd
	xSql = xSql & "   AND 営業所CD IN (SELECT 営業所CD"
	xSql = xSql & "                      FROM M_物流ｾﾝﾀｰ営業所関連"
	xSql = xSql & "                     WHERE 仕入先CD = " & aplngSelShiireCd
	xSql = xSql & "                       AND 物流ｾﾝﾀｰCD = " & apintSelButuryuCd
	xSql = xSql & "                   )"
	xSql = xSql & " ORDER BY ﾛｹｰｼｮﾝCD"
	'SQL実行
	agstrLocationFlg = cfMkArraySearchData(xSql, aglngLocationCnt, agstrLocationTbl, True)
	Select case agstrLocationFlg
		Case SQL_NG
			apintErrorCd = SQL_NG
			Call csOutputLogTxt(Err.Number,"afGetLocation(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error", "ggf370")
			Exit Function
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
	End Select

	afGetLocation = True

End Function
%>

<%
Function afGetDaibunrui()
'************************************************************************
'*  関数名　　: function afGetDaibunrui() 
'*  機能概要　: 検索条件の大分類ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.3.31 新規作成  by 宮本
'*            : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
	Dim xSql

	afGetDaibunrui = False
		
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "     , 大分類CD"
	xSql = xSql & "     , 大分類名称"
	xSql = xSql & "  FROM M_大分類"
 	If apblnShiiresakiFlag = True Then
        If Trim(CStr(Session("wk_ComCD"))) = P_CON_BUTSURYU_SHIIRESAKI_CODE Then
            'Ｅ＆仕入先の場合、物流センター利用企業以外の企業CDは見ない
		    xSql = xSql & " WHERE 企業CD = " & P_CON_BUTSURYU_KIGYO_CODE
        Else
            xSql = xSql & " WHERE 企業CD IN (SELECT DISTINCT 企業CD"
		    xSql = xSql & "                    FROM M_物流ｾﾝﾀｰ営業所店舗関連"
		    xSql = xSql & "                   WHERE 仕入先CD = " & aplngSelShiireCd
            xSql = xSql & "                 )"
        End If
	Else
		xSql = xSql & " WHERE 企業CD = " & Trim(CStr(Session("wk_ComCD")))
	End If
	xSql = xSql & " ORDER BY 企業CD"
	'SQL実行
	agstrDaibunruiFlg = cfMkArraySearchData(xSql,aglngDaibunruiCnt,agstrDaibunruiTbl,true)
	Select Case agstrDaibunruiFlg
		Case SQL_NG
			apintErrorCd = SQL_NG
			Call csOutputLogTxt(Err.Number,"afGetDaibunrui(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error", "ggf370")
			Exit Function
		Case SQL_DATA_NONE
			apintErrorCd = 5
			Exit Function
	End Select
	
	'正常終了
	afGetDaibunrui = True

End Function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 11.3.31
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/31 Rev 11.3.31 新規作成  by 宮本
'************************************************************************
	Dim xIdx
	
	cgstrSecondValueNm	= "valNyusyukko"								'入出庫リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtNyusyukko"								'入出庫リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntNyusyukko"								'入出庫リストカウント JAVA格納配列名
	call csMoveArray(agstrNyuryokuTbl,cgintFirst)						'配列セット(入出庫)
	call csMoveArray(agstrNyusyukkoTbl,cgintSecond)						'配列セット(入出庫)
	call csMakeSecondArray(agstrNyusyukkoFlg,aglngNyuryokuCnt,0,0,1,2)	'Java配列セット
	call csResetSel
	call csChgSecondListValue()
	
	Dim xintKensu		'初期値 - 表示件数
	Dim xTaisyo_Y		'初期値 - 対象日付（年）
	Dim xTaisyo_M		'初期値 - 対象日付（月）
	Dim xTaisyo_D		'初期値 - 対象日付（日）
	Dim xchkHyouji		'初期値 - 対象年月チェックボックス
	Dim xDayOnOffFlg	'初期値 - 対象年月チェックボックスONOFFﾌﾗｸﾞ
	Dim xintNyuryoku	'初期値 - 入力区分
	Dim xintNyusyukko  	'初期値 - 入出庫区分
	Dim xShiiresakimei	'初期値 - 仕入先名
	Dim xDaibunrui		'初期値 - 大分類
	Dim xSyokuzaiCdFrom	'初期値 - 食材ｺｰﾄﾞFROM
	Dim xSyokuzaiCdTo	'初期値 - 食材ｺｰﾄﾞTO
	Dim xSyokuzaimei	'初期値 - 食材名
	Dim xHyoujiJouken	'初期値 - 表示条件
	Dim xOrder			'初期値 - 表示順
	
	'初期値取得
	If apblnFlgReload = False Or Request("hidReset") = 1 Then
		'初期表示の場合
		xintKensu			  = 15
		xTaisyo_Y			  = left(apstrSysDate,4)
		xTaisyo_M			  = mid(apstrSysDate,6,2)
		xTaisyo_D			  = mid(apstrSysDate,9,2)
		xchkHyouji			  = 0
		xDayOnOffFlg		  = 0
		xintNyuryoku		  = 1
		xintNyusyukko		  = 1
		xShiiresakimei		  = "NOSELECT"
		xDaibunrui			  = "NOSELECT"
		xSyokuzaiCdFrom		  = ""
		xSyokuzaiCdTo		  = ""
		xSyokuzaimei		  = ""
		xHyoujiJouken		  = 1
		xOrder                = Trim(CStr(Request.Cookies("DefaultOrder")))
		If xOrder = "" Then
			xOrder = "1"
		End If
	Else
		'再読込みの場合
		xintKensu			  = Cint(trim(CStr(Request("hidHyoujiKensu"))))
		xTaisyo_Y			  = CStr(Request("TaisyoFrom_Year"))
		xTaisyo_M			  = CStr(Request("TaisyoFrom_Month"))
		if Request("TaisyoFrom_Day") = "" then
			xTaisyo_D		  = Request("TaisyoFrom_Day")
		else
			xTaisyo_D		  = CStr(Request("TaisyoFrom_Day"))
		end if
		xchkHyouji			  = Request("hidDayOnOffFlg")
		xDayOnOffFlg		  = Request("hidDayOnOffFlg")
		xintNyuryoku		  = CStr(Request("hidNyuryoku"))
		if Request("selNyusyukko") = "" OR Request("selNyusyukko") = "NOSELECT" then
			xintNyusyukko		  = 1
		else
			xintNyusyukko		  = CStr(Request("selNyusyukko"))
		end if
		if Request("selShiiresaki") = "NOSELECT" then
			xShiiresakimei		  = Request("selShiiresaki")
		else
			xShiiresakimei		  = CStr(Request("selShiiresaki"))
		end if
		xDaibunrui			  = Request("selDaibunrui")
		xSyokuzaiCdFrom		  = Request("txtSyokuFrom")
		xSyokuzaiCdTo		  = Request("txtSyokuTo")
		xSyokuzaimei		  = Request("txtSyokuNm")
		xHyoujiJouken		  = Trim(CStr(Request("hidHyoujiJouken")))
		xOrder                = Trim(CStr(Request("hidOrder")))
	End If
		
%>
<body onload="afInnerHTML(0);asSetKensu(0);<%If apblnFlgReload = true then Response.Write("asSetHiddenData();") End If%>">
<%'*****カレンダーページ*******************************************%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="display:none;width:350px;z-index:3;position:absolute; top:0px; left:133px; background-color:white;">
</div>

<form action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	
	<table ALIGN="center" WIDTH="650px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
	<colgroup>
		<col width="110px">
		<col width="240px">
		<col width="80px">
		<col width="220px">
	</colgroup>
	<%'表示件数、入力リセット%>
    <tr>
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">表示件数</font>
		</td>
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
			<select name="hidHyoujiKensu" style="WIDTH: 50px">
				<option value="5"  <%If xintKensu = 5  Then Response.Write("selected") End If%>>5 </option>
				<option value="10" <%If xintKensu = 10 Then Response.Write("selected") End If%>>10</option>
				<option value="15" <%If xintKensu = 15 Then Response.Write("selected") End If%>>15</option>
				<option value="20" <%If xintKensu = 20 Then Response.Write("selected") End If%>>20</option>
				<option value="25" <%If xintKensu = 25 Then Response.Write("selected") End If%>>25</option>
			</select>件
		</td>
		<td nowrap align="center" bgcolor="<% = GG_TABLE_FIELD %>">
			<input type="button" value="入力リセット" style="WIDTH: 80px" id="reset1" name="btnReset" onclick="afOnClickResetBtn()">
		</td>
	</tr>
	<%'対象日付%>
    <tr>
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">対象日付</font>
		</td>
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
			<table>
			<tr>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" WIDTH="230px" id="idTaisyo">
				</td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" WIDTH="30px" id="idCalender">
					<img id="idCalender" src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('idTaisyoFrom_Year','idTaisyoFrom_Month','idTaisyoFrom_Day','対象日付',null,afGetYoubiFrom,'<%=Clng(Left(apstrSysDate,4)-1)%>','<%=Clng(Left(apstrSysDate,4))+1%>');" WIDTH="15">&nbsp;
				</td>
			</tr>
			</table>
		</td>
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>">
			<input type="checkbox"  value="0" name="chkHyouji" id="idChkHyouji" onclick="afCheck_Taisyo();afInnerHTML(1);afSet_Taisyo();"><label for="idChkHyouji">対象年月で出力</label>
		</td>
		<input type="hidden" name="hidTaisyoFrom_Year"  value="<% = xTaisyo_Y %>">
		<input type="hidden" name="hidTaisyoFrom_Month" value="<% = xTaisyo_M %>">
		<input type="hidden" name="hidTaisyoFrom_Day"   value="<% = xTaisyo_D %>">
		<input type="hidden" name="hidchkHyouji"        value="<% = xchkHyouji %>">
	</tr>
	<%'物流センター名%>
    <tr>
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">物流センター名</font>
		</td>
		<td bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
			<select name="selButsuryu" style="WIDTH: 100%" onchange="frmKensaku.action='kensaku.asp';frmKensaku.target='fraKensaku';frmKensaku.submit();">
				<%Call csMakeList(agstrButsuryuTbl, 0, 1, apstrShiireButsuryuCd, False, aglngButsuryuCnt)%>
			</select>
		</td>
	</tr>
	<%'入力区分%>
	<tr>
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">入力区分</font>
		</td>
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
			<input type="radio" name="radNyuryoku" id ="idRadNyuryoku_1" value="1" onclick="afOnClickNyuryokuKubun(1);" <%If xintNyuryoku = 1 Then Response.Write("checked") End If%>><label for="idRadNyuryoku_1">実在庫</label>&nbsp;&nbsp;
			<input type="radio" name="radNyuryoku" id ="idRadNyuryoku_2" value="2" onclick="afOnClickNyuryokuKubun(2);" <%If xintNyuryoku = 2 Then Response.Write("checked") End If%>><label for="idRadNyuryoku_2">入庫</label>&nbsp;&nbsp;
			<input type="radio" name="radNyuryoku" id ="idRadNyuryoku_3" value="3" onclick="afOnClickNyuryokuKubun(3);" <%If xintNyuryoku = 3 Then Response.Write("checked") End If%>><label for="idRadNyuryoku_3">出庫</label>&nbsp;&nbsp;
			<input type="radio" name="radNyuryoku" id ="idRadNyuryoku_4" value="4" onclick="afOnClickNyuryokuKubun(4);" <%If xintNyuryoku = 4 Then Response.Write("checked") End If%>><label for="idRadNyuryoku_4">移動</label>&nbsp;&nbsp;
			<input type="radio" name="radNyuryoku" id ="idRadNyuryoku_5" value="5" onclick="afOnClickNyuryokuKubun(5);" <%If xintNyuryoku = 5 Then Response.Write("checked") End If%>><label for="idRadNyuryoku_5">指定なし</label>&nbsp;&nbsp;
		</td>
		<input type="hidden" name="hidNyuryoku" value="<%= xintNyuryoku%>" >
	</tr>
	<%'入出庫区分、移動先%>
	<tr>
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">入出庫区分</font>
		</td>
		<td bgcolor="<% = GG_TABLE_FIELD %>" id="idNyusyukko">
		</td>
		<input type="hidden" name="hidNyusyukko" value="<% = xintNyusyukko %>">
		<%
		Dim xRowSpan
		If apblnShiiresakiFlag = True Then
			xRowSpan = 2
		Else
			xRowSpan = 3
		End If
		%>
		<td nowrap rowspan="<%= xRowSpan%>" BGCOLOR="<% =GG_TABLE_TITLE %>" nowrap>
			<font color="white">移動先</font>
		</td>
		<td nowrap rowspan="<%= xRowSpan%>" BGCOLOR="<% =GG_TABLE_FIELD %>">
			<select name="selIdousaki" size="<%= xRowSpan+1%>" style="width:100%" multiple>
				<%For xIdx=0 to aglngIdousakiCnt-1%>
				<option value="<% = agstrIdousakiTbl(0,xIdx)%>"><% = agstrIdousakiTbl(1,xIdx) %></option>
				<%Next%>
			</select>
		</td>
	</tr>
	<%'取扱商品グループ%>
	<tr>
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">取扱商品グループ</font>
		</td>
		<td bgcolor="<% = GG_TABLE_FIELD %>">
			<select name="selToriatsukai" style="WIDTH: 100%" >
				<%Call csMakeList(agstrToriatsukaiTbl, 0, 1, Null, True, aglngToriatsukaiCnt)%>
			</select>
		</td>
	</tr>
	<%'仕入先名 ※企業ログイン時のみ表示%>
	<%If apblnShiiresakiFlag = True Then%>
    <input type="hidden" name="selShiiresaki" value="<% = Trim(CStr(Session("wk_BrcCD"))) %>">
	<%Else%>
	<tr>
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">仕入先名</font>
		</td>
		<td bgcolor="<% = GG_TABLE_FIELD %>">
			<select name="selShiiresaki" style="WIDTH: 100%">
				<%Call csMakeList(agstrShiiresakiTbl, 0, 1, Null, True, aglngShiiresakiCnt)%>
			</select>
		</td>
	</tr>
	<%End If%>
	<%'ロケーション名、大分類名%>
    <tr>
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">ロケーション名</font>
		</td>
		<td bgcolor="<% = GG_TABLE_FIELD %>">
			<select name="selLocation" style="WIDTH: 100%" >
				<%Call csMakeList(agstrLocationTbl, 0, 1, Null, True, aglngLocationCnt)%>
			</select>
		</td>
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">大分類名</font>
		</td>
		<td bgcolor="<% = GG_TABLE_FIELD %>">
			<select name="selDaibunrui" style="WIDTH: 100%" >
				<%Call csMakeList(agstrDaibunruiTbl, 1, 2, Null, True, aglngDaibunruiCnt)%>
			</select>
		</td>
	</tr>
	<%'食材ｺｰﾄﾞ%>
	<tr>
		<td nowrap BGCOLOR="<% =GG_TABLE_TITLE %>" nowrap>
			<font color="white">食材コード</font>
		</td>
		<td nowrap colspan="3" BGCOLOR="<% =GG_TABLE_FIELD %>">
			<input type="text" name="txtSyokuFrom" style="text-align:right; width:130px; ime-mode:disabled;" maxlength="13">～
			<input type="text" name="txtSyokuTo" style="text-align:right; width:130px; ime-mode:disabled;" maxlength="13">
		</td>
		<input type="hidden" name="hidSyokuFrom" value="<%= xSyokuzaiCdFrom%>" >
		<input type="hidden" name="hidSyokuTo" value="<%= xSyokuzaiCdTo%>" >
	</tr>
	<%'食材名%>
	<tr>
		<td nowrap BGCOLOR="<% =GG_TABLE_TITLE %>" nowrap>
			<font color="white">食材名</font>
		</td>
		<td nowrap colspan="3" BGCOLOR="<% =GG_TABLE_FIELD %>">
			＊<input type="text" name="txtSyokuNm" style="width:330px" maxlength="50">＊
		</td>
		<input type="hidden" name="hidSyokuNm" value="<%= xSyokuzaimei%>" >
	</tr>
	<%'表示条件、表示順%>
	<tr>
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">表示条件</font>
		</td>
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>">
			<input type="radio" name="radHyoujiJouken" id="idRadHyoujiJouken_1" value="1" onclick="afOnClickHyojiJyoken(1);" <%If xHyoujiJouken = 1 Then Response.Write("checked") End If%>><label for="idRadHyoujiJouken_1">全て</label>&nbsp;&nbsp;
			<input type="radio" name="radHyoujiJouken" id="idRadHyoujiJouken_2" value="2" onclick="afOnClickHyojiJyoken(2);" <%If xHyoujiJouken = 2 Then Response.Write("checked") End If%>><label for="idRadHyoujiJouken_2">在庫入力済み</label>&nbsp;&nbsp;
			<input type="radio" name="radHyoujiJouken" id="idRadHyoujiJouken_3" value="3" onclick="afOnClickHyojiJyoken(3);" <%If xHyoujiJouken = 3 Then Response.Write("checked") End If%>><label for="idRadHyoujiJouken_3">未入力</label>&nbsp;&nbsp;
		</td>
		<input type="hidden" name="hidHyoujiJouken" value="<%= xHyoujiJouken%>" >
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">表示順</font>
		</td>
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>">
			<input type="radio" name="radOrder" id="idRadOrder_1" value="1" onclick="hidOrder.value=1" <%If xOrder = 1 Then Response.Write("checked") End If%>><label for="idRadOrder_1">仕入先-食材コード</label>
			<input type="radio" name="radOrder" id="idRadOrder_2" value="2" onclick="hidOrder.value=2" <%If xOrder = 2 Then Response.Write("checked") End If%>><label for="idRadOrder_2">食材コード</label>
		</td>
		<input type="hidden" name="hidOrder" value="<%= xOrder%>" >
	</tr>
	</table>
	<input type="hidden" name="hidShiiresaki"            value="<% = xShiiresakimei %>">
	<input type="hidden" name="hidDaibunrui"             value="<%= xDaibunrui%>" >
	<input type="hidden" name="hidKigyoCd"               value="<% = Trim(CStr(Session("wk_ComCD")))%>">
	<input type="hidden" name="hidComType"               value="<% = Trim(CStr(Session("Wk_ComType")))%>">
	<input type="hidden" name="hidDayOnOffFlg"           value="<% = xDayOnOffFlg %>">
	<input type="hidden" name="hidSysDate"               value="<% = cfSetDatetime() %>">
	<input type="hidden" name="hidSessionID"             value="<%=Session.SessionID%>">
	<input type="hidden" name="hidReset"                 value=0>
	<input type="hidden" name="hidaplngReloadButsuryuCd" value=<% = apstrShiireButsuryuCd %>>
</form>
	
</body>
</html>
<%
End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 11.3.31
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/31 Rev 11.3.31 新規作成  by 宮本
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = apintErrorCd %>";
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
'*  版数　　　: 11.3.31
'*  機能概要　: 日付HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/31 Rev 11.3.31 新規作成  by 宮本
'************************************************************************
Dim apintIdx            '添字
dim apIdx               '添字
dim apIdy               '添字
dim apstrData
dim agstrTFrom_Year
%>
<script Language="JavaScript">
<!--
var apstrSysDate = "" + <%=left(apstrSysDate,4)%> + <%=mid(apstrSysDate,6,2)%> + <%=right(apstrSysDate,2)%>;
	
function afInnerHTML(xFlg)
{
var apstrHTML;
var apOnclick;
	
	if (document.frmKensaku.hidDayOnOffFlg.value == 0) {	
		//ﾌﾗｸﾞが0の場合は日付を表示
		//日付が非表示の場合は曜日を設定しない
		apOnclick="onclick='afGetYoubiFrom();'";
	}

	//対象日
	apstrHTML = "<select size='1' id='idTaisyoFrom_Year' name='TaisyoFrom_Year' style='HEIGHT: 20px; WIDTH: 55px' " + apOnclick + ">";
	<%	for apintIdx = cint(year(now)) - ZAIKO_YEARRANGE to year(now)+1
	%>	apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
	<%	next
	%>
	apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
	apstrHTML = apstrHTML + "<select id='idTaisyoFrom_Month' name='TaisyoFrom_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
	<%for apintIdx = 1 to 12%>	
		apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
	<%next%>
	
	apstrHTML = apstrHTML + "</select>&nbsp;月&nbsp;";
	if (document.frmKensaku.hidDayOnOffFlg.value == 0) {
		//ﾌﾗｸﾞが0の場合は日付を表示
		//ﾌﾗｸﾞが1の場合は日付を非表示
		apstrHTML = apstrHTML + "<select id='idTaisyoFrom_Day' name='TaisyoFrom_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
		<%for apintIdx = 1 to 31%>	
			apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
		<%next%>
		apstrHTML = apstrHTML + "</select>&nbsp;日&nbsp;<font id='YoubiFrom'></font>";
	}else{
		apstrHTML = apstrHTML + "<input type='hidden' id='idTaisyoFrom_Day' name='TaisyoFrom_Day'>";
	}
	
	idTaisyo.innerHTML=apstrHTML;
	
	frmKensaku.TaisyoFrom_Year.value=<% = left(apstrSysDate,4) %>;
	frmKensaku.TaisyoFrom_Month.value="<% = mid(apstrSysDate,6,2) %>";
	if (document.frmKensaku.hidDayOnOffFlg.value == 0) {
		//ﾌﾗｸﾞが0の場合は日付を表示
		//日付が非表示の場合は曜日を設定しない
		frmKensaku.TaisyoFrom_Day.value="<% = right(apstrSysDate,2) %>";
		afGetYoubiFrom();
	}
	//初期表示、入力リセット時
	if(xFlg==0){
		afChangeNyusyukko();
	}
}

//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmKensaku.TaisyoFrom_Year", _
					"document.frmKensaku.TaisyoFrom_Month", _
					"document.frmKensaku.TaisyoFrom_Day","YoubiFrom" %>
	return true;
}


//対象期間チェック
function afTaisyobiChk()
{		
	//対象年月日妥当チェック
	<% csChkDate "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day" %>

	return true;
}

//対象期間チェック
function afTaisyobiHaniChk()
{
	var xDate;
	var apstrChkDate;
	var apstrY;
	var apstrM;
	var apstrD;
	var xBaseSec;
	var xAddSec;
	var xTargetSec;
	var xYear;
	var xMonth;
	var xDay;
	
	//年
	apstrY = "" + <%=left(apstrSysDate,4)%>;
	//月
	apstrM = "" + <%=mid(apstrSysDate,6,2)%>;
	//日
	apstrD = "" + <%=right(apstrSysDate,2)%>;
	xDate = new Date(apstrY,apstrM,apstrD)
	
	xBaseSec = xDate.getTime();
	xAddSec = -60 * 86400000 // 日数*1日のミリ秒数
	xTargetSec = xBaseSec + xAddSec;
	
	xDate.setTime(xTargetSec);
	
	xYear = "" + xDate.getFullYear()
	xMonth = "" + xDate.getMonth()
	xDay = "" + xDate.getDate()
	
	//月が1桁の場合は頭に0を付ける
	if (xMonth.length == 1) {
		xMonth = "" + "0" + xMonth 
	}
	//日が1桁の場合は頭に0を付ける
	if (xDay.length == 1) {
		xDay = "" + "0" + xDay 
	}
	
	apstrChkDate = "" + xYear + "/" + xMonth + "/" + xDay;

	//対象日より２ヶ月以前の日付はエラー
	if (apstrChkDate > frmKensaku.TaisyoFrom_Year.value + "/" + frmKensaku.TaisyoFrom_Month.value + "/" + frmKensaku.TaisyoFrom_Day.value) {
		frmKensaku.TaisyoFrom_Year.focus();
		alert("2ヶ月以前の日付は入力できません");
		return false;
	}
	
	apstrChkDate = "<%= apstrSysDate%>";
	
	// 未来日付の場合エラー(入力区分が実在庫の場合)
	if (frmKensaku.hidNyuryoku.value == 1) {
		if (apstrChkDate < frmKensaku.TaisyoFrom_Year.value + "/" + frmKensaku.TaisyoFrom_Month.value + "/" + frmKensaku.TaisyoFrom_Day.value) {
			frmKensaku.TaisyoFrom_Year.focus();
			alert("入力区分が実在庫の場合、未来日付は入力できません");
			return false;
		}
	}
}

//入出庫設定
function afChangeNyusyukko()
{
var apstrHTML;
	apstrHTML = "<select name='selNyusyukko' style='WIDTH: 100%'></select>";
	idNyusyukko.innerHTML=apstrHTML;
}

//-->
</script>
<%
end sub
%>
