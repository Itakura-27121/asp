<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/haisocommon.asp"-->
<!--#INCLUDE FILE="../../common/dispstatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 本部発注入力の明細画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2006/02/15 Ver 001 版数を001とする  toho大森
'*                : 2010/06/04 Rev 10.6.4 単価設定機能追加対応 by宮本
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_StyleSheet %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

function afSetKeisan(pjIdx){
var jKingaku;

	if (frmMeisai.txtHacchuryo.length>1){
		if(isNaN(frmMeisai.txtHacchuryo[pjIdx].value)){return;}
		jKingaku=Number(frmMeisai.txtHacchuryo[pjIdx].value)*Number(frmMeisai.hidTanka[pjIdx].value);
		jKingaku=csRoundNumber(jKingaku,1,1);
//		fntKingaku[pjIdx].innerText=jKingaku;
		fntKingaku[pjIdx].innerText=cfChgNumToStr(jKingaku,1);
		frmMeisai.hidKingaku[pjIdx].value=jKingaku;
		frmMeisai.hidSuKei.value=(Number(frmMeisai.hidSuKei.value*1000)-Number(frmMeisai.hidSu_old[pjIdx].value*1000)+Number(frmMeisai.txtHacchuryo[pjIdx].value*1000))/1000;
		if (frmMeisai.txtHacchuryo[pjIdx].value==0){
			frmMeisai.hidSu_old[pjIdx].value=0;}
		else{
			frmMeisai.hidSu_old[pjIdx].value=frmMeisai.txtHacchuryo[pjIdx].value;}
		frmMeisai.hidKinkei.value=Number(frmMeisai.hidKinkei.value)-Number(frmMeisai.hidKingaku_old[pjIdx].value)+Number(frmMeisai.hidKingaku[pjIdx].value);
		frmMeisai.hidKingaku_old[pjIdx].value=frmMeisai.hidKingaku[pjIdx].value;
		ajSetKei();
		}
	else{
		if(isNaN(frmMeisai.txtHacchuryo.value)){return;}
		jKingaku=frmMeisai.txtHacchuryo.value*frmMeisai.hidTanka.value;
		jKingaku=csRoundNumber(jKingaku,1,1);
//		fntKingaku.innerText=jKingaku;
		fntKingaku.innerText=cfChgNumToStr(jKingaku,1);
		frmMeisai.hidKingaku.value=jKingaku;
		frmMeisai.hidSuKei.value=(Number(frmMeisai.hidSuKei.value*1000)-Number(frmMeisai.hidSu_old.value*1000)+Number(frmMeisai.txtHacchuryo.value*1000))/1000;
		if (frmMeisai.txtHacchuryo.value==0){
			frmMeisai.hidSu_old.value=0;}
		else{
			frmMeisai.hidSu_old.value=frmMeisai.txtHacchuryo.value;}
		frmMeisai.hidKinkei.value=Number(frmMeisai.hidKinkei.value)-Number(frmMeisai.hidKingaku_old.value)+Number(frmMeisai.hidKingaku.value);
		frmMeisai.hidKingaku_old.value=frmMeisai.hidKingaku.value;
		ajSetKei();
		}		
}

//単価変更処理
function asChgFurikaeTanka(agstrRowCnt,apstrTanka,apstrTanka_Hnb)
{
	//店舗単価をセット：データが複数
	if (frmMeisai.hidTankaSettei.length>1) {
		//単価設定
		spnTanka[agstrRowCnt].innerText = cfChgNumToStr(cfFmtPoint(apstrTanka,2));
		//単価設定(hidden)
		frmMeisai.hidTanka[agstrRowCnt].value = cfChgNumToStr(cfFmtPoint(apstrTanka,2));
		 //数値チェック
		if (afIsNumeric(frmMeisai.hidTanka[agstrRowCnt],7,3,true,false)==false){
		    frmMeisai.hidKingaku[agstrRowCnt].value = "0";
		    fntKingaku[agstrRowCnt].innerText = "0";
		    return false;
		}
		if(isNaN(frmMeisai.txtHacchuryo[agstrRowCnt].value)){return;}
		jKingaku=Number(frmMeisai.txtHacchuryo[agstrRowCnt].value)*Number(frmMeisai.hidTanka[agstrRowCnt].value);
		jKingaku=csRoundNumber(jKingaku,1,1);
		fntKingaku[agstrRowCnt].innerText=cfChgNumToStr(jKingaku,1);
		frmMeisai.hidKingaku[agstrRowCnt].value=jKingaku;
		frmMeisai.hidSuKei.value=(Number(frmMeisai.hidSuKei.value*1000)-Number(frmMeisai.hidSu_old[agstrRowCnt].value*1000)+Number(frmMeisai.txtHacchuryo[agstrRowCnt].value*1000))/1000;
		if (frmMeisai.txtHacchuryo[agstrRowCnt].value==0){
			frmMeisai.hidSu_old[agstrRowCnt].value=0;}
		else{
			frmMeisai.hidSu_old[agstrRowCnt].value=frmMeisai.txtHacchuryo[agstrRowCnt].value;}
		frmMeisai.hidKinkei.value=Number(frmMeisai.hidKinkei.value)-Number(frmMeisai.hidKingaku_old[agstrRowCnt].value)+Number(frmMeisai.hidKingaku[agstrRowCnt].value);
		frmMeisai.hidKingaku_old[agstrRowCnt].value=frmMeisai.hidKingaku[agstrRowCnt].value;
		ajSetKei();
		}
	//店舗単価をセット：データが一件のみ
	else{
		//単価設定
		spnTanka.innerText = cfChgNumToStr(cfFmtPoint(apstrTanka,2));
		//単価設定(hidden)
		frmMeisai.hidTanka.value = cfChgNumToStr(cfFmtPoint(apstrTanka,2));
		 //数値チェック
		if (afIsNumeric(frmMeisai.hidTanka,7,3,true,false)==false){
		    frmMeisai.hidKingaku.value = "0";
		    fntKingaku.innerText = "0";
		    return false;
		}
		if(isNaN(frmMeisai.txtHacchuryo.value)){return;}
		jKingaku=frmMeisai.txtHacchuryo.value*frmMeisai.hidTanka.value;
		jKingaku=csRoundNumber(jKingaku,1,1);
		fntKingaku.innerText=cfChgNumToStr(jKingaku,1);
		frmMeisai.hidKingaku.value=jKingaku;
		frmMeisai.hidSuKei.value=(Number(frmMeisai.hidSuKei.value*1000)-Number(frmMeisai.hidSu_old.value*1000)+Number(frmMeisai.txtHacchuryo.value*1000))/1000;
		if (frmMeisai.txtHacchuryo.value==0){
			frmMeisai.hidSu_old.value=0;}
		else{
			frmMeisai.hidSu_old.value=frmMeisai.txtHacchuryo.value;}
		frmMeisai.hidKinkei.value=Number(frmMeisai.hidKinkei.value)-Number(frmMeisai.hidKingaku_old.value)+Number(frmMeisai.hidKingaku.value);
		frmMeisai.hidKingaku_old.value=frmMeisai.hidKingaku.value;
		ajSetKei();
		}		

   return true;

}

//数値チェック
function afIsNumeric(obj,aplngSeisuuKeta,aplngSyousuuKeta,apblnMinusFlg,apblnMsgFlg)
{
    var aplngValue;         //チェック値
    var aplngSeisu;         //整数部
    var aplngSyosu;         //小数部
    var apstrFugou;         //符号
    var aplngDotCnt=0;      //ドット数


    //オブジェクトより値を取得
    aplngValue = obj.value;

    //数値チェック
    if (aplngValue == "") {
        aplngValue = "0";
    }else{
        //カンマをいったん削除
        aplngValue = obj.value;
        while(aplngValue.search(",") != -1){
            aplngValue = aplngValue.replace(",", "");
        }

        //半角全角スペースを削除
        while(aplngValue.search("[ 　]") != -1){
            aplngValue = aplngValue.replace(" ", "").replace("　", "");
        }

        //先頭に符号があるなら一時退避させる
        if (aplngValue.charAt(0) == "+" || aplngValue.charAt(0) == "-"){
            apstrFugou = aplngValue.charAt(0);
            aplngValue = aplngValue.slice(1,99);
        }

        //先頭が"0"なら取り除く
        while (aplngValue.charAt(0) == "0"){
            aplngValue = aplngValue.slice(1,99)
        }
        if (aplngValue == ""){
            aplngValue = "0";
        }

        //先頭が"."なら0を先頭に加える
        if (aplngValue.charAt(0) == "."){
            aplngValue = "0" + aplngValue;
        }

        //最後が"."なら"."を取り除く
        if (aplngValue.charAt(aplngValue.length) == "."){
            aplngValue = aplngValue.slice(1,eval(aplngValue.length) - 1);
        }

        for (i=0; i<aplngValue.length; i++){
            if ("0123456789.".indexOf(aplngValue.charAt(i),0) < 0){
                if(apblnMsgFlg == true){
                    alert("正しい数値を入力してください");
                    obj.focus();
                    obj.select();
                }
                return false;
            }
            if (aplngValue.charAt(i) == "."){
                aplngDotCnt = aplngDotCnt + 1;
            }
            if (aplngDotCnt == 2){
                if(apblnMsgFlg == true){
                    alert("正しい数値を入力してください");
                    obj.focus();
                    obj.select();
                }
                return false;
            }
        }

        //整数部桁数チェック
        aplngSeisu = Math.floor(aplngValue)
        if (("" + aplngSeisu).length > aplngSeisuuKeta){
            if(apblnMsgFlg == true){
                alert("規定以上の数値を入力しています");
                obj.focus();
                obj.select();
            }
            return false;
        }

        //小数部桁数チェック
        aplngSyosu = eval(aplngValue.length) - eval(("" + aplngSeisu).length) - 1;
        if (aplngSyosu > aplngSyousuuKeta){
            if(apblnMsgFlg == true){
                alert("規定以上の数値を入力しています");
                obj.focus();
                obj.select();
            }
            return false;
        }

        //符号の付加
        if (apstrFugou == "-"){
            aplngValue = apstrFugou + aplngValue;
            if (apblnMinusFlg == false){
                alert("マイナス値は入力できません");
                obj.focus();
                obj.select();
                return false;
            }
        }

    }

    //オブジェクトに値をセット
    obj.value = aplngValue;

    return true;

}

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKoushin.src="../images/koushin.gif";
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKoushin.removeAttribute("disabled");
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKoushin.setAttribute("disabled", true);
}

//指定ページへ移動
function MovePage(xNum)
{
	frmMeisai.hidPageHoukou.value=1;
	frmMeisai.hidPhase.value=2;
	frmMeisai.hidRecNum.value=<% = request("selKensu")%> * (xNum - 2);
	frmMeisai.submit();
}
//次(前)ページへ移動
function NextPage(xNum)
{
	if (ChkKoushin()){
		frmMeisai.hidPageHoukou.value=xNum;
		frmMeisai.hidPhase.value=2;
		frmMeisai.submit();
	}
}
//-->
</script>
<% call csRoundNumber %>

</head>

<%
Dim agstrSessionID		'セッションID
Dim agstrSysDate		'システム日付

Dim agvalTblData()		'検索結果データ
Dim agvalTblCnt			'検索結果データ
Dim agstrSQL			'SQL文
Dim agintI				'ﾙｰﾌﾟｶｳﾝﾀ

Dim agstrUserId			'ﾕｰｻﾞｰID
Dim aglngKigyoCd		'引継企業コード

Dim aglngMotoTenpoCd	'振替元店舗コード
Dim agintMotoTenpoKbn	'振替元店舗区分
Dim aglngMotoBumonCd	'振替元部門コード
Dim aglngSakiChikuCd	'振替先地区CD
Dim aglngSakiGyotaiCd	'振替先業態CD
Dim aglngSakiTenpoCd    '振替先店舗CD
Dim aglngSakiBumonCd    '振替先部門CD


Dim aglngKamokuCd		'科目CD

Dim aglngShiireCd		'仕入先コード
Dim aglngShokuzaiCd		'食材コード
Dim apTanka				'単価
Dim apMotoTanka			'仕入単価
Dim apHaisoPtn			'本部配送パターンCD
Dim apTani				'振替単位
Dim agstrFurikaebi		'振替日
Dim aglngSort			'ソート順
Dim agintID				'ID

Dim aglngKingaku		'金額
Dim agdblRuikeiHacchu	'累計発注量
Dim agdblRuikeiKingaku	'累計金額
Dim agstrMsg			'エラーメッセージ
Dim agintHacchuryo_o	'発注量（旧）
Dim agintHacchuryo_n	'発注量（新）

Dim agstrKonSimeYMD		'今回締日
Dim agstrKonYM			'今回年月
Dim agstrZenSimeYMD		'前回締日
Dim agstrZenYM			'前回年月
Dim agstrJikaiSimeYMD	'次回締日
Dim agstrJikaiYM		'次回年月
Dim agstrDate_F			'対象期間FROM
Dim agstrDate_T			'対象期間TO

Dim agstrKessanbi       '決算日
Dim agintGetsudoFlg     '月度フラグ
Dim agstrShimeNengetsu  '在庫締年月
Dim agstrTaisyoubiFrom  '対象日(From)
Dim agstrTaisyoubiTo    '対象日(To)
Dim agstrGetudo			'月度
Dim agintZaikoUpdflg	'在庫更新ﾌﾗｸﾞ

Dim aglngGyoshokuCd
Dim agstrKirikaeTime

Dim apWkTime
Dim apKamoku
Dim apKamokuNm
Dim agstrHyojiTbl()
Dim apHaisoCd

Dim agintHyojiKensu			'1ページの最大表示件数
Dim agstrHyojiResult		'改ページ判断フラグ
Dim aglngRecNum				'ページのレコードナンバー
Dim aglngRecCnt				'検索結果データ総数
Dim agintKensakuHoukou		'検索方向

Dim aglngShimeFlg			'締フラグ
Dim agblnReadOnly			'読込専用
Dim agstrErrMsg				'エラーメッセージ

Dim aglngMeisaiCnt          '明細行数

	'メイン
	call Main
	call csRoundNumber
	call cfFmtPoint
	call cfSrchWriteEndLog(false,apWkTime)
	call cfCloseDatabase

    'JavaScript関数作成
    call cfFormatNumber()
    call csRoundNumber()

Sub Main()
'************************************************************************
'*  関数名　　: sub Main()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub

	'DB接続
	if Not(cfConnectdatabase) then 
		call asErrorHTML(99)
		exit sub
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

    agstrSessionID  = Request("hidSessionID")		'セッションID
    agstrSysDate = Request("hidSysDate")			'作成日付

	aglngKigyoCd	= Session("Wk_ComCd")			'企業コード
	agstrUserId		= Session("LogonID")			'ﾕｰｻﾞｰID

	aglngMotoTenpoCd= Request("selMotoTenpo")		'振替元店舗コード
	agintMotoTenpoKbn= Request("hidMotoTenKbn")		'振替元店舗区分
	aglngMotoBumonCd= Request("selMotoBumon")		'振替元部門コード
	aglngSakiChikuCd= Request("selSakiChiku")		'振替先地区CD
	aglngSakiGyotaiCd= Request("selSakiGyotai")		'振替先業態CD
	aglngSakiTenpoCd= Request("selSakiTenpo")		'振替先店舗CD
	aglngSakiBumonCd= Request("selSakiBumon")		'振替先部門CD

	aglngKamokuCd	=Request("selKamoku")			'科目CD
	aglngShiireCd	= Request("hidShiireCd")		'仕入先コード
	aglngShokuzaiCd = Request("hidShokuzaiCd")		'食材コード
	agstrFurikaebi	= Request("hidFurikaebi")		'振替日
	aglngSort		= Request("radSort")			'ソート順

	agintID			= Request("hidID")				'ID
	agstrMsg		= Request("hidMsg")				'エラーメッセージ
	aglngGyoshokuCd	= Request("hidGyoshokuCd")		'業者食材コード
	apWkTime        = Request("hidWkTime")
	apHaisoCd       = Request("selHaiso")
	if apWkTime="" then
		apWkTime=Format(now,"yyyy/mm/dd") & " " & format(now,"hh:nn:ss")
	end if
	call cfSrchWriteLog(false,apWkTime)
	apKamoku        = Request("selKamoku")
	if apKamoku<>"0" then
		apKamokuNm = Request("hidKamokuNM")
	end if
	
    '検索方向
    agintKensakuHoukou = Request("hidPageHoukou")

	agintHyojiKensu = request("selKensu")			'1ページの最大表示件数
	aglngRecNum = Request("hidRecNum")				'ページのレコードナンバー

    aglngShimeFlg = Request("hidShimeFlg")			'締フラグ
    agblnReadOnly = Request("hidReadOnly")			'読込専用

    '明細件数
    aglngMeisaiCnt = Request("hidMeisaiCnt")

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	if (agstrMsg <> "") then
		call asErrorHTML(99)
		exit sub
	end if

    '初期表示
    if (agintKensakuHoukou = "0") then
        '決算日の取得
        if afGetKessanbi() = false then exit sub
        '締年月の取得
        if Not(afGetShimeNengatsu()) then exit sub
        '対象範囲の取得
        If afSetTaisyouHanni() = False Then Exit Sub

        if agblnReadOnly = "1" then
			Call asErrorHTML(20)
            exit sub
        end if
        if Not(afGetSyokuzaiInfo) then exit sub
        'ワーク作成
        if afCreateWkData() = false then exit sub
    end if

	select case cstr(Request("hidPhase"))
	case "0"
		call afGetWk
	case "2"
		if afWkKoushin then
			call afGetWk
		end if
	case "9"
        '決算日の取得
        if afGetKessanbi() = false then exit sub
        '締年月の取得
        if Not(afGetShimeNengatsu()) then exit sub
        '対象範囲の取得
        If afSetTaisyouHanni() = False Then Exit Sub

		if afWkKoushin then
			if Not(afUpdate) then exit sub
			call asErrorHTML(2)
		end if
	case else
		call afGetWk
	end select
	
end sub
%>

<%
function afGetKessanbi()
'************************************************************************
'*  関数名　　: function afGetKessanbi()
'*  版数　　　: 001
'*  機能概要　: 決算日の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2006/02/17 Ver 001 版数を001とする  by toho大森
'*            : 2010/06/04 Rev 10.6.4 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
    Dim apstrSQL                'SQL文
    Dim apintTempDataCnt        'データ件数
    Dim apstrTempDataTbl()      'データ

    afGetKessanbi = false

    '企業マスタからデータ取得
    apstrSQL = "SELECT 決算日,月度ﾌﾗｸﾞ"
    apstrSQL = apstrSQL & " FROM M_企業"
    apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd

    select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,false)
    case SQL_DATA_NONE
    '検索データ無し
        call asErrorHTML(3)
        exit function
    case SQL_NG
    'エラー
		Call csOutputLogTxt(err.number, "afGetKessanbi(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf310")
        call asErrorHTML(99)
        exit function
    end select

    agstrKessanbi = Right("00" & apstrTempDataTbl(0,0),2)       '決算日
    agintGetsudoFlg = apstrTempDataTbl(1,0)                     '月度ﾌﾗｸﾞ
	
	'月度を検索
	agstrGetudo = "0000/00"
	call csGetGetudo(agstrSysDate,agstrKessanbi,agintGetsudoFlg,agstrGetudo)

    afGetKessanbi = true

end function
%>

<%
function afGetShimeNengatsu()
'************************************************************************
'*  関数名　　: function afGetShimeNengatsu()
'*  版数　　　: 001
'*  機能概要　: 在庫締年月の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2006/02/17 Ver 001 版数を001とする  by toho大森
'*            : 2010/06/04 Rev 10.6.4 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
    Dim apstrSQL                'SQL文
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apstrY
	Dim apstrM
	Dim apstrYM					'在庫F(年月)

    afGetShimeNengatsu = false

    apstrSQL = "SELECT 締年月 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD=" & aglngKigyoCd

    select case cfMkArraySearchData(apstrSQL,apintKensu,apstrData,false)
    case SQL_SUCCESS
    case SQL_DATA_NONE
        agstrShimeNengetsu = ""
        afGetShimeNengatsu = true
        exit function
    case SQL_NG
		Call csOutputLogTxt(err.number, "afGetShimeNengatsu(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf310")
        call asErrorHTML(99)
        exit function
    end select

	
	agstrShimeNengetsu=apstrData(0,0)
	'今回年月
	if isnull(apstrData(0,0)) or apstrData(0,0) = "" then
		apstrY = Datepart("yyyy",Dateadd("m",-1,agstrGetudo & "/01"))
		apstrM = right("00" & Datepart("m",Dateadd("m",-1,agstrGetudo & "/01")),2)
		apstrYM = apstrY & "/" & apstrM
	else
		apstrY = Datepart("yyyy",Dateadd("m",1,apstrData(0,0) & "/01"))
		apstrM = right("00" & Datepart("m",Dateadd("m",1,apstrData(0,0) & "/01")),2)
		apstrYM = apstrY & "/" & apstrM
	end if
	agstrKonYM = apstrYM
	'今回締日
	call csGetGetudoDate(agstrKonYM,right("00" & agstrKessanbi,2),agintGetsudoFlg,agstrDate_F,agstrDate_T)
	agstrKonSimeYMD = agstrDate_T
	
	'前回年月
	apstrY = Datepart("yyyy",Dateadd("m",-1,apstrYM & "/01"))
	apstrM = right("00" & Datepart("m",Dateadd("m",-1,apstrYM & "/01")),2)
	agstrZenYM = apstrY & "/" & apstrM
	'前回締日
	call csGetGetudoDate(agstrZenYM,right("00" & agstrKessanbi,2),agintGetsudoFlg,agstrDate_F,agstrDate_T)
	agstrZenSimeYMD = agstrDate_T
	
	'次回年月
	apstrY = Datepart("yyyy",Dateadd("m",1,apstrYM & "/01"))
	apstrM = right("00" & Datepart("m",Dateadd("m",1,apstrYM & "/01")),2)
	agstrJikaiYM = apstrY & "/" & apstrM
	'次回締日
	call csGetGetudoDate(agstrJikaiYM,right("00" & agstrKessanbi,2),agintGetsudoFlg,agstrDate_F,agstrDate_T)
	agstrJikaiSimeYMD = agstrDate_T


    afGetShimeNengatsu = true

end function
%>

<%
Function afSetTaisyouHanni()
'************************************************************************
'*  関数名　　: Function afSetTaisyouHanni()
'*  版数　　　: 001
'*  機能概要　: 対象範囲の設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/02/17 Ver 001 版数を001とする  by toho大森
'*            : 2010/06/04 Rev 10.6.4 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
    Dim apstrShimebi        '締日
    Dim apstrGetsudo        '月度
    Dim apstrWork           'ワーク

	afSetTaisyouHanni = False

    if agstrShimeNengetsu <> "" then
    '在庫締が行われている
        '対象範囲From(締年月の翌月度の開始日)
        Call csGetGetudoDate(LEFT(DATEADD("m",1,agstrShimeNengetsu & "/01"),7) _
            ,agstrKessanbi,agintGetsudoFlg,agstrTaisyoubiFrom,apstrWork)
        '対象範囲To(締年月の翌々月度の終了日)
        Call csGetGetudoDate(LEFT(DATEADD("m",2,agstrShimeNengetsu & "/01"),7) _
            ,agstrKessanbi,agintGetsudoFlg,apstrWork,agstrTaisyoubiTo)
    else
    '在庫締が行われてない
        'システム日付の月度を取得
        Call csGetGetudo(Format(now,"yyyy/mm/dd"),agstrKessanbi,agintGetsudoFlg,apstrGetsudo)
        '対象範囲From(システム日付の前月度の開始日)
        Call csGetGetudoDate(LEFT(DATEADD("m",-1,apstrGetsudo & "/01"),7) _
            ,agstrKessanbi,agintGetsudoFlg,agstrTaisyoubiFrom,apstrWork)
        '対象範囲To(システム日付の月度の終了日)
        Call csGetGetudoDate(apstrGetsudo,agstrKessanbi,agintGetsudoFlg,apstrWork,agstrTaisyoubiTo)
    end if

    agblnReadOnly = 0
    '一覧から起動された場合、更新可能かどうかをチェック
    if agstrFurikaebi <> "" then
        if NOT (aglngShimeFlg = "1") then
            if (agstrTaisyoubiTo < agstrFurikaebi) OR (agstrTaisyoubiFrom > agstrFurikaebi) then
                agblnReadOnly = 1
            end if
		else
			agblnReadOnly = 1
        end if
    end if

	afSetTaisyouHanni = True
end Function
%>

<%
function afSetFurikaeKbn()
'************************************************************************
'*  関数名　　: Sub afSetFurikaeKbn()
'*  版数　　　: 001
'*  機能概要　: パラメータ情報の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/02/17 Ver 001 版数を001とする  by toho大森
'*            : 2010/06/04 Rev 10.6.4 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
    Dim apstrSQL                'SQL文
    Dim apintSakiTenpoKbn       '振替先店舗区分

    afSetFurikaeKbn = false

    '振替先店舗区分の取得
    apstrSQL = "SELECT M_店舗.店舗区分"
    apstrSQL = apstrSQL & " FROM M_店舗"
    apstrSQL = apstrSQL & " WHERE M_店舗.企業CD = " & aglngKigyoCd
    apstrSQL = apstrSQL & " AND M_店舗.店舗CD = " & aglngSakiTenpoCd

    select case cfGetSearchData(apstrSQL,apintSakiTenpoKbn,false)
    case SQL_DATA_NONE
    '検索データ無し
        call asErrorHTML(4)
        exit function
    case SQL_NG
    'エラー
		Call csOutputLogTxt(err.number, "afSetFurikaeKbn(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf310")
        call asErrorHTML(99)
        exit function
    end select

	'振替区分の設定
    if cint(apintSakiTenpoKbn) <> 0 OR cint(agintMotoTenpoKbn) <> 0 then
    '本部振替
        aglngFurikaeKbn = 0
    else
    '振替
        aglngFurikaeKbn = 1
    end if

	'振替パターンの設定
	IF (cint(apintSakiTenpoKbn) = 0 AND cint(agintMotoTenpoKbn) = 0) _ 
	   OR (cint(apintSakiTenpoKbn) <> 0 AND cint(agintMotoTenpoKbn) <> 0) then
	    aglngFurikaePtn = 0        '店舗間、もしくは本部(配送部門）間の振替
	ELSE
	    IF cint(apintSakiTenpoKbn) = 0 then
	        aglngFurikaePtn = 1    '本部(配送部門）→ 店舗
	    ELSE
	        aglngFurikaePtn = 2    '店舗 → 本部(配送部門）
		end if
    end if

    afSetFurikaeKbn = true

end function
%>

<%
function afGetSyokuzaiInfo
'************************************************************************
'*  関数名　　: function afGetSyokuzaiInfo()
'*  版数　　　: 001
'*  機能概要　: 食材情報取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2006/04/11 Ver 001 版数を001とする  by 山村
'*            : 2010/06/04 Rev 10.6.4 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
Dim xSql	'SQL
Dim xTemp() 'Temp
Dim xCnt

	afGetSyokuzaiInfo = false

	xSql = " SELECT"
	xSql = xSql & " 新単価開始日"				'0
	xSql = xSql & ",店舗旧売価"					'1
	xSql = xSql & ",店舗新売価"					'2
	xSql = xSql & ",新仕入先開始日"				'3
	xSql = xSql & ",新新単価開始日"				'4
	xSql = xSql & ",新店舗旧売価"				'5	
	xSql = xSql & ",新店舗新売価"				'6
	xSql = xSql & ",新振替単価開始日"			'7
	xSql = xSql & ",振替単価"					'8
	xSql = xSql & ",振替単価適用区分"			'9
	xSql = xSql & ",新振替単価"					'10
	xSql = xSql & ",新振替単価適用区分"			'11
	xSql = xSql & ",半製品区分"					'12
	xSql = xSql & ",半製品原価"					'13	
	xSql = xSql & ",本部配送ﾊﾟﾀｰﾝCD"			'14	
	
	xSql = xSql & " FROM VM_企業店舗食材"
	xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
	xSql = xSql & "   AND 店舗CD=" & aglngMotoTenpoCd
	xSql = xSql & "   AND 企業食材CD='" & aglngShokuzaiCd & "'"
	
    select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
    case SQL_DATA_NONE
    '検索データ無し
        call asErrorHTML(7)
        exit function
    case SQL_NG
    'エラー
		Call csOutputLogTxt(err.number, "afGetSyokuzaiInfo(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ggf310")
        call asErrorHTML(99)
        exit function
    end select
	
	if xTemp(12,0) = "1" then
	'半製品
		apMotoTanka = xTemp(13,0)
	else	
		if xTemp(3,0)>agstrFurikaebi then
		'旧仕入先
			if xTemp(0,0)>agstrFurikaebi then
			'旧売価
				apMotoTanka = xTemp(1,0)
			else
			'新売価
				apMotoTanka = xTemp(2,0)
			end if
		else
		'新仕入先
			if xTemp(4,0)>agstrFurikaebi then
			'旧売価
				apMotoTanka = xTemp(5,0)
			else
			'新売価
				apMotoTanka = xTemp(6,0)
			end if
		end if
	end if

	if xTemp(7,0)>agstrFurikaebi then
	'旧振替単価
		select case xTemp(9,0)
		case "0"
			apTanka = round(ccur(apMotoTanka*100) * (1+ ccur(xTemp(8,0))/100),0)/100
		case "1"
			apTanka = ccur(apMotoTanka) + ccur(xTemp(8,0))
		case else
			apTanka = xTemp(8,0)
		end select
	else
	'新振替単価
		select case xTemp(11,0)
		case "0"
			apTanka = round(ccur(apMotoTanka*100) * (1+ ccur(xTemp(10,0))/100),0)/100
		case "1"
			apTanka = ccur(apMotoTanka) + ccur(xTemp(10,0))
		case else
			apTanka = xTemp(10,0)
		end select
	end if
	
	apHaisoPtn = xTemp(14,0)
		
	afGetSyokuzaiInfo = true

end function
%>
 
<%
function afCreateWkData()
'************************************************************************
'*  関数名　　: function afCreateWkData()
'*  版数　　　: 001
'*  機能概要　: ワーク作成
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2006/02/17 Ver 001 版数を001とする  by toho大森
'*            : 2010/06/04 Rev 10.6.4 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
    Dim apobjCommand       'ｺﾏﾝﾄﾞ
    Dim apstrSQL           'SQL文
	Dim strGetsudo         '月度

	Dim aplngKamokuCd

On Error Resume next

    afCreateWkData=false

    'システム日付取得
    agstrSysDate = cfSetDatetime()

'	'DB接続
'	call cfConnectDatabase

    '振替日の月度の取得
	call csGetGetudo(agstrFurikaebi,agstrKessanbi,agintGetsudoFlg,strGetsudo)

    'ワークテーブルからデータを削除
    apstrSQL = "DELETE FROM WG_食材振替一括入力 "
    apstrSQL = apstrSQL & "WHERE SESSIONID = " & agstrSessionID
    '実行
    objConn.EXECUTE apstrSQL
    'エラー
    if err<>0 then
		Call csOutputLogTxt(err.number, "afCreateWkData(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf310")
        call asErrorHTML(99)
        exit function
    end if

    'ワークテーブルにデータ追加
	'G_振替Fより取得 ⇒ 新規及び変更振替確定：科目CDが未指定を考慮
	apstrSQL = "INSERT INTO WG_食材振替一括入力 ( "
	apstrSQL = apstrSQL & "SESSIONID,作成日時,処理区分, "
	apstrSQL = apstrSQL & "企業食材CD,企業食材名称, "
	apstrSQL = apstrSQL & "企業CD,振替元店舗CD,振替元部門CD, "
	apstrSQL = apstrSQL & "振替先地区CD,振替先地区名称,振替先業態CD,振替先業態名称, "
	apstrSQL = apstrSQL & "振替先店舗CD,振替先店舗名称,振替先部門CD,振替先部門名称, "
	apstrSQL = apstrSQL & "単位名称,振替数量,振替単価,振替金額, "
	apstrSQL = apstrSQL & "振替日,ﾋﾟｯｷﾝｸﾞ日,発注日, "
	apstrSQL = apstrSQL & "本部最終仕入単価,振替ID, "
	apstrSQL = apstrSQL & "管理番号,納品日,科目CD,振替区分,振替先店舗区分,振替ﾊﾟﾀｰﾝ,入荷ID "
	apstrSQL = apstrSQL & ") "
	apstrSQL = apstrSQL & "SELECT '" & agstrSessionID & "', "
	apstrSQL = apstrSQL & "'" & agstrSysDate & "', "
	apstrSQL = apstrSQL & "CASE WHEN G_入荷予定F.発注数量 IS NULL "
	apstrSQL = apstrSQL & "     THEN (CASE WHEN G_振替F.振替数量 IS NULL "
	apstrSQL = apstrSQL & "                THEN 1 ELSE 0 END) "
	apstrSQL = apstrSQL & "     ELSE 1 END, "
	apstrSQL = apstrSQL & "VM_企業店舗食材.企業食材CD,VM_企業店舗食材.企業食材名称, "
'	apstrSQL = apstrSQL & "VM_企業店舗食材.企業CD,G_振替F.振替元店舗CD,G_振替F.振替元部門CD, "
	apstrSQL = apstrSQL & "VM_企業店舗食材.企業CD, "
	apstrSQL = apstrSQL & "" & aglngMotoTenpoCd & ", "
	apstrSQL = apstrSQL & "" & aglngMotoBumonCd & ", "
	apstrSQL = apstrSQL & "M_店舗.地区CD,M_地区.地区名称, "
	apstrSQL = apstrSQL & "M_店舗.業態CD,M_業態.業態名称, "
'	apstrSQL = apstrSQL & "G_振替F.振替先店舗CD,M_店舗.店舗名称, "
'	apstrSQL = apstrSQL & "G_振替F.振替先部門CD,M_部門.部門名称, "
	apstrSQL = apstrSQL & "VM_企業店舗食材.店舗CD,M_店舗.店舗名称, "
	apstrSQL = apstrSQL & "ISNULL(M_部門.部門CD,0),M_部門.部門名称, "
	apstrSQL = apstrSQL & "M_単位.単位名称, "
	apstrSQL = apstrSQL & "ISNULL( "
	apstrSQL = apstrSQL & "  CASE WHEN G_入荷予定F.発注数量 IS NULL "
	apstrSQL = apstrSQL & "       THEN G_振替F.振替数量 "
	apstrSQL = apstrSQL & "       ELSE G_入荷予定F.発注数量 END "
	apstrSQL = apstrSQL & "       ,0) , "
	apstrSQL = apstrSQL & " IsNull(G_入荷予定F.発注単価,IsNull(G_振替F.振替単価,"
	if cint(agintMotoTenpoKbn)<>0 then
		apstrSQL = apstrSQL & apMotoTanka & ")),"
	else
		apstrSQL = apstrSQL & "CASE WHEN M_店舗.店舗区分=0 THEN " & apMotoTanka & " ELSE " & apTanka & " END)),"
	end if
'	apstrSQL = apstrSQL & "CASE "
'	apstrSQL = apstrSQL & "WHEN G_入荷予定F.発注単価 IS NULL "
'	apstrSQL = apstrSQL & "THEN "
'	apstrSQL = apstrSQL & " CASE "
'	apstrSQL = apstrSQL & "  WHEN G_振替F.振替単価 IS NOT NULL "
'	apstrSQL = apstrSQL & "  THEN G_振替F.振替単価 "
'	apstrSQL = apstrSQL & "  ELSE "
'	apstrSQL = apstrSQL & "    (CASE WHEN M_店舗.店舗区分 <> 0 AND " & agintMotoTenpoKbn & " <> 0 "
'	apstrSQL = apstrSQL & "     THEN "	'本部振替時
'	apstrSQL = apstrSQL & "     (CASE WHEN VM_企業店舗食材.配送部門CD = 0 AND "
'	apstrSQL = apstrSQL & "                VM_企業店舗食材.配送区分 = 0 "
'	apstrSQL = apstrSQL & "      THEN (CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 "
'	apstrSQL = apstrSQL & "            ELSE (CASE WHEN WK.店舗単価 IS NULL "
'	apstrSQL = apstrSQL & "                  THEN (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrFurikaebi & "' " 
'	apstrSQL = apstrSQL & "                        THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrFurikaebi & "' " 
'	apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END) "
'	apstrSQL = apstrSQL & "                        ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrFurikaebi & "' " 
'	apstrSQL = apstrSQL & "                              THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END) "
'	apstrSQL = apstrSQL & "                        END) "
'	apstrSQL = apstrSQL & "                  ELSE WK.店舗単価 END) "
'	apstrSQL = apstrSQL & "            END) "
'	apstrSQL = apstrSQL & "      ELSE (CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 "
'	apstrSQL = apstrSQL & "            ELSE (CASE "			'振替単価適用区分による振替単価算出
'	apstrSQL = apstrSQL & "                   (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrFurikaebi & "' "
'	apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.振替単価適用区分 "
'	apstrSQL = apstrSQL & "                    ELSE VM_企業店舗食材.新振替単価適用区分 END) "
'	apstrSQL = apstrSQL & "                  WHEN 0 "		'0：UP率 ⇒ 本部単価×振替単価(率)
'	apstrSQL = apstrSQL & "                  THEN ROUND( "	'小数3位で丸め
'	apstrSQL = apstrSQL & "                   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrFurikaebi & "' " 
'	apstrSQL = apstrSQL & "                    THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrFurikaebi & "' " 
'	apstrSQL = apstrSQL & "                          THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END) "
'	apstrSQL = apstrSQL & "                    ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrFurikaebi & "' " 
'	apstrSQL = apstrSQL & "                          THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
'	apstrSQL = apstrSQL & "                    END) * (100 + "
'	apstrSQL = apstrSQL & "                   (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrFurikaebi & "' "
'	apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.振替単価 "
'	apstrSQL = apstrSQL & "                    ELSE VM_企業店舗食材.新振替単価 END) "
'	apstrSQL = apstrSQL & "                    )/ 100,3) "
'	apstrSQL = apstrSQL & "                  WHEN 1 "		'1：UP額 ⇒ 本部単価＋振替単価(額)
'	apstrSQL = apstrSQL & "                  THEN ROUND( "	'小数3位で丸め
'	apstrSQL = apstrSQL & "                   (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrFurikaebi & "' " 
'	apstrSQL = apstrSQL & "                    THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrFurikaebi & "' " 
'	apstrSQL = apstrSQL & "                          THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END) "
'	apstrSQL = apstrSQL & "                    ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrFurikaebi & "' " 
'	apstrSQL = apstrSQL & "                          THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END) "
'	apstrSQL = apstrSQL & "                    END) + "
'	apstrSQL = apstrSQL & "                   (CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & agstrFurikaebi & "' "
'	apstrSQL = apstrSQL & "                    THEN VM_企業店舗食材.振替単価 "
'	apstrSQL = apstrSQL & "                    ELSE VM_企業店舗食材.新振替単価 END) "
'	apstrSQL = apstrSQL & "                    ,3) "
'	apstrSQL = apstrSQL & "                  WHEN 2 "		'2：固定額 ⇒ 振替単価(額)
'	apstrSQL = apstrSQL & "                  THEN VM_企業店舗食材.振替単価 END) "
'	apstrSQL = apstrSQL & "            END) "
'	apstrSQL = apstrSQL & "      END) "
'	apstrSQL = apstrSQL & "     ELSE "	'本部振替以外時
'	apstrSQL = apstrSQL & "     (CASE WHEN VM_企業店舗食材.半製品区分 = 1 THEN VM_企業店舗食材.半製品原価 "
'	apstrSQL = apstrSQL & "      ELSE (CASE WHEN WK.店舗単価 IS NULL "
'	apstrSQL = apstrSQL & "            THEN (CASE WHEN VM_企業店舗食材.新仕入先開始日>'" & agstrFurikaebi & "' " 
'	apstrSQL = apstrSQL & "                  THEN (CASE WHEN VM_企業店舗食材.新単価開始日>'" & agstrFurikaebi & "' " 
'	apstrSQL = apstrSQL & "                        THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END) "
'	apstrSQL = apstrSQL & "                  ELSE (CASE WHEN VM_企業店舗食材.新新単価開始日>'" & agstrFurikaebi & "' " 
'	apstrSQL = apstrSQL & "                        THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END) "
'	apstrSQL = apstrSQL & "                  END) "
'	apstrSQL = apstrSQL & "            ELSE WK.店舗単価 END) "
'	apstrSQL = apstrSQL & "      END) "
'	apstrSQL = apstrSQL & "     END) "
'	apstrSQL = apstrSQL & "  END "
'	apstrSQL = apstrSQL & "ELSE G_入荷予定F.発注単価 END, "

'	apstrSQL = apstrSQL & "ISNULL(G_振替F.振替金額,0), "
	apstrSQL = apstrSQL & "ISNULL( "
	apstrSQL = apstrSQL & "  CASE WHEN G_入荷予定F.発注金額 IS NULL "
	apstrSQL = apstrSQL & "       THEN G_振替F.振替金額 "
	apstrSQL = apstrSQL & "       ELSE G_入荷予定F.発注金額 END "
	apstrSQL = apstrSQL & "       ,0), "
	apstrSQL = apstrSQL & "'" & agstrFurikaebi & "', "
'	apstrSQL = apstrSQL & "G_振替F.ﾋﾟｯｷﾝｸﾞ日,G_振替F.発注日, "
	if cint(agintMotoTenpoKbn)=2 then
		apstrSQL = apstrSQL & " LEFT(REPLACE(CONVERT(varchar,DateAdd(d, -IsNull(WK_ﾋﾟｯｷﾝｸﾞ店舗.ﾋﾟｯｷﾝｸﾞ日,IsNull(WK_ﾋﾟｯｷﾝｸﾞ地区.ﾋﾟｯｷﾝｸﾞ日,IsNull(WK_ﾋﾟｯｷﾝｸﾞ企業.ﾋﾟｯｷﾝｸﾞ日,0))),'" & agstrFurikaebi & "'),120),'-','/'),10),"
	else
		apstrSQL = apstrSQL & " IsNull(G_入荷予定F.ﾋﾟｯｷﾝｸﾞ日,G_振替F.ﾋﾟｯｷﾝｸﾞ日),"
	end if
	apstrSQL = apstrSQL & " IsNull(G_入荷予定F.発注日,G_振替F.発注日),"
	apstrSQL = apstrSQL & " IsNull(G_入荷予定F.発注単価,IsNull(G_振替F.振替単価,"
	if cint(agintMotoTenpoKbn)<>0 then
		apstrSQL = apstrSQL & apMotoTanka & ")),"
	else
		apstrSQL = apstrSQL & "CASE WHEN M_店舗.店舗区分=0 THEN " & apMotoTanka & " ELSE " & apTanka & " END)),"
	end if
'	apstrSQL = apstrSQL & "CASE "
'	apstrSQL = apstrSQL & "WHEN G_入荷予定F.発注単価 IS NULL "
'	apstrSQL = apstrSQL & "THEN "
'	apstrSQL = apstrSQL & " CASE "
'	apstrSQL = apstrSQL & "  WHEN G_振替F.振替単価 IS NOT NULL "
'	apstrSQL = apstrSQL & "  THEN G_振替F.振替単価 "
'	apstrSQL = apstrSQL & "  ELSE (CASE "
'	apstrSQL = apstrSQL & "        WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrFurikaebi & "' "
'	apstrSQL = apstrSQL & "         AND VM_企業店舗食材.新単価開始日 > '" & agstrFurikaebi & "' "
'	apstrSQL = apstrSQL & "        THEN VM_企業店舗食材.本部旧売価 "
'	apstrSQL = apstrSQL & "        WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrFurikaebi & "' "
'	apstrSQL = apstrSQL & "         AND VM_企業店舗食材.新単価開始日 <= '" & agstrFurikaebi & "' "
'	apstrSQL = apstrSQL & "        THEN VM_企業店舗食材.本部新売価 "
'	apstrSQL = apstrSQL & "        WHEN VM_企業店舗食材.新仕入先開始日 <= '" & agstrFurikaebi & "' "
'	apstrSQL = apstrSQL & "         AND VM_企業店舗食材.新新単価開始日 > '" & agstrFurikaebi & "' "
'	apstrSQL = apstrSQL & "        THEN VM_企業店舗食材.新本部旧売価 "
'	apstrSQL = apstrSQL & "        WHEN VM_企業店舗食材.新仕入先開始日 <= '" & agstrFurikaebi & "' "
'	apstrSQL = apstrSQL & "         AND VM_企業店舗食材.新新単価開始日 <= '" & agstrFurikaebi & "' "
'	apstrSQL = apstrSQL & "        THEN VM_企業店舗食材.新本部新売価 END) END "
'	apstrSQL = apstrSQL & "ELSE G_入荷予定F.発注単価 END, "
'	apstrSQL = apstrSQL & "ISNULL(G_振替F.ID,0), "
'	apstrSQL = apstrSQL & "ISNULL(G_振替F.管理番号,0), "
'	apstrSQL = apstrSQL & "G_振替F.納品日, "
	apstrSQL = apstrSQL & "ISNULL( "
	apstrSQL = apstrSQL & "  CASE WHEN G_入荷予定F.振替ID IS NULL "
	apstrSQL = apstrSQL & "       THEN G_振替F.ID "
	apstrSQL = apstrSQL & "       ELSE G_入荷予定F.振替ID END "
	apstrSQL = apstrSQL & "       ,0), "
	apstrSQL = apstrSQL & "ISNULL(G_振替F.管理番号,0), "
	apstrSQL = apstrSQL & "CASE WHEN G_入荷予定F.納品日 IS NULL "
	apstrSQL = apstrSQL & "     THEN G_振替F.納品日 "
	apstrSQL = apstrSQL & "     ELSE G_入荷予定F.納品日 END, "

	'科目選択指定時(0以外)は振替F、0指定時は大分類Mから科目CDをセット
	if aglngKamokuCd <> "0" then
'		apstrSQL = apstrSQL & "ISNULL(G_振替F.科目CD,0), "
'		apstrSQL = apstrSQL & "ISNULL( "
'		apstrSQL = apstrSQL & "  CASE WHEN G_入荷予定F.科目CD IS NULL "
'		apstrSQL = apstrSQL & "       THEN G_振替F.科目CD "
'		apstrSQL = apstrSQL & "       ELSE G_入荷予定F.科目CD END "
'		apstrSQL = apstrSQL & "       ,0), "
		apstrSQL = apstrSQL & "  CASE WHEN G_入荷予定F.科目CD IS NULL "
		apstrSQL = apstrSQL & "       THEN CASE WHEN G_振替F.科目CD IS NULL "
		apstrSQL = apstrSQL & "                 THEN " & aglngKamokuCd & " "
		apstrSQL = apstrSQL & "                 ELSE G_振替F.科目CD END "
		apstrSQL = apstrSQL & "       ELSE G_入荷予定F.科目CD END, "
	else
		apstrSQL = apstrSQL & "M_企業食材.科目CD, "
	end if
	apstrSQL = apstrSQL & "(CASE WHEN M_店舗.店舗区分 <> 0 OR " & agintMotoTenpoKbn & " <> 0 "
	apstrSQL = apstrSQL & " THEN 0 ELSE 1 END), "
	apstrSQL = apstrSQL & "M_店舗.店舗区分, "
	apstrSQL = apstrSQL & "(CASE WHEN (M_店舗.店舗区分 = 0 AND " & agintMotoTenpoKbn & " = 0) "
	apstrSQL = apstrSQL & "           OR (M_店舗.店舗区分 <> 0 AND " & agintMotoTenpoKbn & " <> 0) "
	apstrSQL = apstrSQL & "      THEN 0 "
	apstrSQL = apstrSQL & "      ELSE CASE WHEN M_店舗.店舗区分 = 0 "
	apstrSQL = apstrSQL & "                THEN 1 ELSE 2 END "
	apstrSQL = apstrSQL & "      END),"

	apstrSQL = apstrSQL & " IsNull(G_入荷予定F.ID,0) "

	apstrSQL = apstrSQL & "FROM ( "
	apstrSQL = apstrSQL & "  SELECT * FROM VM_企業店舗食材 "
	apstrSQL = apstrSQL & "  WHERE 企業CD= " & aglngKigyoCd & " "
	apstrSQL = apstrSQL & "  AND   企業食材CD = '" & aglngShokuzaiCd & "') AS VM_企業店舗食材 "

	apstrSQL = apstrSQL & "LEFT JOIN M_店舗 "
	apstrSQL = apstrSQL & " ON  VM_企業店舗食材.企業CD = M_店舗.企業CD "
	apstrSQL = apstrSQL & " AND VM_企業店舗食材.店舗CD = M_店舗.店舗CD "
	
	if cint(agintMotoTenpoKbn)=2 then
		apstrSQL = apstrSQL & "LEFT JOIN (SELECT * FROM M_配送ﾋﾟｯｷﾝｸﾞ日 WHERE 企業CD=" & aglngKigyoCd 
		apstrSQL = apstrSQL & "                                         AND 店舗CD=0 AND 地区CD=0 AND 配送ﾊﾟﾀｰﾝCD=" & apHaisoPtn & ") WK_ﾋﾟｯｷﾝｸﾞ企業"
		apstrSQL = apstrSQL & " ON  M_店舗.企業CD = WK_ﾋﾟｯｷﾝｸﾞ企業.企業CD "
		apstrSQL = apstrSQL & "LEFT JOIN (SELECT * FROM M_配送ﾋﾟｯｷﾝｸﾞ日 WHERE 企業CD=" & aglngKigyoCd 
		apstrSQL = apstrSQL & "                                         AND 店舗CD=0 AND 配送ﾊﾟﾀｰﾝCD=" & apHaisoPtn & ") WK_ﾋﾟｯｷﾝｸﾞ地区"
		apstrSQL = apstrSQL & " ON  M_店舗.企業CD = WK_ﾋﾟｯｷﾝｸﾞ地区.企業CD "
		apstrSQL = apstrSQL & " AND M_店舗.地区CD = WK_ﾋﾟｯｷﾝｸﾞ地区.地区CD "
		apstrSQL = apstrSQL & "LEFT JOIN (SELECT * FROM M_配送ﾋﾟｯｷﾝｸﾞ日 WHERE 企業CD=" & aglngKigyoCd 
		apstrSQL = apstrSQL & "                                         AND 地区CD=0 AND 配送ﾊﾟﾀｰﾝCD=" & apHaisoPtn & ") WK_ﾋﾟｯｷﾝｸﾞ店舗"
		apstrSQL = apstrSQL & " ON  M_店舗.企業CD = WK_ﾋﾟｯｷﾝｸﾞ店舗.企業CD "
		apstrSQL = apstrSQL & " AND M_店舗.店舗CD = WK_ﾋﾟｯｷﾝｸﾞ店舗.店舗CD "
	end if
	
	apstrSQL = apstrSQL & "LEFT JOIN ( "
	apstrSQL = apstrSQL & "  SELECT 企業CD,店舗CD,部門CD,部門名称 "
	apstrSQL = apstrSQL & "  FROM M_部門 "
	apstrSQL = apstrSQL & "  WHERE 企業CD = " & aglngKigyoCd & " "
	apstrSQL = apstrSQL & "  UNION "
	apstrSQL = apstrSQL & "  SELECT 企業CD,店舗CD,0 AS 部門CD,'未設定' AS 部門名称 "
	apstrSQL = apstrSQL & "  FROM M_店舗 "
	apstrSQL = apstrSQL & "  WHERE 企業CD = " & aglngKigyoCd & ") AS M_部門 "
	apstrSQL = apstrSQL & " ON  M_店舗.企業CD = M_部門.企業CD "
	apstrSQL = apstrSQL & " AND M_店舗.店舗CD = M_部門.店舗CD "
	apstrSQL = apstrSQL & "LEFT JOIN M_地区 "
	apstrSQL = apstrSQL & " ON  M_店舗.企業CD = M_地区.企業CD "
	apstrSQL = apstrSQL & " AND M_店舗.地区CD = M_地区.地区CD "
	apstrSQL = apstrSQL & "LEFT JOIN M_業態 "
	apstrSQL = apstrSQL & " ON  M_店舗.企業CD = M_業態.企業CD "
	apstrSQL = apstrSQL & " AND M_店舗.業態CD = M_業態.業態CD "
	'科目コード取得 ⇒ 新規振替確定：科目CDが未指定の場合は食材大分類の科目CDを使用
	if aglngKamokuCd = "0" then
		apstrSQL = apstrSQL & "LEFT JOIN ( "
		apstrSQL = apstrSQL & "  SELECT M_企業食材.企業CD,M_企業食材.企業食材CD,M_大分類.科目CD "
		apstrSQL = apstrSQL & "  FROM M_企業食材 "
		apstrSQL = apstrSQL & "    INNER JOIN M_大分類 "
		apstrSQL = apstrSQL & "    ON M_企業食材.企業CD = M_大分類.企業CD "
		apstrSQL = apstrSQL & "    AND M_企業食材.大分類CD = M_大分類.大分類CD "
		apstrSQL = apstrSQL & "  WHERE M_企業食材.企業CD = " & aglngKigyoCd & ") AS M_企業食材 "
		apstrSQL = apstrSQL & " ON  VM_企業店舗食材.企業CD = M_企業食材.企業CD "
		apstrSQL = apstrSQL & " AND VM_企業店舗食材.企業食材CD = M_企業食材.企業食材CD "
	end if

'	apstrSQL = apstrSQL & "LEFT JOIN G_在庫F "
'	apstrSQL = apstrSQL & " ON  G_振替F.企業CD = G_在庫F.企業CD "
'	apstrSQL = apstrSQL & " AND G_振替F.振替元店舗CD = G_在庫F.店舗CD "
'	apstrSQL = apstrSQL & " AND G_振替F.振替元部門CD = G_在庫F.部門CD "
'	apstrSQL = apstrSQL & " AND G_振替F.企業食材CD = G_在庫F.企業食材CD "
	apstrSQL = apstrSQL & "LEFT JOIN ( "
	apstrSQL = apstrSQL & "  SELECT G_振替F.*,店舗区分 FROM G_振替F "
	apstrSQL = apstrSQL & "  LEFT JOIN M_店舗 "
	apstrSQL = apstrSQL & "   ON  G_振替F.企業CD = M_店舗.企業CD "
	apstrSQL = apstrSQL & "   AND G_振替F.振替先店舗CD = M_店舗.店舗CD "
	apstrSQL = apstrSQL & "  WHERE G_振替F.企業CD = " & aglngKigyoCd & " "
	apstrSQL = apstrSQL & "  AND   G_振替F.振替元店舗CD = " & aglngMotoTenpoCd & " "
	apstrSQL = apstrSQL & "  AND   G_振替F.振替元部門CD = " & aglngMotoBumonCd & " "
	'地区・業態・店舗・部門選択指定時(0以外)は条件に付加
	if left(aglngSakiChikuCd,1) <> "N" and aglngSakiChikuCd <> "" and ISNULL(aglngSakiChikuCd) = false then
		apstrSQL = apstrSQL & "AND M_店舗.地区CD IN (" & aglngSakiChikuCd & ") "
	end if
	if left(aglngSakiGyotaiCd,1) <> "N" and aglngSakiGyotaiCd <> "" and ISNULL(aglngSakiGyotaiCd) = false then
		apstrSQL = apstrSQL & "AND M_店舗.業態CD IN (" & aglngSakiGyotaiCd & ") "
	end if
	if left(aglngSakiTenpoCd,1) <> "N" and aglngSakiTenpoCd <> "" and ISNULL(aglngSakiTenpoCd) = false then
		apstrSQL = apstrSQL & "AND G_振替F.振替先店舗CD IN (" & aglngSakiTenpoCd & ") "
	end if
	if left(aglngSakiBumonCd,1) <> "N" and aglngSakiBumonCd <> "" and ISNULL(aglngSakiBumonCd) = false then
		apstrSQL = apstrSQL & "AND G_振替F.振替先部門CD IN (" & aglngSakiBumonCd & ") "
	end if
	'科目選択指定時(0以外)は条件に付加
	if aglngKamokuCd <> "0" and aglngKamokuCd <> "" and ISNULL(aglngKamokuCd) = false then
		apstrSQL = apstrSQL & "AND G_振替F.科目CD = " & aglngKamokuCd & " "
	end if
	apstrSQL = apstrSQL & "  AND G_振替F.振替区分 = "
	apstrSQL = apstrSQL & "  (CASE WHEN M_店舗.店舗区分 <> 0 OR " & agintMotoTenpoKbn & " <> 0 "
	apstrSQL = apstrSQL & "   THEN 0 ELSE 1 END) "
	apstrSQL = apstrSQL & "  AND G_振替F.振替日 = '" & agstrFurikaebi & "' "
	apstrSQL = apstrSQL & "  AND G_振替F.企業食材CD = '" & aglngShokuzaiCd & "') AS G_振替F "
	apstrSQL = apstrSQL & " ON  VM_企業店舗食材.企業CD = G_振替F.企業CD "
	apstrSQL = apstrSQL & " AND VM_企業店舗食材.店舗CD = G_振替F.振替先店舗CD "
	apstrSQL = apstrSQL & " AND VM_企業店舗食材.企業食材CD = G_振替F.企業食材CD "
	apstrSQL = apstrSQL & " AND ISNULL(M_部門.部門CD,0) = G_振替F.振替先部門CD "
	'科目選択指定時(0以外)は条件に付加
	if aglngKamokuCd = "0" then
		apstrSQL = apstrSQL & "AND G_振替F.科目CD = M_企業食材.科目CD "
	end if

	apstrSQL = apstrSQL & "LEFT JOIN ( "
	apstrSQL = apstrSQL & "  SELECT G_入荷予定F.*,店舗区分 FROM G_入荷予定F "
	apstrSQL = apstrSQL & "  LEFT JOIN M_店舗 "
	apstrSQL = apstrSQL & "   ON  G_入荷予定F.企業CD = M_店舗.企業CD "
	apstrSQL = apstrSQL & "   AND G_入荷予定F.店舗CD = M_店舗.店舗CD "
	apstrSQL = apstrSQL & "  LEFT JOIN G_振替F "
	apstrSQL = apstrSQL & "   ON  G_入荷予定F.企業CD = G_振替F.企業CD "
	apstrSQL = apstrSQL & "   AND G_入荷予定F.納品日 = G_振替F.納品日 "
	apstrSQL = apstrSQL & "   AND G_入荷予定F.発注日 = G_振替F.発注日 "
	apstrSQL = apstrSQL & "   AND G_入荷予定F.店舗CD = G_振替F.振替先店舗CD "
	apstrSQL = apstrSQL & "   AND G_入荷予定F.部門CD = G_振替F.振替先部門CD "
	apstrSQL = apstrSQL & "   AND G_入荷予定F.科目CD = G_振替F.科目CD "
	apstrSQL = apstrSQL & "   AND G_入荷予定F.配送部門CD = G_振替F.振替元店舗CD "
	apstrSQL = apstrSQL & "   AND G_入荷予定F.企業食材CD = G_振替F.企業食材CD "
	apstrSQL = apstrSQL & "  WHERE G_入荷予定F.企業CD = " & aglngKigyoCd & " "
	apstrSQL = apstrSQL & "  AND   G_入荷予定F.配送部門CD = " & aglngMotoTenpoCd & " "
	'科目選択指定時(0以外)は条件に付加
	if aglngKamokuCd <> "0" and aglngKamokuCd <> "" and ISNULL(aglngKamokuCd) = false then
		apstrSQL = apstrSQL & "AND G_入荷予定F.科目CD = " & aglngKamokuCd & " "
	end if
	apstrSQL = apstrSQL & "  AND G_入荷予定F.納品日 ='" & agstrFurikaebi & "' "
	apstrSQL = apstrSQL & "  AND G_入荷予定F.発注数量 > 0 "
	apstrSQL = apstrSQL & "  AND G_入荷予定F.企業食材CD = '" & aglngShokuzaiCd & "' "
	'地区・業態・店舗・部門選択指定時(0以外)は条件に付加
	if left(aglngSakiChikuCd,1) <> "N" and aglngSakiChikuCd <> "" and ISNULL(aglngSakiChikuCd) = false then
		apstrSQL = apstrSQL & "AND M_店舗.地区CD IN (" & aglngSakiChikuCd & ") "
	end if
	if left(aglngSakiGyotaiCd,1) <> "N" and aglngSakiGyotaiCd <> "" and ISNULL(aglngSakiGyotaiCd) = false then
		apstrSQL = apstrSQL & "AND M_店舗.業態CD IN (" & aglngSakiGyotaiCd & ") "
	end if
	if left(aglngSakiTenpoCd,1) <> "N" and aglngSakiTenpoCd <> "" and ISNULL(aglngSakiTenpoCd) = false then
		apstrSQL = apstrSQL & "AND G_入荷予定F.店舗CD IN (" & aglngSakiTenpoCd & ") "
	end if
	if left(aglngSakiBumonCd,1) <> "N" and aglngSakiBumonCd <> "" and ISNULL(aglngSakiBumonCd) = false then
		apstrSQL = apstrSQL & "AND G_入荷予定F.部門CD IN (" & aglngSakiBumonCd & ") "
	end if
	apstrSQL = apstrSQL & "  AND G_振替F.企業CD IS NULL "
	apstrSQL = apstrSQL & "  AND G_振替F.納品日 IS NULL "
	apstrSQL = apstrSQL & "  AND G_振替F.発注日 IS NULL "
	apstrSQL = apstrSQL & "  AND G_振替F.振替先店舗CD IS NULL "
	apstrSQL = apstrSQL & "  AND G_振替F.振替先部門CD IS NULL "
	apstrSQL = apstrSQL & "  AND G_振替F.振替元店舗CD IS NULL "
	apstrSQL = apstrSQL & "  AND G_振替F.企業食材CD IS NULL "
	apstrSQL = apstrSQL & "  AND G_振替F.管理番号 IS NULL ) AS G_入荷予定F "
	apstrSQL = apstrSQL & " ON  VM_企業店舗食材.企業CD = G_入荷予定F.企業CD "
	apstrSQL = apstrSQL & " AND VM_企業店舗食材.店舗CD = G_入荷予定F.店舗CD "
	apstrSQL = apstrSQL & " AND VM_企業店舗食材.企業食材CD = G_入荷予定F.企業食材CD "
	apstrSQL = apstrSQL & " AND ISNULL(M_部門.部門CD,0) = G_入荷予定F.部門CD "
	apstrSQL = apstrSQL & " AND VM_企業店舗食材.本部入数 > 0 "
	'科目選択指定時(0以外)は条件に付加
	if aglngKamokuCd = "0" then
		apstrSQL = apstrSQL & "AND G_入荷予定F.科目CD = M_企業食材.科目CD "
	end if

	apstrSQL = apstrSQL & "LEFT JOIN "
	apstrSQL = apstrSQL & " (SELECT "
	apstrSQL = apstrSQL & "   (CASE WHEN '" & strGetsudo & "'=年月 "
	apstrSQL = apstrSQL & "    THEN 当月末本部最終仕入単価 ELSE 翌月末本部最終仕入単価 END) AS 本部単価, "
	apstrSQL = apstrSQL & "   (CASE WHEN '" & strGetsudo & "'=年月 "
	apstrSQL = apstrSQL & "    THEN 当月末最終仕入単価 ELSE 翌月末最終仕入単価 END) AS 店舗単価, "
	apstrSQL = apstrSQL & "   企業CD,店舗CD,部門CD,企業食材CD "
	apstrSQL = apstrSQL & "  FROM G_在庫F "
	apstrSQL = apstrSQL & "  WHERE 企業CD=" & aglngKigyoCd & " "
	apstrSQL = apstrSQL & "  AND   店舗CD=" & aglngMotoTenpoCd & " "
	apstrSQL = apstrSQL & "  AND   部門CD=" & aglngMotoBumonCd & " "
	apstrSQL = apstrSQL & "  AND   企業食材CD = '" & aglngShokuzaiCd & "') AS WK "
	apstrSQL = apstrSQL & " ON  WK.企業CD = VM_企業店舗食材.企業CD "
	apstrSQL = apstrSQL & " AND WK.店舗CD = VM_企業店舗食材.店舗CD "
	apstrSQL = apstrSQL & " AND WK.企業食材CD = VM_企業店舗食材.企業食材CD "
	apstrSQL = apstrSQL & " AND WK.部門CD = ISNULL(M_部門.部門CD,0) "

	apstrSQL = apstrSQL & "LEFT JOIN M_単位 "
	apstrSQL = apstrSQL & " ON CASE WHEN M_店舗.店舗区分 <> 0 OR " & agintMotoTenpoKbn & " <> 0 "
	apstrSQL = apstrSQL & "    THEN VM_企業店舗食材.本部在庫単位 "
	apstrSQL = apstrSQL & "    ELSE CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & agstrFurikaebi & "' "
	apstrSQL = apstrSQL & "         THEN VM_企業店舗食材.単価単位 "
	apstrSQL = apstrSQL & "         ELSE VM_企業店舗食材.新単価単位 END "
	apstrSQL = apstrSQL & "    END = M_単位.単位CD "

	apstrSQL = apstrSQL & "WHERE VM_企業店舗食材.企業CD= " & aglngKigyoCd & " "
	apstrSQL = apstrSQL & "AND   NOT (VM_企業店舗食材.店舗CD= " & aglngMotoTenpoCd & " AND "
	apstrSQL = apstrSQL & "           ISNULL(M_部門.部門CD,0)= " & aglngMotoBumonCd & ") "

'	'地区・業態・店舗・部門選択指定時(0以外)は条件に付加
'	if left(aglngSakiChikuCd,1) <> "N" and aglngSakiChikuCd <> "" and ISNULL(aglngSakiChikuCd) = false then
'		apstrSQL = apstrSQL & "AND M_地区.地区CD IN (" & aglngSakiChikuCd & ") "
'	end if
'	if left(aglngSakiGyotaiCd,1) <> "N" and aglngSakiGyotaiCd <> "" and ISNULL(aglngSakiGyotaiCd) = false then
'		apstrSQL = apstrSQL & "AND M_業態.業態CD IN (" & aglngSakiGyotaiCd & ") "
'	end if
'	if left(aglngSakiTenpoCd,1) <> "N" and aglngSakiTenpoCd <> "" and ISNULL(aglngSakiTenpoCd) = false then
'		apstrSQL = apstrSQL & "AND G_振替F.振替先店舗CD IN (" & aglngSakiTenpoCd & ") "
'		apstrSQL = apstrSQL & "AND M_店舗.店舗CD IN (" & aglngSakiTenpoCd & ") "
'	end if
'	if left(aglngSakiBumonCd,1) <> "N" and aglngSakiBumonCd <> "" and ISNULL(aglngSakiBumonCd) = false then
'		apstrSQL = apstrSQL & "AND G_振替F.振替先部門CD IN (" & aglngSakiBumonCd & ") "
'		apstrSQL = apstrSQL & "AND ISNULL(M_部門.部門CD,0) IN (" & aglngSakiBumonCd & ") "
'	end if

'	apstrSQL = apstrSQL & "ORDER BY "
'	select case aglngSort
'	case 0		'地区
'		apstrSQL = apstrSQL & "M_地区.地区CD,G_振替F.振替先店舗CD "
'		apstrSQL = apstrSQL & "M_地区.地区CD,M_店舗.店舗CD "
'	case 1		'業態
'		apstrSQL = apstrSQL & "M_業態.業態CD,G_振替F.振替先店舗CD "
'		apstrSQL = apstrSQL & "M_業態.業態CD,M_店舗.店舗CD "
'	case 2		'店舗
'		apstrSQL = apstrSQL & "G_振替F.振替先店舗CD "
'		apstrSQL = apstrSQL & "M_店舗.店舗CD "
'	end select

    '実行
    objConn.EXECUTE apstrSQL
    'エラー
    if err<>0 then
		Call csOutputLogTxt(err.number, "afCreateWkData(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf310")
        call asErrorHTML(99)
        exit function
    end if

    afCreateWkData = true

end function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'*            : 2010/06/04 Rev 10.6.4 単価設定ｻﾌﾞｳｨﾝﾄﾞｳｸﾛｰｽﾞ処理追加 by宮本
'************************************************************************
Dim xBgColor
Dim xChiku
Dim xGyotai
Dim xButtonBack
Dim xButtonNext
Dim xIdx
Dim xOnload

	select case agstrHyojiResult
	case BUTTON_NONE
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	case BUTTON_NEXT
	'次へボタン
		xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(1);parent.fraTitle.asWindowChk();'>"
	case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(2);parent.fraTitle.asWindowChk();'>"
		xButtonNext="&nbsp;"
	case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(2);parent.fraTitle.asWindowChk();'>"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='NextPage(1);parent.fraTitle.asWindowChk();'>"
	end select

	xOnload=""
'HTML作成
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
	
<body OnLoad="CommandRedrawOK();ajSetKei();">
	
	<table width="850px" border="0" height="100%" align="center">
	<tr height="20px"><td>
		<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<div id="Layer_Top" style="position:absolute; width:100%; height:40px; z-index:2;top: 5px;">
		<!--見出し・明細部-->
		<table width="827px" BORDER="0" CELLSPACING="0" CELLPADDING="0" align="left">
		<tr height="20px"><td>
			<table WIDTH="100%" height="28px" ALIGN="left" BORDER="0" CELLSPACING="0" CELLPADDING="0" background="../../common/images/gg.gif">
			<tr height="100%" valign="bottom">
				<td NOWRAP align="left" width="150px"></td>
				<td width="100px" align="right"><%=xButtonBack%></td>
				<td NOWRAP align="center" width="300px">
					<table align="center" border="1" cellPadding="0" cellSpacing="0" width="300px">
					<tr><td NOWRAP bgcolor="<% = GG_table_TITLE %>" height="21px" align="center">
						<font color="white">件数：</font>
						<font color="white"><strong><% = aglngRecCnt %></strong></font>
						<font color="white">件（</font>
						<select name="selPage" style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);parent.fraTitle.asWindowChk();">
						<%for xIdx=1 to (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
							if xIdx = clng(aglngRecNum)/clng(agintHyojiKensu)+1 then
								%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
							else
								%><option value="<%=xIdx%>"><%=xIdx%></option><%
							end if
						next%></select>
						<font color="white"> / <% = (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu) %>ページ）
						</font></td></tr>
					</table></td>
				<td align="left"><%=xButtonNext%></td></tr>
		</table></td></tr>
		<tr height="20px"><td>
			<table ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="1" width="827px" bordercolor="<% = GG_table_BORDERCOLOR %>" bordercolordark="<% = GG_table_BORDERCOLORDARK %>" bordercolorlight="<% = GG_table_BORDERCOLORLIGHT %>">
			<tr bgcolor="<% = GG_table_TITLE %>" height="18px">
				<td width="30%" align="center" colspan=2><font color="white">振替先店舗名</font></td>
				<td width="30%" align="center" colspan=2><font color="white">振替先部門名</font></td>
				<td width="10%" align="center"><font color="white">振替数量</font></td>
				<td width="10%" align="center"><font color="white">単価</font></td>
				<td width="10%" align="center"><font color="white">単位</font></td>
				<td width="10%" align="center"><font color="white">金額</font></td></tr></table>
			</td></tr></table>
		</div>		
		<div id="Layer_Bottom" style="position:absolute; width:100%; height:86%; overflow: auto;z-index:1; top: 55px;">
		<table ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="1" width="827px" bordercolor="<% = GG_table_BORDERCOLOR %>" bordercolordark="<% = GG_table_BORDERCOLORDARK %>" bordercolorlight="<% = GG_table_BORDERCOLORLIGHT %>">
<%
		xChiku=0
		xGyotai=0
		for agintI=0 to ubound(agvalTblData,2)
'			if agintI mod 2 = 0 then
				xBgColor = GG_table_FIELD			'偶数行
'			else
'				xBgColor = PURCHASE_table_SYUKKA	'奇数行
'			end if
			
			select case aglngSort
			case 0		'地区
				if clng(xChiku)<>clng(agvalTblData(0,agintI)) then
%>
		<tr height="20px" bgcolor="<% = GG_TABLE_SUBFIELD%>">
			<td width="7%" align="left" colspan="8">
				<b>地区名：　<% = agvalTblData(0,agintI) %> &nbsp;&nbsp;<% = agvalTblData(1,agintI) %></b></td></tr>		<!--地区-->
<%	
				end if	
			case 1		'業態
				if clng(xGyotai)<>clng(agvalTblData(13,agintI)) then
%>
		<tr height="20px" bgcolor="<% = GG_TABLE_SUBFIELD%>">
			<td width="7%" align="left" colspan="8">
				<b>業態名：　<% = agvalTblData(13,agintI) %> &nbsp;&nbsp;<% = agvalTblData(14,agintI) %></b></td></tr>	<!--業態-->
<%	
				end if	
			case 2		'店舗
			end select
%>
		<tr height="23px" bgcolor="<% = xBgColor %>">
			<td width="5%" align="right"><% = agvalTblData(2,agintI) %></td>						<!--振替先店舗CD-->
			<td width="25%" align="left"><% = cfSetSpace(agvalTblData(3,agintI)) %></td>			<!--振替先店舗名称-->
			<td width="5%" align="right"><% = agvalTblData(4,agintI) %></td>						<!--振替先部門CD-->
			<td width="25%" align="left"><% = cfSetSpace(agvalTblData(5,agintI)) %></td>			<!--振替先部門名称-->
			<td width="10%" align="right">
				<input name="txtHacchuryo" style="text-align:right;WIDTH: 100%" maxlength="12"
				 value="<% = afSetNull(agvalTblData(6,agintI),"")	%>"
				 <%' = afSetNull(agvalTblData(6,agintI),"") %>
				 onblur="afSetKeisan(<%=agintI%>);"
				 onchange="if(this.value!=0){
				             if (frmMeisai.txtHacchuryo.length>1){
				               frmMeisai.hidSu_ChgFlg[<%=agintI%>].value=1;}
				             else{
				               frmMeisai.hidSu_ChgFlg.value=1;}}
				           else{
				             if (frmMeisai.txtHacchuryo.length>1){
				               frmMeisai.hidSu_ChgFlg[<%=agintI%>].value=0;}
				             else{
				               frmMeisai.hidSu_ChgFlg.value=0;}}
				 "></td><!--振替数量-->
				<input type="hidden" name="hidTankaSettei" value="<% = FormatNumber(agvalTblData(7,agintI),2,-1,0,-1) %>"></td>	<!--単価設定用-->
			<td width="10%" align="right">
			    <a href="JavaScript:if(frmMeisai.hidTankaSettei.length>1){
										parent.fraTitle.asOpenWin('<%=agstrFurikaebi%>','<%=agvalTblData(2,agintI)%>','<% = agvalTblData(4,agintI) %>',parent.fraShokuzai.frmShokuzai.hidShokuzaiCd.value,'','<%=agintI%>',frmMeisai.hidTankaSettei[<%=agintI%>].value);}
									else{
										parent.fraTitle.asOpenWin('<%=agstrFurikaebi%>','<%=agvalTblData(2,agintI)%>','<% = agvalTblData(4,agintI) %>',parent.fraShokuzai.frmShokuzai.hidShokuzaiCd.value,'','<%=agintI%>',frmMeisai.hidTankaSettei.value);}
										">
				<span id="spnTanka">
				<% = FormatNumber(agvalTblData(7,agintI),2,-1,0,-1) %>
				</span><br></td>
				</a>
				<input type="hidden" name="hidTanka" value="<% = agvalTblData(7,agintI) %>"></td>	<!--単価-->
			<td width="10%" align="right"><% = afSetNull(agvalTblData(8,agintI),1) %></td>			<!--単位-->
			<td width="10%" align="right">&nbsp;
				<font id="fntKingaku"><% =  FormatNumber(agvalTblData(9,agintI),0,-1,0,-1)%></font>
				<input type="hidden" name="hidKingaku" value="<% = agvalTblData(9,agintI)%>">		<!--金額-->
				<input type="hidden" name="hidSakiTenpoCd" value="<%= agvalTblData(2,agintI) %>">	<!--振替先店舗CD-->
				<input type="hidden" name="hidSakiBumonCd" value="<%= agvalTblData(4,agintI) %>">	<!--振替先部門CD-->
				<input type="hidden" name="hidFuriID" value="<%= agvalTblData(12,agintI) %>">		<!--振替ID-->
				<input type="hidden" name="hidNyukaID" value="<%= agvalTblData(15,agintI) %>">		<!--入荷ID-->
				<input type="hidden" name="hidKingaku_old" value="<% = agvalTblData(9,agintI)%>">	<!--旧金額-->
				<input type="hidden" name="hidSu_old" value="<% = agvalTblData(6,agintI)%>">		<!--旧振替数量-->
				<input type="hidden" name="hidSu_ChgFlg" value="0">									<!--振替数量入力有無ﾌﾗｸﾞ-->
			</td>	
		</tr>
		
<%
			xChiku=agvalTblData(0,agintI)
			xGyotai=agvalTblData(13,agintI)
		next
%>
	</table>
	</div>
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="hidRecNum" value="<%=aglngRecNum%>">
	<input type="hidden" name="hidPageHoukou">
	<input type="hidden" name="hidWkTime" value="<% = apWkTime %>">
	<input type="hidden" name="selKamoku" value="<%=Request("selKamoku")%>">	<!--科目CD-->
	<input type="hidden" name="selKensu" value="<%=Request("selKensu")%>">		<!--表示件数-->
	<input type="hidden" name="radSort" value="<%=Request("radSort")%>">		<!--表示順-->
	<input type="hidden" name="hidUserId" value="<% = agstrUserId %>">			<!--ﾕｰｻﾞｰID-->
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">		<!--企業CD-->

	<input type="hidden" name="selMotoTenpo" value="<% = aglngMotoTenpoCd %>">	<!--振替元店舗CD-->
	<input type="hidden" name="selMotoBumon" value="<% = aglngMotoBumonCd %>">	<!--振替元部門CD-->
	<input type="hidden" name="hidShiireCd" value="<% = aglngShiireCd %>">		<!--仕入先CD-->
	<input type="hidden" name="hidShokuzaiCd" value="<% = aglngShokuzaiCd %>">	<!--企業食材CD-->
	<input type="hidden" name="hidFurikaebi" value="<% = agstrFurikaebi %>">	<!--振替日-->
	<input type="hidden" name="hidSuKei" value="<% = agvalTblData(10,0)%>">		<!--数量計-->
	<input type="hidden" name="hidKinkei" value="<% = agvalTblData(11,0)%>">	<!--金額計-->

	<input type="hidden" name="selSakiChiku" value="<% = aglngSakiChikuCd %>">	<!--振替先地区CD-->
	<input type="hidden" name="selSakiGyotai" value="<% = aglngSakiGyotaiCd %>"><!--振替先業態CD-->
	<input type="hidden" name="selSakiTenpo" value="<% = aglngSakiTenpoCd %>">	<!--振替先店舗CD-->
	<input type="hidden" name="selSakiBumon" value="<% = aglngSakiBumonCd %>">	<!--振替先部門CD-->

    <input type="hidden" name="hidShimeFlg" value="<%=aglngShimeFlg%>">			<!--締フラグ-->
    <input type="hidden" name="hidReadOnly" value="<%=agblnReadOnly%>">			<!--読込専用フラグ-->

    <input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">		<!--ｾｯｼｮﾝID-->
    <input type="hidden" name="hidSysDate" value="<%= agstrSysDate %>">			<!--作成日付-->

	</form>
	</td></tr>
	</table></center>	
	
</body>
</html>
	
<script language="JavaScript">
<!--
//更新前チェック
function ChkKoushin()
{	
	var idx;
	if (frmMeisai.txtHacchuryo.length>1){
		for (idx=0; idx<frmMeisai.txtHacchuryo.length; idx++){
			<% csIsNumeric2 "frmMeisai.txtHacchuryo[idx]","7","3" %>
			//金額桁チェック
			if (frmMeisai.hidKingaku[idx].value > 99999999){
				alert("金額桁数が制限を超えています");
				frmMeisai.txtHacchuryo[idx].focus();
				return false;}
			if (frmMeisai.hidKingaku[idx].value < -99999999){
				alert("金額桁数が制限を超えています");
				frmMeisai.txtHacchuryo[idx].focus();
				return false;}
		}
	}else{
		<% csIsNumeric2 "frmMeisai.txtHacchuryo","7","3" %>
		if (frmMeisai.hidKingaku.value > 99999999){
			alert("金額桁数が制限を超えています");
			frmMeisai.txtHacchuryo.focus();
			return false;}
		if (frmMeisai.hidKingaku.value < -99999999){
			alert("金額桁数が制限を超えています");
			frmMeisai.txtHacchuryo.focus();
			return false;}
	}
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi_disable.gif";
	parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
	parent.fraCommand.imgKensaku.setAttribute("disabled", true);
	parent.fraCommand.imgKoushin.setAttribute("disabled", true);
	return true;
}

function ajSetKei(){
//	cfFormatNumber(frmMeisai.hidSuKei,15,3,1,false);
	parent.fraShokuzai.idSukei.innerText=cfChgNumToStr(frmMeisai.hidSuKei.value,1);
	parent.fraShokuzai.idKinkei.innerText=cfChgNumToStr(frmMeisai.hidKinkei.value,1);
}
//-->
</script>
<% call cfChgNumToStr %>	
<%
end sub
%>

<%
sub afGetWk()
'************************************************************************
'*  関数名　　: sub afGetWk()
'*  版数　　　: 001
'*  機能概要　: WG_食材振替一括入力よりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'*            : 2010/06/04 Rev 10.6.4 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
Dim xSql

	xSql = "SELECT 振替先地区CD,振替先地区名称,振替先店舗CD,振替先店舗名称, "
	xSql = xSql & "振替先部門CD,振替先部門名称,振替数量,振替単価,単位名称,振替金額,数計,金計,振替ID, "
	xSql = xSql & "振替先業態CD,振替先業態名称,入荷ID "
	xSql = xSql & "FROM WG_食材振替一括入力 "
	xSql = xSql & "LEFT JOIN ( "
	xSql = xSql & "  SELECT SUM(振替数量) 数計,SUM(振替金額) 金計,SESSIONID,作成日時 "
	xSql = xSql & "  FROM WG_食材振替一括入力 "
	xSql = xSql & "  WHERE SESSIONID='" & agstrSessionID & "' "
	xSql = xSql & "  AND   作成日時='" & agstrSysDate & "' "
	xSql = xSql & "  GROUP BY SESSIONID,作成日時) WK_合計 "
	xSql = xSql & "ON  WG_食材振替一括入力.SESSIONID=WK_合計.SESSIONID "
	xSql = xSql & "AND WG_食材振替一括入力.作成日時=WK_合計.作成日時 "
	xSql = xSql & "WHERE WG_食材振替一括入力.SESSIONID='" & agstrSessionID & "' "
	xSql = xSql & "AND   WG_食材振替一括入力.作成日時='" & agstrSysDate & "' "

	'地区・業態・店舗・部門選択指定時(0以外)は条件に付加
	if left(aglngSakiChikuCd,1) <> "N" and aglngSakiChikuCd <> "" and ISNULL(aglngSakiChikuCd) = false then
		xSql = xSql & "AND 振替先地区CD IN (" & aglngSakiChikuCd & ") "
	end if
	if left(aglngSakiGyotaiCd,1) <> "N" and aglngSakiGyotaiCd <> "" and ISNULL(aglngSakiGyotaiCd) = false then
		xSql = xSql & "AND 振替先業態CD IN (" & aglngSakiGyotaiCd & ") "
	end if
	if left(aglngSakiTenpoCd,1) <> "N" and aglngSakiTenpoCd <> "" and ISNULL(aglngSakiTenpoCd) = false then
		xSql = xSql & "AND 振替先店舗CD IN (" & aglngSakiTenpoCd & ") "
	end if
	if left(aglngSakiBumonCd,1) <> "N" and aglngSakiBumonCd <> "" and ISNULL(aglngSakiBumonCd) = false then
		xSql = xSql & "AND 振替先部門CD IN (" & aglngSakiBumonCd & ") "
	end if

	xSql = xSql & "ORDER BY "
	select case aglngSort
	case 0		'地区
		xSql = xSql & "振替先地区CD,振替先店舗CD "
	case 1		'業態
		xSql = xSql & "振替先業態CD,振替先店舗CD "
	case 2		'店舗
		xSql = xSql & "振替先店舗CD "
	end select


	agstrHyojiResult = cfMkSearchTbl(xSql,Request("hidPageHoukou"),agintHyojiKensu,aglngRecNum,aglngRecCnt,agvalTblData,false)
	select case agstrHyojiResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無し
		call asErrorHTML(1)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetWk(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ggf310")
		call asErrorHTML(99)
	case else
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

'		if agblnReadOnly = "1" then
'			Call asErrorHTML(20)
'			exit sub
'		end if

		call asEditHTML
	end select		
	
end sub
%>

<%
function afWkKoushin()
'************************************************************************
'*  関数名　　: function afWkKoushin() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルを更新
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'*            : 2010/06/04 Rev 10.6.4 単価設定機能追加対応:振替数量更新処理追加 by宮本
'************************************************************************
Dim xSql		'SQL
Dim xIdx
Dim xTenpo
Dim xBumon
Dim xFuriID
Dim xNyukaID
Dim xSu
Dim xKingaku
Dim xChgFlg
Dim xTanka

on error resume next

	afWkKoushin = false
	
	objConn.BeginTrans		'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	
	'振替先店舗CD
	xTenpo=split(Request("hidSakiTenpoCd"),",")
	'振替先部門CD
	xBumon=split(Request("hidSakiBumonCd"),",")
	'振替ID
	xFuriID=split(Request("hidFuriID"),",")
	'旧振替数量
	xSu=split(Request("hidSu_old"),",")
	'金額
	xKingaku=split(Request("hidKingaku"),",")
'	xChgFlg=split(Request("hidSu_ChgFlg"),",")
	'単価
	xTanka=split(Request("hidTanka"),",")
	'入荷ID
	xNyukaID=split(Request("hidNyukaID"),",")

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	for xIdx=0 to ubound(xTenpo) 		
		
		'旧振替数量がNULLの場合は0
		if Trim(xSu(xIdx))="" then
			xSu(xIdx)=0
		end if
		'金額がNULLの場合は0
		if Trim(xKingaku(xIdx))="" then
			xKingaku(xIdx)=0
		end if
		'単価がNULLの場合は0
		if Trim(xTanka(xIdx))="" then
			xTanka(xIdx)=0
		end if
		xSql = "UPDATE WG_食材振替一括入力 SET "
'		if xChgFlg(xIdx) = "1" then
			xSql = xSql & " 振替数量 = " & xSu(xIdx) & ", "
'		else
'			xSql = xSql & " 振替数量 = NULL "
'		end if
		xSql = xSql & " 振替単価 = " & xTanka(xIdx) & ", "
		xSql = xSql & " 振替金額 = " & xKingaku(xIdx) 
		xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
		xSql = xSql & "  AND  作成日時 = '" & agstrSysDate & "'"
		xSql = xSql & "  AND  振替先店舗CD = " & xTenpo(xIdx) 
		xSql = xSql & "  AND  振替先部門CD = " & xBumon(xIdx)
		xSql = xSql & "  AND  振替ID = " & xFuriID(xIdx)
		xSql = xSql & "  AND  入荷ID = " & xNyukaID(xIdx)
		objConn.execute xSql
		
		'ｴﾗｰﾁｪｯｸ
		if err <> 0 then
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			Call csOutputLogTxt(err.number, "afWkKoushin(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ggf310")
			call asErrorHTML(99)
			exit function
		end if
	next
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	objConn.CommitTrans	'ｺﾐｯﾄ
	afWkKoushin = true
	
End function
%>


<%
function afUpdate()
'************************************************************************
'*  関数名　　: function afUpdate()
'*  版数　　　: 001
'*  機能概要　: 更新
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2006/02/27 Ver 001 版数を001とする  toho大森
'*            : 2010/06/04 Rev 10.6.4 単価設定機能追加対応:振替Ｆに振替単価更新処理追加 by宮本
'************************************************************************
    Dim apobjCommand            'ｺﾏﾝﾄﾞ
    Dim apstrSQL                'SQL文
    Dim apstrErrDescription     'エラー情報

    afUpdate=false

    'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
    On Error Resume Next

'	'DB接続
'	call cfConnectDatabase

	Dim xIdx
    Dim apintDataCnt				'データ件数
    Dim apstrDataTbl()				'データ
    Dim apintTempDataCnt			'データ件数
    Dim apstrTempDataTbl()			'データ

	Dim strDefaultNengetsu			'既定年月
	Dim MnyMaeFurikaeSuu            '変更前振替数量
	Dim MnyMaeFurikaeKingaku        '変更前振替金額
    Dim MnyFurikaeSuu_Sa			'振替数量
    Dim MnyFurikaeKingaku_Sa		'振替金額

	Dim lngWork                     'ワーク
	Dim strNengetsu                 '年月
	Dim strSaishinTanaoroshibi      '最新棚卸日
	Dim strTaisyouTsuki_Saishin     '処理対象月最新棚卸日
	Dim strFurikaeGetsudo           '振替月度
	Dim intTsukiKbn                 '月区分 (0:当月,1:翌月)
	Dim strGetsudoHanni_From        '月度範囲(From)
	Dim strGetsudoHanni_To          '月度範囲(To)


	'トランザクション
	objConn.BeginTrans

	IF ISNULL(agstrShimeNengetsu) OR agstrShimeNengetsu = "" then
	    '在庫締年月が存在しない場合はシステム日付-1ヶ月度を使用する
		call csGetGetudo(DateAdd("m",-1,date()),agstrKessanbi,agintGetsudoFlg,strDefaultNengetsu)
	ELSE
	    '在庫締年月が存在する場合は在庫締年月+1ヶ月を使用する
		call csGetGetudo(DateAdd("m",1,agstrShimeNengetsu & "/01"),agstrKessanbi,agintGetsudoFlg,strDefaultNengetsu)
	end if

    '◆ワーク抽出
    apstrSQL = "SELECT WG_食材振替一括入力.企業食材CD,振替先店舗CD,振替先部門CD,振替数量,振替単価,振替金額,発注日,"
    apstrSQL = apstrSQL & "本部最終仕入単価,振替ID,管理番号,納品日, "
    apstrSQL = apstrSQL & "CASE WHEN WG_食材振替一括入力.科目CD<>0 "
    apstrSQL = apstrSQL & "     THEN WG_食材振替一括入力.科目CD "
    apstrSQL = apstrSQL & "     ELSE M_企業食材.科目CD END AS 科目CD, "
    apstrSQL = apstrSQL & "振替区分,0 AS 伝票発行区分,0 AS 発注数量,振替ﾊﾟﾀｰﾝ,ﾋﾟｯｷﾝｸﾞ日,入荷ID "
    apstrSQL = apstrSQL & "FROM WG_食材振替一括入力 "
	apstrSQL = apstrSQL & "LEFT JOIN ( "
	apstrSQL = apstrSQL & "  SELECT M_企業食材.企業CD,M_企業食材.企業食材CD,M_大分類.科目CD "
	apstrSQL = apstrSQL & "  FROM M_企業食材 "
	apstrSQL = apstrSQL & "    INNER JOIN M_大分類 "
	apstrSQL = apstrSQL & "    ON M_企業食材.企業CD = M_大分類.企業CD "
	apstrSQL = apstrSQL & "    AND M_企業食材.大分類CD = M_大分類.大分類CD "
	apstrSQL = apstrSQL & "  WHERE M_企業食材.企業CD = " & aglngKigyoCd & ") AS M_企業食材 "
	apstrSQL = apstrSQL & " ON  WG_食材振替一括入力.企業CD = M_企業食材.企業CD "
	apstrSQL = apstrSQL & " AND WG_食材振替一括入力.企業食材CD = M_企業食材.企業食材CD "
    apstrSQL = apstrSQL & "WHERE SESSIONID = '" & agstrSessionID & "' "
    apstrSQL = apstrSQL & "AND   作成日時 = '" & agstrSysDate & "' "
'    apstrSQL = apstrSQL & "AND   処理区分 <> 0 "

    select case cfMkArraySearchData(apstrSQL,apintDataCnt,apstrDataTbl,false)
    case SQL_DATA_NONE
    '更新対象データ無し
		objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
        call asErrorHTML(5)
        exit function
    case SQL_NG
    'エラー
		objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
		Call csOutputLogTxt(err.number, "afWkKoushin(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf310")
        call asErrorHTML(99)
        exit function
    end select

	'件数分繰り返す
	for xIdx=0 to ubound(apstrDataTbl,2)
'		if apstrDataTbl(1,xIdx) ="104" then
'			apstrDataTbl(1,xIdx) ="104"
'		end if

		'振替月度の設定
		call csGetGetudo(agstrFurikaebi,agstrKessanbi,agintGetsudoFlg,strFurikaeGetsudo)

		'振替IDが0の場合、新規データとなる
		if clng(apstrDataTbl(8,xIdx))=0 then
			lngWork = 0					'レコード件数
			MnyMaeFurikaeSuu = 0		'振替数量
			MnyMaeFurikaeKingaku = 0	'振替金額
		else
			'◆振替ファイル存在チェック
			apstrSQL = "SELECT COUNT(*),ISNULL(SUM(振替数量),0),ISNULL(SUM(振替金額),0) "
			apstrSQL = apstrSQL & "FROM G_振替F "
			apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCd & " "
			apstrSQL = apstrSQL & "AND 企業食材CD = '" & apstrDataTbl(0,xIdx) & "' "
			apstrSQL = apstrSQL & "AND 振替元店舗CD = " & aglngMotoTenpoCd & " "
			apstrSQL = apstrSQL & "AND 振替元部門CD = " & aglngMotoBumonCd & " "
			apstrSQL = apstrSQL & "AND 振替先店舗CD = " & apstrDataTbl(1,xIdx) & " "
			apstrSQL = apstrSQL & "AND 振替先部門CD = " & apstrDataTbl(2,xIdx) & " "
			apstrSQL = apstrSQL & "AND 振替日 = '" & agstrFurikaebi & "' "
			apstrSQL = apstrSQL & "AND 科目CD = " & apstrDataTbl(11,xIdx) & " "
			apstrSQL = apstrSQL & "AND ID = " & apstrDataTbl(8,xIdx)

			select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,false)
			case SQL_NG
			'エラー
				objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
				Call csOutputLogTxt(err.number, "afWkKoushin(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf310")
			    call asErrorHTML(99)
			    exit function
			end select

			lngWork = apstrTempDataTbl(0,0)					'レコード件数
			MnyMaeFurikaeSuu = apstrTempDataTbl(1,0)		'振替数量
			MnyMaeFurikaeKingaku = apstrTempDataTbl(2,0)	'振替金額
		end if

'		'◆重複チェック(GGF010から遷移)
'		IF (lngWork > 0) AND (agstrProcID = "GGF010") then
'			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
'		    call asErrorHTML(4)
'		    exit function
'		END if

		'◆振替ファイル更新
		IF lngWork = 0 then		'振替ファイル未存在
			apstrSQL = ""

			'振替数量が0以外の時
		    IF apstrDataTbl(3,xIdx) <> 0 AND isnull(apstrDataTbl(3,xIdx)) = false then
				apstrSQL = "INSERT INTO G_振替F(企業CD,振替元店舗CD,振替元部門CD,振替先店舗CD, "
				apstrSQL = apstrSQL & "振替先部門CD,振替日,納品日,振替区分,企業食材CD, "
				apstrSQL = apstrSQL & "確定日時,伝票発行区分,発注日,発注数量,振替数量, "
				apstrSQL = apstrSQL & "振替金額,振替単価,ﾕｰｻﾞID,更新日付, "
				apstrSQL = apstrSQL & "科目CD,管理番号,ﾋﾟｯｷﾝｸﾞ日 "
				apstrSQL = apstrSQL & ")VALUES( "
				apstrSQL = apstrSQL & aglngKigyoCd & "," & aglngMotoTenpoCd & ", "
				apstrSQL = apstrSQL & aglngMotoBumonCd & "," & apstrDataTbl(1,xIdx) & ", "
				apstrSQL = apstrSQL & apstrDataTbl(2,xIdx) & ",'" & agstrFurikaebi & "', "
				apstrSQL = apstrSQL & "'" & apstrDataTbl(10,xIdx) & "'," & apstrDataTbl(12,xIdx) & ", "
				apstrSQL = apstrSQL & "'" & apstrDataTbl(0,xIdx) & "','" & agstrSysDate & "', "
				apstrSQL = apstrSQL & apstrDataTbl(13,xIdx) & ",'" & apstrDataTbl(6,xIdx) & "', "
				apstrSQL = apstrSQL & apstrDataTbl(14,xIdx) & "," & apstrDataTbl(3,xIdx) & ", "
				apstrSQL = apstrSQL & apstrDataTbl(5,xIdx) & "," & apstrDataTbl(4,xIdx) & ", "
				apstrSQL = apstrSQL & "'" & Session("LogonID") & "','" & agstrSysDate & "', "
				apstrSQL = apstrSQL & apstrDataTbl(11,xIdx) & ","
				if isnull(apstrDataTbl(9,xIdx)) OR apstrDataTbl(9,xIdx)="" then
					apstrSQL = apstrSQL & "0"
				else
					apstrSQL = apstrSQL & apstrDataTbl(9,xIdx)
				end if
				apstrSQL = apstrSQL & ",'" & apstrDataTbl(16,xIdx) & "'"
				apstrSQL = apstrSQL & ") "
			END if
		ELSE					'振替ファイル存在
			apstrSQL = "UPDATE G_振替F "
		    apstrSQL = apstrSQL & "SET 振替数量 =" & apstrDataTbl(3,xIdx) & ", "
		    apstrSQL = apstrSQL & "振替金額 =" & apstrDataTbl(5,xIdx) & ", "
		    apstrSQL = apstrSQL & "振替単価 =" & apstrDataTbl(4,xIdx) & ", "
		    apstrSQL = apstrSQL & "ﾕｰｻﾞID ='" & Session("LogonID") & "', "
		    apstrSQL = apstrSQL & "更新日付 ='" & agstrSysDate & "' "
		    apstrSQL = apstrSQL & "WHERE 企業CD =" & aglngKigyoCd & " "
		    apstrSQL = apstrSQL & "AND 企業食材CD ='" & apstrDataTbl(0,xIdx) & "' "
		    apstrSQL = apstrSQL & "AND 振替元店舗CD =" & aglngMotoTenpoCd & " "
		    apstrSQL = apstrSQL & "AND 振替元部門CD =" & aglngMotoBumonCd & " "
		    apstrSQL = apstrSQL & "AND 振替先店舗CD =" & apstrDataTbl(1,xIdx) & " "
		    apstrSQL = apstrSQL & "AND 振替先部門CD =" & apstrDataTbl(2,xIdx) & " "
		    apstrSQL = apstrSQL & "AND 科目CD =" & apstrDataTbl(11,xIdx) & " "
		    apstrSQL = apstrSQL & "AND 振替日 ='" & agstrFurikaebi & "' "
		    apstrSQL = apstrSQL & "AND 納品日 ='" & apstrDataTbl(10,xIdx) & "' "
		    apstrSQL = apstrSQL & "AND 発注日 ='" & apstrDataTbl(6,xIdx) & "' "
			if isnull(apstrDataTbl(9,xIdx)) OR apstrDataTbl(9,xIdx)="" then
				apstrSQL = apstrSQL & "AND 管理番号 = 0 "
			else
				apstrSQL = apstrSQL & "AND 管理番号 = " & apstrDataTbl(9,xIdx) & " "
			end if
			apstrSQL = apstrSQL & "AND ID = " & apstrDataTbl(8,xIdx)
		END if

		'実行
		if apstrSQL <> "" then objConn.EXECUTE apstrSQL
		'エラー
		if err<>0 then
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			Call csOutputLogTxt(err.number, "afWkKoushin(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf310")
		    call asErrorHTML(99)
		    exit function
		end if

		'◆差分計算
		MnyFurikaeSuu_Sa = cdbl(apstrDataTbl(3,xIdx)) - cdbl(MnyMaeFurikaeSuu)
		MnyFurikaeKingaku_Sa = cdbl(apstrDataTbl(5,xIdx)) - cdbl(MnyMaeFurikaeKingaku)


	'振替先 *******************************************************************
		'最新棚卸日の取得
		apstrSQL = "SELECT MAX(年月日) FROM G_棚卸F "
		apstrSQL = apstrSQL & "WHERE 企業CD =" & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND 店舗CD =" & apstrDataTbl(1,xIdx) & " "
		apstrSQL = apstrSQL & "AND 部門CD =" & apstrDataTbl(2,xIdx) & " "
		apstrSQL = apstrSQL & "AND 企業食材CD ='" & apstrDataTbl(0,xIdx) & "' "

		strSaishinTanaoroshibi = ""		'一旦初期化
		select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,false)
		case SQL_DATA_NONE
		'検索データ無し
			strSaishinTanaoroshibi = "1900/01/01"	'既定値セット
		case SQL_NG
		'エラー
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			Call csOutputLogTxt(err.number, "afWkKoushin(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf310")
		    call asErrorHTML(99)
		    exit function
		end select

		'strSaishinTanaoroshibiが空白の場合、データが存在するので抽出値セット ← MAXなのでNULLがありえる
		IF ISNULL(strSaishinTanaoroshibi) or strSaishinTanaoroshibi = "" then
			if isnull(apstrTempDataTbl(0,0)) OR apstrTempDataTbl(0,0)="" then	'NULL対策
				strSaishinTanaoroshibi = "1900/01/01"	'既定値セット
			else
				strSaishinTanaoroshibi = apstrTempDataTbl(0,0)
			end if
		end if

		'◆処理対象月最新棚卸日の取得
		call csGetGetudoDate(strFurikaeGetsudo,agstrKessanbi,agintGetsudoFlg, _ 
								strGetsudoHanni_From,strGetsudoHanni_To)

		apstrSQL = "SELECT MAX(年月日) FROM G_棚卸F "
		apstrSQL = apstrSQL & "WHERE 企業CD =" & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND 店舗CD =" & apstrDataTbl(1,xIdx) & " "
		apstrSQL = apstrSQL & "AND 部門CD =" & apstrDataTbl(2,xIdx) & " "
		apstrSQL = apstrSQL & "AND 企業食材CD ='" & apstrDataTbl(0,xIdx) & "' "
		apstrSQL = apstrSQL & "AND 年月日 BETWEEN '" & strGetsudoHanni_From & "' "
		apstrSQL = apstrSQL & "           AND '" & strGetsudoHanni_To & "' "

		strTaisyouTsuki_Saishin = ""	'一旦初期化
		select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,false)
		case SQL_DATA_NONE
		'検索データ無し
			strTaisyouTsuki_Saishin =  "1900/01/01"	'既定値セット
		case SQL_NG
		'エラー
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			Call csOutputLogTxt(err.number, "afWkKoushin(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf310")
		    call asErrorHTML(99)
		    exit function
		end select

		'strTaisyouTsuki_Saishinが空白の場合、データが存在するので抽出値セット ← MAXなのでNULLがありえる
		IF ISNULL(strTaisyouTsuki_Saishin) or strTaisyouTsuki_Saishin = "" then
			if isnull(apstrTempDataTbl(0,0)) OR apstrTempDataTbl(0,0)="" then	'NULL対策
				strTaisyouTsuki_Saishin =  "1900/01/01"	'既定値セット
			else
				strTaisyouTsuki_Saishin = apstrTempDataTbl(0,0)
			end if
		end if

		'◆在庫ファイル存在チェック
		apstrSQL = "SELECT 企業CD,年月 FROM G_在庫F "
		apstrSQL = apstrSQL & "WHERE 企業CD =" & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND 店舗CD =" & apstrDataTbl(1,xIdx) & " "
		apstrSQL = apstrSQL & "AND 部門CD =" & apstrDataTbl(2,xIdx) & " "
		apstrSQL = apstrSQL & "AND 企業食材CD ='" & apstrDataTbl(0,xIdx) & "' "

		lngWork = "Z"
		strNengetsu = "Z"
		select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,false)
		case SQL_DATA_NONE
		'検索データ無し
			'初期化
			lngWork = ""
			strNengetsu = ""
		case SQL_NG
		'エラー
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			Call csOutputLogTxt(err.number, "afWkKoushin(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf310")
		    call asErrorHTML(99)
		    exit function
		end select

		'lngWorkがダミー値の場合、データが存在するので抽出値セット
		IF lngWork = "Z" then
			lngWork = apstrTempDataTbl(0,0)
			strNengetsu = apstrTempDataTbl(1,0)	
		end if

		'◆月区分の設定
		IF ISNULL(strNengetsu) or strNengetsu = "" then
		    strNengetsu = strDefaultNengetsu
		end if

		'更新可能年月か
		IF (strFurikaeGetsudo <> strNengetsu) AND _ 
		     (strFurikaeGetsudo <> left(DATEADD("m",1,strNengetsu & "/01"),7)) then
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
		    vcrErrDescription = strNengetsu
            agstrErrMsg = Left(vcrErrDescription,4) & "年"
            agstrErrMsg = agstrErrMsg & Right(vcrErrDescription.value,2) & "月度"
            call asErrorHTML(3)
		    exit function
		END if

		IF strFurikaeGetsudo <= strNengetsu then
		    intTsukiKbn = 0   '当月
		ELSE
		    intTsukiKbn = 1   '翌月
		end if

		'◆在庫ファイル更新
		IF ISNULL(lngWork) or lngWork = "" then		'在庫未存在
			apstrSQL = ""
			'振替数量が0以外の時
		    IF apstrDataTbl(3,xIdx) <> 0 AND isnull(apstrDataTbl(3,xIdx)) = false then
				apstrSQL = "INSERT INTO G_在庫F(企業CD,店舗CD,部門CD,企業食材CD,年月, "
				apstrSQL = apstrSQL & "現在庫数,現在庫金額,現移動平均単価,当月本部移動入庫数, "
				apstrSQL = apstrSQL & "当月本部移動入庫金額,当月移動入庫数,当月移動入庫金額, "
				apstrSQL = apstrSQL & "当月移動出庫数,当月移動出庫金額,当月末最終仕入単価, "
				apstrSQL = apstrSQL & "当月末本部最終仕入単価,翌月本部移動入庫数, "
				apstrSQL = apstrSQL & "翌月本部移動入庫金額,翌月移動入庫数,翌月移動入庫金額, "
				apstrSQL = apstrSQL & "翌月移動出庫数,翌月移動出庫金額,翌月末最終仕入単価, "
				apstrSQL = apstrSQL & "翌月末本部最終仕入単価,ﾕｰｻﾞID,更新日付 "
				apstrSQL = apstrSQL & ")VALUES( "
				apstrSQL = apstrSQL & aglngKigyoCd & "," & apstrDataTbl(1,xIdx) & ","
				apstrSQL = apstrSQL & apstrDataTbl(2,xIdx) & ",'" & apstrDataTbl(0,xIdx) & "',"
				apstrSQL = apstrSQL & "'" & strNengetsu & "'," & apstrDataTbl(3,xIdx) & ","
				apstrSQL = apstrSQL & apstrDataTbl(5,xIdx) & "," & apstrDataTbl(4,xIdx) & ","
				apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn & "= 0 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn & "= 0 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn & "= 0 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn & "= 0 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "
				apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(3,xIdx) & ") "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "
				apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(5,xIdx) & ") "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & apstrDataTbl(4,xIdx) & "," & apstrDataTbl(7,xIdx) & ","
				apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn& "= 1 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn& "= 1 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn& "= 1 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn& "= 1 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn& "= 1 "
				apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(3,xIdx) & ") "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn& "= 1 "
				apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(5,xIdx) & ") "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & apstrDataTbl(4,xIdx) & "," & apstrDataTbl(7,xIdx) & ","
				apstrSQL = apstrSQL & "'" & Session("LogonID") & "','" & agstrSysDate & "')"
		    END if
		ELSE			'在庫存在
			if cdbl(MnyFurikaeSuu_Sa) <> 0 then
			apstrSQL = "UPDATE G_在庫F "
			apstrSQL = apstrSQL & "SET 現在庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN '" & agstrFurikaebi & "'>'" & strSaishinTanaoroshibi & "' "
			apstrSQL = apstrSQL & "       THEN 現在庫数 + " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 現在庫数 END, "
			apstrSQL = apstrSQL & "現在庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN '" & agstrFurikaebi & "'>'" & strSaishinTanaoroshibi & "' "
			apstrSQL = apstrSQL & "       THEN 現在庫金額 + " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 現在庫金額 END, "
			apstrSQL = apstrSQL & "当月本部移動入庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月本部移動入庫数 + " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 当月本部移動入庫数 END, "
			apstrSQL = apstrSQL & "当月本部移動入庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月本部移動入庫金額 + " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 当月本部移動入庫金額 END, "
			apstrSQL = apstrSQL & "当月移動入庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月移動入庫数 + " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 当月移動入庫数 END, "
			apstrSQL = apstrSQL & "当月移動入庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月移動入庫金額 + " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 当月移動入庫金額 END, "
			apstrSQL = apstrSQL & "当月移動出庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月移動出庫数 - (" & MnyFurikaeSuu_Sa & ") "
			apstrSQL = apstrSQL & "       ELSE 当月移動出庫数 END, "
			apstrSQL = apstrSQL & "当月移動出庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月移動出庫金額 - (" & MnyFurikaeKingaku_Sa & ") "
			apstrSQL = apstrSQL & "       ELSE 当月移動出庫金額 END, "
			apstrSQL = apstrSQL & "当月棚卸出庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "' AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月棚卸出庫数 + " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 当月棚卸出庫数 END, "
			apstrSQL = apstrSQL & "当月棚卸出庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "' AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月棚卸出庫金額 + " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 当月棚卸出庫金額 END, "
			apstrSQL = apstrSQL & "翌月本部移動入庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn & "= 1 "
			apstrSQL = apstrSQL & "       THEN 翌月本部移動入庫数 + " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 翌月本部移動入庫数 END, "
			apstrSQL = apstrSQL & "翌月本部移動入庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn & "= 1 "
			apstrSQL = apstrSQL & "       THEN 翌月本部移動入庫金額 + " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 翌月本部移動入庫金額 END, "
			apstrSQL = apstrSQL & "翌月移動入庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn & "= 1 "
			apstrSQL = apstrSQL & "       THEN 翌月移動入庫数 + " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 翌月移動入庫数 END, "
			apstrSQL = apstrSQL & "翌月移動入庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn & "= 1 "
			apstrSQL = apstrSQL & "       THEN 翌月移動入庫金額 + " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 翌月移動入庫金額 END, "
			apstrSQL = apstrSQL & "翌月移動出庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 1 "
			apstrSQL = apstrSQL & "       THEN 翌月移動出庫数 - (" & MnyFurikaeSuu_Sa & ") "
			apstrSQL = apstrSQL & "       ELSE 翌月移動出庫数 END, "
			apstrSQL = apstrSQL & "翌月移動出庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 1 "
			apstrSQL = apstrSQL & "       THEN 翌月移動出庫金額 - (" & MnyFurikaeKingaku_Sa & ") "
			apstrSQL = apstrSQL & "       ELSE 翌月移動出庫金額 END, "
			apstrSQL = apstrSQL & "翌月棚卸出庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN (" & intTsukiKbn & "= 0 AND '" & strTaisyouTsuki_Saishin & "'<'" & agstrFurikaebi & "' "
			apstrSQL = apstrSQL & "            AND '" & agstrFurikaebi & "'<='" & strSaishinTanaoroshibi & "') "
			apstrSQL = apstrSQL & "         OR (" & intTsukiKbn & "= 1 AND '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "') "
			apstrSQL = apstrSQL & "       THEN 翌月棚卸出庫数 + " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 翌月棚卸出庫数 END, "
			apstrSQL = apstrSQL & "翌月棚卸出庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN (" & intTsukiKbn & "= 0 AND '" & strTaisyouTsuki_Saishin & "'<'" & agstrFurikaebi & "' "
			apstrSQL = apstrSQL & "            AND '" & agstrFurikaebi & "'<='" & strSaishinTanaoroshibi & "') "
			apstrSQL = apstrSQL & "         OR (" & intTsukiKbn & "= 1 AND '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "') "
			apstrSQL = apstrSQL & "       THEN 翌月棚卸出庫金額 + " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 翌月棚卸出庫金額 END, "
			apstrSQL = apstrSQL & "ﾕｰｻﾞID = '" & Session("LogonID") & "', "
			apstrSQL = apstrSQL & "更新日付 = '" & agstrSysDate & "' "
			apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCd & " "
			apstrSQL = apstrSQL & "AND 店舗CD = " & apstrDataTbl(1,xIdx) & " "
			apstrSQL = apstrSQL & "AND 部門CD = " & apstrDataTbl(2,xIdx) & " "
			apstrSQL = apstrSQL & "AND 企業食材CD = '" & apstrDataTbl(0,xIdx) & "' "
		END if
		END if

		'実行
		if apstrSQL <> "" then objConn.EXECUTE apstrSQL
		'エラー
		if err<>0 then
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			Call csOutputLogTxt(err.number, "afWkKoushin(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf310")
		    call asErrorHTML(99)
		    exit function
		end if


	'振替元 *******************************************************************
		'最新棚卸日の取得
		apstrSQL = "SELECT MAX(年月日) FROM G_棚卸F "
		apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND 店舗CD = " & aglngMotoTenpoCd & " "
		apstrSQL = apstrSQL & "AND 部門CD = " & aglngMotoBumonCd & " "
		apstrSQL = apstrSQL & "AND 企業食材CD = '" & apstrDataTbl(0,xIdx) & "' "

		strSaishinTanaoroshibi = ""
		select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,false)
		case SQL_DATA_NONE
		'検索データ無し
			strSaishinTanaoroshibi = "1900/01/01"	'既定値セット
		case SQL_NG
		'エラー
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			Call csOutputLogTxt(err.number, "afWkKoushin(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf310")
		    call asErrorHTML(99)
		    exit function
		end select

		'strSaishinTanaoroshibiが空白の場合、データが存在するので抽出値セット ← MAXなのでNULLがありえる
		IF ISNULL(strSaishinTanaoroshibi) or strSaishinTanaoroshibi = "" then
			if isnull(apstrTempDataTbl(0,0)) OR apstrTempDataTbl(0,0)="" then	'NULL対策
				strSaishinTanaoroshibi = "1900/01/01"	'既定値セット
			else
				strSaishinTanaoroshibi = apstrTempDataTbl(0,0)
			end if
		end if

		'◆処理対象月最新棚卸日の取得
		call csGetGetudoDate(strFurikaeGetsudo,agstrKessanbi,agintGetsudoFlg, _ 
								strGetsudoHanni_From,strGetsudoHanni_To)

		apstrSQL = "SELECT MAX(年月日) FROM G_棚卸F "
		apstrSQL = apstrSQL & "WHERE 企業CD =" & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND 店舗CD =" & aglngMotoTenpoCd & " "
		apstrSQL = apstrSQL & "AND 部門CD =" & aglngMotoBumonCd & " "
		apstrSQL = apstrSQL & "AND 企業食材CD ='" & apstrDataTbl(0,xIdx) & "' "
		apstrSQL = apstrSQL & "AND 年月日 BETWEEN '" & strGetsudoHanni_From & "' "
		apstrSQL = apstrSQL & "           AND '" & strGetsudoHanni_To & "' "

		strTaisyouTsuki_Saishin = ""	'一旦初期化
		select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,false)
		case SQL_DATA_NONE
		'検索データ無し
			strTaisyouTsuki_Saishin =  "1900/01/01"	'既定値セット
		case SQL_NG
		'エラー
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			Call csOutputLogTxt(err.number, "afWkKoushin(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf310")
		    call asErrorHTML(99)
		    exit function
		end select

		'strTaisyouTsuki_Saishinが空白の場合、データが存在するので抽出値セット ← MAXなのでNULLがありえる
		IF ISNULL(strTaisyouTsuki_Saishin) or strTaisyouTsuki_Saishin = "" then
			if isnull(apstrTempDataTbl(0,0)) OR apstrTempDataTbl(0,0)="" then	'NULL対策
				strTaisyouTsuki_Saishin =  "1900/01/01"	'既定値セット
			else
				strTaisyouTsuki_Saishin = apstrTempDataTbl(0,0)	
			end if
		end if

		'◆在庫ファイル存在チェック
		apstrSQL = "SELECT 企業CD,年月 FROM G_在庫F "
		apstrSQL = apstrSQL & "WHERE 企業CD =" & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND 店舗CD =" & aglngMotoTenpoCd & " "
		apstrSQL = apstrSQL & "AND 部門CD =" & aglngMotoBumonCd & " "
		apstrSQL = apstrSQL & "AND 企業食材CD ='" & apstrDataTbl(0,xIdx) & "' "

		lngWork = "Z"
		strNengetsu = "Z"
		select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,false)
		case SQL_DATA_NONE
		'検索データ無し
			'初期化
			lngWork = ""
			strNengetsu = ""
		case SQL_NG
		'エラー
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			Call csOutputLogTxt(err.number, "afWkKoushin(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf310")
		    call asErrorHTML(99)
		    exit function
		end select

		'lngWorkがダミー値の場合、データが存在するので抽出値セット
		IF lngWork = "Z" then
			lngWork = apstrTempDataTbl(0,0)
			strNengetsu = apstrTempDataTbl(1,0)	
		end if

 		'◆月区分の設定
		IF ISNULL(strNengetsu) or strNengetsu = "" then
		    strNengetsu = strDefaultNengetsu
		end if

		'更新可能年月か
		IF (strFurikaeGetsudo <> strNengetsu) AND _ 
		     (strFurikaeGetsudo <> left(DATEADD("m",1,strNengetsu & "/01"),7)) then
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
		    vcrErrDescription = strNengetsu
            agstrErrMsg = Left(vcrErrDescription,4) & "年"
            agstrErrMsg = agstrErrMsg & Right(vcrErrDescription.value,2) & "月度"
            call asErrorHTML(6)
		    exit function
		END if

		IF strFurikaeGetsudo <= strNengetsu then
		    intTsukiKbn = 0   '当月
		ELSE
		    intTsukiKbn = 1   '翌月
		end if

		'◆在庫ファイル更新
		IF ISNULL(lngWork) or lngWork = "" then		'在庫未存在
			apstrSQL = ""
			'振替数量が0以外の時
		    IF apstrDataTbl(3,xIdx) <> 0 AND isnull(apstrDataTbl(3,xIdx)) = false then
				apstrSQL = "INSERT INTO G_在庫F(企業CD,店舗CD,部門CD,企業食材CD,年月, "
				apstrSQL = apstrSQL & "現在庫数,現在庫金額,現移動平均単価,当月本部移動入庫数, "
				apstrSQL = apstrSQL & "当月本部移動入庫金額,当月移動出庫数,当月移動出庫金額, "
				apstrSQL = apstrSQL & "当月末最終仕入単価,当月末本部最終仕入単価, "
				apstrSQL = apstrSQL & "翌月本部移動入庫数,翌月本部移動入庫金額, "
				apstrSQL = apstrSQL & "翌月移動出庫数,翌月移動出庫金額,翌月末最終仕入単価, "
				apstrSQL = apstrSQL & "翌月末本部最終仕入単価,ﾕｰｻﾞID,更新日付 "
				apstrSQL = apstrSQL & ")VALUES( "
				apstrSQL = apstrSQL & aglngKigyoCd & "," & aglngMotoTenpoCd & ","
				apstrSQL = apstrSQL & aglngMotoBumonCd & ",'" & apstrDataTbl(0,xIdx) & "',"
				apstrSQL = apstrSQL & "'" & strNengetsu & "',-(" & apstrDataTbl(3,xIdx) & "),"
				apstrSQL = apstrSQL & "-(" & apstrDataTbl(5,xIdx) & ")," & apstrDataTbl(4,xIdx) & ","
				apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "
				apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(3,xIdx) & ") "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "
				apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(5,xIdx) & ") "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 0 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 0 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & apstrDataTbl(4,xIdx) & "," & apstrDataTbl(7,xIdx) & ","
				apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 1 "
				apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(3,xIdx) & ") "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 1 "
				apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(5,xIdx) & ") "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 1 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 1 "
				apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				apstrSQL = apstrSQL & "     ELSE 0 END, "
				apstrSQL = apstrSQL & apstrDataTbl(4,xIdx) & "," & apstrDataTbl(7,xIdx) & ","
				apstrSQL = apstrSQL & "'" & Session("LogonID") & "','" & agstrSysDate & "')"
		    END if
		ELSE			'在庫存在
			if cdbl(MnyFurikaeSuu_Sa) <> 0 then
			apstrSQL = "UPDATE G_在庫F "
			apstrSQL = apstrSQL & "SET 現在庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN '" & agstrFurikaebi & "'>'" & strSaishinTanaoroshibi & "' "
			apstrSQL = apstrSQL & "       THEN 現在庫数 - (" & MnyFurikaeSuu_Sa & ") "
			apstrSQL = apstrSQL & "       ELSE 現在庫数 END, "
			apstrSQL = apstrSQL & "現在庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN '" & agstrFurikaebi & "'>'" & strSaishinTanaoroshibi & "' "
			apstrSQL = apstrSQL & "       THEN 現在庫金額 - (" & MnyFurikaeKingaku_Sa & ") "
			apstrSQL = apstrSQL & "       ELSE 現在庫金額 END, "
			apstrSQL = apstrSQL & "当月本部移動入庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月本部移動入庫数 - (" & MnyFurikaeSuu_Sa & ") "
			apstrSQL = apstrSQL & "       ELSE 当月本部移動入庫数 END, "
			apstrSQL = apstrSQL & "当月本部移動入庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月本部移動入庫金額 - (" & MnyFurikaeKingaku_Sa & ") "
			apstrSQL = apstrSQL & "       ELSE 当月本部移動入庫金額 END, "
			apstrSQL = apstrSQL & "当月移動出庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月移動出庫数 + " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 当月移動出庫数 END, "
			apstrSQL = apstrSQL & "当月移動出庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月移動出庫金額 + " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 当月移動出庫金額 END, "
			apstrSQL = apstrSQL & "当月棚卸出庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "' AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月棚卸出庫数 - (" & MnyFurikaeSuu_Sa & ") "
			apstrSQL = apstrSQL & "       ELSE 当月棚卸出庫数 END, "
			apstrSQL = apstrSQL & "当月棚卸出庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "' AND " & intTsukiKbn & "= 0 "
			apstrSQL = apstrSQL & "       THEN 当月棚卸出庫金額 - (" & MnyFurikaeKingaku_Sa & ") "
			apstrSQL = apstrSQL & "       ELSE 当月棚卸出庫金額 END, "
			apstrSQL = apstrSQL & "翌月本部移動入庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 1 "
			apstrSQL = apstrSQL & "       THEN 翌月本部移動入庫数 - (" & MnyFurikaeSuu_Sa & ") "
			apstrSQL = apstrSQL & "       ELSE 翌月本部移動入庫数 END, "
			apstrSQL = apstrSQL & "翌月本部移動入庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 1 "
			apstrSQL = apstrSQL & "       THEN 翌月本部移動入庫金額 - (" & MnyFurikaeKingaku_Sa & ") "
			apstrSQL = apstrSQL & "       ELSE 翌月本部移動入庫金額 END, "
			apstrSQL = apstrSQL & "翌月移動出庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 1 "
			apstrSQL = apstrSQL & "       THEN 翌月移動出庫数 + " & MnyFurikaeSuu_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 翌月移動出庫数 END, "
			apstrSQL = apstrSQL & "翌月移動出庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 1 "
			apstrSQL = apstrSQL & "       THEN 翌月移動出庫金額 + " & MnyFurikaeKingaku_Sa & " "
			apstrSQL = apstrSQL & "       ELSE 翌月移動出庫金額 END, "
			apstrSQL = apstrSQL & "翌月棚卸出庫数 = "
			apstrSQL = apstrSQL & "  CASE WHEN (" & intTsukiKbn & "= 0 AND '" & strTaisyouTsuki_Saishin & "'<'" & agstrFurikaebi & "' "
			apstrSQL = apstrSQL & "            AND '" & agstrFurikaebi & "'<='" & strSaishinTanaoroshibi & "') "
			apstrSQL = apstrSQL & "         OR (" & intTsukiKbn & "= 1 AND '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "') "
			apstrSQL = apstrSQL & "       THEN 翌月棚卸出庫数 - (" & MnyFurikaeSuu_Sa & ") "
			apstrSQL = apstrSQL & "       ELSE 翌月棚卸出庫数 END, "
			apstrSQL = apstrSQL & "翌月棚卸出庫金額 = "
			apstrSQL = apstrSQL & "  CASE WHEN (" & intTsukiKbn & "= 0 AND '" & strTaisyouTsuki_Saishin & "'<'" & agstrFurikaebi & "' "
			apstrSQL = apstrSQL & "            AND '" & agstrFurikaebi & "'<='" & strSaishinTanaoroshibi & "') "
			apstrSQL = apstrSQL & "         OR (" & intTsukiKbn & "= 1 AND '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "') "
			apstrSQL = apstrSQL & "       THEN 翌月棚卸出庫金額 - (" & MnyFurikaeKingaku_Sa & ") "
			apstrSQL = apstrSQL & "       ELSE 翌月棚卸出庫金額 END, "
			apstrSQL = apstrSQL & "ﾕｰｻﾞID = '" & Session("LogonID") & "', "
			apstrSQL = apstrSQL & "更新日付 = '" & agstrSysDate & "' "
			apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCd & " "
			apstrSQL = apstrSQL & "AND 店舗CD = " & aglngMotoTenpoCd & " "
			apstrSQL = apstrSQL & "AND 部門CD = " & aglngMotoBumonCd & " "
			apstrSQL = apstrSQL & "AND 企業食材CD = '" & apstrDataTbl(0,xIdx) & "' "
		END if
		END if

		'実行
		if apstrSQL <> "" then objConn.EXECUTE apstrSQL
		'エラー
		if err<>0 then
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			Call csOutputLogTxt(err.number, "afWkKoushin(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf310")
		    call asErrorHTML(99)
		    exit function
		end if
        
		'◆入荷予定ファイル更新
		apstrSQL = "UPDATE G_入荷予定F "
		apstrSQL = apstrSQL & "SET 振替ID = G_振替F.ID, "
		apstrSQL = apstrSQL & "振替確定ﾌﾗｸﾞ = 1, "
		apstrSQL = apstrSQL & "振替確定日時 = G_振替F.確定日時, "
		apstrSQL = apstrSQL & "出荷数量 =" & apstrDataTbl(3,xIdx) & ", "
		apstrSQL = apstrSQL & "出荷金額 =" & apstrDataTbl(5,xIdx) & ", "
		apstrSQL = apstrSQL & "ﾕｰｻﾞID = '" & Session("LogonID") & "', "
		apstrSQL = apstrSQL & "更新日付 = '" & agstrSysDate & "' "

		apstrSQL = apstrSQL & "FROM G_入荷予定F INNER JOIN G_振替F "
		apstrSQL = apstrSQL & "ON G_入荷予定F.企業CD = G_振替F.企業CD "
		apstrSQL = apstrSQL & "AND G_入荷予定F.店舗CD = G_振替F.振替先店舗CD "
		apstrSQL = apstrSQL & "AND G_入荷予定F.部門CD = G_振替F.振替先部門CD "
		apstrSQL = apstrSQL & "AND G_入荷予定F.科目CD = G_振替F.科目CD "
		apstrSQL = apstrSQL & "AND G_入荷予定F.納品日 = G_振替F.納品日 "
		apstrSQL = apstrSQL & "AND G_入荷予定F.企業食材CD = G_振替F.企業食材CD "
		apstrSQL = apstrSQL & "WHERE G_入荷予定F.企業CD = " & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND G_入荷予定F.店舗CD = " & apstrDataTbl(1,xIdx) & " "
		apstrSQL = apstrSQL & "AND G_入荷予定F.部門CD = " & apstrDataTbl(2,xIdx) & " "
		apstrSQL = apstrSQL & "AND G_入荷予定F.科目CD = " & apstrDataTbl(11,xIdx) & " "
		apstrSQL = apstrSQL & "AND G_入荷予定F.納品日 = '" & apstrDataTbl(10,xIdx) & "' "
		apstrSQL = apstrSQL & "AND G_入荷予定F.発注日 = '" & apstrDataTbl(6,xIdx) & "' "
		apstrSQL = apstrSQL & "AND G_入荷予定F.企業食材CD = '" & apstrDataTbl(0,xIdx) & "' "
		apstrSQL = apstrSQL & "AND G_入荷予定F.ID = '" & apstrDataTbl(17,xIdx) & "' "

		'実行
		objConn.EXECUTE apstrSQL
		'エラー
		if err<>0 then
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			Call csOutputLogTxt(err.number, "afWkKoushin(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf310")
		    call asErrorHTML(99)
		    exit function
		end if
	next

	objConn.CommitTrans		'コミット

    afUpdate = true

	exit function

'エラー時処理
Error_RollBack:

	objConn.RollbackTrans	'ロールバック
	call asErrorHTML(99)

end function
%>


<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'************************************************************************
Dim xMsg  'エラーメッセージ
Dim xOnload
Dim xIdx

	if cint(pErr)<>99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apWkTime)
		end if
	end if
	
	'エラー分別
	select case cint(pErr)
	case 1
		xMsg = "検索データはありませんでした"
	case 2
		xMsg = "更新が終了しました"
'		xOnload="alert('更新されました');"
	case 3
		xMsg = "企業マスタに必要なデータが存在しませんでした"
	case 4
		xMsg = "店舗マスタに必要なデータが存在しませんでした"
	case 5
		xMsg = "更新対象データはありませんでした"
    case 6
        xMsg = agstrErrMsg & "の在庫締処理が行われていません"
	case 7
		xMsg = "食材マスタに必要なデータが存在しませんでした"
	case 20
		xMsg = agstrTaisyoubiFrom & " から " & agstrTaisyoubiTo & " の範囲で振替日を指定してください。"
	case 99
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
	'HTML作成
%>
<body onload="CommandRedrawNone();<%=xOnload%>">

	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
			<font color="red"><strong><% = xMsg %><strong></font></td></tr>
	</table>
	
</body>
</html>
	
<%
end sub
%>

<%
Function afSetNull(ByVal aplngNum, ByVal apintFlg)
'************************************************************************
'*  関数名　　: function afSetNull()
'*  版数　　　: 001
'*  機能概要　: 0の場合にNULLに変換。
'*  引数　　　: ByVal aplngNum 比較文字列
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'************************************************************************
	
	if (cstr(aplngNum) = "0") then
		if (cstr(apintFlg) = "") then
			afSetNull = ""
		else
			afSetNull = "　"
		end if
	else
		afSetNull = aplngNum
	end if

End function

%>
