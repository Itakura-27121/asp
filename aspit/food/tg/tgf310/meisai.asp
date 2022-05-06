<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../common/haisocommon.asp"-->
<!--#INCLUDE FILE="../../common/dispstatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../common_tgf310/ajax_execute_Furikae.asp"-->
<!--#INCLUDE FILE="../common_tgf310/vbs_vbscript_furikae.asp"-->

<%
'************************************************************************
'*  ファイル名  : meisai_common.asp
'*  機能概要    : 食材振替一括入力の明細画面を作成
'*  備考        : M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞ = 0(制御無し)の場合に呼び出される
'*  更新履歴    : 2006/02/15 Ver 001 版数を001とする  toho大森
'*              : 2010/06/04 Rev 10.6.4 単価設定機能追加対応 by宮本
'*              : Rev 13.11.01 配送ﾊﾟﾀｰﾝ追加・在庫ファイル更新判定追加 by minenaga
'*              : Rev 14.11.12 共通処理修正に対応 by 鈴木
'*              : Rev 14.12.2  include漏れ対応 by 末永
'*              : Rev 21.1.25  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'*				: Rev 22.4.18   No.224 在庫棚卸管理システムにおける本部単価関連項目の表示改修（s-1098）by 横尾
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
var jSuryo;

	if (frmMeisai.txtHacchuryo.length>1){
		if(isNaN(frmMeisai.txtHacchuryo[pjIdx].value)){return;}
		jSuryo = Number(frmMeisai.hidFurikaeZumiSuryo[pjIdx].value) + Number(frmMeisai.txtHacchuryo[pjIdx].value);
		jKingaku=Number(jSuryo)*Number(frmMeisai.hidTanka[pjIdx].value);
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
	parent.fraCommand.imgKensaku.disabled=false;
	parent.fraCommand.imgKoushin.disabled=false;
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
	parent.fraCommand.imgKensaku.disabled=false;
	parent.fraCommand.imgKoushin.disabled=true;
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
Dim agintMotoFCKbn	    '振替元FC区分
Dim aglngMotoBumonCd	'振替元部門コード

Dim aglngSakiTenpoCd	'振替先店舗コード
Dim agintSakiTenpoKbn	'振替先店舗区分
Dim agintSakiFCKbn	    '振替先FC区分

Dim aglngSakiChikuCd	'振替先地区CD
Dim aglngSakiGyotaiCd	'振替先業態CD
Dim aglngSakiBumonCd    '振替先部門CD

Dim aglngTenpoCd        '店舗コード
Dim aglngSakiTenpoCdArrayList        '振替先店舗コード配列
Dim aglngSakiTenpoCdAllArrayList()   '全振替先店舗コード配列

Dim aglngKamokuCd		'科目CD

Dim aglngShiireCd		'仕入先コード
Dim aglngShokuzaiCd		'食材コード
Dim apTanka				'単価
Dim apMotoTanka			'仕入単価
Dim apHaisoPtn			'本部配送ﾊﾟﾀｰﾝCD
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

'Rev 13.11.01 追加 by minenaga
Dim agintKKZKKubun          '経費科目在庫計上区分
Dim agintTKKubun2           '単価計算区分2
Dim aglngHaisoPattern       '配送ﾊﾟﾀｰﾝCD
Dim agintHaisouBumonCd      '配送部門CD
Dim aglngFurikaeTankaHyoujiSeigyoFlg   '振替機能本部単価表示制御ﾌﾗｸﾞ

Dim agintStartxDenpyouNo    '今回開始伝票番号

'在庫締状況
Dim apstrZaikoShimeJyokyoYM     '在庫締状況年月
Dim apstrZaikoShimeJyokyoStatus '在庫締状況ｽﾃｰﾀｽ

	'メイン
	call Main
	call csRoundNumber
	call cfFmtPoint
	call cfSrchWriteEndLog(false,apWkTime)
	call cfCloseDatabase

    'JavaScript関数作成
    call cfFormatNumber()
    call csRoundNumber()

%>
<%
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

    aglngSakiTenpoCdArrayList = Split(aglngSakiTenpoCd, ", ")		'振替先店舗CD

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
    agintHaisouBumonCd = 0							'配送部門CD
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
	
	'Rev 13.11.01 配送ﾊﾟﾀｰﾝCD追加
	aglngHaisoPattern = Clng(Request("hidHaisoPattern"))    '配送ﾊﾟﾀｰﾝCD(基本配送のときは0)
	
	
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
        'M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞの取得
        If afGetFurikaeTankaHyoujiSeigyoFlg() = false then exit sub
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
         afGetSTenpo()
        'ワーク作成
        if afCreateWkData() = false then exit sub
    end if

	select case cstr(Request("hidPhase"))
	case "0"
		call afGetWk
	case "2"
		if afWkKoushin then
		    ''Rev 13.11.01 afGetSyokuzaiInfo処理追加 by minenaga
		    if Not(afGetSyokuzaiInfo) then exit sub
			call afGetWk
		end if
	case "9"
        '決算日の取得
        if afGetKessanbi() = false then exit sub
		
		'在庫締状況チェック（締年月取得前）
		If afGetZaikoShimeJyokyo(apstrZaikoShimeJyokyoYM, apstrZaikoShimeJyokyoStatus) = False Then Exit Sub
		If apstrZaikoShimeJyokyoStatus = "1" Then
			Call csOutputLogTxt(err.number, "Main(meisai_SeigyoFlag_Off.asp):在庫締処理中のため更新処理を行えませんでした。時間をおいて再度実行してください。", "Error", "tgf310")
			Call asErrorHTML(21)
			Exit Sub
		End If
		
        '締年月の取得
        if Not(afGetShimeNengatsu()) then exit sub
        '対象範囲の取得
        If afSetTaisyouHanni() = False Then Exit Sub

		if afWkKoushin then
		    if Not(afExecUpdate(aglngFurikaeTankaHyoujiSeigyoFlg)) then exit sub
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
		Call csOutputLogTxt(err.number, "afGetKessanbi(meisai_common.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "tgf310")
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
'*            : Rev 13.11.01 配送ﾊﾟﾀｰﾝ追加・在庫ファイル更新判定追加 by minenaga
'************************************************************************
    Dim apstrSQL                'SQL文
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apstrY
	Dim apstrM
	Dim apstrYM					'在庫F(年月)

    afGetShimeNengatsu = false
    
    'Rev 13.11.01 経費科目在庫計上区分・単価計算区分2を追加 by minenaga
    apstrSQL = "SELECT 締年月,経費科目在庫計上区分,単価計算区分2 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD=" & aglngKigyoCd
    'apstrSQL = "SELECT 締年月 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD=" & aglngKigyoCd

    select case cfMkArraySearchData(apstrSQL,apintKensu,apstrData,false)
    case SQL_SUCCESS
    case SQL_DATA_NONE
        agstrShimeNengetsu = ""
        afGetShimeNengatsu = true
        exit function
    case SQL_NG
		Call csOutputLogTxt(err.number, "afGetShimeNengatsu(meisai_common.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "tgf310")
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
	
	'Rev 13.11.01 追加 by minenaga
	agintKKZKKubun = Cint(apstrData(1,0))         '経費科目在庫計上区分
    agintTKKubun2  = Cint(apstrData(2,0))         '単価計算区分2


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
		Call csOutputLogTxt(err.number, "afSetFurikaeKbn(meisai_common.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "tgf310")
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

	'振替ﾊﾟﾀｰﾝの設定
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
		Call csOutputLogTxt(err.number, "afGetSyokuzaiInfo(meisai_common.asp):" & err.Description & "【SQL】" & xSql, "Error", "tgf310")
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
'*            : Rev 13.11.01 配送ﾊﾟﾀｰﾝ追加・在庫ファイル更新判定追加 by minenaga
'************************************************************************
Dim xSql		'SQL
Dim xIdx
Dim xTenpo
Dim xBumon

'Rev 13.11.01 追加 by minenaga
Dim xmTenpo     ''元店舗
Dim xmBumon     ''元部門
Dim xmKamoku    ''元科目
Dim xsKamoku    ''先科目
Dim xFrikaeDay  ''振替日
Dim xFurikaeDenpyo ''振替伝票番号
Dim xFurikaeKizonNumber ''振替伝票番号(登録済み)CD
Dim xHaisoPattern   ''配送ﾊﾟﾀｰﾝ
Dim xExistCount ''WKテーブルデータ数(存在するかどうか)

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
	xChgFlg=split(Request("hidSu_ChgFlg"),",")
	'単価
	xTanka=split(Request("hidTanka"),",")
	'入荷ID
	xNyukaID=split(Request("hidNyukaID"),",")
	
	'Rev 13.11.01 追加 by minenaga
	'振替元店舗CD
    xmTenpo = Request("selMotoTenpo") 
    '振替元部門CD
    xmBumon = Request("selMotoBumon")
    '元科目
    xmKamoku = 0
    '先科目
    xsKamoku = Request("selKamoku")
    '振替日
    xFrikaeDay = Request("hidFurikaebi")
    '振替伝票番号(Request)
    xFurikaeDenpyo=split(Request("hidFurikaeDenpyo"),",")
    '配送ﾊﾟﾀｰﾝCD
    xHaisoPattern = clng(Request("hidhaisoPattern"))
    
    

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	for xIdx=0 to ubound(xTenpo) 		
		
		'旧振替数量がNULLの場合は0
		if Trim(xSu(xIdx))="" then
			xSu(xIdx)=0
		end if
		'単価がNULLの場合は0
		if Trim(xTanka(xIdx))="" then
			xTanka(xIdx)=0
		end if
		'金額がNULLの場合は0
		if Trim(xKingaku(xIdx))="" then
			xKingaku(xIdx)=0
		else
			xKingaku(xIdx)=ccur(xSu(xIdx))*ccur(xTanka(xIdx))
		end if
		
		'Rev 13.11.01 配送ﾊﾟﾀｰﾝCDを区別するコードに変更 by minenaga ---START
		
		xExistCount = 0
		
		'存在チェック(存在しないときにはINSERTする)
		xSql = " SELECT COUNT(1) FROM WG_食材振替一括入力 "
		xSql = xSql & " WHERE WG_食材振替一括入力.SESSIONID='" & agstrSessionID & "' "
        xSql = xSql & " AND   WG_食材振替一括入力.作成日時='" & agstrSysDate & "' "
        xSql = xSql & " AND   WG_食材振替一括入力.振替先店舗CD = " & xTenpo(xIdx)
        xSql = xSql & " AND   WG_食材振替一括入力.振替先部門CD = " & xBumon(xIdx)
        xSql = xSql & " AND  振替ID = 0"
        'xSql = xSql & " AND  振替ID = " & xFuriID(xIdx)
		'xSql = xSql & " AND  入荷ID = " & xNyukaID(xIdx)
		'xSql = xSql & " AND  配送ﾊﾟﾀｰﾝCD = " & xHaisoPattern
		
		select case cfMkArraySearchData(xSql,agvalTblCnt,agvalTblData,false)
            case SQL_DATA_NONE
            '更新対象データ無し
            case SQL_NG
            'エラー
		        objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
		        Call csOutputLogTxt(err.number, "afWkKoushin(meisai_common.asp):" & err.Description & "【SQL】" & xSql, "Error", "tgf310")
                call asErrorHTML(99)
                exit function
        end select
        
        xExistCount = agvalTblData(0,0)
        
        if ccur(xSu(xIdx))<>0 then
        
            if xExistCount = 0 then
                xSql = "INSERT INTO WG_食材振替一括入力 ( "
                xSql = xSql & "SESSIONID" 
                xSql = xSql & ",作成日時"
                xSql = xSql & ",処理区分 "
                xSql = xSql & ",企業食材CD"
                xSql = xSql & ",企業食材名称 "
                xSql = xSql & ",企業CD"
                xSql = xSql & ",振替元店舗CD"
                xSql = xSql & ",振替元部門CD "
                xSql = xSql & ",振替先地区CD"
                xSql = xSql & ",振替先地区名称"
                xSql = xSql & ",振替先業態CD"
                xSql = xSql & ",振替先業態名称 "
                xSql = xSql & ",振替先店舗CD"
                xSql = xSql & ",振替先店舗名称"
                xSql = xSql & ",振替先部門CD"
                xSql = xSql & ",振替先部門名称 "
                xSql = xSql & ",単位名称"
                xSql = xSql & ",振替数量"
                xSql = xSql & ",振替単価"
                xSql = xSql & ",振替金額 "
                xSql = xSql & ",振替日"
                xSql = xSql & ",ﾋﾟｯｷﾝｸﾞ日"
                xSql = xSql & ",発注日 "
                xSql = xSql & ",本部最終仕入単価"
                xSql = xSql & ",振替ID "
                xSql = xSql & ",管理番号"
                xSql = xSql & ",納品日"
                xSql = xSql & ",科目CD"
                xSql = xSql & ",振替区分"
                xSql = xSql & ",振替先店舗区分"
                xSql = xSql & ",振替ﾊﾟﾀｰﾝ"
                xSql = xSql & ",入荷ID "
                xSql = xSql & ",配送ﾊﾟﾀｰﾝCD"
                xSql = xSql & ",振替伝票番号"
                xSql = xSql & ") SELECT "
                xSql = xSql & "SESSIONID"
                xSql = xSql & ",作成日時"
                xSql = xSql & ",処理区分 "
                xSql = xSql & ",企業食材CD"
                xSql = xSql & ",企業食材名称 "
                xSql = xSql & ",企業CD"
                xSql = xSql & ",振替元店舗CD"
                xSql = xSql & ",振替元部門CD "
                xSql = xSql & ",振替先地区CD"
                xSql = xSql & ",振替先地区名称"
                xSql = xSql & ",振替先業態CD"
                xSql = xSql & ",振替先業態名称 "
                xSql = xSql & ",振替先店舗CD"
                xSql = xSql & ",振替先店舗名称"
                xSql = xSql & ",振替先部門CD"
                xSql = xSql & ",振替先部門名称 "
                xSql = xSql & ",単位名称"
                xSql = xSql & "," & xSu(xIdx) & " 振替数量"
                xSql = xSql & "," & xTanka(xIdx) & " 振替単価"
                xSql = xSql & "," & xKingaku(xIdx) & " 振替金額 "
                xSql = xSql & ",振替日"
                xSql = xSql & ",ﾋﾟｯｷﾝｸﾞ日"
                xSql = xSql & ",発注日 "
                xSql = xSql & "," & xTanka(xIdx) & " 本部最終仕入単価"
                xSql = xSql & ",0 振替ID "
                xSql = xSql & ",管理番号"
                xSql = xSql & ",納品日"
                xSql = xSql & ",科目CD"
                xSql = xSql & ",振替区分"
                xSql = xSql & ",振替先店舗区分"
                xSql = xSql & ",振替ﾊﾟﾀｰﾝ"
                xSql = xSql & ",0 入荷ID "
                xSql = xSql & "," & xHaisoPattern & " 配送ﾊﾟﾀｰﾝCD"
                xSql = xSql & ",0 振替伝票番号"
                xSql = xSql & " FROM WG_食材振替一括入力"
                xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	            xSql = xSql & "  AND  作成日時 = '" & agstrSysDate & "'"
	            xSql = xSql & "  AND  振替先店舗CD = " & xTenpo(xIdx) 
	            xSql = xSql & "  AND  振替先部門CD = " & xBumon(xIdx)
	            xSql = xSql & " GROUP BY "
	            xSql = xSql & " SESSIONID,作成日時,処理区分, "
	            xSql = xSql & "企業食材CD,企業食材名称, "
                xSql = xSql & "企業CD,振替元店舗CD,振替元部門CD, "
                xSql = xSql & "振替先地区CD,振替先地区名称,振替先業態CD,振替先業態名称, "
                xSql = xSql & "振替先店舗CD,振替先店舗名称,振替先部門CD,振替先部門名称, "
                xSql = xSql & "単位名称,振替日,ﾋﾟｯｷﾝｸﾞ日,発注日,本部最終仕入単価,"
                xSql = xSql & "管理番号,納品日,科目CD,振替区分,振替先店舗区分,振替ﾊﾟﾀｰﾝ"

            else
                xSql = "UPDATE WG_食材振替一括入力 SET "
	            xSql = xSql & " 振替数量 = " & xSu(xIdx) & ", "
	            xSql = xSql & " 振替単価 = " & xTanka(xIdx) & ", "
	            xSql = xSql & " 振替金額 = " & xKingaku(xIdx)
	            xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	            xSql = xSql & "  AND  作成日時 = '" & agstrSysDate & "'"
	            xSql = xSql & "  AND  振替先店舗CD = " & xTenpo(xIdx) 
	            xSql = xSql & "  AND  振替先部門CD = " & xBumon(xIdx)
	            xSql = xSql & "  AND  振替ID = 0"
	            xSql = xSql & "  AND  入荷ID = 0"
            end if

            objConn.execute xSql
    	
            'ｴﾗｰﾁｪｯｸ
            if err <> 0 then
	            objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
	            Call csOutputLogTxt(err.number, "afWkKoushin(meisai_common.asp):" & err.Description & "【SQL】" & xSql, "Error", "tgf310")
	            call asErrorHTML(99)
	            exit function
            end if

        end if

		
		If cint(xChgFlg(xIdx)) = 1 Then
    		
		    'Rev 13.11.01 振替伝票番号更新処理(更新データの伝票番号=-1で更新する)
		    
		    ''INSERT処理のみに変更
		    xFurikaeKizonNumber = -1
		    'If xFurikaeDenpyo(xIdx) <> 0 Then
		        'xFurikaeKizonNumber = Clng(xFurikaeDenpyo(xIdx))    ''既存
		    'else
		    '    xFurikaeKizonNumber = -1    ''新規(または改修前既存データ)
		    'End If
    		
		    xSql = "UPDATE WG_食材振替一括入力 SET "
		    xSql = xSql & " 振替伝票番号 = " & xFurikaeKizonNumber

		    '2013/11/18
		    xSql = xSql & " ,配送ﾊﾟﾀｰﾝCD = " & xHaisoPattern
		    
		    xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
		    xSql = xSql & "  AND  作成日時 = '" & agstrSysDate & "'"
		    xSql = xSql & "  AND  振替先店舗CD = " & xTenpo(xIdx) 
		    xSql = xSql & "  AND  振替先部門CD = " & xBumon(xIdx)
		    
		    if xExistCount = 0 then
	        xSql = xSql & "  AND  振替ID = 0"
	        xSql = xSql & "  AND  入荷ID = 0"
	        xSql = xSql & "  AND  振替伝票番号 = 0"
	        else
	        xSql = xSql & "  AND  振替ID = " & xFuriID(xIdx)
	        xSql = xSql & "  AND  入荷ID = " & xNyukaID(xIdx)
	        'xSql = xSql & "  AND  振替伝票番号 = " & Clng(xFurikaeDenpyo(xIdx))
	        end if
    		
		    objConn.execute xSql
    		
		    'ｴﾗｰﾁｪｯｸ
		    if err <> 0 then
			    objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			    Call csOutputLogTxt(err.number, "afWkKoushin(meisai_common.asp):" & err.Description & "【SQL】" & xSql, "Error", "tgf310")
			    call asErrorHTML(99)
			    exit function
		    end if
		    
		End If
		
	next
	
	objConn.CommitTrans	'ｺﾐｯﾄ
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	
	afWkKoushin = true
	
End function
%>

<% 

Function afExecUpdate(ByVal xFurikaeSeigyoFlag)
'************************************************************************
'*  関数名　　: function afExecUpdate() 
'*  機能概要　: 更新処理
'*  引数　　　: xFurikaeSeigyoFlag 0:M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞ = 0(制御無し)
'*      　　　:                    1:M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞ = 1(制御有り)
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: Rev 13.11.01 新規作成 by minenaga
'*            : Rev 21.1.25  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'************************************************************************

    Dim apstrSQL    'SQL
    Dim xSql		'SQL
    Dim xStat       ''実行結果ステータス(OUT)
    Dim xDenpyouNo  ''処理した伝票番号
    Dim xFurikaeDenpyo  ''振替伝票番号
    Dim xIdx

	'在庫締状況
	Dim xstrZaikoShimeJyokyoYM     '在庫締状況年月
	Dim xstrZaikoShimeJyokyoStatus '在庫締状況ｽﾃｰﾀｽ
	
on error resume next

	afExecUpdate = False
	
	objConn.BeginTrans		'ﾄﾗﾝｻﾞｸｼｮﾝ開始

    '--------------------------------------
    '  S_振替伝票HF、S_振替伝票MFを更新	
    '--------------------------------------
    apstrSQL=""
    apstrSQL = afSetUpdateSql(0)
    
    select case cfMkArraySearchData(apstrSQL,agvalTblCnt,agvalTblData,false)
    case SQL_DATA_NONE
    '更新対象データ無し
		objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
        'call asErrorHTML(5)
        call asErrorHTML(11)
        Exit function
    case SQL_NG
    'エラー
		objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
		Call csOutputLogTxt(err.number, "afExecUpdate(meisai_common.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "tgf310")
        'call asErrorHTML(99)
        xStat = "SQL_NG"
        exit function
    end select
    
    
    '件数分繰り返す
    for xIdx=0 to ubound(agvalTblData,2)
	
        If Clng(agvalTblData(21,xIdx)) = -1 Then
            xFurikaeDenpyo = 0
        else
            xFurikaeDenpyo = clng(agvalTblData(21,xIdx))
        End If
	    
	    if clng(agvalTblData(3,xIdx)) > 0 then
            If Not asExecute_Furikae(agvalTblData(20,xIdx),agvalTblData(22,xIdx),agvalTblData(23,xIdx),agvalTblData(11,xIdx),agvalTblData(1,xIdx),agvalTblData(2,xIdx),agstrSysDate,agvalTblData(19,xIdx),1,"",xFurikaeDenpyo,2,xStat,xDenpyouNo) Then
                
                Select Case xStat
                    Case "SQL_NG"
                        objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
                        call asErrorHTML(99)
                        Exit function
                    Case "SQL_DATA_NONE"
                        objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
                        call asErrorHTML(5)
                        Exit function
                    Case "UPDATE_DATE_NG"
                        objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
                        call asErrorHTML(3)
                        Exit function
                    Case "NUMBER_OVER_NG"
                        objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
                        call asErrorHTML(8)
                        Exit function
                    case else
                End Select
                
            End If
        end if
        
        If xIdx = 0 Then 
            agintStartxDenpyouNo = xDenpyouNo
        end if
        
        If Clng(agvalTblData(21,xIdx)) = -1 Then
            xSql = ""
            xSql = xSql & "UPDATE WG_食材振替一括入力 SET "
            xSql = xSql & " 振替伝票番号 = " & xDenpyouNo
            xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
            xSql = xSql & "  AND  作成日時 = '" & agstrSysDate & "'"
            xSql = xSql & "  AND  振替先店舗CD = " & agvalTblData(1,xIdx)
            xSql = xSql & "  AND  振替先部門CD = " & agvalTblData(2,xIdx)
            xSql = xSql & "  AND  振替伝票番号 = -1 "
            xSql = xSql & "  AND  振替ID = 0"
            xSql = xSql & "  AND  入荷ID = 0"
            
            objConn.execute xSql
    		
            'ｴﾗｰﾁｪｯｸ
            if err <> 0 then
                objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
                Call csOutputLogTxt(err.number, "afExecUpdate(meisai_common.asp):" & err.Description & "【SQL】" & xSql, "Error", "tgf310")
                call asErrorHTML(99)
                exit function
            end if
        End If
	
    Next

    '--------------------------------------
    '  G_振替F、G_在庫Fを更新	
    '--------------------------------------
	xStat = ""
    apstrSQL=""
    apstrSQL = afSetUpdateSql(1)
    If Not afUpdate(apstrSQL, xStat, xFurikaeSeigyoFlag) Then
        
        Select Case xStat
            Case "SQL_NG"
                objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
                call asErrorHTML(99)
                Exit Function
            Case "SQL_DATA_NONE"
                objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
                call asErrorHTML(5)
                Exit Function
            Case "UPDATE_DATE_NG"
                objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
                call asErrorHTML(3)
                Exit Function
            Case "NUMBER_OVER_NG"
                objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
                call asErrorHTML(8)
                Exit Function
            Case "ERROR"
                objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
                call asErrorHTML(99)
                Exit Function
            Case Else
                 
        End Select
    End If
	
	'在庫締状況チェック（コミット直前）
	If afGetZaikoShimeJyokyo(xstrZaikoShimeJyokyoYM, xstrZaikoShimeJyokyoStatus) = False Then
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		Exit Function
	End If
	If (apstrZaikoShimeJyokyoYM <> xstrZaikoShimeJyokyoYM) Or (apstrZaikoShimeJyokyoStatus <> xstrZaikoShimeJyokyoStatus) Then
		Call csOutputLogTxt(err.number, "Main(meisai_common.asp):在庫締処理中のため更新処理を行えませんでした。時間をおいて再度実行してください。", "Error", "tgf310")
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		Call asErrorHTML(21)
		Exit Function
	End If
	
    objConn.CommitTrans	'ｺﾐｯﾄ
    
    afExecUpdate = True

End Function
%>


<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'*            : Rev 13.11.01 配送ﾊﾟﾀｰﾝ追加・在庫ファイル更新判定追加 by minenaga
'*            : Rev 21.1.25  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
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
	' Rev 13.11.01 M_伝票管理の区間エラー 追加 by minenaga   
    case 8
        xMsg = "振替伝票番号が最大値を超えるため登録できませんでした"
    case 11
		xMsg = "更新するデータが選択されていません"
	case 20
		xMsg = agstrTaisyoubiFrom & " から " & agstrTaisyoubiTo & " の範囲で振替日を指定してください。"
	case 21
		xMsg = "在庫締処理中のため更新処理を行えませんでした。時間をおいて再度実行してください。"
	case 99
		'xMsg = "データベースエラー(管理者に問い合わせてください)"
		xMsg = "処理がタイムアウトになりました。時間をおいて再度実行してください。"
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
	
	if ISNULL(aplngNum) Then
	    afSetNull = ""
	elseif (cstr(aplngNum) = "0") then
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

<%
Function afSetUpdateSql(ByVal apintFlg)
'************************************************************************
'*  関数名　　: function afSetUpdateSql()
'*  版数　　　: 001
'*  機能概要　: 登録用SQLを作成
'*  引数　　　: ByVal apintFlg 0:S_振替伝票HF更新時/1:G_振替F更新時
'*  戻り値　　: 
'*  備考　　　: 科目取得方法が違うため関数化
'*  更新履歴　: 2014/02/22 Ver 001 版数を001とする  江崎
'************************************************************************
    Dim xSql
    Dim xIdx
    Dim xIdx2

'①0:S_振替伝票HF更新時・・・科目の変換をおこなわず、WKに登録されている科目で登録
'②1:G_振替F更新時・・・科目の変換を行う

    xSql = ""
    xSql = xSql & "SELECT WG_食材振替一括入力.企業食材CD"
    xSql = xSql & ", WG_食材振替一括入力.振替先店舗CD"
    xSql = xSql & ", WG_食材振替一括入力.振替先部門CD"
    xSql = xSql & ", WG_食材振替一括入力.振替数量"
    xSql = xSql & ", WG_食材振替一括入力.振替単価"
    xSql = xSql & ", WG_食材振替一括入力.振替金額"
    xSql = xSql & ", WG_食材振替一括入力.発注日"
    xSql = xSql & ", WG_食材振替一括入力.本部最終仕入単価"
    xSql = xSql & ", WG_食材振替一括入力.振替ID"
    xSql = xSql & ", WG_食材振替一括入力.管理番号"
    xSql = xSql & ", WG_食材振替一括入力.納品日"
    'G_振替F更新時
    If Cint(apintFlg) = 1 Then
        xSql = xSql & ", CASE WHEN WG_食材振替一括入力.科目CD<>0 "
        xSql = xSql & "       THEN WG_食材振替一括入力.科目CD "
        xSql = xSql & "       ELSE M_振替先科目.科目CD"
        xSql = xSql & "   END AS 振替先科目CD"
    Else
        xSql = xSql & ", WG_食材振替一括入力.科目CD AS 振替先科目CD"
    End If
    xSql = xSql & ", WG_食材振替一括入力.振替区分"
    xSql = xSql & ", 0 AS 伝票発行区分"
    xSql = xSql & ", 0 AS 発注数量"
    xSql = xSql & ", WG_食材振替一括入力.振替ﾊﾟﾀｰﾝ"
    xSql = xSql & ", WG_食材振替一括入力.ﾋﾟｯｷﾝｸﾞ日"
    xSql = xSql & ", WG_食材振替一括入力.入荷ID "
    xSql = xSql & ", WG_食材振替一括入力.配送ﾊﾟﾀｰﾝCD"
    xSql = xSql & ", WG_食材振替一括入力.振替日"
    'G_振替F更新時
    If Cint(apintFlg) = 1 Then
        xSql = xSql & ", CASE WHEN WG_食材振替一括入力.科目CD<>0 "
        xSql = xSql & "       THEN WG_食材振替一括入力.科目CD "
        xSql = xSql & "       ELSE M_振替元科目.科目CD"
        xSql = xSql & "   END AS 振替元科目CD"
        xSql = xSql & ", ROW_NUMBER() OVER(ORDER BY S_振替伝票HF.振替伝票番号) -1 +" & agintStartxDenpyouNo & " AS 振替伝票番号"
        xSql = xSql & ", 1 AS 行番号"
        xSql = xSql & ", 0 AS 枝番号"
    Else
        xSql = xSql & ", WG_食材振替一括入力.科目CD AS 振替元科目CD"
        xSql = xSql & ", WG_食材振替一括入力.振替伝票番号"
        xSql = xSql & ", WG_食材振替一括入力.振替元店舗CD"
        xSql = xSql & ", WG_食材振替一括入力.振替元部門CD"
    End If
    xSql = xSql & "  FROM WG_食材振替一括入力 "
    'G_振替F更新時
    If Cint(apintFlg) = 1 Then
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_企業食材 "
        xSql = xSql & "    ON M_企業食材.企業CD = WG_食材振替一括入力.企業CD "
        xSql = xSql & "   AND M_企業食材.企業食材CD = WG_食材振替一括入力.企業食材CD "
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       VM_食材分類別科目 VM_食材分類別科目_振替元"
        xSql = xSql & "    ON VM_食材分類別科目_振替元.企業CD   = WG_食材振替一括入力.企業CD"
        xSql = xSql & "   AND VM_食材分類別科目_振替元.店舗CD   = WG_食材振替一括入力.振替元店舗CD"
        xSql = xSql & "   AND VM_食材分類別科目_振替元.部門CD   = WG_食材振替一括入力.振替元部門CD"
        xSql = xSql & "   AND VM_食材分類別科目_振替元.大分類CD = M_企業食材.大分類CD"
        xSql = xSql & "   AND VM_食材分類別科目_振替元.中分類CD = M_企業食材.中分類CD"
        xSql = xSql & "  LEFT JOIN "
        xSql = xSql & "       M_科目 M_振替元科目"
        xSql = xSql & "    ON M_振替元科目.企業CD = WG_食材振替一括入力.企業CD"
        xSql = xSql & "   AND M_振替元科目.科目CD = VM_食材分類別科目_振替元.科目CD"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       VM_食材分類別科目 VM_食材分類別科目_振替先"
        xSql = xSql & "    ON VM_食材分類別科目_振替先.企業CD   = WG_食材振替一括入力.企業CD"
        xSql = xSql & "   AND VM_食材分類別科目_振替先.店舗CD   = WG_食材振替一括入力.振替先店舗CD"
        xSql = xSql & "   AND VM_食材分類別科目_振替先.部門CD   = WG_食材振替一括入力.振替先部門CD"
        xSql = xSql & "   AND VM_食材分類別科目_振替先.大分類CD = M_企業食材.大分類CD"
        xSql = xSql & "   AND VM_食材分類別科目_振替先.中分類CD = M_企業食材.中分類CD"
        xSql = xSql & "  LEFT JOIN "
        xSql = xSql & "       M_科目 M_振替先科目"
        xSql = xSql & "    ON M_振替先科目.企業CD = WG_食材振替一括入力.企業CD"
        xSql = xSql & "   AND M_振替先科目.科目CD = VM_食材分類別科目_振替先.科目CD"
        xSql = xSql & " INNER JOIN"
        xSql = xSql & "       S_振替伝票HF "
        xSql = xSql & "    ON WG_食材振替一括入力.企業CD = S_振替伝票HF.企業CD "
        xSql = xSql & "   AND WG_食材振替一括入力.振替元店舗CD = S_振替伝票HF.振替元店舗CD "
        xSql = xSql & "   AND WG_食材振替一括入力.振替元部門CD = S_振替伝票HF.振替元部門CD "
        xSql = xSql & "   AND WG_食材振替一括入力.振替先店舗CD = S_振替伝票HF.振替先店舗CD "
        xSql = xSql & "   AND WG_食材振替一括入力.振替先部門CD = S_振替伝票HF.振替先部門CD "
        xSql = xSql & "   AND S_振替伝票HF.振替伝票番号 >= " & agintStartxDenpyouNo
    End If
    xSql = xSql & " WHERE WG_食材振替一括入力.SESSIONID = '" & agstrSessionID & "' "
    xSql = xSql & "   AND WG_食材振替一括入力.作成日時 = '" & agstrSysDate & "' "
    xSql = xSql & "   AND WG_食材振替一括入力.振替ID = 0 "
    If aglngHaisoPattern <> 0 Then
        xSql = xSql & "   AND WG_食材振替一括入力.配送ﾊﾟﾀｰﾝCD = "& aglngHaisoPattern
    End If
    
    'G_振替F更新時
    If Cint(apintFlg) = 1 Then
        '対象：今回登録される伝票番号
        xSql = xSql & "   AND WG_食材振替一括入力.振替伝票番号 >= " & agintStartxDenpyouNo
    Else
        xSql = xSql & "   AND WG_食材振替一括入力.振替伝票番号 = -1 "
    End If

    afSetUpdateSql = xSql

End Function


Function afGetZaikoShimeJyokyo(ByRef vZaikoShimeJyokyoYM, ByRef vZaikoShimeJyokyoStatus)
'************************************************************************
'*  関数名      : Function afGetZaikoShimeJyokyo()
'*  機能概要    : 在庫締処理状況の取得
'*  引数        : vZaikoShimeJyokyoYM, vZaikoShimeJyokyoStatus
'*  備考        : 
'*  更新履歴    : Rev 21.1.25  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetZaikoShimeJyokyo = False
	
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "     , 締年月"
	xSql = xSql & "     , 処理ｽﾃｰﾀｽ"
	xSql = xSql & "  FROM VG_在庫締最新状況 WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_DATA_NONE
			'検索データ無し
			call asErrorHTML(3)
			exit function
		Case SQL_NG
			'エラー
			Call csOutputLogTxt(err.number, "afGetZaikoShimeJyokyo(meisai_common.asp):" & err.Description & "【SQL】" & xSql, "Error", "tgf310")
			call asErrorHTML(99)
			exit function
	End Select
	
	vZaikoShimeJyokyoYM     = CStr(xTempTbl(1, 0))
	vZaikoShimeJyokyoStatus = CStr(xTempTbl(2, 0))
	
	'正常終了
	afGetZaikoShimeJyokyo = True
	
End Function

%>
<%
function afGetFurikaeTankaHyoujiSeigyoFlg()
'************************************************************************
'*  関数名　　: function afGetFurikaeTankaHyoujiSeigyoFlg()
'*  版数　　　: 001
'*  機能概要　: M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 22.4.18 新規作成 by 横尾
'************************************************************************
	Dim apstrSQL                'SQL文
	Dim apintKensu				'件数
	Dim apstrData()

    afGetFurikaeTankaHyoujiSeigyoFlg = false

    apstrSQL = "SELECT 振替機能本部単価表示制御ﾌﾗｸﾞ FROM M_在庫ｺﾝﾄﾛｰﾙ WITH (NOLOCK) WHERE 企業CD=" & Session("Wk_ComCD")

    select case cfMkArraySearchData(apstrSQL,apintKensu,apstrData,True)

    case SQL_SUCCESS
    	aglngFurikaeTankaHyoujiSeigyoFlg = Cint(apstrData(0,0))

    case SQL_DATA_NONE     
        exit function
    case SQL_NG
		Call csOutputLogTxt(err.number, "afGetFurikaeTankaHyoujiSeigyoFlg(shokuzai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "tgf310")
        exit function
    end select

    afGetFurikaeTankaHyoujiSeigyoFlg = true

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
'*            : Rev 13.11.01 配送ﾊﾟﾀｰﾝ追加・在庫ファイル更新判定追加 by minenaga
'*            : Rev 15.11.6 仕入先切替された食材検索時の不具合修正 by 末永
'************************************************************************
    Dim apobjCommand       'ｺﾏﾝﾄﾞ
    Dim apstrSQL           'SQL文
    Dim strGetsudo         '月度

    Dim xObjArgument
    Dim xIdx

On Error Resume next

    afCreateWkData=false

    'システム日付取得
    agstrSysDate = cfSetDatetime()


    '共通SQL関数用オブジェクト生成
    Set xObjArgument = New Argument_TenpoShiyoShokuzai
    
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xObjArgument.Select_BaikaItem = True

    '振替日の月度の取得
    call csGetGetudo(agstrFurikaebi,agstrKessanbi,agintGetsudoFlg,strGetsudo)

    'ワークテーブルからデータを削除
    apstrSQL = ""
    apstrSQL = apstrSQL & "DELETE "
    apstrSQL = apstrSQL & "  FROM WG_食材振替一括入力 "
    apstrSQL = apstrSQL & " WHERE SESSIONID = '" & agstrSessionID & "'"
    apstrSQL = apstrSQL & "   AND 作成日時 = '" & agstrSysDate & "'"
    '実行
    objConn.EXECUTE apstrSQL
    'エラー
    if err<>0 then
        'objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
        Call csOutputLogTxt(err.number, "afCreateWkData(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "tgf310")
        call asErrorHTML(99)
        exit function
    end if

    'ワークテーブルにデータ追加
    'G_振替Fより取得 ⇒ 新規及び変更振替確定：科目CDが未指定を考慮
    apstrSQL = ""
    apstrSQL = apstrSQL & "INSERT INTO WG_食材振替一括入力 "
    apstrSQL = apstrSQL & "( SESSIONID"
    apstrSQL = apstrSQL & ", 作成日時"
    apstrSQL = apstrSQL & ", 処理区分"
    apstrSQL = apstrSQL & ", 企業食材CD"
    apstrSQL = apstrSQL & ", 企業食材名称"
    apstrSQL = apstrSQL & ", 企業CD"
    apstrSQL = apstrSQL & ", 振替元店舗CD"
    apstrSQL = apstrSQL & ", 振替元部門CD"
    apstrSQL = apstrSQL & ", 振替先地区CD"
    apstrSQL = apstrSQL & ", 振替先地区名称"
    apstrSQL = apstrSQL & ", 振替先業態CD"
    apstrSQL = apstrSQL & ", 振替先業態名称"
    apstrSQL = apstrSQL & ", 振替先店舗CD"
    apstrSQL = apstrSQL & ", 振替先店舗名称"
    apstrSQL = apstrSQL & ", 振替先部門CD"
    apstrSQL = apstrSQL & ", 振替先部門名称"
    apstrSQL = apstrSQL & ", 単位名称"
    apstrSQL = apstrSQL & ", 振替数量"
    apstrSQL = apstrSQL & ", 振替単価"
    apstrSQL = apstrSQL & ", 振替金額"
    apstrSQL = apstrSQL & ", 振替日"
    apstrSQL = apstrSQL & ", ﾋﾟｯｷﾝｸﾞ日"
    apstrSQL = apstrSQL & ", 発注日"
    apstrSQL = apstrSQL & ", 本部最終仕入単価"
    apstrSQL = apstrSQL & ", 振替ID"
    apstrSQL = apstrSQL & ", 管理番号"
    apstrSQL = apstrSQL & ", 納品日"
    apstrSQL = apstrSQL & ", 科目CD"
    apstrSQL = apstrSQL & ", 振替区分"
    apstrSQL = apstrSQL & ", 振替先店舗区分"
    apstrSQL = apstrSQL & ", 振替ﾊﾟﾀｰﾝ"
    apstrSQL = apstrSQL & ", 入荷ID"
    apstrSQL = apstrSQL & ", 配送ﾊﾟﾀｰﾝCD"
    apstrSQL = apstrSQL & ", 振替伝票番号"	
    apstrSQL = apstrSQL & ", 振替済みデータ存在フラグ"	
    apstrSQL = apstrSQL & ", 単価基準店舗区分"	        '1:振替元店舗の単価を基準 2:振替先店舗の単価を基準	
    apstrSQL = apstrSQL & ") "
    apstrSQL = apstrSQL & "SELECT '" & agstrSessionID & "'"
    apstrSQL = apstrSQL & ", '" & agstrSysDate & "'"
    apstrSQL = apstrSQL & ", CASE WHEN G_入荷予定F.発注数量 IS NULL "
    apstrSQL = apstrSQL & "       THEN (CASE WHEN G_振替F.振替数量 IS NULL "
    apstrSQL = apstrSQL & "                  THEN 1 ELSE 0 END) "
    apstrSQL = apstrSQL & "       ELSE 1 END"
    apstrSQL = apstrSQL & ", SYOKUZAI.企業食材CD"
    apstrSQL = apstrSQL & ", SYOKUZAI.企業食材名称"
    apstrSQL = apstrSQL & ", SYOKUZAI.企業CD"
    apstrSQL = apstrSQL & ", " & aglngMotoTenpoCd & ", "
    apstrSQL = apstrSQL & "" & aglngMotoBumonCd
    apstrSQL = apstrSQL & ", M_店舗.地区CD"
    apstrSQL = apstrSQL & ", M_地区.地区名称"
    apstrSQL = apstrSQL & ", M_店舗.業態CD"
    apstrSQL = apstrSQL & ", M_業態.業態名称"
    apstrSQL = apstrSQL & ", SYOKUZAI.店舗CD"
    apstrSQL = apstrSQL & ", M_店舗.店舗名称"
    apstrSQL = apstrSQL & ", ISNULL(M_部門.部門CD, 0)"
    apstrSQL = apstrSQL & ", M_部門.部門名称"
    apstrSQL = apstrSQL & ", CASE WHEN [SYOKUZAI].発注配送部門CD = 0"
    apstrSQL = apstrSQL & "       THEN CASE WHEN [SYOKUZAI].半製品区分=1"
    apstrSQL = apstrSQL & "                 THEN [M_振替単位].[単位名称] "
    apstrSQL = apstrSQL & "                 ELSE [M_単位].[単位名称] "
    apstrSQL = apstrSQL & "             END "
    apstrSQL = apstrSQL & "       ELSE [M_振替単位].[単位名称] END"
    apstrSQL = apstrSQL & ", ISNULL(CASE WHEN G_入荷予定F.発注数量 IS NULL "
    apstrSQL = apstrSQL & "              THEN G_振替F.振替数量 "
    apstrSQL = apstrSQL & "              ELSE G_入荷予定F.発注数量 END "
    apstrSQL = apstrSQL & "         , 0)"
    apstrSQL = apstrSQL & ", IsNull(G_入荷予定F.発注単価,IsNull(G_振替F.振替単価,"
    'M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞ = 0(制御なし)の場合
    if aglngFurikaeTankaHyoujiSeigyoFlg = 0 then 
        if cint(agintMotoTenpoKbn)=2 then
            apstrSQL = apstrSQL & cfGetSqlJissekiTanka(agstrKaishibi,0,1) & ")) AS [単価]"
        else
            apstrSQL = apstrSQL & cfGetSqlJissekiTanka(agstrKaishibi,0,1) & ")) AS [単価]"
        end if
    'M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞ = 1(制御あり)の場合
     else
        if cint(agintMotoTenpoKbn)=2 then
    	    apstrSQL = apstrSQL & cfGetSqlJissekiTankaTenpoKakaku(agstrKaishibi,0) & ")) AS [単価]"
        else
		    apstrSQL = apstrSQL & cfGetSqlJissekiTankaTenpoKakaku(agstrKaishibi,1) & ")) AS [単価]"
	    end if
     end if
    apstrSQL = apstrSQL & ", ISNULL(CASE WHEN G_入荷予定F.発注金額 IS NULL "
    apstrSQL = apstrSQL & "              THEN G_振替F.振替金額 "
    apstrSQL = apstrSQL & "              ELSE G_入荷予定F.発注金額 END "
    apstrSQL = apstrSQL & "         , 0)"
    apstrSQL = apstrSQL & ", '" & agstrFurikaebi & "'"
    if cint(agintMotoTenpoKbn)=2 then
        apstrSQL = apstrSQL & ", LEFT(REPLACE(CONVERT(varchar,DateAdd(d, -IsNull(WK_ﾋﾟｯｷﾝｸﾞ店舗.ﾋﾟｯｷﾝｸﾞ日,IsNull(WK_ﾋﾟｯｷﾝｸﾞ地区.ﾋﾟｯｷﾝｸﾞ日,IsNull(WK_ﾋﾟｯｷﾝｸﾞ企業.ﾋﾟｯｷﾝｸﾞ日,0))),'" & agstrFurikaebi & "'),120),'-','/'),10)"
    else
        apstrSQL = apstrSQL & ", IsNull(G_入荷予定F.ﾋﾟｯｷﾝｸﾞ日,ISNULL(G_振替F.ﾋﾟｯｷﾝｸﾞ日," & "'" & agstrFurikaebi & "'))"
    end if
    apstrSQL = apstrSQL & ", IsNull(G_入荷予定F.発注日,G_振替F.発注日)"
    apstrSQL = apstrSQL & ", IsNull(G_入荷予定F.発注単価,IsNull(G_振替F.振替単価,"
    
    'M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞ = 0(制御なし)の場合
    if aglngFurikaeTankaHyoujiSeigyoFlg = 0 then 
        if cint(agintMotoTenpoKbn)=2 then
            apstrSQL = apstrSQL & cfGetSqlJissekiTanka(agstrFurikaebi,0,1) & "))"
        else
            apstrSQL = apstrSQL & cfGetSqlJissekiTanka(agstrFurikaebi,1,1) & "))"
        end if
    'M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞ = 1(制御あり)の場合
     else
        if cint(agintMotoTenpoKbn)=2 then
             apstrSQL = apstrSQL & cfGetSqlJissekiTankaTenpoKakaku(agstrFurikaebi,0) & "))"
        else
             apstrSQL = apstrSQL & cfGetSqlJissekiTankaTenpoKakaku(agstrFurikaebi,1) & "))"	   
        end if
     end if
    apstrSQL = apstrSQL & ", ISNULL(CASE WHEN G_入荷予定F.振替ID IS NULL "
    apstrSQL = apstrSQL & "              THEN G_振替F.ID "
    apstrSQL = apstrSQL & "              ELSE G_入荷予定F.振替ID END "
    apstrSQL = apstrSQL & "        , 0) "
    apstrSQL = apstrSQL & ", ISNULL(G_振替F.管理番号,0)"
    apstrSQL = apstrSQL & ", CASE WHEN G_入荷予定F.納品日 IS NULL "
    apstrSQL = apstrSQL & "       THEN CASE WHEN G_振替F.納品日 IS NULL"
    apstrSQL = apstrSQL & "                 THEN '" & Cstr(agstrFurikaebi) & "'" 
    apstrSQL = apstrSQL & "                 ELSE G_振替F.納品日 END " 
    apstrSQL = apstrSQL & "       ELSE G_入荷予定F.納品日 END"
    apstrSQL = apstrSQL & ", " & aglngKamokuCd
    apstrSQL = apstrSQL & ", (CASE WHEN M_店舗.店舗区分 = 2 OR " & agintMotoTenpoKbn & " = 2 "
    apstrSQL = apstrSQL & "        THEN 0 ELSE 1 END)"
    apstrSQL = apstrSQL & ", M_店舗.店舗区分"
    apstrSQL = apstrSQL & ", (CASE WHEN (M_店舗.店舗区分 = 0 AND " & agintMotoTenpoKbn & " = 0) "
    apstrSQL = apstrSQL & "              OR (M_店舗.店舗区分 <> 0 AND " & agintMotoTenpoKbn & " <> 0) "
    apstrSQL = apstrSQL & "        THEN 0 "
    apstrSQL = apstrSQL & "        ELSE CASE WHEN M_店舗.店舗区分 = 0 "
    apstrSQL = apstrSQL & "                  THEN 1 ELSE 2 END "
    apstrSQL = apstrSQL & "    END)"
    apstrSQL = apstrSQL & ", IsNull(G_入荷予定F.ID,0) "
    apstrSQL = apstrSQL & ", " & aglngHaisoPattern
    apstrSQL = apstrSQL & ", 0 振替伝票番号 "
    apstrSQL = apstrSQL & ", (CASE WHEN G_入荷予定F.発注単価 IS NOT NULL "
    apstrSQL = apstrSQL & "        THEN 1"
    apstrSQL = apstrSQL & "        ELSE CASE WHEN G_振替F.振替単価 IS NOT NULL"
    apstrSQL = apstrSQL & "                  THEN 1 ELSE 0 END"
    apstrSQL = apstrSQL & "    END)"
    apstrSQL = apstrSQL & ", 1 単価基準店舗区分"

    apstrSQL = apstrSQL & "  FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) 
    apstrSQL = apstrSQL & "       ) AS SYOKUZAI "

    apstrSQL = apstrSQL & "  LEFT JOIN"
    apstrSQL = apstrSQL & "       M_店舗 "
    apstrSQL = apstrSQL & "    ON SYOKUZAI.企業CD = M_店舗.企業CD "
    apstrSQL = apstrSQL & "   AND SYOKUZAI.店舗CD = M_店舗.店舗CD "

    if cint(agintMotoTenpoKbn)=2 then
        apstrSQL = apstrSQL & "  LEFT JOIN"
        apstrSQL = apstrSQL & "       (SELECT *"
        apstrSQL = apstrSQL & "          FROM M_配送ﾋﾟｯｷﾝｸﾞ日"
        apstrSQL = apstrSQL & "         WHERE 企業CD      = " & aglngKigyoCd
        apstrSQL = apstrSQL & "           AND 配送部門CD  = " & aglngMotoTenpoCd
        apstrSQL = apstrSQL & "           AND 店舗CD      = 0"
        apstrSQL = apstrSQL & "           AND 地区CD      = 0"
        apstrSQL = apstrSQL & "           AND 配送ﾊﾟﾀｰﾝCD = " & aglngHaisoPattern
        apstrSQL = apstrSQL & "       ) WK_ﾋﾟｯｷﾝｸﾞ企業"
        apstrSQL = apstrSQL & "    ON M_店舗.企業CD = WK_ﾋﾟｯｷﾝｸﾞ企業.企業CD "
        apstrSQL = apstrSQL & "  LEFT JOIN"
        apstrSQL = apstrSQL & "       (SELECT *"
        apstrSQL = apstrSQL & "          FROM M_配送ﾋﾟｯｷﾝｸﾞ日"
        apstrSQL = apstrSQL & "         WHERE 企業CD      = " & aglngKigyoCd 
        apstrSQL = apstrSQL & "           AND 配送部門CD  = " & aglngMotoTenpoCd
        apstrSQL = apstrSQL & "           AND 店舗CD      = 0"
        apstrSQL = apstrSQL & "           AND 配送ﾊﾟﾀｰﾝCD = " & aglngHaisoPattern
        apstrSQL = apstrSQL & "       ) WK_ﾋﾟｯｷﾝｸﾞ地区"
        apstrSQL = apstrSQL & "    ON M_店舗.企業CD = WK_ﾋﾟｯｷﾝｸﾞ地区.企業CD "
        apstrSQL = apstrSQL & "   AND M_店舗.地区CD = WK_ﾋﾟｯｷﾝｸﾞ地区.地区CD "
        apstrSQL = apstrSQL & "  LEFT JOIN"
        apstrSQL = apstrSQL & "       (SELECT *"
        apstrSQL = apstrSQL & "          FROM M_配送ﾋﾟｯｷﾝｸﾞ日"
        apstrSQL = apstrSQL & "         WHERE 企業CD      = " & aglngKigyoCd
        apstrSQL = apstrSQL & "           AND 配送部門CD  = " & aglngMotoTenpoCd 
        apstrSQL = apstrSQL & "           AND 地区CD      = 0"
        apstrSQL = apstrSQL & "           AND 配送ﾊﾟﾀｰﾝCD = " & aglngHaisoPattern
        apstrSQL = apstrSQL & "       ) WK_ﾋﾟｯｷﾝｸﾞ店舗"
        apstrSQL = apstrSQL & "    ON M_店舗.企業CD = WK_ﾋﾟｯｷﾝｸﾞ店舗.企業CD "
        apstrSQL = apstrSQL & "   AND M_店舗.店舗CD = WK_ﾋﾟｯｷﾝｸﾞ店舗.店舗CD "
    end if

    apstrSQL = apstrSQL & "  LEFT JOIN"
    apstrSQL = apstrSQL & "       (SELECT 企業CD, 店舗CD, 部門CD, 部門名称"
    apstrSQL = apstrSQL & "          FROM M_部門 "
    apstrSQL = apstrSQL & "         WHERE 企業CD = " & aglngKigyoCd
    apstrSQL = apstrSQL & "         UNION "
    apstrSQL = apstrSQL & "        SELECT 企業CD, 店舗CD, 0 AS 部門CD, '未設定' AS 部門名称"
    apstrSQL = apstrSQL & "          FROM M_店舗 "
    apstrSQL = apstrSQL & "         WHERE 企業CD = " & aglngKigyoCd
    apstrSQL = apstrSQL & "       ) AS M_部門 "
    apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_部門.企業CD"
    apstrSQL = apstrSQL & "   AND M_店舗.店舗CD = M_部門.店舗CD"
    apstrSQL = apstrSQL & "  LEFT JOIN"
    apstrSQL = apstrSQL & "       M_地区"
    apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_地区.企業CD"
    apstrSQL = apstrSQL & "   AND M_店舗.地区CD = M_地区.地区CD"
    apstrSQL = apstrSQL & "  LEFT JOIN"
    apstrSQL = apstrSQL & "       M_業態"
    apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_業態.企業CD"
    apstrSQL = apstrSQL & "   AND M_店舗.業態CD = M_業態.業態CD"
    
    '科目コード取得方法を変更 by minenaga
    If aglngKamokuCd = "0" Then
        apstrSQL = apstrSQL & "  LEFT JOIN"
        apstrSQL = apstrSQL & "       VM_食材分類別科目"
        apstrSQL = apstrSQL & "    ON VM_食材分類別科目.企業CD   = SYOKUZAI.企業CD"
        apstrSQL = apstrSQL & "   AND VM_食材分類別科目.店舗CD   = SYOKUZAI.店舗CD"
        apstrSQL = apstrSQL & "   AND VM_食材分類別科目.部門CD   = M_部門.部門CD"
        apstrSQL = apstrSQL & "   AND VM_食材分類別科目.大分類CD = SYOKUZAI.大分類CD"
        apstrSQL = apstrSQL & "   AND VM_食材分類別科目.中分類CD = SYOKUZAI.中分類CD"
        apstrSQL = apstrSQL & "  LEFT JOIN "
        apstrSQL = apstrSQL & "       M_科目 "
        apstrSQL = apstrSQL & "    ON M_科目.企業CD = SYOKUZAI.企業CD"
        apstrSQL = apstrSQL & "   AND M_科目.科目CD = VM_食材分類別科目.科目CD"
    End If
    
    apstrSQL = apstrSQL & "  LEFT JOIN"
    apstrSQL = apstrSQL & "       (SELECT G_振替F.*"
    apstrSQL = apstrSQL & "             , 店舗区分"
    apstrSQL = apstrSQL & "          FROM G_振替F "
    apstrSQL = apstrSQL & "          LEFT JOIN"
    apstrSQL = apstrSQL & "               M_店舗"
    apstrSQL = apstrSQL & "            ON G_振替F.企業CD = M_店舗.企業CD "
    apstrSQL = apstrSQL & "           AND G_振替F.振替先店舗CD = M_店舗.店舗CD "
    apstrSQL = apstrSQL & "         WHERE G_振替F.企業CD = " & aglngKigyoCd & " "
    apstrSQL = apstrSQL & "           AND G_振替F.振替元店舗CD = " & aglngMotoTenpoCd & " "
    apstrSQL = apstrSQL & "           AND G_振替F.振替元部門CD = " & aglngMotoBumonCd & " "
    apstrSQL = apstrSQL & "           AND G_振替F.配送ﾊﾟﾀｰﾝCD = " & aglngHaisoPattern & " "
    '地区・業態・店舗・部門選択指定時(0以外)は条件に付加
    if left(aglngSakiChikuCd,1) <> "N" and aglngSakiChikuCd <> "" and ISNULL(aglngSakiChikuCd) = false then
        apstrSQL = apstrSQL & "           AND M_店舗.地区CD IN (" & aglngSakiChikuCd & ") "
    end if
    if left(aglngSakiGyotaiCd,1) <> "N" and aglngSakiGyotaiCd <> "" and ISNULL(aglngSakiGyotaiCd) = false then
        apstrSQL = apstrSQL & "           AND M_店舗.業態CD IN (" & aglngSakiGyotaiCd & ") "
    end if
    if left(aglngSakiTenpoCd,1) <> "N" and aglngSakiTenpoCd <> "" and ISNULL(aglngSakiTenpoCd) = false then
        apstrSQL = apstrSQL & "           AND G_振替F.振替先店舗CD IN (" & aglngSakiTenpoCd & ") "
    end if
    if left(aglngSakiBumonCd,1) <> "N" and aglngSakiBumonCd <> "" and ISNULL(aglngSakiBumonCd) = false then
        apstrSQL = apstrSQL & "           AND G_振替F.振替先部門CD IN (" & aglngSakiBumonCd & ") "
    end if
    '科目選択指定時(0以外)は条件に付加
    if aglngKamokuCd <> "0" and aglngKamokuCd <> "" and ISNULL(aglngKamokuCd) = false then
        apstrSQL = apstrSQL & "           AND G_振替F.科目CD = " & aglngKamokuCd
    end if
    apstrSQL = apstrSQL & "           AND G_振替F.振替日 = '" & agstrFurikaebi & "' "
    apstrSQL = apstrSQL & "            AND G_振替F.企業食材CD = '" & aglngShokuzaiCd & "'"
    apstrSQL = apstrSQL & "       ) AS G_振替F "
    apstrSQL = apstrSQL & "    ON SYOKUZAI.企業CD = G_振替F.企業CD "
    apstrSQL = apstrSQL & "   AND SYOKUZAI.店舗CD = G_振替F.振替先店舗CD "
    apstrSQL = apstrSQL & "   AND SYOKUZAI.企業食材CD = G_振替F.企業食材CD "
    apstrSQL = apstrSQL & "   AND ISNULL(M_部門.部門CD,0) = G_振替F.振替先部門CD "
    '科目選択指定時(0以外)は条件に付加
    if aglngKamokuCd = "0" then
        apstrSQL = apstrSQL & "   AND G_振替F.科目CD = M_科目.科目CD "
    end if

    apstrSQL = apstrSQL & "  LEFT JOIN"
    apstrSQL = apstrSQL & "       (SELECT G_入荷予定F.*"
    apstrSQL = apstrSQL & "             , 店舗区分"
    apstrSQL = apstrSQL & "          FROM G_入荷予定F "
    apstrSQL = apstrSQL & "          LEFT JOIN"
    apstrSQL = apstrSQL & "               M_店舗 "
    apstrSQL = apstrSQL & "            ON G_入荷予定F.企業CD = M_店舗.企業CD "
    apstrSQL = apstrSQL & "           AND G_入荷予定F.店舗CD = M_店舗.店舗CD "
    apstrSQL = apstrSQL & "          LEFT JOIN"
    apstrSQL = apstrSQL & "               G_振替F "
    apstrSQL = apstrSQL & "            ON G_入荷予定F.企業CD = G_振替F.企業CD "
    apstrSQL = apstrSQL & "           AND G_入荷予定F.納品日 = G_振替F.納品日 "
    apstrSQL = apstrSQL & "           AND G_入荷予定F.発注日 = G_振替F.発注日 "
    apstrSQL = apstrSQL & "           AND G_入荷予定F.店舗CD = G_振替F.振替先店舗CD "
    apstrSQL = apstrSQL & "           AND G_入荷予定F.部門CD = G_振替F.振替先部門CD "
    apstrSQL = apstrSQL & "           AND G_入荷予定F.科目CD = G_振替F.科目CD "
    apstrSQL = apstrSQL & "           AND G_入荷予定F.配送部門CD = G_振替F.振替元店舗CD "
    apstrSQL = apstrSQL & "           AND G_入荷予定F.企業食材CD = G_振替F.企業食材CD "
    apstrSQL = apstrSQL & "         WHERE G_入荷予定F.企業CD = " & aglngKigyoCd & " "
    apstrSQL = apstrSQL & "           AND G_入荷予定F.配送部門CD = " & aglngMotoTenpoCd & " "
    '科目選択指定時(0以外)は条件に付加
    if aglngKamokuCd <> "0" and aglngKamokuCd <> "" and ISNULL(aglngKamokuCd) = false then
        apstrSQL = apstrSQL & "           AND G_入荷予定F.科目CD = " & aglngKamokuCd & " "
    end if
    apstrSQL = apstrSQL & "           AND G_入荷予定F.納品日 ='" & agstrFurikaebi & "' "
    apstrSQL = apstrSQL & "           AND G_入荷予定F.発注数量 > 0 "
    apstrSQL = apstrSQL & "           AND G_入荷予定F.企業食材CD = '" & aglngShokuzaiCd & "' "
    '地区・業態・店舗・部門選択指定時(0以外)は条件に付加
    if left(aglngSakiChikuCd,1) <> "N" and aglngSakiChikuCd <> "" and ISNULL(aglngSakiChikuCd) = false then
        apstrSQL = apstrSQL & "           AND M_店舗.地区CD IN (" & aglngSakiChikuCd & ") "
    end if
    if left(aglngSakiGyotaiCd,1) <> "N" and aglngSakiGyotaiCd <> "" and ISNULL(aglngSakiGyotaiCd) = false then
        apstrSQL = apstrSQL & "           AND M_店舗.業態CD IN (" & aglngSakiGyotaiCd & ") "
    end if
    if left(aglngSakiTenpoCd,1) <> "N" and aglngSakiTenpoCd <> "" and ISNULL(aglngSakiTenpoCd) = false then
        apstrSQL = apstrSQL & "           AND G_入荷予定F.店舗CD IN (" & aglngSakiTenpoCd & ") "
    end if
    if left(aglngSakiBumonCd,1) <> "N" and aglngSakiBumonCd <> "" and ISNULL(aglngSakiBumonCd) = false then
        apstrSQL = apstrSQL & "           AND G_入荷予定F.部門CD IN (" & aglngSakiBumonCd & ") "
    end if
    apstrSQL = apstrSQL & "           AND G_振替F.企業CD IS NULL "
    apstrSQL = apstrSQL & "           AND G_振替F.納品日 IS NULL "
    apstrSQL = apstrSQL & "           AND G_振替F.発注日 IS NULL "
    apstrSQL = apstrSQL & "           AND G_振替F.振替先店舗CD IS NULL "
    apstrSQL = apstrSQL & "           AND G_振替F.振替先部門CD IS NULL "
    apstrSQL = apstrSQL & "           AND G_振替F.振替元店舗CD IS NULL "
    apstrSQL = apstrSQL & "           AND G_振替F.企業食材CD IS NULL "
    apstrSQL = apstrSQL & "           AND G_振替F.管理番号 IS NULL"
    apstrSQL = apstrSQL & "       ) AS G_入荷予定F "
    apstrSQL = apstrSQL & "    ON SYOKUZAI.企業CD = G_入荷予定F.企業CD "
    apstrSQL = apstrSQL & "   AND SYOKUZAI.店舗CD = G_入荷予定F.店舗CD "
    apstrSQL = apstrSQL & "   AND SYOKUZAI.企業食材CD = G_入荷予定F.企業食材CD "
    apstrSQL = apstrSQL & "   AND ISNULL(M_部門.部門CD,0) = G_入荷予定F.部門CD "
    apstrSQL = apstrSQL & "   AND SYOKUZAI.本部入数 > 0 "
    '科目選択指定時(0以外)は条件に付加
    if aglngKamokuCd = "0" then
        apstrSQL = apstrSQL & "   AND G_入荷予定F.科目CD = M_科目.科目CD "
    end if

    apstrSQL = apstrSQL & "  LEFT JOIN"
    apstrSQL = apstrSQL & "       (SELECT CASE WHEN 年月='" & strGetsudo & "' THEN 当月末本部最終仕入単価 ELSE 翌月末本部最終仕入単価 END as 本部単価"
    apstrSQL = apstrSQL & "             , CASE WHEN 年月='" & strGetsudo & "' THEN 当月末最終仕入単価 ELSE 翌月末最終仕入単価 END as 店舗単価"
    apstrSQL = apstrSQL & "             , 企業CD,店舗CD,部門CD,企業食材CD"
    apstrSQL = apstrSQL & "          FROM G_在庫F "
    apstrSQL = apstrSQL & "         WHERE 企業CD = " & aglngKigyoCd
    apstrSQL = apstrSQL & "           AND 店舗CD = " & aglngMotoTenpoCd 
    apstrSQL = apstrSQL & "           AND 部門CD = " & aglngMotoBumonCd
    apstrSQL = apstrSQL & "       ) as WK"
    apstrSQL = apstrSQL & "    ON SYOKUZAI.企業CD =  WK.企業CD "
    apstrSQL = apstrSQL & "   AND SYOKUZAI.店舗CD =  WK.店舗CD "
    apstrSQL = apstrSQL & "   AND SYOKUZAI.企業食材CD =  WK.企業食材CD "

    apstrSQL = apstrSQL & "  LEFT JOIN M_単位"
    apstrSQL = apstrSQL & "    ON SYOKUZAI.単価単位 = M_単位.単位CD " 
    apstrSQL = apstrSQL & "  LEFT JOIN M_単位 AS M_振替単位"
    apstrSQL = apstrSQL & "    ON SYOKUZAI.本部在庫単位 = M_振替単位.単位CD " 

    ' WHERE
    apstrSQL = apstrSQL & " WHERE [SYOKUZAI].[企業CD] = " & aglngKigyoCd
    apstrSQL = apstrSQL & "   AND [SYOKUZAI].[企業食材CD] = '" & aglngShokuzaiCd & "'"
    apstrSQL = apstrSQL & "   AND [SYOKUZAI].[取扱開始日] <= '" & agstrFurikaebi & "'"
    apstrSQL = apstrSQL & "   AND [SYOKUZAI].[取扱終了日] > '" & agstrFurikaebi & "'"
    apstrSQL = apstrSQL & "   AND NOT ([SYOKUZAI].[ロス管理対象区分] = 0 AND [SYOKUZAI].[半製品区分] = 1 )"
    apstrSQL = apstrSQL & "   AND [SYOKUZAI].[開始日] <= '" & agstrFurikaebi & "'"
    apstrSQL = apstrSQL & "   AND [SYOKUZAI].[終了日] > '" & agstrFurikaebi & "'"


    '実行
    objConn.EXECUTE apstrSQL
    'エラー
    if err<>0 then
        Call csOutputLogTxt(err.number, "afCreateWkData(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "tgf310")
        call asErrorHTML(99)
        exit function
    end if
 
    
    'M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞ = 1(制御あり)の場合　単価更新する
    If aglngFurikaeTankaHyoujiSeigyoFlg = 1 then  
        
        '振替先店舗に選択無しが選択されている場合 
        if aglngSakiTenpoCdArrayList(0) ="NOSELECT" then
            for xIdx =0 to ubound(aglngSakiTenpoCdAllArrayList)        
                'エラー
                if Not(afUpdateTanka(aglngSakiTenpoCdAllArrayList(xIdx))) then
                    Call csOutputLogTxt(err.number, "afCreateWkData(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "tgf310")
                    call asErrorHTML(99)
                    exit function
                end if
            next

        else    
            for xIdx =0 to ubound(aglngSakiTenpoCdArrayList)      
                'エラー
                if Not(afUpdateTanka(aglngSakiTenpoCdArrayList(xIdx))) then
                    Call csOutputLogTxt(err.number, "afCreateWkData(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "tgf310")
                    call asErrorHTML(99)
                    exit function
                end if
            next

        end if
    End If      


    afCreateWkData = true

end function
%>

<%
function afUpdateTanka(Byval xSakiTenpoCd)
'************************************************************************
'*  関数名　　: function afUpdateTanka()
'*  版数　　　: 001
'*  機能概要　: 単価更新処理
'*  引数　　　: Byval xSakiTenpoCd :振替先店舗CD
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴  : Rev 22.4.18 新規作成 by 横尾
'************************************************************************
    Dim apobjCommand       'ｺﾏﾝﾄﾞ
    Dim apstrSQL           'SQL文
    Dim strGetsudo         '月度
    Dim aplngTenpoCd       '単価基準店舗
    Dim xtankaKijunKbn     '単価基準区分

    Dim xObjArgument
    '共通SQL関数用オブジェクト生成
    Set xObjArgument = New Argument_TenpoShiyoShokuzai

    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xObjArgument.Select_BaikaItem = True

   afUpdateTanka = false

On Error Resume next

        '----------------------------------------------
	    ' 振替元店舗 または 振替先店舗の単価どちらを利用するか判断する
	    '----------------------------------------------	    
        afGetTenpoFCKbn aglngMotoTenpoCd,1
        afGetTenpoFCKbn xSakiTenpoCd,2
                
        aplngTenpoCd = aglngMotoTenpoCd
        xtankaKijunKbn = 2
       
        '振替元が店舗単価を利用 ※店舗区分 <> 1(本部) かつ FC区分 = 1(店舗単価を利用する)
        If cint(agintMotoTenpoKbn) <> 1 And cint(agintMotoFCKbn) = 1 Then

        '振替元、振替先共に本部単価を利用 ※店舗区分 = 1(本部) または FC区分 = 0(店舗単価を利用しない)	
        ElseIf (cint(agintMotoTenpoKbn) = 1 Or cint(agintMotoFCKbn) = 0) And (cint(agintSakiTenpoKbn) = 1 Or cint(agintSakiFCKbn) = 0) Then

            '振替元が本部単価を利用　かつ　配送区分設定あり ※店舗区分 = 1(本部) かつ 配送部門CD != 0
            If (cint(agintMotoTenpoKbn) = 1 And Not(agintHaisouBumonCd = 0)) Then                
                 If afIsHaisouShokuzai(aplngTenpoCd) = true then   
                    aplngTenpoCd = agintHaisouBumonCd
                    xtankaKijunKbn = 3
                 End If
            End If

        Else
            afUpdateTanka = true
            exit Function

        End If
         

    apstrSQL = "UPDATE WG_食材振替一括入力 SET "
	apstrSQL = apstrSQL & " 振替単価 = WG.振替単価"
    apstrSQL = apstrSQL & " ,本部最終仕入単価 = WG.振替単価"
	apstrSQL = apstrSQL & " ,単価基準店舗区分 = WG.単価基準店舗区分"

    apstrSQL = apstrSQL & " FROM (SELECT"
    'M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞ = 0(制御なし)の場合
    if aglngFurikaeTankaHyoujiSeigyoFlg = 0 then 
        if cint(agintMotoTenpoKbn)=2 then
            apstrSQL = apstrSQL & " (" & cfGetSqlJissekiTanka(agstrFurikaebi,0,1) & ") AS 振替単価"
        else
            apstrSQL = apstrSQL & " (" & cfGetSqlJissekiTanka(agstrFurikaebi,1,1) & ") AS 振替単価"
        end if
    'M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞ = 1(制御あり)の場合
     else
        if cint(agintMotoTenpoKbn)=2 then
            apstrSQL = apstrSQL & " (" & cfGetSqlJissekiTankaTenpoKakaku(agstrFurikaebi,0) & ") AS 振替単価"
        else
            apstrSQL = apstrSQL & " (" & cfGetSqlJissekiTankaTenpoKakaku(agstrFurikaebi,1) & ") AS 振替単価"
	    end if
     end if

        apstrSQL = apstrSQL & ", " & xtankaKijunKbn & "AS 単価基準店舗区分"
    	apstrSQL = apstrSQL & " FROM  (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS SYOKUZAI "
    
    apstrSQL = apstrSQL & " LEFT JOIN M_単位"
	apstrSQL = apstrSQL &   " ON SYOKUZAI.単価単位 = M_単位.単位CD " 
	apstrSQL = apstrSQL & " LEFT JOIN M_単位 AS M_振替単位"
	apstrSQL = apstrSQL &   " ON SYOKUZAI.本部在庫単位 = M_振替単位.単位CD " 

	apstrSQL = apstrSQL & " LEFT JOIN"
	apstrSQL = apstrSQL &      " (SELECT "
	apstrSQL = apstrSQL &        "  CASE WHEN 年月 = dbo.fn_GetGetsudo('" & agstrFurikaebi & "',決算日,月度ﾌﾗｸﾞ) THEN 当月末本部最終仕入単価 ELSE 翌月末本部最終仕入単価 END as 本部単価"
	apstrSQL = apstrSQL &        " ,CASE WHEN 年月 = dbo.fn_GetGetsudo('" & agstrFurikaebi & "',決算日,月度ﾌﾗｸﾞ) THEN 当月末最終仕入単価 ELSE 翌月末最終仕入単価 END as 店舗単価"
	apstrSQL = apstrSQL &        " ,M_企業.企業CD,店舗CD,部門CD,企業食材CD FROM G_在庫F "
	apstrSQL = apstrSQL & "		  LEFT JOIN M_企業"
	apstrSQL = apstrSQL & "		  ON M_企業.企業CD = G_在庫F.企業CD"
	apstrSQL = apstrSQL &      " WHERE G_在庫F.企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aplngTenpoCd 
	if cfTryCLng(aglngMotoBumonCd,-1)=-1 then
		apstrSQL = apstrSQL &      " AND 部門CD = 0"
	else
		apstrSQL = apstrSQL &      " AND 部門CD = " & aglngMotoBumonCd
	end if
	apstrSQL = apstrSQL & ") as WK"
	apstrSQL = apstrSQL & " ON SYOKUZAI.企業CD =  WK.企業CD "
	apstrSQL = apstrSQL & " AND SYOKUZAI.店舗CD =  WK.店舗CD "
	apstrSQL = apstrSQL & " AND SYOKUZAI.企業食材CD =  WK.企業食材CD "

	apstrSQL = apstrSQL & " LEFT JOIN (SELECT * FROM WTS_振替伝票MF_食材 WHERE SESSIONID = '" & agstrSessionID & "' AND 作成日時 = '" & agstrSysDate & "') AS  WTS_振替伝票MF_食材"
	apstrSQL = apstrSQL & " ON SYOKUZAI.企業CD = WTS_振替伝票MF_食材.企業CD"
	apstrSQL = apstrSQL & " AND SYOKUZAI.企業食材CD = WTS_振替伝票MF_食材.企業食材CD"

    ' WHERE
	apstrSQL = apstrSQL & " WHERE"
	apstrSQL = apstrSQL & "     [SYOKUZAI].[企業CD] = " & aglngKigyoCd
    apstrSQL = apstrSQL & " AND [SYOKUZAI].[企業食材CD] = '" & aglngShokuzaiCd & "'"
	apstrSQL = apstrSQL & " AND [SYOKUZAI].[店舗CD] = " & aplngTenpoCd
	apstrSQL = apstrSQL & " AND [SYOKUZAI].[開始日] <= '" & agstrFurikaebi & "'"
	apstrSQL = apstrSQL & " AND [SYOKUZAI].[終了日] > '" & agstrFurikaebi & "'"
	apstrSQL = apstrSQL & " AND NOT ("
	apstrSQL = apstrSQL & "      [SYOKUZAI].[ロス管理対象区分] = 0 AND "
	apstrSQL = apstrSQL & "      [SYOKUZAI].[半製品区分] = 1 "
	apstrSQL = apstrSQL & "          )) AS WG"
        
	apstrSQL = apstrSQL & " WHERE SESSIONID = '" & agstrSessionID & "'"
	apstrSQL = apstrSQL & "  AND  作成日時 = '" & agstrSysDate & "'"
    apstrSQL = apstrSQL & "  AND  企業CD = " & aglngKigyoCd
    apstrSQL = apstrSQL & "  AND  企業食材CD = '" & aglngShokuzaiCd & "'"
    apstrSQL = apstrSQL & "  AND  振替元店舗CD = " &  aglngMotoTenpoCd
	apstrSQL = apstrSQL & "  AND  振替先店舗CD = " &  xSakiTenpoCd

    '実行
    objConn.EXECUTE apstrSQL
    'エラー
    if err<>0 then
        Call csOutputLogTxt(err.number, "afUpdateTanka(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "tgf310")
        call asErrorHTML(99)
        exit function
    end if

   afUpdateTanka = true

	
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
	
	<table width="925px" border="0" height="100%" align="center">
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
			<table ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="1" width="900px" bordercolor="<% = GG_table_BORDERCOLOR %>" bordercolordark="<% = GG_table_BORDERCOLORDARK %>" bordercolorlight="<% = GG_table_BORDERCOLORLIGHT %>">
			<tr bgcolor="<% = GG_table_TITLE %>" height="18px">
				<td width="300px" align="center" colspan=2><font color="white">振替先店舗名</font></td>
				<td width="300px" align="center" colspan=2><font color="white">振替先部門名</font></td>
				<td width="10%" align="center"><font color="white">振替数量</font></td>
				<td width="10%" align="center"><font color="white">振替済数量</font></td>
				<td width="10%" align="center"><font color="white">単価</font></td>
				<td width="10%" align="center"><font color="white">単位</font></td>
				<td width="10%" align="center"><font color="white">金額</font></td></tr></table>
			</td></tr></table>
		</div>		
		<div id="Layer_Bottom" style="position:absolute; width:100%; height:86%; overflow: auto;z-index:1; top: 55px;">
		<table ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="1" width="900px" bordercolor="<% = GG_table_BORDERCOLOR %>" bordercolordark="<% = GG_table_BORDERCOLORDARK %>" bordercolorlight="<% = GG_table_BORDERCOLORLIGHT %>">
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
			<td width="7%" align="left" colspan="9">
				<b>地区名：　<% = agvalTblData(0,agintI) %> &nbsp;&nbsp;<% = agvalTblData(1,agintI) %></b></td></tr>		<!--地区-->
<%	
				end if	
			case 1		'業態
				if clng(xGyotai)<>clng(agvalTblData(13,agintI)) then
%>
		<tr height="20px" bgcolor="<% = GG_TABLE_SUBFIELD%>">
			<td width="7%" align="left" colspan="9">
				<b>業態名：　<% = agvalTblData(13,agintI) %> &nbsp;&nbsp;<% = agvalTblData(14,agintI) %></b></td></tr>	<!--業態-->
<%	
				end if	
			case 2		'店舗
			end select
%>
		<tr height="23px" bgcolor="<% = xBgColor %>">
			<td width="5%" align="right"><% = agvalTblData(2,agintI) %></td>						<!--振替先店舗CD-->
			<td width="20%" align="left"><% = cfSetSpace(agvalTblData(3,agintI)) %></td>			<!--振替先店舗名称-->
			<td width="5%" align="right"><% = agvalTblData(4,agintI) %></td>						<!--振替先部門CD-->
			<td width="20%" align="left"><% = cfSetSpace(agvalTblData(5,agintI)) %></td>			<!--振替先部門名称-->
			<td width="10%" align="right">
				<input name="txtHacchuryo" style="text-align:right;WIDTH: 100%" maxlength="12"
				 value="<%= afSetNull(agvalTblData(6,agintI),"")	%>"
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
				 
				 <td width="10%" align="right"><% = agvalTblData(17,agintI) %></td>			<!--振替済数量-->
				
				<input type="hidden" name="hidTankaSettei" value="<% = FormatNumber(agvalTblData(7,agintI),2,-1,0,-1) %>"></td>	<!--単価設定用-->
			<td width="10%" align="right">
                 
                <!--WG_食材振替一括入力.単価基準店舗区分( agvalTblData(18,agintI) )によって単価設定レイヤに渡す店舗CD、部門CDを変える-->
			    <a href="JavaScript:if(frmMeisai.hidTankaSettei.length>1){
                                        if(<% = agvalTblData(18,agintI) %> == 1){
                                            parent.fraTitle.asOpenWin('<%=agstrFurikaebi%>','<%=agvalTblData(2,agintI)%>','<% = agvalTblData(4,agintI) %>',parent.fraShokuzai.frmShokuzai.hidShokuzaiCd.value,'','<%=agintI%>',frmMeisai.hidTankaSettei[<%=agintI%>].value,'<%=aglngFurikaeTankaHyoujiSeigyoFlg%>','0');
                                        }
                                        else if(<% = agvalTblData(18,agintI) %> == 2){
                                            parent.fraTitle.asOpenWin('<%=agstrFurikaebi%>','<%=aglngMotoTenpoCd%>','<% =aglngMotoBumonCd%>',parent.fraShokuzai.frmShokuzai.hidShokuzaiCd.value,'','<%=agintI%>',frmMeisai.hidTankaSettei[<%=agintI%>].value,'<%=aglngFurikaeTankaHyoujiSeigyoFlg%>','0');
                                        }
                                        else{
                                            parent.fraTitle.asOpenWin('<%=agstrFurikaebi%>','<%=aglngMotoTenpoCd%>','<% =aglngMotoBumonCd%>',parent.fraShokuzai.frmShokuzai.hidShokuzaiCd.value,'','<%=agintI%>',frmMeisai.hidTankaSettei[<%=agintI%>].value,'<%=aglngFurikaeTankaHyoujiSeigyoFlg%>','<%=agintHaisouBumonCd%>');
                                        }
                                    }
									else{
                                        if(<% = agvalTblData(18,agintI) %> == 1){
										    parent.fraTitle.asOpenWin('<%=agstrFurikaebi%>','<%=agvalTblData(2,agintI)%>','<% = agvalTblData(4,agintI) %>',parent.fraShokuzai.frmShokuzai.hidShokuzaiCd.value,'','<%=agintI%>',frmMeisai.hidTankaSettei.value,'<%=aglngFurikaeTankaHyoujiSeigyoFlg%>','0');
                                        }
                                        else if(<% = agvalTblData(18,agintI) %> == 2){
                                            parent.fraTitle.asOpenWin('<%=agstrFurikaebi%>','<%=aglngMotoTenpoCd%>','<% =aglngMotoBumonCd%>',parent.fraShokuzai.frmShokuzai.hidShokuzaiCd.value,'','<%=agintI%>',frmMeisai.hidTankaSettei[<%=agintI%>].value,'<%=aglngFurikaeTankaHyoujiSeigyoFlg%>','0');
                                        }
                                        else{
                    					    parent.fraTitle.asOpenWin('<%=agstrFurikaebi%>','<%=aglngMotoTenpoCd%>','<% =aglngMotoBumonCd%>',parent.fraShokuzai.frmShokuzai.hidShokuzaiCd.value,'','<%=agintI%>',frmMeisai.hidTankaSettei.value,'<%=aglngFurikaeTankaHyoujiSeigyoFlg%>','<%=agintHaisouBumonCd%>');
                                        }
                                    }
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
				<input type="hidden" name="hidSu_old" value="<%= agvalTblData(6,agintI)%>">		<!--旧振替数量-->
				<input type="hidden" name="hidSu_ChgFlg" value="0">									<!--振替数量入力有無ﾌﾗｸﾞ-->
				<input type="hidden" name="hidFurikaeDenpyo" value="<% = agvalTblData(16,agintI)%>">		<!--振替伝票番号-->
				<input type="hidden" name="hidFurikaeZumiSuryo" value="<% = agvalTblData(17,agintI)%>">		<!--振替済数量-->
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
    <%'Rev 13.11.01 配送ﾊﾟﾀｰﾝCD 追加 by minenaga%>
    <input type="hidden" name="hidhaisoPattern" value="<%= aglngHaisoPattern %>">	<!--配送ﾊﾟﾀｰﾝCD-->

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
        parent.fraCommand.imgKensaku.disabled=true;
        parent.fraCommand.imgKoushin.disabled=true;
        return true;
    }

    function ajSetKei(){
        //少数点以下3桁に設定
        cfFormatNumber(frmMeisai.hidSuKei,15,3,1,false);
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
'*            : Rev 13.11.01 配送ﾊﾟﾀｰﾝ追加・在庫ファイル更新判定追加 by minenaga
'************************************************************************
Dim xSql

	xSql = "SELECT "
	xSql = xSql & " WG_食材振替一括入力.振替先地区CD"
	xSql = xSql & ",WG_食材振替一括入力.振替先地区名称"
	xSql = xSql & ",WG_食材振替一括入力.振替先店舗CD"
	xSql = xSql & ",WG_食材振替一括入力.振替先店舗名称 "
	xSql = xSql & ",WG_食材振替一括入力.振替先部門CD"
	xSql = xSql & ",WG_食材振替一括入力.振替先部門名称"
	xSql = xSql & ",ISNULL(MAX(WK_振替数量.振替数量),0)"
	xSql = xSql & ",MAX(WG_食材振替一括入力.振替単価)"
	xSql = xSql & ",MAX(WG_食材振替一括入力.単位名称)"
	xSql = xSql & ",SUM(WG_食材振替一括入力.振替金額)"
	xSql = xSql & ",SUM(数計)"
	xSql = xSql & ",SUM(金計)"
	xSql = xSql & ",MAX(WG_食材振替一括入力.振替ID) "
	xSql = xSql & ",WG_食材振替一括入力.振替先業態CD"
	xSql = xSql & ",WG_食材振替一括入力.振替先業態名称"
	xSql = xSql & ",MAX(WG_食材振替一括入力.入荷ID) "
	xSql = xSql & ",MAX(WG_食材振替一括入力.振替伝票番号) "
	xSql = xSql & ",ISNULL(MAX(WK_振替済数量.振替数量),0) "
    xSql = xSql & ",WG_食材振替一括入力.単価基準店舗区分"
	xSql = xSql & " FROM WG_食材振替一括入力 "
	xSql = xSql & "LEFT JOIN ( "
	xSql = xSql & "  SELECT SUM(振替数量) 数計,SUM(振替金額) 金計,SESSIONID,作成日時 "
	xSql = xSql & "  FROM WG_食材振替一括入力 "
	xSql = xSql & "  WHERE SESSIONID='" & agstrSessionID & "' "
	xSql = xSql & "  AND   作成日時='" & agstrSysDate & "' "
	xSql = xSql & "  GROUP BY SESSIONID,作成日時) WK_合計 "
	xSql = xSql & "ON  WG_食材振替一括入力.SESSIONID=WK_合計.SESSIONID "
	xSql = xSql & "AND WG_食材振替一括入力.作成日時=WK_合計.作成日時 "
	
	'振替済数量取得
	xSql = xSql & "LEFT JOIN ( "
	xSql = xSql & "  SELECT SUM(振替数量) AS 振替数量 "
	xSql = xSql & "        ,WG_食材振替一括入力.SESSIONID"
	xSql = xSql & "        ,WG_食材振替一括入力.作成日時"
	xSql = xSql & "        ,WG_食材振替一括入力.振替先地区CD"
	xSql = xSql & "        ,WG_食材振替一括入力.振替先業態CD"
	xSql = xSql & "        ,WG_食材振替一括入力.振替先店舗CD"
	xSql = xSql & "        ,WG_食材振替一括入力.振替先部門CD"
	xSql = xSql & "   FROM WG_食材振替一括入力 "
	xSql = xSql & "  WHERE SESSIONID='" & agstrSessionID & "' "
	xSql = xSql & "  AND   作成日時='" & agstrSysDate & "' "
	xSql = xSql & "  AND   振替ID<>0"
	xSql = xSql & "  GROUP BY "
	xSql = xSql & "        WG_食材振替一括入力.SESSIONID"
	xSql = xSql & "       ,WG_食材振替一括入力.作成日時"
	xSql = xSql & "       ,WG_食材振替一括入力.振替先地区CD"
	xSql = xSql & "       ,WG_食材振替一括入力.振替先業態CD"
	xSql = xSql & "       ,WG_食材振替一括入力.振替先店舗CD"
	xSql = xSql & "       ,WG_食材振替一括入力.振替先部門CD) WK_振替済数量  "
	xSql = xSql & "ON  WG_食材振替一括入力.SESSIONID=WK_振替済数量.SESSIONID "
	xSql = xSql & "AND WG_食材振替一括入力.作成日時=WK_振替済数量.作成日時 "
	xSql = xSql & "AND WG_食材振替一括入力.振替先地区CD=WK_振替済数量.振替先地区CD "
	xSql = xSql & "AND WG_食材振替一括入力.振替先業態CD=WK_振替済数量.振替先業態CD "
	xSql = xSql & "AND WG_食材振替一括入力.振替先店舗CD=WK_振替済数量.振替先店舗CD "
	xSql = xSql & "AND WG_食材振替一括入力.振替先部門CD=WK_振替済数量.振替先部門CD "
	
	'振替数量取得
	xSql = xSql & "LEFT JOIN ( "
	xSql = xSql & "  SELECT SUM(振替数量) AS 振替数量 "
	xSql = xSql & "        ,WG_食材振替一括入力.SESSIONID"
	xSql = xSql & "        ,WG_食材振替一括入力.作成日時"
	xSql = xSql & "        ,WG_食材振替一括入力.振替先地区CD"
	xSql = xSql & "        ,WG_食材振替一括入力.振替先業態CD"
	xSql = xSql & "        ,WG_食材振替一括入力.振替先店舗CD"
	xSql = xSql & "        ,WG_食材振替一括入力.振替先部門CD"
	xSql = xSql & "   FROM WG_食材振替一括入力 "
	xSql = xSql & "  WHERE SESSIONID='" & agstrSessionID & "' "
	xSql = xSql & "  AND   作成日時='" & agstrSysDate & "' "
	xSql = xSql & "  AND   振替ID=0"
	xSql = xSql & "  GROUP BY "
	xSql = xSql & "        WG_食材振替一括入力.SESSIONID"
	xSql = xSql & "       ,WG_食材振替一括入力.作成日時"
	xSql = xSql & "       ,WG_食材振替一括入力.振替先地区CD"
	xSql = xSql & "       ,WG_食材振替一括入力.振替先業態CD"
	xSql = xSql & "       ,WG_食材振替一括入力.振替先店舗CD"
	xSql = xSql & "       ,WG_食材振替一括入力.振替先部門CD) WK_振替数量  "
	xSql = xSql & "ON  WG_食材振替一括入力.SESSIONID=WK_振替数量.SESSIONID "
	xSql = xSql & "AND WG_食材振替一括入力.作成日時=WK_振替数量.作成日時 "
	xSql = xSql & "AND WG_食材振替一括入力.振替先地区CD=WK_振替数量.振替先地区CD "
	xSql = xSql & "AND WG_食材振替一括入力.振替先業態CD=WK_振替数量.振替先業態CD "
	xSql = xSql & "AND WG_食材振替一括入力.振替先店舗CD=WK_振替数量.振替先店舗CD "
	xSql = xSql & "AND WG_食材振替一括入力.振替先部門CD=WK_振替数量.振替先部門CD "

	xSql = xSql & "WHERE WG_食材振替一括入力.SESSIONID='" & agstrSessionID & "' "
	xSql = xSql & "AND   WG_食材振替一括入力.作成日時='" & agstrSysDate & "' "

	'地区・業態・店舗・部門選択指定時(0以外)は条件に付加
	if left(aglngSakiChikuCd,1) <> "N" and aglngSakiChikuCd <> "" and ISNULL(aglngSakiChikuCd) = false then
		xSql = xSql & "AND WG_食材振替一括入力.振替先地区CD IN (" & aglngSakiChikuCd & ") "
	end if
	if left(aglngSakiGyotaiCd,1) <> "N" and aglngSakiGyotaiCd <> "" and ISNULL(aglngSakiGyotaiCd) = false then
		xSql = xSql & "AND WG_食材振替一括入力.振替先業態CD IN (" & aglngSakiGyotaiCd & ") "
	end if
	if left(aglngSakiTenpoCd,1) <> "N" and aglngSakiTenpoCd <> "" and ISNULL(aglngSakiTenpoCd) = false then
		xSql = xSql & "AND WG_食材振替一括入力.振替先店舗CD IN (" & aglngSakiTenpoCd & ") "
	end if
	if left(aglngSakiBumonCd,1) <> "N" and aglngSakiBumonCd <> "" and ISNULL(aglngSakiBumonCd) = false then
		xSql = xSql & "AND WG_食材振替一括入力.振替先部門CD IN (" & aglngSakiBumonCd & ") "
	end if
	
	'Rev 13.11.01 配送ﾊﾟﾀｰﾝ追加
	if aglngHaisoPattern <> 0 then
	    xSql = xSql & "AND 配送ﾊﾟﾀｰﾝCD = "& aglngHaisoPattern
	end if
	
	xSql = xSql & "GROUP BY "
	xSql = xSql & " WG_食材振替一括入力.SESSIONID"
	xSql = xSql & ",WG_食材振替一括入力.作成日時"
	xSql = xSql & ",WG_食材振替一括入力.振替先地区CD"
	xSql = xSql & ",WG_食材振替一括入力.振替先地区名称"
	xSql = xSql & ",WG_食材振替一括入力.振替先業態CD"
	xSql = xSql & ",WG_食材振替一括入力.振替先業態名称"
	xSql = xSql & ",WG_食材振替一括入力.振替先店舗CD"
	xSql = xSql & ",WG_食材振替一括入力.振替先店舗名称 "
	xSql = xSql & ",WG_食材振替一括入力.振替先部門CD"
	xSql = xSql & ",WG_食材振替一括入力.振替先部門名称 "
    xSql = xSql & ",WG_食材振替一括入力.単価基準店舗区分 "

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
		Call csOutputLogTxt(err.number, "afGetWk(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "tgf310")
		call asErrorHTML(99)
	case else
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		call asEditHTML
	end select		

	
end sub
%>


<%

Function afGetTenpoFCKbn(ByVal xTenpoCd, ByVal xMotoSaki)
'************************************************************************
'*  関数名      : Function afGetTenpoFCKbn
'*  機能概要    : 振替元・振替先の店舗の店舗区分、FC区分(店舗単価の使用有無)を取得
'*  引数        : ByVal xTenpoCd  :  店舗CD
'*		        : ByVal xMotoSaki :  1：振替元、2：振替先
'*  戻り値      : 
'*  備考        :
'*  更新履歴	: Rev 22.4.7 新規作成 by 横尾
'************************************************************************
	'----------------------------------------------
	'　セッション/システム値/初期値を取得
	'----------------------------------------------

    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
	Set xParameterList = New ParameterList
	
    xSql = "SELECT "
	xSql = xSql & " [M_店舗].[店舗区分],[M_店舗].[FC区分],[M_配送店舗設定].[配送部門CD]"
	xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_配送店舗設定] WITH(NOLOCK)"
    xSql = xSql & " ON [M_配送店舗設定].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " AND [M_配送店舗設定].[店舗CD] = [M_店舗].[店舗CD]"
	xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
	Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0) '企業CD
    xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
   Call xParameterList.AddNumeric(xTenpoCd, 4, 0)      '店舗CD


    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpoFCKbn(meisai.asp)", "tgf310", False)
    Select Case xResultCode
    Case SQL_SUCCESS
                
        If xMotoSaki=1 Then
            
            agintMotoTenpoKbn = xTempTbl(0,0) 
            agintMotoFCKbn = xTempTbl(1,0)
            
            '振替元が本部単価を利用していたら配送部門CDを取得
            If cint(agintMotoTenpoKbn) = 1  Then         
                If ISNULL(xTempTbl(2,0)) = true Then
                    agintHaisouBumonCd = 0
                Else
                    agintHaisouBumonCd = cint(xTempTbl(2,0))
                End if 
            End if

        Else
    	    agintSakiTenpoKbn = xTempTbl(0,0) 
            agintSakiFCKbn = xTempTbl(1,0)  
        End If

    Case SQL_DATA_NONE
	     call asErrorHTML(4)
        Set xParameterList = New ParameterList
        Exit Function
    Case Else
        'SQL_NG
        call csOutputLogTxt(err.number, "afGetTenpoFCKbn(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "tgf310")
        call asErrorHTML(99)
        Set xParameterList = New ParameterList
        Exit Function
    End Select

	Set xParameterList = Nothing
    
End Function

 %>

<%
function afGetSTenpo()
'************************************************************************
'*  関数名　　: function afGetSTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 22.4.18 新規作成 by 横尾
'************************************************************************
     Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
    Dim aglngComType
    Dim xIdx

 	Set xParameterList = New ParameterList

    aglngComType = Session("wk_ComType")	'利用者区分(仕入先:2 本部:3 店舗:4)
	
	'店舗マスタからデータ取得
	xSql = "SELECT 店舗CD "
	xSql = xSql & " FROM M_店舗 "
	xSql = xSql & " WHERE 企業CD = ?" 
   	Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0) '企業CD

	xSql = xSql & " ORDER BY 店舗CD"

	xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetSTenpo(meisai.asp)", "tgf310", False)
    Select Case xResultCode
    Case SQL_SUCCESS

    ReDim Preserve aglngSakiTenpoCdAllArrayList(xTempCnt-1)

       for xIdx = 0 to xTempCnt-1

           aglngSakiTenpoCdAllArrayList(xIdx) = xTempTbl(0,xIdx)
       next

    Case SQL_DATA_NONE
	     call asErrorHTML(4)
        Set xParameterList = New ParameterList
        Exit Function
    Case Else
        'SQL_NG
        call csOutputLogTxt(err.number, "afGetSTenpo(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "tgf310")
        call asErrorHTML(99)
        Set xParameterList = New ParameterList
        Exit Function
    End Select

	Set xParameterList = Nothing
	
	
End function
%>


<%
Function afIsHaisouShokuzai(Byval xTenpoCd)
'************************************************************************
'*  関数名　　: function afIsHaisouShokuzai() 
'*  版数　　　: 001
'*  機能概要　: 配送設定がある食材かどうか判定
'*  引数　　　: xTenpoCd：店舗CD
'*  戻り値    : true : 配送設定あり　false：配送設定なし
'*  備考　　　:
'*  更新履歴　: Rev 22.4.27 新規作成 by 横尾
'************************************************************************
    Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
    Dim xObjArgument

    afIsHaisouShokuzai = false

    '共通SQL関数用オブジェクト生成
    Set xObjArgument = New Argument_TenpoShiyoShokuzai
    
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xObjArgument.Select_BaikaItem = True

	xSql = "SELECT SYOKUZAI.[発注配送部門CD],SYOKUZAI.[配送区分]"

    xSql = xSql & " FROM  (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS SYOKUZAI "
    xSql = xSql & " LEFT JOIN M_単位"
	xSql = xSql &   " ON SYOKUZAI.単価単位 = M_単位.単位CD " 
	xSql = xSql & " LEFT JOIN M_単位 AS M_振替単位"
	xSql = xSql &   " ON SYOKUZAI.本部在庫単位 = M_振替単位.単位CD " 

	xSql = xSql & " LEFT JOIN"
	xSql = xSql &      " (SELECT "
	xSql = xSql &        "  CASE WHEN 年月 = dbo.fn_GetGetsudo('" & agstrFurikaebi & "',決算日,月度ﾌﾗｸﾞ) THEN 当月末本部最終仕入単価 ELSE 翌月末本部最終仕入単価 END as 本部単価"
	xSql = xSql &        " ,CASE WHEN 年月 = dbo.fn_GetGetsudo('" & agstrFurikaebi & "',決算日,月度ﾌﾗｸﾞ) THEN 当月末最終仕入単価 ELSE 翌月末最終仕入単価 END as 店舗単価"
	xSql = xSql &        " ,M_企業.企業CD,店舗CD,部門CD,企業食材CD FROM G_在庫F "
	xSql = xSql & "		  LEFT JOIN M_企業"
	xSql = xSql & "		  ON M_企業.企業CD = G_在庫F.企業CD"
	xSql = xSql &      " WHERE G_在庫F.企業CD = " & aglngKigyoCd & " AND 店舗CD = " & xTenpoCd 
	if cfTryCLng(aglngMotoBumonCd,-1)=-1 then
		xSql = xSql &      " AND 部門CD = 0"
	else
		xSql = xSql &      " AND 部門CD = " & aglngMotoBumonCd
	end if
	xSql = xSql & ") as WK"
	xSql = xSql & " ON SYOKUZAI.企業CD =  WK.企業CD "
	xSql = xSql & " AND SYOKUZAI.店舗CD =  WK.店舗CD "
	xSql = xSql & " AND SYOKUZAI.企業食材CD =  WK.企業食材CD "

	xSql = xSql & " LEFT JOIN (SELECT * FROM WTS_振替伝票MF_食材 WHERE SESSIONID = '" & agstrSessionID & "' AND 作成日時 = '" & agstrSysDate & "') AS  WTS_振替伝票MF_食材"
	xSql = xSql & " ON SYOKUZAI.企業CD = WTS_振替伝票MF_食材.企業CD"
	xSql = xSql & " AND SYOKUZAI.企業食材CD = WTS_振替伝票MF_食材.企業食材CD"

    ' WHERE
	xSql = xSql & " WHERE"
	xSql = xSql & "     [SYOKUZAI].[企業CD] = " & aglngKigyoCd
    xSql = xSql & " AND [SYOKUZAI].[企業食材CD] = '" & aglngShokuzaiCd & "'"
	xSql = xSql & " AND [SYOKUZAI].[店舗CD] = " & xTenpoCd
	xSql = xSql & " AND [SYOKUZAI].[開始日] <= '" & agstrFurikaebi & "'"
	xSql = xSql & " AND [SYOKUZAI].[終了日] > '" & agstrFurikaebi & "'"
	xSql = xSql & " AND NOT ("
	xSql = xSql & "      [SYOKUZAI].[ロス管理対象区分] = 0 AND "
	xSql = xSql & "      [SYOKUZAI].[半製品区分] = 1 "
	xSql = xSql & "          )"
    
    xResultCode = cfMkArraySearchData(xSql,xTempCnt,xTempTbl,false)
    Select Case xResultCode
    Case SQL_SUCCESS

        if not(cint(xTempTbl(0,0)) = 0) and not(cint(xTempTbl(1,0)) = 0) then
           afIsHaisouShokuzai = true
        end if            

    Case SQL_DATA_NONE
	     call asErrorHTML(4)
        Exit Function
    Case Else
        'SQL_NG
        call csOutputLogTxt(err.number, "afGetSTenpo(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "tgf310")
        call asErrorHTML(99)
        Exit Function
    End Select
	
End Function
%>
<%
function afGetFurikaeTankaHyoujiSeigyoFlg()
'************************************************************************
'*  関数名　　: function afGetFurikaeTankaHyoujiSeigyoFlg()
'*  版数　　　: 001
'*  機能概要　: M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 22.4.18 新規作成 by 横尾
'************************************************************************

    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
    afGetFurikaeTankaHyoujiSeigyoFlg = false

	Set xParameterList = New ParameterList
	
    xSql = "SELECT 振替機能本部単価表示制御ﾌﾗｸﾞ FROM M_在庫ｺﾝﾄﾛｰﾙ WITH (NOLOCK) WHERE 企業CD = ?" 
	Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0) '企業CD

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpoFCKbn(ajax_reload_layer_ShokuzaiSearch.asp)", "layer_shokuzai", False)
    Select Case xResultCode
    Case SQL_SUCCESS
                   
        aglngFurikaeTankaHyoujiSeigyoFlg = Cint(xTempTbl(0,0))

    Case SQL_DATA_NONE
	    Call csOutputSqlLogError_Param("afGetTenpoFCKbn(ajax_reload_layer_ShokuzaiSearch.asp):SQL_DATA_NONE", xSql, xParameterList)
        xintResult = G_CON_RESULT_CODE_NG
        Set xParameterList = New ParameterList
        Exit Function
    Case Else
        'SQL_NG
        xintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = New ParameterList
        Exit Function
    End Select

	Set xParameterList = Nothing

    afGetFurikaeTankaHyoujiSeigyoFlg = true

end function
%>