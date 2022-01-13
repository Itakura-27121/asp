<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2008/12/18 Ver 8.12.18 ?V?K?i??E  by ?y?a
'*              : 2010/06/29 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'*              : 2010/08/23 Rev 10.8.23 食の安心改善対応（食材マスタ遷移機能追加他） by M.Iiduka
'*              : 2014/06/30 Rev 14.6.19 食の安心２次対応  by 鶴田
'*              : Rev 19.2.13 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) ASP画面遷移を一部PHP新画面へ切替 by 藤本
'*              : Rev 19.12.3  No.19_036  食の安心改修(s-971) by 川浪
'*              : Rev 22.1.13  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="crwcommon.asp"-->
<!--#INCLUDE FILE="htmlcommon.asp"-->
<%
function asGetHattyuuFlg()
'************************************************************************
'*  関数名　　: asGetHattyuuFlg() 
'*  版数　　　: 001
'*  機能概要　: M_発注ｺﾝﾄﾛｰﾙ データ存在チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2014/06/30  新規作成  鶴田
'*            : Rev 19.12.3  No.19_036  食の安心改修(s-971) by 川浪
'************************************************************************
Dim xSql
Dim xTemp
Dim xData()

	asGetHattyuuFlg = 0
	if cfConnectDatabase = false then	'DB接続
		call asDisplayMsg(99)
	end if

    
	xSql = "SELECT 企業CD"
	xSql = xSql & " FROM M_発注ｺﾝﾄﾛｰﾙ"
	xSql = xSql & " WHERE 企業CD = " & Session("Wk_ComCD")
'	xSql = xSql & " WHERE 企業CD = " & Request("gyosyaCd")

	select case cfMkArraySearchData(xSql,xTemp,xData,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "asGetMakerCode(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
		asGetHattyuuFlg = 0
		agTransferFlg = 0
		exit function
	case SQL_SUCCESS
		agTransferFlg = xData(0,0)
	end select
	call cfCloseDatabase 'データベース切断
		
	asGetHattyuuFlg = 1
end function
 %>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<title>商品情報登録</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function afShinkiimg1()
{
	if (afIsEnabled(document.shinkiimg)) {
		document.shinkiimg.src="../images/touroku_on.gif";
	}
}
function afShinkiimg2()
{
	if (afIsEnabled(document.shinkiimg)) {
		document.shinkiimg.src="../images/touroku.gif";
	}
}
function afShinkiimg3()
{
	document.shinkiimg.setAttribute("disabled", true);
	document.shinkiimg.src="../images/touroku_disable.gif";
}
function afDeleteimg1()
{
	if (afIsEnabled(document.deleteimg)) {
		document.deleteimg.src="../images/delete_on.gif";
	}
}
function afDeleteimg2()
{
	if (afIsEnabled(document.deleteimg)) {
		document.deleteimg.src="../images/delete.gif";
	}
}
function afDeleteimg3(Flg)
{
	if (Flg=='1') {
		document.deleteimg.setAttribute("disabled", true);
		document.deleteimg.src="../images/delete_disabled.gif";
	}
}
function afFukusyaimg1()
{
	if (afIsEnabled(document.fukusyaimg)) {
		document.fukusyaimg.src="../images/fukusya_on.gif";
	}
}
function afFukusyaimg2()
{
	if (afIsEnabled(document.fukusyaimg)) {
		document.fukusyaimg.src="../images/fukusya.gif";
	}
}
function afFukusyaimg3(Flg)
{
	if (Flg=='1') {
		document.fukusyaimg.setAttribute("disabled", true);
		document.fukusyaimg.src="../images/fukusya_disable.gif";
	}
}
function afSyokuzaiimg1()
{
	if (afIsEnabled(document.syokuzaiimg)) {
		document.syokuzaiimg.src="../images/syokuzai_touroku_on.gif";
	}
}
function afSyokuzaiimg2()
{
	if (afIsEnabled(document.syokuzaiimg)) {
		document.syokuzaiimg.src="../images/syokuzai_touroku.gif";
	}
}
function afSyokuzaiimg3(Flg)
{
	if (Flg=='0') {
		document.syokuzaiimg.setAttribute("disabled", true);
		document.syokuzaiimg.src="../images/syokuzai_touroku_disable.gif";
	}
}
function afMenuimg1()
{
document.menuimg.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.menuimg.src="../images/menu.gif";
}
function afModoruRecimg1()
{
	if (afIsEnabled(document.modoruRecimg)) {
		document.modoruRecimg.src="../images/modoruRec_on.gif";
	}
}
function afModoruRecimg2()
{
	if (afIsEnabled(document.modoruRecimg)) {
		document.modoruRecimg.src="../images/modoruRec.gif";
	}
}
function afModoruDelimg1()
{
document.modoruDelimg.src="../images/modoruDel_on.gif";
}
function afModoruDelimg2()
{
document.modoruDelimg.src="../images/modoruDel.gif";
}
function afCloseimg1()
{
document.closeimg.src="../images/tojiru_on.gif";
}
function afCloseimg2()
{
document.closeimg.src="../images/tojiru.gif";
}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "商品情報登録" %>
	return true;
}

function afAskEndRec()
{
	//プログラム終了確認
	if (confirm("入力内容を保存して商品情報登録を終了してよろしいですか？")==false){
		return false;
	}
	return true;
}

function afAskEndDel()
{
	//プログラム終了確認
	if (confirm("入力内容を破棄して商品情報登録を終了してよろしいですか？")==false){
		return false;
	}
	return true;
}

//新規登録押下処理
function afNewCheck(xFlg)
{
	if (confirm("新規登録画面を表示します。よろしいですか？")==false) {
		return false;
	}

	afShinkiimg3(xFlg);
	afDeleteimg3(1);
	afFukusyaimg3(xFlg);
//	afSyokuzaiimg3(0);
	
	parent.fraList.document.frmList.selectID.value=0
	parent.fraList.document.frmList.hidSelectID.value=0
	parent.fraList.document.frmList.hidBeforeSelectID.value=0
	parent.fraList.document.frmList.hidHyojiFlg.value = 'new'
	parent.fraList.document.frmList.submit();
	
	parent.fraMeisai.document.frmMeisai.hidMastCtgryId.value = 0
	parent.fraMeisai.document.frmMeisai.hidCtgryId.value = 0
	parent.fraMeisai.document.frmMeisai.hyojiFlg.value = 0
	parent.fraMeisai.document.frmMeisai.hidPhase.value = 2
	parent.fraMeisai.document.frmMeisai.hidHyojiFlg.value = 'new'
	parent.fraMeisai.document.frmMeisai.hidWkTbl.value = ''
	parent.fraMeisai.document.frmMeisai.hidWkTime.value = ''
	parent.fraMeisai.document.frmMeisai.makerCd.value = ''
	parent.fraMeisai.document.frmMeisai.makerPrvCd.value = ''
	parent.fraMeisai.document.frmMeisai.cmGoodsCd.value = ''
	parent.fraMeisai.document.frmMeisai.hidLinkNo.value = ''

	parent.fraMeisai.document.frmMeisai.GCd.value = ''
	parent.fraMeisai.document.frmMeisai.GSyokuzaiCd.value = ''
	
	//FDBFLG再セット・ﾒｰｶｰおよびﾒｰｶｰなりすまし⇒1
	<% select case cstr(SESSION("wk_ComType"))%>
	<% case cstr(CON_MAKERKBN) %>
		parent.fraMeisai.document.frmMeisai.hidFdbFlg.value = 1
	<% case cstr(CON_SIIRE) %>
		if (parent.fraMeisai.document.frmMeisai.hidKanrenUserID.value==''){
			parent.fraMeisai.document.frmMeisai.hidFdbFlg.value = 0
		}else{
			parent.fraMeisai.document.frmMeisai.hidFdbFlg.value = 1
		}
	<% case else %>	
		parent.fraMeisai.document.frmMeisai.hidFdbFlg.value = 0
	<% end select %>
	
	parent.fraMeisai.document.frmMeisai.hidTransferMakerName.value = ''
	parent.fraMeisai.document.frmMeisai.hidTransferItemName.value = ''
	parent.fraMeisai.document.frmMeisai.hidTransferMakerItemKana.value = ''

	parent.fraMeisai.document.frmMeisai.action="meisai.asp"
	parent.fraMeisai.document.frmMeisai.submit();
		
	return true;
}

//削除押下処理
function onClickDeleteimg(xFlg) {
    if (afIsEnabled(document.deleteimg)) {
        return afDelCheck(xFlg);
    } else {
        return false;
    }
}
function afDelCheck(xFlg)
{
	if(frmCommand.hidTmpReadFlg.value==1){
		if (confirm("一時保存データ削除を行ってよろしいですか？")==false){
			return false;
		}
	}else{
		if (confirm("削除を行ってよろしいですか？")==false){
			return false;
		}
	}

	afShinkiimg3(xFlg);
	afDeleteimg3(1);
	afFukusyaimg3(xFlg);
	
	parent.fraList.document.frmList.hidSelectID.value=0
	parent.fraList.document.frmList.hidHyojiFlg.value = 'del'
	parent.fraList.document.frmList.submit();
	
	parent.fraMeisai.document.frmMeisai.hidHyojiFlg.value = 'del'
	parent.fraMeisai.document.frmMeisai.hyojiFlg.value = <%=Request("hyojiFlg")%>
	parent.fraMeisai.document.frmMeisai.hidPhase.value = 0
	parent.fraMeisai.document.frmMeisai.hidTmpReadFlg.value = frmCommand.hidTmpReadFlg.value
	
	parent.fraMeisai.document.frmMeisai.action="meisai.asp"
	parent.fraMeisai.document.frmMeisai.submit();
	
	return true;
}
//複写押下処理
function onClickFukusyaimg() {
    if (afIsEnabled(document.fukusyaimg) && afCopyCheck(<%=Request("hyojiFlg")%>)) {
        <%if cstr(SESSION("wk_ComType")) <> cstr(CON_TENPO) and cstr(SESSION("wk_ComType")) <> cstr(CON_MAKERKBN) then%>
        afSyokuzaiimg3(0);
        <%end if%>
    }
}
function afCopyCheck(xFlg)
{
	if (confirm("複写を行ってよろしいですか？")==false){
		return false;
	}
	
	afDeleteimg3(xFlg);
	afFukusyaimg3(xFlg);
	
	parent.fraList.document.frmList.selectID.value=0
	parent.fraList.document.frmList.hidSelectID.value=0
	parent.fraList.document.frmList.hidBeforeSelectID.value=0
	parent.fraList.document.frmList.hidHyojiFlg.value = 'copy'
	parent.fraList.document.frmList.submit();
	
	parent.fraMeisai.document.frmMeisai.hidMastCtgryId.value = 0
	parent.fraMeisai.document.frmMeisai.hidCtgryId.value = 0
	parent.fraMeisai.document.frmMeisai.hyojiFlg.value = 0
	parent.fraMeisai.document.frmMeisai.hidPhase.value = 2
	parent.fraMeisai.document.frmMeisai.hidHyojiFlg.value = 'copy'
	parent.fraMeisai.document.frmMeisai.hidWkTbl.value = ''
	parent.fraMeisai.document.frmMeisai.hidWkTime.value = ''
	parent.fraMeisai.document.frmMeisai.hidLinkNo.value = ''
	
	parent.fraMeisai.document.frmMeisai.GCd.value = ''
	parent.fraMeisai.document.frmMeisai.GSyokuzaiCd.value = ''
	
	//FDBFLG再セット・ﾒｰｶｰおよびﾒｰｶｰなりすまし⇒1
	<% select case cstr(SESSION("wk_ComType"))%>
	<% case cstr(CON_MAKERKBN) %>
		parent.fraMeisai.document.frmMeisai.hidFdbFlg.value = 1
	<% case cstr(CON_SIIRE) %>
		if (parent.fraMeisai.document.frmMeisai.hidKanrenUserID.value==''){
			parent.fraMeisai.document.frmMeisai.hidFdbFlg.value = 0
		}else{
			parent.fraMeisai.document.frmMeisai.hidFdbFlg.value = 1
		}
	<% case else %>	
		parent.fraMeisai.document.frmMeisai.hidFdbFlg.value = 0
	<% end select %>
	
	parent.fraMeisai.document.frmMeisai.hidTransferMakerName.value = ''
	parent.fraMeisai.document.frmMeisai.hidTransferItemName.value = ''
	parent.fraMeisai.document.frmMeisai.hidTransferMakerItemKana.value = ''
	
	parent.fraMeisai.document.frmMeisai.action="meisai.asp"
	parent.fraMeisai.document.frmMeisai.submit();
	
	return true;
}
//食材ﾏｽﾀ登録押下処理
function onClickSyokuzaiimg(xPhase,xSyokuzaiFlg) {
    if (afIsEnabled(document.syokuzaiimg)) {
        afSyokuzaiTouroku(xPhase,xSyokuzaiFlg);
    }
}
function afSyokuzaiTouroku(xPhase,xSyokuzaiFlg)
{
	<%
	Dim xHacchuFlg
	xHacchuFlg = asGetHattyuuFlg()
	
	Dim xstrWkComType
	xstrWkComType = Trim(Session("wk_ComType"))
	%>
	
	if(window.SubWin_Input){window.SubWin_Input.close();}
	
	<% If xstrWkComType = CON_SIIRE OR xHacchuFlg = "1" Then %>
	    frmOpenTMF.defaultShokuzaiName.value = (parent.fraMeisai.frmMeisai.hidTransferMakerName.value + parent.fraMeisai.frmMeisai.hidTransferItemName.value).substr(0,25)
	    frmOpenTMF.shohinNameLong.value      = parent.fraMeisai.frmMeisai.hidTransferItemName.value
	    frmOpenTMF.shohinNameKana.value      = parent.fraMeisai.frmMeisai.hidTransferMakerItemKana.value.substr(0,30)
	    frmOpenTMF.FDBFLG.value              = parent.fraMeisai.frmMeisai.hidFdbFlg.value
	    frmOpenTMF.TBLFLG.value              = parent.fraMeisai.frmMeisai.hidTblFlg.value
        <%
        '★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★
	    '★ PHP遷移時の文字コード対応のため
	    '★ 『一時的に』document.charsetを"utf-8"へ変更する（暫定処理）
	    '★ submit()の後で、document.charsetを"shift_jis"に戻す
	    '★ 
	    '★ ※本当に安全を期すならば、ASP側に中間ページを用意して、パラメータを全てDBに入れる必要がある
	    '★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★
        Dim xActionUrl
        If xstrWkComType = CON_SIIRE then
            xActionUrl = LOAD_MAPPATH_2 & "/food/master/tmf210"
        Else
            xActionUrl = LOAD_MAPPATH_2 & "/food/master/tmf430"
        End If

        %>
		document.charset="utf-8";
        SubWin_Input = window.open("../../../food/common_t/vbs_null.asp"
                                     , "WindowRegistTMF"
                                     , "toolbar=no,menubar=no,location=no,scrollbars=yes,status=no,resizable=yes,width=1250,height=550");
        frmOpenTMF.action ="<%= xActionUrl %>"
        frmOpenTMF.submit();
        document.charset="shift_jis";

   <% Else %>
        <%
        '★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★
        '★ 発注ｺﾝﾄﾛｰﾙが無い企業の場合のポップアップ処理はそのまま残しておく
        '★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★
        %>
        SubWin_Input = window.open("../../../food/gm/gmf480/default_input.asp?hidKigyoCd=" + <%=SESSION("wk_ComCd")%> +
		    				"&hidPhase=" + xPhase +
			    			"&hidMakerCD=<%=Request("makerCd")%>" +
				    		"&hidMakerPCd=<%=Request("makerPrvCd")%>" +
					    	"&hidKyotuShohinCD=<%=Request("cmGoodsCd")%>" +
						    "&hidTBLFLG=" + parent.fraMeisai.frmMeisai.hidTblFlg.value +
	    					"&hidFDBFLG=" + parent.fraMeisai.frmMeisai.hidFdbFlg.value +
		    				"&hidMakerNm=" + parent.fraMeisai.frmMeisai.hidTransferMakerName.value +
			    			"&hidShohinNmCho=" + parent.fraMeisai.frmMeisai.hidTransferItemName.value +
				    		"&hidShohinNmKana=" + parent.fraMeisai.frmMeisai.hidTransferMakerItemKana.value
					    	,"_blank"
						    ,",width=789,height=545,toolbar=no,menubar=no,scrollbars=yes,status=no,location=no,resizable=yes");
    <% End If %>
	
	return true;
}

//一時保存してメニューへ戻る
function afModoruRecExe(xFlg){
	parent.fraMeisai.document.frmMeisai.hidMenuMoveFlg.value = xFlg; //一時保存後メニューに戻る設定
	parent.fraMeisai.document.getElementById('btnHozon').click(); //明細部の一時保存ボタンをクリック
}
//ワークを削除してメニューへ戻る
function afModoruDelExe(xFlg){
	parent.fraTitle.frmTitle.hidWkTime.value=parent.fraMeisai.document.frmMeisai.hidWkTime.value;
	//xFlg=1のとき、frmMenu.submit();メニューへ戻る
	//xFlg=2のとき、parent.window.close();当画面を閉じる
	parent.fraTitle.frmTitle.deleteFlg.value=xFlg;
	parent.fraTitle.frmTitle.submit();
}
//-->
</script>
</head>
<%
'食材マスタ遷移時に必要な処理モードを指定
Const INSERT_WITH_FDB = "11"

	Dim agstrGyosyaCD		'業者ｺｰﾄﾞ
	Dim agstrMakerCD		'ﾒｰｶｰｺｰﾄﾞ
	Dim agstrMakerCDkbn		'ﾒｰｶｰｺｰﾄﾞ区分
	Dim agstrMakerNM		'ﾒｰｶｰ名称
	Dim agstrMakerNMKana	'ﾒｰｶｰｶﾅ名称
	Dim agstrMakerNMRyaku	'ﾒｰｶｰ略称
	Dim agstrMakerNMRyakuKana	'ﾒｰｶｰ略称ｶﾅ名称
	Dim agAspitMakerCD		'ASPITﾒｰｶｰCD
	Dim agKanrenUserID		'仕入先ﾛｸﾞｲﾝ時の関連ﾕｰｻﾞID
	Dim agstrWarnPopup
	Dim agstrWkTime			'作成日時
	Dim agJishaKubun		'自社登録商品区分
	Dim agTransferFlg    	'遷移先ﾌﾗｸﾞ
	Dim apHyoujyunzeiritsu  '標準税率
	Dim apKeigenzeiritsu    '軽減税率
	
	if cfConnectDatabase = false then	'DB接続
		call asDisplayMsg(99)
	end if
	'【仕入先ログイン】関連ﾕｰｻﾞIDの存在ﾁｪｯｸ
	if cstr(SESSION("wk_ComType")) = cstr(CON_SIIRE) then
		if Not(asGetKanrenUserId()) then
			agKanrenUserID="error"
		end if
	end if
	'遷移先特定
	agTransferFlg = 0
	if cstr(SESSION("wk_ComType")) = cstr(CON_SIIRE) then
		if Not(asGetTransferFlg()) then
			agTransferFlg=0
		end if
	end if

   '消費税率の取得
    Call asGetZeiritsu() 
	
	call cfCloseDatabase 'データベース切断
%>

<% 
function asGetZeiritsu()
'************************************************************************
'*  関数名　　: asGetZeiritsu() 
'*  版数　　　: 006
'*  機能概要　: 消費税率の取得
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 19.12.3  No.19_036  食の安心改修(s-971) by 川浪
'************************************************************************
Dim xSql
Dim xTemp
Dim xData()

	asGetZeiritsu = false

    xSql = "SELECT CASE WHEN 新消費税開始日 <= CONVERT(VARCHAR, GETDATE(), 111) THEN 新消費税率 ELSE 旧消費税率 END AS 消費税率 "
    xSql = xSql & "     , CASE WHEN 新消費税開始日 <= CONVERT(VARCHAR, GETDATE(), 111) THEN 新軽減税率 ELSE 旧軽減税率 END AS 軽減税率 "
	xSql = xSql & "FROM M_ｺﾝﾄﾛｰﾙ "
 	xSql = xSql & "WHERE ID = 1 "
    
	select case cfMkArraySearchData(xSql,xTemp,xData,false)
	case SQL_NG, SQL_DATA_NONE
		call csOutputLogTxt(err.number, "afZeiritsu(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	case SQL_SUCCESS
		apHyoujyunzeiritsu = xData(0,0)  '標準税率
		apKeigenzeiritsu   = xData(1,0)  '軽減税率
	end select
		
	asGetZeiritsu = true


end function
%>

<%
function asGetTransferFlg()
'************************************************************************
'*  関数名　　: asGetTransferFlg() 
'*  版数　　　: 001
'*  機能概要　: 遷移先ﾏｽﾀ設定情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/23  新規作成  by M.Iiduka
'*            : Rev 19.12.3  No.19_036  食の安心改修(s-971) by 川浪
'************************************************************************
Dim xSql
Dim xTemp
Dim xData()

	asGetTransferFlg = false

	xSql = "SELECT 遷移先ﾌﾗｸﾞ"
	xSql = xSql & " FROM M_FDB遷移先ﾏｽﾀ設定"
	xSql = xSql & " WHERE 業者CD = " & SESSION("wk_ComCd")

	select case cfMkArraySearchData(xSql,xTemp,xData,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "asGetMakerCode(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
		asGetTransferFlg = true
		agTransferFlg = 0
		exit function
	case SQL_SUCCESS
		agTransferFlg = xData(0,0)
	end select
		
	asGetTransferFlg = true

end function

%>
<body onload="<%if Request("hyojiFlg")="0" then%>afDeleteimg3(1);<%end if%>
<%if cstr(SESSION("wk_ComType")) <> cstr(CON_TENPO) and _
	cstr(SESSION("wk_ComType")) <> cstr(CON_MAKERKBN) then%>
	afSyokuzaiimg3(<%=Request("hyojiFlg")%>);<%end if%>
<%if CStr(Request("hidnoOnloadFlg")) <> "1" then%>frmCommand.submit();<%end if%>" onunload="if(window.SubWin_Input){window.SubWin_Input.close();}">

<form name="frmOpenTMF" target="WindowRegistTMF" method="post">
	<input type="hidden" id="makerCode" name="makerCode" value="<%=Request("makerCd")%>" />
	<input type="hidden" id="makerPrivateCode" name="makerPrivateCode" value="<%=Request("makerPrvCd")%>" />
	<input type="hidden" id="kyotuShohinCode" name="kyotuShohinCode" value="<%=Request("cmGoodsCd")%>" />
	<input type="hidden" id="defaultShokuzaiName" name="defaultShokuzaiName" value="" />
	<input type="hidden" id="shohinNameLong" name="shohinNameLong" value="" />
	<input type="hidden" id="shohinNameKana" name="shohinNameKana" value="" />
	<input type="hidden" id="FDBFLG" name="FDBFLG" value="" />
	<input type="hidden" id="TBLFLG" name="TBLFLG" value="" />
	<input type="hidden" id="shoriMode" name="shoriMode" value="<% = INSERT_WITH_FDB %>" />	
</form>

<form name="frmCommand" action="meisai.asp" method="post" target="fraMeisai">
	<table class="tblCommand" align="center">
		<%
		'表示ﾌﾗｸﾞが閲覧ﾓｰﾄﾞでない場合「新規登録ﾎﾞﾀﾝ」表示
		if Request("hyojiFlg")<>"2" then
		%>
		<tr>
			<!--新規登録ボタン(使用可)-->
			<td NOWRAP><a href="#" target="_self" onMouseOver="afShinkiimg1()" onMouseOut="afShinkiimg2()">
			<img SRC="../images/touroku.gif" name="shinkiimg" alt="新規登録" border="0" WIDTH="90" HEIGHT="18" 
			onclick="frmCommand.hidTmpReadFlg.value=1;afNewCheck(<%=Request("hyojiFlg")%>);
			<%if cstr(SESSION("wk_ComType")) <> cstr(CON_TENPO) and _
				cstr(SESSION("wk_ComType")) <> cstr(CON_MAKERKBN) then%>
				afSyokuzaiimg3(<%=Request("hyojiFlg")%>);<%end if%>"></a></td>
		</tr>
		<%
		end if
		%>
		<%
		'表示ﾌﾗｸﾞが更新ﾓｰﾄﾞの場合「複写登録ﾎﾞﾀﾝ」表示
		if Request("hyojiFlg")="1" then
		%>
		<tr>
			<!--複写ボタン(使用可)-->
			<td NOWRAP><a href="#" target="_self" onMouseOver="afFukusyaimg1()" onMouseOut="afFukusyaimg2()">
			<img SRC="../images/fukusya_disable.gif" name="fukusyaimg" alt="複写登録" onclick="onClickFukusyaimg()" border="0" WIDTH="90" HEIGHT="18" disabled></a></td>
		</tr>
		<%
		end if
		%>
		<%
		'店舗、ﾒｰｶｰ以外は表示
		if cstr(SESSION("wk_ComType")) <> cstr(CON_TENPO) and _
			cstr(SESSION("wk_ComType")) <> cstr(CON_MAKERKBN) then
		%>
		<tr>
			<!--食材ﾏｽﾀ登録ボタン(使用可)-->
			<td NOWRAP><a href="#" target="_self" onMouseOver="afSyokuzaiimg1()" onMouseOut="afSyokuzaiimg2()">
			<img SRC="../images/syokuzai_touroku.gif" name="syokuzaiimg" alt="食材ﾏｽﾀ登録" onclick="onClickSyokuzaiimg(<%=Request("hyojiFlg")%>,<%=agTransferFlg%>);" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<%
		end if
		%>
		<tr>
			<!--削除ボタン-->
			<td NOWRAP><a href="#" target="_self" onMouseOver="afDeleteimg1()" onMouseOut="afDeleteimg2()">
			<img SRC="../images/delete_disabled.gif" name="deleteimg" alt="削除" onclick="onClickDeleteimg(<%=Request("hyojiFlg")%>);" border="0" WIDTH="90" HEIGHT="18" disabled></a></td>
		</tr>
		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<% if SESSION("PROCID") = "FMF025" then %>
				<%if CStr(Request("hyojiFlg")) = "2" then%>
				<td NOWRAP><a href="#" target="_self" onMouseOver="afCloseimg1()" onMouseOut="afCloseimg2()">
				<img SRC="../images/tojiru.gif" name="closeimg" alt="閉じる" onclick="parent.window.close();" border="0" WIDTH="90" HEIGHT="18"></a></td>
                <div style="display:none">
                <img SRC="../images/modoruRec.gif" name="modoruRecimg" WIDTH="90" HEIGHT="18">
                <img SRC="../images/modoruDel.gif" name="modoruDelimg" WIDTH="90" HEIGHT="18">
                </div>
				<%else%>
				<td NOWRAP><a href="#" target="_self" onMouseOver="afModoruRecimg1()" onMouseOut="afModoruRecimg2()">
				<img SRC="../images/modoruRec_disable.gif" name="modoruRecimg" alt="入力内容を保存して閉じる" onclick="if(afIsEnabled(document.modoruRecimg) && afAskEndRec()){afModoruRecExe(2);}" border="0" WIDTH="90" HEIGHT="18" disabled></a></td></tr><tr>
				<td NOWRAP><a href="#" target="_self" onMouseOver="afModoruDelimg1()" onMouseOut="afModoruDelimg2()">
				<img SRC="../images/modoruDel.gif" name="modoruDelimg" alt="入力内容を破棄してﾒﾆｭｰ閉じる" onclick="if(afAskEndDel()){afModoruDelExe(2);}" border="0" WIDTH="90" HEIGHT="18"></a></td>			
				<%end if%>
				<%
			else %>
				<%select case CStr(Request("hyojiFlg")) %>
				<%case "","0"%>
					<%if CStr(Request("GyosyaCd")) = "" then 'メニューからの起動%>
					<td NOWRAP><a href="#" target="_self" onMouseOver="afModoruRecimg1()" onMouseOut="afModoruRecimg2()">
					<img SRC="../images/modoruRec_disable.gif" name="modoruRecimg" alt="入力内容を保存してﾒﾆｭｰﾍ戻る" onclick="if(afIsEnabled(document.modoruRecimg) && afAskEndRec()){afModoruRecExe(1);}" border="0" WIDTH="90" HEIGHT="18" disabled></a></td></tr><tr>
					<td NOWRAP><a href="#" target="_self" onMouseOver="afModoruDelimg1()" onMouseOut="afModoruDelimg2()">
					<img SRC="../images/modoruDel.gif" name="modoruDelimg" alt="入力内容を破棄してﾒﾆｭｰﾍ戻る" onclick="if(afAskEndDel()){afModoruDelExe(1);}" border="0" WIDTH="90" HEIGHT="18"></a></td>
					<%else%>
					<td NOWRAP><a href="#" target="_self" onMouseOver="afModoruRecimg1()" onMouseOut="afModoruRecimg2()">
					<img SRC="../images/modoruRec_disable.gif" name="modoruRecimg" alt="入力内容を保存して閉じる" onclick="if(afIsEnabled(document.modoruRecimg) && afAskEndRec()){afModoruRecExe(2);}" border="0" WIDTH="90" HEIGHT="18" disabled></a></td></tr><tr>
					<td NOWRAP><a href="#" target="_self" onMouseOver="afModoruDelimg1()" onMouseOut="afModoruDelimg2()">
					<img SRC="../images/modoruDel.gif" name="modoruDelimg" alt="入力内容を破棄して閉じる" onclick="if(afAskEndDel()){afModoruDelExe(2);}" border="0" WIDTH="90" HEIGHT="18"></a></td>
					<%end if%>
				<%case "2"%>
				<td NOWRAP><a href="#" target="_self" onMouseOver="afCloseimg1()" onMouseOut="afCloseimg2()">
				<img SRC="../images/tojiru.gif" name="closeimg" alt="閉じる" onclick="parent.window.close();" border="0" WIDTH="90" HEIGHT="18"></a></td>
                <div style="display:none">
                <img SRC="../images/modoruRec.gif" name="modoruRecimg" WIDTH="90" HEIGHT="18">
                <img SRC="../images/modoruDel.gif" name="modoruDelimg" WIDTH="90" HEIGHT="18">
                </div>
				<%case else%>
				<td NOWRAP><a href="#" target="_self" onMouseOver="afModoruRecimg1()" onMouseOut="afModoruRecimg2()">
				<img SRC="../images/modoruRec_disable.gif" name="modoruRecimg" alt="入力内容を保存して閉じる" onclick="if(afIsEnabled(document.modoruRecimg) && afAskEndRec()){afModoruRecExe(2);}" border="0" WIDTH="90" HEIGHT="18" disabled></a></td></tr><tr>
				<td NOWRAP><a href="#" target="_self" onMouseOver="afModoruDelimg1()" onMouseOut="afModoruDelimg2()">
				<img SRC="../images/modoruDel.gif" name="modoruDelimg" alt="入力内容を破棄して閉じる" onclick="if(afAskEndDel()){afModoruDelExe(2);}" border="0" WIDTH="90" HEIGHT="18"></a></td>
				<%end select
			end if
			%>
		</tr>
	<input type="hidden" name="hidnoOnloadFlg">
	<input type="hidden" name="hidHyojiFlg">
	<input type="hidden" name="hidClkMode">
	<input type="hidden" name="hidSentaku" value="<%=Request("hidSentaku")%>">
	<input type="hidden" name="hyojiFlg" value="<%=Request("hyojiFlg")%>">
	<input type="hidden" name="selectID" value="<%=Request("selectID")%>">
	<input type="hidden" name="gyosyaCd" value="<%=Request("gyosyaCd")%>">
	<input type="hidden" name="makerCd" value="<%=Request("makerCd")%>">
	<input type="hidden" name="makerPrvCd" value="<%=Request("makerPrvCd")%>">
	<input type="hidden" name="cmGoodsCd" value="<%=Request("cmGoodsCd")%>">
	<input type="hidden" name="wkMakerCdKbn" value="<%=Request("wkMakerCdKbn")%>">
	<input type="hidden" name="wkMakerCd" value="<%=Request("wkMakerCd")%>">
	<input type="hidden" name="wkMakerPrvCd" value="<%=Request("wkMakerPrvCd")%>">
	<input type="hidden" name="wkCmGoodsCd" value="<%=Request("wkCmGoodsCd")%>">
	<input type="hidden" name="repeatChk" value="<%=Request("repeatChk")%>">
	<input type="hidden" name="ITFCode" value="<%=Request("ITFCode")%>">
	<input type="hidden" name="SinkiFlg" value="<%=Request("SinkiFlg")%>">
	<input type="hidden" name="Kosin" value="<%=Request("Kosin")%>">
	<input type="hidden" name="JisyaSyohin" value="<%=Request("JisyaSyohin")%>">
	<input type="hidden" name="GCd" value="<%=Request("GCd")%>">
	<input type="hidden" name="GSyokuzaiCd" value="<%=Request("GSyokuzaiCd")%>">
	<input type="hidden" name="hidflgSecretHin" value="<%=Request("hidflgSecretHin")%>">
	<input type="hidden" name="hidflgSecretKak" value="<%=Request("hidflgSecretKak")%>">
	<input type="hidden" name="hidTmpReadFlg" value="0"> <%'1:添付読込ﾃﾞｰﾀ%>
	<input type="hidden" name="hidTransferFlg" value="<%=agTransferFlg%>">
	<input type="hidden" name="hidHyoujyunzeiritsu" value="<%=apHyoujyunzeiritsu%>">
	<input type="hidden" name="hidKeigenzeiritsu" value="<%=apKeigenzeiritsu%>">
	</table>
</form>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../../food/menu/default.asp?hidMenuType=<%=Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
</body>
</html>