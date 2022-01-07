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
'*  ファイル名  : meisai.asp
'*  版数        : 001
'*  機能概要    : 小口仕入先商品関連付けマスタの明細画面を作成
'*  備考        :
'*  更新履歴    : 2011/04/12 Ver 001 版数を001とする  by 高木
'*              : 2011/06/18 Ver 002 レスポンス改善＆発注入数追加   by 土井
'*              : Rev 22.1.7 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 横尾
'************************************************************************
'Const CON_DEBUG="Debug"
Const CON_DEBUG=""

%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<title>小口仕入先商品関連付けマスタ</title>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<SCRIPT Language="JavaScript">
<!--
//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}
function afBtnSet()
{
	if (frmMeisai.hidBtnMode.value == "選択分"){
		//選択分 → 未選択分
		frmMeisai.hidPhase.value=1;
		frmMeisai.hidBtnMode.value="未選択分";
	}else{
		//未選択分 → 選択分
		frmMeisai.hidPhase.value=2;
		frmMeisai.hidBtnMode.value="選択分";
	}
	
	frmMeisai.hidKensakuHoukou.value=0;
	frmMeisai.hidRcdNumber.value=0;
	frmMeisai.submit();
}
function afUpdateMsg()
{
    //更新不可の場合
    if(!afIsEnabled(parent.fraCommand.imgKoushin)){
        return false;
    }
	//更新前チェック処理 Rev 11.6.18 add
	if (parent.fraMeisai.afNumChk()==false) {
		return false;
	}
	if (confirm("更新しますか？")==false){
		return false;
	}else{
		frmMeisai.hidUpFlg.value=2;
		parent.fraKensaku.document.frmKensaku.hidUpFlg.value=0;
		frmMeisai.btnUpdate.setAttribute("disabled", true);
	}

	parent.fraCommand.imgKensaku.setAttribute("disabled", true);
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKoushin.setAttribute("disabled", true);
	parent.fraCommand.imgKoushin.src="../images/Koushin_disable.gif";

	frmMeisai.submit();
}
//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	//parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
    parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKoushin.removeAttribute("disabled");
	parent.fraCommand.imgKoushin.src="../images/Koushin.gif";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	//parent.fraCommand.location.href="command.asp";
    parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKoushin.setAttribute("disabled", true);
	parent.fraCommand.imgKoushin.src="../images/Koushin_disable.gif";
}

-->
</SCRIPT>

<%
Const IDX_WORK_SESSIONID		 = 0	'SESSIONID
Const IDX_WORK_CREATEDATE		 = 1	'作成日時
Const IDX_WORK_KOGUCHISHIIRECD   = 2	'小口仕入先CD
Const IDX_WORK_KOGUCHISHIIRENM   = 3	'小口仕入先名称
Const IDX_WORK_KIGYOCD			 = 4	'企業CD
Const IDX_WORK_KIGYOSYOKUZAICD	 = 5	'企業食材CD
Const IDX_WORK_KIGYOSYOKUZAINM	 = 6	'企業食材名称
Const IDX_WORK_GYOUSYACD		 = 7	'業者CD
Const IDX_WORK_GYOUSYASYOKUZAICD = 8	'業者食材CD
Const IDX_WORK_GYOUSYASYOKUZAINM = 9	'業者食材名称
Const IDX_WORK_KIKAKU			 = 10	'規格
Const IDX_WORK_HACCHUTANI		 = 11	'発注単位
Const IDX_WORK_IRISU			 = 12	'発注入数
Const IDX_WORK_ENDDATE			 = 13	'設定区分

Dim agvalTblData()		'検索結果データ
Dim agintRcdNum			'レコードナンバー
Dim agintRcdCnt			'検索データ総数
Dim agintResultFlg      '検索結果フラグ
Dim agstrSQL			'SQL文
Dim agRecCnt

Dim agintKensakuHoko	'検索方向
Dim aglngKigyoCd		'企業CD
Dim agstrUserId			'ﾕｰｻﾞｰID
	
Dim agintHyojiKensu		'表示件数
Dim agintDaibunrui		'大分類CD
Dim agintKoguchiShiire	'小口仕入先CD
Dim agintHacchutani		'発注単位
Dim agintShokuzaiCD_F	'食材CD：開始 → 追加
Dim agintShokuzaiCD_T	'食材CD：終了 → 追加
Dim agintShokuzaiNM		'食材名 → 追加
Dim agintPhase			'フェイズ(0:全件 1:選択分 2：未選択)

DIm agintSetteiKoguchiCD '設定小口仕入先CD（検索条件）
DIm agstrSetteiKoguchiNM '設定小口仕入先名称
	
Dim agstrSysDate		'システム日付
Dim agstrSessionID		'セッションID
Dim agintBtnAllFlg		'全件ボタンフラグ	

Dim agintDispExpire		'表示条件区分 (0:全て表示 1:設定済み食材分の表示 2:未設定食材分の表示)
Dim agstrTaisyoDate		'対象日付(食材更新登録日)

Dim agstrHacchutaniDataTbl()	'発注単位保存配列
Dim agintHacchutaniDataCnt		'発注単位保存配列・件数
Dim agblnResultFlg_H			'発注単位検索結果フラグ
Dim agstrKoguchiShiiresakiDataTbl()	'小口仕入先保存配列
Dim agintKoguchiShiiresakiDataCnt	'小口仕入先保存配列・件数
Dim agblnResultFlg_KS				'小口仕入先検索結果フラグ

Dim agintError				'エラー処理コード
Dim agstrROWCOLOR()			'行の色

Dim apButuryuCenterSiiresakiCD	'物流センター仕入先コード Rev 11.6.18 add

	'メイン
	call Main
	'データベース接続解除
	Call cfCloseDatabase

Sub Main()
'************************************************************************
'*  関数名      : Sub Main()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2011/04/12 Ver 001 版数を001とする  by 高木
'*              : 2011/06/18 Rev 11.6.18 レスポンス改善  by 土井
'************************************************************************
Dim xMsg

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾃﾞﾊﾞｯｸﾞ
	call csOutputLogTxt(err.number, "処理開始", CON_DEBUG,"gmfh80")

	'DB接続
	call cfConnectDatabase	
	'ﾃﾞﾊﾞｯｸﾞ
	call csOutputLogTxt(err.number, "DB接続:" & err.Description, CON_DEBUG,"gmfh80")
	
	'Rev 11.6.18 add
	'■物流センター仕入先CD取得
	if Not (afGetButuryuCenterSiiresakiCD()) then
		call csOutputLogTxt(err.number, "afGetButuryuCenterSiiresakiCD:" & err.Description, "Error","gmfh80")
		call asMsgHTML("物流センター関連付けが行われていません","")
		exit sub
	end if	

	'■小口仕入先データ取得
	if Not (afGetKoguchiShiiresaki()) then
		call csOutputLogTxt(err.number, "afGetKoguchiShiiresaki:" & err.Description, "Error","gmfh80")
		call asMsgHTML("データ取得に失敗しました","")
		exit sub
	end if

	'■発注単位データ取得
	if Not (afGetHacchutani()) then
		call csOutputLogTxt(err.number, "afGetHacchutani:" & err.Description, "Error","gmfh80")
		call asMsgHTML("処理がタイムアウトになりました<br>時間をおいて再度実行してください","")
		exit sub
	end if
	
	'■変数セット
	'--- ﾕｰｻﾞｰID
	agstrUserId  = Request("hidUserId")
	'--- 企業コード							
	aglngKigyoCd = Request("hidKigyoCd")
	'--- 表示件数						
	agintHyojiKensu = Request("selKensu")

	'--- 大分類コード
	agintDaibunrui  = afNoSelectSet(Request("selDaibunrui"))					
	
	'--- 小口仕入先コード
	agintKoguchiShiire	= afNoSelectSet(Request("selKoguchiShiiresaki"))
	
	'--- 食材更新登録日
	agstrTaisyoDate = request("Taisyo_Year") & "/" & right("00" & cstr(request("Taisyo_Month")),2) & "/" & right("00" & cstr(request("Taisyo_Day")),2) & " " & "00:00:00"
	'--- 食材CD：開始
	agintShokuzaiCD_F  = trim(Request("txtShokuzaiCD_F"))
	'--- 食材CD：終了
	agintShokuzaiCD_T  = trim(Request("txtShokuzaiCD_T"))
	'--- 食材名
	agintShokuzaiNM  = trim(Request("txtShokuzaiNM"))			 
	
	'--- 表示条件(0:全て 1:設定済み分 2:未設定分)
	agintDispExpire = request("rdoDispExpire")					
	If agintDispExpire = "1" Then
		agintDispExpire = 1
	ElseIf agintDispExpire = "2" Then
		agintDispExpire = 2
	Else
		agintDispExpire = 0
	End If
	
	'--- 設定小口仕入先CD/名称
	if Request("selSetteiKoguchiShiiresaki") = empty then
		agintSetteiKoguchiCD = Request("hidSetteiKoguchiCD")
	else
		agintSetteiKoguchiCD = Request("selSetteiKoguchiShiiresaki")
	end if
	call afGetSetteiKoguchiShiireNM
	
	'--- フェイズ(0:全件 1:選択分 2：未選択)
	agintPhase = Request("hidPhase")
	
	'--- 検索方向
	if Request("hidKensakuHoukou") = empty then
		agintKensakuHoko = 0
	else
		agintKensakuHoko = Request("hidKensakuHoukou")
	end if
	agintRcdNum	= cint(Request("hidRcdNumber"))

	agstrSessionID	= Request("hidSessionID")				'セッションID
	agstrSysDate	= Request("hidSysDate")					'作成日付
	agintBtnAllFlg  = Request("hidBtnAllFlg")				'全件ボタンフラグ

	'■初期表示：ワークにデータ作成
	if Request("hidFirstFlg") = "0" then
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "初期表示" & err.Description, CON_DEBUG,"gmfh80")
		if not (afCreateWkData()) then 	exit sub
		agintBtnAllFlg  = Request("hidPhase")				'全件ボタンフラグ
	end if
	
	select case Request("hidUpFlg")
	
		case "0"	'--- 初期表示・前へ、次へボタンで更新なし
			'ﾃﾞﾊﾞｯｸﾞ
			call csOutputLogTxt(err.number, "データ取得:afGetData", CON_DEBUG,"gmfh80")
			'明細表示
			call afGetData
	
		case "1"	'--- 前へ・次へボタンで更新あり
			'ﾃﾞﾊﾞｯｸﾞ
			call csOutputLogTxt(err.number, "WKデータ更新:afWkUpdate", CON_DEBUG,"gmfh80")
			'①WKデータ更新
			if not (afWkUpdate(0)) then exit sub
			'②明細表示
			call afGetData
			

		case "2"	'--- 更新ボタン
			'ﾃﾞﾊﾞｯｸﾞ
			call csOutputLogTxt(err.number, "WKデータ更新:afWkUpdate", CON_DEBUG,"gmfh80")
			'①WKデータ更新
			if not (afWkUpdate(1)) then exit sub
			'ﾃﾞﾊﾞｯｸﾞ
			call csOutputLogTxt(err.number, "データ更新:afUpdate", CON_DEBUG,"gmfh80")
			'②マスタにデータ更新
			if not (afUpdate()) then exit sub
			'③更新終了のHTML表示
			call asMsgHTML("更新が終了しました","")

	
		case "3"	'--- 更新後、検索実行
			'ﾃﾞﾊﾞｯｸﾞ
			call csOutputLogTxt(err.number, "WKデータ更新:afWkUpdate", CON_DEBUG,"gmfh80")
			'①WKデータ更新
			if not (afWkUpdate(1)) then exit sub
			'ﾃﾞﾊﾞｯｸﾞ
			call csOutputLogTxt(err.number, "データ更新:afUpdate", CON_DEBUG,"gmfh80")
			'②マスタにデータ更新
			if not (afUpdate()) then exit sub
			'③検索実行
			call asMsgHTML("","")

	end select

end sub


Function afGetHacchutani()
'************************************************************************
'*  関数名      : Function afGetHacchutani()
'*  版数        : 001
'*  機能概要    : 発注単位のデータ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2011/04/13 Ver 001 版数を001とする  by 高木
'************************************************************************

	afGetHacchutani = false
	
	agstrSql = ""
	agstrSql = agstrSql & " SELECT M_業者企業食材.発注単位, M_単位.単位名称"
	agstrSql = agstrSql & " FROM M_業者企業食材"
	agstrSql = agstrSql & " LEFT OUTER JOIN"
	agstrSql = agstrSql & " M_単位 ON M_業者企業食材.発注単位 = M_単位.単位CD"
	agstrSql = agstrSql & " WHERE (M_業者企業食材.企業CD = " & Session("Wk_ComCD") & ")" 
	agstrSql = agstrSql & "   AND (M_業者企業食材.業者CD IN"
	agstrSql = agstrSql & "        (SELECT   仕入先CD FROM M_物流ｾﾝﾀｰ営業所店舗関連" 
	agstrSql = agstrSql & "         WHERE (企業CD = " & Session("Wk_ComCD") & ") GROUP BY 仕入先CD ))"
	agstrSql = agstrSql & " GROUP BY M_業者企業食材.発注単位, M_単位.単位名称"
		
	agblnResultFlg_H = cfMkArraySearchData(agstrSql,agintHacchutaniDataCnt,agstrHacchutaniDataTbl,false)
	select case agblnResultFlg_H
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		case SQL_SUCCESS
	end select

	afGetHacchutani = true
End Function


Function afGetKoguchiShiiresaki()
'************************************************************************
'*  関数名      : Function afGetKoguchiShiiresaki()
'*  版数        : 001
'*  機能概要    : 検索条件の小口仕入先データ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2011/04/08 Ver 001 版数を001とする  by 高木
'************************************************************************

	afGetKoguchiShiiresaki = False
	
	agstrSql = "SELECT 小口仕入先CD,小口仕入先名称 FROM M_小口仕入先 WHERE 企業CD = " & Session("Wk_ComCD") & " ORDER BY 企業CD,小口仕入先CD"
	
	agblnResultFlg_KS = cfMkArraySearchData(agstrSql,agintKoguchiShiiresakiDataCnt,agstrKoguchiShiiresakiDataTbl,false)
	select case agblnResultFlg_KS
		case SQL_NG
		'エラー
			agintError = 99
''			exit function
		case SQL_DATA_NONE
		case SQL_SUCCESS		
	end select

	afGetKoguchiShiiresaki = True
End Function


Function afGetButuryuCenterSiiresakiCD()
'************************************************************************
'*  関数名      : Function afGetButuryuCenterSiiresakiCD()
'*  版数        : 001
'*  機能概要    : 物流センター仕入先コード取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2011/06/18 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xTmp
Dim xCnt
Dim xResult

	afGetButuryuCenterSiiresakiCD = False
	
	agstrSql = "SELECT 仕入先CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 企業CD = " & Session("Wk_ComCD") & " GROUP BY 仕入先CD"
	
	xResult = cfGetSearchData(agstrSql,apButuryuCenterSiiresakiCD,false)
	select case xResult
		case SQL_NG, SQL_DATA_NONE
		'エラー
			agintError = 99
			exit function
		case SQL_SUCCESS		
	end select

	afGetButuryuCenterSiiresakiCD = True
End Function


Function afGetSetteiKoguchiShiireNM()
'************************************************************************
'*  関数名      : Function afGetSetteiKoguchiShiireNM()
'*  版数        : 001
'*  機能概要    : 検索条件の設定小口仕入先名称取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2011/04/18 Ver 001 版数を001とする  by 高木
'************************************************************************

Dim xFlg 

	afGetSetteiKoguchiShiireNM = false
	
	agstrSql = ""
	agstrSql = agstrSql & " SELECT 小口仕入先名称 FROM M_小口仕入先"
	agstrSql = agstrSql & " WHERE 企業CD = " & Session("Wk_ComCD")
	agstrSql = agstrSql &   " AND 小口仕入先CD = " & agintSetteiKoguchiCD
	agstrSql = agstrSql & " ORDER BY 企業CD,小口仕入先CD"
	
	xFlg = cfGetSearchData(agstrSql,agstrSetteiKoguchiNM,false)
	select case xFlg
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		case SQL_DATA_NONE
		case SQL_SUCCESS		
	end select

	afGetSetteiKoguchiShiireNM = true
End Function


Sub asEditHTML()
'************************************************************************
'*  関数名      : Sub asEditHTML()
'*  版数        : 001
'*  機能概要    : 明細表示HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2011/04/12 Ver 001 版数を001とする  by 高木
'************************************************************************
Dim xstrSystemDate		'システム年月日
Dim xstrOnloadAction	'ロード時処理
Dim xPage				'現在ページ
Dim xPageMax			'総ページ数
Dim xVisibleBtnPrev		'前のデータ可視スタイル
Dim xVisibleBtnNext		'次のデータ可視スタイル
Dim xIdx				'一時INDEX
Dim xCount				'一時INDEX
Dim xBgColor
Dim xSetteiName
Dim xSetteiChecked
Dim xSetteiValue
	'システム年月日
	xstrSystemDate = Format(now,"yyyy/mm/dd")
	'ロード時処理
	If agRecCnt=-1 Then
		xstrOnloadAction = "CommandRedrawOK();"
	Else
		xstrOnloadAction = "CommandRedrawOK();frmMeisai.chkSettei0.focus();"
	End If
	' 現在ページ
	xPage = agintRcdNum/CInt(agintHyojiKensu)+1
	' 総ページ数
	xPageMax = (agintRcdCnt + CInt(agintHyojiKensu) - 1) \ CInt(agintHyojiKensu)
	If agintResultFlg=BUTTON_NEXT Or agintResultFlg=BUTTON_NONE Then
		xVisibleBtnPrev = "hidden"
	Else
		xVisibleBtnPrev = "visible"
	End If
	If agintResultFlg=BUTTON_BACK Or agintResultFlg=BUTTON_NONE Then
		xVisibleBtnNext = "hidden"
	Else
		xVisibleBtnNext = "visible"
	End If
	
	'ﾃﾞﾊﾞｯｸﾞ
	call csOutputLogTxt(err.number, "明細表示:asEditHTML", CON_DEBUG,"gmfh80")

%>
<script language="JavaScript">
<!--
//全選択・全選択解除
function afSetteiChecked(check)
{
<%
	For xCount = 0 To agRecCnt
%>	
		document.frmMeisai.chkSettei<%=xCount%>.checked = check;
		afchangeBgColor(idTrMeisai<%=xCount%>,document.frmMeisai.chkSettei<%=xCount%>,<%=afGetSetteizumiCHK(agvalTblData(IDX_WORK_KIGYOSYOKUZAICD,xCount),agintSetteiKoguchiCD)%>);
<% 
	Next
%>
}
//更新前チェック処理 Rev 11.6.18 add
function afUpdChk()
{
	if (parent.fraMeisai.afNumChk()==false) {
		return false;
	}
	return true;
}
//指定ページへ
function MovePage(xNum)
{
	frmMeisai.hidKensakuHoukou.value=1;
	frmMeisai.hidPhase.value=<% = agintPhase %>;
	frmMeisai.hidRcdNumber.value=<% = agintHyojiKensu%> * (xNum - 2);
	frmMeisai.submit();
}
//前のデータ
function moveBefore() {
	frmMeisai.hidKensakuHoukou.value=2;
	frmMeisai.submit();
}
//次のデータ
function moveAfter() {
	frmMeisai.hidKensakuHoukou.value=1;
	frmMeisai.submit();
}
//選択分／未選択
function changeSelect() {
	afBtnSet();
}
//全件
function changeAll() {
	frmMeisai.hidPhase.value=<%= agintBtnAllFlg %>;
	frmMeisai.hidKensakuHoukou.value=0;
	frmMeisai.hidRcdNumber.value=0;
	frmMeisai.submit();
}
//入力リセット
function afClickReset()
{
<%
	For xCount = 0 To agRecCnt
%>	
		afchangeBgColor(idTrMeisai<%=xCount%>,document.frmMeisai.chkSettei<%=xCount%>,<%=afGetSetteizumiCHK(agvalTblData(IDX_WORK_KIGYOSYOKUZAICD,xCount),agintSetteiKoguchiCD)%>);
<% 
	Next
%>
}
//変更有無設定用
function setChanged() {
	frmMeisai.hidUpFlg.value=1;
	parent.fraKensaku.document.frmKensaku.hidUpFlg.value=1;
}
//行の色変更
function afchangeBgColor(tr,chk,xFlg) 
{
	if ( xFlg == <%=SQL_SUCCESS%>){
		if (chk.checked){
			tr.bgColor="Khaki"
		}else{
			tr.bgColor="<%=MASTER_TABLE_FIELD%>"
		}
	}else{
		tr.bgColor="<%=MASTER_TABLE_FIELD%>"
	}
}
//数字チェック	Rev 11.6.18 add
<%
	call csFuncIsNumeric2
%>
function afNumChk(){
<% 
	For xIdx = 0 to agRecCnt
%>		
		if (document.frmMeisai.selHacchuirisu<%=xIdx%>.value < 0) {
			alert("正数を入力してください");
			frmMeisai.selHacchuirisu<%=xIdx%>.focus();
			return false;				
		}
		if (csFuncIsNumeric2(document.frmMeisai.selHacchuirisu<%=xIdx%>,5,2)==false) {
			return false;
		}
<% 
	Next
%>	
	return true;
}
-->
</script>
<body onload="<% =xstrOnloadAction %>">
	<center>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	
	<!--■小口仕入先・更新ボタン-->
	<table WIDTH="1000px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td WIDTH="50%" align="left">
			<table width="100%" BORDER="1" CELLSPACING="1" CELLPADDING="0">
			<tr>
				<table width="100%" BORDER="1" CELLSPACING="1" CELLPADDING="0"
				 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
				 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
				 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="40%" HEIGHT="20px" align="center" nowrap>
					<font color="white">設定小口仕入先</font>
				</td>
				<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
					<%=agstrSetteiKoguchiNM%>
				</td>
				</table>
			</tr>			
		</td>
		<td width="50%" align="right">
			<input type="button" value="更 新" name="btnUpdate" style="WIDTH: 100px; HEIGHT:25px; background-color:#FF82AB; color:#363636; font-weight:bold; font-size=14; "
			 onclick="afUpdateMsg();" >
		</td>
	</tr>
	</table>
	<br>
	
	<!--■ボタン・件数部-->
	<table WIDTH="1000px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<!--■全選択・全選択解除-->
		<td WIDTH="24%" ALIGN="left">
			<table CELLSPACING="0" CELLPADDING="1">
			<tr>
				<td>
					<!--■全選択 -->
					<input type="button" name="btnAllCheck" value="全選択" style="width: 75px"
					 onclick="afSetteiChecked(true); setChanged();">
				</td>
				<td>
					<!--■全選択解除-->
					<input type="button" name="btnAllUncheck" value="全選択解除" style="width: 75px"
					 onclick="afSetteiChecked(false); setChanged();">
				</td>
			</tr>
			</table>			
		</td>
		<!--■前のデータ・件数など・次のデータ-->
		<td WIDTH="52%" ALIGN="center">
			<table width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="1">
			<tr>
				<td width="20%" align="right">
					<input type="button" value="前のデータ" name="btnBefore"
					 onclick="if(afUpdChk()){moveBefore();}" style="WIDTH: 75px; visibility:<% =xVisibleBtnPrev %>">
				</td>
				<td width="60%"  height="22px" align="center">
					<table width="100%" BORDER="1" CELLSPACING="0" CELLPADDING="1"
					 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
					 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
					 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
					<tr>
						<td ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>" nowrap>
							<font color="white">
								件数：<strong><% =agintRcdCnt %></strong>件（
								<select size="1" name="selPage" onchange="if(afUpdChk()){MovePage(this.value);}else{this.value=<%=xPage%>;}" style="WIDTH: 45px">
<%
For xIdx = 1 To xPageMax
	Response.Write vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab
	If xIdx = xPage Then
		Response.Write "<option value=" & xIdx & " selected>" & xIdx & "</option>" & vbCRLF
	Else
		Response.Write "<option value=" & xIdx & ">" & xIdx & "</option>" & vbCRLF
	End If
Next
%>								</select>
								 / <% = xPageMax %>ページ）
							</font>
						</td>
					</tr>
					</table>
				</td>
				<td width="20%" align="left">
					<input type="button" value="次のデータ" name="btnAfter"
					 onclick="if(afUpdChk()){moveAfter();}" style="WIDTH: 75px; visibility:<% =xVisibleBtnNext %>">
				</td>
			</tr>
			</table>
		</td>
		<!--■選択分/未選択分・全件・入力リセット-->
		<td WIDTH="24%" ALIGN="right">
			<table CELLSPACING="0" CELLPADDING="1">
			<tr>
				<td>
					<!-- 選択分／未選択 -->
					<input type="button" name="btnSentaku" value="<% =Request("hidBtnMode") %>" style="width: 75px"
					 onclick="changeSelect();">
				</td>
				<td>
					<!-- 全件 -->
					<input type="button" name="btnSentaku" value="全件" style="width: 75px"
					 onclick="changeAll();">
				</td>
				<td>
					<input type="button" value="入力リセット" name="btnreset" style="width: 75px" onclick="frmMeisai.reset(); afClickReset();">
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	
	<!--見出し・明細部-->
	<table width="1000px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" 
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr HEIGHT="20px" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		<td WIDTH="5%" ALIGN="center"><font color="white">設定</font></td>
		<td WIDTH="12%" ALIGN="center"><font color="white">食材コード</font></td>
		<td WIDTH="30%" ALIGN="center"><font color="white">食材名</font></td>
		<td WIDTH="15%" ALIGN="center"><font color="white">規格</font></td>
		<td WIDTH="10%" ALIGN="center"><font color="white">発注単位</font></td>
		<td WIDTH="5%" ALIGN="center"><font color="white">発注入数</font></td>
		<td WIDTH="23%" ALIGN="center"><font color="white">小口仕入先名</font></td>
	</tr>
<%
	'取得レコード分のHTML出力
	For xIdx = 0 To agRecCnt
		
		'--- 設定/行の色
		xSetteiName = "chkSettei" & xIdx
		If agvalTblData(IDX_WORK_ENDDATE,xIdx) = "0" Then
			xSetteiChecked = ""
			xBgColor = MASTER_TABLE_FIELD
			xSetteiValue = ""
		Else
			xSetteiChecked = " checked"
			xSetteiValue = "1"
			if afGetSetteizumiCHK(agvalTblData(IDX_WORK_KIGYOSYOKUZAICD,xIdx),agintSetteiKoguchiCD) = SQL_SUCCESS then
				xBgColor = "Khaki"
			else
				xBgColor = MASTER_TABLE_FIELD
			end if
		End If
		
%>	<tr HEIGHT="23px" BGCOLOR="<% = xBgColor %>" id="idTrMeisai<%=xIdx%>">
		<!--■設定-->
		<td align="center">
			<INPUT type="checkbox" name="<% =xSetteiName %>" value="1" onclick="setChanged();
				afchangeBgColor(idTrMeisai<%=xIdx%>,<% =xSetteiName %>,<%=afGetSetteizumiCHK(agvalTblData(IDX_WORK_KIGYOSYOKUZAICD,xIdx),agintSetteiKoguchiCD)%>);"
				<% =xSetteiChecked %>>
			<INPUT type="hidden" name="hidSettei<%=xIdx%>" value="<% =xSetteiValue%>">
		</td>
		<!--■食材コード-->
		<td align="right">
			<% = agvalTblData(IDX_WORK_KIGYOSYOKUZAICD,xIdx) %>
			<INPUT type="hidden" name="hidShokuzaiCd<%=xIdx%>" value="<% = agvalTblData(IDX_WORK_KIGYOSYOKUZAICD,xIdx) %>">
		</td>
		<!--■食材名-->
		<td align="left">
			<% = cfSetSpace(agvalTblData(IDX_WORK_KIGYOSYOKUZAINM,xIdx)) %>
		</td>
		<!--■規格-->
		<td align="left">
			<% = cfSetSpace(agvalTblData(IDX_WORK_KIKAKU,xIdx)) %>
		</td>
		<!--■発注単位-->
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px">
			<select name="selHacchutani<%=xIdx %>"style="WIDTH:100px" onchange="frmMeisai.hidUpFlg.value=1;">
				<%call csMakeList(agstrHacchutaniDataTbl,0,1,agvalTblData(IDX_WORK_HACCHUTANI,xIdx),false,agintHacchutaniDataCnt)%>
			</select>
		</td>
		<!--■発注入数 Rev 11.6.18 add-->
		<td align="right">
			<input type="text" name="selHacchuirisu<%=xIdx %>" style="ime-mode:disabled;HEIGHT: 20px; WIDTH: 100px;text-align:right"
					value="<% = cfSetSpace(agvalTblData(IDX_WORK_IRISU,xIdx)) %>" onchange="frmMeisai.hidUpFlg.value=1;" maxlength=8>
		</td>
		<!--■小口仕入先名-->
		<td align="left">
			<% = cfSetSpace(agvalTblData(IDX_WORK_KOGUCHISHIIRENM,xIdx)) %>
		</td>
	</tr>
<%
	Next
%>
	</table>
	
	<INPUT type="hidden" name="hidKigyoCd" value=<% = aglngKigyoCd %>>					<!--企業CD-->
	<INPUT type="hidden" name="hidUserId"  value=<% = agstrUserId %>>					<!--ﾕｰｻﾞｰID-->
	
	<INPUT type="hidden" name="selKensu"		value=<% = agintHyojiKensu %>>			<!--表示件数-->
	<INPUT type="hidden" name="selDaibunrui"	value=<% = agintDaibunrui %>>			<!--大分類CD-->	
	
	<INPUT type="hidden" name="hidPhase"		 value=<%= agintPhase %>>				<!--ﾌｪｲｽﾞ-->
	<INPUT type="hidden" name="hidKensakuHoukou" value=<%=agintKensakuHoko%>>			<!--検索方向-->
	<INPUT type="hidden" name="hidRcdNumber"	 value=<%= agintRcdNum %>>				<!--開始ﾚｺｰﾄﾞ位置-->
	<INPUT type="hidden" name="hidUpFlg"		 value=0>								<!--更新ﾌﾗｸﾞ-->
	<INPUT type="hidden" name="hidMeisaiCnt"	 value=<%= agRecCnt %>>					<!--明細件数-->
	<INPUT type="hidden" name="hidBtnMode"		 value=<%= Request("hidBtnMode")%>>		<!--ﾎﾞﾀﾝﾓｰﾄﾞ-->
	
	<INPUT type="hidden" name="hidSessionID" value=<%= agstrSessionID %>>				<!--ｾｯｼｮﾝID-->
	<INPUT type="hidden" name="hidSysDate"	 value="<%= agstrSysDate %>">				<!--作成日付-->
	<INPUT type="hidden" name="hidBtnAllFlg" value="<%= agintBtnAllFlg %>">				<!--全件ボタン-->
	
	<INPUT type="hidden" name="hidSetteiKoguchiCD"	value=<% = agintSetteiKoguchiCD %>>	<!--設定小口仕入先CD-->

	</form>
	</center>
</body>
</html>
<%
end sub


Function afGetSetteizumiCHK(pKigyoSyokuzaiCD,pSetteiKoguchiCD)
'************************************************************************
'*  関数名      : Function afGetSetteizumiCHK()
'*  版数        : 001
'*  機能概要    : 関連付け設定済みのデータかを確認
'*  引数        : pKigyoSyokuzaiCD:企業食材コード
'*  　　        : 、agintSetteiKoguchiCD:今回設定小口仕入先
'*  戻り値      : True:設定データあり、False:設定データなし
'*  備考        :
'*  更新履歴    : 2011/04/18 Ver 001 版数を001とする  by 高木
'************************************************************************

Dim xFlg
Dim xKoguchiShiiresakiCD

	afGetSetteizumiCHK = SQL_DATA_NONE
	
	agstrSql = ""
	agstrSql = agstrSql & " SELECT 小口仕入先CD FROM WM_小口仕入先商品関連付け"
	agstrSql = agstrSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	agstrSql = agstrSql &   " AND 作成日時 = '" & agstrSysDate & "'"
	agstrSql = agstrSql &	" AND 企業CD = " & Session("Wk_ComCD")
	agstrSql = agstrSql &   " AND 企業食材CD = '" & pKigyoSyokuzaiCD & "'"
	agstrSql = agstrSql &   " AND (小口仕入先CD <> " & pSetteiKoguchiCD
	agstrSql = agstrSql &    " OR 小口仕入先名称 <> '" & agstrSetteiKoguchiNM & "')"
	agstrSql = agstrSql & " ORDER BY 企業CD,小口仕入先CD"
	
	xFlg = cfGetSearchData(agstrSql,xKoguchiShiiresakiCD,false)
	select case xFlg
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		case SQL_DATA_NONE
		case SQL_SUCCESS		
	end select

	afGetSetteizumiCHK = xFlg

End Function


Function afCreateWkData()
'************************************************************************
'*  関数名      : Function afCreateWkData()
'*  版数        : 001
'*  機能概要    : マスタよりデータ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2011/04/12 Ver 001 版数を001とする  by 高木
'*              : 2011/06/18 Rev 11.6.18 レスポンス改善＆発注入数追加  by 土井
'************************************************************************
Dim xSql
Dim xCnt

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	'ﾃﾞﾊﾞｯｸﾞ
	call csOutputLogTxt(err.number, "WK作成:afCreateWkData", CON_DEBUG,"gmfh80")
	
	afCreateWkData=false
	
	objConn.Begintrans
	
	'■DELETE
	xSql = ""
	xSql = xSql & " DELETE FROM WM_小口仕入先商品関連付け"
	xSql = xSql & " FROM WM_小口仕入先商品関連付け"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql &   " AND 作成日時 = '" & agstrSysDate & "'"

	objconn.execute xSql
	
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afCreateWkData(DELETE):" & err.Description, "Error","gmfh80")
		call asMsgHTML("更新に失敗しました","")
		exit function
	end if
	
	'■INSERT
	xSql = ""
	xSql = xSql & " INSERT INTO WM_小口仕入先商品関連付け (" 
	xSql = xSql & " SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",小口仕入先CD"
	xSql = xSql & ",小口仕入先名称"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",企業食材CD"
	xSql = xSql & ",企業食材名称"
	xSql = xSql & ",業者CD"
	xSql = xSql & ",業者食材CD"
	xSql = xSql & ",業者食材名称"
	xSql = xSql & ",規格"
	xSql = xSql & ",発注単位"
	xSql = xSql & ",発注入数"	'Rev 11.6.18 add
	xSql = xSql & ",設定区分)"
	'SELECT
	xSql = xSql & " SELECT" 
	xSql = xSql & " '" & agstrSessionID & "'"
	xSql = xSql & ",'" & agstrSysDate & "'"
	xSql = xSql & ",M_小口仕入先商品関連付け.小口仕入先CD"
	xSql = xSql & ",M_小口仕入先.小口仕入先名称"
	xSql = xSql & ",M_業者企業食材.企業CD"
	xSql = xSql & ",M_業者企業食材.企業食材CD"
	xSql = xSql & ",M_業者企業食材.企業食材名称"
	xSql = xSql & ",M_業者企業食材.業者CD"
	xSql = xSql & ",M_業者企業食材.業者食材CD"
	xSql = xSql & ",M_業者企業食材.業者食材名称"
	xSql = xSql & ",M_業者企業食材.規格"
	xSql = xSql & ",CASE WHEN M_小口仕入先商品関連付け.発注単位 IS NULL THEN M_業者企業食材.発注単位 ELSE M_小口仕入先商品関連付け.発注単位 END"
	xSql = xSql & ",ISNULL(M_小口仕入先商品関連付け.発注入数,1)"	'Rev 11.6.18 add
	xSql = xSql & ",CASE WHEN M_小口仕入先商品関連付け.小口仕入先CD = " & agintSetteiKoguchiCD & " THEN 1 ELSE 0 END"
	'--- From
	xSql = xSql & " FROM M_業者企業食材"
	xSql = xSql & " INNER JOIN M_企業食材 ON M_業者企業食材.企業CD = M_企業食材.企業CD"
	xSql = xSql &		" AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD"
	xSql = xSql &		" AND M_業者企業食材.食材ID = M_企業食材.旧食材ID"
	xSql = xSql & " LEFT JOIN M_小口仕入先商品関連付け ON M_業者企業食材.業者食材CD = M_小口仕入先商品関連付け.業者食材CD"
	xSql = xSql &		" AND M_業者企業食材.業者CD = M_小口仕入先商品関連付け.業者CD"
	xSql = xSql &		" AND M_業者企業食材.企業食材CD = M_小口仕入先商品関連付け.企業食材CD"
	xSql = xSql &		" AND M_業者企業食材.企業CD = M_小口仕入先商品関連付け.企業CD"
	xSql = xSql & " LEFT JOIN M_小口仕入先 ON M_小口仕入先商品関連付け.企業CD = M_小口仕入先.企業CD"
	xSql = xSql &		" AND M_小口仕入先商品関連付け.小口仕入先CD = M_小口仕入先.小口仕入先CD"
	
	xSql = xSql & "	WHERE M_業者企業食材.企業CD = " & aglngKigyoCd & ""

	xSql = xSql &	" AND M_業者企業食材.業者CD =" 
	'Rev 11.6.18 edit
	'xSql = xSql &		" (SELECT   仕入先CD FROM M_物流ｾﾝﾀｰ営業所店舗関連" 
	'xSql = xSql &		"  WHERE (企業CD = " & aglngKigyoCd & ") GROUP BY 仕入先CD ))"
	xSql = xSql &	apButuryuCenterSiiresakiCD	

	'■条件：大分類
	if agintDaibunrui <> 0 then
		xSql = xSql & "	AND (M_業者企業食材.大分類CD = " & agintDaibunrui &")"
	end if
	
	'■条件：食材更新登録日
	if Left(agstrTaisyoDate,1) <> "0" then
		xSql = xSql & " AND ISNULL(M_業者企業食材.企業反映日付,'9999/99/99 99:99:99') >= '" & agstrTaisyoDate & "'"
	end if
 
 	
	'■条件：食材コード(From)
	if agintShokuzaiCD_F<>"" then
		xSql = xSql & " AND	(M_業者企業食材.企業食材CD >='" & agintShokuzaiCD_F & "')"
	end if
	'■条件：食材コード(To)
	if agintShokuzaiCD_T <> "" then
		xSql = xSql & " AND (M_業者企業食材.企業食材CD <='" & agintShokuzaiCD_T & "')"
	end if

	'■条件：食材名称
	if agintShokuzaiNM <> "" then
		xSql = xSql & " AND (M_業者企業食材.企業食材名称 Like '%" & agintShokuzaiNM & "%')"
	end if
	
	'■条件：表示条件
	select case agintDispExpire
		case 1		'--- 設定済み食材分
			xSql = xSql & "	AND (M_小口仕入先商品関連付け.小口仕入先CD IS NOT NULL)"
			
			'■条件：小口仕入先
			if agintKoguchiShiire <> 0 then
				xSql = xSql & "	AND (M_小口仕入先商品関連付け.小口仕入先CD = " & agintKoguchiShiire & ")"
			end if
		case 2		'--- 未設定食材分
			xSql = xSql & "	AND (M_小口仕入先商品関連付け.小口仕入先CD IS NULL)"
		case else	'--- 全て
			'■条件：小口仕入先
			if agintKoguchiShiire <> 0 then
				xSql = xSql & "	AND ((M_小口仕入先商品関連付け.小口仕入先CD = " & agintKoguchiShiire & ")"
				xSql = xSql &	     " OR (M_小口仕入先商品関連付け.小口仕入先CD IS NULL))"
			end if
	end select
	
	'Rev 11.6.18 edit
	xSql = xSql & " GROUP BY"
	xSql = xSql & " M_小口仕入先商品関連付け.小口仕入先CD"
	xSql = xSql & ",M_小口仕入先.小口仕入先名称"
	xSql = xSql & ",M_業者企業食材.企業CD"
	xSql = xSql & ",M_業者企業食材.企業食材CD"
	xSql = xSql & ",M_業者企業食材.企業食材名称"
	xSql = xSql & ",M_業者企業食材.業者CD"
	xSql = xSql & ",M_業者企業食材.業者食材CD"
	xSql = xSql & ",M_業者企業食材.業者食材名称"
	xSql = xSql & ",M_業者企業食材.規格"
	xSql = xSql & ",CASE WHEN M_小口仕入先商品関連付け.発注単位 IS NULL THEN M_業者企業食材.発注単位 ELSE M_小口仕入先商品関連付け.発注単位 END"
	xSql = xSql & ",ISNULL(M_小口仕入先商品関連付け.発注入数,1)"
	xSql = xSql & " HAVING"
	xSql = xSql &	" M_業者企業食材.企業食材CD NOT IN"
	xSql = xSql &		" (SELECT   企業食材CD FROM M_業者企業食材"
    xSql = xSql &		"  WHERE 企業CD = " & aglngKigyoCd & ""
    xSql = xSql &		   " AND M_業者企業食材.業者CD <>"
    'xSql = xSql &			    " (SELECT 仕入先CD FROM M_物流ｾﾝﾀｰ営業所店舗関連"
    'xSql = xSql &				 " WHERE (企業CD = " & aglngKigyoCd & ") GROUP BY 仕入先CD )))"
	xSql = xSql &	apButuryuCenterSiiresakiCD & ")"

	xCnt=0
	objconn.execute xSql,xCnt
	
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afCreateWkData(INSERT):" & err.Description, "Error","gmfh80")
		call asMsgHTML("データ取得に失敗しました","")
		exit function
	end if

	objConn.CommitTrans	
		
	if xCnt=0 then
		call asMsgHTML("検索データはありませんでした","")
		exit function
	end if

	afCreateWkData=true
	
End Function


Sub afGetData()
'************************************************************************
'*  関数名      : Sub afGetData()
'*  版数        : 001
'*  機能概要    : ワークのデータよりデータ取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2011/04/12 Ver 001 版数を001とする  by 高木
'*              : 2011/06/18 Rev 11.6.18 発注入数追加  by 土井
'************************************************************************

	'検索開始レコード位置設定 
	agintRcdCnt = 0
	
	select case agintPhase 'agintDispExpire
		case "1"	'--- 設定済み食材分／選択分
			agstrSQL = "SELECT SESSIONID, 作成日時, 小口仕入先CD, 小口仕入先名称, 企業CD, 企業食材CD, 企業食材名称"
			agstrSQL = agstrSQL & ", 業者CD, 業者食材CD, 業者食材名称, 規格, 発注単位, 発注入数, 設定区分"
			agstrSQL = agstrSQL & " FROM WM_小口仕入先商品関連付け WITH (NOLOCK)"
			agstrSQL = agstrSQL & " WHERE SESSIONID ='" & agstrSessionID & "'" 
			agstrSQL = agstrSQL &	" AND 作成日時 = '" & agstrSysDate & "'" 
			agstrSQL = agstrSQL &	" AND 企業CD = " & aglngKigyoCd 
			agstrSQL = agstrSQL &	" AND 設定区分 = 1"
			agstrSQL = agstrSQL & " ORDER BY 企業食材CD"

		case "2"	'--- 未設定食材分／未選択分
			agstrSQL = "SELECT SESSIONID, 作成日時, 小口仕入先CD, 小口仕入先名称, 企業CD, 企業食材CD, 企業食材名称"
			agstrSQL = agstrSQL & ", 業者CD, 業者食材CD, 業者食材名称, 規格, 発注単位, 発注入数, 設定区分"
			agstrSQL = agstrSQL & " FROM WM_小口仕入先商品関連付け WITH (NOLOCK)"
			agstrSQL = agstrSQL & " WHERE SESSIONID ='" & agstrSessionID & "'" 
			agstrSQL = agstrSQL &	" AND 作成日時 = '" & agstrSysDate & "'" 
			agstrSQL = agstrSQL &	" AND 企業CD = " & aglngKigyoCd 
			agstrSQL = agstrSQL &	" AND 設定区分 = 0"
			agstrSQL = agstrSQL & " ORDER BY 企業食材CD"

		case else	'--- 全て
			agstrSQL = "SELECT SESSIONID, 作成日時, 小口仕入先CD, 小口仕入先名称, 企業CD, 企業食材CD, 企業食材名称"
			agstrSQL = agstrSQL & ", 業者CD, 業者食材CD, 業者食材名称, 規格, 発注単位, 発注入数, 設定区分"
			agstrSQL = agstrSQL & " FROM WM_小口仕入先商品関連付け WITH (NOLOCK)"
			agstrSQL = agstrSQL & " WHERE SESSIONID ='" & agstrSessionID & "'" 
			agstrSQL = agstrSQL &	" AND 作成日時 = '" & agstrSysDate & "'" 
			agstrSQL = agstrSQL &	" AND 企業CD = " & aglngKigyoCd 
			agstrSQL = agstrSQL & " ORDER BY 企業食材CD"
	end select
	
	'■検索データの取得
	'--- cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(agstrSQL,agintKensakuHoko,agintHyojiKensu,agintRcdNum,agintRcdCnt,agvalTblData,false)
	
	select case agintResultFlg
		case SQL_DATA_NONE	'--- データ無し処理
			agRecCnt=-1
			call asEditHTML
	
		case SQL_DATA_DEL	'--- 他ユーザからのデータ削除時の処理
			call asMsgHTML("ユーザによりデータが削除されています。","検索をやり直してください。")

		case SQL_NG
			call csOutputLogTxt(err.number, err.Description, "Error","gmfh80")
			call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
			
		case else	'---- HTML文作成
			agRecCnt=ubound(agvalTblData,2)
			call asEditHTML
	end select
	
end sub


Function afWkUpdate(xFlg)
'************************************************************************
'*  関数名      : Function afWkUpdate()
'*  版数        : 001
'*  機能概要    : ワークテーブルに設定区分のﾁｪｯｸ/未ﾁｪｯｸを更新
'*  引数        : xFlg:処理フラグ（0:リスト操作時、1:更新処理時）
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2011/04/12 Ver 001 版数を001とする  by 高木
'*              : 2011/06/18 Rev 11.6.18 発注入数追加  by 土井
'************************************************************************
Dim xSql	
Dim xIdx
Dim xCnt
Dim xIrisu
Dim xData
Dim xCnt2

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afWkUpdate=false
	
	'■明細件数セット
	xCnt=cint(Request("hidMeisaiCnt"))
	if xCnt<0 then
		afWkUpdate=true
		exit function
	end if 
	
	objConn.Begintrans
	
	for xIdx=0 to xCnt
		
		xSql = ""
		xSql = xSql & "UPDATE WM_小口仕入先商品関連付け SET"

		'■設定区分がチェックされた食材を更新
		if (Request("chkSettei" & xIdx)="") then	'---＜未設定＞

			'--- 設定区分
			xSql = xSql & " 設定区分=0"
		
		else	'---＜設定＞
		
			'--- 設定区分
			xSql = xSql & " 設定区分=1"
			'--- 小口仕入先CD（更新処理の場合、更新）I
''			if xflg = 1 then
				xSql = xSql & ",小口仕入先CD = " & agintSetteiKoguchiCD 
''			end if
			'--- 発注単位
			xSql = xSql & ",発注単位 = " & Request("selHacchutani" & xIdx)
			'Rev 11.6.18 add
			if Request("selHacchuirisu" & xIdx) = "" then
				xIrisu = 1
			else
				xIrisu = Request("selHacchuirisu" & xIdx)
			end if
			xSql = xSql & ",発注入数 = " & xIrisu
		
		end if
		
		xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
		xSql = xSql &   " AND 作成日時 = '" & agstrSysDate & "'"
		xSql = xSql &   " AND 企業CD = " & aglngKigyoCd
		xSql = xSql &   " AND 企業食材CD = '" & Request("hidShokuzaiCd" & xIdx) & "'"
		
		objconn.execute xSql
		
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afWkUpdate:" & err.Description & "【SQL】" & xSql, "Error","gmfh80")
			call asMsgHTML("WK更新に失敗しました","")
			exit function
		end if
			
	next	
	
	objConn.CommitTrans
	
	afWkUpdate=true
	
End Function


Function afUpdate()
'************************************************************************
'*  関数名      : Function afUpdate()
'*  版数        : 001
'*  機能概要    : 更新処理
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2011/04/12 Ver 001 版数を001とする  by 高木
'*              : 2011/06/18 Rev 11.6.18 発注入数追加  by 土井
'************************************************************************
Dim xSql
Dim xSql2
Dim xTable
Dim xField
Dim xRecCnt
Dim xRecCnt2

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afUpdate=false
	
	objconn.BeginTrans
	
	'■DELETE
	xSql = ""
	xSql = xSql & " DELETE FROM M_小口仕入先商品関連付け"
	xSql = xSql & " FROM M_小口仕入先商品関連付け"
	xSql = xSql & " INNER JOIN"
	xSql = xSql &	" (SELECT * FROM WM_小口仕入先商品関連付け"
	xSql = xSql &    " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql &      " AND 作成日時 = '" & agstrSysDate & "'"
	xSql = xSql &      " AND (設定区分 = 1" 
	xSql = xSql &      " OR ((設定区分 = 0) AND (小口仕入先CD = " & agintSetteiKoguchiCD & ")))"
	xSql = xSql &   " ) TMP_小口仕入先商品関連付け"
	xSql = xSql &  " ON M_小口仕入先商品関連付け.企業CD = TMP_小口仕入先商品関連付け.企業CD" 
	xSql = xSql & " AND M_小口仕入先商品関連付け.企業食材CD = TMP_小口仕入先商品関連付け.企業食材CD"
	xSql = xSql & " AND M_小口仕入先商品関連付け.業者CD = TMP_小口仕入先商品関連付け.業者CD"
	xSql = xSql & " AND M_小口仕入先商品関連付け.業者食材CD = TMP_小口仕入先商品関連付け.業者食材CD"

	xRecCnt=0
	objconn.execute xSql,xRecCnt
	
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afUpdate(DELETE):" & err.Description, "Error","gmfh80")
		call asMsgHTML("更新に失敗しました","")
		exit function
	end if
	
	'■INSERT
	xSql2 = ""
	xSql2 = xSql2 & " INSERT INTO M_小口仕入先商品関連付け ("
	xSql2 = xSql2 & " 小口仕入先CD" 
	xSql2 = xSql2 & ",企業CD"
	xSql2 = xSql2 & ",企業食材CD"
	xSql2 = xSql2 & ",業者CD" 
	xSql2 = xSql2 & ",業者食材CD"
	xSql2 = xSql2 & ",発注単位" 
	xSql2 = xSql2 & ",発注入数"		'Rev 11.6.18 add 
	xSql2 = xSql2 & ",ﾕｰｻﾞID" 
	xSql2 = xSql2 & ",更新日付)"
	xSql2 = xSql2 & " SELECT" 
	xSql2 = xSql2 & " 小口仕入先CD" 
	xSql2 = xSql2 & ",企業CD"
	xSql2 = xSql2 & ",企業食材CD"
	xSql2 = xSql2 & ",業者CD" 
	xSql2 = xSql2 & ",業者食材CD"
	xSql2 = xSql2 & ",発注単位" 
	xSql2 = xSql2 & ",発注入数"		'Rev 11.6.18 add 
	xSql2 = xSql2 & ",'" & agstrUserId & "'"
	xSql2 = xSql2 & ",'" & agstrSysDate & "'"
	xSql2 = xSql2 & " FROM WM_小口仕入先商品関連付け"
	xSql2 = xSql2 & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql2 = xSql2 &   " AND 作成日時 = '" & agstrSysDate & "'"
	xSql2 = xSql2 &   " AND 設定区分 = 1"
	
	xRecCnt2=0
	objconn.execute xSql2,xRecCnt2
	
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afUpdate(INSERT):" & err.Description, "Error","gmfh80")
		call asMsgHTML("更新に失敗しました","")
		exit function
	end if
	 
	objConn.CommitTrans

	Call csInsLog(0,xSql,xRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)		
	Call csInsLog(0,xSql2,xRecCnt2,ERR.NUMBER,ERR.DESCRIPTION,FALSE)	
		
	afUpdate=true
	
end function
%>

<%
Sub asMsgHTML(apstrMsg1,apstrMsg2)
'************************************************************************
'*  関数名      : Sub asMsgHTML()
'*  版数        : 001
'*  機能概要    : メッセージHTML文作成
'*  引数        : apstrMsg1
'*              : apstrMsg2
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2011/04/12 Ver 001 版数を001とする  by 高木
'************************************************************************

	'HTML作成
	%>
	<% if (Request("hidUpFlg") = "3") then %>
		<BODY onload="parent.fraKensaku.document.frmKensaku.submit();">
	<% else %>
		<BODY onload="CommandRedrawNone();parent.fraKensaku.document.frmKensaku.hidUpFlg.value=0;">
	<% end if%>
	
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red" >
				<strong><%=apstrMsg1%><BR><%=apstrMsg2%>
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</CENTER>
	</BODY>
	</HTML>
	<%
End Sub


Function afNoSelectSet(apstrSel)
'************************************************************************
'*  関数名      : Function afNoSelectSet()
'*  版数        : 001
'*  機能概要    : 
'*  引数        : apstrSel
'*  戻り値      : apstrSelがNOSELECTの時、0を返却、そうでないときそのまま返却
'*  備考        :
'*  更新履歴    : 2011/04/12 Ver 001 版数を001とする  by 高木
'************************************************************************

	if (apstrSel = "NOSELECT") then
		afNoSelectSet = 0
	else
		afNoSelectSet = apstrSel
	end if

End Function
%>
