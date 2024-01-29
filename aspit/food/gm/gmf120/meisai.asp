<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	

Const NAME_MAXLENGTH = "50"		

%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/aspitinfo.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_const.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/08 Ver 001 版数を001とする  by 田中
'*				  : 2001/03/07 Ver 002 項目追加 by　山村
'*				  : 2001/04/12 Ver 003 ログイン仕入先のみ営業所設定でするように変更
'*				  : 2003/01/29 Ver 004 食材データサーバーパス、食材データローカルパス追加
'*				  : 2011/05/17 Ver 11.5.17 申請情報・緊急連絡先情報の追加、お知らせ自動登録機能追加  by 高木
'*                : Rev 15.4.14 "営業所名称"と"営業所略称"における禁則文字種の追加 by 藤本
'*                : Rev 16.4.4  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'*                : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'*                : Rev 17.3.30 No.17_008 会員様個人情報の名称(企業・店舗・仕入先・営業所・メーカー)自動変更機能（s-54） by チュン
'*                : Rev 17.6.6 【保守対応】受注データサーバーパスの初期値不具合修正 by 末永
'*                : Rev 18.7.20 No.18_040  営業所マスタのデータサーバパス初期値変更(s-700) by 末永
'*                : Rev 22.6.14　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'*                : Rev 23.2.7　V2A9-458 請求システムID発行・紐付け機能（s-1203）by メーダーヴィ
'*                : Rev 23.12.18 V2A9-847 請求書システムへのマスタ連携仕様変更対応（s-1258）by メーダーヴィ
'*                : Rev 24.1.18　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
'************************************************************************
Const CON_DEBUG="Debug"
    
    'Pathからリプレイスする文字列
    Const P_CON_REPLACE_WORDS_SHIIRESAKICD = "__SHIIRESAKICD__\\"
    Const P_CON_REPLACE_WORDS_EIGYOCD = "__EIGYOCD__\\"

    'ファイル出力先区分変更時メッセージ
    Const P_CON_MSG_COMF_FILE_OUTPUT = "※仕入先に異なる『ファイル出力先区分』の設定が存在します。\n『ファイル出力先区分』を変更しますか？"
    
    'MNT_ﾌｧｲﾙ出力先管理
    Const P_CON_OUTDATA_RENKEI_KANRI_RECV_PATH      = 0     '受信ﾊﾟｽ
    Const P_CON_OUTDATA_RENKEI_KANRI_SEND_PATH      = 1     '送信ﾊﾟｽ
    Const P_CON_OUTDATA_RENKEI_KANRI_DISPLAY_NAME   = 2     '表示項目名
    Const P_CON_OUTDATA_RENKEI_KANRI_OUTPUT_KBN     = 3     'ファイル出力先区分

    'MNT_ﾌｧｲﾙ出力先管理.利用区分
    Const P_CON_OUTDATA_RENKEI_KANRI_USE_SHIIRESAKI_EIGYO = 2    '仕入先営業所

    'M_仕入先
    Const P_CON_SHIIRESAKI_OUTPUT_KBN               = 0                 'ﾌｧｲﾙ出力先区分
    Const P_CON_JYUTYU_DATA_SERVER_PATH             = 1                 '受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ
    Const P_CON_SHUKKO_DATA_SERER_PATH              = 2                 '出庫ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ
    Const P_CON_SHOKUZAI_DATA_SERVER_PATH           = 3                 '食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ
    
	Dim WshNetwork		'ネットワークドライブオブジェクト
	Dim agstrDriveName
	Dim agstrLastFileNm
	Dim agblnFolda	
	Dim agstrCreateDate


	Dim agstrShiiresakiData()	'仕入先検索結果データ
	Dim aglngTotalData			'仕入先検索データ総数
	Dim agstrResultFlg			'検索結果フラグ
	Dim aglngShiiresakiTotal	'仕入先検索データトータル件数
	
	Dim aglngShiiresakiCd		'仕入先CD
	
	Dim aglngEigyosyoCd			'営業所CD
	Dim agstrEigyosyoNm			'営業所名称
	Dim agstrEigyosyoKana		'営業所カナ名称
	Dim agstrEigyosyoRyaku		'営業所略称
	Dim agstrDaihyoNm			'代表者名
	Dim agstrPostNo				'所在地郵便番号
	Dim agstrAddress1Nm			'所在地１
	Dim agstrAddress2Nm			'所在地２
	Dim agstrTelNo				'電話番号
	Dim agstrFaxNo				'FAX番号
	Dim agstrAspTantou			'ASP担当窓口
	Dim agstrAspRenrakusaki		'ASP担当窓口連絡先
	Dim agstrAspMail			'ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ
	Dim agstrAspSubTantou		'ASP副担当窓口
	Dim agstrAspSubRenrakusaki	'ASP副担当窓口連絡先
	Dim agstrAspSubMail			'ASP副担当窓口ﾒｰﾙｱﾄﾞﾚｽ
	Dim aglngselHattyuList		'発注区分
	Dim aglngDefHattyuList		'発注区分(初期値)
	Dim aglngJutyuFileKbn	'TOHO連携受注ファイル形式区分
	Dim aglngHattyuFax1			'発注Fax番号1
	Dim aglngHattyuFax2			'発注Fax番号2
	Dim agstrJyutyusv			'受注データサーバーパス
	Dim agstrJyutyulocal		'受注データローカルパス
	Dim agstrSyukkosv			'出庫データサーバーパス
	Dim agstrSyukkolocal		'出庫データローカルパス
	Dim agstrSyokuzaisv			'食材データサーバーパス	2003/01/29 ADD
	Dim agstrSyokuzailocal		'食材データローカルパス	2003/01/29 ADD
	Dim agstrJusinSVPath		'受信サーバパス
	Dim agstrSousinSVPath		'送信サーバパス
	Dim agstrSyokuzaiSVPath		'食材サーバパス			2003/01/29 ADD

    Dim aglngOutDataRenkeiKubun_HonbuDefault'[M_仕入先].[ファイル出力先区分]
    Dim agstrJyutyusv_HonbuDefault			'[M_仕入先].[受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ]
    Dim agstrSyukkosv_HonbuDefault			'[M_仕入先].[出庫ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ]
    Dim agstrSyokuzaisv_HonbuDefault		'[M_仕入先].[食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ]
	
	Dim aglngEigyosyoCd_Shinsei		'--- 営業所CD（申）
	Dim agstrEigyosyoNm_Shinsei		'--- 営業所名称（申）
	Dim agstrEigyosyoKana_Shinsei	'--- 営業所カナ名称（申）
	Dim agstrEigyosyoRyaku_Shinsei	'--- 営業所略称（申）

	Dim agstrFaxNo_Kinkyu		'--- 緊急FAX
	Dim agstrTantou_Kinkyu		'--- 緊急担当窓口
	Dim agstrTelNo_Kinkyu		'--- 緊急電話番号
	Dim agstrMail_Kinkyu		'--- 緊急ﾒｰﾙｱﾄﾞﾚｽ
	Dim agintAspitInfoChk		'--- ASPITからのお知らせ自動登録ﾌﾗｸﾞ（"on":自動登録する、"on"以外:自動登録しない）
	Dim agintShinseiChk			'--- 申請あり/なし（0:なし、1:あり）
	Dim agintReflectUpdatedFlg	'--- 反映更新ﾌﾗｸﾞ（0:未押下、1:押下済み、2:押下済み後、確認画面遷移済み）
	
	Dim aglngShiiresakiNm		'--- 仕入先名称
	Dim agstrAspitInfoChecked
	
	Dim aglngUserCd				'ユーザID

    Dim aglngOutDataRenkeiKubun         'ファイル出力先区分
    Dim agstrOutDataRenkeiPath          '[MNT_外部ﾃﾞｰﾀ連携管理]データ
    Dim agstrShiiresakiMaster           '[M_仕入先]データ
    Dim agstrFileOutputKubun			'ファイル出力先区分
    Dim agstrFileOutputKubunNm			'ファイル出力先区分表示項目名

	'メイン
	call asMain
	
sub asMain()

	Dim apintPhase				'フェイズ
	agblnFolda=false

    agstrLogName = SESSION("PROCID")

	'セッションチェック
	if not cfSessionChk then exit sub
		'仕入先CD
		'aglngShiiresakiCd = Request("hidShiiresakiCd")	
		aglngShiiresakiCd = Session("wk_ComCD")	
		'営業所CD
		aglngEigyosyoCd = Request("hidEigyosyoCd")
		'営業所名称			
		agstrEigyosyoNm = Request("hidEigyosyoNm")
		'営業所カナ名称		
		agstrEigyosyoKana = Request("hidEigyosyoKana")
		'営業所略称		
		agstrEigyosyoRyaku = Request("hidEigyosyoRyaku")
		'代表者名	
		agstrDaihyoNm = Request("hidDaihyoNm")
		'所在地郵便番号			
		agstrPostNo = Request("hidPostNo")	
		'所在地１			
		agstrAddress1Nm = Request("hidAddress1Nm")	
		'所在地２		
		agstrAddress2Nm = Request("hidAddress2Nm")
		'電話番号			
		agstrTelNo = Request("hidTelNo")
		'FAX番号				
		agstrFaxNo = Request("hidFaxNo")
		'ASP担当窓口
		agstrAspTantou = Request("hidAspTantou")			
		'ASP担当窓口連絡先
		agstrAspRenrakusaki	= Request("hidAspRenrakusaki")	
		'ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ
		agstrAspMail = Request("hidAspMail")			
		'ASP副担当窓口
		agstrAspSubTantou = Request("hidAspSubTantou")		
		'ASP副担当窓口連絡先
		agstrAspSubRenrakusaki = Request("hidAspSubRenrakusaki")	
		'ASP副担当窓口ﾒｰﾙｱﾄﾞﾚｽ
		agstrAspSubMail	= Request("hidAspSubMail")		
		'発注区分	
		aglngselHattyuList = Request("hidselHattyuList")
		'TOHO連携受注ファイル形式区分
		aglngJutyuFileKbn = Request("hidJutyuFileKbn")
		if aglngJutyuFileKbn="" then aglngJutyuFileKbn=1
		'発注Fax番号1				
		aglngHattyuFax1 = Request("hidHattyuFax1")
		'発注Fax番号2			
		aglngHattyuFax2 = Request("hidHattyuFax2")
		'受注データサーバーパス		
		agstrJyutyusv = Request("hidJyutyusv")
		'受注データローカルパス		
		agstrJyutyulocal = Request("hidJyutyulocal")
		'出庫データサーバーパス		
		agstrSyukkosv = Request("hidSyukkosv")
		'出庫データローカルパス			
		agstrSyukkolocal = Request("hidSyukkolocal")	
'2003/01/29 ADD_S		
		'食材データサーバーパス		
		agstrSyokuzaisv = Request("hidSyokuzaisv")
		'食材データローカルパス			
		agstrSyokuzailocal = Request("hidSyokuzailocal")	
'2003/01/29 ADD_E		
		
		'--- 営業所CD（申）
		aglngEigyosyoCd_Shinsei = Request("hidEigyosyoCd_Shinsei")
		'--- 営業所名称（申）
		agstrEigyosyoNm_Shinsei = Request("hidEigyosyoNm_Shinsei")
		'--- 営業所カナ名称（申）
		agstrEigyosyoKana_Shinsei = Request("hidEigyosyoKana_Shinsei")
		'--- 営業所略称（申）
		agstrEigyosyoRyaku_Shinsei = Request("hidEigyosyoRyaku_Shinsei")
		
		'--- 緊急FAX
		agstrFaxNo_Kinkyu = Request("hidFaxNo_Kinkyu")
		'--- 緊急担当窓口
		agstrTantou_Kinkyu = Request("hidTantou_Kinkyu")
		'--- 緊急電話番号
		agstrTelNo_Kinkyu = Request("hidTelNo_Kinkyu")
		'--- 緊急ﾒｰﾙｱﾄﾞﾚｽ
		agstrMail_Kinkyu = Request("hidMail_Kinkyu")
		
		'--- ASPITからのお知らせ自動登録ﾌﾗｸﾞ
		agintAspitInfoChk = Request("chkAspitInfo")
		'--- 申請あり/なし
		agintShinseiChk = Request("hidShinseiChk")		
		'--- 反映更新ﾌﾗｸﾞ
		agintReflectUpdatedFlg = Request("hidReflectUpdatedFlg")
		if agintReflectUpdatedFlg < "1" then
			agintReflectUpdatedFlg = "0"
		end if

''		if aglngEigyosyoCd_Shinsei <> "" then
			'--- 申請あり
''			agintShinseiChk = "1"
''		else
			'--- 申請なし
''			agintShinseiChk = "0"
''		end if
		
		'--- 仕入先名称
		aglngShiiresakiNm = Session("wk_ComName")

		'ユーザID
		aglngUserCd = Session("LogonID")		
		'フェイズ設定
		apintPhase = Request("hidPhase")

		agstrJusinSVPath = Request("hidJusinPath")
		agstrSousinSVPath = Request("hidSousinPath")
		agstrSyokuzaiSVPath = Request("hidSyokuzaiPath")	'2003/01/29 ADD
        
        'ﾌｧｲﾙ出力先区分
        agstrFileOutputKubun = Request("hidFileOutputKubun_Kakunin")
        agstrFileOutputKubunNm = Request("hidFileOutputKubunNm_Kakunin")

    	    'ﾃﾞｰﾀﾍﾞｰｽ接続
	    if Not(cfConnectDatabase) then
		    'ｴﾗｰﾛｸﾞ出力
		    call csOutputLogTxt(err.number, "asMain(meisai.asp):ﾃﾞｰﾀﾍﾞｰｽ接続失敗", "Error","gmf120")
		    call asDisplayMsg(99)
		    exit sub
	    end if
			
        'MNT_ﾌｧｲﾙ出力先管理から出力先情報を取得
        If Not afGetOutDataRenkeiPath() Then
		    Call asDisplayMsg(99)
            Exit Sub
        End If
    
        'M_仕入先からｻｰﾊﾞｰﾊﾟｽを取得
        If Not afGetShiiresakiMaster() Then
		    Call asDisplayMsg(99)
            Exit Sub
        End If

	    call cfCloseDatabase


	select Case apintPhase
	Case 0
	'明細表示
		call asMeisaiHTML
	Case 1
	'更新キャンセル時表示
		call asCancelKoushinHTML
	Case 2
	'新規登録
		call asShinkiHTML
	Case 3
	'登録キャンセル時表示
		call asCancelTourokuHTML	
	Case 4
	'複写登録
		call asCopyTourokuHTML
	Case 7
	'データ削除終了
		call asDelHTML
	Case 8
	'データ登録終了
		call asTourokuHTML
	Case 9
	'データ更新終了
		call asKoushinHTML
	End select
End sub
%>

<%
Sub asHTML_HEADDER()
'************************************************************************
'*  関数名　　: asHTML_HEADDER
'*  機能概要　: HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/28 Ver 001 版数を001とする  by 山村
'*			  : 2011/05/17 Ver 11.5.17 申請情報・緊急連絡先情報の追加、お知らせ自動登録機能追加  by 高木
'*            : Rev 15.4.14 "営業所名称"と"営業所略称"における禁則文字種の追加 by 藤本
'*            : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'************************************************************************

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

<%
	call csFuncIsBlank
	call csFuncIsCode
	call csFuncIsNumeric
	call csFuncToHankaku
	call csFuncChkLength
	call csFuncChkSQL
	call csFuncChkSQL_Master
	call csFuncChkZenkaku
%>

    var agJusinPathValues = {};
	var agSousinPathValues = {};
	var agFileOutputKubun = {};
	var agFileOutputKubunNm = {};
    <% Dim xIdx
    For xIdx = 0 To UBound(agstrOutDataRenkeiPath.RecordTbl, 2) %>
    //MNT_ﾌｧｲﾙ出力先管理ﾃﾞｰﾀから取得した[ﾃﾞｰﾀ受信ﾌｧｲﾙﾊﾟｽ]と[ﾃﾞｰﾀ送信ﾌｧｲﾙﾊﾟｽ]を全て格納
    agJusinPathValues["<%cwStr(xIdx) %>"] = "<%cwStr(replace(agstrOutDataRenkeiPath.RecordTbl(P_CON_OUTDATA_RENKEI_KANRI_RECV_PATH, xIdx), "\", "\\")) %>";
    agSousinPathValues["<%cwStr(xIdx) %>"] = "<%cwStr(replace(agstrOutDataRenkeiPath.RecordTbl(P_CON_OUTDATA_RENKEI_KANRI_SEND_PATH, xIdx), "\", "\\")) %>";
    agFileOutputKubun["<%cwStr(xIdx) %>"] = "<%cwStr(agstrOutDataRenkeiPath.RecordTbl(P_CON_OUTDATA_RENKEI_KANRI_OUTPUT_KBN, xIdx)) %>";
    agFileOutputKubunNm["<%cwStr(xIdx) %>"] = "<%cwStr(agstrOutDataRenkeiPath.RecordTbl(P_CON_OUTDATA_RENKEI_KANRI_DISPLAY_NAME, xIdx)) %>";
    <% Next %>
        
    var agShiiresakiFileOutputKubun = {};
    <% For xIdx = 0 To UBound(agstrShiiresakiMaster.RecordTbl, 2) %>
        //M_仕入先から取得した[ファイル出力先区分]を全て格納
        agShiiresakiFileOutputKubun["<%cwStr(xIdx) %>"] = "<%cwStr(agstrShiiresakiMaster.RecordTbl(P_CON_SHIIRESAKI_OUTPUT_KBN, xIdx)) %>";
    <% Next %>
	
<%'
'************************************************************************
'*  JS関数名    : asPathInput
'*  機能概要    : サーバーパスのセット処理
'*  引数        : apintIdx: 1:受信 2:出庫 3:食材
'*              : apintFlg: 1:本部 2:営業所
'*  備考        : なし
'*              : Rev 18.7.20 No.18_040  営業所マスタのデータサーバパス初期値変更(s-700) by 末永
'************************************************************************
%>
function asPathInput(apintIdx,apintFlg)
{
    //パスに営業CDを付与もしくは、削除処理
    if (apintFlg==1){
        if (frmKakunin.lngOutDataRenkeiKubun.value == '<%cwStr(aglngOutDataRenkeiKubun_HonbuDefault)%>') {
            if (apintIdx==1){
                agstrJusinSVPath = '<%cwStr(Replace(agstrJyutyusv_HonbuDefault,"\","\\"))%>';
                idJutyupath.innerText = " " + agstrJusinSVPath;
                frmKakunin.txtJyutyusv.value = agstrJusinSVPath;}
            else if (apintIdx==2){
                agstrSousinSVPath = '<%cwStr(Replace(agstrSyukkosv_HonbuDefault,"\","\\"))%>';
                idSyukkopath.innerText = " " +  agstrSousinSVPath;
                frmKakunin.txtSyukkosv.value = agstrSousinSVPath;}
            else if (apintIdx==3){
                agstrSyokuzaiSVPath = '<%cwStr(Replace(agstrSyokuzaisv_HonbuDefault,"\","\\"))%>';
                idSyokuzaipath.innerText = " " + agstrSyokuzaiSVPath;
                frmKakunin.txtSyokuzaisv.value = agstrSyokuzaiSVPath;}
        }else{
            if (apintIdx==1){
                idJutyupath.innerText = " " + String(frmKakunin.hidJusinPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_EIGYOCD)%>', '') ;
                frmKakunin.txtJyutyusv.value = String(frmKakunin.hidJusinPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_EIGYOCD)%>', '') ;}
            if (apintIdx==2){
                idSyukkopath.innerText = " " + String(frmKakunin.hidSousinPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_EIGYOCD)%>', '') ;
                frmKakunin.txtSyukkosv.value = String(frmKakunin.hidSousinPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_EIGYOCD)%>', '') ;}
            if (apintIdx==3){
                idSyokuzaipath.innerText = " " + String(frmKakunin.hidSyokuzaiPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_EIGYOCD)%>', '') ;
                frmKakunin.txtSyokuzaisv.value = String(frmKakunin.hidSyokuzaiPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_EIGYOCD)%>', '') ;}
        }
    }else{
	    var apstrZero
		apstrZero = "000";
		apstrZero = apstrZero.substr(0,3-frmKakunin.txtEigyosyoCd.value.length) + frmKakunin.txtEigyosyoCd.value + "\\";
		if (apintIdx==1){
		    idJutyupath.innerText = " " + String(frmKakunin.hidJusinPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_EIGYOCD)%>', apstrZero);
		    frmKakunin.txtJyutyusv.value = String(frmKakunin.hidJusinPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_EIGYOCD)%>', apstrZero);}
		if (apintIdx==2){
		    idSyukkopath.innerText = " " + String(frmKakunin.hidSousinPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_EIGYOCD)%>', apstrZero);
		    frmKakunin.txtSyukkosv.value = String(frmKakunin.hidSousinPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_EIGYOCD)%>', apstrZero);}
		if (apintIdx==3){
		    idSyokuzaipath.innerText = " " + String(frmKakunin.hidSyokuzaiPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_EIGYOCD)%>', apstrZero);
		    frmKakunin.txtSyokuzaisv.value = String(frmKakunin.hidSyokuzaiPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_EIGYOCD)%>', apstrZero);}
    }	

	frmKakunin.hidtxtEigyosyoCd.value = frmKakunin.txtEigyosyoCd.value;
}

function asPathRest()
{
	idJutyupath.innerText = " " + frmKakunin.txtJyutyusv.value ;
	idSyukkopath.innerText = " " + frmKakunin.txtSyukkosv.value ;	
	idSyokuzaipath.innerText = " " + frmKakunin.txtSyokuzaisv.value ;	//2003/01/29 ADD
}
<%'
'************************************************************************
'*  JS関数名    : asPathSet
'*  機能概要    : サーバーパスの初期セット処理
'*  引数        : なし
'*  備考        : なし
'*              : Rev 18.7.20 No.18_040  営業所マスタのデータサーバパス初期値変更(s-700) by 末永
'************************************************************************
%>
function asPathSet()
{
    //全パスを初期化
    var apstrZero

    if (frmKakunin.lngOutDataRenkeiKubun.value == '<%cwStr(aglngOutDataRenkeiKubun_HonbuDefault)%>') {
        agstrJusinSVPath = '<%cwStr(Replace(agstrJyutyusv_HonbuDefault,"\","\\"))%>';
        agstrSousinSVPath = '<%cwStr(Replace(agstrSyukkosv_HonbuDefault,"\","\\"))%>';
        agstrSyokuzaiSVPath = '<%cwStr(Replace(agstrSyokuzaisv_HonbuDefault,"\","\\"))%>';
        idJutyupath.innerText = " " + agstrJusinSVPath;
        idSyukkopath.innerText = " " + agstrSousinSVPath;
        idSyokuzaipath.innerText = " " + agstrSyokuzaiSVPath;
        frmKakunin.txtJyutyusv.value = agstrJusinSVPath;
        frmKakunin.txtSyukkosv.value = agstrSousinSVPath;
        frmKakunin.txtSyokuzaisv.value = agstrSyokuzaiSVPath;
    } else {
        apstrZero = "00000000";
        apstrZero = apstrZero.substr(0,3-frmKakunin.txtEigyosyoCd.value.length) + frmKakunin.txtEigyosyoCd.value;
        idJutyupath.innerText = " " + String(frmKakunin.hidJusinPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_EIGYOCD)%>', '')  ;
        idSyukkopath.innerText = " " + String(frmKakunin.hidSousinPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_EIGYOCD)%>', '')  ;
        idSyokuzaipath.innerText = " " + String(frmKakunin.hidSyokuzaiPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_EIGYOCD)%>', '')  ;
        frmKakunin.txtJyutyusv.value = String(frmKakunin.hidJusinPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_EIGYOCD)%>', '')  ;
        frmKakunin.txtSyukkosv.value = String(frmKakunin.hidSousinPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_EIGYOCD)%>', '')  ;
        frmKakunin.txtSyokuzaisv.value = String(frmKakunin.hidSyokuzaiPath.value).replace('<%cwStr(P_CON_REPLACE_WORDS_EIGYOCD)%>', '')  ;
    }
    frmKakunin.hidtxtEigyosyoCd.value = frmKakunin.txtEigyosyoCd.value;
}

function afHattyuListChanged()
{
	// TOHO連携受注ファイル形式区分の活性制御
	if (frmKakunin.selHattyuList.value==0 || frmKakunin.selHattyuList.value==1){
		frmKakunin.jutyuFileKbn.disabled=false;
	} else {
		frmKakunin.jutyuFileKbn.value=1;
		frmKakunin.jutyuFileKbn.disabled=true;
	}
}

function afSetimg()
{
var apstrHTML
var apstrHTML2
	if (frmKakunin.selHattyuList.value==3){
		apstrHTML =	"<input name='txtHattyuFax1' value='" + frmKakunin.txtHattyuFax1.value + "' style='HEIGHT: 22px; WIDTH: 120px' maxlength='13' type='search'>"
					+ "<img src='../../common/images/necessary.gif'>(例) 999-999-9999";
		apstrHTML2 =	"<input name='txtHattyuFax2' value='" + frmKakunin.txtHattyuFax2.value + "' style='HEIGHT: 22px; WIDTH: 120px' maxlength='13' type='search'>"
					+ "<img src='../../common/images/necessary.gif'>(例) 999-999-9999";}
	else{
	    apstrHTML =	"<input name='txtHattyuFax1' value='" + frmKakunin.txtHattyuFax1.value + "' style='HEIGHT: 22px; WIDTH: 120px' maxlength='13' type='search'>"
					+ " (例) 999-999-9999";
	    apstrHTML2 =	"<input name='txtHattyuFax2' value='" + frmKakunin.txtHattyuFax2.value + "' style='HEIGHT: 22px; WIDTH: 120px' maxlength='13' type='search'>"
					+ " (例) 999-999-9999";}
	hattyuFax1.innerHTML=apstrHTML;
	hattyuFax2.innerHTML=apstrHTML2;
}
//コードチェック
function afChkCode(apCtlNm,agstrMsg,aglngKeta,apblnBlk)
{
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncToHankaku(apCtlNm)==false){return false};					//全角⇒半角
	if (csFuncIsCode(apCtlNm)==false){return false};					//コードチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
}

//数値チェック
function afChkNumber(apCtlNm,agstrMsg,aglngKeta,apblnBlk)
{
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	csFuncToHankaku(apCtlNm);											//全角⇒半角
	if (csFuncIsNumeric(apCtlNm)==false){return false};					//数値チェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
	
}
//文字チェック
function afChkStrBlk(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apblnNum,apblnZen)
{
	if (apblnNum==true){csFuncToHankaku(apCtlNm);};						//全角⇒半角
	csFuncChkSQL(apCtlNm);												//シングルクォーテーション削除
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
	if (apblnZen==true){
		if (csFuncChkZenkaku(apCtlNm)==false){return false};			//全角チェック
		}
}

//文字チェック(禁則文字追加)
function afChkStrBlk_Master(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apblnNum,apblnZen)
{
	if (apblnNum==true){csFuncToHankaku(apCtlNm);};						//全角⇒半角
	csFuncChkSQL_Master(apCtlNm);										//禁則文字 ( & , ' " < > ) 削除
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
	if (apblnZen==true){
		if (csFuncChkZenkaku(apCtlNm)==false){return false};			//全角チェック
		}
}

//更新データチェック
function afChkKakunin()
{
	if (afChkStrBlk_Master(frmKakunin.txtEigyosyoNm,'営業所名称',30)==false){return false};								//営業所チェック
	if (afChkStrBlk(frmKakunin.txtEigyosyoKana,'営業所カナ名称',20,true,false,true)==false){return false};	//営業所カナ名称チェック
	if (afChkStrBlk_Master(frmKakunin.txtEigyosyoRyaku,'営業所略称',30)==false){return false};								//営業所略称チェック
	if (afChkStrBlk(frmKakunin.txtDaihyoNm,'代表者名',20)==false){return false};									//代表者名チェック
	if (afChkStrBlk(frmKakunin.txtPostNo,'所在地郵便番号',8,true,true)==false){return false};						//所在地郵便番号チェック
	if (afChkStrBlk(frmKakunin.txtAddress1Nm,'所在地１',50)==false){return false};									//所在地１チェック
	if (afChkStrBlk(frmKakunin.txtAddress2Nm,'所在地２',50,false)==false){return false};							//所在地２チェック
	if (afChkStrBlk(frmKakunin.txtTelNo,'電話番号',13,true,true)==false){return false};								//電話番号チェック
	if (afChkStrBlk(frmKakunin.txtFaxNo,'FAX番号',13,false,true)==false){return false};								//FAX番号チェック
	if (afChkStrBlk(frmKakunin.txtAspTantou,'ASP担当窓口',20)==false){return false};								//ASP担当窓口チェック
	if (afChkStrBlk(frmKakunin.txtAspRenrakusaki,'ASP担当窓口連絡先',13,true,true)==false){return false};			//ASP担当窓口連絡先チェック
	if (afChkStrBlk(frmKakunin.txtAspMail,'ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ',50,true,true,true)==false){return false};			//ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽチェック
	if (afChkStrBlk(frmKakunin.txtAspSubTantou,'ASP担当窓口副窓口',20,false)==false){return false};					//ASP担当窓口副窓口チェック
	if (afChkStrBlk(frmKakunin.txtAspSubRenrakusaki,'ASP担当窓口副窓口連絡先',13,false,true)==false){return false};	//ASP担当窓口副窓口連絡先チェック
	if (afChkStrBlk(frmKakunin.txtAspSubMail,'ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ',50,false,true,true)==false){return false};	//ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽチェック
	if (frmKakunin.selHattyuList.value=="3"){
		if (afChkStrBlk(frmKakunin.txtHattyuFax1,'発注FAX番号1',13,true,true)==false){return false};				//発注FAX番号1チェック
		if (afChkStrBlk(frmKakunin.txtHattyuFax2,'発注FAX番号2',13,true,true)==false){return false};				//発注FAX番号2チェック
		}
	else{	
		if (afChkStrBlk(frmKakunin.txtHattyuFax1,'発注FAX番号1',13,false,true)==false){return false};			//発注FAX番号1チェック
		if (afChkStrBlk(frmKakunin.txtHattyuFax2,'発注FAX番号2',13,false,true)==false){return false};			//発注FAX番号2チェック
		}
	if (afChkStrBlk(frmKakunin.txtJyutyusv,'受注データサーバーパス',50,true,true,true)==false){return false};			//受注データサーバーパスチェック
	if (afChkStrBlk(frmKakunin.txtJyutyulocal,'受注データローカルパス',50,false,true,true)==false){return false};		//受注データローカルパスチェック
	if (afChkStrBlk(frmKakunin.txtSyukkosv,'出庫データサーバーパス',50,true,true,true)==false){return false};			//出庫データサーバーパスチェック
	if (afChkStrBlk(frmKakunin.txtSyukkolocal,'出庫データローカルパス',50,false,true,true)==false){return false};		//出庫データローカルパスチェック
//2003/01/29 ADD_S
	if (afChkStrBlk(frmKakunin.txtSyokuzaisv,'食材データサーバーパス',50,true,true,true)==false){return false};		//食材データサーバーパスチェック
	if (afChkStrBlk(frmKakunin.txtSyokuzailocal,'食材データローカルパス',50,false,true,true)==false){return false};	//食材データローカルパスチェック
//2003/01/29 ADD_E

	//--- 緊急連絡先情報
	if (afChkStrBlk(frmKakunin.txtFaxNo_Kinkyu,'【緊急】FAX',13,false,true)==false){return false};				//--- FAX番号チェック
	if (afChkStrBlk(frmKakunin.txtTantou_Kinkyu,'【緊急】担当窓口',100,false)==false){return false};				//--- ASP担当窓口チェック
	if (afChkStrBlk(frmKakunin.txtTelNo_Kinkyu,'【緊急】電話番号',13,false,true)==false){return false};			//--- 電話番号チェック
	if (afChkStrBlk(frmKakunin.txtMail_Kinkyu,'【緊急】ﾒｰﾙｱﾄﾞﾚｽ',50,false,true,true)==false){return false};		//--- ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽチェック

	return true;
}


function afChkAllKoumokuSql()
{
	csFuncChkSQL_Master(frmKakunin.txtEigyosyoNm);		//営業所チェック
	csFuncChkSQL(frmKakunin.txtEigyosyoKana);			//営業所カナ名称チェック
	csFuncChkSQL_Master(frmKakunin.txtEigyosyoRyaku);	//営業所略称チェック
	csFuncChkSQL(frmKakunin.txtDaihyoNm);				//代表者名チェック
	csFuncChkSQL(frmKakunin.txtPostNo);					//所在地郵便番号チェック
	csFuncChkSQL(frmKakunin.txtAddress1Nm);				//所在地１チェック
	csFuncChkSQL(frmKakunin.txtAddress2Nm);				//所在地２チェック
	csFuncChkSQL(frmKakunin.txtTelNo);					//電話番号チェック
	csFuncChkSQL(frmKakunin.txtFaxNo);					//FAX番号チェック
	csFuncChkSQL(frmKakunin.txtAspTantou);				//ASP担当窓口チェック
	csFuncChkSQL(frmKakunin.txtAspRenrakusaki);			//ASP担当窓口連絡先チェック
	csFuncChkSQL(frmKakunin.txtAspMail);				//ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽチェック
	csFuncChkSQL(frmKakunin.txtAspSubTantou);			//ASP担当窓口副窓口チェック
	csFuncChkSQL(frmKakunin.txtAspSubRenrakusaki);		//ASP担当窓口副窓口連絡先チェック
	csFuncChkSQL(frmKakunin.txtAspSubMail);				//ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽチェック
	csFuncChkSQL(frmKakunin.txtHattyuFax1);				//発注FAX番号1チェック
	csFuncChkSQL(frmKakunin.txtHattyuFax2);				//発注FAX番号2チェック
	csFuncChkSQL(frmKakunin.txtJyutyusv);				//受注データサーバーパスチェック
	csFuncChkSQL(frmKakunin.txtJyutyulocal);			//受注データローカルパスチェック
	csFuncChkSQL(frmKakunin.txtSyukkosv);				//出庫データサーバーパスチェック
	csFuncChkSQL(frmKakunin.txtSyukkolocal);			//出庫データローカルパスチェック
	csFuncChkSQL(frmKakunin.txtSyokuzaisv);				//食材データサーバーパスチェック
	csFuncChkSQL(frmKakunin.txtSyokuzailocal);			//食材データローカルパスチェック
	//--- 緊急連絡先情報
	csFuncChkSQL(frmKakunin.txtFaxNo_Kinkyu);			//--- FAX番号チェック
	csFuncChkSQL(frmKakunin.txtTantou_Kinkyu);			//--- ASP担当窓口チェック
	csFuncChkSQL(frmKakunin.txtTelNo_Kinkyu);			//--- 電話番号チェック
	csFuncChkSQL(frmKakunin.txtMail_Kinkyu);			//--- ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽチェック
}

	
//新規登録＆複写登録データチェック
function afChkShinki()
{
	if (afChkCode(frmKakunin.txtEigyosyoCd,'営業所コード',8)==false){return false;}		//営業所CDチェック
	if (afChkKakunin()==false){return false;}											//その他項目チェック
	return true;
}

//名称の取得
function afSendMeisyou()
{
	//仕入先名称の取得
	//document.frmKakunin.hidShiiresakiNm.value = document.frmKakunin.hidShiiresakiCd[document.frmKakunin.hidShiiresakiCd.selectedIndex].text;
	//afSendName();
}
//名称の取得
function afSendName()
{
	//発注区分の取得
	document.frmKakunin.hidHattyuNm.value = document.frmKakunin.selHattyuList[document.frmKakunin.selHattyuList.selectedIndex].text;
	//TOHO連携受注ファイル形式区分の取得
	document.frmKakunin.hidJutyuFileKbnNm.value = document.frmKakunin.jutyuFileKbn[document.frmKakunin.jutyuFileKbn.selectedIndex].text;
}
//■反映更新押下時の処理
function afReflectUpdated()
{
	if (confirm("反映更新処理を行いますか？")){
	  //--- 申請データをマスタデータテキストで書き換える
		document.frmKakunin.txtEigyosyoNm.value = document.frmKakunin.hidEigyosyoNm_Shinsei.value;
		document.frmKakunin.txtEigyosyoKana.value = document.frmKakunin.hidEigyosyoKana_Shinsei.value;
		document.frmKakunin.txtEigyosyoRyaku.value = document.frmKakunin.hidEigyosyoRyaku_Shinsei.value;
	  //--- 反映更新ボタン非表示、ﾌﾗｸﾞｾｯﾄ
		afBtnDisplay(0);
	}else{
		return false;
	}
}
//■ボタンの表示
function afBtnDisplay(xFlg)
{
	if (xFlg == "1"){
		//--- 反映更新ボタンが押下済み、確認画面遷移済みでなければ表示する（反映更新ﾌﾌﾗｸﾞ<>2）
		if(document.frmKakunin.hidReflectUpdatedFlg.value > "1"){		
		}else{
			document.frmKakunin.btnReflectUpdated.style.display = "block";	//--- 表示
		}
	}else{
		document.frmKakunin.btnReflectUpdated.style.display = "none";		//--- 非表示
		document.frmKakunin.hidReflectUpdatedFlg.value = 1;					//--- 反映更新ﾌﾗｸﾞｾｯﾄ
	}
}
//■複写登録押下時、データ引渡し(未使用)
function afAspitInfoChk()
{
	//--- ASPITからのお知らせ自動登録ﾌﾗｸﾞ
	if (document.frmKakunin.chkAspitInfo.checked == true){
		document.frmFukusya.chkAspitInfo.value = "on";
	}else{
		document.frmFukusya.chkAspitInfo.value = "";
	}
}

<%'
'********************************************************************************
'*  JS関数名    : asChangeOutDataRenkeiKubun
'*  機能概要    : 選択されたファイル出力先区分から表示Pathに使用する変数などの更新
'*  引数        : vIdx        : MNT_ﾌｧｲﾙ出力先管理の表示順
'*              : vPathSetFlg : asPathSetの呼び出しフラグ
'*  備考        : なし
'*  更新履歴    : Rev 16.10.13 新規作成 by 力久
'********************************************************************************
%>
function asChangeOutDataRenkeiKubun(vIdx, vPathSetFlg)
{
    var xShiiresakiCd = new String("00000000" + "<%cwStr(aglngShiiresakiCd)%>")
    xShiiresakiCd = String(xShiiresakiCd).substr(xShiiresakiCd.length - 8, xShiiresakiCd.length) + "\\";

    var xIdx = vIdx - 1
    //選択されたファイル出力先区分のインデックスから必要なﾊﾟｽを取得
    var xJusinPath =  agJusinPathValues[xIdx];
    var xSousinPath = agSousinPathValues[xIdx];

    xJusinPath = String(xJusinPath).replace("<%cwStr(P_CON_REPLACE_WORDS_SHIIRESAKICD)%>", xShiiresakiCd)
    xSousinPath = String(xSousinPath).replace("<%cwStr(P_CON_REPLACE_WORDS_SHIIRESAKICD)%>", xShiiresakiCd)

    //送信
    frmKakunin.hidJusinPath.value=xSousinPath;
    agstrJusinSVPath = xJusinPath;

    //受信
    frmKakunin.hidSousinPath.value=xJusinPath;
    agstrSousinSVPath = xSousinPath;

    //食材
    frmKakunin.hidSyokuzaiPath.value=xJusinPath;
    agstrSyokuzaiSVPath = xSousinPath;
    
    //ファイル出力先区分
    frmKakunin.hidFileOutputKubun.value = agFileOutputKubun[xIdx]
    frmKakunin.hidFileOutputKubunNm.value = agFileOutputKubunNm[xIdx]

    if (vPathSetFlg == 1){
        asPathSet();
    }
}
    
<%'
'************************************************************************
'*  JS関数名    : afGetSelect
'*  機能概要    : ファイル出力先区分の選択状態取得
'*  引数        : なし
'*  備考        : なし
'*  更新履歴    : Rev 16.10.13 新規作成 by 力久
'************************************************************************
%>
function afGetSelect() {
    return frmKakunin.lngOutDataRenkeiKubun.value;
}
    
<%'
'************************************************************************
'*  JS関数名    : asCheckServerPathMatch
'*  機能概要    : 選択したファイル出力先区分のチェック処理
'*  引数        : なし
'*  備考        : なし
'*  更新履歴    : Rev 16.10.13 新規作成 by 力久
'************************************************************************
%>
function asCheckServerPathMatch(vIdx) {
    
    var xIdx = vIdx - 1
    //選択したファイル出力先区分とM_仕入先営業所.受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽが異なるかチェック
    for(var i = 0; i < <% cwStr(agstrShiiresakiMaster.RecordCnt) %> ; i++) {
        if(agFileOutputKubun[xIdx] != agShiiresakiFileOutputKubun[i]){
            if(!confirm('<% cwStr(P_CON_MSG_COMF_FILE_OUTPUT) %>')) {                 
                //キャンセル時、ファイル出力先区分を元に戻す
                frmKakunin.lngOutDataRenkeiKubun.value=frmKakunin.hidFileOutputKubun.value;
                return;
            }else{
                //OK時、hidden値に値を残す
                frmKakunin.hidFileOutputKubun.value=vIdx;
            }
            //一つでも異なるｻｰﾊﾞｰﾊﾟｽがある場合、for分を抜ける
            break;
        }
    }
    //異なるｻｰﾊﾞｰﾊﾟｽがない場合、hidden値に値を残す
    frmKakunin.hidFileOutputKubun.value=vIdx;
    asChangeOutDataRenkeiKubun(vIdx, 1);
}

//-->
</script>
<%
	
end sub
%>


<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/08 Ver 001 版数を001とする  by 田中
'*			  : 2011/05/17 Ver 11.5.17 申請情報・緊急連絡先情報の追加、お知らせ自動登録機能追加  by 高木
'*            : Rev 15.4.14 "営業所名称"と"営業所略称"における禁則文字種の追加 by 藤本
'*            : Rev 16.4.4  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'*            : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'*            : Rev 24.1.18　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
'************************************************************************
Dim agstrShiiresakiNm		'仕入先名称
Dim apstrEnable
Dim xFontColor1				'--- 申請項目の文字色設定（項目名）
Dim xFontColor2				'--- 申請項目の文字色設定（取得データ）
	
    'アクセスログの出力
    Call csWriteAccessLog("仕入先営業所マスタ")

	call asCreateComboSQL
	
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if
	
	'M_仕入先存在チェック
	xStr ="Select 発注区分 from M_仕入先 where 仕入先CD = " & aglngShiiresakiCd
	
	call asHTML_HEADDER
			
	if cfGetSearchData(xStr,aglngDefHattyuList,true) <> SQL_SUCCESS then
		'HTML作成
		'データがすでに削除されている時の処理
		%>
		<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center"><td nowrap align="center">
		<center>
		<font color="red"><strong>仕入先コード「<% = aglngShiiresakiCd %>」は、他のユーザにより<br>
		データが削除されています</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%		
		exit sub
	end if

	'データベース接続
	call cfConnectDatabase
	
	'SQL文作成
	xStr =""
	xStr = xStr & " Select M_仕入先営業所.*, M_仕入先営業所_申請.営業所CD as 申請営業所CD, M_仕入先営業所_申請.営業所名称 as 申請営業所名称"
	xStr = xStr & ", M_仕入先営業所_申請.営業所ｶﾅ名称 as 申請営業所ｶﾅ名称, M_仕入先営業所_申請.営業所略称 as 申請営業所略称"
	xStr = xStr & ", M_緊急連絡先_取引先.FAX1 as 緊急FAX, M_緊急連絡先_取引先.担当者 as 緊急担当窓口"
	xStr = xStr & ", M_緊急連絡先_取引先.電話番号 as 緊急電話番号, M_緊急連絡先_取引先.Eﾒｰﾙｱﾄﾞﾚｽ1 as 緊急ﾒｰﾙｱﾄﾞﾚｽ"
	xStr = xStr & ", M_仕入先営業所.ﾌｧｲﾙ出力先区分 AS ﾌｧｲﾙ出力先区分"
	xStr = xStr & " from M_仕入先営業所"
	xStr = xStr & " left join M_仕入先営業所_申請"
	xStr = xStr &  " on M_仕入先営業所.仕入先CD = M_仕入先営業所_申請.仕入先CD"
	xStr = xStr & " and M_仕入先営業所.営業所CD = M_仕入先営業所_申請.営業所CD"
	xStr = xStr & " and M_仕入先営業所_申請.反映済ﾌﾗｸﾞ = 0"
	xStr = xStr & " left join M_緊急連絡先_取引先"
	xStr = xStr &  " on M_仕入先営業所.仕入先CD = M_緊急連絡先_取引先.企業CD"
	xStr = xStr & " and M_仕入先営業所.営業所CD = M_緊急連絡先_取引先.枝"
	xStr = xStr & " and M_緊急連絡先_取引先.ID = (select min(ID) from M_緊急連絡先_取引先 "
	xStr = xStr &							" where 企業CD=" & aglngShiiresakiCd & " and 枝=" & aglngEigyosyoCd & ")"
	xStr = xStr & " where M_仕入先営業所.仕入先CD = " & aglngShiiresakiCd
	xStr = xStr &   " and M_仕入先営業所.営業所CD = " & aglngEigyosyoCd
	
	objRS.Open xStr,objConn
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		%>
		<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center">
		<td nowrap align="center">
		<center>
		<font color="red"><strong>営業所コード「<% = aglngEigyosyoCd %>」は、他のユーザにより<br>
		データが削除されています</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	else
        Dim xFileOutputKubun
        xFileOutputKubun = 1
        If Not IsNull(objRS("ﾌｧｲﾙ出力先区分")) Then
            If Not IsNumeric(objRS("ﾌｧｲﾙ出力先区分")) Then
                xFileOutputKubun = CLng(objRS("ﾌｧｲﾙ出力先区分").value)
            End If
        End If

        'ファイル出力先区分の初期値取得
        aglngOutDataRenkeiKubun = afOutRenkeiDataCheck(xFileOutputKubun)

        'データ取得成功時アクセスログの出力
        Call csWriteAccessLogSuccess("仕入先営業所マスタ")

		'HTML作成
		%>
		<body onload="frmKakunin.txtEigyosyoNm.focus();afSetimg();afHattyuListChanged();">
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center">
		<td nowrap align="center">
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase">
		<table width="495px" height="26px" align="center" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		  <tr>
		    <td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所コード</font></td>
		    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;<label><% = objRS("営業所CD") %></label>
				<input type="hidden" name="txtEigyosyoCd" value="<% = objRS("営業所CD") %>">
				<input type="hidden" name="hidtxtEigyosyoCd" value="<% = objRS("営業所CD") %>">
			</td></tr>
		<%
		  '--- 申請有りであれば表示
		  if agintReflectUpdatedFlg = "0" and objRS("申請営業所CD") <> "" then		  
			'--- 文字色制御
			if isnull(objRS("申請営業所名称")) or objRS("申請営業所名称") <> objRS("営業所名称") then
				  xFontColor1 = "red"
				  xFontColor2 = "red"
			else
				  xFontColor1 = "white"
				  xFontColor2 = "black"
			end if
		%>
		  <tr>
		    <td height="26px" bgcolor="FFCD35">
				<font color="red">営業所名称(申)</font></td>
		    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<label><font color="<%=xFontColor2%>">&nbsp;<% = objRS("申請営業所名称") %></font></label>
				<input type="hidden" name="hidEigyosyoNm_Shinsei" value="<% = objRS("申請営業所名称") %>">
		  </tr>
		<%end if%>
		  <tr>
		    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所名称</font></td>
		    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtEigyosyoNm" value="<% = objRS("営業所名称") %>" style="HEIGHT: 22px; WIDTH: 160px" maxlength="30" type="search">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		<%
		  '--- 申請有りであれば表示
		  if agintReflectUpdatedFlg = "0" and objRS("申請営業所CD") <> "" then		  
			'--- 文字色制御
			if isnull(objRS("申請営業所ｶﾅ名称")) or objRS("申請営業所ｶﾅ名称") <> objRS("営業所カナ名称") then
				  xFontColor1 = "red"
				  xFontColor2 = "red"
			else
				  xFontColor1 = "white"
				  xFontColor2 = "black"
			end if
		%>
		  <tr>
		    <td height="26px" bgcolor="FFCD35"><font color="red">営業所カナ名称(申)</font>
		    </td>
		    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<label><font color="<%=xFontColor2%>">&nbsp;<% = objRS("申請営業所ｶﾅ名称") %></font></label>
				<input type="hidden" name="hidEigyosyoKana_Shinsei" value="<% = objRS("申請営業所ｶﾅ名称") %>">
		  </tr>
		<%end if%>
		  <tr>
		    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所カナ名称</font></td>
		    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtEigyosyoKana" value="<% = objRS("営業所カナ名称") %>" style="HEIGHT: 22px; WIDTH: 150px" maxlength="20" type="search">
			    <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		<%
		  '--- 申請有りであれば表示
		  if agintReflectUpdatedFlg = "0" and objRS("申請営業所CD") <> "" then		  
			'--- 文字色制御
			if isnull(objRS("申請営業所略称")) or objRS("申請営業所略称") <> objRS("営業所略称") then
				  xFontColor1 = "red"
				  xFontColor2 = "red"
			else
				  xFontColor1 = "white"
				  xFontColor2 = "black"
			end if
		%>
		  <tr>
		    <td height="26px" bgcolor="FFCD35"><font color="red">営業所略称(申)</font>
			</td>
		    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<label><font color="<%=xFontColor2%>">&nbsp;<% = objRS("申請営業所略称") %></font></label>
				<input type="hidden" name="hidEigyosyoRyaku_Shinsei" value="<% = objRS("申請営業所略称") %>">
		  </tr>
		<%end if%>
		  <tr>
		    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所略称</font></td>
		    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtEigyosyoRyaku" value="<% = objRS("営業所略称") %>" style="HEIGHT: 22px; WIDTH: 160px" maxlength="30" type="search">
			    <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		  <tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">代表者名</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtDaihyoNm" value="<% = objRS("代表者名") %>" style="HEIGHT: 22px; WIDTH: 150px" maxlength="20" type="search">
			    <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		  <tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地郵便番号</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtPostNo" value="<% = objRS("所在地郵便番号") %>" style="HEIGHT: 22px; WIDTH: 80px" maxlength="8">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(例) 999-9999</td></tr>
		  <tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地１</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAddress1Nm" value="<% = objRS("所在地１") %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type="search">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		  <tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地２</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAddress2Nm" value="<% = objRS("所在地２") %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type="search">
			</td></tr>       
		  <tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">電話番号</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtTelNo" value="<% = objRS("電話番号") %>" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type="search">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(例) 999-999-9999</td></tr>
		  <tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">FAX番号</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtFaxNo" value="<% = objRS("FAX番号") %>" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type="search">
				(例) 999-999-9999</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspTantou" value="<% = objRS("ASP担当窓口") %>" style="HEIGHT: 22px; WIDTH: 150px" maxlength="20" type="search">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(氏名)</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口連絡先</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspRenrakusaki" value="<% = objRS("ASP担当窓口連絡先") %>" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type="search">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(例) 999-999-9999</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspMail" value="<% = objRS("ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ") %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type="search">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口副窓口</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspSubTantou" value="<% = objRS("ASP担当窓口副窓口") %>" style="HEIGHT: 22px; WIDTH: 150px" maxlength="20" type="search">(氏名)
			</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口副窓口連絡先</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspSubRenrakusaki" value="<% = objRS("ASP担当窓口副窓口連絡先") %>" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type="search">(例) 999-999-9999
			</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspSubMail" value="<% = objRS("ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ") %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type="search">
			</td></tr>
			<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注区分</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<select size="1" name="selHattyuList" style="HEIGHT: 22px; WIDTH: 100px" onchange="afSetimg(); afHattyuListChanged();">
					<%
					select Case cint(objRS("発注区分"))
					Case 0%>
						<option value="2">ＷＥＢ</option>
						<option value="0" selected>ＷＥＢ(DAT)</option>
						<option value="1">ＦＴＰ</option>
						<option value="3">ＦＡＸ</option>
						<option value="4">不参加</option>
						<%
					Case 1%>
						<option value="2">ＷＥＢ</option>
						<option value="0">ＷＥＢ(DAT)</option>
						<option value="1" selected>ＦＴＰ</option>
						<option value="3">ＦＡＸ</option>
						<option value="4">不参加</option>
						<%
					Case 2%>
						<option value="2" selected>ＷＥＢ</option>
						<option value="0">ＷＥＢ(DAT)</option>
						<option value="1">ＦＴＰ</option>
						<option value="3">ＦＡＸ</option>
						<option value="4">不参加</option>
						<%
					Case 3%>
						<option value="2">ＷＥＢ</option>
						<option value="0">ＷＥＢ(DAT)</option>
						<option value="1">ＦＴＰ</option>
						<option value="3" selected>ＦＡＸ</option>
						<option value="4">不参加</option>
						<%
					Case 4%>
						<option value="2">ＷＥＢ</option>
						<option value="0">ＷＥＢ(DAT)</option>
						<option value="1">ＦＴＰ</option>
						<option value="3">ＦＡＸ</option>
						<option value="4" selected>不参加</option>
						<%
					End select
					%>
				</select>		
			</td></tr> 
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">TOHO連携受注ファイル形式区分</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<select size="1" name="jutyuFileKbn" style="HEIGHT: 22px; WIDTH: 100px">
					<%	if cint(objRS("受注ファイル区分"))=1 then	%>
								<option value="1" selected>ＤＡＴ</option>
								<option value="2">ＣＳＶ</option>
					<%	else	%>
								<option value="1">ＤＡＴ</option>
								<option value="2" selected>ＣＳＶ</option>
					<%	end if	%>
				</select>
			</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注FAX番号1</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="hattyuFax1" colspan="2">
				<input name="txtHattyuFax1" value="<% = objRS("発注FAX番号1") %>" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type="search">
				(例) 999-999-9999</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注FAX番号2</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="hattyuFax2" colspan="2">
				<input name="txtHattyuFax2" value="<% = objRS("発注FAX番号2") %>" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type="search">
				(例) 999-999-9999</td></tr>
	    <tr height="26px">
		    <td bgcolor=<%cwStr(MASTER_TABLE_TITLE) %>><font color="white">ファイル出力先区分</font></td>
		    <td nowrap bgcolor=<%cwStr(MASTER_TABLE_FIELD) %> colspan="2">
			    <select id="lngOutDataRenkeiKubun" name="lngOutDataRenkeiKubun" style = "width:200px;" onchange="asCheckServerPathMatch(this.value);">
				    <% Call csMakeTblList3(agstrOutDataRenkeiPath.RecordTbl, agstrOutDataRenkeiPath.RecordCnt, P_CON_OUTDATA_RENKEI_KANRI_OUTPUT_KBN, P_CON_OUTDATA_RENKEI_KANRI_DISPLAY_NAME, aglngOutDataRenkeiKubun, NULL,NULL ) %>
		        </select>
		    </td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">受注データサーバーパス</font></td>
			<td nowrap width="200px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idJutyupath">&nbsp;<% = objRS("受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ") %></td>
			<td nowrap width="115px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="button" name="btnJutyu" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(1,1);" style="width:48%" value="本部">
				<input type="button" name="btnJutyu2" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(1,2);" style="width:48%" value="営業所"></td></tr>
		<tr height="26px"> 
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">受注データローカルパス</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtJyutyulocal" value="<% = objRS("受注ﾃﾞｰﾀﾛｰｶﾙﾊﾟｽ") %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type='search'>
				<input name="txtJyutyusv" type="hidden" value="<% = objRS("受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ") %>"></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">出庫データサーバーパス</font></td>
			<td nowrap width="200px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idSyukkopath">&nbsp;<% = objRS("出庫ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ") %></td>
			<td nowrap width="115px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="button" name="btnJutyu" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(2,1);" style="width:48%" value="本部">
				<input type="button" name="btnJutyu2" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(2,2);" style="width:48%" value="営業所"></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">出庫データローカルパス</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtSyukkolocal" value="<% = objRS("出庫ﾃﾞｰﾀﾛｰｶﾙﾊﾟｽ") %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type='search'>
				<input name="txtSyukkosv" value="<% = objRS("出庫ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ") %>" type="hidden"></td></tr>
<!--2003/01/29 ADD_S-->
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">食材データサーバーパス</font></td>
			<td nowrap width="200px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idSyokuzaipath">&nbsp;<% = objRS("食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ") %></td>
			<td nowrap width="115px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="button" name="btnJutyu" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(3,1);" style="width:48%" value="本部">
				<input type="button" name="btnJutyu2" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(3,2);" style="width:48%" value="営業所"></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">食材データローカルパス</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtSyokuzailocal" value="<% = objRS("食材ﾃﾞｰﾀﾛｰｶﾙﾊﾟｽ") %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type='search'>
				<input name="txtSyokuzaisv" value="<% = objRS("食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ") %>" type="hidden"></td></tr>
<!--2003/01/29 ADD_E-->
	  <%'■緊急連絡先情報%>
		<tr height="27px">
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" colspan="3"><font color="white">緊急連絡先</font></td>
		</tr>
		<tr height="27px">
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】FAX</font></td>
		  <td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
		  	<input name="txtFaxNo_Kinkyu" value="<% = objRS("緊急FAX") %>" style="HEIGHT: 22px; WIDTH: 130px" maxlength="13" type="search">(例) 999-999-9999</td>
		</tr>
		<tr height="27px">
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】担当窓口</font></td>
		  <td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
		  	<input name="txtTantou_Kinkyu" value="<% = objRS("緊急担当窓口") %>" style="HEIGHT: 22px; WIDTH: 200px" maxlength="100" type="search">(氏名)</td>
		</tr>
		<tr height="27px">
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】電話番号</font></td>
		  <td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
		  	<input name="txtTelNo_Kinkyu" value="<% = objRS("緊急電話番号") %>" style="HEIGHT: 22px; WIDTH: 130px" maxlength="13" type="search">(例) 999-999-9999</td>
		</tr>
		<tr height="27px">
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】ﾒｰﾙｱﾄﾞﾚｽ</font></td>
		  <td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
		  	<input name="txtMail_Kinkyu" value="<% = objRS("緊急ﾒｰﾙｱﾄﾞﾚｽ") %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type="search">
		  </td>
		</tr>
		

		<input type="hidden" name="hidHattyuNm">
		<input type="hidden" name="hidJutyuFileKbnNm">
		<input type="hidden" name="hidJusinPath" value="<%=agstrJusinSVPath%>">
		<input type="hidden" name="hidSousinPath" value="<%=agstrSousinSVPath%>">
		<input type="hidden" name="hidSyokuzaiPath" value="<%=agstrSyokuzaiSVPath%>">  <!--2003/01/29 ADD-->

		<input type="hidden" name="hidShinseiChk" value="<% = agintShinseiChk %>">
		<input type="hidden" name="hidReflectUpdatedFlg" value="<% = agintReflectUpdatedFlg %>">
		<input type="hidden" name="hidEigyosyoCd_Shinsei" value="<% = objRS("申請営業所CD") %>">
		<input type="hidden" name="hidOutDataRenkeiKubun" value="<%cwStr(aglngOutDataRenkeiKubun) %>">
		<input type="hidden" name="hidFileOutputKubun" value="<% cwStr(agstrFileOutputKubun) %>">
		<input type="hidden" name="hidFileOutputKubunNm" value="<% cwStr(agstrFileOutputKubunNm) %>">
		</table>
		<table width="495px" align="center" >
		<tr>
		<%
		  if agintAspitInfoChk = "on" then
			agstrAspitInfoChecked = " checked"
		  else
			agstrAspitInfoChecked = ""
		  end if
		%>
		  <td align="left">
		  	<input type="checkbox" name="chkAspitInfo" <%= agstrAspitInfoChecked%>>&nbsp;<font color=red>ASPITからのお知らせを自動登録</td></tr>
		</table>
		<p>
		<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
		  <td align="center">
			<input type="button" value="更新" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
				if (afChkKakunin()){afSendName();frmKakunin.submit();}" id="btnKoushin"></td>
		<%if agintReflectUpdatedFlg = "0" and objRS("申請営業所CD") <> "" then%>
		  <td align="center">
			<input type="button" value="反映更新" style="HEIGHT: 25px; WIDTH: 110px" id="btnReflectUpdated" name="btnReflectUpdated" onclick="afReflectUpdated();"></td>
		<%end if%>
		  <td align="center">
			<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput" 
				onclick="asChangeOutDataRenkeiKubun(<%cwStr(aglngOutDataRenkeiKubun) %>, 1);reset();afSetimg();asPathRest();afHattyuListChanged();frmKakunin.hidEigyosyoCd_Shinsei.value;
		<%if agintReflectUpdatedFlg ="0" and objRS("申請営業所CD") <> "" then%>
			afBtnDisplay(1);
		<%end if%>
			frmKakunin.txtEigyosyoNm.focus();"></td>
		  <td align="center">
			<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="afChkAllKoumokuSql();frmKakunin.hidPhase.value=7;afSendName();frmKakunin.submit();" id="button2" name="btnDelete" <%=apstrEnable%>></td>
		<td align="center">
			<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmFukusya.submit();" id="button2" name="btnCopyAdd"></td>
		</table>
		</form>
	<!--複写登録-->
	<form action="meisai.asp" method="POST" name="frmFukusya" target="_self" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="4">
		<input type="hidden" name="hidShiiresakiCd" value="<% = objRS("仕入先CD") %>">		   
		<input type="hidden" name="hidEigyosyoCd" value="<% = objRS("営業所CD") %>">
	</form>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	
	call cfCloseDatabase
End sub
%>

<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/08 Ver 001 版数を001とする  by 田中
'*			  : 2011/05/17 Ver 11.5.17 申請情報・緊急連絡先情報の追加、お知らせ自動登録機能追加  by 高木
'*			  : 2011/05/20 Ver 11.5.20 仕入先マスタと処理を統一（2010/05/20 Rev 10.5.20 2003サーバ移行対応） by 高木
'*            : Rev 17.3.30 No.17_008 会員様個人情報の名称(企業・店舗・仕入先・営業所・メーカー)自動変更機能（s-54） by チュン
'*            : Rev 24.1.18　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
'************************************************************************
	Dim apstrTemp	'検索結果格納変数
	Dim apintRecCont	'更新レコード件数
	Dim xSql
	Dim xResult
    Dim xPreUpdateServerPath    '更新前のサーバーパス名
	Dim xShimeCheckFlg          '発注締チェック
	Dim xstrEigyouMeishou
on error resume next
	
	'M_仕入先存在チェック
	xStr ="Select 仕入先CD from M_仕入先 "
	xStr = xStr & "where 仕入先CD = " & aglngShiiresakiCd
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データベース接続
	call cfConnectDatabase

	'SQL文作成
	xStr ="Select * from M_仕入先営業所"
	xStr = xStr & " where 仕入先CD = " & aglngShiiresakiCd & " and 営業所CD = " & aglngEigyosyoCd

	objRS.Open xStr,objConn,3,3
    
    'サーバードライブ名取得
    xPreUpdateServerPath = CStr(objRS("ﾌｧｲﾙ出力先区分").value)

	call asHTML_HEADDER
		
	if objRS.EOF then
		'データがすでに削除されている時の処理
		%>
		<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center">
		<td nowrap align="center">
		<center><font color="red" ><strong>営業所コード「<% = aglngEigyosyoCd %>」は、他のユーザにより<br>
		データが削除されています</strong></font></center>
		</td></tr></table>
		</body>
		</html>
		<%
	else
        xstrEigyouMeishou = objRS("営業所名称")
		objRS.close
		
        'サーバーパスのドライブが変わっていなければ、発注締処理チェックを行わない		
        If xPreUpdateServerPath <> agstrFileOutputKubun Then
            xShimeCheckFlg = True
        Else
            xShimeCheckFlg = False
        End If

        '発注締チェック
        If xShimeCheckFlg Then
            If Not afCheckHacchuJime Then
                Exit Sub        
            End If
        End If


		if cint(aglngselHattyuList)=1 or cint(aglngselHattyuList)=0 then
			if not(asDriveChk()) then 
'--- ▼ 処理ｺﾒﾝﾄ（仕入先マスタと処を理統一） del_2011/5/20 tak ---
''				WshNetwork.RemoveNetworkDrive agstrDriveName
''				Set WshNetwork = Nothing
''				xSql = "UPDATE WN_ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ管理 SET"
''				xSql = xSql & " 切断日時='" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
''				xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
''				xSql = xSql & " AND 作成日時='" & agstrCreateDate & "'"
''				objConn.execute xSql
'--- ▲ del_2011/5/20 tak ---
				exit sub
			end if
	
'--- ▼ 処理ｺﾒﾝﾄ（仕入先マスタと処を理統一） del_2011/5/20 tak ---
''			'共有ドライブを削除
''			WshNetwork.RemoveNetworkDrive agstrDriveName
''			Set WshNetwork = Nothing
''			xSql = "UPDATE WN_ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ管理 SET"
''			xSql = xSql & " 切断日時='" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
''			xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
''			xSql = xSql & " AND 作成日時='" & agstrCreateDate & "'"
''			objConn.execute xSql
'--- ▲ del_2011/5/20 tak ---
		end if
		'データ更新
'		objRS("営業所名称") = agstrEigyosyoNm
'		objRS("営業所カナ名称") = agstrEigyosyoKana
'		objRS("営業所略称") = agstrEigyosyoRyaku
'		objRS("代表者名") = agstrDaihyoNm
'		objRS("所在地郵便番号") = agstrPostNo
'		objRS("所在地１") = agstrAddress1Nm
'		objRS("所在地２") = agstrAddress2Nm
'		objRS("電話番号") = agstrTelNo
'		objRS("FAX番号") = agstrFaxNo
'		objRS("ASP担当窓口") = agstrAspTantou				
'		objRS("ASP担当窓口連絡先") =	agstrAspRenrakusaki		
'		objRS("ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ") = agstrAspMail			
'		objRS("ASP担当窓口副窓口") = agstrAspSubTantou			
'		objRS("ASP担当窓口副窓口連絡先") = agstrAspSubRenrakusaki	
'		objRS("ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ") = agstrAspSubMail				
'		objRS("発注区分") = aglngselHattyuList
'		objRS("発注FAX番号1") = aglngHattyuFax1
'		objRS("発注FAX番号2") = aglngHattyuFax2
'		objRS("受注データサーバーパス") = agstrJyutyusv
'		objRS("受注データローカルパス") = agstrJyutyulocal 
'		objRS("出庫データサーバーパス") = agstrSyukkosv
'		objRS("出庫データローカルパス") = agstrSyukkolocal
'		objRS("ユーザID") = aglngUserCd
'		objRS("更新日付") = cfSetDatetime() 
'		objRS.Update 

		'--- トランザクション処理
		objConn.BeginTrans



		'■M_仕入先営業所
		xStr = "UPDATE M_仕入先営業所 SET "
		xStr = xStr & "営業所名称 = '" & agstrEigyosyoNm & "',"
		xStr = xStr & "営業所カナ名称 = '" & agstrEigyosyoKana & "',"
		xStr = xStr & "営業所略称 = '" & agstrEigyosyoRyaku & "',"
		xStr = xStr & "代表者名 = '" & agstrDaihyoNm & "',"
		xStr = xStr & "所在地郵便番号 = '" & agstrPostNo & "',"
		xStr = xStr & "所在地１ = '" & agstrAddress1Nm & "',"
		xStr = xStr & "所在地２ = '" & agstrAddress2Nm & "',"
		xStr = xStr & "電話番号 = '" & agstrTelNo & "',"
		xStr = xStr & "FAX番号 = '" & agstrFaxNo & "',"
		xStr = xStr & "ASP担当窓口 = '" & agstrAspTantou & "',"				
		xStr = xStr & "ASP担当窓口連絡先 = '" & agstrAspRenrakusaki & "',"		
		xStr = xStr & "ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ = '" & agstrAspMail & "',"			
		xStr = xStr & "ASP担当窓口副窓口 = '" & agstrAspSubTantou & "',"			
		xStr = xStr & "ASP担当窓口副窓口連絡先 = '" & agstrAspSubRenrakusaki & "',"	
		xStr = xStr & "ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ = '" & agstrAspSubMail & "',"				
		xStr = xStr & "発注区分 = " & aglngselHattyuList & ","
		xStr = xStr & "受注ファイル区分 = " & aglngJutyuFileKbn & ","
		xStr = xStr & "発注FAX番号1 = '" & aglngHattyuFax1 & "',"
		xStr = xStr & "発注FAX番号2 = '" & aglngHattyuFax1 & "',"
		xStr = xStr & "受注データサーバーパス = '" & agstrJyutyusv & "',"
		xStr = xStr & "受注データローカルパス = '" & agstrJyutyulocal & "'," 
		xStr = xStr & "出庫データサーバーパス = '" & agstrSyukkosv & "',"
		xStr = xStr & "出庫データローカルパス = '" & agstrSyukkolocal & "',"
'2003/01/29 ADD_S
		xStr = xStr & "食材データサーバーパス = '" & agstrSyokuzaisv & "',"
		xStr = xStr & "食材データローカルパス = '" & agstrSyokuzailocal & "',"
'2003/01/29 ADD_E
		xStr = xStr & "ﾌｧｲﾙ出力先区分 = " & agstrFileOutputKubun & ","
		xStr = xStr & "ユーザID = '" & aglngUserCd & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime() & "'"
		xStr = xStr & " where 仕入先CD = " & aglngShiiresakiCd & " and 営業所CD = " & aglngEigyosyoCd

		objConn.EXECUTE xStr,apintRecCont
	
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if

        
         '画面.営業所名称を変更した場合、ユーザ情報の更新を行う
        '☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
        '☆ M_ユ―ザ更新
        '☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆

        '名称修正がある場合
        if (xstrEigyouMeishou <> agstrEigyosyoNm) then
            xStr = " "
            xStr = xStr & " UPDATE M_ユーザ SET "
		    xStr = xStr &  " 店舗名称   = '" & agstrEigyosyoNm & "'"
		    xStr = xStr & ", 更新日付   =  '" & cfSetDatetime() & "'"
		    xStr = xStr & " where 企業CD = " & aglngShiiresakiCd 
		    xStr = xStr & " and 店舗CD    = " & aglngEigyosyoCd 
            xStr = xStr & " and 利用者区分    = " & CON_SIIRE

            objConn.EXECUTE xStr,apintRecCont
            
            if err<>0 then
			'ﾒｯｾｰｼﾞ表示
                Call csOutputLogTxt(Err.Number,"asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf120")
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(99)
				objConn.RollbackTrans
				exit sub
			else
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
        end if

		'■M_仕入先営業所_申請
		if agintReflectUpdatedFlg > "0" then
			xStr = ""
			xStr = xStr & " UPDATE M_仕入先営業所_申請 SET "
			xStr = xStr &  " 反映済ﾌﾗｸﾞ = 1"
			xStr = xStr & ", 更新日付 = '" & cfSetDatetime() & "'"
			xStr = xStr & " where 仕入先CD = " & aglngShiiresakiCd
			xStr = xStr &   " and 営業所CD = " & aglngEigyosyoCd
			xStr = xStr &   " and 反映済ﾌﾗｸﾞ = 0"

			objConn.EXECUTE xStr,apintRecCont

			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(99)
				objConn.RollbackTrans
				exit sub
			else
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
		end if
		
       

		
		'■M_緊急連絡先_取引先
		'--- 該当データの有無確認
		xStr = ""
		xStr = xStr & " Select * from M_緊急連絡先_取引先"
		xStr = xStr & " where 企業CD = " & aglngShiiresakiCd
		xStr = xStr &   " and 枝 = " & aglngEigyosyoCd

		objRS.Open xStr,objConn,3,3

		if objRS.EOF then
			'--- 登録処理
			xStr = ""
			xStr = xStr & " INSERT INTO M_緊急連絡先_取引先 ("
			xStr = xStr & " 企業CD, 枝, 郵便番号"
			xStr = xStr & ", 住所, 住所２, 会社名"
			xStr = xStr & ", FAX1, Eﾒｰﾙｱﾄﾞﾚｽ1, 電話番号"
			xStr = xStr & ", 担当者"
			xStr = xStr & " ) VALUES ("
			xStr = xStr & aglngShiiresakiCd & "," & aglngEigyosyoCd & ", '" & agstrPostNo & "'"
			xStr = xStr & ", '" & agstrAddress1Nm & "', '" & agstrAddress2Nm & "', '" & agstrEigyosyoNm & "'"
			xStr = xStr & ", '" & agstrFaxNo_Kinkyu & "', '" & agstrMail_Kinkyu & "', '" & agstrTelNo_Kinkyu & "'"
			xStr = xStr & ", '" & agstrTantou_Kinkyu & "'"			
			xStr = xStr & ")"
		else
			'--- 更新処理
			xStr = ""
			xStr = xStr & " UPDATE M_緊急連絡先_取引先 SET "
			xStr = xStr &  " 郵便番号   = '" & agstrPostNo & "'"
			xStr = xStr & ", 住所       = '" & agstrAddress1Nm & "'"
			xStr = xStr & ", 住所２     = '" & agstrAddress2Nm & "'"
			xStr = xStr & ", 会社名     = '" & agstrEigyosyoNm & "'"
			xStr = xStr & ", FAX1       = '" & agstrFaxNo_Kinkyu & "'"
			xStr = xStr & ", Eﾒｰﾙｱﾄﾞﾚｽ1 = '" & agstrMail_Kinkyu & "'"
			xStr = xStr & ", 電話番号   = '" & agstrTelNo_Kinkyu & "'"
			xStr = xStr & ", 担当者     = '" & agstrTantou_Kinkyu & "'"
			xStr = xStr & " where 企業CD = " & aglngShiiresakiCd
			xStr = xStr &   " and 枝 = " & aglngEigyosyoCd
			xStr = xStr &   " and ID = (select min(ID) from M_緊急連絡先_取引先 "
			xStr = xStr &			   " where 企業CD=" & aglngShiiresakiCd & " and 枝=" & aglngEigyosyoCd & ")"
		end if
		
		objConn.EXECUTE xStr,apintRecCont

		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			objConn.CommitTrans
		end if
		objRS.close
		
		'■MP_お知らせ
		if agintAspitInfoChk = "on" then
			'--- aspitinfo(引数：変更ﾏｽﾀ,企業CD,企業名称,店舗CD,店舗名称,FAX番号,担当窓口,電話番号,ﾒｰﾙｱﾄﾞﾚｽ,請求情報判断ﾌﾗｸ)
			'--- ※変更ﾏｽﾀ=4（仕入先ﾏｽ=2 / 店舗ﾏｽﾀ=4/ﾒｰｶｰﾏｽﾀ=6/ 仕入先営業所ﾏｽﾀ=7）
			xResult = aspitinfo(7,aglngShiiresakiCd,aglngShiiresakiNm,aglngEigyosyoCd,agstrEigyosyoNm, _
								agstrFaxNo_Kinkyu,agstrTantou_Kinkyu,agstrTelNo_Kinkyu,agstrMail_Kinkyu,1)
			select case xResult
				case 0	'--- 正常終了
				case 1	'--- ユーザーなし
					call asDisplayMsg(27)
					exit sub
				case 2	'--- エラー
					call asDisplayMsg(26)
					exit sub
				case else
					call asDisplayMsg(26)
					exit sub
			end select
		end if
		
		call asDisplayMsg(6)
	end if
	
	call cfCloseDatabase
End sub
%>

<%
function afProcedureSeikyuKaiso2()
'************************************************************************
'*  関数名      : function afProcedureSeikyuKaiso2()
'*  機能概要    : プロシージャ実行して(aspitdbext2012.aspit_seikyu.dbo.M_請求階層2)データ更新
'*  引数        : 無し
'*  戻り値      : True : 成功  ,  False : 失敗
'*  備考        :
'*  更新履歴    : Rev 23.2.7　V2A9-458 請求システムID発行・紐付け機能（s-1203）by メーダーヴィ
'************************************************************************
	Dim xSql
	Dim apstrDetail

    afProcedureSeikyuKaiso2 = false

    On Error Resume Next

    'プロシージャを実行
    xSql = ""
	xSql = xSql & "EXEC [dbo].[PM_請求システム連携_請求階層2] "
	xSql = xSql & " @numUserKbn=2"
	xSql = xSql & ",@numKaisou1Cd=" &aglngShiiresakiCd 
    xSql = xSql & ",@numKaisou2Cd=" &aglngEigyosyoCd 

    'クエリ実行
	objConn.execute xSql

    'DBエラー発生時処理
	If err<>0 Then
		apstrDetail = "afProcedureSeikyuKaiso2(meisai.asp):" & err.Description & "【SQL】" & xSql
		Call csOutputLogTxt(err.number, apstrDetail, "Error", Session("PROCID"))
        Call csInsErrLog(2, "請求システムマスタ連携_異常終了。[PM_請求システム連携_請求階層2]の再実行が必要です。【SQL】："& xSql)
		apintErrCd = 99
		Exit Function
	End If

    afProcedureSeikyuKaiso2 = true

End function
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  機能概要　: 新規登録時のHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/08 Ver 001 版数を001とする  by 田中
'*			  : 2011/05/17 Ver 11.5.17 申請情報・緊急連絡先情報の追加、お知らせ自動登録機能追加  by 高木
'*            : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'*            : Rev 24.1.18　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
'************************************************************************

	'HTML文作成
	call asCreateComboSQL
	call asHTML_HEADDER
    
	'M_仕入先存在チェック
	xStr ="Select 発注区分 from M_仕入先 where 仕入先CD = " & aglngShiiresakiCd			
	if cfGetSearchData(xStr,aglngDefHattyuList,true) <> SQL_SUCCESS then
		'HTML作成
		'データがすでに削除されている時の処理
		%>
		<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center"><td nowrap align="center">
		<center>
		<font color="red" ><strong>仕入先コード「<% = aglngShiiresakiCd %>」は、他のユーザにより<br>
		データが削除されています</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%		
		exit sub
	end if
            
    'ファイル出力先区分の初期値取得
    aglngOutDataRenkeiKubun = afOutRenkeiDataCheck(CLng(agstrFileOutputKubun))

	%>
	<body onload="frmKakunin.txtEigyosyoCd.focus(); afHattyuListChanged();">
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
	<td nowrap align="center">
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase">
	<table width="495px" height="26px" ALIGN="center" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所コード</font></td>
	    <td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input name="txtEigyosyoCd" style="text-align:right" style="HEIGHT: 22px; WIDTH: 40px" maxlength="3"onblur="asPathSet();">
			<input type="hidden" name="hidtxtEigyosyoCd" value="">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所名称</font></td>
	    <td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input name="txtEigyosyoNm" style="HEIGHT: 22px; WIDTH: 160px" maxlength="30" type="search" >
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所カナ名称</font></td>
	    <td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input name="txtEigyosyoKana" style="HEIGHT: 22px; WIDTH: 150px" maxlength="20" type="search">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所略称</font></td>
	    <td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input name="txtEigyosyoRyaku" style="HEIGHT: 22px; WIDTH: 160px" maxlength="30" type="search">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
	  <tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">代表者名</font></td>
		<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input name="txtDaihyoNm" style="HEIGHT: 22px; WIDTH: 150px" maxlength="20" type="search">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
	  <tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地郵便番号</font></td>
		<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input name="txtPostNo" style="HEIGHT: 22px; WIDTH: 80px" maxlength="8">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(例) 999-9999</td></tr>
	  <tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地１</font></td>
		<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input name="txtAddress1Nm" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type="search">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
	  <tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地２</font></td>
		<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input name="txtAddress2Nm" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type="search">
			</td></tr>
	  <tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">電話番号</font></td>
		<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input name="txtTelNo" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type="search">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(例) 999-999-9999</td></tr>
	  <tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">FAX番号</font></td>
		<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input name="txtFaxNo" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type="search">
			(例) 999-999-9999</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspTantou" style="HEIGHT: 22px; WIDTH: 150px" maxlength="20" type="search">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(氏名)</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口連絡先</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspRenrakusaki" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type="search">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(例) 999-999-9999</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspMail" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type="search">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口副窓口</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspSubTantou" style="HEIGHT: 22px; WIDTH: 150px" maxlength="20" type="search">(氏名)
			</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口副窓口連絡先</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspSubRenrakusaki" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type="search">(例) 999-999-9999
			</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspSubMail" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type="search">
			</td></tr>
	  <tr>
		<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注区分</font></td>
		<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<select size="1" name="selHattyuList" style="HEIGHT: 22px; WIDTH: 100px" onchange="afSetimg(); afHattyuListChanged();">
<%
					select Case cint(aglngDefHattyuList)
					Case 0%>
						<option value="2">ＷＥＢ</option>
						<option value="0" selected>ＷＥＢ(DAT)</option>
						<option value="1">ＦＴＰ</option>
						<option value="3">ＦＡＸ</option>
						<option value="4">不参加</option>
						<%
					Case 1%>
						<option value="2">ＷＥＢ</option>
						<option value="0">ＷＥＢ(DAT)</option>
						<option value="1" selected>ＦＴＰ</option>
						<option value="3">ＦＡＸ</option>
						<option value="4">不参加</option>
						<%
					Case 2%>
						<option value="2" selected>ＷＥＢ</option>
						<option value="0">ＷＥＢ(DAT)</option>
						<option value="1">ＦＴＰ</option>
						<option value="3">ＦＡＸ</option>
						<option value="4">不参加</option>
						<%
					Case 3%>
						<option value="2">ＷＥＢ</option>
						<option value="0">ＷＥＢ(DAT)</option>
						<option value="1">ＦＴＰ</option>
						<option value="3" selected>ＦＡＸ</option>
						<option value="4">不参加</option>
						<%
					Case 4%>
						<option value="2">ＷＥＢ</option>
						<option value="0">ＷＥＢ(DAT)</option>
						<option value="1">ＦＴＰ</option>
						<option value="3">ＦＡＸ</option>
						<option value="4" selected>不参加</option>
						<%
					End select
					%>
			</select>		
		</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">TOHO連携受注ファイル形式区分</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<select size="1" name="jutyuFileKbn" style="HEIGHT: 22px; WIDTH: 100px" disabled>
					<%	if cint(aglngJutyuFileKbn)=1 then	%>
								<option value="1" selected>ＤＡＴ</option>
								<option value="2">ＣＳＶ</option>
					<%	else	%>
								<option value="1">ＤＡＴ</option>
								<option value="2" selected>ＣＳＶ</option>
					<%	end if	%>
				</select>
			</td></tr>
	  	<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注FAX番号1</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="hattyuFax1" colspan="2">
				<input name="txtHattyuFax1" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type="search">
				(例) 999-999-9999</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注FAX番号2</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="hattyuFax2" colspan="2">
				<input name="txtHattyuFax2" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type="search">
				(例) 999-999-9999</td></tr>
	    <tr height="26px">
		    <td bgcolor=<%cwStr(MASTER_TABLE_TITLE) %>><font color="white">ファイル出力先区分</font></td>
		    <td nowrap bgcolor=<%cwStr(MASTER_TABLE_FIELD) %> colspan="2">
			    <select id="lngOutDataRenkeiKubun" name="lngOutDataRenkeiKubun" style = "width:200px;" onchange="asCheckServerPathMatch(this.value);">
				    <% Call csMakeTblList3(agstrOutDataRenkeiPath.RecordTbl, agstrOutDataRenkeiPath.RecordCnt, P_CON_OUTDATA_RENKEI_KANRI_OUTPUT_KBN, P_CON_OUTDATA_RENKEI_KANRI_DISPLAY_NAME, aglngOutDataRenkeiKubun, NULL,NULL ) %>
		        </select>
		    </td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">受注データサーバーパス</font></td>
			<td nowrap width="200px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idJutyupath">&nbsp;<% = agstrJyutyusv %></td>
			<td nowrap width="115px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="button" name="btnJutyu" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(1,1);" style="width:48%" value="本部">
				<input type="button" name="btnJutyu2" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(1,2);" style="width:48%" value="営業所"></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">受注データローカルパス</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtJyutyulocal" value="<% = agstrJyutyulocal %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type='search'>
				<input name="txtJyutyusv" type="hidden" value="<% = agstrJyutyusv %>"></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">出庫データサーバーパス</font></td>
			<td nowrap width="200px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idSyukkopath">&nbsp;<% = agstrSyukkosv %></td>
			<td nowrap width="115px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="button" name="btnJutyu" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(2,1);" style="width:48%" value="本部">
				<input type="button" name="btnJutyu2" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(2,2);" style="width:48%" value="営業所"></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">出庫データローカルパス</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtSyukkolocal" value="<% = agstrSyukkolocal %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type='search'>
				<input name="txtSyukkosv" value="<% = agstrSyukkosv %>" type="hidden"></td></tr>
<!--2003/01/29 ADD_S-->
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">食材データサーバーパス</font></td>
			<td nowrap width="200px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idSyokuzaipath">&nbsp;<% = agstrSyokuzaisv %></td>
			<td nowrap width="115px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="button" name="btnJutyu" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(3,1);" style="width:48%" value="本部">
				<input type="button" name="btnJutyu2" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(3,2);" style="width:48%" value="営業所"></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">食材データローカルパス</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtSyokuzailocal" value="<% = agstrSyokuzailocal %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type='search'>
				<input name="txtSyokuzaisv" value="<% = agstrSyokuzaisv %>" type="hidden"></td></tr>
<!--2003/01/29 ADD_E-->
	  <%'■緊急連絡先情報%>
		<tr height="27px">
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" colspan="3"><font color="white">緊急連絡先</font></td>
		</tr>
		<tr height="27px">
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】FAX</font></td>
		  <td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
		  	<input name="txtFaxNo_Kinkyu" style="HEIGHT: 22px; WIDTH: 130px" maxlength="13" type="search">(例) 999-999-9999</td>
		</tr>
		<tr height="27px">
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】担当窓口</font></td>
		  <td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
		  	<input name="txtTantou_Kinkyu" style="HEIGHT: 22px; WIDTH: 200px" maxlength="100" type="search">(氏名)</td>
		</tr>
		<tr height="27px">
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】電話番号</font></td>
		  <td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
		  	<input name="txtTelNo_Kinkyu" style="HEIGHT: 22px; WIDTH: 130px" maxlength="13" type="search">(例) 999-999-9999</td>
		</tr>
		<tr height="27px">
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】ﾒｰﾙｱﾄﾞﾚｽ</font></td>
		  <td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
		  	<input name="txtMail_Kinkyu" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type="search">
		  </td>
		</tr>
		
		<input type="hidden" name="hidHattyuNm">
		<input type="hidden" name="hidJutyuFileKbnNm">
		<input type="hidden" name="hidJusinPath" value="<%=agstrJusinSVPath%>">
		<input type="hidden" name="hidSousinPath" value="<%=agstrSousinSVPath%>">
		<input type="hidden" name="hidSyokuzaiPath" value="<%=agstrSyokuzaiSVPath%>"> <!--2003/01/29 ADD-->
		<input type="hidden" name="hidOutDataRenkeiKubun" value="<%cwStr(aglngOutDataRenkeiKubun) %>">
		<input type="hidden" name="hidFileOutputKubun" value="<% cwStr(agstrFileOutputKubun) %>">
		<input type="hidden" name="hidFileOutputKubunNm" value="<% cwStr(agstrFileOutputKubunNm) %>">
	</table>
	<table width="495px" align="center" >
	<tr>
	<%
	  if agintAspitInfoChk = "on" then
		agstrAspitInfoChecked = " checked"
	  else
		agstrAspitInfoChecked = ""
	  end if
	%>
	  <td align="left">
	  	<input type="checkbox" name="chkAspitInfo" <%= agstrAspitInfoChecked%>>&nbsp;<font color=red>ASPITからのお知らせを自動登録</td></tr>
	</table>
	<p>
	<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
	  <td nowrap align="center">
		<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="afSendMeisyou();frmKakunin.hidPhase.value=8;
				 if (afChkShinki()){afSendName();frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
	  <td nowrap align="center">
	  	<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput" 
			onclick="asChangeOutDataRenkeiKubun(<%cwStr(aglngOutDataRenkeiKubun) %>, 1);reset();afSetimg();asPathRest();frmKakunin.txtEigyosyoCd.focus();afHattyuListChanged()"></td>
	</table>
		<input type="hidden" name="hidShiiresakiNm">
	</form>
	</td></tr></table>
	</body>
	</html>
	<%
End sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/09 Ver 001 版数を001とする  by 田中
'************************************************************************
	Dim apstrTemp	'検索結果格納変数
	Dim apintRecCont	'更新レコード件数

on error resume next	'データベース接続
	
	'データベース接続
	call cfConnectDatabase
	
	'SQL文作成
	xStr ="Select 仕入先CD,営業所CD from M_仕入先営業所"
	xStr = xStr & " where 仕入先CD = " & aglngShiiresakiCd & " and 営業所CD = " & aglngEigyosyoCd
	
	objRS.Open xStr,objConn,3,3
	call asHTML_HEADDER
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		%>
		<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center">
		<td nowrap align="center">
		<center><font color="red" ><strong>営業所コード「<% = aglngEigyosyoCd %>」は、他のユーザにより<br>
		データが削除されています</strong></font></center>
		</td></tr></table>
		</body>
		</html>
		<%
	else
		'データ削除
'		objRS.Delete
		
		'--- トランザクション処理
		objConn.BeginTrans
		
		'■M_仕入先営業所
		xStr ="DELETE from M_仕入先営業所 where 仕入先CD = " & aglngShiiresakiCd & " and 営業所CD = " & aglngEigyosyoCd
	
		objConn.execute xStr,apintRecCont
		if err<>0 then
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			'ﾒｯｾｰｼﾞ表示
			call asDisplayMsg(99)
			objConn.RollbackTrans
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)

			'■M_仕入先営業所_申請
			xStr ="DELETE from M_仕入先営業所_申請 where 仕入先CD = " & aglngShiiresakiCd & " and 営業所CD = " & aglngEigyosyoCd
	
			objConn.execute xStr,apintRecCont
			if err<>0 then
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				'ﾒｯｾｰｼﾞ表示
				call asDisplayMsg(99)
				objConn.RollbackTrans
			else
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)

				'■M_緊急連絡先_取引先
				xStr ="DELETE from M_緊急連絡先_取引先 where 企業CD = " & aglngShiiresakiCd & " and 枝 = " & aglngEigyosyoCd
	
				objConn.execute xStr,apintRecCont
				if err<>0 then
					CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					'ﾒｯｾｰｼﾞ表示
					call asDisplayMsg(99)
					objConn.RollbackTrans
				else
					CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					'ﾒｯｾｰｼﾞ表示
					call asDisplayMsg(5)
					objConn.CommitTrans
				end if
			end if
		end if
	end if
	
	call cfCloseDatabase
End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/08 Ver 001 版数を001とする  by 田中
'*			  : 2011/05/17 Ver 11.5.17 申請情報・緊急連絡先情報の追加、お知らせ自動登録機能追加  by 高木
'*			  : 2011/05/20 Ver 11.5.20 仕入先マスタと処理を統一（2010/05/20 Rev 10.5.20 2003サーバ移行対応） by 高木
'*			  : Rev 24.1.18　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
'************************************************************************
Dim apstrTemp	'検索結果格納変数
Dim apintRecCont	'更新レコード件数
Dim xSql
Dim xResult

on error resume next


	'データベース接続
	call cfConnectDatabase
	
	if cint(aglngselHattyuList)=1 or cint(aglngselHattyuList)=0 then
		if not(asDriveChk()) then 
'--- ▼ 処理ｺﾒﾝﾄ（仕入先マスタと処を理統一） del_2011/5/20 tak ---
''			WshNetwork.RemoveNetworkDrive agstrDriveName
''			Set WshNetwork = Nothing
''			xSql = "UPDATE WN_ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ管理 SET"
''			xSql = xSql & " 切断日時='" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
''			xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
''			xSql = xSql & " AND 作成日時='" & agstrCreateDate & "'"
''			objConn.execute xSql
'--- ▲ del_2011/5/20 tak ---
			exit sub
		end if
	
'--- ▼ 処理ｺﾒﾝﾄ（仕入先マスタと処を理統一） del_2011/5/20 tak ---
''		'共有ドライブを削除
''		WshNetwork.RemoveNetworkDrive agstrDriveName
''		Set WshNetwork = Nothing
''		xSql = "UPDATE WN_ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ管理 SET"
''		xSql = xSql & " 切断日時='" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
''		xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
''		xSql = xSql & " AND 作成日時='" & agstrCreateDate & "'"
''		objConn.execute xSql
'--- ▲ del_2011/5/20 tak ---
	end if
	call cfCloseDatabase
	
	'M_仕入先存在チェック
	xStr ="Select 仕入先CD from M_仕入先 "
	xStr = xStr & "where 仕入先CD = " & aglngShiiresakiCd
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if

	'データベース接続
	call cfConnectDatabase
		
	'データ重複チェック
	xStr ="Select 仕入先CD,営業所CD from M_仕入先営業所"
	xStr = xStr & " where 仕入先CD = " & aglngShiiresakiCd & " and 営業所CD = " & aglngEigyosyoCd
	
	objRS.Open xStr,objConn
	call asHTML_HEADDER
		
	if objRS.EOF = false then
		%>
		<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center">
		<td nowrap align="center">
		<center><font color="red"><strong>営業所コード「<% = aglngEigyosyoCd %>」は登録済みです</strong></font>
		<p>
		<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmJuhuku" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="3">
		<!--<input type="hidden" name="hidShiiresakiCd" value="<% = aglngShiiresakiCd %>">-->
		<input type="hidden" name="txtEigyosyoCd" value="<% = aglngEigyosyoCd %>">
		<input type="hidden" name="txtEigyosyoNm" value="<% = agstrEigyosyoNm %>">
		<input type="hidden" name="txtEigyosyoKana" value="<% = agstrEigyosyoKana %>">
		<input type="hidden" name="txtEigyosyoRyaku" value="<% = agstrEigyosyoRyaku %>">
		<input type="hidden" name="txtDaihyoNm" value="<% = agstrDaihyoNm %>">
		<input type="hidden" name="txtPostNo" value="<% = agstrPostNo %>">
		<input type="hidden" name="txtAddress1Nm" value="<% = agstrAddress1Nm %>">
		<input type="hidden" name="txtAddress2Nm" value="<% = agstrAddress2Nm %>">
		<input type="hidden" name="txtTelNo" value="<% = agstrTelNo %>">
		<input type="hidden" name="txtFaxNo" value="<% = agstrFaxNo %>">
		<input type="hidden" name="txtAspTantou" value="<% = agstrAspTantou %>">
		<input type="hidden" name="txtAspRenrakusaki" value="<% = agstrAspRenrakusaki %>">
		<input type="hidden" name="txtAspMail" value="<% = agstrAspMail %>">
		<input type="hidden" name="txtAspSubTantou" value="<% = agstrAspSubTantou %>">
		<input type="hidden" name="txtAspSubRenrakusaki" value="<% = agstrAspSubRenrakusaki %>">
		<input type="hidden" name="txtAspSubMail" value="<% = agstrAspSubMail %>">
		<input type="hidden" name="selHattyuList" value="<% = aglngselHattyuList %>">
		<input type="hidden" name="jutyuFileKbn" value="<% = aglngJutyuFileKbn %>">
		<input type="hidden" name="txtHattyuFax1" value="<% = aglngHattyuFax1 %>">
		<input type="hidden" name="txtHattyuFax2" value="<% = aglngHattyuFax2 %>"> 
		<input type="hidden" name="txtJyutyusv" value="<% = agstrJyutyusv %>">
		<input type="hidden" name="txtJyutyulocal" value="<% = agstrJyutyulocal %>">
		<input type="hidden" name="txtSyukkosv" value="<% = agstrSyukkosv %>">
		<input type="hidden" name="txtSyukkolocal" value="<% = agstrSyukkolocal %>">
		<input type="hidden" name="txtSyokuzaisv" value="<% = agstrSyokuzaisv %>">	<!--2003/01/29 ADD-->
		<input type="hidden" name="txtSyokuzailocal" value="<% = agstrSyokuzailocal %>">	<!--2003/01/29 ADD-->
		<input type="hidden" name="hidJusinPath" value="<%=agstrJusinSVPath%>">
		<input type="hidden" name="hidSousinPath" value="<%=agstrSousinSVPath%>">
		<input type="hidden" name="hidSyokuzaiPath" value="<%=agstrSyokuzaiSVPath%>">	<!--2003/01/29 ADD-->		
	  <%'■緊急連絡先情報%>
		<input type="hidden" name="txtFaxNo_Kinkyu" value="<% = agstrFaxNo_Kinkyu %>">
		<input type="hidden" name="txtTantou_Kinkyu" value="<% = agstrTantou_Kinkyu %>">
		<input type="hidden" name="txtTelNo_Kinkyu" value="<% = agstrTelNo_Kinkyu %>">
		<input type="hidden" name="txtMail_Kinkyu" value="<% = agstrMail_Kinkyu %>"> 
		
		<input type="hidden" name="chkAspitInfo" value="<% = agintAspitInfoChk %>">		
		<input type="hidden" name="hidShinseiChk" value="<% = agintShinseiChk %>">
		<input type="hidden" name="hidReflectUpdatedFlg" value="<% = agintReflectUpdatedFlg %>">
		<input type="hidden" name="hidFileOutputKubun" value="<% cwStr(agstrFileOutputKubun) %>">
		<input type="hidden" name="hidFileOutputKubunNm" value="<% cwStr(agstrFileOutputKubunNm) %>">
		
		<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="subBack">
		</form>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
		
		call cfCloseDatabase
		exit sub
	end if
	
	objRS.Close
	
	xStr ="Select * from M_仕入先営業所"
	xStr = xStr & " where 仕入先CD = " & aglngShiiresakiCd & " and 営業所CD = " & aglngEigyosyoCd
	
	objRS.Open xStr,objConn,3,3
	
	'データ登録
'	objRS.AddNew
'	objRS("仕入先CD") = aglngShiiresakiCd
'	objRS("営業所CD") = aglngEigyosyoCd
'	objRS("営業所名称") = agstrEigyosyoNm
'	objRS("営業所カナ名称") = agstrEigyosyoKana
'	objRS("営業所略称") = agstrEigyosyoRyaku
'	objRS("代表者名") = agstrDaihyoNm
'	objRS("所在地郵便番号") = agstrPostNo
'	objRS("所在地１") = agstrAddress1Nm
'	objRS("所在地２") = agstrAddress2Nm
'	objRS("電話番号") = agstrTelNo
'	objRS("FAX番号") = agstrFaxNo
'	objRS("ASP担当窓口") = agstrAspTantou				
'	objRS("ASP担当窓口連絡先") =	agstrAspRenrakusaki		
'	objRS("ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ") = agstrAspMail			
'	objRS("ASP担当窓口副窓口") = agstrAspSubTantou			
'	objRS("ASP担当窓口副窓口連絡先") = agstrAspSubRenrakusaki	
'	objRS("ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ") = agstrAspSubMail				
'	objRS("発注区分") = aglngselHattyuList
'	objRS("発注FAX番号1") = aglngHattyuFax1
'	objRS("発注FAX番号2") = aglngHattyuFax2
'	objRS("受注データサーバーパス") = agstrJyutyusv
'	objRS("受注データローカルパス") = agstrJyutyulocal 
'	objRS("出庫データサーバーパス") = agstrSyukkosv
'	objRS("出庫データローカルパス") = agstrSyukkolocal
'	objRS("ユーザID") = aglngUserCd 
'	objRS("更新日付") = cfSetDateTime() 
'	objRS.Update

	'--- トランザクション処理
	objConn.BeginTrans
	
	'■M_仕入先営業所
	xStr = "INSERT INTO M_仕入先営業所 ("
	xStr = xStr & "仕入先CD,営業所CD,営業所名称,営業所カナ名称,営業所略称,代表者名,所在地郵便番号,"
	xStr = xStr & "所在地１,所在地２,電話番号,FAX番号,ASP担当窓口,ASP担当窓口連絡先,"
	xStr = xStr & "ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ,ASP担当窓口副窓口,ASP担当窓口副窓口連絡先,"
	xStr = xStr & "ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ,発注区分,受注ファイル区分,発注FAX番号1,発注FAX番号2,"
	xStr = xStr & "受注データサーバーパス,受注データローカルパス,出庫データサーバーパス,"
'2003/01/29 EDIT_S
'	xStr = xStr & "出庫データローカルパス,ユーザID,更新日付" 
	xStr = xStr & "出庫データローカルパス,食材データサーバーパス,食材データローカルパス,ﾌｧｲﾙ出力先区分,ユーザID,更新日付" 
'2003/01/29 EDIT_E	
	xStr = xStr & ") VALUES ("
	xStr = xStr & aglngShiiresakiCd & ","
	xStr = xStr & aglngEigyosyoCd & ","
	xStr = xStr & "'" & agstrEigyosyoNm & "'," 
	xStr = xStr & "'" & agstrEigyosyoKana & "',"
	xStr = xStr & "'" & agstrEigyosyoRyaku & "',"
	xStr = xStr & "'" & agstrDaihyoNm & "',"
	xStr = xStr & "'" & agstrPostNo & "',"
	xStr = xStr & "'" & agstrAddress1Nm & "',"
	xStr = xStr & "'" & agstrAddress2Nm & "',"
	xStr = xStr & "'" & agstrTelNo & "',"
	xStr = xStr & "'" & agstrFaxNo & "',"			
	xStr = xStr & "'" & agstrAspTantou & "',"		
	xStr = xStr & "'" & agstrAspRenrakusaki & "',"
	xStr = xStr & "'" & agstrAspMail & "',"		
	xStr = xStr & "'" & agstrAspSubTantou & "',"
	xStr = xStr & "'" & agstrAspSubRenrakusaki & "',"
	xStr = xStr & "'" & agstrAspSubMail & "',"
	xStr = xStr & aglngselHattyuList & "," 
	xStr = xStr & aglngJutyuFileKbn & "," 
	xStr = xStr & "'" & aglngHattyuFax1 & "',"
	xStr = xStr & "'" & aglngHattyuFax2 & "',"
	xStr = xStr & "'" & agstrJyutyusv & "',"
	xStr = xStr & "'" & agstrJyutyulocal & "',"
	xStr = xStr & "'" & agstrSyukkosv & "',"
	xStr = xStr & "'" & agstrSyukkolocal & "',"
'2003/01/29 ADD_S
	xStr = xStr & "'" & agstrSyokuzaisv & "',"
	xStr = xStr & "'" & agstrSyokuzailocal & "',"
'2003/01/29 ADD_E
	xStr = xStr & agstrFileOutputKubun & "," 
	xStr = xStr & "'" & aglngUserCd & "',"
	xStr = xStr & "'" & cfSetDatetime() & "')"

	objConn.EXECUTE xStr,apintRecCont
	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if	
	
	'■M_緊急連絡先_取引先
	xStr = ""
	xStr = xStr & " INSERT INTO M_緊急連絡先_取引先 ("
	xStr = xStr & " 企業CD, 枝, 郵便番号"
	xStr = xStr & ", 住所, 住所２, 会社名"
	xStr = xStr & ", FAX1, Eﾒｰﾙｱﾄﾞﾚｽ1, 電話番号"
	xStr = xStr & ", 担当者"
	xStr = xStr & " ) VALUES ("
	xStr = xStr & aglngShiiresakiCd & "," & aglngEigyosyoCd & ", '" & agstrPostNo & "'"
	xStr = xStr & ", '" & agstrAddress1Nm & "', '" & agstrAddress2Nm & "', '" & agstrEigyosyoNm & "'"
	xStr = xStr & ", '" & agstrFaxNo_Kinkyu & "', '" & agstrMail_Kinkyu & "', '" & agstrTelNo_Kinkyu & "'"
	xStr = xStr & ", '" & agstrTantou_Kinkyu & "'"			
	xStr = xStr & ")"
	
	objConn.EXECUTE xStr,apintRecCont

	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)	
		objConn.CommitTrans
	end if

	objRS.Close
	
    'PM_請求システム連携_請求階層2プロシージャ実行
    If Not(afProcedureSeikyuKaiso2()) Then
        call asDisplayMsg(99)
        Exit sub
	End If

	'■MP_お知らせ
	if agintAspitInfoChk = "on" then
		'--- aspitinfo(引数：変更ﾏｽﾀ,企業CD,企業名称,店舗CD,店舗名称,FAX番号,担当窓口,電話番号,ﾒｰﾙｱﾄﾞﾚｽ,請求情報判断ﾌﾗｸ)
		'--- ※変更ﾏｽﾀ=4（仕入先ﾏｽ=2 / 店舗ﾏｽﾀ=4/ﾒｰｶｰﾏｽﾀ=6/ 仕入先営業所ﾏｽﾀ=7）
		xResult = aspitinfo(7,aglngShiiresakiCd,aglngShiiresakiNm,aglngEigyosyoCd,agstrEigyosyoNm, _
							agstrFaxNo_Kinkyu,agstrTantou_Kinkyu,agstrTelNo_Kinkyu,agstrMail_Kinkyu,1)

		select case xResult
			case 0	'--- 正常終了
			case 1	'--- ユーザーなし
				call asDisplayMsg(25)
				exit sub
			case 2	'--- エラー
				call asDisplayMsg(24)
				exit sub
			case else
				call asDisplayMsg(24)
				exit sub
		end select
	end if
	
	call asDisplayMsg(4)
	call cfCloseDatabase
End sub
%>
<%
function asDriveChk()
'************************************************************************
'*  関数名　　: asDriveChk() 
'*  機能概要　: ドライブ・フォルダチェック
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/06 Ver 001 版数を001とする  by ヤマムラ
'*			  : 2011/05/20 Ver 11.5.20 仕入先マスタと処理を統一（2010/05/20 Rev 10.5.20 2003サーバ移行対応） by 高木
'*            : Rev 16.11.11 No.16_044 SFTPでのデータ連携 by 佐藤
'************************************************************************
Dim FSO
''Dim xTimeFlg		'ネットワークドライブ作成成功フラグ
''Dim xTime			'時間カウント変数
''Dim xCnt			'トライ回数カウント変数
''Dim xSec			'ネットワークドライブ接続トライ間隔(秒)
''Dim xTryCnt			'ネットワークドライブ接続トライ回数
Dim xSql
Dim FS
Dim xResultDrive

Dim xParameterList
Dim xDBResult
Dim xDrivePass
Dim xIdx
Dim xArray
Dim xPass

on error resume next
	asDriveChk = false

'--- ▼ 処理ｺﾒﾝﾄ（仕入先マスタと処を理統一） del_2011/5/20 tak ---
''	'ネットワークドライブの作成
''	Set WshNetwork = CreateObject("WScript.Network")
''	xTimeFlg = false
''	xCnt = 0
''	xTime = Now	
''	xSec = 10
''	xTryCnt = 3
''	do
''		err.clear
''		if cdate(xTime) =< cdate(now) then
''			xTime = dateadd("s",xSec,Now)			'xSec秒おきにトライ
''			If GetUnusedDrive(LOAD_DRIVE, agstrDriveName) = True Then
''				'共有ドライブ作成
''				WshNetwork.MapNetworkDrive agstrDriveName,LOAD_NETWORKPATH,,LOAD_USER,LOAD_PASSWORD
''				if err=0 then
''				'作成成功
''					xTimeFlg = true
''				end if
''			else
''				if cint(xCnt) = cint(xTryCnt) then		'計xTryCnt回しても駄目な時はエラー
''					call asDisplayMsg ("只今サーバーが込み合っています。しばらくしてからもう一度行ってください。")
''					exit function
''				end if
''				xCnt = xCnt + 1
''			end if
''		end if
''	loop while xTimeFlg = false
''
''	agstrCreateDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
''	
''	xSql = "INSERT INTO WN_ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ管理 ("
''	xSql = xSql & " SESSIONID,作成日時,ﾄﾞﾗｲﾌﾞ,ｻｰﾊﾞｰ名,接続日時,ﾕｰｻﾞID,ProgramID) VALUES ("
''	xSql = xSql & "'" & Session.SessionID & "','" & agstrCreateDate & "'"
''	xSql = xSql & ",'" & left(agstrDriveName,1) & "','" & WshNetwork.ComputerName & "','" & agstrCreateDate & "'"
''	xSql = xSql & ",'" & Session("LogonID") & "','gmf120')"
''	objConn.execute xSql
'--- ▲ del_2011/5/20 tak ---

    Set xParameterList = New ParameterList    
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT ﾄﾞﾗｲﾌﾞﾊﾟｽ "             
    xSql = xSql & "  FROM MNT_ﾌｧｲﾙ出力先管理 WITH(NOLOCK)"
    xSql = xSql & "  WHERE 利用区分 = ? "        
    xSql = xSql & "  AND ﾌｧｲﾙ出力先区分 = ? "  
    Call xParameterList.AddNumeric(P_CON_OUTDATA_RENKEI_KANRI_USE_SHIIRESAKI_EIGYO, 1, 0) '利用区分:Numeric(1, 0)
    Call xParameterList.AddNumeric(agstrFileOutputKubun, 1, 0)                      'ﾌｧｲﾙ出力先区分:Numeric(1, 0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "asDriveChk(meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        xDrivePass = cfTryCStr(xDBResult.FirstData)
    Case Else
        'SQL_NG, SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
        Else
        End If
        Set xParameterList = Nothing
        Call asDisplayMsg(99)
        Exit Function
    End Select    
    Set xParameterList = Nothing


'--- ▼ 処理追加（仕入先マスタと処を理統一） add_2011/5/20 tak ---
	'ネットワークドライブに接続
	xResultDrive = Left(agstrJyutyusv, 2)
	Set FS = CreateObject("Scripting.FileSystemObject")
	If Not FS.DriveExists(xResultDrive) Then
		Set WshNetwork = CreateObject("WScript.Network")
		WshNetwork.MapNetworkDrive xResultDrive,xDrivePass,,LOAD_USER,LOAD_PASSWORD
		Set WshNetwork = Nothing
	end if
	Set FS = Nothing
'--- ▲ add_2011/5/20 tak ---

	'FileSystemObjectの作成	
	Set FSO = CreateObject("Scripting.FileSystemObject")

	'指定ドライブの存在チェック(受信)
	If Not FSO.DriveExists(left(agstrJyutyusv,1)) Then
		call asDisplayMsg(10)
		exit function
	End If

	'指定ドライブの存在チェック(送信)
	If Not FSO.DriveExists(left(agstrSyukkosv,1)) Then
		call asDisplayMsg(11)
		exit function
	End If

	'■受注データサーバーパス
    xArray = Split(agstrJyutyusv, "\")

    For xIdx = 0 To UBound(xArray) -1
        xPass = xPass & xArray(xIdx) & "\"

        If (xIdx > 0) Then
	        '指定フォルダの存在チェック
	        If NOT FSO.FolderExists(xPass) Then
		        FSO.CreateFolder(xPass)	'ディレクトリの作成
		        agblnFolda=true
	        End If

	        If ERR.NUMBER <> 0 Then
		        'ｴﾗｰLog出力
		        call csOutputLogTxt(err.number, "asDriveChk(meisai.asp):ﾌｫﾙﾀﾞ作成失敗(受注)[" & err.Description & "]" , "Error","gmf120")
		        call asDisplayMsg(19)
		        exit function
	        End If
        End If
    Next

    xPass = ""
    
	'■出庫データサーバーパス
    xArray = Split(agstrSyukkosv, "\")

    For xIdx = 0 To UBound(xArray) -1
        xPass = xPass & xArray(xIdx) & "\"

        If (xIdx > 0) Then
	        '指定フォルダの存在チェック
	        If NOT FSO.FolderExists(xPass) Then
		        FSO.CreateFolder(xPass)	'ディレクトリの作成
		        agblnFolda=true
	        End If

	        If ERR.NUMBER <> 0 Then
		        'ｴﾗｰLog出力
		        call csOutputLogTxt(err.number, "asDriveChk(meisai.asp):ﾌｫﾙﾀﾞ作成失敗(出庫)[" & err.Description & "]" , "Error","gmf120")
		        call asDisplayMsg(19)
		        exit function
	        End If
        End If
    Next

    xPass = ""

	'■食材データサーバーパス
    xArray = Split(agstrSyokuzaisv, "\")

    For xIdx = 0 To UBound(xArray) -1
        xPass = xPass & xArray(xIdx) & "\"

        If (xIdx > 0) Then
	        '指定フォルダの存在チェック
	        If NOT FSO.FolderExists(xPass) Then
		        FSO.CreateFolder(xPass)	'ディレクトリの作成
		        agblnFolda=true
	        End If

	        If ERR.NUMBER <> 0 Then
		        'ｴﾗｰLog出力
		        call csOutputLogTxt(err.number, "asDriveChk(meisai.asp):ﾌｫﾙﾀﾞ作成失敗(食材)[" & err.Description & "]" , "Error","gmf120")
		        call asDisplayMsg(19)
		        exit function
	        End If
        End If
    Next


'--- ▼ 処理ｺﾒﾝﾄ（仕入先マスタと処を理統一） del_2011/5/20 tak ---
'''2003/01/29 ADD_S
''	'指定ドライブの存在チェック
''	If Not FSO.DriveExists(left(agstrSyokuzaiSVPath,1)) Then
''		call asDisplayMsg(11)
''		exit function
''	End If
''
''	'指定フォルダの存在チェック
''	If NOT FSO.FolderExists(agstrSyokuzaiSVPath) Then
''		FSO.CreateFolder(agstrSyokuzaiSVPath)	'ディレクトリの作成
''		agblnFolda=true
''	End If
''	IF ERR.NUMBER <> 0 THEN
''		call asDisplayMsg(19)
''		exit function
''	END IF
''
''	'指定フォルダの存在チェック
''	If NOT FSO.FolderExists(agstrSyokuzaisv) Then
''		FSO.CreateFolder(agstrSyokuzaisv)	'ディレクトリの作成
''		agblnFolda=true
''	End If
''	IF ERR.NUMBER <> 0 THEN
''		call asDisplayMsg(19)
''		exit function
''	END IF
'''2003/01/29 ADD_E
'--- ▲ del_2011/5/20 tak ---

	asDriveChk = true


end function
%>

<%
Function GetUnusedDrive(xChoseDrive,xResultDrive)
'************************************************************************
'*  関数名　　: Function GetUnusedDrive() 
'*  機能概要　: 空きドライブを取得
'*  引数　　　: xChoseDrive 初回検索時指定ドライブ("X:")
'*  　　　　　: xResultDrive 検索結果ドライブ("X:")
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: xChoseDriveは空文字でも可
'*  更新履歴　:
'************************************************************************
Dim FS               'FileSystemObject
Dim i
Dim xDrive(20)

    GetUnusedDrive = False
    xResultDrive = ""
    Set FS = Server.CreateObject("Scripting.FileSystemObject")
    
    If xChoseDrive <> "" And Len(xChoseDrive) = 2 Then
    '指定ドライブを検索
        If Not FS.DriveExists(xChoseDrive) Then
            xResultDrive = xChoseDrive
            Set FS = Nothing
            GetUnusedDrive = True
            Exit Function
        End If
    End If
    
    xDrive(0) = "O:"
    xDrive(1) = "P:"
    xDrive(2) = "Q:"
    xDrive(3) = "R:"
    xDrive(4) = "S:"
    xDrive(5) = "T:"
    xDrive(6) = "U:"
    xDrive(7) = "V:"
    xDrive(8) = "W:"
    xDrive(9) = "X:"
    xDrive(10) = "Y:"
    xDrive(11) = "Z:"
    xDrive(12) = "F:"
    xDrive(13) = "G:"
    xDrive(14) = "H:"
    xDrive(15) = "I:"
    xDrive(16) = "J:"
    xDrive(17) = "K:"
    xDrive(18) = "L:"
    xDrive(19) = "M:"
    xDrive(20) = "N:"

    For i = 0 To UBound(xDrive, 1)
        If Not FS.DriveExists(xDrive(i)) Then
            xResultDrive = xDrive(i)
            Set FS = Nothing
            GetUnusedDrive = True
            err.clear
            Exit Function
        End If
    Next
    Set FS = Nothing
End Function
%>

<%
Sub asCopyTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asCopyTourokuHTML() 
'*  機能概要　: 複写登録表示時のHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/08 Ver 001 版数を001とする  by 田中
'*			  : 2011/05/17 Ver 11.5.17 申請情報・緊急連絡先情報の追加、お知らせ自動登録機能追加  by 高木
'*            : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'*            : Rev 24.1.18　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
'************************************************************************
Dim xFontColor1				'--- 申請項目の文字色設定（項目名）
Dim xFontColor2				'--- 申請項目の文字色設定（取得データ）

	'データベース接続
	call cfConnectDatabase
	
	'SQL文作成
''	xStr ="Select * from M_仕入先営業所"
''	xStr = xStr & " where 仕入先CD = " & aglngShiiresakiCd & " and 営業所CD = " & aglngEigyosyoCd
		
	xStr =""
	xStr = xStr & " Select M_仕入先営業所.*"
''	xStr = xStr & " Select M_仕入先営業所.*, M_仕入先営業所_申請.営業所名称 as 申請営業所名称"
''	xStr = xStr & ", M_仕入先営業所_申請.営業所ｶﾅ名称 as 申請営業所ｶﾅ名称, M_仕入先営業所_申請.営業所略称 as 申請営業所略称"
	xStr = xStr & ", M_緊急連絡先_取引先.FAX1 as 緊急FAX, M_緊急連絡先_取引先.担当者 as 緊急担当窓口"
	xStr = xStr & ", M_緊急連絡先_取引先.電話番号 as 緊急電話番号, M_緊急連絡先_取引先.Eﾒｰﾙｱﾄﾞﾚｽ1 as 緊急ﾒｰﾙｱﾄﾞﾚｽ"
	xStr = xStr & " from M_仕入先営業所"
	xStr = xStr & " left join M_仕入先営業所_申請"
	xStr = xStr &  " on M_仕入先営業所.仕入先CD = M_仕入先営業所_申請.仕入先CD"
	xStr = xStr & " and M_仕入先営業所.営業所CD = M_仕入先営業所_申請.営業所CD"
	xStr = xStr & " and M_仕入先営業所_申請.反映済ﾌﾗｸﾞ = 0"
	xStr = xStr & " left join M_緊急連絡先_取引先"
	xStr = xStr &  " on M_仕入先営業所.仕入先CD = M_緊急連絡先_取引先.企業CD"
	xStr = xStr & " and M_仕入先営業所.営業所CD = M_緊急連絡先_取引先.枝"
	xStr = xStr & " and M_緊急連絡先_取引先.ID = (select min(ID) from M_緊急連絡先_取引先 "
	xStr = xStr &							" where 企業CD=" & aglngShiiresakiCd & " and 枝=" & aglngEigyosyoCd & ")"
	xStr = xStr & " where M_仕入先営業所.仕入先CD = " & aglngShiiresakiCd
	xStr = xStr &   " and M_仕入先営業所.営業所CD = " & aglngEigyosyoCd

	objRS.Open xStr,objConn
	call asHTML_HEADDER
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		%>
		<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center">
		<td nowrap align="center">
		<center>
		<font color="red"><strong>営業所コード「<% = aglngEigyosyoCd %>」は、他のユーザにより<br>
		データが削除されています</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
		
		call cfCloseDatabase
		
	else
		aglngShiiresakiCd = objRS("仕入先CD")
		aglngEigyosyoCd = objRS("営業所CD")			
		agstrEigyosyoNm = objRS("営業所名称")
		agstrEigyosyoKana = objRS("営業所カナ名称")
		agstrEigyosyoRyaku = objRS("営業所略称")
		agstrDaihyoNm = objRS("代表者名")
		agstrPostNo = objRS("所在地郵便番号")
		agstrAddress1Nm = objRS("所在地１")
		agstrAddress2Nm = objRS("所在地２")
		agstrTelNo = objRS("電話番号")
		agstrFaxNo = objRS("FAX番号")
		agstrAspTantou = objRS("ASP担当窓口")				
		agstrAspRenrakusaki = objRS("ASP担当窓口連絡先")			
		agstrAspMail = objRS("ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ")				
		agstrAspSubTantou = objRS("ASP担当窓口副窓口")			
		agstrAspSubRenrakusaki = objRS("ASP担当窓口副窓口連絡先")	
		agstrAspSubMail = objRS("ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ")				
		aglngselHattyuList = objRS("発注区分")
		aglngJutyuFileKbn = objRS("受注ファイル区分")
		aglngHattyuFax1 = objRS("発注FAX番号1")
		aglngHattyuFax2 = objRS("発注FAX番号2")
		agstrJyutyusv = objRS("受注データサーバーパス")
		agstrJyutyulocal = objRS("受注データローカルパス") 
		agstrSyukkosv = objRS("出庫データサーバーパス")
		agstrSyukkolocal = objRS("出庫データローカルパス")
'2003/01/29 ADD_S
		agstrSyokuzaisv = objRS("食材データサーバーパス")
		agstrSyokuzailocal = objRS("食材データローカルパス")
'2003/01/29 ADD_E		
		agstrFileOutputKubun = objRS("ﾌｧｲﾙ出力先区分")

		'--- 緊急連絡先情報
		agstrFaxNo_Kinkyu = objRS("緊急FAX")
		agstrTantou_Kinkyu = objRS("緊急担当窓口")
		agstrTelNo_Kinkyu = objRS("緊急電話番号")
		agstrMail_Kinkyu = objRS("緊急ﾒｰﾙｱﾄﾞﾚｽ")
		agintShinseiChk = "0"
		agintReflectUpdatedFlg = "0"
		agintAspitInfoChk = Request("chkAspitInfo")	

		objRS.Close
		call cfCloseDatabase
		
		'M_仕入先存在チェック
		xStr ="Select 仕入先CD From M_仕入先 Where 仕入先CD = " & aglngShiiresakiCd
	
		if cfGetSearchData(xStr,aglngShiiresakiCd,true) <> SQL_SUCCESS then
			'HTML作成
			'データがすでに削除されている時の処理
			%>
			<body>
			<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
			<tr align="center"><td nowrap align="center">
			<center>
			<font color="red"><strong>仕入先コード「<% = aglngShiiresakiCd %>」は、他のユーザにより<br>
			データが削除されています</strong></font>
			</center>
			</td></tr></table>
			</body>
			</html>
			<%		
			exit sub
		end if
		                
		'HTML作成
		call asCreateComboSQL
                
        'ファイル出力先区分の初期値取得
        aglngOutDataRenkeiKubun = afOutRenkeiDataCheck(CLng(agstrFileOutputKubun))

		%>
		<body onload="frmKakunin.txtEigyosyoCd.focus();afSetimg()">
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center">
		<td nowrap align="center">
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase">
		<table width="495px" height="26px" align="center" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		  <tr>
		    <td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所コード</font></td>
		    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtEigyosyoCd" value="<% = aglngEigyosyoCd %>" style="text-align:right" style="HEIGHT: 22px; WIDTH: 40px" maxlength="3" onblur="asChangeOutDataRenkeiKubun(aglngOutDataRenkeiKubun, 1);">
				<input type="hidden" name="hidtxtEigyosyoCd" value="<% = aglngEigyosyoCd %>">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		  <tr>
		    <td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所名称</font></td>
		    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtEigyosyoNm" value="<% = agstrEigyosyoNm %>" style="HEIGHT: 22px; WIDTH: 160px" maxlength="30" type="search">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		  <tr>
		    <td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所カナ名称</font></td>
		    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtEigyosyoKana" value="<% = agstrEigyosyoKana %>" style="HEIGHT: 22px; WIDTH: 150px" maxlength="20" type="search">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		  <tr>
		    <td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所略称</font></td>
		    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtEigyosyoRyaku" value="<% = agstrEigyosyoRyaku %>" style="HEIGHT: 22px; WIDTH: 160px" maxlength="30" type="search">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		  <tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">代表者名</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtDaihyoNm" value="<% = agstrDaihyoNm %>" style="HEIGHT: 22px; WIDTH: 150px" maxlength="20" type="search">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		  <tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地郵便番号</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtPostNo" value="<% = agstrPostNo %>" style="HEIGHT: 22px; WIDTH: 80px" maxlength="8" type="search">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(例) 999-9999</td></tr>
		  <tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地１</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAddress1Nm" value="<% = agstrAddress1Nm %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type="search">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		  <tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地２</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAddress2Nm" value="<% = agstrAddress2Nm %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type="search">
			</td></tr>       
		  <tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">電話番号</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtTelNo" value="<% = agstrTelNo %>" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type="search">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(例) 999-999-9999</td></tr>
		  <tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">FAX番号</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtFaxNo" value="<% = agstrFaxNo %>" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type="search">
				(例) 999-999-9999</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspTantou" value="<% = agstrAspTantou %>" style="HEIGHT: 22px; WIDTH: 150px" maxlength="20" type="search">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(氏名)</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口連絡先</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspRenrakusaki" value="<% = agstrAspRenrakusaki %>" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type="search">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(例) 999-999-9999</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspMail" value="<% = agstrAspMail %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type="search">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口副窓口</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspSubTantou" value="<% = agstrAspSubTantou %>" style="HEIGHT: 22px; WIDTH: 150px" maxlength="20" type="search">(氏名)
			</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口副窓口連絡先</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspSubRenrakusaki" value="<% = agstrAspSubRenrakusaki %>" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type="search">(例) 999-999-9999
			</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspSubMail" value="<% = agstrAspSubMail %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type="search">
			</td></tr>
		<tr>
			<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注区分</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<select size="1" name="selHattyuList" style="HEIGHT: 22px; WIDTH: 100px" onchange="afSetimg(); afHattyuListChanged();">
					<%
					select Case cint(aglngselHattyuList)
					Case 0%>
						<option value="2">ＷＥＢ</option>
						<option value="0" selected>ＷＥＢ(DAT)</option>
						<option value="1">ＦＴＰ</option>
						<option value="3">ＦＡＸ</option>
						<option value="4">不参加</option>
						<%
					Case 1%>
						<option value="2">ＷＥＢ</option>
						<option value="0">ＷＥＢ(DAT)</option>
						<option value="1" selected>ＦＴＰ</option>
						<option value="3">ＦＡＸ</option>
						<option value="4">不参加</option>
						<%
					Case 2%>
						<option value="2" selected>ＷＥＢ</option>
						<option value="0">ＷＥＢ(DAT)</option>
						<option value="1">ＦＴＰ</option>
						<option value="3">ＦＡＸ</option>
						<option value="4">不参加</option>
						<%
					Case 3%>
						<option value="2">ＷＥＢ</option>
						<option value="0">ＷＥＢ(DAT)</option>
						<option value="1">ＦＴＰ</option>
						<option value="3" selected>ＦＡＸ</option>
						<option value="4">不参加</option>
						<%
					Case 4%>
						<option value="2">ＷＥＢ</option>
						<option value="0">ＷＥＢ(DAT)</option>
						<option value="1">ＦＴＰ</option>
						<option value="3">ＦＡＸ</option>
						<option value="4" selected>不参加</option>
						<%
					End select
					%>
				</select>		
			</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">TOHO連携受注ファイル形式区分</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<select size="1" name="jutyuFileKbn" style="HEIGHT: 22px; WIDTH: 100px">
					<%	if cint(aglngJutyuFileKbn)=1 then	%>
								<option value="1" selected>ＤＡＴ</option>
								<option value="2">ＣＳＶ</option>
					<%	else	%>
								<option value="1">ＤＡＴ</option>
								<option value="2" selected>ＣＳＶ</option>
					<%	end if	%>
				</select>
			</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注FAX番号1</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="hattyuFax1" colspan="2">
				<input name="txtHattyuFax1" value="<% = aglngHattyuFax1 %>" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type="search">
				(例) 999-999-9999</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注FAX番号2</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="hattyuFax2" colspan="2">
				<input name="txtHattyuFax2" value="<% = aglngHattyuFax2 %>" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type="search">
				(例) 999-999-9999</td></tr>
	    <tr height="26px">
		    <td bgcolor=<%cwStr(MASTER_TABLE_TITLE) %>><font color="white">ファイル出力先区分</font></td>
		    <td nowrap bgcolor=<%cwStr(MASTER_TABLE_FIELD) %> colspan="2">
			    <select id="lngOutDataRenkeiKubun" name="lngOutDataRenkeiKubun" style = "width:200px;" onchange="asCheckServerPathMatch(this.value);">
				    <% Call csMakeTblList3(agstrOutDataRenkeiPath.RecordTbl, agstrOutDataRenkeiPath.RecordCnt, P_CON_OUTDATA_RENKEI_KANRI_OUTPUT_KBN, P_CON_OUTDATA_RENKEI_KANRI_DISPLAY_NAME, aglngOutDataRenkeiKubun, NULL,NULL ) %>
		        </select>
		    </td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">受注データサーバーパス</font></td>
			<td nowrap width="200px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idJutyupath">&nbsp;<% = agstrJyutyusv %></td>
			<td nowrap width="115px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="button" name="btnJutyu" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(1,1);" style="width:48%" value="本部">
				<input type="button" name="btnJutyu2" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(1,2);" style="width:48%" value="営業所"></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">受注データローカルパス</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtJyutyulocal" value="<% = agstrJyutyulocal %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type='search'>
				<input name="txtJyutyusv" type="hidden" value="<% = agstrJyutyusv %>"></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">出庫データサーバーパス</font></td>
			<td nowrap width="200px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idSyukkopath">&nbsp;<% = agstrSyukkosv %></td>
			<td nowrap width="115px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="button" name="btnJutyu" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(2,1);" style="width:48%" value="本部">
				<input type="button" name="btnJutyu2" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(2,2);" style="width:48%" value="営業所"></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">出庫データローカルパス</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtSyukkolocal" value="<% = agstrSyukkolocal %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50"  type='search'>
				<input name="txtSyukkosv" value="<% = agstrSyukkosv %>" type="hidden"></td></tr>
<!--2003/01/29 ADD_S-->
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">食材データサーバーパス</font></td>
			<td nowrap width="200px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idSyokuzaipath">&nbsp;<% = agstrSyokuzaisv %></td>
			<td nowrap width="115px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="button" name="btnJutyu" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(3,1);" style="width:48%" value="本部">
				<input type="button" name="btnJutyu2" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(3,2);" style="width:48%" value="営業所"></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">食材データローカルパス</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtSyokuzailocal" value="<% = agstrSyokuzailocal %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type='search'>
				<input name="txtSyokuzaisv" value="<% = agstrSyokuzaisv %>" type="hidden"></td></tr>
<!--2003/01/29 ADD_E-->
	  <%'■緊急連絡先情報%>
		<tr height="27px">
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" colspan="3"><font color="white">緊急連絡先</font></td>
		</tr>
		<tr height="27px">
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】FAX</font></td>
		  <td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
		  	<input name="txtFaxNo_Kinkyu" value="<% = agstrFaxNo_Kinkyu %>" style="HEIGHT: 22px; WIDTH: 130px" maxlength="13" type="search">(例) 999-999-9999</td>
		</tr>
		<tr height="27px">
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】担当窓口</font></td>
		  <td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
		  	<input name="txtTantou_Kinkyu" value="<% = agstrTantou_Kinkyu %>" style="HEIGHT: 22px; WIDTH: 200px" maxlength="100" type="search">(氏名)
		  </td>
		</tr>
		<tr height="27px">
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】電話番号</font></td>
		  <td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
		  	<input name="txtTelNo_Kinkyu" value="<% = agstrTelNo_Kinkyu %>" style="HEIGHT: 22px; WIDTH: 130px" maxlength="13" type="search">(例) 999-999-9999</td>
		</tr>
		<tr height="27px">
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】ﾒｰﾙｱﾄﾞﾚｽ</font></td>
		  <td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
		  	<input name="txtMail_Kinkyu" value="<% = agstrMail_Kinkyu %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type="search">
		  </td>
		</tr>

		<input type="hidden" name="hidHattyuNm">
		<input type="hidden" name="hidJutyuFileKbnNm">
		<input type="hidden" name="hidJusinPath" value="<%=agstrJusinSVPath%>">
		<input type="hidden" name="hidSousinPath" value="<%=agstrSousinSVPath%>">
		<input type="hidden" name="hidSyokuzaiPath" value="<%=agstrSyokuzaiSVPath%>"> <!--2003/01/29 ADD-->
		<input type="hidden" name="hidOutDataRenkeiKubun" value="<%cwStr(aglngOutDataRenkeiKubun) %>">
		<input type="hidden" name="hidFileOutputKubun" value="<% cwStr(agstrFileOutputKubun) %>">
		<input type="hidden" name="hidFileOutputKubunNm" value="<% cwStr(agstrFileOutputKubunNm) %>">
		</table>
		<table width="495px" align="center" >
		<tr>
		<%
		  if agintAspitInfoChk = "on" then
			agstrAspitInfoChecked = " checked"
		  else
			agstrAspitInfoChecked = ""
		  end if
		%>
		  <td align="left">
		  	<input type="checkbox" name="chkAspitInfo" <%= agstrAspitInfoChecked%>>&nbsp;<font color=red>ASPITからのお知らせを自動登録</td></tr>
		</table>
		<p>
		<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
		  <td nowrap align="center">
			<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="afSendMeisyou();frmKakunin.hidPhase.value=8;
				if (afChkShinki()){afSendName();frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
		  <td nowrap align="center">
			<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput" 
				onclick="asChangeOutDataRenkeiKubun(<%cwStr(aglngOutDataRenkeiKubun) %>, 1);reset();afSetimg();asPathRest();afHattyuListChanged();frmKakunin.txtEigyosyoCd.focus();"></td>
		</table>
			<input type="hidden" name="hidShiiresakiNm">
		</form>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
		
End sub
%>

<%
Sub asCancelKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asCancelKoushinHTML() 
'*  機能概要　: 更新キャンセル時表示時のHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/09 Ver 001 版数を001とする  by 田中
'*			  : 2011/05/17 Ver 11.5.17 申請情報・緊急連絡先情報の追加、お知らせ自動登録機能追加  by 高木
'*            : Rev 15.4.14 "営業所名称"と"営業所略称"における禁則文字種の追加 by 藤本
'*            : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'*            : Rev 24.1.18　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
'************************************************************************
Dim apstrEnable
	
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if

    'ファイル出力先区分の初期値取得
    aglngOutDataRenkeiKubun = afOutRenkeiDataCheck(CLng(agstrFileOutputKubun))
	'HTML作成
	call asHTML_HEADDER
	
	%>
	<body onload="frmKakunin.txtEigyosyoNm.focus();afSetimg();afHattyuListChanged();">
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
	<td nowrap align="center">
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase">
	<table width="495px" height="26px" align="center" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	  <!--<tr>
	    <td width="180px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕入先コード</font></td>
	    <td nowrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = aglngShiiresakiCd %></label>
			<input type="hidden" name="hidShiiresakiCd" value="<% = aglngShiiresakiCd %>">
	    </td></tr>
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕入先名称</font></td>
	    <td nowrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidShiiresakiNm") %></label>
			<input type="hidden" name="hidShiiresakiNm" value="<% = Request("hidShiiresakiNm") %>">
	    </td></tr>-->
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所コード</font></td>
	    <td nowrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;<label><% = aglngEigyosyoCd %></label>
			<input type="hidden" name="txtEigyosyoCd" value="<% = aglngEigyosyoCd %>">
			<input type="hidden" name="hidtxtEigyosyoCd" value="<% = aglngEigyosyoCd %>">
			</td></tr>    
		<%
			call asCancelTableHTML(1)
		%>
	  
	<table width="495px" align="center" >
	<tr>
	<%
	  if agintAspitInfoChk = "on" then
		agstrAspitInfoChecked = " checked"
	  else
		agstrAspitInfoChecked = ""
	  end if
	%>
	  <td align="left">
	  	<input type="checkbox" name="chkAspitInfo" <%= agstrAspitInfoChecked%>>&nbsp;<font color=red>ASPITからのお知らせを自動登録</td></tr>
	</table>
	<p>
	<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
	  <td>
		<input type="button" value="更新" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
			if (afChkKakunin()){afSendName();frmKakunin.submit();}" id="button1" name="btnKoushin"></td>
  <%'■申請データありで１度も反映更新ボタンが押下されてなければ反映更新ボタン表示
	if aglngEigyosyoCd_Shinsei <> "" and agintReflectUpdatedFlg = "0"then 
  %>
	  <td align="center">
		<input type="button" value="反映更新" style="HEIGHT: 25px; WIDTH: 110px" id="btnReflectUpdated" name="btnReflectUpdated" onclick="afReflectUpdated();"></td>
  <%end if%>
	  <td>
		<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput" 
			onclick="asChangeOutDataRenkeiKubun(<%cwStr(aglngOutDataRenkeiKubun) %>, 1);reset();afSetimg();asPathRest();afHattyuListChanged();frmKakunin.hidEigyosyoCd_Shinsei.value;
		<%if agintReflectUpdatedFlg ="0" and aglngEigyosyoCd_Shinsei <> "" then%>
			afBtnDisplay(1);
		<%end if%>
		frmKakunin.txtEigyosyoNm.focus();"></td>
	  <td>
		<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="afChkAllKoumokuSql();frmKakunin.hidPhase.value=7;afSendName();frmKakunin.submit();" id="button2" name="btnDelete" <%=apstrEnable%>></td>
		<td align="center">
			<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmFukusya.submit();" id="button2" name="btnCopyAdd"></td>
	</table>
	</form>
	<form action="meisai.asp" method="POST" name="frmFukusya" target="_self" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="4">
		<input type="hidden" name="hidShiiresakiCd" value="<% = aglngShiiresakiCd %>">		   
		<input type="hidden" name="hidEigyosyoCd" value="<% = aglngEigyosyoCd %>">
	</form>

	</td></tr></table>
	</body>
	</html>
	<%
End sub
%>

<%
Sub asCancelTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asCancelTourokuHTML() 
'*  機能概要　: 新規登録キャンセル表示時のHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/09 Ver 001 版数を001とする  by 田中
'*			  : 2011/05/17 Ver 11.5.17 申請情報・緊急連絡先情報の追加、お知らせ自動登録機能追加  by 高木
'*            : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'*            : Rev 24.1.18　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
'************************************************************************
	'HTML文作成
	call asCreateComboSQL
	call asHTML_HEADDER
    
    'ファイル出力先区分の初期値取得
    aglngOutDataRenkeiKubun = afOutRenkeiDataCheck(CLng(agstrFileOutputKubun))
	
	%>
	<body onload="frmKakunin.txtEigyosyoCd.focus();afSetimg();afHattyuListChanged();">
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
	<td nowrap align="center">
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase">
	<table width="495px" height="26px" align="center" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>"> 
	  <!--<tr>
		<td width="180px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕入先名称</font></td>
		<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="ShiiresakiCdList" name="hidShiiresakiCd" style="HEIGHT: 22px; WIDTH: 270px">
			<%
				call csMakeList(agstrShiiresakiData,0,1,aglngShiiresakiCd,False,aglngTotalData)
			%>	
			</select>	
		</td></tr>-->
	  <tr>
		<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所コード</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input name="txtEigyosyoCd" value="<% = aglngEigyosyoCd %>" style="text-align:right" style="HEIGHT: 22px; WIDTH: 40px" maxlength="3" onblur="asChangeOutDataRenkeiKubun(aglngOutDataRenkeiKubun, 1);">
			<input type="hidden" name="hidtxtEigyosyoCd" value="<% = aglngEigyosyoCd %>">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>   
		<%
			call asCancelTableHTML(0)
		%>
	<table width="495px" align="center" >
	<tr>
	<%
	  if agintAspitInfoChk = "on" then
		agstrAspitInfoChecked = " checked"
	  else
		agstrAspitInfoChecked = ""
	  end if
	%>
	  <td align="left">
	  	<input type="checkbox" name="chkAspitInfo" <%= agstrAspitInfoChecked%>>&nbsp;<font color=red>ASPITからのお知らせを自動登録</td></tr>
	</table>
	<p>
	<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
	  <td nowrap align="center">
		<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="afSendMeisyou();frmKakunin.hidPhase.value=8;
			if (afChkShinki()){afSendName();frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
	  <td nowrap align="center">
	  	<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput" 
			onclick="asChangeOutDataRenkeiKubun(<%cwStr(aglngOutDataRenkeiKubun) %>, 1);reset();afSetimg();asPathRest();afHattyuListChanged();frmKakunin.txtEigyosyoCd.focus();"></td>
	</table>
		<input type="hidden" name="hidShiiresakiNm">
	</form>
	</td></tr></table>
	</body>
	</html>
	<%
End sub
%>

<%
Sub asCancelTableHTML(xPhaseFlg)
'************************************************************************
'*  関数名　　: Sub asCancelTableHTML() 
'*  機能概要　: 登録・更新キャンセル表示時のHTML文作成
'*  引数　　　: xPhaseFlg（0:登録処理、1:更新処理）
'*  備考　　　:
'*  更新履歴　: 2001/02/09 Ver 001 版数を001とする  by 田中
'*			  : 2011/05/17 Ver 11.5.17 申請情報・緊急連絡先情報の追加、お知らせ自動登録機能追加  by 高木
'*            : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'*            : Rev 24.1.18　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
'************************************************************************
Dim xFontColor1				'--- 申請項目の文字色設定（項目名）
Dim xFontColor2				'--- 申請項目の文字色設定（取得データ）

	'HTML作成
	
	%>
	<%
	  '--- 申請データ有りの場合、情報表示
	  if aglngEigyosyoCd_Shinsei <> "" and agintReflectUpdatedFlg = "0" then
		'--- 文字色制御
		if isnull(agstrEigyosyoNm_Shinsei) or agstrEigyosyoNm_Shinsei <> agstrEigyosyoNm then
			  xFontColor1 = "red"
			  xFontColor2 = "red"
		else
			  xFontColor1 = "white"
			  xFontColor2 = "black"
		end if
        
	%>
	  <tr>
	    <td height="26px" bgcolor="FFCD35"><font color="red">営業所名称(申)</font>
		</td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<label><font color="<%=xFontColor2%>">&nbsp;<% = agstrEigyosyoNm_Shinsei %></font></label>
			<input type="hidden" name="hidEigyosyoNm_Shinsei" value="<% = agstrEigyosyoNm_Shinsei %>">
	  </tr>
	<%end if%>
	  <tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所名称</font></td>
	    <td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input name="txtEigyosyoNm" value="<% = agstrEigyosyoNm %>" style="HEIGHT: 22px; WIDTH: 160px" maxlength="30">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
	<%
	  '--- 申請データ有りの場合、情報表示
	  if aglngEigyosyoCd_Shinsei <> "" and agintReflectUpdatedFlg = "0" then
		'--- 文字色制御
		if isnull(agstrEigyosyoKana_Shinsei) or agstrEigyosyoKana_Shinsei <> agstrEigyosyoKana then
			  xFontColor1 = "red"
			  xFontColor2 = "red"
		else
			  xFontColor1 = "white"
			  xFontColor2 = "black"
		end if
	%>
	  <tr>
	    <td height="26px" bgcolor="FFCD35"><font color="red">営業所カナ名称(申)</font>
	    </td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<label><font color="<%=xFontColor2%>">&nbsp;<% = agstrEigyosyoKana_Shinsei %></font></label>
			<input type="hidden" name="hidEigyosyoKana_Shinsei" value="<% = agstrEigyosyoKana_Shinsei %>">
	  </tr>
	<%end if%>
	  <tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所カナ名称</font></td>
		<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input name="txtEigyosyoKana" value="<% = agstrEigyosyoKana %>" style="HEIGHT: 22px; WIDTH: 150px" maxlength="20">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
	<%
	  '--- 申請データ有りの場合、情報表示
	  if aglngEigyosyoCd_Shinsei <> "" and agintReflectUpdatedFlg = "0" then
		'--- 文字色制御
		if isnull(agstrEigyosyoRyaku_Shinsei) or agstrEigyosyoRyaku_Shinsei <> agstrEigyosyoRyaku then
			  xFontColor1 = "red"
			  xFontColor2 = "red"
		else
			  xFontColor1 = "white"
			  xFontColor2 = "black"
		end if
	%>
	  <tr>
	    <td height="26px" bgcolor="FFCD35"><font color="red">営業所略称(申)</font>
		</td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<label><font color="<%=xFontColor2%>">&nbsp;<% = agstrEigyosyoRyaku_Shinsei %></font></label>
			<input type="hidden" name="hidEigyosyoRyaku_Shinsei" value="<% = agstrEigyosyoRyaku_Shinsei %>" type='search'>
	  </tr>
	<%end if%>
	  <tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">営業所略称</font></td>
		<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input name="txtEigyosyoRyaku" value="<% =agstrEigyosyoRyaku %>" style="HEIGHT: 22px; WIDTH: 160px" maxlength="30" type='search'>
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
	  <tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">代表者名</font></td>
		<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input name="txtDaihyoNm" value="<% = agstrDaihyoNm %>" style="HEIGHT: 22px; WIDTH: 150px" maxlength="20" type='search'>
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
	  <tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地郵便番号</font></td>
		<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input name="txtPostNo" value="<% = agstrPostNo %>" style="HEIGHT: 22px; WIDTH: 80px" maxlength="8">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(例) 999-9999</td></tr>
	  <tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地１</font></td>
		<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input name="txtAddress1Nm" value="<% = agstrAddress1Nm %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type='search'>
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
	  <tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地２</font></td>
		<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input name="txtAddress2Nm" value="<% = agstrAddress2Nm %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type='search'>
			</td></tr>
	  <tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">電話番号</font></td>
		<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input name="txtTelNo" value="<% = agstrTelNo %>" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type='search'>
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(例) 999-999-9999</td></tr>
	  <tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">FAX番号</font></td>
		<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input name="txtFaxNo" value="<% = agstrFaxNo%>" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type='search'>
			(例) 999-999-9999</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspTantou" value="<% = agstrAspTantou %>" style="HEIGHT: 22px; WIDTH: 150px" maxlength="20" type='search'>
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(氏名)</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口連絡先</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspRenrakusaki" value="<% = agstrAspRenrakusaki %>" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type='search'>
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(例) 999-999-9999</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspMail" value="<% = agstrAspMail %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type='search'>
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口副窓口</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspSubTantou" value="<% = agstrAspSubTantou %>" style="HEIGHT: 22px; WIDTH: 150px" maxlength="20" type='search'>(氏名)
			</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口副窓口連絡先</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspSubRenrakusaki" value="<% = agstrAspSubRenrakusaki %>" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type='search'>(例) 999-999-9999
			</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtAspSubMail" value="<% = agstrAspSubMail %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type='search'>
			</td></tr>
	  <tr>
		 <td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注区分</font></td>
		 <td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<select size="1" name="selHattyuList" style="HEIGHT: 22px; WIDTH: 100px" onchange="afSetimg(); afHattyuListChanged();">
				<%
				select Case cint(aglngselHattyuList)
					Case 0%>
						<option value="2">ＷＥＢ</option>
						<option value="0" selected>ＷＥＢ(DAT)</option>
						<option value="1">ＦＴＰ</option>
						<option value="3">ＦＡＸ</option>
						<option value="4">不参加</option>
						<%
					Case 1%>
						<option value="2">ＷＥＢ</option>
						<option value="0">ＷＥＢ(DAT)</option>
						<option value="1" selected>ＦＴＰ</option>
						<option value="3">ＦＡＸ</option>
						<option value="4">不参加</option>
						<%
					Case 2%>
						<option value="2" selected>ＷＥＢ</option>
						<option value="0">ＷＥＢ(DAT)</option>
						<option value="1">ＦＴＰ</option>
						<option value="3">ＦＡＸ</option>
						<option value="4">不参加</option>
						<%
					Case 3%>
						<option value="2">ＷＥＢ</option>
						<option value="0">ＷＥＢ(DAT)</option>
						<option value="1">ＦＴＰ</option>
						<option value="3" selected>ＦＡＸ</option>
						<option value="4">不参加</option>
						<%
					Case 4%>
						<option value="2">ＷＥＢ</option>
						<option value="0">ＷＥＢ(DAT)</option>
						<option value="1">ＦＴＰ</option>
						<option value="3">ＦＡＸ</option>
						<option value="4" selected>不参加</option>
						<%
				End select
				%>
			</select>		
		 </td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">TOHO連携受注ファイル形式区分</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<select size="1" name="jutyuFileKbn" style="HEIGHT: 22px; WIDTH: 100px">
					<%	if cint(aglngJutyuFileKbn)=1 then	%>
								<option value="1" selected>ＤＡＴ</option>
								<option value="2">ＣＳＶ</option>
					<%	else	%>
								<option value="1">ＤＡＴ</option>
								<option value="2" selected>ＣＳＶ</option>
					<%	end if	%>
				</select>
			</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注FAX番号1</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="hattyuFax1" colspan="2">
				<input name="txtHattyuFax1" value="<% = aglngHattyuFax1 %>" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type='search'>
				(例) 999-999-9999</td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">発注FAX番号2</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="hattyuFax2" colspan="2">
				<input name="txtHattyuFax2" value="<% = aglngHattyuFax2 %>" style="HEIGHT: 22px; WIDTH: 120px" maxlength="13" type='search'>
				(例) 999-999-9999</td></tr>	 
	    <tr height="26px">
		    <td bgcolor=<%cwStr(MASTER_TABLE_TITLE) %>><font color="white">ファイル出力先区分</font></td>
		    <td nowrap bgcolor=<%cwStr(MASTER_TABLE_FIELD) %> colspan="2">
			    <select id="lngOutDataRenkeiKubun" name="lngOutDataRenkeiKubun" style = "width:200px;" onchange="asCheckServerPathMatch(this.value);">
				    <% Call csMakeTblList3(agstrOutDataRenkeiPath.RecordTbl, agstrOutDataRenkeiPath.RecordCnt, P_CON_OUTDATA_RENKEI_KANRI_OUTPUT_KBN, P_CON_OUTDATA_RENKEI_KANRI_DISPLAY_NAME, aglngOutDataRenkeiKubun, NULL,NULL ) %>
		        </select>
		    </td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">受注データサーバーパス</font></td>
			<td nowrap width="200px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idJutyupath">&nbsp;<% = agstrJyutyusv %></td>
			<td nowrap width="115px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="button" name="btnJutyu" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(1,1);" style="width:48%" value="本部">
				<input type="button" name="btnJutyu2" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(1,2);" style="width:48%" value="営業所"></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">受注データローカルパス</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtJyutyulocal" value="<% = agstrJyutyulocal %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type='search'>
				<input name="txtJyutyusv" type="hidden" value="<% = agstrJyutyusv %>"></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">出庫データサーバーパス</font></td>
			<td nowrap width="200px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idSyukkopath">&nbsp;<% = agstrSyukkosv %></td>
			<td nowrap width="115px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="button" name="btnJutyu" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(2,1);" style="width:48%" value="本部">
				<input type="button" name="btnJutyu2" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(2,2);" style="width:48%" value="営業所"></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">出庫データローカルパス</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtSyukkolocal" value="<% = agstrSyukkolocal %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type='search'>
				<input name="txtSyukkosv" value="<% = agstrSyukkosv %>" type="hidden"></td></tr>
<!--2003/01/29 ADD_S-->
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">食材データサーバーパス</font></td>
			<td nowrap width="200px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="idSyokuzaipath">&nbsp;<% = agstrSyokuzaisv %></td>
			<td nowrap width="115px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="button" name="btnJutyu" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(3,1);" style="width:48%" value="本部">
				<input type="button" name="btnJutyu2" onclick="asChangeOutDataRenkeiKubun(afGetSelect(), 0);asPathInput(3,2);" style="width:48%" value="営業所"></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">食材データローカルパス</font></td>
			<td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input name="txtSyokuzailocal" value="<% = agstrSyokuzailocal %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type='search'>
				<input name="txtSyokuzaisv" value="<% = agstrSyokuzaisv %>" type="hidden"></td></tr>
<!--2003/01/29 ADD_E-->
	  <%'■緊急連絡先情報%>
		<tr height="27px">
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" colspan="3"><font color="white">緊急連絡先</font></td>
		</tr>
		<tr height="27px">
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】FAX</font></td>
		  <td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
		  	<input name="txtFaxNo_Kinkyu" value="<% = agstrFaxNo_Kinkyu %>" style="HEIGHT: 22px; WIDTH: 130px" maxlength="13" type='search'>(例) 999-999-9999</td>
		</tr>
		<tr height="27px">
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】担当窓口</font></td>
		  <td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
		  	<input name="txtTantou_Kinkyu" value="<% = agstrTantou_Kinkyu %>" style="HEIGHT: 22px; WIDTH: 200px" maxlength="100" type='search'>(氏名)
		  </td>
		</tr>
		<tr height="27px">
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】電話番号</font></td>
		  <td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
		  	<input name="txtTelNo_Kinkyu" value="<% = agstrTelNo_Kinkyu %>" style="HEIGHT: 22px; WIDTH: 130px" maxlength="13" type='search'>(例) 999-999-9999</td>
		</tr>
		<tr height="27px">
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】ﾒｰﾙｱﾄﾞﾚｽ</font></td>
		  <td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
		  	<input name="txtMail_Kinkyu" value="<% = agstrMail_Kinkyu %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50" type='search'>
		  </td>
		</tr>
		<input type="hidden" name="hidHattyuNm">
		<input type="hidden" name="hidJutyuFileKbnNm">
		<input type="hidden" name="hidJusinPath" value="<%=agstrJusinSVPath%>">
		<input type="hidden" name="hidSousinPath" value="<%=agstrSousinSVPath%>">
		<input type="hidden" name="hidSyokuzaiPath" value="<%=agstrSyokuzaiSVPath%>"> <!--2003/01/29 ADD-->

		<input type="hidden" name="hidEigyosyoCd_Shinsei" value="<% = aglngEigyosyoCd_Shinsei %>">
		<input type="hidden" name="hidShinseiChk" value="<% = agintShinseiChk %>">
		<input type="hidden" name="hidReflectUpdatedFlg" value="<% = agintReflectUpdatedFlg %>">
		<input type="hidden" name="hidOutDataRenkeiKubun" value="<%cwStr(aglngOutDataRenkeiKubun) %>">
		<input type="hidden" name="hidFileOutputKubun" value="<% cwStr(agstrFileOutputKubun) %>">
		<input type="hidden" name="hidFileOutputKubunNm" value="<% cwStr(agstrFileOutputKubunNm) %>">
	</table>
	<%
End sub
%>
  
<%
Sub asCreateComboSQL()
'************************************************************************
'*  関数名    : asCreateComboSQL
'*  機能概要  : コンボ作成
'*  引数      : 無し
'*  備考      :
'*  更新履歴  : 2001/02/08 Ver 001 版数を001とする  by 田中
'*            : Rev 17.6.6 【保守対応】受注データサーバーパスの初期値不具合修正 by 末永
'************************************************************************
	'データベース接続
	call cfConnectDatabase

    Const X_CON_REPLACE_SHIIRESAKI = "__SHIIRESAKICD__"
    Dim xstrShiiresakiCd

	agstrJusinSVPath=""
	agstrSousinSVPath=""
	agstrSyokuzaiSVPath=""	'2003/01/29 ADD
	'M_ｺﾝﾄﾛｰﾙ
'2003/01/29 EDIT_S	
'	xStr = "select 受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ,出庫ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ from M_仕入先 where 仕入先CD = " & aglngShiiresakiCd
	xStr = "select 受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ, 出庫ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ, 食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ, ﾌｧｲﾙ出力先区分 from M_仕入先 where 仕入先CD = " & aglngShiiresakiCd
'2003/01/29 EDIT_E	
	objRS.Open xStr,objConn

	if not(objRS.EOF) then
        If IsEmpty(agstrFileOutputKubun) Then   '新規登録の場合のみ
		    agstrFileOutputKubun = CLng(objRS("ﾌｧｲﾙ出力先区分"))
            xstrShiiresakiCd = Right("00000000" & aglngShiiresakiCd, 8)
		    agstrJusinSVPath = Replace(agstrOutDataRenkeiPath.RecordTbl(P_CON_OUTDATA_RENKEI_KANRI_SEND_PATH, agstrFileOutputKubun - 1), X_CON_REPLACE_SHIIRESAKI, xstrShiiresakiCd)
		    agstrSousinSVPath = Replace(agstrOutDataRenkeiPath.RecordTbl(P_CON_OUTDATA_RENKEI_KANRI_RECV_PATH, agstrFileOutputKubun - 1), X_CON_REPLACE_SHIIRESAKI, xstrShiiresakiCd)
		    agstrSyokuzaiSVPath = Replace(agstrOutDataRenkeiPath.RecordTbl(P_CON_OUTDATA_RENKEI_KANRI_RECV_PATH, agstrFileOutputKubun - 1), X_CON_REPLACE_SHIIRESAKI, xstrShiiresakiCd)
        Else
		    agstrJusinSVPath = objRS("受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ")
		    agstrSousinSVPath = objRS("出庫ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ")
		    agstrSyokuzaiSVPath = objRS("食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ")	'2003/01/29 ADD
        End If
	end if
	call cfCloseDatabase

'2003/01/29 EDIT_S	
'	if 	agstrJusinSVPath="" or agstrSousinSVPath="" then
	if 	agstrJusinSVPath="" or agstrSousinSVPath="" or agstrSyokuzaiSVPath="" then
'2003/01/29 EDIT_E		
		call asErrorHTML_CONTROL
		exit sub
	end if
	'M_仕入先検索
	'SQL文
'	xStr = "Select 仕入先CD,仕入先名称 from M_仕入先 order by 仕入先CD"
	
	'検索データの取得
'	agstrResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrShiiresakiData,True)
		
'	select case agstrResultFlg
'	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	'検索データ総数設定
'		 aglngShiiresakiTotal = 0
'		 call asNullHTML_ShiiresakiM
'	case SQL_NG
	'Dbエラー時処理
	'検索データ総数設定
'		 aglngShiiresakiTotal = 0
'		 call asErrorHTML_ShiiresakiM
'	end select
End sub
%>	


<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 4
		apstrMsg = "登録が終了しました"
		if agblnFolda=true then
			apstrMsg = apstrMsg & "<br>発注区分:ＷＥＢ(DAT)、ＦＴＰは別途フォルダ設定が必要です。管理者にご連絡ください"
		end if
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
		if agblnFolda=true then
			apstrMsg = apstrMsg & "<br>発注区分:ＷＥＢ(DAT)、ＦＴＰは別途フォルダ設定が必要です。管理者にご連絡ください"
		end if
	case 10
		apstrMsg = "サーバーに指定ドライブ『" & left(agstrJusinSVPath,1) & "』が用意されていません<br>システム管理者にご連絡下さい。"
	case 11
		apstrMsg = "サーバーに指定ドライブ『" & left(agstrSousinSVPath,1) & "』が用意されていません<br>システム管理者にご連絡下さい。"
	case 19
		apstrMsg = "ファイル操作エラー<br>システム管理者にご連絡下さい。"
	case 24
		apstrMsg = "登録が終了しました"
		apstrMsg = apstrMsg & "<br>お知らせテーブルへの登録は出来ませんでした"
	case 25
		apstrMsg = "登録が終了しました"
		apstrMsg = apstrMsg & "<br>ユーザーが存在しないため、お知らせ登録処理は行われませんでした"		
	case 26
		apstrMsg = "更新が終了しました"
		apstrMsg = apstrMsg & "<br>お知らせテーブルへの登録は出来ませんでした"
	case 27
		apstrMsg = "更新が終了しました"
		apstrMsg = apstrMsg & "<br>ユーザーが存在しないため、お知らせ登録処理は行われませんでした"
	case 28
		apstrMsg = "発注締処理中のため、更新処理が行われませんでした。<br>時間をおいて再度実行してください"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub

Function afGetOutDataRenkeiPath()
'************************************************************************
'*  関数名      : Function afGetOutDataRenkeiPath
'*  機能概要    : ファイル出力先ﾊﾟｽ取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.13 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetOutDataRenkeiPath = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "  ﾃﾞｰﾀ受信ﾌｧｲﾙﾊﾟｽ "     '0
    xSql = xSql & ", ﾃﾞｰﾀ送信ﾌｧｲﾙﾊﾟｽ "     '1
    xSql = xSql & ", 表示項目名"           '2
    xSql = xSql & ", ﾌｧｲﾙ出力先区分"       '3
    xSql = xSql & " FROM MNT_ﾌｧｲﾙ出力先管理 WITH(NOLOCK)"
    xSql = xSql & " WHERE 利用区分 = ? "
    Call xParameterList.AddNumeric(P_CON_OUTDATA_RENKEI_KANRI_USE_SHIIRESAKI_EIGYO, 1, 0)   '利用区分:Numeric(1, 0)
    xSql = xSql & " ORDER BY 表示順 "
        
    Set agstrOutDataRenkeiPath = cfSelectArrayData(xSql, xParameterList, "afGetOutDataRenkeiPath(meisai.asp)")
    Select Case agstrOutDataRenkeiPath.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If agstrOutDataRenkeiPath.IsSystemRetryPossible() Then
        Else
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetOutDataRenkeiPath = True
    
End Function

Function afGetShiiresakiMaster()
'************************************************************************
'*  関数名      : Function afGetShiiresakiMaster
'*  機能概要    : [M_仕入先]からｻｰﾊﾞｰﾊﾟｽを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.13 新規作成 by 力久
'*                : Rev 18.7.20 No.18_040  営業所マスタのデータサーバパス初期値変更(s-700) by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetShiiresakiMaster = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "  ﾌｧｲﾙ出力先区分 "               '0
    xSql = xSql & ", 受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ"
    xSql = xSql & ", 出庫ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ"
    xSql = xSql & ", 食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ"
    xSql = xSql & " FROM M_仕入先 WITH(NOLOCK)"
    xSql = xSql & " WHERE 仕入先CD = ? "
    Call xParameterList.AddNumeric(aglngShiiresakiCd, 8, 0)   '仕入先CD:Numeric(8, 0)
        
    Set agstrShiiresakiMaster = cfSelectArrayData(xSql, xParameterList, "afGetShiiresakiMaster(meisai.asp)")
    Select Case agstrShiiresakiMaster.Code
    Case SQL_SUCCESS
        aglngOutDataRenkeiKubun_HonbuDefault = agstrShiiresakiMaster.RecordTbl(P_CON_SHIIRESAKI_OUTPUT_KBN, 0)
        agstrJyutyusv_HonbuDefault = agstrShiiresakiMaster.RecordTbl(P_CON_JYUTYU_DATA_SERVER_PATH, 0)
        agstrSyukkosv_HonbuDefault = agstrShiiresakiMaster.RecordTbl(P_CON_SHUKKO_DATA_SERER_PATH, 0)
        agstrSyokuzaisv_HonbuDefault = agstrShiiresakiMaster.RecordTbl(P_CON_SHOKUZAI_DATA_SERVER_PATH, 0)
    Case Else
        'SQL_NG
        If agstrShiiresakiMaster.IsSystemRetryPossible() Then
        Else
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetShiiresakiMaster = True
    
End Function

Function afCheckHacchuJime()
'************************************************************************
'*  関数名      : Function afCheckHacchuJime
'*  機能概要    : 発注締処理中チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時、発注締中
'*  備考        :
'*  更新履歴    : Rev 16.10.13 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xHacchubiKirikaeTime    '発注日切替時間
    Dim xSetDate                '発注日切替時間を考慮したシステム日付
    
    afCheckHacchuJime = False

    Set xParameterList = New ParameterList    
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT 発注日切替時間 "               '0
    xSql = xSql & "  FROM M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
    xSql = xSql & "  WHERE ID = 1 "        
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afCheckHacchuJime(meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        xHacchubiKirikaeTime = cfTryCStr(xDBResult.FirstData)
    Case Else
        'SQL_NG, SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
        Else
        End If
        Set xParameterList = Nothing
        Call asDisplayMsg(99)
        Exit Function
    End Select    
    xParameterList.Clear()

    '発注日切替時間を考慮し、今の時間が切り替わる前の場合、システム日付 - 1日を発注日とする
    xSetDate = cfSetDatetime
    If cfHour(xSetDate) & ":" & cfMinute(xSetDate) <= xHacchubiKirikaeTime Then
        xSetDate = DateAdd("d", -1, xSetDate)
    End If

    'SQL文
    xSql = ""
    xSql = xSql & " SELECT 発注締日 "               '0
	xSql = xSql & "      , 終了時間 "               '1
    xSql = xSql & "  FROM H_発注締監視F WITH(NOLOCK)"
	xSql = xSql & "  WHERE 発注締日 = ? "
	xSql = xSql & "    AND (終了時間 = '' Or 終了時間 IS NULL) "
    Call xParameterList.AddVarchar(cfFormatDateYMD(cfSetDatetime), 10)   'システム日付:Numeric(8, 0)
        
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afCheckHacchuJime(meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        Call asDisplayMsg(28)
        Exit Function
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
        Else
        End If
        Set xParameterList = Nothing
        Call asDisplayMsg(99)
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afCheckHacchuJime = True
    
End Function

Function afOutRenkeiDataCheck(ByVal vOutputKubun)
'************************************************************************
'*  関数名      : Function afOutRenkeiDataCheck
'*  機能概要    : ファイル出力先チェック状態の取得
'*  引数        : vOutputKubun : 受注データパス
'*  戻り値      : 受注データパスと紐付くファイル出力先区分
'*  備考        :
'*  更新履歴    : Rev 16.10.13 新規作成 by 力久
'************************************************************************
    Dim xIdx    
        

    If vOutputKubun <> 0 Then   '空の場合、新規登録により初期値

        For xIdx = 0 To UBound(agstrOutDataRenkeiPath.RecordTbl, 2)
            If CLng(vOutputKubun) = CLng(agstrOutDataRenkeiPath.RecordTbl(P_CON_OUTDATA_RENKEI_KANRI_OUTPUT_KBN, xIdx)) Then 
                agstrFileOutputKubunNm = CStr(agstrOutDataRenkeiPath.RecordTbl(P_CON_OUTDATA_RENKEI_KANRI_DISPLAY_NAME, xIdx))
                agstrFileOutputKubun = CLng(agstrOutDataRenkeiPath.RecordTbl(P_CON_OUTDATA_RENKEI_KANRI_OUTPUT_KBN, xIdx))
                afOutRenkeiDataCheck = CLng(agstrOutDataRenkeiPath.RecordTbl(P_CON_OUTDATA_RENKEI_KANRI_OUTPUT_KBN, xIdx))     '設定されているドライブの表示順を初期値としてセット
                Exit Function
            End If
        Next

    End If    
                
    agstrFileOutputKubunNm = CStr(agstrOutDataRenkeiPath.RecordTbl(P_CON_OUTDATA_RENKEI_KANRI_DISPLAY_NAME, 0))
    afOutRenkeiDataCheck = 1

End Function

%>
