<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : pop.asp
'*  版数            : 1.0.0
'*  機能概要        : FTP管理設定（詳細）ウィンドウを表示
'*  備考            :
'*  更新履歴        : 2006/06/23 Ver 6.6.26 新規作成 by T.Yoshimura
'*					: 2007/07/31 Rev 7.7.31 仕入データ抽出機能改善 by 田村
'*                  : Rev 12.7.12 FTP食材マスタのCSVフォーマット対応 by tamura
'*              　　: Rev 17.1.18 新規登録・複写登録時、更新ボタンが押せないバグ修正 by 酒匂
'*                  : Rev 22.6.14 V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'*                  : Rev 23.4.12 V2A9-488トーホー様買掛システム（1次フェーズ） by 徳永
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title>FTP管理設定（詳細）</title>
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">	
	<script type="text/javascript" src="../../common/javascript/jquery.js"></script>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
<% 
Dim agintNewFlg             '新規フラグ
Dim agintKanriPattern		'管理パターン
Dim agstrKanriPattern(2)
agstrKanriPattern(0) = "通常"
agstrKanriPattern(1) = "専用（トーホー日配品）"
agstrKanriPattern(2) = "専用（トーホー発注）"
Dim agintShiireCstKbn		'仕入抽出区分
Dim agstrShiireCstKbn(4)
agstrShiireCstKbn(0) = "抽出なし"
agstrShiireCstKbn(1) = "更新分のみ"
agstrShiireCstKbn(2) = "最新買掛済分"
agstrShiireCstKbn(3) = "未買掛締分"
agstrShiireCstKbn(4) = "修正不可伝票分"
Dim agintShokuzaiKeishiki	'食材抽出形式
Dim agstrShokuzaiKeishiki(1)
agstrShokuzaiKeishiki(0) = "DAT"
agstrShokuzaiKeishiki(1) = "CSV"
Dim agintShokuzaiCstKbn		'食材抽出区分
Dim agstrShokuzaiCstKbn(9)
agstrShokuzaiCstKbn(0) = "抽出なし"
agstrShokuzaiCstKbn(1) = "更新分のみ"
agstrShokuzaiCstKbn(2) = "使用分のみ"
agstrShokuzaiCstKbn(9) = "全件"
Dim agintShiiresakiYusenKbn	'仕入先優先区分
Dim agstrShiiresakiYusenKbn(1)
agstrShiiresakiYusenKbn(0) = "自社仕入先コードを優先"
agstrShiiresakiYusenKbn(1) = "ASPIT仕入先コードを優先"
Dim agintKintaiCstKbn		'勤怠抽出区分
Dim agstrKintaiCstKbn(3)
agstrKintaiCstKbn(0) = "抽出なし"
agstrKintaiCstKbn(1) = "更新分のみ"
agstrKintaiCstKbn(2) = "最新勤怠締分"
agstrKintaiCstKbn(3) = "未勤怠締分"

Dim agstrShiireDataCstTime		'仕入データ抽出実行時刻
Dim agstrShokuzaiDataCstTime	'食材データ抽出実行時刻
Dim agstrKintaiDataCstTime		'勤怠データ抽出実行時刻
Dim agstrFtpPath				'FTPパス
Dim agstrMailAddr				'メールアドレス

'初期表示用データ
Dim agintTsyKigyoCd				'FTP設定対象企業CD
Dim agstrTsyKigyo				'FTP設定対象企業
Dim agintTsySelKigyoKbn			'FTP設定対象企業選択表示区分
Dim agstrTsyKigyoFtpPath		'FTP設定対象企業FTP出力先パス
Dim agintTsyTenpoCd				'FTP設定対象店舗CD
Dim agintTsyTFcCd				'FTP設定対象FC企業CD
Dim agstrTsyTenpo				'FTP設定対象店舗
Dim agintTsySelTenpoKbn			'FTP設定対象店舗選択表示区分
Dim agstrTsyTenpoFtpPath		'FTP設定対象店舗FTP出力先パス

'FTP出力先パス表示(innerHTML部)
Dim agstrinnerSelKigyo			'選択企業
Dim agstrinnerSelTenpo			'選択店舗
Dim agstrFtpOutPathK			'FTP出力先パス(企業)
Dim agstrFtpOutPathT			'FTP出力先パス(店舗)

'FTPパス選択データ(確認表示用)
Dim agstrSelKigyo				'FTP設定対象企業
Dim agstrSelTenpo				'FTP設定対象店舗
Dim hidHyojiKbn
Dim agchkPathK					'企業(FCｼﾞｰ)単位パス出力チェック(企業) 
Dim agchkPathTK					'企業(FCｼﾞｰ)単位パス出力チェック(店舗) 
Dim agchkPathTT					'店舗個別チェック		

Dim agintFtpPhase			'フェイズ
' 0:新規登録時の設定画面表示
' 1:更新時の設定画面表示
' 5:新規登録時の設定確認画面表示
' 6:更新時の設定確認画面表示

	'メイン
	call asMain
	
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/06/23 Ver 6.6.26 新規作成 by T.Yoshimura
'*              : 2011/11/22 Rev 11.11.22 FTP設定があってFTP設定対象企業の選択がない場合、FTP設定対象企業に"自企業"が選択されるバグ修正
'*              :                         ※選択されていたため、そのまま更新すると「店舗CD=0」が意図せず登録される by M.Iiduka
'*              : Rev 12.7.12 FTP食材マスタのCSVフォーマット対応 by tamura
'************************************************************************

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	'フィールド項目セット
	Dim defaultFtpPath
	If Request("hidKigyoCd") = "" Then
		defaultFtpPath = ""
	Else
		defaultFtpPath = request("txtFtpPath")
	End If
	
	agintNewFlg = 0
	agintKanriPattern        = afRequestToInt("rdoKanriPattern", 0)					'管理パターン
	If agintKanriPattern <> 0 And agintKanriPattern <> 1 And agintKanriPattern <> 2 Then
		agintKanriPattern = 0
		agintNewFlg = 1 '初期
	End If
	agintShiireCstKbn        = afRequestToInt("rdoShiireCstKbn", 0)					'仕入抽出区分
	agintShokuzaiKeishiki    = afRequestToInt("rdoShokuzaiKeishiki", 0)				'食材抽出形式
	agintShokuzaiCstKbn      = afRequestToInt("rdoShokuzaiCstKbn", 0)				'食材抽出区分
	agintShiiresakiYusenKbn  = afRequestToInt("rdoShiiresakiYusenKbn", 0)			'仕入先優先区分
	agintKintaiCstKbn        = afRequestToInt("rdoKintaiCstKbn", 0)					'勤怠抽出区分
	agstrShiireDataCstTime   = afRequestToStr("txtShiireDataCstTime", "")			'仕入データ抽出実行時刻
	agstrShokuzaiDataCstTime = afRequestToStr("txtShokuzaiDataCstTime", "")			'食材データ抽出実行時刻
	agstrKintaiDataCstTime   = afRequestToStr("txtKintaiDataCstTime", "")			'勤怠データ抽出実行時刻
	agstrFtpPath             = afRequestToStr("txtFtpPath", defaultFtpPath)			'FTPパス(トーホー用)
	agstrMailAddr            = afRequestToStr("txtMailAddr", "")					'メールアドレス
	
	'初期表示用
	agintTsyKigyoCd      = Split(Request("hidTsyKigyoCd"),",")										'設定対象企業CD
	agstrTsyKigyo        = Split(Request("hidTsyKigyo"),",")										'設定対象企業
	agintTsySelKigyoKbn	 = Split(afRequestToStr("hidselKigyoKbn",request("hidTsySelKigyoKbn")),",")	'設定対象企業選択有無
	agstrTsyKigyoFtpPath = Split(Request("hidTsyKigyoFtpPath"),",")									'企業側FTP出力先パス
	agintTsyTenpoCd      = Split(Request("hidTsyTenpoCd"),",")										'設定対象店舗CD
	agintTsyTFcCd        = Split(Request("hidTsyTFcCd"),",")										'設定対象店舗FCCD
	agstrTsyTenpo        = Split(Request("hidTsyTenpo"),",")										'設定対象店舗
	agintTsySelTenpoKbn  = Split(afRequestToStr("hidselTenpoKbn",request("hidTsySelTenpoKbn")),",")	'設定対象店舗選択有無
	agstrTsyTenpoFtpPath = Split(Request("hidTsyTenpoFtpPath"),",")									'店舗側FTP出力先パス
	
	'FTP出力先パス表示(innerHTML部)
	agstrinnerSelKigyo   = Split(Request("hidinnerSelKigyo"),",")										'選択企業
	agstrinnerSelTenpo   = Split(Request("hidinnerSelTenpo"),",")										'選択店舗
	agstrFtpOutPathK     = Split(afRequestToStr("txtSelFtpOutPathK",Request("hidDefFtpOutPathK")),",")	'選択企業FTP出力先パス
	agstrFtpOutPathT     = Split(afRequestToStr("txtSelFtpOutPathT",Request("hidDefFtpOutPathT")),",")	'選択店舗FTP出力先パス

	agchkPathK           = afRequestToInt("hidchkPathK",0)									'企業(FCｼﾞｰ)単位パス出力チェック(企業) 
	agchkPathTK          = afRequestToInt("hidchkPathTK",0)									'企業(FCｼﾞｰ)単位パス出力チェック(店舗) 
	agchkPathTT          = afRequestToInt("hidchkPathTT",0)									'店舗個別チェック	
	
	If Request("hidFtpPhase") = "" Then	'フェイズ設定
		agintFtpPhase = 0
	Else
		agintFtpPhase = CInt(Request("hidFtpPhase"))
	End If
	
	Select Case agintFtpPhase
	Case 0,1
	'設定画面
		Call asSetteiHTML(agintFtpPhase)
	Case 5,6
	'データ設定終了
		Call asKakuninHTML(agintFtpPhase)
	End Select
	
End Sub

Sub asSetteiHTML(apintFtpPhase)
'************************************************************************
'*  関数名      : Sub asSetteiHTML()
'*  版数        : 001
'*  機能概要    : 設定画面のHTML文作成
'*  引数        : apintFtpPhase フェイズ設定値 0:新規、1:更新
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/06/23 Ver 6.6.26 新規作成 by T.Yoshimura
'*				: 2007/07/31 Rev 7.7.31 仕入データ抽出機能改善 by 田村
'*				: 2009/10/01 Ver 003 初期表示で自企業選択状態に変更 by 鈴木
'*              : Rev 12.7.12 FTP食材マスタのCSVフォーマット対応(ﾗｼﾞｵﾎﾞﾀﾝﾗﾍﾞﾙ選択可対応) by tamura
'*              : Rev 17.1.18 新規登録・複写登録時、更新ボタンが押せないバグ修正 by 酒匂
'************************************************************************
	Dim xIdx
	Dim apintNextPhase
	Dim apstrKanriPatternChecked(2)
	Dim apstrShiireCstKbnChecked(4)
	Dim apstrShokuzaiKeishikiChecked(1)
	Dim apstrShokuzaiCstKbnChecked(9)
	Dim apstrShiiresakiYusenKbnChecked(1)
	Dim apstrKintaiCstKbnChecked(3)

	If apintFtpPhase = 0 Then
		apintNextPhase = 5
	Else
		apintNextPhase = 6
	End If
	
	For xIdx = 0 To UBound(apstrKanriPatternChecked)
		apstrKanriPatternChecked(xIdx) = ""
	Next
	For xIdx = 0 To UBound(apstrShiireCstKbnChecked)
		apstrShiireCstKbnChecked(xIdx) = ""
	Next
	For xIdx = 0 To UBound(apstrShokuzaiCstKbnChecked)
		apstrShokuzaiCstKbnChecked(xIdx) = ""
	Next
	For xIdx = 0 To UBound(apstrShiiresakiYusenKbnChecked)
		apstrShiiresakiYusenKbnChecked(xIdx) = ""
	Next
	For xIdx = 0 To UBound(apstrKintaiCstKbnChecked)
		apstrKintaiCstKbnChecked(xIdx) = ""
	Next
	
	apstrKanriPatternChecked(agintKanriPattern)             = "checked"
	apstrShiireCstKbnChecked(agintShiireCstKbn)             = "checked"
	apstrShokuzaiKeishikiChecked(agintShokuzaiKeishiki)     = "checked"
	apstrShokuzaiCstKbnChecked(agintShokuzaiCstKbn)         = "checked"
	apstrShiiresakiYusenKbnChecked(agintShiiresakiYusenKbn) = "checked"
	apstrKintaiCstKbnChecked(agintKintaiCstKbn)             = "checked"

%>

<script Language="JavaScript">
<!--
//=================================================
// 画面ロード時
//=================================================
$(function () {
	asChgKanriPattern(<% =agintKanriPattern %>);
	asChgShiireCstKbn(<% =agintShiireCstKbn %>);
	asChgShokuzaiKeishiki(<% =agintShokuzaiKeishiki %>);
	asChgShokuzaiCstKbn(<% =agintShokuzaiCstKbn %>);
	asChgKintaiCstKbn(<% =agintKintaiCstKbn %>);
	window.opener.asChgButtonsDisabled(true);
})

//表示の切り替え
function asChgKanriPattern(intPatern)
{
    if (intPatern == 1 || intPatern == 2) {
	// トーホー時
		// 通常用：非表示
		rowNormal1.style.display="none"
	    rowNormal1.style.visibility="collapse"
		rowNormal2.style.display="none"
	    rowNormal2.style.visibility="collapse"
		rowNormal3.style.display="none"
	    rowNormal3.style.visibility="collapse"
		rowNormal4.style.display="none"
	    rowNormal4.style.visibility="collapse"
		rowNormal5.style.display="none"
	    rowNormal5.style.visibility="collapse"
		rowNormal6.style.display="none"
	    rowNormal6.style.visibility="collapse"
		rowNormal7.style.display="none"
	    rowNormal7.style.visibility="collapse"
		rowNormal8.style.display="none"
	    rowNormal8.style.visibility="collapse"
		rowNormal9.style.display="none"
	    rowNormal9.style.visibility="collapse"
		rowNormal10.style.display="none"
	    rowNormal10.style.visibility="collapse"
		rowNormal11.style.display="none"
		rowNormal11.style.visibility="collapse"
		rowNormal12.style.display="none"
	    rowNormal12.style.visibility="collapse"
		rowNormal13.style.display="none"
	    rowNormal13.style.visibility="collapse"
		rowNormal14.style.display="none"
		rowNormal14.style.visibility="collapse"

        // 専用（トーホー日配品）：表示
	    if (intPatern == 1) {
	        rowToho1.style.display=""
	        rowToho1.style.visibility="visible"
	        rowTohoNew1.style.display="none"
	        rowTohoNew1.style.visibility="collapse"

	    // 専用（トーホー発注）：表示
	    }else{
	        rowToho1.style.display="none"
	        rowToho1.style.visibility="collapse"
	        rowTohoNew1.style.display=""
	        rowTohoNew1.style.visibility="visible"
	    }

	    rowToho2.style.display=""
	    rowToho2.style.visibility="visible"
	    rowToho3.style.display=""
	    rowToho3.style.visibility="visible"

		<% if apintFtpPhase = 1 then %>
			if ("<%=agstrFtpPath%>"==""){
				frmFtpKanri.txtFtpPath.value="FTP<%=right("00000000" + request("hidKigyoCd"),8)%>"
			}
		<% end if%>
	} else {
	// 通常時
		// 通常用：表示
		if ((<%=agintFtpPhase%>==0)||(<%=agintFtpPhase%>==5)){	
			//新規登録時
			rowNormal1.style.display=""
			rowNormal1.style.visibility="visible"
			rowNormal2.style.display=""
			rowNormal2.style.visibility="visible"
			rowNormal3.style.display=""
			rowNormal3.style.visibility="visible"
			rowNormal4.style.display=""
			rowNormal4.style.visibility="visible"
			rowNormal5.style.display=""
		    rowNormal5.style.visibility="visible"
			rowNormal6.style.display=""
			rowNormal6.style.visibility="visible"
			rowNormal7.style.display=""
			rowNormal7.style.visibility="visible"
			rowNormal8.style.display=""
			rowNormal8.style.visibility="visible"
			rowNormal9.style.display=""
		    rowNormal9.style.visibility="visible"
			rowNormal10.style.display="none"
		    rowNormal10.style.visibility="collapse"
			rowNormal11.style.display="none"
		    rowNormal11.style.visibility="collapse"	
			rowNormal12.style.display="none"
		    rowNormal12.style.visibility="collapse"
			rowNormal13.style.display="none"
		    rowNormal13.style.visibility="collapse"
			rowNormal14.style.display=""
			rowNormal14.style.visibility="visible"
		}else{	
			//更新時
			rowNormal1.style.display=""
			rowNormal1.style.visibility="visible"
			rowNormal2.style.display=""
			rowNormal2.style.visibility="visible"
			rowNormal3.style.display=""
			rowNormal3.style.visibility="visible"
			rowNormal4.style.display=""
			rowNormal4.style.visibility="visible"
			rowNormal5.style.display=""
			rowNormal5.style.visibility="visible"
			rowNormal6.style.display=""
			rowNormal6.style.visibility="visible"
			rowNormal7.style.display=""
			rowNormal7.style.visibility="visible"
			rowNormal8.style.display=""
			rowNormal8.style.visibility="visible"
			rowNormal9.style.display=""
			rowNormal9.style.visibility="visible"
			rowNormal10.style.display=""
			rowNormal10.style.visibility="visible"
			rowNormal11.style.display=""
			rowNormal11.style.visibility="visible"	
			rowNormal12.style.display=""
			rowNormal12.style.visibility="visible"	
			rowNormal13.style.display=""
			rowNormal13.style.visibility="visible"	
			rowNormal14.style.display=""
			rowNormal14.style.visibility="visible"	
			}
		// トーホー用：非表示
		rowToho1.style.display="none"
		rowToho1.style.visibility="collapse"
		rowTohoNew1.style.display="none"
		rowTohoNew1.style.visibility="collapse"
		rowToho2.style.display="none"
		rowToho2.style.visibility="collapse"
		rowToho3.style.display="none"
		rowToho3.style.visibility="collapse"
	}
}


//仕入データ抽出実行時刻:設定可否の切り替え
function asChgShiireCstKbn(intPatern)
{
	if (intPatern==0) {
	// 抽出なし
		frmFtpKanri.selShiireDataCstHH.disabled = true;
		frmFtpKanri.selShiireDataCstMM.disabled = true;
		frmFtpKanri.selShiireDataCstHH.options[0].selected = true;
		frmFtpKanri.selShiireDataCstMM.options[0].selected = true;
		frmFtpKanri.txtShiireDataCstTime.value = "";
	} else {
	// それ以外
		var xIdx;
		var xTimes;
		frmFtpKanri.selShiireDataCstHH.disabled = false;
		frmFtpKanri.selShiireDataCstMM.disabled = false;
		xTimes = frmFtpKanri.txtShiireDataCstTime.value.split(":");
		frmFtpKanri.selShiireDataCstHH.options[0].selected = true;
		frmFtpKanri.selShiireDataCstMM.options[0].selected = true;
		if (xTimes.length >= 1) {
			for (xIdx=0; xIdx<frmFtpKanri.selShiireDataCstHH.length; xIdx++) {
				if (frmFtpKanri.selShiireDataCstHH.options[xIdx].value == xTimes[0]) {
					frmFtpKanri.selShiireDataCstHH.options[xIdx].selected = true;
				}
			}
		}
		if (xTimes.length >= 2) {
			for (xIdx=0; xIdx<frmFtpKanri.selShiireDataCstMM.length; xIdx++) {
				if (frmFtpKanri.selShiireDataCstMM.options[xIdx].value == xTimes[1]) {
					frmFtpKanri.selShiireDataCstMM.options[xIdx].selected = true;
				}
			}
		}
	}
}
//食材抽出形式変更
function asChgShokuzaiKeishiki(intPatern)
{
	if (intPatern==0) {
	// DAT
			$("#rdoShokuzaiCstKbn1").attr('disabled', ''); 
			$("#rdoShokuzaiCstKbn2").attr('disabled', ''); 
	} else {
	// CSV
		xMsg ="CSV選択時は「食材抽出区分：抽出無し」\nまたは「食材抽出区分：全件」のみ選択できます";
		switch($("input[name='rdoShokuzaiCstKbn']:checked").val()){
			case "1":
			//更新分のみ選択時
				alert(xMsg);
				$("input[name='rdoShokuzaiCstKbn']").val(["9"]);
				break;
			case "2":
			//使用分のみ選択時
				alert(xMsg);
				$("input[name='rdoShokuzaiCstKbn']").val(["9"]);
				break;
			default:
				break;
		}
		$("#rdoShokuzaiCstKbn1").attr('disabled', 'disabled'); 
		$("#rdoShokuzaiCstKbn2").attr('disabled', 'disabled'); 
	}
}
//食材データ抽出実行時刻:設定可否の切り替え
function asChgShokuzaiCstKbn(intPatern)
{
	if (intPatern==0) {
	// 抽出なし
		frmFtpKanri.selShokuzaiDataCstHH.disabled = true;
		frmFtpKanri.selShokuzaiDataCstMM.disabled = true;
		frmFtpKanri.selShokuzaiDataCstHH.options[0].selected = true;
		frmFtpKanri.selShokuzaiDataCstMM.options[0].selected = true;
		frmFtpKanri.txtShokuzaiDataCstTime.value = "";
	} else {
	// それ以外
		var xIdx;
		var xTimes;
		frmFtpKanri.selShokuzaiDataCstHH.disabled = false;
		frmFtpKanri.selShokuzaiDataCstMM.disabled = false;
		xTimes = frmFtpKanri.txtShokuzaiDataCstTime.value.split(":");
		frmFtpKanri.selShokuzaiDataCstHH.options[0].selected = true;
		frmFtpKanri.selShokuzaiDataCstMM.options[0].selected = true;
		if (xTimes.length >= 1) {
			for (xIdx=0; xIdx<frmFtpKanri.selShokuzaiDataCstHH.length; xIdx++) {
				if (frmFtpKanri.selShokuzaiDataCstHH.options[xIdx].value == xTimes[0]) {
					frmFtpKanri.selShokuzaiDataCstHH.options[xIdx].selected = true;
				}
			}
		}
		if (xTimes.length >= 2) {
			for (xIdx=0; xIdx<frmFtpKanri.selShokuzaiDataCstMM.length; xIdx++) {
				if (frmFtpKanri.selShokuzaiDataCstMM.options[xIdx].value == xTimes[1]) {
					frmFtpKanri.selShokuzaiDataCstMM.options[xIdx].selected = true;
				}
			}
		}
	}
}
//勤怠データ抽出実行時刻:設定可否の切り替え
function asChgKintaiCstKbn(intPatern)
{
	if (intPatern==0) {
	// 抽出なし
		frmFtpKanri.selKintaiDataCstHH.disabled = true;
		frmFtpKanri.selKintaiDataCstMM.disabled = true;
		frmFtpKanri.selKintaiDataCstHH.options[0].selected = true;
		frmFtpKanri.selKintaiDataCstMM.options[0].selected = true;
		frmFtpKanri.txtKintaiDataCstTime.value = "";
	} else {
	// それ以外
		var xIdx;
		var xTimes;
		frmFtpKanri.selKintaiDataCstHH.disabled = false;
		frmFtpKanri.selKintaiDataCstMM.disabled = false;
		xTimes = frmFtpKanri.txtKintaiDataCstTime.value.split(":");
		frmFtpKanri.selKintaiDataCstHH.options[0].selected = true;
		frmFtpKanri.selKintaiDataCstMM.options[0].selected = true;
		if (xTimes.length >= 1) {
			for (xIdx=0; xIdx<frmFtpKanri.selKintaiDataCstHH.length; xIdx++) {
				if (frmFtpKanri.selKintaiDataCstHH.options[xIdx].value == xTimes[0]) {
					frmFtpKanri.selKintaiDataCstHH.options[xIdx].selected = true;
				}
			}
		}
		if (xTimes.length >= 2) {
			for (xIdx=0; xIdx<frmFtpKanri.selKintaiDataCstMM.length; xIdx++) {
				if (frmFtpKanri.selKintaiDataCstMM.options[xIdx].value == xTimes[1]) {
					frmFtpKanri.selKintaiDataCstMM.options[xIdx].selected = true;
				}
			}
		}
	}
}

//時刻設定
function SetTime(xHour,xMin){
	if (xHour=="" || xMin==""){return("")}
	return(xHour + ':' + xMin);
}

//更新処理の呼び出し
function afUpdateFtp()
{
    
	//禁則文字チェック
    <% if apintFtpPhase = 1 then %>	//更新時
        if (selectcntK>0){		//選択企業有
		    //FTP出力先パス(企業)のテキfrmFtpKanri.txtSelFtpOutPathKストが１つなのか複数なのかで単一処理かループ処理かを分ける
            if (frmFtpKanri.txtSelFtpOutPathK.length==null){
			    csFuncChkSQL(frmFtpKanri.txtSelFtpOutPathK);
            }else{
			    for (jIdx=0;jIdx<frmFtpKanri.txtSelFtpOutPathK.length;jIdx++){
				    csFuncChkSQL(frmFtpKanri.txtSelFtpOutPathK[jIdx]);
			    }
		    }
	    }

	    if (selectcntT>0){		//選択店舗有
		    //FTP出力先パス(店舗)のテキストが１つなのか複数なのかで単一処理かループ処理かを分ける
		    if (frmFtpKanri.txtSelFtpOutPathT.length==null){
			    csFuncChkSQL(frmFtpKanri.txtSelFtpOutPathT);
		    }else{
			    for (jIdx=0;jIdx<frmFtpKanri.txtSelFtpOutPathT.length;jIdx++){
				    csFuncChkSQL(frmFtpKanri.txtSelFtpOutPathT[jIdx]);
			    }
		    }
	    }
	
		csFuncChkSQL(frmFtpKanri.txtFtpPath);
    <% else %>
        //新規時
		csFuncChkSQL(frmFtpKanri.txtShinkiFtpPath);
		csFuncChkSQL(frmFtpKanri.txtShinkiFtpOutPath);
	<% end if %>
	csFuncChkSQL(frmFtpKanri.txtMailAddr);

	//通常時
	if (afGetRadioSelectedValue(frmFtpKanri.rdoKanriPattern, 0) == 0) {
	
		//チェックボックスの値を取得
	if (frmFtpKanri.chkPathK.checked==true){		//選択対象企業 企業(FCｼﾞｰ)単位パス出力
		frmFtpKanri.chkPathK.value="1"
	}else{
		frmFtpKanri.chkPathK.value="0"
	}
	if (frmFtpKanri.chkPathTK.checked==true){	//選択対象店舗 企業(FCｼﾞｰ)単位パス出力
		frmFtpKanri.chkPathTK.value="1"
	}else{
		frmFtpKanri.chkPathTK.value="0"
	}
	if (frmFtpKanri.chkPathTT.checked==true){	//選択対象企業 企業(FCｼﾞｰ)単位パス出力
		frmFtpKanri.chkPathTT.value="1"
	}else{
		frmFtpKanri.chkPathTT.value="0"
	}		
	
	var jSelK="";
	var jSelKCd="";
	var jSelKbnK="";	
		for (jIdx=0;jIdx<frmFtpKanri.selSetteiTsyKigyoCd.length;jIdx++){
			if (frmFtpKanri.selSetteiTsyKigyoCd[jIdx].selected){
				if (jIdx==0){	//自企業
					jSelK=jSelK+","+"自企業"
				}else{		//その他企業
					jSelK=jSelK+","+frmFtpKanri.selSetteiTsyKigyoCd[jIdx].text;
				}
				jSelKCd=jSelKCd+","+frmFtpKanri.selSetteiTsyKigyoCd[jIdx].value;
				jSelKbnK=jSelKbnK+","+1;
			}else{		//選択なし
				jSelKbnK=jSelKbnK+","+0;
			}
		}
		
	var jSelT="";
	var jSelTCd="";
	var jSelTFCd="";
	var jSelKbnT="";
		for (jIdx=0;jIdx<frmFtpKanri.selSetteiTsyTenpoCd.length;jIdx++){
			if (frmFtpKanri.selSetteiTsyTenpoCd[jIdx].selected){
				jSelT=jSelT+","+frmFtpKanri.selSetteiTsyTenpoCd[jIdx].text;
				jSelTCd=jSelTCd+","+frmFtpKanri.selSetteiTsyTenpoCd[jIdx].value.substr(0,4);
				jSelTFCd=jSelTFCd+","+frmFtpKanri.selSetteiTsyTenpoCd[jIdx].value.substr(4,11);
				jSelKbnT=jSelKbnT+","+1
			}else{		//店舗選択無
				jSelKbnT=jSelKbnT+","+0
			}
		}
		if (frmFtpKanri.selSetteiTsyTenpoCd.length!=0){		//店舗が一つ以上有
			if ((jSelK=="") && (jSelT=="")){		//企業も店舗も選択なし→全企業・店舗
				for (jIdx=0;jIdx<frmFtpKanri.selSetteiTsyKigyoCd.length;jIdx++){
					jSelK=jSelK+","+frmFtpKanri.selSetteiTsyKigyoCd[jIdx].text;
					jSelKCd=jSelKCd+","+frmFtpKanri.selSetteiTsyKigyoCd[jIdx].value;
					jSelKbnK=jSelKbnK+","+0
					
				}
				for (jIdx=0;jIdx<frmFtpKanri.selSetteiTsyTenpoCd.length;jIdx++){
					jSelT=jSelT+","+frmFtpKanri.selSetteiTsyTenpoCd[jIdx].text;
					jSelTCd=jSelTCd+","+frmFtpKanri.selSetteiTsyTenpoCd[jIdx].value.substr(0,4);
					jSelTFCd=jSelTFCd+","+frmFtpKanri.selSetteiTsyTenpoCd[jIdx].value.substr(4,11);
					jSelKbnT=jSelKbnT+","+0
				}
			//	frmFtpKanri.HyojiKbn.value=1
			}
		}else{	//店舗なし かつ 企業選択なし (自企業のみ)
			if (jSelK==""){
				jSelK=jSelK+","+"自企業"
				jSelKbnK=jSelKbnK+","+1;
			}
		}
		
		frmFtpKanri.hidSelKigyo.value=jSelK.substr(1)
		frmFtpKanri.hidTsySelKigyoKbn.value=jSelKbnK.substr(1)
				
		frmFtpKanri.hidSelTenpo.value=jSelT.substr(1)
		frmFtpKanri.hidTsySelTenpoKbn.value=jSelKbnT.substr(1)	
		
	
		window.opener.frmKakunin.hidSelKigyo.value = frmFtpKanri.hidSelKigyo.value;
		window.opener.frmKakunin.hidSelKigyoCd.value = jSelKCd.substr(1)
		window.opener.frmKakunin.hidSelTenpo.value =frmFtpKanri.hidSelTenpo.value;
		window.opener.frmKakunin.hidSelTenpoCd.value =jSelTCd.substr(1)
		window.opener.frmKakunin.hidSelTenpoFCd.value=jSelTFCd.substr(1)
		window.opener.frmKakunin.hidKanriPattern.value = afGetRadioSelectedValue(frmFtpKanri.rdoKanriPattern, 0);
		window.opener.frmKakunin.hidShiireCstKbn.value = afGetRadioSelectedValue(frmFtpKanri.rdoShiireCstKbn, 0);
		window.opener.frmKakunin.hidShokuzaiKeishiki.value = afGetRadioSelectedValue(frmFtpKanri.rdoShokuzaiKeishiki, 0);
		window.opener.frmKakunin.hidShokuzaiCstKbn.value = afGetRadioSelectedValue(frmFtpKanri.rdoShokuzaiCstKbn, 0);
		window.opener.frmKakunin.hidShiiresakiYusenKbn.value = afGetRadioSelectedValue(frmFtpKanri.rdoShiiresakiYusenKbn, 0);
		window.opener.frmKakunin.hidKintaiCstKbn.value = afGetRadioSelectedValue(frmFtpKanri.rdoKintaiCstKbn, 0);
		window.opener.frmKakunin.hidShiireDataCstTime.value = frmFtpKanri.txtShiireDataCstTime.value;
		window.opener.frmKakunin.hidShokuzaiDataCstTime.value = frmFtpKanri.txtShokuzaiDataCstTime.value;
		window.opener.frmKakunin.hidKintaiDataCstTime.value = frmFtpKanri.txtKintaiDataCstTime.value;
		window.opener.frmKakunin.hidchkPathK.value = frmFtpKanri.chkPathK.value;
		window.opener.frmKakunin.hidchkPathTK.value = frmFtpKanri.chkPathTK.value;
		window.opener.frmKakunin.hidchkPathTT.value = frmFtpKanri.chkPathTT.value;
		//データをfrmKakuninへ送る
		//FTP出力先パスは、確認画面onload時に送信
		
		//桁数チェック・空文字チェック
		//選択企業FTP出力先パス
		<% if apintFtpPhase = 1 then	%>	//更新時
			if (selectcntK>0){		//選択企業有
				if (frmFtpKanri.txtSelFtpOutPathK.length==null){
					if (csFuncChkLength(frmFtpKanri.txtSelFtpOutPathK,50)==false){
						return false;
					}
					if (frmFtpKanri.txtSelFtpOutPathK.value==""){
						alert("FTP出力先パスを入力して下さい。");
						return false;
					}
				}else{
					for (jIdx=0;jIdx<frmFtpKanri.txtSelFtpOutPathK.length;jIdx++){
						if (csFuncChkLength(frmFtpKanri.txtSelFtpOutPathK[jIdx],50)==false){
							return false;
						}
						if (frmFtpKanri.txtSelFtpOutPathK[jIdx].value==""){
							alert("FTP出力先パスを入力して下さい。");
							return false;
						}
					}
				}
			}
			//選択店舗FTP出力先パス
			if (selectcntT>0){		//選択店舗有
				if (frmFtpKanri.txtSelFtpOutPathT.length==null){
					if (csFuncChkLength(frmFtpKanri.txtSelFtpOutPathT,50)==false){
						return false;
					}
					if (frmFtpKanri.txtSelFtpOutPathT.value==""){
						alert("FTP出力先パスを入力して下さい。");
						return false;
					}
				}else{
					for (jIdx=0;jIdx<frmFtpKanri.txtSelFtpOutPathT.length;jIdx++){
						if (csFuncChkLength(frmFtpKanri.txtSelFtpOutPathT[jIdx],50)==false){
							return false;
						}
						if (frmFtpKanri.txtSelFtpOutPathT[jIdx].value==""){
							alert("FTP出力先パスを入力して下さい。");
							return false;
						}
					}
				}
			}
		<%else%>
			if (csFuncChkLength(frmFtpKanri.txtShinkiFtpOutPath,50)==false){
				return false;
			}
			if (frmFtpKanri.txtShinkiFtpOutPath.value==""){
				alert("FTP出力先パスを入力して下さい。");
				return false;
			}
		<%end if%>
	}
    //専用（トーホー日配品）、専用（トーホー発注）時
	if (afGetRadioSelectedValue(frmFtpKanri.rdoKanriPattern, 0) == 1 || afGetRadioSelectedValue(frmFtpKanri.rdoKanriPattern, 0) == 2) {
		//桁数チェック
		<% if apintFtpPhase = 1 then	%>	//更新時
			if (csFuncChkLength(frmFtpKanri.txtFtpPath,50)==false){
				return false;
			}
			if (frmFtpKanri.txtFtpPath.value==""){
				alert("FTPパスを入力して下さい。");
				return false;
			}
			if (csFuncChkLength(frmFtpKanri.txtMailAddr,50)==false){
				return false;
			}
			if (frmFtpKanri.txtMailAddr.value==""){
				alert("メールアドレスを入力して下さい。");
				return false;
			}
			window.opener.frmKakunin.hidKanriPattern.value = afGetRadioSelectedValue(frmFtpKanri.rdoKanriPattern, 0);
			window.opener.frmKakunin.hidFtpPath.value = frmFtpKanri.txtFtpPath.value;
			window.opener.frmKakunin.hidMailAddr.value = frmFtpKanri.txtMailAddr.value;
		<% else	%>//新規時
			if (csFuncChkLength(frmFtpKanri.txtShinkiFtpPath,50)==false){
				return false;
			}
			if (frmFtpKanri.txtShinkiFtpPath.value==""){
				alert("FTPパスを入力して下さい。");
				return false;
			}
			if (csFuncChkLength(frmFtpKanri.txtMailAddr,50)==false){
				return false;
			}
			if (frmFtpKanri.txtMailAddr.value==""){
				alert("メールアドレスを入力して下さい。");
				return false;
			}
			window.opener.frmKakunin.hidKanriPattern.value = afGetRadioSelectedValue(frmFtpKanri.rdoKanriPattern, 0);
			window.opener.frmKakunin.hidFtpPath.value = frmFtpKanri.txtShinkiFtpPath.value;
			window.opener.frmKakunin.hidMailAddr.value = frmFtpKanri.txtMailAddr.value;
		<% end if	%>
	}
	frmFtpKanri.submit();
	return true;
}

//ラジオボタンの選択値取得
function afGetRadioSelectedValue(radioButton, intDefault)
{
	var apIdx;
	for (apIdx = 0; apIdx < radioButton.length; apIdx++) {
		if (radioButton[apIdx].checked) {
			return radioButton[apIdx].value;
		}
	}
	return intDefault;
}
<%
	call csFuncChkLength
	call csFuncChkSQL
%>
//ｾﾚｸﾄﾎﾞｯｸｽ・FTPパス初期表示設定
var xJDefHTML ="";
var xJDefHTML1 = "<table border=1 cellpadding=0 cellspacing=0 width=100%>";
var xJDefHTML2 ="";
var xjTempK="";
var xjTempT="";
var xjTempKCd="";

var selectcntK=0;	//選択企業数
var selectcntT=0;	//選択店舗数
<%	//初期表示時
	if (request("hidinnerSelKigyo")="" and request("hidinnerSelTenpo")="" and request("hidDefFtpOutPathK")="" and request("hidDefFtpOutPathT")="") then
		if UBound(agstrTsyKigyo)=0 then
			if request("hidTsySelKigyoKbn") = 1 then
%>				selectcntK=selectcntK+1
				xJDefHTML1=xJDefHTML1+ "<tr><td bgcolor=<%=ORDER_TABLE_FIELD%>><font color=black>自企業</font></td>"
				xJDefHTML1=xJDefHTML1+ "<td bgcolor=<%=MASTER_TABLE_FIELD%> width=150px>" 
				xJDefHTML1=xJDefHTML1+ "<input type=text style='width:150px' name=txtSelFtpOutPathK maxlength=50 value=<%=request("hidTsyKigyoFtpPath")%>></td></tr>"
				xjTempK=xjTempK+",自企業"		
<%			end if
		else
			for xIdx=0 to ubound(agstrTsyKigyo)
				if agintTsyKigyoCd(xIdx) = Request("hidKigyoCd") then
					//自企業の場合
					if agintTsySelKigyoKbn(xIdx) = 1 then
%>						selectcntK=selectcntK+1
						xJDefHTML1=xJDefHTML1+ "<tr><td bgcolor=<%=ORDER_TABLE_FIELD%>><font color=black>自企業</font></td>"
						xJDefHTML1=xJDefHTML1+ "<td bgcolor=<%=MASTER_TABLE_FIELD%> width=150px>" 
						xJDefHTML1=xJDefHTML1+ "<input type=text style='width:150px' name=txtSelFtpOutPathK maxlength=50 value=FTP" + '<%=right("00000000" + Request("hidKigyoCd"),8)%>' + "></td></tr>"
						xjTempK=xjTempK+",自企業"
<%					
					end if
				else
					if agintTsySelKigyoKbn(xIdx) = 1 then
%>						selectcntK=selectcntK+1
						xJDefHTML1=xJDefHTML1+ "<tr><td bgcolor=<%=ORDER_TABLE_FIELD%>><font color=black><%=agstrTsyKigyo(xIdx)%></font></td>"
						xJDefHTML1=xJDefHTML1+ "<td bgcolor=<%=MASTER_TABLE_FIELD%> width=150px>" 
						xJDefHTML1=xJDefHTML1+ "<input type=text style='width:150px' name=txtSelFtpOutPathK maxlength=50 value=<%=agstrTsyKigyoFtpPath(xIdx)%>></td></tr>"
						xjTempK=xjTempK+",<%=agstrTsyKigyo(xIdx)%>"
<%					
					end if
				end if
			next
		end if
		
		//店舗初期表示
		if UBound(agstrTsyTenpo)=0 then
			if request("hidTsySelTenpoKbn") = 1 then
%>				selectcntT=selectcntT+1
				xJDefHTML2=xJDefHTML2+ "<tr><td bgcolor=<%=MASTER_TABLE_FIELD%>><font color=black>店舗：　<%=request("hidTsyTenpo")%></font></td>"
				xJDefHTML2=xJDefHTML2+ "<td bgcolor=<%=MASTER_TABLE_FIELD%> width=150px>" 
				xJDefHTML2=xJDefHTML2+ "<input type=text style='width:150px' name=txtSelFtpOutPathT maxlength=50 value=<%=request("hidTsyTenpoFtpPath")%>></td></tr>"
				xjTempT=xjTempT+",<%=request("hidTsySelTenpo")%>"
<%			end if
		else
			for xIdx=0 to ubound(agstrTsyTenpo)		
				if cint(agintTsySelTenpoKbn(xIdx)) = 1 then
%>	
					selectcntT=selectcntT+1
					xJDefHTML2=xJDefHTML2+ "<tr><td bgcolor=<%=MASTER_TABLE_FIELD%>><font color=black>店舗：　<%=agstrTsyTenpo(xIdx)%></font></td>"
					xJDefHTML2=xJDefHTML2+ "<td bgcolor=<%=MASTER_TABLE_FIELD%> width=150px>" 
					xJDefHTML2=xJDefHTML2+ "<input type=text style='width:150px' name=txtSelFtpOutPathT maxlength=50 value=<%=agstrTsyTenpoFtpPath(xIdx)%>></td></tr>"
					xjTempT=xjTempT+",<%=agstrTsyTenpo(xIdx)%>"
<%		
				end if
			next
		end if
%>					//企業・店舗選択無時
	if ((xjTempK=="") && (xjTempT=="")){
		if ("<%=request("hidKigyoCd")%>"!=null){
			selectcntK=selectcntK+1
			xJDefHTML="<table border=1 cellpadding=0 cellspacing=0 width=100%>"
			xJDefHTML=xJDefHTML +"<tr><td bgcolor=<%=ORDER_TABLE_FIELD%>><font color=black>自企業</font></td>"
			xJDefHTML=xJDefHTML + "<td width=150px bgcolor=<%=MASTER_TABLE_FIELD%>>" 
			if (<%=request("hidHyojiKbn")%>==1){
				xJDefHTML=xJDefHTML + "<input type=text style='width:150px' name=txtSelFtpOutPathK maxlength=50 value='<%=Request("txtFtpOutPath")%>'></td></tr></table>"
			}else{
				xJDefHTML=xJDefHTML + "<input type=text style='width:150px' name=txtSelFtpOutPathK maxlength=50 value=FTP" + '<%=right("00000000" + Request("hidKigyoCd"),8)%>' +"></td></tr></table>"
			}
		}
	}else{			//通常時(上記以外)
		if ("<%=request("hidKigyoCd")%>"!=null){
			xJDefHTML=xJDefHTML1+ xJDefHTML2 + "</table>"
		}		
	}
<%			
	else	//確認画面遷移後戻るボタン押下時の初期表示
		//企業表示
		if UBound(agstrinnerSelKigyo)>0 then
			for xIdx=0 to ubound(agstrinnerSelKigyo)
				if agstrinnerSelKigyo(xIdx)=agstrTsyKigyo(0) then
		%>			selectcntK=selectcntK+1
					xJDefHTML1=xJDefHTML1+ "<tr><td bgcolor=<%=ORDER_TABLE_FIELD%>><font color=black>自企業</font></td>"
					xJDefHTML1=xJDefHTML1+ "<td bgcolor=<%=MASTER_TABLE_FIELD%> width=150px>" 
					xJDefHTML1=xJDefHTML1+ "<input type=text style='width:150px' name=txtSelFtpOutPathK maxlength=50 value=<%=agstrFtpOutPathK(xIdx)%>></td></tr>"
					xjTempK=xjTempK+",<%=agstrinnerSelKigyo(xIdx)%>"
	<%			else	%>	
					selectcntK=selectcntK+1			
					xJDefHTML1=xJDefHTML1+ "<tr><td bgcolor=<%=ORDER_TABLE_FIELD%>><font color=black><%=agstrinnerSelKigyo(xIdx)%></font></td>"
					xJDefHTML1=xJDefHTML1+ "<td bgcolor=<%=MASTER_TABLE_FIELD%> width=150px>" 
					xJDefHTML1=xJDefHTML1+ "<input type=text style='width:150px' name=txtSelFtpOutPathK maxlength=50 value=<%=agstrFtpOutPathK(xIdx)%>></td></tr>"
					xjTempK=xjTempK+",<%=agstrinnerSelKigyo(xIdx)%>"
		<%		end if
			next	
		else
			if (request("hidDefFtpOutPathK")<>"") then
	%>			selectcntK=selectcntK+1
				xJDefHTML1=xJDefHTML1+ "<tr><td bgcolor=<%=ORDER_TABLE_FIELD%>><font color=black>自企業</font></td>"
				xJDefHTML1=xJDefHTML1+ "<td bgcolor=<%=MASTER_TABLE_FIELD%> width=150px>" 
				xJDefHTML1=xJDefHTML1+ "<input type=text style='width:150px' name=txtSelFtpOutPathK maxlength=50 value=<%=request("hidDefFtpOutPathK")%>></td></tr>"
				xjTempK=xjTempK+",自企業"
<%			end if			
		end if
			//店舗表示
		if UBound(agstrinnerSelTenpo)>0 then
			for xIdx=0 to ubound(agstrinnerSelTenpo)
	%>			selectcntT=selectcntT+1
				xJDefHTML2=xJDefHTML2+ "<tr><td bgcolor=<%=MASTER_TABLE_FIELD%>><font color=black>店舗：　<%=agstrinnerSelTenpo(xIdx)%></font></td>"
				xJDefHTML2=xJDefHTML2+ "<td width=150px bgcolor=<%=MASTER_TABLE_FIELD%>>" 
				xJDefHTML2=xJDefHTML2+ "<input type=text style='width:150px' name=txtSelFtpOutPathT maxlength=50 value=<%=agstrFtpOutPathT(xIdx)%>></td></tr>"
				xjTempT=xjTempT+",<%=agstrinnerSelTenpo(xIdx)%>"
		<%
			next
		else
			if (request("hidDefFtpOutPathT")<>"") then
	%>			selectcntT=selectcntT+1
				if ('<%=Request("hidinnerSelTenpo")%>'==''){ 
					xJDefHTML2=xJDefHTML2+ "<tr><td bgcolor=<%=MASTER_TABLE_FIELD%>><font color=black>店舗</font></td>"
				}else{
					xJDefHTML2=xJDefHTML2+ "<tr><td bgcolor=<%=MASTER_TABLE_FIELD%>><font color=black>店舗：　<%=Request("hidinnerSelTenpo")%></font></td>"
				}
				xJDefHTML2=xJDefHTML2+ "<td width=150px bgcolor=<%=MASTER_TABLE_FIELD%>>" 
				xJDefHTML2=xJDefHTML2+ "<input type=text style='width:150px' name=txtSelFtpOutPathT maxlength=50 value=<%=request("hidDefFtpOutPathT")%>></td></tr>"
			//	xjTempT=xjTempT+",店舗"
			xjTempT=xjTempT+","
<%			end if
		end if
%>

	//企業・店舗選択無時
	if ((xjTempK=="") && (xjTempT=="")){
		if ("<%=request("hidKigyoCd")%>"!=null){
			selectcntK=selectcntK+1
			xJDefHTML="<table border=1 cellpadding=0 cellspacing=0 width=100%>"
			xJDefHTML=xJDefHTML +"<tr><td bgcolor=<%=ORDER_TABLE_FIELD%>><font color=black>自企業</font></td>"
			xJDefHTML=xJDefHTML + "<td width=150px bgcolor=<%=MASTER_TABLE_FIELD%>>" 
			xJDefHTML=xJDefHTML + "<input type=text style='width:150px' name=txtSelFtpOutPathK maxlength=50 value=<%=request("hidDefFtpOutPathK")%>></td></tr></table>"
		}
	}else{			//通常時(上記以外)
		if ("<%=request("hidKigyoCd")%>"!=null){
			xJDefHTML=xJDefHTML1+ xJDefHTML2 + "</table>"
		}		
	}
<%
	end if
%>	

//設定対象企業・店舗の選択値取得
function ajSetSel(){
var xjTempK="";
var xjTempKCd="";
var xjHTML="";
var xjIdx;
var selKbn="";
var selKigyoKbn="";
var msg="";

	//メッセージ確認
	msg=confirm("表示されている内容が変更される可能性が有ります。\nよろしいですか？");
	if (msg==false){
		return false;
	}
	selectcntK=0;
	selectcntT=0;
	frmFtpKanri.hidHyojiKbn.value=0
	
	xjHTML="<table border=1 cellpadding=0 cellspacing=0 width=100%>"
	//選択対象企業	
		//企業(FCｼﾞｰ)単位パス出力無(設定対象企業)	
	for (jIdx=0;jIdx<(frmFtpKanri.selSetteiTsyKigyoCd.length);jIdx++){
		
		if (frmFtpKanri.selSetteiTsyKigyoCd[jIdx].selected){
			selectcntK=selectcntK+1
			if (frmFtpKanri.chkPathK.checked==true){
				xjHTML=xjHTML + "<tr height=100%><td bgcolor=<%=ORDER_TABLE_FIELD%>><font color=black>" 
				xjHTML=xjHTML + frmFtpKanri.selSetteiTsyKigyoCd[jIdx].text + "</font></td>"
				xjHTML=xjHTML + "<td width=150px><input type=text name=txtSelFtpOutPathK style='width:100%' maxlength=50 value=FTP" + frmFtpKanri.selSetteiTsyKigyoCd[jIdx].value + "></td></tr>"
				xjTempK=xjTempK+","+frmFtpKanri.selSetteiTsyKigyoCd[jIdx].text;
				xjTempKCd=xjTempKCd+","+frmFtpKanri.selSetteiTsyKigyoCd[jIdx].value
			}
		}
	}
	if ((selectcntK>0) &(frmFtpKanri.chkPathK.checked==false)){
		selectcntK=selectcntK+1
		xjHTML=xjHTML + "<tr height=100%><td bgcolor=<%=ORDER_TABLE_FIELD%>><font color=black>自企業</font></td>"
		xjHTML=xjHTML + "<td width=150px><input type=text name=txtSelFtpOutPathK style='width:100%' value=FTP" + '<%=right("00000000" + Request("hidKigyoCd"),8)%>' + "></td></tr>" 
		xjTempK=xjTempK+",自企業"
	}
	
//設定対象店舗
var xjTempTCd="";
var xjTempTFCd="";
var xjTempT="";
var xjHTML2="";
var xjIdx2;
var selTenpoKbn="";
	selectcntT=0;
	for (jIdx2=0;jIdx2<frmFtpKanri.selSetteiTsyTenpoCd.length;jIdx2++){
		if (frmFtpKanri.selSetteiTsyTenpoCd[jIdx2].selected){
			selectcntT=selectcntT+1;
			if　(frmFtpKanri.chkPathTT.checked==true){				//店舗個別パス出力チェック有
				xjHTML2=xjHTML2 + "<tr height=100%><td bgcolor=<%=MASTER_TABLE_FIELD%>><font color=black> " 	
				xjHTML2=xjHTML2 + "店舗：　" + frmFtpKanri.selSetteiTsyTenpoCd[jIdx2].text + "</font></td>"
				xjTempT=xjTempT + "," + frmFtpKanri.selSetteiTsyTenpoCd[jIdx2].text;
				if　(frmFtpKanri.chkPathTK.checked==true){			//企業(FCｼﾞｰ)単位パス出力有(設定対象店舗)
					if (frmFtpKanri.selSetteiTsyTenpoCd[jIdx2].value.substr(4,11)=="00000000"){				//店舗がFCｵｰﾅｰ企業を持っていない場合
						xjHTML2=xjHTML2 + "<td width=150px><input type=text name=txtSelFtpOutPathT style='width:100%' maxlength=50 value=FTP" + '<%=right("00000000" + Request("hidKigyoCd"),8)%>' + "\\" +  frmFtpKanri.selSetteiTsyTenpoCd[jIdx2].value.substr(0,4) + "></td></tr>" 
					}else{
						xjHTML2=xjHTML2 + "<td width=150px><input type=text name=txtSelFtpOutPathT style='width:100%' maxlength=50 value=FTP" + (frmFtpKanri.selSetteiTsyTenpoCd[jIdx2].value).substr(4,11) + "\\" +  frmFtpKanri.selSetteiTsyTenpoCd[jIdx2].value.substr(0,4) + "></td></tr>" 		
					}
				}else{
					xjHTML2=xjHTML2 + "<td width=150px><input type=text name=txtSelFtpOutPathT style='width:100%' maxlength=50 value=FTP" + '<%=right("00000000" + Request("hidKigyoCd"),8)%>' + "\\" + (frmFtpKanri.selSetteiTsyTenpoCd[jIdx2].value).substr(0,4) + "></td></tr>" 
				}
			}else{							//店舗個別パス出力チェック無
				if　(frmFtpKanri.chkPathTK.checked==true){			//企業(FCｼﾞｰ)単位パス出力有(設定対象店舗)
					xjHTML2=xjHTML2 + "<tr height=100%><td bgcolor=<%=MASTER_TABLE_FIELD%>><font color=black> " 	
					if (frmFtpKanri.selSetteiTsyTenpoCd[jIdx2].value.substr(4,11)=="00000000"){			//店舗がFCｵｰﾅｰ企業を持っていない場合
						xjHTML2=xjHTML2 +  "店舗：　" + frmFtpKanri.selSetteiTsyTenpoCd[jIdx2].text + "</font></td>"
						xjHTML2=xjHTML2 + "<td width=150px><input type=text name=txtSelFtpOutPathT style='width:100%' maxlength=50 value=FTP" + '<%=right("00000000" + Request("hidKigyoCd"),8)%>' + "></td></tr>" 
						xjTempT=xjTempT + "," + frmFtpKanri.selSetteiTsyTenpoCd[jIdx2].text;
					}else{
						xjHTML2=xjHTML2 + "店舗：　" + frmFtpKanri.selSetteiTsyTenpoCd[jIdx2].text + "</font></td>"
						xjHTML2=xjHTML2 + "<td width=150px><input type=text name=txtSelFtpOutPathT style='width:100%' maxlength=50 value=FTP" + (frmFtpKanri.selSetteiTsyTenpoCd[jIdx2].value).substr(4,11) + "></td></tr>" 
						xjTempT=xjTempT + "," + frmFtpKanri.selSetteiTsyTenpoCd[jIdx2].text;
					}
				}
			}
		}
	}	
	//店舗部単位パス・店舗個別パスチェック無で、選択店舗がある場合
	if ((frmFtpKanri.chkPathTT.checked==false) & (frmFtpKanri.chkPathTK.checked==false) & (selectcntT>0)){
		selectcntT=selectcntT+1
		xjHTML2=xjHTML2 + "<tr height=100%><td bgcolor=<%=MASTER_TABLE_FIELD%>><font color=black>店舗</font></td>"
		xjHTML2=xjHTML2 + "<td width=150px><input type=text name=txtSelFtpOutPathT style='width:100%' value=FTP" + '<%=right("00000000" + Request("hidKigyoCd"),8)%>' + "></td></tr>" 
//		xjTempT=xjTempT+",店舗"
		xjTempT=xjTempT+","
	}
			
	//選択企業・店舗が無→すべて選択
	if ((selectcntK==0) & (selectcntT==0)){
		selectcntK=selectcntK+1
		xjHTML=xjHTML + "<tr height=100%><td bgcolor=<%=ORDER_TABLE_FIELD%>><font color=black>自企業</font></td>"
		xjHTML=xjHTML + "<td width=150px><input type=text name=txtSelFtpOutPathK style='width:100%' value=FTP" + '<%=right("00000000" + Request("hidKigyoCd"),8)%>' + "></td></tr>" 
		xjTempK=xjTempK+",自企業"
		frmFtpKanri.hidHyojiKbn.value=1
	}

	frmFtpKanri.hidinnerSelKigyo.value=xjTempK.substr(1);
	frmFtpKanri.hidinnerSelTenpo.value=xjTempT.substr(1);
	
	idFTPPath.innerHTML=xjHTML + xjHTML2 + "</table>";
	
	//更新ボタン使用可	
	asChgKosinDisabled(false);

}
//更新ボタン使用判定
function asChgKosinDisabled(apBool){
	btnUpdate.disabled = apBool;
}

//-->
</script> 

<body onload="
<%	if agintFtpPhase=1 then	%>
		idFTPPath.innerHTML=xJDefHTML;
<%	end if	%>
" onunload="window.opener.asChgButtonsDisabled(false);">
	<center>
		<form action="pop.asp" method="post" name="frmFtpKanri" target="_self" onsubmit="return false">
		<input type="hidden" name="hidFtpPhase" value="<% =apintNextPhase %>" >
		<input type="hidden" name="hidKigyoCd" value="<% =request("hidKigyoCd")%>">
		<table WIDTH="540px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1"
		 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
		 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
		 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<colgroup width="150px" bgcolor="<% = MASTER_TABLE_TITLE %>"></colgroup>
		<colgroup bgcolor="<% = MASTER_TABLE_FIELD %>"></colgroup>
		<tr height="27px">
			<td>
				<font color="white">管理パターン</font>
			</td>
			<td noWrap>
				<table width="100%" style="border-collapse: collapse;">
				<colgroup width="19%"></colgroup>
				<colgroup width="42%"></colgroup>
                <colgroup width="39%"></colgroup>
				<tr>
					<td>
						<label for="rdoKanriPattern1">
					　		<input type="radio" name="rdoKanriPattern" id="rdoKanriPattern1" value="0" <% =apstrKanriPatternChecked(0) %>
							onclick="asChgKanriPattern(0)"><% =agstrKanriPattern(0) %>
						</label>
					</td>
					<td>
						<label for="rdoKanriPattern2">
					　		<input type="radio" name="rdoKanriPattern" id="rdoKanriPattern2" value="1" <% =apstrKanriPatternChecked(1) %>
							 onclick="asChgKanriPattern(1)"><% =agstrKanriPattern(1) %>
						</label>
					</td>
                    <td>
						<label for="rdoKanriPattern3">
					　		<input type="radio" name="rdoKanriPattern" id="rdoKanriPattern3" value="2" <% =apstrKanriPatternChecked(2) %>
							 onclick="asChgKanriPattern(2)"><% =agstrKanriPattern(2) %>
						</label>
					</td>
				</tr>
				</table>
			</td>
		</tr>
		<tr height="70px" id="rowNormal10">
			<td>
				<font color="white">設定対象企業</font>
			</td>
			<td noWrap>
				<select size="4"  name="selSetteiTsyKigyoCd" style="WIDTH: 100%" onchange="asChgKosinDisabled(true);" multiple>
<%	
	Dim xSelected
		If UBound(agintTsyKigyoCd)=0 Then
			xSelected = ""
			If clng(agintTsyKigyoCd(0)) = clng(Request("hidKigyoCd")) then
				If agintTsySelKigyoKbn(0) = 1 Then 
					xSelected = " selected "	
				Else
					'初期表示で自企業選択状態
					if CStr(agintNewFlg) = "1" then
						xSelected = " selected "
					else
						xSelected = " "
					end if
				End If
				
%>
				<option value="<%=right("00000000" + Request("hidKigyoCd"),8)%>"<%=xSelected%>>
					自企業
				</option>
<%			End If
		Else		
			For xIdx = 0 To UBound(agintTsyKigyoCd) 
				xSelected = ""
				If agintTsyKigyoCd(xIdx) = Request("hidKigyoCd") then
					If agintTsySelKigyoKbn(xIdx) = 1 Then 
						xSelected = " selected "	
					Else 
						'初期表示で自企業選択状態
						if CStr(agintNewFlg) = "1" then
							xSelected = " selected "
						else
							xSelected = " "
						end if
					End If
					
	%>
					<option value="<%=right("00000000" + Request("hidKigyoCd"),8)%>"<%=xSelected%>>
						自企業
					</option>
	<%			Else	
					If agintTsySelKigyoKbn(xIdx) = 1 Then 
						xSelected = " selected "	
					Else 
						xSelected = ""
					End If
				
	%>
					<option value="<%=agintTsyKigyoCd(xIdx)%>"<%=xSelected%>><%=agstrTsyKigyo(xIdx)%></option>
	<%			
				End if
			next
		End If
%>
				</select>

				<br>
				<label for="chkPathK">
					<%if agchkPathK=1 then	%>
						<input type="checkbox" name="chkPathK" id="chkPathK" value="agchkPathK" onclick="asChgKosinDisabled(true);" checked>企業(FCｼﾞｰ)単位パス出力
					<%else%>
						<input type="checkbox" name="chkPathK" id="chkPathK" onclick="asChgKosinDisabled(true);">企業(FCｼﾞｰ)単位パス出力
					<%end if%>		
				</label>	
			</td>

		</tr>
		<tr height="70px" id="rowNormal11">
			<td>
				<font color="white">設定対象店舗</font>
			</td>
			<td noWrap>
				<select size="4" name="selSetteiTsyTenpoCd" style="WIDTH: 100%" MULTIPLE onchange="asChgKosinDisabled(true);">
					<!--<%'	Call csMakeList(agstrSetteiTsyTenpoData,0,1,0,false,clng(aglngTotalTenpoData)) %>-->
<%
		For xIdx = 0 To UBound(agintTsyTenpoCd)
				xSelected = ""
			if agintTsySelTenpoKbn(xIdx) = 1 Then
				xSelected = "selected"
			else
				xSelected = ""
			end if
%>	
					<option value="<%=agintTsyTenpoCd(xIdx)%><%=agintTsyTFcCd(xIdx)%>"<%=xSelected%>><%=agstrTsyTenpo(xIdx)%>
					</option>
<%		Next%>
				</select>
				<br>
				<label for="chkPathTK">
					<%if agchkPathTK=1 then	%>
						<input type="checkbox" name="chkPathTK" id="chkPathTK" value="agchkPathTK" onclick="asChgKosinDisabled(true);" checked>企業(FCｼﾞｰ)単位パス出力
					<%else%>
						<input type="checkbox" name="chkPathTK" id="chkPathTK" onclick="asChgKosinDisabled(true);">企業(FCｼﾞｰ)単位パス出力
					<%end if%>
				</label>
				<label for="chkPathTT">
					<%if agchkPathTT=1 then	%>	
						<input type="checkbox" name="chkPathTT" id="chkPathTT" value="agchkPathTT" onclick="asChgKosinDisabled(true);" checked>店舗個別パス出力
					<%else%>
						<input type="checkbox" name="chkPathTT" id="chkPathTT" onclick="asChgKosinDisabled(true);">店舗個別パス出力
					<%end if%>
				</label>
			</td>
		</tr>
		<tr height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="rowNormal13">
			<td colspan="2">
				<strong><font color="red">&nbsp;※設定対象を変更した場合は、FTPパス展開を実行しないと更新を行えません。</font></strong>
			</td>
		</tr>
		<tr height="27px" id="rowNormal12">
			<td colspan="2" align="center"><input type="button" name="btnTenkai" value="FTPパス展開" onclick="ajSetSel();"></td>
		</tr>
		<tr height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<td colspan="2">
				<strong><font color="red">&nbsp;※FTP出力先パスを変更する際には既に使用されているFTP出力先パスと重複しない<br>
						&nbsp;&nbsp;&nbsp;ようにするなどご注意ください。</font></strong>
			</td>
		</tr>
		<tr height="27px" id="rowNormal7">
			<td>
				<font color="white">FTP出力先パス</font>
				<input type="hidden" name="hidSelKigyo" value="<%=agstrSelKigyo%>">
				<input type="hidden" name="hidSelTenpo" value="<%=agstrSelTenpo%>">
				<input type="hidden" name="hidTsyKigyo" value="<% =request("hidTsyKigyo")%>">
				<input type="hidden" name="hidTsyKigyoCd" value="<% =request("hidTsyKigyoCd")%>">
				<input type="hidden" name="hidTsySelKigyoKbn" value="<% =request("hidTsySelKigyoKbn")%>">
				<input type="hidden" name="hidTsyTenpo" value="<% =request("hidTsyTenpo")%>">
				<input type="hidden" name="hidTsyTenpoCd" value="<% =request("hidTsyTenpoCd")%>">
				<input type="hidden" name="hidTsyTFcCd" value="<% =request("hidTsyTFcCd")%>">
				<input type="hidden" name="hidTsySelTenpoKbn" value="<% =request("hidTsySelTenpoKbn")%>">
				<input type="hidden" name="hidselKigyoKbn" value="<% =request("hidselKigyoKbn")%>">
				<input type="hidden" name="hidselTenpoKbn" value="<% =request("hidselTenpoKbn")%>">
				<input type="hidden" name="hidinnerSelKigyo" value="<% =request("hidinnerSelKigyo")%>">
				<input type="hidden" name="hidinnerSelTenpo" value="<% =request("hidinnerSelTenpo")%>">
				<input type="hidden" name="hidDefFtpOutPathK" value="<% =request("txtSelFtpOutPathK")%>">
				<input type="hidden" name="hidDefFtpOutPathT" value="<% =request("txtSelFtpOutPathT")%>">
				<input type="hidden" name="hidHyojiKbn" value="<%=Request("hidHyojiKbn")%>">
			</td>
			<td>
<%			if agintFtpPhase=1 then	%>
				<div id="idFTPPath" ><table border=1 cellpadding=0 cellspacing=0 width=100%>
				</table></div>
<%			else	%>
				<input type="text" name="txtShinkiFtpOutPath" maxlength="50" value="<% =Request("txtShinkiFtpOutPath")%>">
<%			end if	%>
			</td>
		</tr>
		<tr height="27px" id="rowNormal1">
			<td colspan="2">
				<font color="white">管理パターン（通常）</font>
			</td>
		</tr>
		<tr height="27px" id="rowNormal2">
			<td>
				<font color="white">仕入抽出区分</font>
			</td>
			<td noWrap>
				<table width="100%" style="border-collapse: collapse;">
				<colgroup width="50%"></colgroup>
				<colgroup width="50%"></colgroup>
				<tr>
					<td>
						<label for="rdoShiireCstKbn0">
					　		<input type="radio" name="rdoShiireCstKbn" id="rdoShiireCstKbn0" value="0" <% =apstrShiireCstKbnChecked(0) %>
							 onclick="asChgShiireCstKbn(0)"><% =agstrShiireCstKbn(0) %>
						</label>
					</td>
					<td>
						<label for="rdoShiireCstKbn1">
					　		<input type="radio" name="rdoShiireCstKbn" id="rdoShiireCstKbn1" value="1" <% =apstrShiireCstKbnChecked(1) %>
							 onclick="asChgShiireCstKbn(1)"><% =agstrShiireCstKbn(1) %>
						</label>
					</td>
				</tr>
				<tr>
					<td>
						<label for="rdoShiireCstKbn2">
					　		<input type="radio" name="rdoShiireCstKbn" id="rdoShiireCstKbn2" value="2" <% =apstrShiireCstKbnChecked(2) %>
							 onclick="asChgShiireCstKbn(2)"><% =agstrShiireCstKbn(2) %>
						</label>
					</td>
					<td>
						<label for="rdoShiireCstKbn3">
					　		<input type="radio" name="rdoShiireCstKbn" id="rdoShiireCstKbn3" value="3" <% =apstrShiireCstKbnChecked(3) %>
							 onclick="asChgShiireCstKbn(3)"><% =agstrShiireCstKbn(3) %>
						</label>
					</td>
				</tr>
				<tr>
					<td>
						<label for="rdoShiireCstKbn4">
					　		<input type="radio" name="rdoShiireCstKbn" id="rdoShiireCstKbn4" value="4" <% =apstrShiireCstKbnChecked(4) %>
							 onclick="asChgShiireCstKbn(4)"><% =agstrShiireCstKbn(4) %>
						</label>
					</td>
				</tr>
				</table>
			</td>
		</tr>
		<tr height="27px" id="rowNormal3">
			<td>
				<font color="white">仕入データ抽出実行時刻</font>
			</td>
			<td noWrap>
				　<SELECT name="selShiireDataCstHH" style="HEIGHT: 22px;WIDTH: 40px;" onchange="frmFtpKanri.txtShiireDataCstTime.value=SetTime(frmFtpKanri.selShiireDataCstHH.value,frmFtpKanri.selShiireDataCstMM.value);">
					<OPTION value="" SELECTED></OPTION><OPTION value="00">00</OPTION><OPTION value="01">01</OPTION><OPTION value="02">02</OPTION><OPTION value="03">03</OPTION><OPTION value="04">04</OPTION><OPTION value="05">05</OPTION><OPTION value="06">06</OPTION><OPTION value="07">07</OPTION><OPTION value="08">08</OPTION><OPTION value="09">09</OPTION><OPTION value="10">10</OPTION><OPTION value="11">11</OPTION><OPTION value="12">12</OPTION><OPTION value="13">13</OPTION><OPTION value="14">14</OPTION><OPTION value="15">15</OPTION><OPTION value="16">16</OPTION><OPTION value="17">17</OPTION><OPTION value="18">18</OPTION><OPTION value="19">19</OPTION><OPTION value="20">20</OPTION><OPTION value="21">21</OPTION><OPTION value="22">22</OPTION><OPTION value="23">23</OPTION>
				</SELECT>時
				<SELECT name="selShiireDataCstMM" style="HEIGHT: 22px;WIDTH: 40px;" onchange="frmFtpKanri.txtShiireDataCstTime.value=SetTime(frmFtpKanri.selShiireDataCstHH.value,frmFtpKanri.selShiireDataCstMM.value);">
					<OPTION value="" SELECTED></OPTION>
					<OPTION value="00">00</OPTION>
					<OPTION value="30">30</OPTION>
				</SELECT>分
			</td>
			<input type="hidden" name="txtShiireDataCstTime" value="<% =agstrShiireDataCstTime %>">
		</tr>
		<tr height="27px" id="rowNormal14">
			<td>
				<font color="white">食材抽出形式</font>
			</td>
			<td noWrap>
				<table width="100%" style="border-collapse: collapse;">
				<colgroup width="50%"></colgroup>
				<colgroup width="50%"></colgroup>
				<tr>
					<td>
						<label for="rdoShokuzaiKeishiki0">
					　		<input type="radio" name="rdoShokuzaiKeishiki" id="rdoShokuzaiKeishiki0" value="0" <% =apstrShokuzaiKeishikiChecked(0) %>
							 onclick="asChgShokuzaiKeishiki(0)"><% =agstrShokuzaiKeishiki(0) %>
						</label>
					</td>
					<td>
						<label for="rdoShokuzaiKeishiki1">
					　		<input type="radio" name="rdoShokuzaiKeishiki" id="rdoShokuzaiKeishiki1" value="1" <% =apstrShokuzaiKeishikiChecked(1) %>
							 onclick="asChgShokuzaiKeishiki(1)"><% =agstrShokuzaiKeishiki(1) %>
						</label>
					</td>
					<input type="hidden" name="hidShokuzaiKeishiki" value="<%=agintShokuzaiKeishiki%>">
				</tr>
				</table>
			</td>
		</tr>
		<tr height="27px" id="rowNormal4">
			<td>
				<font color="white">食材抽出区分</font>
			</td>
			<td noWrap>
				<table width="100%" style="border-collapse: collapse;">
				<colgroup width="50%"></colgroup>
				<colgroup width="50%"></colgroup>
				<tr>
					<td>
						<label for="rdoShokuzaiCstKbn0">
					　		<input type="radio" name="rdoShokuzaiCstKbn" id="rdoShokuzaiCstKbn0" value="0" <% =apstrShokuzaiCstKbnChecked(0) %>
							 onclick="asChgShokuzaiCstKbn(0)"><% =agstrShokuzaiCstKbn(0) %>
						</label>
					</td>
					<td>
						<label for="rdoShokuzaiCstKbn1">
					　		<input type="radio" name="rdoShokuzaiCstKbn" id="rdoShokuzaiCstKbn1" value="1" <% =apstrShokuzaiCstKbnChecked(1) %>
							 onclick="asChgShokuzaiCstKbn(1)"><% =agstrShokuzaiCstKbn(1) %>
						</label>
					</td>
				</tr>
				<tr>
					<td>
						<label for="rdoShokuzaiCstKbn2">
					　		<input type="radio" name="rdoShokuzaiCstKbn" id="rdoShokuzaiCstKbn2" value="2" <% =apstrShokuzaiCstKbnChecked(2) %>
							 onclick="asChgShokuzaiCstKbn(2)"><% =agstrShokuzaiCstKbn(2) %>
						</label>
					</td>
					<td>
						<label for="rdoShokuzaiCstKbn9">
					　		<input type="radio" name="rdoShokuzaiCstKbn" id="rdoShokuzaiCstKbn9" value="9" <% =apstrShokuzaiCstKbnChecked(9) %>
							 onclick="asChgShokuzaiCstKbn(9)"><% =agstrShokuzaiCstKbn(9) %>
						</label>
					</td>
				</tr>
				</table>
			</td>
		</tr>
		<tr height="27px" id="rowNormal5">
			<td>
				<font color="white">食材データ抽出実行時刻</font>
			</td>
			<td noWrap>
				　<SELECT name="selShokuzaiDataCstHH" style="HEIGHT: 22px;WIDTH: 40px;" onchange="frmFtpKanri.txtShokuzaiDataCstTime.value=SetTime(frmFtpKanri.selShokuzaiDataCstHH.value,frmFtpKanri.selShokuzaiDataCstMM.value);">
					<OPTION value="" SELECTED></OPTION><OPTION value="00">00</OPTION><OPTION value="01">01</OPTION><OPTION value="02">02</OPTION><OPTION value="03">03</OPTION><OPTION value="04">04</OPTION><OPTION value="05">05</OPTION><OPTION value="06">06</OPTION><OPTION value="07">07</OPTION><OPTION value="08">08</OPTION><OPTION value="09">09</OPTION><OPTION value="10">10</OPTION><OPTION value="11">11</OPTION><OPTION value="12">12</OPTION><OPTION value="13">13</OPTION><OPTION value="14">14</OPTION><OPTION value="15">15</OPTION><OPTION value="16">16</OPTION><OPTION value="17">17</OPTION><OPTION value="18">18</OPTION><OPTION value="19">19</OPTION><OPTION value="20">20</OPTION><OPTION value="21">21</OPTION><OPTION value="22">22</OPTION><OPTION value="23">23</OPTION>
				</SELECT>時
				<SELECT name="selShokuzaiDataCstMM" style="HEIGHT: 22px;WIDTH: 40px;" onchange="frmFtpKanri.txtShokuzaiDataCstTime.value=SetTime(frmFtpKanri.selShokuzaiDataCstHH.value,frmFtpKanri.selShokuzaiDataCstMM.value);">
					<OPTION value="" SELECTED></OPTION>
					<OPTION value="00">00</OPTION>
					<OPTION value="30">30</OPTION>
				</SELECT>分
			</td>
			<input type="hidden" name="txtShokuzaiDataCstTime" value="<% =agstrShokuzaiDataCstTime %>">
		</tr>
		<tr height="27px" id="rowNormal6">
			<td>
				<font color="white">仕入先優先区分</font>
			</td>
			<td noWrap>
				<table width="100%" style="border-collapse: collapse;">
				<colgroup width="50%"></colgroup>
				<colgroup width="50%"></colgroup>
				<tr>
					<td>
						<label for="rdoShiiresakiYusenKbn0">
					　		<input type="radio" name="rdoShiiresakiYusenKbn" id="rdoShiiresakiYusenKbn0" value="0" <% =apstrShiiresakiYusenKbnChecked(0) %>><% =agstrShiiresakiYusenKbn(0) %>
					　	</label>
					</td>
					<td>
						<label for="rdoShiiresakiYusenKbn1">
					　		<input type="radio" name="rdoShiiresakiYusenKbn" id="rdoShiiresakiYusenKbn1" value="1" <% =apstrShiiresakiYusenKbnChecked(1) %>><% =agstrShiiresakiYusenKbn(1) %>
					　	</label>
					</td>
				</tr>
				</table>
			</td>
		</tr>
		<tr height="27px" id="rowNormal8">
			<td>
				<font color="white">勤怠抽出区分</font>
			</td>
			<td noWrap>
				<table width="100%" style="border-collapse: collapse;">
				<colgroup width="50%"></colgroup>
				<colgroup width="50%"></colgroup>
				<tr>
					<td>
						<label for="rdoKintaiCstKbn0">
					　		<input type="radio" name="rdoKintaiCstKbn" id="rdoKintaiCstKbn0" value="0" <% =apstrKintaiCstKbnChecked(0) %>
					　		 onclick="asChgKintaiCstKbn(0)"><% =agstrKintaiCstKbn(0) %>
					　	</label>
					</td>
					<td>
						<label for="rdoKintaiCstKbn1">
					　		<input type="radio" name="rdoKintaiCstKbn" id="rdoKintaiCstKbn1" value="1" <% =apstrKintaiCstKbnChecked(1) %>
					　		 onclick="asChgKintaiCstKbn(1)"><% =agstrKintaiCstKbn(1) %>
					　	</label>
					</td>
				</tr>
				<tr>	
					<td>
						<label for="rdoKintaiCstKbn2">
					　		<input type="radio" name="rdoKintaiCstKbn" id="rdoKintaiCstKbn2" value="2" <% =apstrKintaiCstKbnChecked(2) %>
					　		 onclick="asChgKintaiCstKbn(2)"><% =agstrKintaiCstKbn(2) %>
					　	</label>
					</td>
					<td>
						<label for="rdoKintaiCstKbn3">
					　		<input type="radio" name="rdoKintaiCstKbn" id="rdoKintaiCstKbn3" value="3" <% =apstrKintaiCstKbnChecked(3) %>
					　		 onclick="asChgKintaiCstKbn(3)"><% =agstrKintaiCstKbn(3) %>
					　	</label>
					</td>
				</tr>
				</table>
			</td>
		</tr>
		<tr height="27px" id="rowNormal9">
			<td>
				<font color="white">勤怠データ抽出実行時刻</font>
			</td>
			<td noWrap>
				　<SELECT name="selKintaiDataCstHH" style="HEIGHT: 22px;WIDTH: 40px;" onchange="frmFtpKanri.txtKintaiDataCstTime.value=SetTime(frmFtpKanri.selKintaiDataCstHH.value,frmFtpKanri.selKintaiDataCstMM.value);">
					<OPTION value="" SELECTED></OPTION><OPTION value="00">00</OPTION><OPTION value="01">01</OPTION><OPTION value="02">02</OPTION><OPTION value="03">03</OPTION><OPTION value="04">04</OPTION><OPTION value="05">05</OPTION><OPTION value="06">06</OPTION><OPTION value="07">07</OPTION><OPTION value="08">08</OPTION><OPTION value="09">09</OPTION><OPTION value="10">10</OPTION><OPTION value="11">11</OPTION><OPTION value="12">12</OPTION><OPTION value="13">13</OPTION><OPTION value="14">14</OPTION><OPTION value="15">15</OPTION><OPTION value="16">16</OPTION><OPTION value="17">17</OPTION><OPTION value="18">18</OPTION><OPTION value="19">19</OPTION><OPTION value="20">20</OPTION><OPTION value="21">21</OPTION><OPTION value="22">22</OPTION><OPTION value="23">23</OPTION>
				</SELECT>時
				<SELECT name="selKintaiDataCstMM" style="HEIGHT: 22px;WIDTH: 40px;" onchange="frmFtpKanri.txtKintaiDataCstTime.value=SetTime(frmFtpKanri.selKintaiDataCstHH.value,frmFtpKanri.selKintaiDataCstMM.value);">
					<OPTION value="" SELECTED></OPTION>
					<OPTION value="00">00</OPTION>
					<OPTION value="30">30</OPTION>
				</SELECT>分
			</td>
			<input type="hidden" name="txtKintaiDataCstTime" value="<% =agstrKintaiDataCstTime %>">
		</tr>
		<tr height="27px" id="rowToho1">
			<td colspan="2">
				<font color="white">管理パターン：専用（トーホー日配品）</font>
			</td>
		</tr>
        <tr height="27px" id="rowTohoNew1">
			<td colspan="2">
				<font color="white">管理パターン：専用（トーホー発注）</font>
			</td>
		</tr>
		<tr height="27px" id="rowToho2">
			<td>
				<font color="white">FTPパス</font>
			</td>
			<td noWrap>
	<%			if agintFtpPhase=1 then	%>
					<input type="text" name="txtFtpPath" value="<% =agstrFtpPath %>" style="WIDTH: 350px">
	<%			else	%>
					<input type="text" name="txtShinkiFtpPath" maxlength="50" value="<% =Request("txtShinkiFtpPath")%>">					
	<%			end if	%>
			</td>
		</tr>
		<tr height="27px" id="rowToho3">
			<td>
				<font color="white">メールアドレス</font>
			</td>
			<td noWrap>
				<input type="text" name="txtMailAddr" value="<% =agstrMailAddr %>" style="WIDTH: 350px">
			</td>
		</tr>
		</table>
		</form>
		<p>
		<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
		<tr align="center">
			<td>
				<input type="button" name="btnUpdate" id="btnUpdate" style="HEIGHT: 25px; WIDTH: 110px" 
				 value="更新" onclick="afUpdateFtp();">
			</td>
			<td>
				<input type="button" name="reset1" id="reset1" style="HEIGHT: 25px; WIDTH: 110px"
				 value="入力リセット" onclick="frmFtpKanri.reset();asChgKosinDisabled(false);asChgKanriPattern(<% =agintKanriPattern %>);
				<%	if agintFtpPhase=1 then	%>idFTPPath.innerHTML=xJDefHTML;<%end if%>asChgShokuzaiKeishiki(frmFtpKanri.hidShokuzaiKeishiki.value);">
			</td>
			<td>
				<input type="button" name="close1" id="close1" style="HEIGHT: 25px; WIDTH: 110px"
				 value="閉じる" onclick="top.window.close();">
			</td>
		</tr>
		</table>
	</center>
</body>
<script Language="JavaScript">
<!--

	frmFtpKanri.hidinnerSelKigyo.value=xjTempK.substr(1);
	frmFtpKanri.hidinnerSelTenpo.value=xjTempT.substr(1);
//-->
</script>

</html>
	<%
end sub


Sub asKakuninHTML(apintFtpPhase)
'************************************************************************
'*  関数名      : Sub asKakuninHTML()
'*  版数        : 001
'*  機能概要    : 設定確認画面のHTML文作成
'*  引数        : apintFtpPhase フェイズ設定値 5:新規、6:更新
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/06/23 Ver 6.6.26 新規作成 by T.Yoshimura
'*				: 2007/07/31 Rev 7.7.31 仕入データ抽出機能改善 by 田村
'*              : Rev 12.7.12 FTP食材マスタのCSVフォーマット対応 by tamura
'************************************************************************
Dim apstrKakuninnMsg
Dim apintNextPhase
	if apintFtpPhase = 5 then
		apstrKakuninnMsg = "以下の内容で設定しました。設定は企業登録時に反映されます。"
		apintNextPhase = 0
	else
		apstrKakuninnMsg = "以下の内容で設定しました。設定は企業更新時に反映されます。"
		apintNextPhase = 1
	end if

%>

<script Language="JavaScript">
<!--
//戻るボタンの処理
function afBack()
{
	frmFtpKanri.submit();
	return true;
}

//FTP出力先パス送信
function afSendFtpData()
{
	<% if apintFtpPhase = 6 then	%>		//更新時
		if (frmFtpKanri.hidDefFtpOutPathK.value==""){
				window.opener.frmKakunin.hidFtpOutPath.value = frmFtpKanri.hidDefFtpOutPathT.value;
		}else{
			if (frmFtpKanri.hidDefFtpOutPathT.value==""){
				window.opener.frmKakunin.hidFtpOutPath.value = frmFtpKanri.hidDefFtpOutPathK.value;
			}else{
				window.opener.frmKakunin.hidFtpOutPath.value = frmFtpKanri.hidDefFtpOutPathK.value + ", " + frmFtpKanri.hidDefFtpOutPathT.value;
			}
		}
	<% else %>							//新規登録時
		<%if (agintKanriPattern = 1 or agintKanriPattern = 2) then	%>
			window.opener.frmKakunin.hidFtpPath.value = frmFtpKanri.txtShinkiFtpPath.value;
		<%else	%>
			window.opener.frmKakunin.hidFtpOutPath.value = frmFtpKanri.txtShinkiFtpOutPath.value;
		<%end if %>
	<% end if %>
	
	//確認項目全企業表示区分
	window.opener.frmKakunin.hidHyojiKbn.value = frmFtpKanri.hidHyojiKbn.value;
}
	

//-->

</script>

<body onload="afSendFtpData();" onunload="window.opener.asChgButtonsDisabled(false);">
	<center>
		<form action="pop.asp" method="post" name="frmFtpKanri" target="_self" onsubmit="return false">
		<input type="hidden" name="hidFtpPhase" value="<% =apintNextPhase %>">
		<input type="hidden" name="rdoKanriPattern" value="<% =agintKanriPattern %>">
		<input type="hidden" name="rdoShiireCstKbn" value="<% =agintShiireCstKbn %>">
		<input type="hidden" name="rdoShokuzaiKeishiki" value="<% =agintShokuzaiKeishiki %>">
		<input type="hidden" name="rdoShokuzaiCstKbn" value="<% =agintShokuzaiCstKbn %>">
		<input type="hidden" name="rdoShiiresakiYusenKbn" value="<% =agintShiiresakiYusenKbn %>">
		<input type="hidden" name="rdoKintaiCstKbn" value="<% =agintKintaiCstKbn %>">
		<input type="hidden" name="txtShiireDataCstTime" value="<% =agstrShiireDataCstTime %>">
		<input type="hidden" name="txtShokuzaiDataCstTime" value="<% =agstrShokuzaiDataCstTime %>">
		<input type="hidden" name="txtKintaiDataCstTime" value="<% =agstrKintaiDataCstTime %>">
		<input type="hidden" name="txtFtpPath" value="<% =agstrFtpPath %>">
		<input type="hidden" name="txtMailAddr" value="<% =agstrMailAddr %>">
		<input type="hidden" name="hidKigyoCd" value="<% =request("hidKigyoCd")%>">
		<input type="hidden" name="hidSelKigyo" value="<% =request("hidSelKigyo") %>">
		<input type="hidden" name="hidSelTenpo" value="<% =request("hidSelTenpo") %>">
		<input type="hidden" name="hidTsyKigyo" value="<% =request("hidTsyKigyo")%>">
		<input type="hidden" name="hidTsyKigyoCd" value="<% =request("hidTsyKigyoCd")%>">
		<input type="hidden" name="hidTsySelKigyoKbn" value="<% =request("hidTsySelKigyoKbn")%>">
		<input type="hidden" name="hidTsyTenpo" value="<% =request("hidTsyTenpo")%>">
		<input type="hidden" name="hidTsyTenpoCd" value="<% =request("hidTsyTenpoCd")%>">
		<input type="hidden" name="hidTsyTFcCd" value="<% =request("hidTsyTFcCd")%>">
		<input type="hidden" name="hidTsySelTenpoKbn" value="<% =request("hidTsySelTenpoKbn")%>">
		<input type="hidden" name="hidselKigyoKbn" value="<% =request("hidselKigyoKbn")%>">
		<input type="hidden" name="hidselTenpoKbn" value="<% =request("hidselTenpoKbn")%>">
		<input type="hidden" name="hidinnerSelKigyo" value="<% =request("hidinnerSelKigyo")%>">
		<input type="hidden" name="hidinnerSelTenpo" value="<% =request("hidinnerSelTenpo")%>">
		<input type="hidden" name="hidDefFtpOutPathK" value="<% =request("txtSelFtpOutPathK")%>">
		<input type="hidden" name="hidDefFtpOutPathT" value="<% =replace(request("txtSelFtpOutPathT"),"\","\\")%>">
		<input type="hidden" name="hidchkPathK" value="<% =Request("chkPathK")%>">
		<input type="hidden" name="hidchkPathTK" value="<% =Request("chkPathTK")%>">
		<input type="hidden" name="hidchkPathTT" value="<% =Request("chkPathTT")%>">
		<input type="hidden" name="hidHyojiKbn" value="<%=Request("hidHyojiKbn")%>">
		
		<strong><font color="red"><%=apstrKakuninnMsg%></font></strong>
		<p>
		<table WIDTH="540px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1"
		 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
		 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
		 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<colgroup width="150px" bgcolor="<% = MASTER_TABLE_TITLE %>"></colgroup>
		<colgroup bgcolor="<% = MASTER_TABLE_FIELD %>" ></colgroup>
		<tr height="27px">
			<td>
				<font color="white">管理パターン</font>
			</td>
			<td>&nbsp;<% =agstrKanriPattern(agintKanriPattern) %></td>
		</tr>
<%
	if agintKanriPattern = 0 then	'管理パターン：通常
		if apintFtpPhase = 6 then		'更新時
	%>	
			<tr height="27px">
				<td>
					<font color="white">設定対象企業</font>
				</td>
				<td wrap>
				<% if (request("hidHyojiKbn")=1) then	%>
					<%if (request("hidTsyTenpoCd")<>"") then	%>
						&nbsp;全企業
					<%else%>
						&nbsp;自企業
					<%end if%>
				<% else	%>
					&nbsp;<% =replace(afRequestToStr("hidSelKigyo","選択なし"),",","、 ") %>
				<% end if	%>
				</td>
			</tr>
			<tr height="27px">
				<td>
					<font color="white">設定対象店舗</font>
				</td>
				<td wrap>
				<% if (request("hidHyojiKbn")=1) then	%>
					<%if (request("hidTsyTenpoCd")<>"") then	%>
						&nbsp;全店舗
					<%else%>
						&nbsp;選択なし
					<%end if%>
				<% else	%>
					&nbsp;<% =replace(afRequestToStr("hidSelTenpo","選択なし"),",","、 ") %>
				<% end if%>
				</td>
			</tr>

		<tr height="27px">
			<td>
				<font color="white">FTP出力先パス</font>
			</td>
			<td wrap>
				<%	if request("txtSelFtpOutPathK")=""	then	%>
					&nbsp;<% =replace(request("txtSelFtpOutPathT"),", ","、 ")%>
				<%	else	%>
					<%	if request("txtSelFtpOutPathT")=""	then	%>
							&nbsp;<% =replace(request("txtSelFtpOutPathK"),", ","、 ")%>
					<%	else	%>
							&nbsp;<% =replace(request("txtSelFtpOutPathK"),", ","、 ") + "、 " + replace(request("txtSelFtpOutPathT"),", ","、 ")%>
					<%	end if%>
				<%	end if%>	
			</td>
		</tr>
	<% else %>
		<tr height="27px" >
			<td>
				<font color="white">FTP出力先パス</font>
			</td>
			<td width="200px">
				&nbsp;<% =request("txtShinkiFtpOutPath")%>
				<input type="hidden" name="txtShinkiFtpOutPath" value="<% =Request("txtShinkiFtpOutPath")%>">
			</td>
		</tr>
	<% end if %>		
	<tr height="27px">
			<td>
				<font color="white">仕入抽出区分</font>
			</td>
			<td>&nbsp;<% =agstrShiireCstKbn(agintShiireCstKbn) %></td>
		</tr>
		<tr height="27px">
			<td>
				<font color="white">仕入データ抽出実行時刻</font>
			</td>
			<td>&nbsp;<% =agstrShiireDataCstTime %></td>
		</tr>
		<tr height="27px">
			<td>
				<font color="white">食材抽出形式</font>
			</td>
			<td>&nbsp;<% =agstrShokuzaiKeishiki(agintShokuzaiKeishiki) %></td>
		</tr>
		<tr height="27px">
			<td>
				<font color="white">食材抽出区分</font>
			</td>
			<td>&nbsp;<% =agstrShokuzaiCstKbn(agintShokuzaiCstKbn) %></td>
		</tr>
		<tr height="27px">
			<td>
				<font color="white">食材データ抽出実行時刻</font>
			</td>
			<td>&nbsp;<% =agstrShokuzaiDataCstTime %></td>
		</tr>
		<tr height="27px">
			<td>
				<font color="white">仕入先優先区分</font>
			</td>
			<td>&nbsp;<% =agstrShiiresakiYusenKbn(agintShiiresakiYusenKbn) %></td>
		</tr>
		<tr height="27px">
			<td>
				<font color="white">勤怠抽出区分</font>
			</td>
			<td>&nbsp;<% =agstrKintaiCstKbn(agintKintaiCstKbn) %></td>
		</tr>
		<tr height="27px">
			<td>
				<font color="white">勤怠データ抽出実行時刻</font>
			</td>
			<td>&nbsp;<% =agstrKintaiDataCstTime %></td>
		</tr>
		
<%
	elseif agintKanriPattern = 1 or agintKanriPattern = 2 then	'管理パターン：専用（トーホー日配品）、専用（トーホー発注）
%>		<tr height="27px">
			<td>
				<font color="white">FTPパス</font>
			</td>
			<td>
<%		if apintFtpPhase = 6 then	'更新時 %>
			&nbsp;<% =agstrFtpPath %>
<%		else	%>			
			<% =Request("txtShinkiFtpPath")%>
			<input type="hidden" name="txtShinkiFtpPath" value="<% =Request("txtShinkiFtpPath")%>">
<%		end if	%>
			</td>
		</tr>
		<tr height="27px">
			<td>
				<font color="white">メールアドレス</font>
			</td>
			<td>&nbsp;<% =agstrMailAddr %></td>
		</tr>
<%
	end if
%>		</table>
		</form>
		<p>
		<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
		<tr align="center">
			<td>
				<input type="button" name="btnBack" id="btnBack" style="HEIGHT: 25px; WIDTH: 110px" 
				 value="戻る" onclick="afBack();">
			</td>
			<td>
				<input type="button" name="close1" id="close1" style="HEIGHT: 25px; WIDTH: 110px"
				 value="閉じる" onclick="top.window.close();">
			</td>
		</tr>
		</table>
	</center>
</body>
</html>
	<%
end sub

Function afRequestToInt(apstrRequest, apintDefault)
'************************************************************************
'*  関数名      : Function afRequestToInt()
'*  版数        : 001
'*  機能概要    : リクエストの値を取得し、数値で返却する
'*  引数        : apstrRequest リクエスト文字列
'*              : apintDefault 未指定時返却用の規定値
'*  戻り値      : リクエストの値
'*  備考        :
'*  更新履歴    : 2006/06/23 Ver 6.6.26 新規作成 by T.Yoshimura
'************************************************************************
Dim xTemp
On Error Resume Next
	afRequestToInt = apintDefault
	xTemp = Request(apstrRequest)
	if IsNull(xTemp) or xTemp = "" then
		afRequestToInt = apintDefault
		Exit Function
	else
		afRequestToInt = CInt(xTemp)
	end if
End Function


Function afRequestToStr(apstrRequest, apstrDefault)
'************************************************************************
'*  関数名      : Function afRequestToStr()
'*  版数        : 001
'*  機能概要    : リクエストの値を取得し、文字列で返却する
'*  引数        : apstrRequest リクエスト文字列
'*              : apstrDefault 未指定時返却用の規定値
'*  戻り値      : リクエストの値
'*  備考        :
'*  更新履歴    : 2006/06/23 Ver 6.6.26 新規作成 by T.Yoshimura
'************************************************************************
Dim xTemp
On Error Resume Next
	afRequestToStr = apstrDefault
	xTemp = Request(apstrRequest)
	if IsNull(xTemp) or xTemp = "" then
		afRequestToStr = apstrDefault
		Exit Function
	else
		afRequestToStr = CStr(xTemp)
	end if
End Function
%>