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
'*  ファイル名	: meisai.asp
'*  機能概要	: 明細画面を表示
'*  備考		: FDB商品情報履歴画面
'*  更新履歴	: 2009/11/04 Rev 9.11.4 新規作成  by 池松
'*				: 2010/07/06 Rev 10.7.6 非公開項目取得SQL文に利用者区分を追加
'*				:						  PB/NB分類ｺｰﾄﾞを追加 by 神田
'*				: 2010/08/04 Rev 10.8.4 PB/NB分類ｺｰﾄﾞを食材ﾏｽﾀから参照　by 神田
'*				: 2010/10/27 Ver 004 画像データ表示時のバグ修正 by 鈴木
'*              : Rev 12.11.8 前へボタンを押してもデータが変わらない不具合を修正
'*              :             画像情報の画像区分のリストが重複して表示される場合がある不具合を修正
'*              :             画像情報選択時にJavaScriptエラーが発生する事がある不具合を修正 by 田坂
'*              :             画像区分('G09','G10','G99')の場合、更新日時が正しく無い不具合を修正 by 田坂
'*			    : 2014/05/20  Rev 14.4.30  食の安心１次対応 (DB項目追加他) by 鶴田
'*				:             既存バグ修正 by 鶴田
'*				:             企業ユーザでログインした場合、画像区分('G09','G10','G99')を選択するとデータベース異常が発生する不具合の修正
'*				:             画像区分('G09','G10','G99')でダウンロード処理をすると停止(デバッガが起動)する不具合の修正
'*              : Rev 16.5.27 16_019 FDB画像履歴データ削除対応 by 八太
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>
<script type="text/javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//画面ロード時にサブウィンドウが開いていたら閉じる
function asUnload()
{
    if(window.subWin)subWin.close();
}

var subWin;
//注釈ﾎﾟｯﾌﾟｱｯﾌﾟ
function asjSubWinOpenC(xRenban, xSelID)
{
	var url
	var option
	url = 'pop.asp?hidRenban=' + xRenban + ' &selID=' + xSelID 
	option = 'width=1000,height=700,top=0,left=0,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

    if(window.subWin)subWin.close();
	subWin = window.open(url,'_blank',option);
}

//chg sta Rev 10.11.9	jFlg:0 現在のﾃﾞｰﾀ / jFlg:1 履歴のﾃﾞｰﾀ
//画像データﾎﾟｯﾌﾟｱｯﾌﾟ
function asGazoPopup(jFlg)
{
	var url
	var option
	url = 'gazo_output.asp?GyosyaCd=' + frmMeisai.hidGyosyaCd.value + '&MakerCd=' + frmMeisai.hidMakerCd.value
	url = url + '&MakerPrvCd=' + frmMeisai.hidMakerPrvCd.value;
	url = url + '&ComItemCd=' + frmMeisai.hidComItemCd.value + '&GazoKbn=' + frmMeisai.selGazouKbn.value;
	//企業ﾌﾗｸﾞ
	url = url + '&KigyoFlag=' + frmMeisai.hidKigyoFlag.value;
	//履歴ﾌﾗｸﾞ
	if (jFlg==1){
	url = url + '&ChangeDate=' + frmMeisai.hidChangeDate.value;
	}
	option = 'width=700,height=700,top=240,left=320,'
	option = option + 'toolbar=no,menubar=no,scrollbars=yes,'
	option = option + 'status=no,location=no,resizable=yes'

    if(window.subWin)subWin.close();
	subWin = window.open(url,'_blank',option);
}
//chg end Rev 10.11.9

//画像DLボタン押下
function asFileDL()
{
	//frmMeisai.hidPhase.value = 2
	frmMeisai.hidBtnClick.value = "download"
	parent.fraMeisai.document.frmMeisai.submit();	
}

//コンボボックス変更時動作
function asjComboChange(){
	frmMeisai.hidBtnClick.value = ""
//del sta Rev 10.11.11
//	frmMeisai.hidRecordbtnClick.value = "3";
//del end Rev 10.11.11	
	// disabled前に値をhidden項目に保存
	frmMeisai.hidSelMstCategory.value = frmMeisai.selMastaSelect.value;
	
	// ボタン連打禁止対応
	frmMeisai.btnFuture.disabled = true;
	frmMeisai.btnPrevious.disabled = true;
	parent.fraKensaku.document.frmKensaku.btnReDisplay.disabled = true;
	frmMeisai.selMastaSelect.disabled = true;
	
	parent.fraMeisai.document.frmMeisai.submit();
}

//コンボボックス変更時動作
function asjComboChangeKbn(jKind){
	frmMeisai.hidBtnClick.value = ""

	// ITF
	if (jKind == "ITF") {
		parent.fraMeisai.document.frmMeisai.hidLink_No.value = parent.fraMeisai.document.frmMeisai.selITF.value;
	} else if (jKind == "Uchiwake") {
		parent.fraMeisai.document.frmMeisai.hidLink_No.value = parent.fraMeisai.document.frmMeisai.selUchiwake.value;
	} else if (jKind == "Gazou") {
		parent.fraMeisai.document.frmMeisai.hidLink_No.value = parent.fraMeisai.document.frmMeisai.selGazouKbn.value;
	}
//del sta Rev 10.11.11
//	frmMeisai.hidRecordbtnClick.value = "3";
//del end Rev 10.11.11	
	// ボタン連打禁止対応
	frmMeisai.btnFuture.disabled = true;
	frmMeisai.btnPrevious.disabled = true;
	parent.fraKensaku.document.frmKensaku.btnReDisplay.disabled = true;
	frmMeisai.selMastaSelect.disabled = true;

	parent.fraMeisai.document.frmMeisai.submit();
}

//前へ/次へボタン押下時
function asjSetData(jFlg){
	//ボタン押下フラグ設定
	frmMeisai.hidRecordbtnClick.value = jFlg;
	frmMeisai.hidBtnClick.value = "";
	
	// ボタンdisabled設定
	frmMeisai.btnFuture.disabled = true;
	frmMeisai.btnPrevious.disabled = true;
	parent.fraKensaku.document.frmKensaku.btnReDisplay.disabled = true;
	frmMeisai.selMastaSelect.disabled = true;
	
	parent.fraMeisai.document.frmMeisai.submit();
}

// フォーム読み込み時、ボタンのステータスを戻す(連打禁止用)
function asSetBtnStatus()
{
	// 再表示ボタン
	if(parent.fraKensaku.document.frmKensaku.btnReDisplay.disabled == true){
		parent.fraKensaku.document.frmKensaku.btnReDisplay.disabled = false;
	}
	// 次へボタン
	if(frmMeisai.btnFuture.disabled == true){
		frmMeisai.btnFuture.disabled == false;
	}
	// 前へボタン
	if(frmMeisai.btnPrevious.disabled == true){
		frmMeisai.btnPrevious.disabled == false;
	}
	// コンボボックス
	if(frmMeisai.selMastaSelect.disabled == true){
		frmMeisai.selMastaSelect.disabled = false;
	}
}

//-->
</script>

<%
	'■ 定数宣言
	CONST WIDTH_DISPLAY   = 980
	CONST WIDTH_COLUMN1   = 350
	CONST WIDTH_COLUMN2   = 280
	CONST WIDTH_COLUMN3   = 280
	CONST P_CON_CTGRY_ID_SHN  = "0"
	CONST P_CON_CTGRY_ID_ITF  = "1"
	CONST P_CON_CTGRY_ID_UCWK = "2"
	CONST P_CON_CTGRY_ID_PIC  = "3"
	
	'■ 変数宣言
	Dim agstrCtgryData()	'ｶﾃｺﾞﾘ別ﾃﾞｰﾀ
	Dim agstrMasterData()	'ﾏｽﾀTbl登録ﾃﾞｰﾀ
	Dim agstrRecordData()	'履歴Tbl登録ﾃﾞｰﾀ
	Dim agstrGazouData()    '画像関連ﾃﾞｰﾀ
	Dim agstrRecGazouData()	'画像関連ﾃﾞｰﾀ(履歴)

	Dim agintMasterDataCnt  '取得項目数(現在ﾃﾞｰﾀ)
	Dim agintRecordDataCnt  '取得項目数(履歴ﾃﾞｰﾀ)
	Dim agintNowExistFlg    '現在ﾃﾞｰﾀ存在チェックフラグ
	Dim agintRecExistFlg    '履歴ﾃﾞｰﾀ存在チェックフラグ
	Dim agintCtgry0Cnt	
	Dim agstrMasterCtgryID  'ﾏｽﾀ識別区分
	Dim agstrRefTableName() '参照テーブル名
	Dim agstrRecDate        '履歴表示対象日付
	Dim agstrNextRecDate    '"次へ"ﾎﾞﾀﾝ表示日付
	Dim agstrPrivRecDate    '"前へ"ﾎﾞﾀﾝ表示日付
	
	Dim apblnKigyoFlag		'企業情報フラグ(Trueの場合"_企業"系の商品情報を表示)
	
	
	Dim agstrPrivUpdDate	'前の履歴日
	Dim agstrPrivUpdSec		'前の履歴日(秒)
	Dim agstrNextUpdDate	'次の履歴日
	Dim agstrNextUpdSec		'次の履歴日(秒)
	Dim agstrNowUpdDate		'現在履歴日
	Dim agstrNowUpdSec		'現在履歴日(秒)
	
	
	'変数設定
	If Trim(CStr(Request("hidSelMstCategory"))) = "" Then
		agstrMasterCtgryID = P_CON_CTGRY_ID_SHN
	Else
		agstrMasterCtgryID = Trim(CStr(Request("hidSelMstCategory")))
	End If
	apblnKigyoFlag = Trim(CStr(Request("hidOwnRegistFlg"))) = "1"
	
	
	'選択されたカテゴリより共通項目(カテゴリCD=0)の項目数を設定
	Select Case agstrMasterCtgryID
		Case P_CON_CTGRY_ID_SHN
			agintCtgry0Cnt = 5
		Case P_CON_CTGRY_ID_ITF
			agintCtgry0Cnt = 7
		Case "2"
			agintCtgry0Cnt = 6
		Case "3"
			agintCtgry0Cnt = 4
	End Select
	
	'メイン処理
	Call Main()
%>

<%	
Sub Main()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'DB接続
	If Not cfConnectDatabase Then
		Call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(meisai.asp)" & err.Description, "Error","fmf110")
		Call asDisplayMsg(99)
	End If
	
	'ファイルダウンロードの場合
	If Trim(CStr(Request("hidBtnClick"))) = "download" Then
		Call afFileDL
		Exit Sub
	End If
	
	'変更前に選択されていた履歴の日付を取得
	agstrNowUpdDate = Trim(CStr(Request("hidNowUpdDate")))
	agstrNowUpdSec  = Trim(CStr(Request("hidNowUpdSec")))
	
	'マスタより登録データを取得(現在データ)
	agintNowExistFlg = 0 
	If Not afGetMstData("NOW") Then
		Exit Sub
	End If
	
	'マスタより登録データを取得(履歴データ)
	'履歴がない場合、続くﾏｽﾀﾃﾞｰﾀからの取得を行わない
	If afCheckExistRecData(agstrMasterCtgryID) Then
		If Not afGetMstData("RECORD") Then
			Exit Sub
		End If
	Else
		agintRecExistFlg = 0
	End If

	'項目表示
	Call asEditHTML
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub

Function afGetMstData(xstrKind)
'************************************************************************
'*  関数名　　: afGetMstData() 
'*  機能概要　: ﾏｽﾀﾃｰﾌﾞﾙより登録ﾃﾞｰﾀを取得
'*  引数　　　: xstrKind : NOW:現在ﾃﾞｰﾀ, RECORD:履歴ﾃﾞｰﾀ
'*  戻り値　　: True：正常、False：異常
'*  備考　　　:
'*  更新履歴  : 2009/11/05 Rev 9.11.5 新規作成  by 池松
'*            : Rev 12.11.8 画像情報の画像区分のリストが重複して表示される場合がある不具合を修正 by 田坂
'*            : Rev 12.11.9 画像区分('G09','G10','G99')の場合、更新日時が正しく無い不具合を修正 by 田坂
'************************************************************************
	Dim xSql		'SQL
	Dim xResult		'検索結果
	Dim xCnt        'ｶｳﾝﾀ(取得項目数用)
	Dim xIdx		'ｶｳﾝﾀ(参照ﾃｰﾌﾞﾙ結合用)
	Dim xTemp
	Dim xstrDefTbName  '参照商品基本テーブル名称
	Dim xstrGyosyaName '業者CD or 企業CD

	afGetMstData = False		'戻値初期化
	
	'項目取得(最初のみ)
	If xstrKind = "NOW" Then
		If Not(afGetKomokuName()) Then 
			Call asDisplayMsg(0)
			Exit Function
		End If
		
		'結合対象Tbl名取得
		If Not(afGetReferTableName()) Then
		    Call asDisplayMsg(0)
		    Exit Function
		End If
		
		If apblnKigyoFlag Then
			For xIdx = 0 To Ubound(agstrCtgryData, 2)
				agstrCtgryData(3,xIdx) = agstrCtgryData(3,xIdx) & "_企業"
			Next
		End If
	End If
	
	
	'自社登録商品か否か/現在か履歴かでの可変項目設定
	If apblnKigyoFlag Then
		xstrDefTbName  = "M_FDB商品情報_商品基本他_企業"
		xstrGyosyaName = "企業CD"
	Else
		xstrDefTbName  = "M_FDB商品情報_商品基本他"
		xstrGyosyaName = "業者CD"
	End If

	'履歴テーブル検索時の場合,テーブル名をReplace
	If xstrKind = "RECORD" Then
		xstrDefTbName = Replace(xstrDefTbName, "M_", "M_履歴_")
		'取得項目
		For xIdx = 0 To UBound(agstrCtgryData, 2)
			agstrCtgryData(3,xIdx) = Replace(agstrCtgryData(3,xIdx), "M_", "M_履歴_")
		Next 
		'結合Tbl名
		For xIdx = 0 To UBound(agstrRefTableName,2) 
			agstrRefTableName(0, xIdx) = Replace(agstrRefTableName(0, xIdx), "M_", "M_履歴_")
		Next
	End If
	
	'商品情報(結合Tbl有)・画像情報(添付ファイル備考取得)、その他で処理を分ける
	'SQL句作成
	If agstrMasterCtgryID = P_CON_CTGRY_ID_SHN Then
		'商品基本情報
		For xCnt = 0 To UBound(agstrCtgryData,2)
			If xCnt = 0 Then
				xSql = "SELECT " & agstrCtgryData(3,xCnt) & ".[" & agstrCtgryData(1,xCnt) & "]"
			Else
				xSql = xSql & ", " & agstrCtgryData(3,xCnt) & ".[" & agstrCtgryData(1,xCnt) & "]"
			End If
		Next
		'更新日時
		xSql = xSql & ", " & xstrDefTbName & ".[更新日付]"
		If xstrKind = "RECORD" Then
			xSql = xSql & ", " & xstrDefTbName & ".[変更日付]"
		End If
		'FROM句
		xSql = xSql & "  FROM " & xstrDefTbName & " with(nolock)"
		For xIdx = 0 To UBound(agstrRefTableName, 2)
			If agstrRefTableName(0,xIdx) <> xstrDefTbName Then
				xSql = xSql & "  LEFT JOIN "
				xSql = xSql & agstrRefTableName(0,xIdx)
				xSql = xSql & "    ON " & agstrRefTableName(0,xIdx) & "." & xstrGyosyaName & " = " & xstrDefTbName & "." & xstrGyosyaName
				xSql = xSql & "   AND " & agstrRefTableName(0,xIdx) & ".メーカーコード = " & xstrDefTbName & ".メーカーコード"
				xSql = xSql & "   AND " & agstrRefTableName(0,xIdx) & ".メーカープライベートコード = " & xstrDefTbName & ".メーカープライベートコード"
				xSql = xSql & "   AND " & agstrRefTableName(0,xIdx) & ".共通商品コード = " & xstrDefTbName & ".共通商品コード"
				'履歴Tbl検索時、条件追加
				If xstrKind = "RECORD" Then
					xSql = xSql & "   AND " & agstrRefTableName(0,xIdx) & ".変更日付" & " = " & xstrDefTbName & ".変更日付"
				End If
'add sta Rev 10.11.11
				xSql = xSql & "   AND " & agstrRefTableName(0,xIdx) & "." & xstrGyosyaName & " = " & Request("hidGyosyaCd")
				xSql = xSql & "   AND " & agstrRefTableName(0,xIdx) & ".メーカーコード = '" & Request("hidMakerCd") & "'"
				xSql = xSql & "   AND " & agstrRefTableName(0,xIdx) & ".メーカープライベートコード = '" & Request("hidMakerPrvCd") & "'"
				xSql = xSql & "   AND " & agstrRefTableName(0,xIdx) & ".共通商品コード = '" & Request("hidComItemCd") & "'"
				If xstrKind = "RECORD" Then
					xSql = xSql & " AND " & agstrRefTableName(0,xIdx) & ".変更日付" & " = '" & agstrRecDate & "'"
				End If
'add end Rev 10.11.11
			End If
		Next
		xSql = xSql & " WHERE " & xstrDefTbName & "." & xstrGyosyaName & " = " & Request("hidGyosyaCd")
		xSql = xSql & "   AND " & xstrDefTbName & ".メーカーコード = '" & Request("hidMakerCd") & "'"
		xSql = xSql & "   AND " & xstrDefTbName & ".メーカープライベートコード = '" & Request("hidMakerPrvCd") & "'"
		xSql = xSql & "   AND " & xstrDefTbName & ".共通商品コード = '" & Request("hidComItemCd") & "'"
		If xstrKind = "RECORD" Then
			xSql = xSql & " AND " & xstrDefTbName & ".変更日付" & " = '" & agstrRecDate & "'"
		End If
	Else
		'ITF、内訳、画像
		For xCnt = 0 To UBound(agstrCtgryData, 2)
			If xCnt = 0 Then
				xSql = "SELECT " & agstrRefTableName(0,0) & ".[" & agstrCtgryData(1,xCnt) & "]"
			Else
				xSql = xSql & ", " & agstrRefTableName(0,0) & ".[" & agstrCtgryData(1,xCnt) & "]"
			End If
		Next
        
        '画像の場合は、画像区分により更新日付を取得するテーブルを切り替える
        If (agstrMasterCtgryID = P_CON_CTGRY_ID_PIC) AND (xstrKind = "NOW") Then
'2014/05/20 Add Start
		  If apblnKigyoFlag Then
            Select Case Request("selGazouKbn")
            Case "G09","G10"
		        xSql = xSql & ", M_FDB商品情報_品質詳細_企業.[更新日付]"
            Case "G99"
		        xSql = xSql & ", M_FDBASPIT使用期間_企業.[更新日付]"
            Case Else
		        xSql = xSql & ", " & agstrRefTableName(0,0) & ".[更新日付]"
            End Select
		  Else
'2014/05/20 Add End
            Select Case Request("selGazouKbn")
            Case "G09","G10"
		        xSql = xSql & ", M_FDB商品情報_品質詳細.[更新日付]"
            Case "G99"
		        xSql = xSql & ", M_FDBASPIT使用期間.[更新日付]"
            Case Else
		        xSql = xSql & ", " & agstrRefTableName(0,0) & ".[更新日付]"
            End Select
'2014/05/20 Add Start
		  End if
'2014/05/20 Add End
        Else
		    xSql = xSql & ", " & agstrRefTableName(0,0) & ".[更新日付]"
        End If

		If xstrKind = "RECORD" Then
			xSql = xSql & ", " & agstrRefTableName(0,0) & ".[変更日付]"
		End If
		xSql = xSql & "  FROM " & agstrRefTableName(0,0) & " with(nolock)"

        '画像の場合は、画像区分により更新日付を取得するテーブルを切り替える為のJOINを追加
		If (agstrMasterCtgryID = P_CON_CTGRY_ID_PIC) AND (xstrKind = "NOW") Then
'2014/05/20 Add Start
		  If apblnKigyoFlag Then
		  '企業
            Select Case Request("selGazouKbn")
            Case "G09","G10"
                xSql = xSql & "    LEFT JOIN M_FDB商品情報_品質詳細_企業 WITH (NOLOCK)  "
                xSql = xSql & "         ON M_FDB商品情報_品質詳細_企業.企業CD = M_FDB画像情報_企業.企業CD "
                xSql = xSql & "        and M_FDB商品情報_品質詳細_企業.メーカーコード = M_FDB画像情報_企業.メーカーコード  "
                xSql = xSql & "        AND M_FDB商品情報_品質詳細_企業.メーカープライベートコード = M_FDB画像情報_企業.メーカープライベートコード  "
                xSql = xSql & "        AND M_FDB商品情報_品質詳細_企業.共通商品コード = M_FDB画像情報_企業.共通商品コード  "
            Case "G99"
                xSql = xSql & "    LEFT JOIN M_FDBASPIT使用期間_企業 WITH (NOLOCK)  "
                xSql = xSql & "         ON M_FDBASPIT使用期間_企業.企業CD = M_FDB画像情報_企業.企業CD "
                xSql = xSql & "        and M_FDBASPIT使用期間_企業.メーカーコード = M_FDB画像情報_企業.メーカーコード  "
                xSql = xSql & "        AND M_FDBASPIT使用期間_企業.メーカープライベートコード = M_FDB画像情報_企業.メーカープライベートコード  "
                xSql = xSql & "        AND M_FDBASPIT使用期間_企業.共通商品コード = M_FDB画像情報_企業.共通商品コード  "
            End Select
		  Else
		  '業者
'2014/05/20 Add End
            Select Case Request("selGazouKbn")
            Case "G09","G10"
                xSql = xSql & "    LEFT JOIN M_FDB商品情報_品質詳細 WITH (NOLOCK)  "
                xSql = xSql & "        ON M_FDB商品情報_品質詳細.業者CD = M_FDB画像情報.業者CD "
                xSql = xSql & "        and M_FDB商品情報_品質詳細.メーカーコード = M_FDB画像情報.メーカーコード  "
                xSql = xSql & "        AND M_FDB商品情報_品質詳細.メーカープライベートコード = M_FDB画像情報.メーカープライベートコード  "
                xSql = xSql & "        AND M_FDB商品情報_品質詳細.共通商品コード = M_FDB画像情報.共通商品コード  "
            Case "G99"
                xSql = xSql & "    LEFT JOIN M_FDBASPIT使用期間 WITH (NOLOCK)  "
                xSql = xSql & "        ON M_FDBASPIT使用期間.業者CD = M_FDB画像情報.業者CD "
                xSql = xSql & "        and M_FDBASPIT使用期間.メーカーコード = M_FDB画像情報.メーカーコード  "
                xSql = xSql & "        AND M_FDBASPIT使用期間.メーカープライベートコード = M_FDB画像情報.メーカープライベートコード  "
                xSql = xSql & "        AND M_FDBASPIT使用期間.共通商品コード = M_FDB画像情報.共通商品コード  "
            End Select
'2014/05/20 Add Start
		  End If
'2014/05/20 Add End
		End If

		xSql = xSql & " WHERE " & agstrRefTableName(0,0) & "." & xstrGyosyaName & " = " & Request("hidGyosyaCd")		
		xSql = xSql & "   AND " & agstrRefTableName(0,0) & ".メーカーコード = '" & Request("hidMakerCd") & "'"
		xSql = xSql & "   AND " & agstrRefTableName(0,0) & ".メーカープライベートコード = '" & Request("hidMakerPrvCd") & "'"
		xSql = xSql & "   AND " & agstrRefTableName(0,0) & ".共通商品コード = '" & Request("hidComItemCd") & "'"

        '画像情報の場合
		If agstrMasterCtgryID = P_CON_CTGRY_ID_PIC Then
            '画像区分('G09','G10','G99')はUNIONで別テーブルより取得する為、除外する。
			xSql = xSql & " AND " & "画像区分 NOT IN ('G09','G10','G99') "
		End If

		'履歴Tbl検索時、条件追加
		If xstrKind = "RECORD" Then
			xSql = xSql & " AND " & "変更日付" & " = '" & agstrRecDate & "'"
			Select Case agstrMasterCtgryID
				Case P_CON_CTGRY_ID_ITF		'選択しているITFコードを検索条件に追加
					Dim xstrSelITF
					If Not Request("selITF") = "" Then
						xstrSelITF = CStr(agstrMasterData(0, CInt(Request("selITF"))))
					Else
						xstrSelITF = CStr(agstrMasterData(0, 0))
					End If
					xSql = xSql & " AND " & "ITFコード" & " = '" & xstrSelITF & "'"
				Case P_CON_CTGRY_ID_UCWK	'選択している内訳コードを検索条件に追加
					Dim xstrSelUchiwake
					If Not Request("selUchiwake") = "" Then
						xstrSelUchiwake = CStr(agstrMasterData(4,cint(Request("selUchiwake"))))
					Else
						xstrSelUchiwake = CStr(agstrMasterData(4,0))
					End If
					xSql = xSql & " AND " & "内訳商品のメーカープライベートコード" & " = '" & xstrSelUchiwake & "'"
				Case P_CON_CTGRY_ID_PIC		'選択している画像区分を検索条件に追加
					Dim xstrGazou
					If Not Request("selGazouKbn") = "" Then
						xstrGazou = CStr(Request("selGazouKbn"))
					Else
						xstrGazou = CStr(agstrMasterData(4,0))
					End If
					xSql = xSql & " AND " & "画像区分" & " = '" & xstrGazou & "'"
			End Select
		End If
'add sta Rev 10.11.11
		'***** 画像の場合、M_FDB商品情報_品質詳細・M_FDBASPIT使用期間からもﾃﾞｰﾀ取得 *****
		If agstrMasterCtgryID = P_CON_CTGRY_ID_PIC Then
			Dim xTblData(2,2)
			Dim xTblName
			Dim xSelectSql
			'初期値ｾｯﾄ
			xSelectSql = True
			xTblData(0,0) = "M_FDB商品情報_品質詳細"
			xTblData(1,0) = "製造工程図"
			xTblData(2,0) = "G09"
			xTblData(0,1) = "M_FDB商品情報_品質詳細"
			xTblData(1,1) = "品質規格と管理基準"
			xTblData(2,1) = "G10"
			xTblData(0,2) = "M_FDBASPIT使用期間"
			xTblData(1,2) = "添付ﾌｧｲﾙ"
			xTblData(2,2) = "G99"
			'画像区分ｾｯﾄ
			If xstrKind = "RECORD" Then
				If Not Request("selGazouKbn") = "" Then
					xstrGazou = CStr(Request("selGazouKbn"))
				Else
					xstrGazou = CStr(agstrMasterData(4,0))
				End If
			End If
			For xIdx = 0 To Ubound(xTblData,2)
				'**ﾃｰﾌﾞﾙ名ｾｯﾄ**
				xTblName = xTblData(0,xIdx)
				'企業Tbl検索時
				If apblnKigyoFlag Then
					xTblName = xTblData(0,xIdx) & "_企業"
				End If
				'履歴Tbl検索時
				If xstrKind = "RECORD" Then
					xTblName = Replace(xTblName, "M_", "M_履歴_")
					If xstrGazou <> xTblData(2,xIdx) Then
						xSelectSql = False
					End If
				End If
				
				'**SQL文ｾｯﾄ**
				If xSelectSql = True Then
					xSql = xSql & " UNION"
					xSql = xSql & " SELECT" 
					xSql = xSql & " " & xstrDefTbName & ".[メーカーコード区分]"
					xSql = xSql & "," & xTblName & ".[メーカーコード]"
					xSql = xSql & "," & xTblName & ".[メーカープライベートコード]"
					xSql = xSql & "," & xTblName & ".[共通商品コード]"
					xSql = xSql & ", CASE WHEN " & xTblName & "." & xTblData(1,xIdx) & " IS NOT NULL THEN '" & xTblData(2,xIdx) & "' ELSE '' END AS 画像区分"
					xSql = xSql & ",0,0,0,0,0,0,'0',0,0,0,0,0,'0',0,0,0,'0','0','0','0','0','0'"
					xSql = xSql & "," & xTblName & ".[更新日付]"
					If xstrKind = "RECORD" Then
						xSql = xSql & ", " & xTblName & ".[変更日付]"
					End If
					xSql = xSql & " FROM " & xTblName & " with(nolock)"
					xSql = xSql & " LEFT JOIN " & xstrDefTbName
					xSql = xSql &   " ON " & xstrDefTbName & "." & xstrGyosyaName & "     = " & xTblName & "." & xstrGyosyaName
					xSql = xSql &  " AND " & xstrDefTbName & ".メーカーコード             = " & xTblName & ".メーカーコード"
					xSql = xSql &  " AND " & xstrDefTbName & ".メーカープライベートコード = " & xTblName & ".メーカープライベートコード"
					xSql = xSql &  " AND " & xstrDefTbName & ".共通商品コード             = " & xTblName & ".共通商品コード"
					xSql = xSql & " WHERE " & xTblName & "." & xstrGyosyaName & "   = " & Request("hidGyosyaCd")
					xSql = xSql & " AND " & xTblName & ".メーカーコード             = '" & Request("hidMakerCd") & "'"
					xSql = xSql & " AND " & xTblName & ".メーカープライベートコード = '" & Request("hidMakerPrvCd") & "'"
					xSql = xSql & " AND " & xTblName & ".共通商品コード             = '" & Request("hidComItemCd") & "'"
					'現在Tbl検索時、画像情報Null判定
					If xstrKind = "NOW" Then
						xSql = xSql & " AND " & xTblName & "." & xTblData(1,xIdx) & " IS NOT NULL"
					End If
					'履歴Tbl検索時、条件追加
					If xstrKind = "RECORD" Then
						xSql = xSql & " AND " & xTblName & ".変更日付" & " = '" & agstrRecDate & "'"
					End If
				End If
				xSelectSql = True
			Next
		End If
'add end Rev 10.11.11
		Select Case agstrMasterCtgryID
			Case P_CON_CTGRY_ID_ITF
				xSql = xSql & " ORDER BY ITFコード"
			Case P_CON_CTGRY_ID_UCWK
				xSql = xSql & " ORDER BY " & agstrRefTableName(0,0) & ".[メーカープライベートコード]"
			Case P_CON_CTGRY_ID_PIC
				xSql = xSql & " ORDER BY 画像区分"
		End Select
	End If

	'SQL実行
	If xstrKind = "RECORD" Then
		xResult = cfMkArraySearchData(xSql,xTemp,agstrRecordData,false)
	Else
		xResult = cfMkArraySearchData(xSql,xTemp,agstrMasterData,false)
	End If
	Select Case xResult 
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetMstData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf110")
			Call asDisplayMsg(99)
			Exit Function
		Case SQL_DATA_NONE
			If xstrKind = "RECORD" Then
				'履歴検索かつ商品情報以外で、ﾃﾞｰﾀがない場合
				If agstrMasterCtgryID <> P_CON_CTGRY_ID_SHN Then
					agintRecordDataCnt = 0
					agintRecExistFlg = 0
					afGetMstData = True	
					Exit Function
				End If
			Else
				'現在ﾃﾞｰﾀの履歴がない場合
				agintNowExistFlg = 0
				agintMasterDataCnt = 0
				afGetMstData = True	
				Exit Function
			End If
	End Select
	
	'ﾃﾞｰﾀの項目数を保存
	If xstrKind = "NOW" Then
		agintMasterDataCnt = cint(xCnt)
	Else
		'変更日時の分、項目数に+1する
		agintRecordDataCnt = cint(xCnt) + 1
		agintRecExistFlg = 1
	End If
	
	afGetMstData = True		'戻値設定
	agintNowExistFlg = 1
	
End Function
%>


<%
Function afGetNoOpenDataFlg()
'************************************************************************
'*  関数名　　: afGetNoOpenDataFlg
'*  版数　　　: 001
'*  機能概要　: 非公開ﾌﾗｸﾞを設定する
'*  引数　　　: xCnt : 項目数
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴  : 2009/11/05 Rev 9.11.5 新規作成  by 池松
'*			  : 2010/07/06 Rev 10.7.6 非公開項目取得SQL文を利用者区分により場合分け
'*			  :						  PB/NB分類ｺｰﾄﾞをSQL条件文に追加　by 神田
'*			  : 2010/08/04 Rev 10.8.4 PB/NB分類ｺｰﾄﾞを食材ﾏｽﾀから参照　by 神田
'************************************************************************
	Dim xIdx
	Dim xIdx2
	Dim xSql
	Dim xTemp
	Dim xGetData()
	
	afGetNoOpenDataFlg = False
	
	'企業店舗ユーザーログオン時の場合は下記URLを実行
	If CStr(Session("WK_ComType")) = CStr(CON_TENPO) Then

		'===商品が食材ﾏｽﾀと結びついているかﾁｪｯｸ===
		'結びついていたらPB/NB区分(複数ﾃﾞｰﾀの場合はPB優先)を取得
		xSql = ""
		xSql = xSql & " SELECT Max(商品区分)"
		xSql = xSql & " FROM VM_企業食材一覧"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & " ("
		xSql = xSql & "		SELECT M_商品関連.* FROM"
		xSql = xSql & "		("
		xSql = xSql & "			SELECT 業者CD,企業CD,業者食材CD"
		xSql = xSql & "			FROM M_FDB商品関連_企業"
'		xSql = xSql & "			WHERE 業者CD = " & Request("hidGyosyaCd")
'		xSql = xSql & "			AND 企業CD = " & SESSION("Wk_ComCD")
		xSql = xSql & "			WHERE 企業CD = " & SESSION("Wk_ComCD")
		xSql = xSql & "			AND ﾒｰｶｰｺｰﾄﾞ = '" & Request("hidMakerCd") & "'"
		xSql = xSql & "			AND ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = '" & Request("hidMakerPrvCd") & "'"
		xSql = xSql & "			AND 共通商品ｺｰﾄﾞ = '" & Request("hidComItemCd") & "'"
		xSql = xSql & "		UNION"
		xSql = xSql & "			SELECT 業者CD,企業CD,業者食材CD"
		xSql = xSql & "			FROM M_FDB商品関連"
'		xSql = xSql & "			WHERE 業者CD = " & Request("hidGyosyaCd")
'		xSql = xSql & "			AND 企業CD = " & SESSION("Wk_ComCD")
		xSql = xSql & "			WHERE 企業CD = " & SESSION("Wk_ComCD")
		xSql = xSql & "			AND ﾒｰｶｰｺｰﾄﾞ = '" & Request("hidMakerCd") & "'"
		xSql = xSql & "			AND ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = '" & Request("hidMakerPrvCd") & "'"
		xSql = xSql & "			AND 共通商品ｺｰﾄﾞ = '" & Request("hidComItemCd") & "'"
		xSql = xSql & "		) AS M_商品関連"
							'業者CD、業者食材CDのJoin
		xSql = xSql & "		INNER JOIN"
		xSql = xSql & "		("
		xSql = xSql & "			SELECT M_業者企業食材.業者CD,M_業者企業食材.企業CD,M_業者企業食材.業者食材CD"
		xSql = xSql & "			FROM M_業者企業食材"
		xSql = xSql & "			INNER JOIN M_企業食材"
		xSql = xSql & "			ON M_業者企業食材.企業CD = M_企業食材.企業CD"
		xSql = xSql & "			AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD"
		xSql = xSql & "			WHERE M_企業食材.企業CD = " & SESSION("Wk_ComCD")
		xSql = xSql & "		) AS TBL_食材"
		xSql = xSql & "		ON M_商品関連.業者CD = TBL_食材.業者CD"
		xSql = xSql & "		AND M_商品関連.企業CD = TBL_食材.企業CD"
		xSql = xSql & "		AND M_商品関連.業者食材CD = TBL_食材.業者食材CD"
		xSql = xSql & " ) AS TBL_関連"
		xSql = xSql & " ON VM_企業食材一覧.業者CD = TBL_関連.業者CD"
		xSql = xSql & " AND VM_企業食材一覧.企業CD = TBL_関連.企業CD"
		xSql = xSql & " AND VM_企業食材一覧.業者食材CD = TBL_関連.業者食材CD"		

		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTemp, xGetData, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetNoOpenDataFlg(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf110")
				Call asDisplayMsg(99)
				Exit Function
		End Select
		
		'非公開項目取得
		xSql = "SELECT"
		xSql = xSql & " ﾏｽﾀ識別CD, 項目連番, 1"
		xSql = xSql & " FROM"
		xSql = xSql & " M_FDB商品情報条件設定_非公開項目" 
		xSql = xSql & " WHERE"
		xSql = xSql & " 企業CD = " & SESSION("Wk_ComCD")
		xSql = xSql & " AND ("
		xSql = xSql & " FC区分 = 9 "
		xSql = xSql & " OR FC区分 ="
		xSql = xSql & " (SELECT"
		xSql = xSql & " 真FC区分 FROM M_店舗"
		xSql = xSql & " WHERE"
		xSql = xSql & " 企業CD = " & SESSION("Wk_ComCd")
		xSql = xSql & " AND"
		xSql = xSql & " 店舗CD = " & SESSION("Wk_BrcCd")
		xSql = xSql & " )"
		xSql = xSql & " )"
		xSql = xSql & " AND ("
		xSql = xSql & " [PB/NB分類コード] = '9' "
		xSql = xSql & " OR "
		xSql = xSql & " isnull([PB/NB分類コード],'') = '' "
		If xTemp = 0 Then
			xSql = xSql & " )"
		Else
			xSql = xSql & " OR [PB/NB分類コード] = '" & xGetData(0,0) & "'"
			xSql = xSql & " )"
		End If
	End If
	
	'メーカー以外の場合は下記SQLを実行
	If Not CStr(SESSION("wk_ComType")) = CStr(CON_MAKERKBN) Then
		If CStr(Request("hidflgSecretHin")) = "1" or CStr(Request("hidflgSecretKak")) = "1" Then
			'すでにSQL文が書かれている場合
			If Not xSql = "" Then
				xSql = xSql & " UNION "
			End If
			xSql = xSql & "SELECT ﾏｽﾀ識別CD, 項目連番, 2 FROM M_FDBﾏｽﾀ項目名管理 "
			xSql = xSql & "WHERE "
			If CStr(Request("hidflgSecretHin")) = "1" Then
				xSql = xSql & "品質公開項目 = 1 "
			End If
			
			If CStr(Request("hidflgSecretHin")) = "1" Then
				If CStr(Request("hidflgSecretKak")) = "1" Then
					xSql = xSql & "OR 価格公開項目 = 1 "
				End If
			Else
				xSql = xSql & "価格公開項目 = 1 "
			End If
		End If
	End If
	
	'SQL文が書かれた場合のみ実行
	If Not xSql = "" Then
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTemp, xGetData, False) 
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetNoOpenDataFlg(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf110")
				Call asDisplayMsg(99)
				Exit Function
			Case SQL_DATA_NONE
				afGetNoOpenDataFlg = True
				Exit Function
		End Select
	
		'非公開ﾌﾗｸﾞ設定
		For xIdx = 0 To UBound(xGetData, 2) 
			'ﾏｽﾀ識別CD、項目連番が一致するﾃﾞｰﾀがある場合、ﾌﾗｸﾞを追加
			For xIdx2 = 0 To UBound(agstrCtgryData, 2) 
				If CInt(agstrCtgryData(6,xIdx2)) = cint(xGetData(0,xIdx)) And CStr(agstrCtgryData(0,xIdx2)) = CStr(xGetData(1,xIdx)) Then
					If Trim(CStr(Session("wk_ComType"))) = "4" Then
						If agstrCtgryData(7,xIdx2) <> 1 Then
							agstrCtgryData(7,xIdx2) = xGetData(2,xIdx)
						End If
					Else
						agstrCtgryData(7,xIdx2) = xGetData(2,xIdx)
					End If
					Exit For
				End If 
			Next
		Next
	End If
	
	'戻り値設定
	afGetNoOpenDataFlg = True
	
End Function

Function afCheckExistRecData(xMstCtgryID)
'************************************************************************
'*  関数名　　: afCheckExistRecData() 
'*  機能概要　: 履歴ﾃﾞｰﾀの存在チェック
'*  引数　　　: xMstCtgryID:ﾏｽﾀｶﾃｺﾞﾘID
'*  戻り値　　: True、False
'*  備考　　　: 履歴情報の更新ﾃﾞｰﾀ一覧を取得する
'*  更新履歴  : 2009/11/05 Rev 9.11.5 新規作成  by 池松
'*            : 2010/11/11 Rev 10.11.11 履歴ﾃｰﾌﾞﾙは各ｶﾃｺﾞﾘのﾃｰﾌﾞﾙを参照するように修正　by 神田
'*            : Rev 12.11.8 前へボタンを押してもデータが変わらない不具合を修正 by 田坂
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xstrGetData()
	Dim xstrSelectDate
	Dim xIdx
	Dim xSelectCnt
	Dim xTemp
	Dim xUpdDate
	Dim xRecTblNm	'参照履歴ﾃｰﾌﾞﾙ名
	Dim xGazouKbn	'参照画像区分

	'初期化
	agstrPrivRecDate = ""
	agstrNextRecDate = ""
	
	'現在データがない場合、以下の処理を行わない
	If agintNowExistFlg = 0 Then
		afCheckExistRecData = False
		Exit Function
	End If
	
'add sta Rev 10.11.11
	'***** 参照履歴ﾃｰﾌﾞﾙのｾｯﾄ *****
	Select Case xMstCtgryID
		Case P_CON_CTGRY_ID_SHN
			xRecTblNm = "M_履歴_FDB商品情報_商品基本他"
		
		Case P_CON_CTGRY_ID_ITF
			xRecTblNm = "M_履歴_FDBITF情報"
		
		Case P_CON_CTGRY_ID_UCWK
			xRecTblNm = "M_履歴_FDB内訳情報"
		
		Case P_CON_CTGRY_ID_PIC
			'画像区分のｾｯﾄ
			If Not Request("selGazouKbn") = "" Then
				xGazouKbn = CStr(Request("selGazouKbn"))
			Else
				xGazouKbn = CStr(agstrMasterData(4,0))
			End If
			'画像区分によって履歴ﾃｰﾌﾞﾙ決定
			Select Case xGazouKbn
				Case "G09" , "G10"
					xRecTblNm = "M_履歴_FDB商品情報_品質詳細"
				Case "G99"
					xRecTblNm = "M_履歴_FDBASPIT使用期間"
				Case Else
					xRecTblNm = "M_履歴_FDB画像情報"
			End Select
	End Select
'add end Rev 10.11.11
	
	'SQL作成
'chg sta Rev 10.11.11
'	xSql = "SELECT 変更日付 "
	xSql = "SELECT 更新日付,変更日付 "
	If apblnKigyoFlag Then
'		xSql = xSql & "  FROM M_履歴_FDB商品情報_商品基本他_企業 with(NOLOCK)"
		xSql = xSql & "  FROM " & xRecTblNm & "_企業 with(NOLOCK)"
		xSql = xSql & " WHERE 企業CD = " & Request("hidGyosyaCd")
	Else
'		xSql = xSql & "  FROM M_履歴_FDB商品情報_商品基本他 with(NOLOCK)"
		xSql = xSql & "  FROM " & xRecTblNm & " with(NOLOCK)"
		xSql = xSql & " WHERE 業者CD = " & Request("hidGyosyaCd")
	End If
	xSql = xSql & "   AND メーカーコード = '" & Request("hidMakerCd") & "'"
	xSql = xSql & "   AND メーカープライベートコード = '" & Request("hidMakerPrvCd") & "'"
	xSql = xSql & "   AND 共通商品コード = '" & Request("hidComItemCd") & "'"
	If xRecTblNm = "M_履歴_FDBITF情報" Then
    	Dim xstrSelITF
		If Not Request("selITF") = "" Then
			xstrSelITF = CStr(agstrMasterData(0, CInt(Request("selITF"))))
		Else
			xstrSelITF = CStr(agstrMasterData(0, 0))
		End If
		xSql = xSql & "   AND ITFコード = '" & xstrSelITF & "'"
	End If
	If xRecTblNm = "M_履歴_FDB内訳情報" Then
		Dim xstrSelUchiwake
		If Not Request("selUchiwake") = "" Then
			xstrSelUchiwake = CStr(agstrMasterData(4,cint(Request("selUchiwake"))))
		Else
			xstrSelUchiwake = CStr(agstrMasterData(4,0))
		End If
        xSql = xSql & " AND " & "内訳商品のメーカープライベートコード" & " = '" & xstrSelUchiwake & "'"
    End If
	If xRecTblNm = "M_履歴_FDB画像情報" Then
		xSql = xSql & "   AND 画像区分 = '" & xGazouKbn & "'"
	End If
	If xRecTblNm = "M_履歴_FDB商品情報_品質詳細" Then
		Select Case xGazouKbn
			Case "G09" 
		        xSql = xSql & "   AND ISNULL(製造工程図_拡張子, '') <> '' "
            Case "G10"
		        xSql = xSql & "   AND ISNULL(品質規格と管理基準_拡張子, '') <> '' "
        End Select
	End If
    If xRecTblNm = "M_履歴_FDBASPIT使用期間" Then
		Select Case xGazouKbn
			Case "G99" 
		        xSql = xSql & "   AND ISNULL(添付ファイル_拡張子, '') <> '' "
        End Select
	End If

	xSql = xSql & " GROUP BY 更新日付 "
	xSql = xSql & "          ,変更日付 "
	xSql = xSql & " ORDER BY 変更日付 DESC "
'chg end Rev 10.11.11
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xCnt,xstrGetData,false) 
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afCheckExistRecData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf110")
			Call asDisplayMsg(99)
			Exit Function
		Case SQL_DATA_NONE
			afCheckExistRecData = False
			Exit Function
	End Select
	
	
	'指定日付のﾃﾞｰﾀのIdxを取得
	If Request("hidRecordbtnClick") = "1" or Request("hidRecordbtnClick") = "2" or Request("hidRecordbtnClick") = "3" Then
		
		Select Case CStr(Request("hidRecordbtnClick")) 
			Case "1"
				xUpdDate = Request("hidPrivUpdDate") & " " & Request("hidPrivUpdSec")
			Case "2"
				xUpdDate = Request("hidNextUpdDate") & " " & Request("hidNextUpdSec")
			Case "3"
				xUpdDate = Request("hidNowUpdDate") & " " & Request("hidNowUpdSec")
		End Select
	
		For xIdx = 0 To UBound(xstrGetData, 2)
			If CStr(xstrGetData(0, xIdx)) = CStr(xUpdDate) Then
				'取得対象日付設定
'				agstrRecDate = xstrGetData(0, xIdx)
				agstrRecDate = xstrGetData(1, xIdx)
				xSelectCnt = xIdx
				Exit For
			End If
		Next
	Else
		'取得データより該当の日付とその前後を取得
		If Not Request("hidSelYear") = "" And Not Request("hidSelMonth") = "" And Not Request("hidSelDate") = "" Then
			'指定日付がある場合、指定日付の直前の変更日を取得
			xstrSelectDate = Request("hidSelYear") & "/" & Request("hidSelMonth") & "/" & Request("hidSelDate")
			For xIdx = 0 To UBound(xstrGetData, 2)
				If CStr(xstrGetData(0, xIdx)) < CStr(cDate(xstrSelectDate)) Then
					'取得対象日付設定
'					agstrRecDate = xstrGetData(0, xIdx)
					agstrRecDate = xstrGetData(1, xIdx)
					xSelectCnt = xIdx
					Exit For
				End If
			Next
		Else
			'指定日が空の場合、最新の日付を取得
'			agstrRecDate = xstrGetData(0, 0)
			agstrRecDate = xstrGetData(1, 0)
			xSelectCnt = 0
		End If
	End If
	
	'対象日付のデータが無い場合、戻り値設定
	If agstrRecDate = "" Then
		afCheckExistRecData = False

		'履歴がある場合(日付指定で最も古い履歴以前の日付が指定されている場合)
		'"次へ"ﾎﾞﾀﾝを表示する
		If xCnt > 0 Then
			'履歴がある場合、最古の日付を"次日付"へセットする
			agstrNextRecDate = xstrGetData(0, xCnt-1)
			xTemp = Split(agstrNextRecDate, " ")
			agstrNextRecDate = xTemp(0)
			agstrNextUpdDate = xTemp(0)
			agstrNextUpdSec = xTemp(1)
		End If
		Exit Function
	End If
				
	'ﾎﾞﾀﾝ、隠し項目日付設定
	If xSelectCnt > 0 Then
		agstrNextRecDate = xstrGetData(0, xSelectCnt-1)
		xTemp = Split(agstrNextRecDate, " ")
		agstrNextRecDate = xTemp(0)
		agstrNextUpdDate = xTemp(0)
		agstrNextUpdSec = xTemp(1)
	End If	

	If xSelectCnt < xCnt-1 Then
		agstrPrivRecDate = xstrGetData(0, xSelectCnt+1)
		xTemp = Split(agstrPrivRecDate, " ")
		agstrPrivRecDate = xTemp(0)
		agstrPrivUpdDate = xTemp(0)
		agstrPrivUpdSec = xTemp(1)
	End If
	
	'現在選択履歴の日付を設定
	If Not agstrRecDate = "" Then
		xTemp = Split(agstrRecDate, " ")
		agstrNowUpdDate = xTemp(0)
		agstrNowUpdSec = xTemp(1)
	End If

	afCheckExistRecData = True		'戻値設定

End Function
%>


<% 
Function afGetKomokuName()
'************************************************************************
'*  関数名　　: afGetKomokuName() 
'*  版数　　　: 001
'*  機能概要　: ﾏｽﾀ項目名取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/5 Rev 9.11.4 新規作成  by 池松
'*			  : 2010/07/07 Rev 10.7.7 表示区分をSQL条件分に追加　by 神田
'************************************************************************
	Dim xSql		'SQL
	Dim xCnt

	afGetKomokuName = False		'戻値初期化
		
	'表示項目取得
	xSql = "SELECT M_FDBﾏｽﾀ項目名管理.項目連番, M_FDBﾏｽﾀ項目名管理.項目名, "
	xSql = xSql & " M_FDBﾏｽﾀ項目名管理.注釈_ﾎﾟｯﾌﾟｱｯﾌﾟ,"
	xSql = xSql & " M_FDBﾏｽﾀ項目名管理.登録ﾃｰﾌﾞﾙ名,"
	xSql = xSql & " M_FDBﾏｽﾀ項目名管理.ｶﾃｺﾞﾘｰCD, 必須区分,ﾏｽﾀ識別CD,"
	xSql = xSql & " 0 as tempCtgry"
	xSql = xSql & "  FROM M_FDBﾏｽﾀ項目名管理 with(nolock)"
	xSql = xSql & " WHERE M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD = " & agstrMasterCtgryID
	xSql = xSql & "   AND 表示区分 <> 2"
	xSql = xSql & " ORDER BY M_FDBﾏｽﾀ項目名管理.ｶﾃｺﾞﾘｰCD, M_FDBﾏｽﾀ項目名管理.表示順"
    'SQL実行
	Select Case cfMkArraySearchData(xSql,xCnt,agstrCtgryData,false) 
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKomokuName(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf110")
			Call asDisplayMsg(99)
			Exit Function
		Case SQL_DATA_NONE
			Exit Function
	End Select
	
	'非公開項目ﾌﾗｸﾞ設定	
	If Not afGetNoOpenDataFlg() Then
		afGetKomokuName = False
		Exit Function
	End If
				
	afGetKomokuName = True		'戻値設定
	
End Function
%>

<% 
Function afGetReferTableName()
'************************************************************************
'*  関数名　　: afGetReferTableName()
'*  版数　　　: 001
'*  機能概要　: 参照テーブル名取得
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/5 Rev 9.11.4 新規作成  by 池松
'************************************************************************
	Dim xSql		'SQL
	Dim xTemp
	Dim xIdx

	afGetReferTableName = False		'戻値初期化
		
	'参照テーブル名取得
	xSql = "SELECT DISTINCT M_FDBﾏｽﾀ項目名管理.登録ﾃｰﾌﾞﾙ名"
	xSql = xSql & " FROM M_FDBﾏｽﾀ項目名管理"
	xSql = xSql & " with(nolock)"
	xSql = xSql & " WHERE M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD = " & agstrMasterCtgryID
	xSql = xSql & " ORDER BY M_FDBﾏｽﾀ項目名管理.登録ﾃｰﾌﾞﾙ名"
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xTemp,agstrRefTableName,false) 
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetReferTableName(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf110")
			Call asDisplayMsg(99)
			Exit Function
		Case SQL_DATA_NONE
			Exit Function
	End Select
	
	'自社登録商品フラグ=1の場合、参照先は "_企業"ﾏｽﾀ
	If apblnKigyoFlag Then
		For xIdx = 0 To UBound(agstrRefTableName,2)
			agstrRefTableName(0, xIdx) = agstrRefTableName(0, xIdx) & "_企業"
		Next
	End If

	afGetReferTableName = True		'戻値設定
	
End Function
%>


<%
Function afGetInspectData(ByVal MstCD, ByVal Renban, ByVal Index, ByVal Index2, strArray)
'************************************************************************
'*  関数名　　: afGetInspectData() 
'*  版数　　　: 001
'*  機能概要　: 要素別に閲覧ﾃﾞｰﾀを返す
'*  引数　　　: ﾏｽﾀ識別CD, 項番, 要素名, 表示対象ﾃﾞｰﾀ
'*  戻り値　　: InputType
'*  備考　　　:
'*  更新履歴  : 2009/11/06 Rev 9.11.4 新規作成  by 池松
'************************************************************************
	Dim xIdx
	Dim xSql		'SQL
	Dim xTemp		'Temp
	Dim xstrCtgryData()		'対象ﾃﾞｰﾀ
	Dim xstrSelectData()	'Selectﾎﾞｯｸｽ表示ﾃﾞｰﾀ
	Dim xInputType

	afGetInspectData = ""
	'表示項目取得
	xSql = "SELECT 項目名, 必須区分, 要素, 要素名,"
	xSql = xSql & " 登録ﾃｰﾌﾞﾙ名, 型区分"
	xSql = xSql & " FROM M_FDBﾏｽﾀ項目名管理"
	xSql = xSql & " with(nolock)"
	xSql = xSql & " WHERE ﾏｽﾀ識別CD = " & MstCD & " AND 項目連番 = " & Renban
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xTemp,xstrCtgryData,false) 
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetInspectData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf110")
			Call asDisplayMsg(99)
			Exit Function
		Case SQL_DATA_NONE
			Exit Function
	End Select
	
	'ﾃｷｽﾄﾎﾞｯｸｽ･ﾏﾙﾁﾗｲﾝﾃｷｽﾄの場合、ﾃﾞｰﾀそのままを返す
	If xstrCtgryData(2,0)<>"1" Then
		xInputType = strArray(Index, Index2)
			
	'ｾﾚｸﾄﾎﾞｯｸｽの場合、ｶﾃｺﾞﾘ名を返す
	Else
		xSql = "SELECT ｺｰﾄﾞ値, ｺｰﾄﾞ名称 FROM M_FDBﾏｽﾀｺｰﾄﾞﾘｽﾄ "
		xSql = xSql & "WHERE ﾏｽﾀ識別CD = " & MstCD & " AND 項目連番 = " & Renban
		'SQL実行
		Select Case cfMkArraySearchData(xSql,xTemp,xstrSelectData,false) 
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetInspectData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf110")
				Call asDisplayMsg(99)
				Exit Function
			Case SQL_DATA_NONE
				xInputType = strArray(Index, Index2)
			Case SQL_SUCCESS
				'要素作成
				For xIdx = 0 To UBound(xstrSelectData,2)
					If Trim(strArray(Index, Index2))<>"" Then
						If CStr(xstrSelectData(0,xIdx)) = CStr(strArray(Index, Index2)) Then
							xInputType = xstrSelectData(1,xIdx)
							Exit For
						End If
					End If
					xInputType = strArray(Index, Index2)
				Next
		End Select	
	End If

	afGetInspectData = xInputType
	
End Function
%>
	
<% 
sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 登録画面表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/04 Rev 9.11.4 新規作成  by 池松
'*			  : 2010/07/06 Rev 10.7.6 hidflgSecretHin(品質非公開ﾌﾗｸﾞ)と
'*			  :						  hidflgSecretKak(価格非公開ﾌﾗｸﾞ)を追加 by 神田
'************************************************************************
	Dim xIdx		'ｶｳﾝﾀ
	Dim xstrTblColor'ﾃｰﾌﾞﾙ背景色
	Dim xstrSelMasta(3)
	Dim xstrDispStyle 'ｶﾗﾑ表示状態
	Dim xIdx2
	Dim xGazouKbn
	
	'初期化
	xGazouKbn = ""
	
	'選択されるセレクトボックスを設定
	For xIdx=0 To 3
		xstrSelMasta(xIdx) = ""
	Next
	
	Select Case agstrMasterCtgryID
		Case P_CON_CTGRY_ID_SHN
			xstrSelMasta(0) = "Selected"
		Case P_CON_CTGRY_ID_ITF
			xstrSelMasta(1) = "Selected"
		Case P_CON_CTGRY_ID_UCWK
			xstrSelMasta(2) = "Selected"
		Case P_CON_CTGRY_ID_PIC
			xstrSelMasta(3) = "Selected"
	End Select
		
	'現在データが存在する場合のみ実施
	If agintNowExistFlg = 1 Then		
		'ITF/内訳情報選択時、選択されたコードを設定
		xIdx2 = 0
		Select Case agstrMasterCtgryID
			Case P_CON_CTGRY_ID_ITF
				If Request("hidLink_No") = "" Then
					If Not Request("selITF") = "" Then
						xIdx2 = cint(Request("selITF"))
					End If
				Else
					xIdx2 = cint(Request("hidLink_No"))
				End If
			Case P_CON_CTGRY_ID_UCWK
				 If Request("hidLink_No") = "" Then
					If Not Request("selUchiwake") = "" Then
						xIdx2 = cint(Request("selUchiwake"))
					End If
				Else
					xIdx2 = cint(Request("hidLink_No"))
				End If
			Case P_CON_CTGRY_ID_PIC
				Dim xTmpGazouKbn
				Dim xTmpIdx
				If Request("hidLink_No") = "" Then
					If Not Request("selGazouKbn") = "" Then
						xTmpGazouKbn = CStr(Request("selGazouKbn"))
					End If
				Else
					xTmpGazouKbn = CStr(Request("hidLink_No"))
				End If
				For xTmpIdx = 0 To UBound(agstrMasterData, 2)
					If CStr(xTmpGazouKbn) = CStr(agstrMasterData(4, xTmpIdx)) Then
						xIdx2 = xTmpIdx
						Exit For
					End If
				Next
		End Select
	End If
%>
<body onload="asSetBtnStatus();" onunload="asUnload();"  style="text-align:center;">
<form name="frmMeisai" action="meisai.asp" method="post" target="fraMeisai">
<br>
<div id="divAll" width="<%= WIDTH_DISPLAY%>px" height="100%" style="overflow-y:hidden;">
	<table align="center" width="<%= (WIDTH_DISPLAY - 20)%>px" height="94%" border="0" cellspacing="0" cellpadding="0">
	<tr height="10%">
		<td>
			<div id="divTop" style="width:<%= WIDTH_DISPLAY - 40%>px;height:80%;" >
			<table align="left" width="100%" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
				<tr>
				
					<% '********* 常時表示項目・タイトル部(sta) ********* %>
					<td class="tdHeadSonota" style="width:<%=WIDTH_COLUMN1%>px;">
						<Select size="1" id="selMastaSelect" name="selMastaSelect" style="WIDTH: 200px" OnChange="asjComboChange()">
							<option value="0" <% = xstrSelMasta(0)%>>商品情報</option>
							<option value="1" <% = xstrSelMasta(1)%>>ITF情報</option>
							<option value="2" <% = xstrSelMasta(2)%>>内訳情報</option>
							<option value="3" <% = xstrSelMasta(3)%>>画像添付ファイル情報</option>
						</Select>	
					</td>	
					
					<td class="tdHeadSonota" align="center" style="width:<%=WIDTH_COLUMN2%>px;">
						<table border="0" cellspacing="1" cellpadding="0">
							<tr>
								<td class="tdHeadSonota" align="center" width="110px">
									<input type="button" value="前へ(<% = agstrPrivRecDate %>)" id="btnPrevius" name="btnPrevious" align="left" 
														 style="width:108px;height:23px;background-color:tomato;color:white;
														 <%	If agstrPrivRecDate = "" Then %> display:none;<% End If %>"
														 onclick=asjSetData('1')>	
								</td>
								<td class="tdHeadSonota" align="center" width="50px">
									<font class="font01">前情報</font>
								</td>
								<td class="tdHeadSonota" align="center" width="110px">
									<input type="button" value="次へ(<% = agstrNextRecDate %>)" id="btnFuture" name="btnFuture" align="right"
														 style="width:108px;height:23px;background-color:tomato;color:white;
														 <%	If agstrNextRecDate = "" Then %> display:none;<% End If %>"
														 onclick=asjSetData('2')>
														 
								</td>
							</tr>
						</table>
					</td>
					
					<td class="tdHeadSonota" align="center" style="width:<%=WIDTH_COLUMN3%>px;">
						<font class="font01">現在</font>
					</td>
				</tr>
				<% '********* 常時表示項目・タイトル部(End) ********* %>

				<% '********* 常時表示項目・データ部(sta) ********* %>
				<tr>
					<td class="tdUpdateDate" style="width:<%=WIDTH_COLUMN1%>px;">&nbsp;&nbsp;
						<font class = "font01">更新日時</font>
					</td>
					<td class="tdData" style="width:<%=WIDTH_COLUMN2%>px;">&nbsp;&nbsp;
						<%	If agintRecExistFlg = 1 Then %>
							<% = agstrRecordData(agintRecordDataCnt-1,0) %>
						<%  End If  %>
					</td>
					<td class="tdData" style="width:<%=WIDTH_COLUMN3%>px;">&nbsp;&nbsp;
						<%	If agintNowExistFlg = 1 Then %>
							<% = agstrMasterData(agintMasterDataCnt,0) %>
						<%  End If  %>
					</td>
				</tr>

			<%
				'取得ﾃﾞｰﾀ分の項目表示
				For xIdx=0 To agintCtgry0Cnt
				
					'変更項目のﾃｰﾌﾞﾙの背景色を変更する
					xstrTblColor = "tdData"
					If agstrCtgryData(7,xIdx) = 1 And Trim(CStr(Session("wk_ComType"))) = "4" Then
						'非公開項目
						xstrTblColor = "tdNoOpenData"
					Else
						If agintRecExistFlg = 1 And agintNowExistFlg = 1  And agstrCtgryData(7,xIdx) <> 2 Then
							xstrTblColor = afEditDataColumnColor(agstrRecordData(xIdx, 0), agstrMasterData(xIdx, xIdx2))
						Else
							xstrTblColor = "tdData"
						End If
					End If
					
					'表示状態によってｶﾗﾑの表示/非表示切替				
					xstrDispStyle = afEditDataColumnDisp(xstrTblColor)
					
					'画像区分の場合、ループを抜けてセレクトボックスを作成
					If agstrMasterCtgryID = P_CON_CTGRY_ID_PIC And agstrCtgryData(1,xIdx) = "画像区分" Then
						Exit For
					End If
			%>
				
				<tr style="<%=xstrDispStyle%>">
					<td class="tdHeadSonota" style="width:<%=WIDTH_COLUMN1%>px;">
					<% If agstrCtgryData(2,xIdx)<>"" Then	'注釈ﾎﾟｯﾌﾟｱｯﾌﾟ<>""の場合リンクをはる %>
						&nbsp;&nbsp;<a class="font01" href="javascript:asjSubWinOpenC(<%=agstrCtgryData(0,xIdx)%>, <%=agstrMasterCtgryID%>);">
						<%=agstrCtgryData(1,xIdx)%></a></td>
					<% Else		'注釈ﾎﾟｯﾌﾟｱｯﾌﾟ無しの場合 %>
						&nbsp;&nbsp;<font class="font01"><%=agstrCtgryData(1,xIdx)%></font></td>
					<% End If %>

					<% '********* 常時表示項目・データ部(履歴情報) ********* %>	
					<td class=<% = xstrTblColor %> style="width:<%=WIDTH_COLUMN2%>px;">&nbsp;&nbsp;
						<% If agstrCtgryData(7,xIdx) = 1 And Trim(CStr(Session("wk_ComType"))) = "4" Then %>
							<font class="font01">非公開</font>
						<% ElseIf agstrCtgryData(7,xIdx) = 2 Then %>
							&nbsp;&nbsp;
						<% ElseIf agintRecExistFlg = 1 Then   %>
							<% = afGetInspectData(cint(agstrMasterCtgryID), cint(agstrCtgryData(0,xIdx)), xIdx, 0, agstrRecordData) %>
						<% End If %>
					</td>
						
					<% '********* 常時表示項目・データ部(現在情報) ********* %>	
					<td class=<% = xstrTblColor %> style="width:<%=WIDTH_COLUMN3%>px;">&nbsp;&nbsp;
						<% If agstrCtgryData(7,xIdx) = 1 And Trim(CStr(Session("wk_ComType"))) = "4" Then %>
							<font class="font01">非公開</font>
						<% ElseIf agstrCtgryData(7,xIdx) = 2 Then %>
							&nbsp;&nbsp;
						<% ElseIf agintNowExistFlg = 1 Then  %>
							<% = afGetInspectData(cint(agstrMasterCtgryID), cint(agstrCtgryData(0,xIdx)), xIdx, xIdx2, agstrMasterData) %>
						<% End If %>
					</td>	
				</tr>
		<%	Next %>

		<% '********* 画像・ITF・内訳情報の場合、セレクトボックスを作成(sta) ********* 
			If agintNowExistFlg = 1 Then
			Select Case agstrMasterCtgryID
			Case P_CON_CTGRY_ID_ITF
				Dim xITFIdx	
				Dim xstrITFSel
		%>
				<tr>
					<td class="tdHeadSonota" style="width:<%=WIDTH_COLUMN1%>px;">&nbsp;&nbsp;
						<font class="font01">ITF情報選択</font>
					</td>
					<td colspan="2" class="tdData">&nbsp;&nbsp;
						<Select name="selITF" id="selITF" style="WIDTH:270px" onChange=asjComboChangeKbn('ITF')>
		<%					For xITFIdx = 0 To UBound(agstrMasterData, 2) 
								 xstrITFSel = ""
								If Request("selITF") = "" And xITFIdx = 0 Then
									xstrITFSel = "Selected"
								ElseIf CStr(Request("selITF")) = CStr(xITFIdx) Then
									xstrITFSel = "Selected"
								End If
		%>
								<option value="<% =xITFIdx %>" <%=xstrITFSel%>><% =agstrMasterData(0,xITFIdx) %></option>
		<%					Next %>
						</Select>
					</td>
				</tr>
		<%

			Case P_CON_CTGRY_ID_UCWK
				Dim xUchiwakeIdx	
				Dim xstrUchiwakeSel
		%>
				<tr>
					<td class="tdHeadSonota" style="width:<%=WIDTH_COLUMN1%>px;">&nbsp;&nbsp;
						<font class="font01">内訳コード選択</font>
					</td>
					<td colspan="2" class="tdData">&nbsp;&nbsp;
						<Select name="selUchiwake" id="selUchiwake" style="WIDTH:270px" onChange=asjComboChangeKbn('Uchiwake')>
		<%					For xUchiwakeIdx = 0 To UBound(agstrMasterData, 2) 
								xstrUchiwakeSel = ""
								If CStr(Request("selUchiwake")) = "" And xUchiwakeIdx = 0 Then
									xstrUchiwakeSel = "Selected"
								ElseIf CStr(Request("selUchiwake")) = CStr(xUchiwakeIdx) Then
									xstrUchiwakeSel = "Selected"
								End If
		%>
								<option value="<% =xUchiwakeIdx %>" <%=xstrUchiwakeSel%>><% =agstrMasterData(4,xUchiwakeIdx) %></option>
		<%					Next %>
						</Select>
					</td>
				</td>
		<%		
			Case P_CON_CTGRY_ID_PIC
				Dim xGetNowGazouData
				Dim xGetRecGazouData
					
				xGetNowGazouData = "&nbsp;"
				xGetRecGazouData = "&nbsp;"
					
				'画像区分設定
				If Not Request("selGazouKbn")  = "" Then 
					xGazouKbn = Request("selGazouKbn")
				Else
					xGazouKbn = agstrMasterData(4,0)
				End If
					
				'履歴ﾃﾞｰﾀ
				If agintRecExistFlg = 1 Then 
					xGetRecGazouData = afGetGazoData("RECORD", xGazouKbn, agstrRecordData(agintRecordDataCnt,0))
					'add sta Rev 10.11.9	'履歴ﾌﾗｸﾞを追加%>
					<input type="hidden" name="hidChangeDate" value="<%=agstrRecordData(agintRecordDataCnt,0)%>">
					<%'add end Rev 10.11.9
				End If
					
				'現在ﾃﾞｰﾀ
				xGetNowGazouData = afGetGazoData("NOW", xGazouKbn, null)
				'add sta Rev 10.11.9	'企業ﾌﾗｸﾞをhiddenで追加%>
				<input type="hidden" name="hidKigyoFlag" value="<%=apblnKigyoFlag%>">
				<%'add end Rev 10.11.9
					
				'変更項目のﾃｰﾌﾞﾙの背景色を変更する
				xstrTblColor = "tdData"
				If agintRecExistFlg = 1 Then
					xstrTblColor = afChkGazouDataChange(xGazouKbn, agstrRecordData(agintRecordDataCnt,0))
				Else
					xstrTblColor = "tdData"
				End If
					
				'ｶﾗﾑ表示状態切り替え
				xstrDispStyle = afEditDataColumnDisp(xstrTblColor)
		%>
				<tr>
					<td class="tdHeadSonota" style="width:<%=WIDTH_COLUMN1%>px;">&nbsp;&nbsp;
						<font class="font01">画像区分</font>
					</td>
					<% afEditGazouSelectHTML() %>
				</tr>
		<%
				If CStr(Request("selGazouKbn")) = "G99" Then
					afEditGazouNoteHTML()
				End If
				
			End Select
			 
			End If
		%>
			<% '********* 常時表示項目・データ部(End) ********* %>
			</table>
			</div>
		</td>
	</tr>
	<%If xGazouKbn <> "G09" And xGazouKbn <> "G10" And xGazouKbn <> "G99" Then%>
	<tr>
		<td>
		<% '********* 詳細情報・データ部(sta) ********* %>
		<div id="divBottom" style="width:100%;height:100%;overflow-y:auto;">
		<table width="<%= (WIDTH_DISPLAY - 40)%>px"cellspacing="1" cellpadding="1" border="1" bordercolor="black" >
<%
			'取得ﾃﾞｰﾀ分の項目表示
			For xIdx=agintCtgry0Cnt+1 To UBound(agstrCtgryData,2)

				'変更項目のﾃｰﾌﾞﾙの背景色を変更する
				xstrTblColor = "tdData"
				If agstrCtgryData(7,xIdx) = 1 And Trim(CStr(Session("wk_ComType"))) = "4" Then
					 xstrTblColor = "tdNoOpenData"
				Else
					If agintRecExistFlg = 1 And agintNowExistFlg = 1 And agstrCtgryData(7,xIdx) <> 2 Then
						xstrTblColor = afEditDataColumnColor(agstrRecordData(xIdx, 0), agstrMasterData(xIdx, xIdx2))
					Else
						xstrTblColor = "tdData"
					End If
				End If
				
				'表示状態によってｶﾗﾑの表示/非表示切替
				xstrDispStyle = afEditDataColumnDisp(xstrTblColor)	
%>
			<tr style="<% = xstrDispStyle%>">
				<td class="tdHead" style="width:<%=WIDTH_COLUMN1%>px;">
					<% If agstrCtgryData(2,xIdx)<>"" Then	'注釈ﾎﾟｯﾌﾟｱｯﾌﾟ<>""の場合リンクをはる %>
						&nbsp;&nbsp;<a class="font01" href="javascript:asjSubWinOpenC(<%=agstrCtgryData(0,xIdx)%>, <%=agstrMasterCtgryID%>);">
						<%=agstrCtgryData(1,xIdx)%></a>
					<% Else		'注釈ﾎﾟｯﾌﾟｱｯﾌﾟ無しの場合 %>
						&nbsp;&nbsp;<font class="font01"><%=agstrCtgryData(1,xIdx)%></font>
					<% End If %>
				</td>
				
				<% '********* 詳細表示項目・データ部(履歴情報) ********* %>	
				<td class=<% = xstrTblColor %> style="width:<%=WIDTH_COLUMN2%>px;">&nbsp;&nbsp;	
					<%If agstrCtgryData(7,xIdx) = 1 And Trim(CStr(Session("wk_ComType"))) = "4" Then %>	
						<font class="font01">非公開</font>	
					<%ElseIf agstrCtgryData(7,xIdx) = 2 Then %>
						&nbsp;&nbsp;
					<%ElseIf agintRecExistFlg = 1 Then  %>
						<% = afGetInspectData(cint(agstrMasterCtgryID), cint(agstrCtgryData(0,xIdx)), xIdx, 0, agstrRecordData) %>
					<%End If %>
				</td>	
						
				<% '********* 詳細表示項目・データ部(現在情報) ********* %>	
				<td class=<% = xstrTblColor %> style="width:<%=WIDTH_COLUMN3%>px;">&nbsp;&nbsp;
					<%If agstrCtgryData(7,xIdx) = 1 And Trim(CStr(Session("wk_ComType"))) = "4" Then %>
						<font class="font01">非公開</font>
					<%ElseIf agstrCtgryData(7,xIdx) = 2 Then %>
						&nbsp;&nbsp;
					<%ElseIf agintNowExistFlg = 1 Then  %>
						<%=afGetInspectData(cint(agstrMasterCtgryID), cint(agstrCtgryData(0,xIdx)), xIdx, xIdx2, agstrMasterData)%>
					<%End If %>
				</td>
			</tr>
		<%	Next %>
		</table>
		</div>
		<% '********* 詳細情報・データ部(End) ********* %>
		</td>
	</tr>
	<%End If%>
</table>
</div>
<%If Trim(CStr(Request("hidDispType"))) = "" Then%>
<input type="hidden" name="hidDispType"       id="hidDispType"       value="ALL">
<%Else%>
<input type="hidden" name="hidDispType"       id="hidDispType"       value="<%=Request("hidDispType")%>">
<%End If%>
<input type="hidden" name="hidGyosyaCd"       id="hidGyosyaCd"       value="<%=Request("hidGyosyaCd")%>">
<input type="hidden" name="hidMakerCd"        id="hidMakerCd"        value="<%=Request("hidMakerCd")%>">
<input type="hidden" name="hidMakerPrvCd"     id="hidMakerPrvCd"     value="<%=Request("hidMakerPrvCd")%>">
<input type="hidden" name="hidComItemCd"      id="hidComItemCd"      value="<%=Request("hidComItemCd")%>">
<input type="hidden" name="hidselYear"        id="hidselYear"        value="<%=Request("hidselYear")%>">
<input type="hidden" name="hidselMonth"       id="hidselMonth"       value="<%=Request("hidselMonth")%>">
<input type="hidden" name="hidselDate"        id="hidselDate"        value="<%=Request("hidselDate")%>">
<input type="hidden" name="hidOwnRegistFlg"   id="hidOwnRegistFlg"   value="<%=Request("hidOwnRegistFlg")%>">
<input type="hidden" name="hidLink_No"        id="hidLink_No"        value="">
<input type="hidden" name="hidPrivUpdDate"    id="hidPrivUpdDate"    value="<%=agstrPrivUpdDate%>">
<input type="hidden" name="hidPrivUpdSec"     id="hidPrivUpdSec"     value="<%=agstrPrivUpdSec%>">
<input type="hidden" name="hidNextUpdDate"    id="hidNextUpdDate"    value="<%=agstrNextUpdDate%>">
<input type="hidden" name="hidNextUpdSec"     id="hidNextUpdSec"     value="<%=agstrNextUpdSec%>">
<input type="hidden" name="hidNowUpdDate"     id="hidNowUpdDate"     value="<%=agstrNowUpdDate%>">
<input type="hidden" name="hidNowUpdSec"      id="hidNowUpdSec"      value="<%=agstrNowUpdSec%>">
<input type="hidden" name="hidBtnClick"       id="hidBtnClick"       value="">
<input type="hidden" name="hidRecordbtnClick" id="hidRecordbtnClick" value="">
<input type="hidden" name="hidSelMstCategory" id="hidSelMstCategory" value="<%=agstrMasterCtgryID%>">
<input type="hidden" name="hidflgSecretHin"   id="hidflgSecretHin"   value="<%=Request("hidflgSecretHin")%>">
<input type="hidden" name="hidflgSecretKak"   id="hidflgSecretKak"   value="<%=Request("hidflgSecretKak")%>">
</form>
</body>
</html>
<%
End Sub
%>


<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/5  Rev 9.11.4 新規作成  by 池松
'************************************************************************
	Dim apstrMsg	'ﾒｯｾｰｼﾞ

	Select Case apintMsgCd
		Case 0
			apstrMsg = "表示できるメニューがありません(管理者に問い合わせてください)"
		Case 14
			apstrMsg = "対象のデータが存在しません。"
		Case 99
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis" id="button1" name="button1">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>
<body onunload="asUnload();">
<form action="meisai.asp" name="frmMeisai" method="post" target="fraMeisai">
	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%" width="100%">
	<tr align="center">
		<td>
			<font color="red"><strong><%=apstrMsg%></strong></font>
		</td>
	</tr>
	</table>
	</center>
</form>
</body>
</html>
<% 
End sub

Sub afEditGazouSelectHTML()
'************************************************************************
'*  関数名　　: afEditGazouSelectHTML()
'*  機能概要　: 画像ﾃﾞｰﾀ区分表示部を作成する
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/04 Rev 9.11.04 新規作成  by 池松
'*　　　　　　: 2010/11/11 Rev 10.11.11 ﾏｽﾀﾃﾞｰﾀ(agstrMasterData)にG09～が入っているので、
'*　　　　　　　　　　　　　　　　　　　G09～処理を削除　by 神田
'*            : Rev 12.11.8  画像情報選択時にJavaScriptエラーが発生する事がある不具合を修正 by 田坂
'************************************************************************
	Dim xstrSel()
	Dim xIdx
	Dim xstrSelected()
	Dim xbolSelG09
	Dim xbolSelG10
	Dim xbolSelG99
	Dim xData()
	Dim xDataIndx
	Dim xDataChk
	Dim xDataNo
    Dim xExists_G09orG10orG99

	Redim xstrSel(UBound(agstrMasterData,2))
	Redim xstrSelected(UBound(agstrMasterData,2))
	
	'G09,G10,G99以外のデータを取得
    xExists_G09orG10orG99 = afChkExistGazouKbnData("G",xData)
	
	For xIdx=0 To UBound(agstrMasterData,2)
		xstrSelected(xIdx) = ""
		xstrSel(xIdx) = ""
	Next
		
	For xIdx=0 To UBound(agstrMasterData,2)
		If Not Request("selGazouKbn") = "" Then
			If CStr(Request("selGazouKbn")) = CStr(agstrMasterData(4,xIdx)) Then
				xstrSelected(xIdx) = "Selected"
				Exit For
			End If
		Else	
			xstrSelected(0) = "Selected"
			Exit For
		End If
	Next
	
%>
	<td colspan="2" class="tdData">&nbsp;&nbsp;
		<Select size="1" id="selGazouKbn" name="selGazouKbn" style="WIDTH: 270px" onChange="asjComboChangeKbn('Gazou');">
<%		For xIdx=0 To UBound(agstrMasterData,2)

			'初期値をｾｯﾄ
			xDataChk = False
			If xIdx = 0 Then
				xDataNo = 0
			Else
				xDataNo = Cint(Right(agstrMasterData(4,xIdx-1), 2))
			End If
			
			'M_FDB画像情報のﾃﾞｰﾀ分だけﾙｰﾌﾟ
            If xExists_G09orG10orG99 = True Then
			    For xDataIndx = 0 To Ubound(xData,2)
				    If Cint(Right(agstrMasterData(4,xIdx), 2)) > Cint(Right(xData(0,xDataIndx),2)) And Cint(Right(xData(0,xDataIndx),2)) > xDataNo Then%>
					    <option value="<%=xData(0,xDataIndx)%>" ><%=xData(0,xDataIndx)%></option>
<%					    xDataChk = True
				    End If
			    Next
            End If
%>
				<option value="<%=agstrMasterData(4,xIdx)%>" <%=xstrSelected(xIdx)%>><%=agstrMasterData(4,xIdx)%></option>
<%		Next
%>
		</Select>
	</td>
<%
End Sub			
%>

<%
Sub afEditGazouNoteHTML()
'************************************************************************
'*  関数名　　: afEditGazouNoteHTML()
'*  版数　　　: 001
'*  機能概要　: 画像ﾃﾞｰﾀ備考の表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 池松
'************************************************************************
	Dim xstrTblColor 
	Dim xstrDispStyle

	'変更項目のﾃｰﾌﾞﾙの背景色を変更する
	If agintRecExistFlg = 1 Then
		xstrTblColor = afEditDataColumnColor(agstrGazouData(1, 0), agstrRecGazouData(1, 0))
	Else
		xstrTblColor = "tdData"
	End If
	
	'表示状態によってｶﾗﾑの表示/非表示切替
	xstrDispStyle = afEditDataColumnDisp(xstrTblColor)
%>
<tr style="<% = xstrDispStyle%>">
	<td class="tdHeadSonota" style="width:<%=WIDTH_COLUMN1%>px;">&nbsp;&nbsp;
		<font class="font01">備考</font>
	</td>
	<td class=<%=xstrTblColor%> style="width:<%=WIDTH_COLUMN2%>px;">&nbsp;&nbsp;
		<%If agintRecExistFlg = 1 Then%>
			<%If Not isNull(agstrRecGazouData(1, 0)) Then%>
			<%= agstrRecGazouData(1, 0) %>
			<%Else%>
			&nbsp;
			<%End If%> 
		<%Else%>
		&nbsp;
		<%End If%>
	</td>
	<td class=<%=xstrTblColor%> style="width:<%=WIDTH_COLUMN3%>px;">&nbsp;&nbsp;
		<%If isNull(agstrGazouData(1, 0)) Then%>
		&nbsp;
		<%Else %>
		<%= agstrGazouData(1, 0) %>
		<%End If%>
	</td>
</tr>
<%
End Sub
%>

<%
Function afGetGazoData(xKind, xGazoKbn, xUpdDate)
'************************************************************************
'*  関数名　　: afGetGazoData() 
'*  版数　　　: 001
'*  機能概要　: 画像ﾃﾞｰﾀの取得&表示
'*  引数　　　: xKind :NOW:現在情報/RECORD:履歴情報  xGazoKbn:画像区分 xUpdDate:更新日時
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/04 Rev 9.11.4 新規作成  by 池松
'************************************************************************
	Dim xSql		'SQL
	Dim xstrTblName '検索対象ﾃｰﾌﾞﾙ
	Dim xstrClmName 'ｶﾗﾑ名(業者 or 企業)
	Dim xstrSelClm  '抽出ﾃﾞｰﾀｶﾗﾑ名
	Dim xResult		'検索結果
	Dim xTemp		'Temp
	Dim xStyle

	afGetGazoData = ""
	
	xStyle = " style='width:50px;background-color:tomato;color:white;font-size:10pt;'"
	
	Select Case xGazoKbn
		Case "G09"
			xstrTblName = "M_FDB商品情報_品質詳細"
			xstrSelClm = "製造工程図"
		Case "G10"
			xstrTblName = "M_FDB商品情報_品質詳細"
			xstrSelClm = "品質規格と管理基準"
		Case "G99"
			xstrTblName = "M_FDBASPIT使用期間"
			xstrSelClm = "添付ファイル, 添付ファイル備考"
		Case Else  
			xstrTblName = "M_FDB画像情報"
			xstrSelClm = "画像ファイル"
	End Select
	
	If apblnKigyoFlag Then
		xstrClmName = "企業CD"
		xstrTblName = xstrTblName & "_企業"
	Else
		xstrClmName = "業者CD"
	End If
	
	If xKind = "RECORD" Then
		xstrTblName = Replace(xstrTblName, "M_", "M_履歴_")
	End If
	
	'SQL生成
	xSql = "SELECT "
	xSql = xSql & xstrSelClm  
	xSql = xSql & " FROM " & xstrTblName
	xSql = xSql & " WHERE " & xstrClmName & "=" & Request("hidGyosyaCd") & " "
	xSql = xSql & " AND メーカーコード='" & Request("hidMakerCd") & "' "
	xSql = xSql & " AND メーカープライベートコード='" & Request("hidMakerPrvCd") & "' "
	xSql = xSql & " AND 共通商品コード='" & Request("hidComItemCd") & "'"
	If Not xGazoKbn = "G09" And Not xGazoKbn = "G10" And Not xGazoKbn = "G99" Then
		xSql = xSql & " AND 画像区分='" & xGazoKbn & "'"
	End If
	If xKind = "RECORD" Then
		xSql = xSql & " AND 変更日付='" & xUpdDate & "'"
	End If
	'SQL実行
	If xKind = "NOW" Then
 		xResult = cfMkArraySearchData(xSql,xTemp,agstrGazouData,false)
 	Else
 		xResult = cfMkArraySearchData(xSql,xTemp,agstrRecGazouData,false)
 	End If
	Select Case xResult
		Case SQL_NG		  '異常終了
			Call csOutputLogTxt(err.number, "afGetGazoData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf110")
			Call asDisplayMsg(99)
			Exit Function
		Case SQL_DATA_NONE 'データ無し
			afGetGazoData = "&nbsp;"
		Case SQL_SUCCESS  '成功
			Select Case xGazoKbn
				Case "G09", "G10", "G99"
					If xKind = "NOW" Then
						If isnull(agstrGazouData(0, 0)) Then	
							afGetGazoData = "&nbsp;"
						Else
							afGetGazoData = "<IMG SRC='images/tmp.gIf'>"
							afGetGazoData = afGetGazoData & "<br><br><input type=button name=btnGDL" & Request("selGazouKbn") & " value='D/L'" & xStyle & "onclick='asFileDL()' " & ");'>"
						End If
					Else
						If isnull(agstrRecGazouData(0, 0)) Then	
							afGetGazoData = "&nbsp;"
						Else
							afGetGazoData = "<IMG SRC='images/tmp.gIf'>"
							afGetGazoData = afGetGazoData & "<br><br><input type=button name=btnGDL" & Request("selGazouKbn") & " value='D/L'" & xStyle & "onclick='asFileDL()' " & ");'>"
						End If
					End If
				Case Else
					If xKind = "NOW" Then
						If isnull(agstrGazouData(0, 0)) Then	
						Else
							afGetGazoData = "<IMG SRC='fileout.asp?GyosyaCd=" & Request("hidGyosyaCd") & "&MakerCd=" & Request("hidMakerCd") & "&MakerPrvCd=" & Request("hidMakerPrvCd")& "&ComItemCd=" & Request("hidComItemCd") & "&GazouKbn=" & xGazoKbn & "&OwnFlg=" & Request("hidOwnRegistFlg") & "&ChangeDate=" & "' height='65px' onclick='asGazoPopup(0)' style='cursor:pointer'><br>"
						End If
					Else
						If isnull(agstrRecGazouData(0, 0)) Then	
						Else
							afGetGazoData = "<IMG SRC='fileout.asp?GyosyaCd=" & Request("hidGyosyaCd") & "&MakerCd=" & Request("hidMakerCd") & "&MakerPrvCd=" & Request("hidMakerPrvCd")& "&ComItemCd=" & Request("hidComItemCd") & "&GazouKbn=" & xGazoKbn & "&OwnFlg=" & Request("hidOwnRegistFlg") & "&ChangeDate=" & xUpdDate & "' height='65px' onclick=asGazoPopup(1); style='cursor:pointer'><br>"
						End If
					End If
			End Select
	End Select
End Function
%>

<%
Function afFileDL()
'************************************************************************
'*  関数名　　: afFileDL 
'*  版数　　　: 001
'*  機能概要　: ファイルのダウンロード
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/10 Rev 9.11.4 新規作成 by 池松
'************************************************************************
	Dim FileNm			'ダウンロード対象ファイル名
	Dim Buffer
	Dim FSO				'FileSystemObject
	Dim xSql
	Dim xTemp
	Dim xData()
	Dim baspobj
	Dim xFileName
	Dim byData
	Dim xTblName
	Dim xSession

	afFileDL = False
	
	If CStr(Request("selGazouKbn")) = "G99" Then
		If apblnKigyoFlag Then
			xTblName = " M_FDBASPIT使用期間_企業 "
			xSession = "企業CD=" & Request("hidGyosyaCd") & " "
		Else
			xTblName = " M_FDBASPIT使用期間 "
			xSession = "業者CD=" & Request("hidGyosyaCd") & " "
		End If
	Else
		If apblnKigyoFlag Then
			xTblName = " M_FDB商品情報_品質詳細_企業 "
			xSession = "企業CD=" & Request("hidGyosyaCd") & " "
		Else
			xTblName = " M_FDB商品情報_品質詳細 "
			xSession = "業者CD=" & Request("hidGyosyaCd") & " "
		End If
	End If
	
	'SQL生成
	If CStr(Request("selGazouKbn")) = "G09" Then
		xSql = "SELECT 製造工程図, [製造工程図_拡張子] FROM" & xTblName & "WHERE " & xSession
		xSql = xSql & "AND メーカーコード='" & Request("hidMakerCd") & "' "
		xSql = xSql & "AND メーカープライベートコード='" & Request("hidMakerPrvCd") & "' "
		xSql = xSql & "AND 共通商品コード='" & Request("hidComItemCd") & "'"
	ElseIf CStr(Request("selGazouKbn")) = "G10" Then
		xSql = "SELECT 品質規格と管理基準, [品質規格と管理基準_拡張子] FROM" & xTblName & "WHERE " & xSession
		xSql = xSql & "AND メーカーコード='" & Request("hidMakerCd") & "' "
		xSql = xSql & "AND メーカープライベートコード='" & Request("hidMakerPrvCd") & "' "
		xSql = xSql & "AND 共通商品コード='" & Request("hidComItemCd") & "'"
	ElseIf CStr(Request("selGazouKbn")) = "G99" Then
		xSql = "SELECT 添付ファイル, [添付ファイル_拡張子] FROM" & xTblName & "WHERE " & xSession
		xSql = xSql & "AND メーカーコード='" & Request("hidMakerCd") & "' "
		xSql = xSql & "AND メーカープライベートコード='" & Request("hidMakerPrvCd") & "' "
		xSql = xSql & "AND 共通商品コード='" & Request("hidComItemCd") & "'"
	End If
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xTemp,xData,false)
		Case SQL_NG
			Response.Write xSql
			Call asDisplayMsg(99)
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
			xFileName = Request("hidMakerCd") & Request("hidMakerPrvCd") & Request("hidCmItemCd") & Request("selGazouKbn") & "." & xData(1,0)
			Response.ContentType = "application/octet-stream;name=" & xFileName
			Response.Clear
			Response.AddHeader "Content-Disposition","attachment;filename=" & xFileName
			Set baspobj = Server.CreateObject("BASP21")
			Response.AddHeader "Content-Length", UBound(xData(0,0))+1
			Response.Flush
			Response.BinaryWrite(xData(0,0))
			Set baspobj=nothing
			Response.End
	End Select
			
	afFileDL = True
	
End Function
%>

<%
Function afEditDataColumnColor(xstrData1, xstrData2)
'************************************************************************
'*  関数名　　: afEditDataColumnColor
'*  版数　　　: 001
'*  機能概要　: ｶﾗﾑ色設定
'*  引数　　　: xIdx, xIdx2 : 項目INDEX 
'*            : xstrData1, xstrData2 : 比較対象データ配列
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/10 Rev 9.11.4 新規作成 by 池松
'************************************************************************
	
	'ｶﾗﾑの色設定
	afEditDataColumnColor = "tdData"
	
	If Not isNull(xstrData1) And Not isNull(xstrData2) Then
		If CStr(xstrData1) <> CStr(xstrData2) Then
			afEditDataColumnColor = "tdChgData"
		End If
	ElseIf isNull(xstrData1) And isNull(xstrData2) Then
		afEditDataColumnColor = "tdData"
	Else
		'片方がNULL,片方が空白の場合、色を変えない
		afEditDataColumnColor = "tdChgData"
		If isNull(xstrData1)  Then
			If CStr(xstrData2) = "" Then
				afEditDataColumnColor = "tdData"
			End If
		Else
			If CStr(xstrData1) = "" Then
				afEditDataColumnColor = "tdData"
			End If
		End If
	End If 

End Function
%>

<%
Function afEditDataColumnDisp(xstrColumnMode)
'************************************************************************
'*  関数名　　: afEditDataColumnDisp
'*  版数　　　: 001
'*  機能概要　: ｶﾗﾑ表示/非表示設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/10 Rev 9.11.4 新規作成 by 池松
'************************************************************************

	'表示状態によってｶﾗﾑの表示/非表示切替
	afEditDataColumnDisp = "display:"
	
	If Request("hidDispType") = "All" or Request("hidDispType") = "" Then
		afEditDataColumnDisp = "display:"
	Else
		If xstrColumnMode = "tdChgData" Then
			afEditDataColumnDisp = "display:"
		Else
			afEditDataColumnDisp = "display:none"
		End If
	End If
	
End Function
%>

<%
Function afChkExistGazouKbnData(xKbn,ByRef xResultData())
'************************************************************************
'*  関数名　　: afChkExistGazouKbnData(xKbn)
'*  版数　　　: 001
'*  機能概要　: G09, G10, G99 画像ﾃﾞｰﾀの存在ﾁｪｯｸ
'*  引数　　　: xKbn : 画像区分
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/12 Rev 8.11.20 新規作成  by 池松
'*　　　　　　: 2010/11/11 Rev 10.11.11 取得ﾃﾞｰﾀを戻り値に,取得項目は画像区分に変更　by 神田
'***********************************************************************
	Dim xstrTblName
	Dim xstrClmName
	Dim xTemp
	Dim xData()
	Dim xSql
	Dim xstrSelClm
	
	afChkExistGazouKbnData = False
	
	Select Case xKbn
		Case "G09"
			xstrTblName = "M_FDB商品情報_品質詳細"
			xstrSelClm = "製造工程図"
		Case "G10"
			xstrTblName = "M_FDB商品情報_品質詳細"
			xstrSelClm = "品質規格と管理基準"
		Case "G99"
			xstrTblName = "M_FDBASPIT使用期間"
			xstrSelClm = "添付ファイル"
		Case Else  
			xstrTblName = "M_FDB画像情報"
'			xstrSelClm = "画像ファイル"
			xstrSelClm = "画像区分"
	End Select
	If apblnKigyoFlag Then
		xstrClmName = "企業CD"
		xstrTblName = xstrTblName & "_企業"
	Else
		xstrClmName = "業者CD"
	End If
	
	'SQL生成
	xSql = "SELECT  " & xstrSelClm 
	xSql = xSql & " FROM " & xstrTblName
	xSql = xSql & " WHERE " & xstrClmName & "=" & Request("hidGyosyaCd") & " "
	xSql = xSql & " AND メーカーコード='" & Request("hidMakerCd") & "' "
	xSql = xSql & " AND メーカープライベートコード='" & Request("hidMakerPrvCd") & "' "
	xSql = xSql & " AND 共通商品コード='" & Request("hidComItemCd") & "'"
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xTemp,xResultData,false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetMstData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf110")
			Call asDisplayMsg(99)
			Exit Function
		Case SQL_DATA_NONE
			Exit Function
		Case SQL_SUCCESS
			If Not IsNull(xResultData(0,0)) Then
				afChkExistGazouKbnData = True
			End If
	End Select
	
End Function
%>


<%
Function afChkGazouDataChange(xGazouKbn, xUpdDate)
'************************************************************************
'*  関数名　　: afChkGazouDataChange
'*  版数　　　: 001
'*  機能概要　: 画像データの比較チェック(バイナリで比較)
'*  引数　　　: xGazouKbn : 画像区分 xUpdDate:更新日付
'*  戻り値　　: 無し
'*  備考　　　: 商品情報履歴照会
'*  更新履歴　: 2009/11/12 Rev 8.11.20 新規作成  by 池松
'***********************************************************************
	Dim xTemp
	Dim xData()
	Dim xSql
	Dim xstrClmName
	Dim xstrTblName
	
	'初期化
	afChkGazouDataChange = "tdData"

	xstrTblName = "M_FDB画像情報"
	If apblnKigyoFlag Then
		xstrClmName = "企業CD"
		xstrTblName = xstrTblName & "_企業"
	Else
		xstrClmName = "業者CD"
	End If

	xSql = "SELECT "
	xSql = xSql & "CASE WHEN "
	xSql = xSql & "isnull(( "
	xSql = xSql & "			SELECT 画像ファイル FROM " & xstrTblName & " "
	xSql = xSql & "         WHERE "
	xSql = xSql & "         メーカーコード = '" & Request("hidMakerCd") & "' " & "AND " 
	xSql = xSql & "         メーカープライベートコード = '" & Request("hidMakerPrvCd") & "' " & "AND "  
	xSql = xSql & "         共通商品コード = '" & Request("hidComItemCd") & "' " & "AND " 
	xSql = xSql & "         画像区分 = '" & xGazouKbn & "' " & ") "
	xSql = xSql & "        ,convert(varbinary, '')) "
	xSql = xSql & " = "
	xSql = xSql & "isnull(( "
	xSql = xSql & "			SELECT 画像ファイル FROM " & Replace(xstrTblName, "M_", "M_履歴_") & " "
	xSql = xSql & "         WHERE "
	xSql = xSql & "         メーカーコード = '" & Request("hidMakerCd") & "' " & "AND " 
	xSql = xSql & "         メーカープライベートコード = '" & Request("hidMakerPrvCd") & "' " & "AND "  
	xSql = xSql & "         共通商品コード = '" & Request("hidComItemCd") & "' " & "AND " 
	xSql = xSql & "         画像区分 = '" & xGazouKbn & "' " & "AND "
	xSql = xSql & "         変更日付 = '" & xUpdDate & "' " & ") "
	xSql = xSql & "        ,convert(varbinary, '')) "
	xSql = xSql & " Then 0 "
	xSql = xSql & " Else 1 "
	xSql = xSql & " End "
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xTemp,xData,false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afChkGazouDataChange(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf110")
			Exit Function
		Case SQL_DATA_NONE
			afChkGazouDataChange = "tdData"
			Exit Function
		Case SQL_SUCCESS
			If CStr(xData(0,0)) = "1" Then
				afChkGazouDataChange = "tdChgData"
			Else
				afChkGazouDataChange = "tdData"
			End If
	End Select
	
End Function
%>