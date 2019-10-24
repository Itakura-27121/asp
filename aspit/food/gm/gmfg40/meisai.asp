<%@ Language=VBScript %>
<% Option Explicit %>

<% 
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 企業店舗食材一覧を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/05/20 Ver 9.5.20 新規作成 by 鈴木
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="const.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

<SCRIPT Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//日付文字列の比較を行う(yyyy/mm/dd形式)
//戻値：-1:vComDate1の方が過去
//    ： 0:等しい
//    ： 1:vComDate1の方が未来
function afCompDateStr(vComDate1, vComDate2) {
	var i;
	for (i=0; i<3; i++) {
		if (parseInt(vComDate1.split("/")[i]) > parseInt(vComDate2.split("/")[i])) {
			return 1;
		} else if (parseInt(vComDate1.split("/")[i]) < parseInt(vComDate2.split("/")[i])) {
			return -1;
		}
	}
	return 0;
}

/*
 *  取扱終了日の『設定』、『クリア』押下時処理
 *  引数　　　: vHFlg        : 発注仕入処理フラグ(True:発注仕入、False:在庫)
 *      　　　: vObjBtnH     : ボタンオブジェクト(発注・仕入)
 *      　　　: vObjBtnZ     : ボタンオブジェクト(在庫)
 *      　　　: vObjDispH    : 表示オブジェクト(発注・仕入)
 *      　　　: vObjDispZ    : 表示オブジェクト(在庫)
 *      　　　: vObjDataSet  : 更新データセットオブジェクト
 *      　　　: vStrEndDateS : 取扱終了日(食材ﾏｽﾀ)
 *      　　　: vStrEndDateT : 取扱終了日(店舗仕入先ﾏｽﾀ)
 *  戻り値　　: 無し
 *  備考　　　:
 */
function afChangeEndDate(vHFlg, vObjBtnH, vObjBtnZ, vObjDispH, vObjDispZ, vObjDataSet, vStrEndDateS, vStrEndDateT) {
	var tenpoCd	 // 店舗CD
	var endDateH // 取扱終了日(発注・仕入)
	var endDateZ // 取扱終了日(在庫)
	var setDate  // 設定日
	// 現在の設定値を取得
	tenpoCd  = vObjDataSet.value.split(":")[0];
	endDateH = vObjDataSet.value.split(":")[1];
	endDateZ = vObjDataSet.value.split(":")[2];
	
	// ボタン表示に応じて処理を分岐
	if ((vHFlg == true) && (vObjBtnH.value == "設定")) {
		// ★『設定』押下時(発注・仕入)★
		// 日付妥当性チェック
		if (csFuncChkDate(frmMeisai.selSetYear, frmMeisai.selSetMonth, frmMeisai.selSetDay) == false) {
			frmMeisai.selSetYear.focus();
			return;
		}
		// 値をセット
		endDateH = frmMeisai.selSetYear.value + "/" + frmMeisai.selSetMonth.value + "/" + frmMeisai.selSetDay.value;
		// 日付の前後チェック
		if ((vStrEndDateS != "") && (afCompDateStr(endDateH, vStrEndDateS) == 1)) {
			alert("取扱終了日(食材ﾏｽﾀ)より未来の日付です");
			return;
		}
		if ((vStrEndDateT != "") && (afCompDateStr(endDateH, vStrEndDateT) == 1)) {
			alert("取扱終了日(店舗仕入先ﾏｽﾀ)より未来の日付です");
			return;
		}
		if ((<%=CON_ZAIKO_USE_FLG%> == 1) && (endDateZ != "") && (afCompDateStr(endDateH, endDateZ) == 1)) {
			if (confirm("取扱終了日(在庫)より未来の日付です。取扱終了日(在庫)も変更しますか?") == true) {
				endDateZ = endDateH;
			} else {
				return;
			}
		}
		// ボタン名称変更
		vObjBtnH.value = "クリア"
		
	} else if ((vHFlg == false) && (vObjBtnZ.value == "設定")) {
		// ★『設定』押下時(在庫)★
		// 日付妥当性チェック
		if (csFuncChkDate(frmMeisai.selSetYear, frmMeisai.selSetMonth, frmMeisai.selSetDay) == false) {
			frmMeisai.selSetYear.focus();
			return;
		}
		// 値をセット
		endDateZ = frmMeisai.selSetYear.value + "/" + frmMeisai.selSetMonth.value + "/" + frmMeisai.selSetDay.value;
		// 日付の前後チェック
		if ((vStrEndDateS != "") && (afCompDateStr(endDateZ, vStrEndDateS) == -1)) {
			alert("取扱終了日(食材ﾏｽﾀ)より過去の日付です");
			return;
		}
		if ((vStrEndDateT != "") && (afCompDateStr(endDateZ, vStrEndDateT) == -1)) {
			alert("取扱終了日(店舗仕入先ﾏｽﾀ)より過去の日付です");
			return;
		}
		if (endDateH == "") {
			// 発注・仕入の取扱終了日が未設定の場合
			if ((vStrEndDateS == "") && (vStrEndDateT == "")) {
				if (confirm("取扱終了日(発注・仕入)が設定されていません。取扱終了日(発注・仕入)も設定しますか?") == true) {
					endDateH = endDateZ;
				} else {
					return;
				}
			}
			if ((vStrEndDateS != "") || (vStrEndDateT != "")) {
				if (confirm("取扱終了日(発注・仕入)が設定されていません。取扱終了日(発注・仕入)に取扱終了日を設定しますか?") == true) {
					if (((vStrEndDateS == "") && (vStrEndDateT != "")) || ((vStrEndDateS != "") && (vStrEndDateT != "") && (afCompDateStr(vStrEndDateS, vStrEndDateT) == 1))) {
						endDateH = vStrEndDateT;
					} else {
						endDateH = vStrEndDateS;
					}
				} else {
					return;
				}
			}
		}
		if ((endDateH != "") && (afCompDateStr(endDateZ, endDateH) == -1)) {
			if (confirm("取扱終了日(発注・仕入)より過去の日付です。取扱終了日(発注・仕入)も変更しますか?") == true) {
				endDateH = endDateZ;
			} else {
				return;
			}
		}
		// ボタン名称変更
		vObjBtnZ.value = "クリア"
		vObjBtnH.value = "クリア"
		
	} else if ((vHFlg == true) && (vObjBtnH.value == "クリア")) {
		// ★『クリア』押下時(発注・仕入)★
		<%If CON_ZAIKO_USE_FLG = 1 Then%>
		if (endDateZ != "") {
			if (confirm("取扱終了日(在庫)が設定されています。取扱終了日(在庫)もクリアしますか?") == false) {
				return;
			}
		}
		endDateZ = "";
		vObjBtnZ.value = "設定";
		<%End If%>
		endDateH = "";
		vObjBtnH.value = "設定";
	} else if ((vHFlg == false) && (vObjBtnZ.value == "クリア")) {
		// ★『クリア』押下時(在庫)★
		endDateZ = "";
		vObjBtnZ.value = "設定";
		
	}
	
	// 新設定値をセット
	vObjDispH.innerHTML = endDateH;
	<%If CON_ZAIKO_USE_FLG = 1 Then%>
	vObjDispZ.innerHTML = endDateZ;
	<%End If%>
	vObjDataSet.value  = tenpoCd + ":" + endDateH + ":" + endDateZ;
}

<% Call csFuncChkDate%>

-->
</SCRIPT>
</HEAD>

<%	
	'■変数宣言
	Dim apintKigyoCd		'企業CD
	Dim apstrSakuseiDate	'作成日時
	Dim apintNumPerPage		'１ページの表示明細数
	Dim apintPage			'現在明細ページ
	Dim apintYear			'セレクトボックスの年
	Dim apintMonth			'セレクトボックスの月
	Dim apintDay			'セレクトボックスの日
	'明細データ
	Dim apstrMeisaiTbl()	'明細格納ﾃｰﾌﾞﾙ
	Dim apintMeisaiCnt		'明細件数

	'メイン
	Call Main
	
Sub Main()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'セッション値セット　
    apintKigyoCd = Session("wk_ComCD")	'企業CD
    
    'DB接続
	If cfConnectDatabase = False Then
		Exit Sub
	End If
	
	'フェーズ別処理
	Select Case CInt(Request("hidPhase"))
		Case 0	'★明細初期表示★
			'初期値設定
			apintPage        = 1
			apintYear        = CInt(Year(Now()))
			apintMonth       = CInt(Month(Now()))
			apintDay         = CInt(Day(Now()))
			apstrSakuseiDate = Format(Now(), "yyyy/mm/dd") & " " & Format(Now(), "hh:nn:ss")
			apintNumPerPage  = CInt(Request("selMeisaiNumPerPage"))
			'ワーク登録
			If Not afInsertWorkData() Then Exit Sub
			'ワークデータ取得
			If Not afGetWorkDataList() Then Exit Sub
			'明細表示HTML作成
			Call asEditHTML
			
		Case 1	'★明細ページ遷移★
			'引継値設定
			apintPage        = CInt(Request("hidPage"))
			apintYear        = CInt(Request("selSetYear"))
			apintMonth       = CInt(Request("selSetMonth"))
			apintDay         = CInt(Request("selSetDay"))
			apstrSakuseiDate = Request("hidSakuseiDate")
			apintNumPerPage  = Request("hidNumPerPage")
			'ワーク更新
			If Not afUpdateWorkData() Then Exit Sub
			'ワークデータ取得
			If Not afGetWorkDataList() Then Exit Sub
			'明細表示HTML作成
			Call asEditHTML
			
		Case 9	'★更新ボタン押下時★
			'引継値設定
			apstrSakuseiDate = Request("hidSakuseiDate")
			apintNumPerPage  = Request("hidNumPerPage")
			'ワーク更新
			If Not afUpdateWorkData() Then Exit Sub
			'マスタ更新
			If Not afInsertMasterData() Then Exit Sub
			'登録済み画面表示
			Call asMsgHTML("更新が終了しました")
			
	End Select
    
	'DBクローズ
	Call cfCloseDatabase 	
	
End Sub
%>

<%
Function afInsertWorkData()
'************************************************************************
'*  関数名　　: afInsertWorkData() 
'*  版数　　　: 001
'*  機能概要　: 明細データをワークに挿入する
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴  : 2009/05/20 Ver 9.5.20 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	Dim xstrBaseDay
	Dim xlngRecCnt
	
On Error Resume Next
	
	afInsertWorkData = False
	
	'基準日設定
	xstrBaseDay = request("selYear") & "/" & Right("00" & request("selMonth"), 2) & "/" & Right("00" & request("selDay"), 2)
	
	'キー重複防止のためワークデータ削除
	'SQL文作成
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WM_店舗別食材終了日設定"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSakuseiDate & "'"
	'SQL実行
	objConn.execute xSql,xlngRecCnt
	If Err.number <> 0 Then
		'エラー
		Call asMsgHTML("")
		Call csOutputLogTxt(err.number, "afInsertWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfg40")
		Exit Function
	End If
	
	'SQL文作成
	xSql = ""
	xSql = xSql & "INSERT INTO"
	xSql = xSql & "       WM_店舗別食材終了日設定"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 企業食材CD"
	xSql = xSql & "     , 取扱終了日_食材ﾏｽﾀ"
	xSql = xSql & "     , 取扱終了日_店舗仕入先ﾏｽﾀ"
	xSql = xSql & "     , 取扱終了日_発注仕入"
	xSql = xSql & "     , 取扱終了日_在庫) "
	xSql = xSql & "SELECT '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & apstrSakuseiDate & "'"
	xSql = xSql & "     ,  " & apintKigyoCd
	xSql = xSql & "     , VM_企業店舗食材.店舗CD"
	xSql = xSql & "     , VM_企業店舗食材.店舗名称"
	xSql = xSql & "     , VM_企業店舗食材.企業食材CD"
	xSql = xSql & "     , M_業者企業食材.取扱終了日"
	xSql = xSql & "     , M_店舗仕入先選択.取引終了日"
	xSql = xSql & "     , M_店舗別食材終了日設定.取扱終了日_発注仕入"
	xSql = xSql & "     , M_店舗別食材終了日設定.取扱終了日_在庫"
	'**********↓From句↓**********
	xSql = xSql & "  FROM VM_企業店舗食材"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON VM_企業店舗食材.企業CD = M_店舗.企業CD"
	xSql = xSql & "   AND VM_企業店舗食材.店舗CD = M_店舗.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_業態"
	xSql = xSql & "    ON M_店舗.企業CD = M_業態.企業CD"
	xSql = xSql & "   AND M_店舗.業態CD = M_業態.業態CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_地区"
	xSql = xSql & "    ON M_店舗.企業CD = M_地区.企業CD"
	xSql = xSql & "   AND M_店舗.地区CD = M_地区.地区CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗別食材終了日設定"
	xSql = xSql & "    ON VM_企業店舗食材.企業CD     = M_店舗別食材終了日設定.企業CD"
	xSql = xSql & "   AND VM_企業店舗食材.店舗CD     = M_店舗別食材終了日設定.店舗CD"
	xSql = xSql & "   AND VM_企業店舗食材.企業食材CD = M_店舗別食材終了日設定.企業食材CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_業者企業食材"
	xSql = xSql & "    ON VM_企業店舗食材.企業CD     = M_業者企業食材.企業CD"
	xSql = xSql & "   AND VM_企業店舗食材.企業食材CD = M_業者企業食材.企業食材CD"
	xSql = xSql & "   AND CASE WHEN VM_企業店舗食材.新仕入先開始日 <= '" & xstrBaseDay & "'"
	xSql = xSql & "            THEN VM_企業店舗食材.新仕入先CD"
	xSql = xSql & "            ELSE VM_企業店舗食材.仕入先CD"
	xSql = xSql & "        END = M_業者企業食材.業者CD"
	xSql = xSql & "   AND CASE WHEN VM_企業店舗食材.新仕入先開始日 <= '" & xstrBaseDay & "'"
	xSql = xSql & "            THEN VM_企業店舗食材.新業者食材CD"
	xSql = xSql & "            ELSE VM_企業店舗食材.業者食材CD"
	xSql = xSql & "        END = M_業者企業食材.業者食材CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗仕入先選択"
	xSql = xSql & "    ON VM_企業店舗食材.企業CD     = M_店舗仕入先選択.企業CD"
	xSql = xSql & "   AND VM_企業店舗食材.店舗CD     = M_店舗仕入先選択.店舗CD"
	xSql = xSql & "   AND CASE WHEN VM_企業店舗食材.新仕入先開始日 <= '" & xstrBaseDay & "'"
	xSql = xSql & "            THEN VM_企業店舗食材.新仕入先CD"
	xSql = xSql & "            ELSE VM_企業店舗食材.仕入先CD"
	xSql = xSql & "        END = M_店舗仕入先選択.仕入先CD"
	'**********↓Where句↓**********
	xSql = xSql & " WHERE VM_企業店舗食材.企業CD     = " & apintKigyoCd
	xSql = xSql & "   AND VM_企業店舗食材.企業食材CD = '" & request("hidShokuzaiCd") & "'"
	xSql = xSql & "   AND CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "            THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111)"
	xSql = xSql & "            ELSE '9999/99/99'"
	xSql = xSql & "        END >= '" & xstrBaseDay & "'"
	'業態CD
	If (Trim(request("selGyotaiList")) <> "") And (InStr(request("selGyotaiList"),"NOSELECT") = 0) Then
		'選択項目が存在する、かつ『選択無し』が選択されていない場合
		xSql = xSql & "   AND M_業態.業態CD IN (" & Trim(request("selGyotaiList")) & ")"
	End If
	'地区CD
	If (Trim(request("selAreaList")) <> "") And (InStr(request("selAreaList"),"NOSELECT") = 0) Then
		'選択項目が存在する、かつ『選択無し』が選択されていない場合
		xSql = xSql & "   AND M_地区.地区CD IN (" & Trim(request("selAreaList")) & ")"
	End If
	'店舗CD(From)
	If (Trim(request("txtTenpoCDFrom")) <> "") Then
		xSql = xSql & "   AND VM_企業店舗食材.店舗CD >= " & Trim(request("txtTenpoCDFrom"))
	End If
	'店舗CD(To)
	If (Trim(request("txtTenpoCDTo")) <> "") Then
		xSql = xSql & "   AND VM_企業店舗食材.店舗CD <= " & Trim(request("txtTenpoCDTo"))
	End If
	'店舗名称
	If (Trim(request("txtTenpoName")) <> "") Then
		xSql = xSql & "   AND VM_企業店舗食材.店舗名称 LIKE '%" & Trim(request("txtTenpoName")) & "%'"
	End If
	'FC区分
	If (Trim(request("rdoFCKbn")) = "0") Then
		'『直営』の場合
		xSql = xSql & "   AND (    M_店舗.FCｵｰﾅｰ企業CD = 0"
		xSql = xSql & "        AND M_店舗.FCｻﾞｰ企業CD  = 0)"
	End If
	If (Trim(request("rdoFCKbn")) = "1") Then
		'『FC』の場合
		xSql = xSql & "   AND (   M_店舗.FCｵｰﾅｰ企業CD <> 0"
		xSql = xSql & "        OR M_店舗.FCｻﾞｰ企業CD  <> 0)"
	End If
	'検索区分・取扱区分
	If (Trim(request("chkSrcKbnH")) = "on") Then
		'『発注・仕入』ﾁｪｯｸONの場合
		If (Trim(request("rdoUseKbn")) = "0") Then
			'『使用中』の場合
			xSql = xSql & "   AND CASE WHEN VM_企業店舗食材.新仕入先開始日 <= '" & xstrBaseDay & "'"
			xSql = xSql & "            THEN VM_企業店舗食材.新取扱終了日"
			xSql = xSql & "            ELSE VM_企業店舗食材.取扱終了日"
			xSql = xSql & "        END > '" & xstrBaseDay & "'"
		End If
		If (Trim(request("rdoUseKbn")) = "1") Then
			'『終了分』の場合
			xSql = xSql & "   AND CASE WHEN VM_企業店舗食材.新仕入先開始日 <= '" & xstrBaseDay & "'"
			xSql = xSql & "            THEN VM_企業店舗食材.新取扱終了日"
			xSql = xSql & "            ELSE VM_企業店舗食材.取扱終了日"
			xSql = xSql & "        END <= '" & xstrBaseDay & "'"
		End If
	End If
	If (Trim(request("chkSrcKbnZ")) = "on") Then
		'『在庫』ﾁｪｯｸONの場合
		If (Trim(request("rdoUseKbn")) = "0") Then
			'『使用中』の場合
			xSql = xSql & "   AND M_店舗別食材終了日設定.取扱終了日_在庫 > '" & xstrBaseDay & "'"
		End If
		If (Trim(request("rdoUseKbn")) = "1") Then
			'『終了分』の場合
			xSql = xSql & "   AND M_店舗別食材終了日設定.取扱終了日_在庫 <= '" & xstrBaseDay & "'"
		End If
	End If
	
	'SQL実行
	objConn.execute xSql,xlngRecCnt
	If Err.number <> 0 Then
		'エラー
		Call asMsgHTML("")
		Call csOutputLogTxt(err.number, "afInsertWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfg40")
		Exit Function
	End If
	
	afInsertWorkData = True

End Function
%>

<%
Function afUpdateWorkData()
'************************************************************************
'*  関数名　　: afUpdateWorkData() 
'*  版数　　　: 001
'*  機能概要　: 明細ワークデータを更新する
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴  : 2009/05/20 Ver 9.5.20 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xlngRecCnt
	
On Error Resume Next
	
	afUpdateWorkData = False
	
	'前画面で入力した取扱終了日で店舗ごとにワークを更新
	For xIdx = 0 To apintNumPerPage - 1
		If request("hidEndDay_" & xIdx) <> "" Then
			'SQL文作成
			xSql = ""
			xSql = xSql & "UPDATE WM_店舗別食材終了日設定"
			xSql = xSql & "   SET 取扱終了日_発注仕入 = '" & split(request("hidEndDay_" & xIdx),":")(1) & "'"
			xSql = xSql & "     , 取扱終了日_在庫     = '" & split(request("hidEndDay_" & xIdx),":")(2) & "'"
			xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "   AND 作成日時  = '" & apstrSakuseiDate & "'"
			xSql = xSql & "   AND 店舗CD    =  " & split(request("hidEndDay_" & xIdx),":")(0)
			'SQL実行
			objConn.execute xSql,xlngRecCnt
			If Err.number <> 0 Then
				'エラー
				Call asMsgHTML("")
				Call csOutputLogTxt(err.number, "afUpdateWorkData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfg40")
				Exit Function
			End If
		End If
	Next
	
	afUpdateWorkData = True

End Function
%>

<%
Function afGetWorkDataList()
'************************************************************************
'*  関数名　　: afGetWorkDataList() 
'*  版数　　　: 001
'*  機能概要　: 明細一覧データを取得する
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴  : 2009/05/20 Ver 9.5.20 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	
On Error Resume Next
	
	afGetWorkDataList = False
	
	'SQL文作成
	xSql = ""
	xSql = xSql & "SELECT 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , CASE WHEN 取扱終了日_食材ﾏｽﾀ <> '9999/99/99'"
	xSql = xSql & "            THEN 取扱終了日_食材ﾏｽﾀ"
	xSql = xSql & "            ELSE '' END"
	xSql = xSql & "     , CASE WHEN 取扱終了日_店舗仕入先ﾏｽﾀ <> '9999/99/99'"
	xSql = xSql & "            THEN 取扱終了日_店舗仕入先ﾏｽﾀ"
	xSql = xSql & "            ELSE '' END"
	xSql = xSql & "     , CASE WHEN 取扱終了日_発注仕入 <> '9999/99/99'"
	xSql = xSql & "            THEN 取扱終了日_発注仕入"
	xSql = xSql & "            ELSE '' END"
	xSql = xSql & "     , CASE WHEN 取扱終了日_在庫 <> '9999/99/99'"
	xSql = xSql & "            THEN 取扱終了日_在庫"
	xSql = xSql & "            ELSE '' END"
	xSql = xSql & "  FROM WM_店舗別食材終了日設定"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSakuseiDate & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       店舗CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintMeisaiCnt, apstrMeisaiTbl, False)
		Case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
			Call asMsgHTML("検索対象データがありませんでした")
			Exit Function
		Case SQL_NG
			'エラー
			Call asMsgHTML("")
			Call csOutputLogTxt(err.number, "afGetWorkDataList(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfg40")
			Exit Function
	End Select
	
	afGetWorkDataList = True

End Function
%>

<%
Function afInsertMasterData()
'************************************************************************
'*  関数名　　: afInsertMasterData() 
'*  版数　　　: 001
'*  機能概要　: マスタにデータを登録する
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴  : 2009/05/20 Ver 9.5.20 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xlngRecCnt
	
On Error Resume Next
	
	afInsertMasterData = False
	
	'トランザクション開始
	objConn.BeginTrans
	
	'ワークに登録されているデータと同じキーを持つマスタのデータを削除
	'SQL文作成
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM M_店舗別食材終了日設定"
	xSql = xSql & "  FROM M_店舗別食材終了日設定"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       WM_店舗別食材終了日設定"
	xSql = xSql & "    ON M_店舗別食材終了日設定.企業CD = WM_店舗別食材終了日設定.企業CD"
	xSql = xSql & "   AND M_店舗別食材終了日設定.店舗CD = WM_店舗別食材終了日設定.店舗CD"
	xSql = xSql & "   AND M_店舗別食材終了日設定.企業食材CD = WM_店舗別食材終了日設定.企業食材CD"
	xSql = xSql & " WHERE WM_店舗別食材終了日設定.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND WM_店舗別食材終了日設定.作成日時  = '" & apstrSakuseiDate & "'"
	xSql = xSql & "   AND WM_店舗別食材終了日設定.企業CD Is Not Null"
	'SQL実行
	objConn.execute xSql,xlngRecCnt
	If Err.number = 0 Then
		'実行成功 → L_ﾛｸﾞ登録
		Call csInsLog(0, xSql, xlngRecCnt, Err.number, Err.description, False)
	Else
		'エラー
		objConn.RollbackTrans	'ロールバック
		Call asMsgHTML("")
		Call csOutputLogTxt(err.number, "afInsertMasterData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfg40")
		Exit Function
	End If
	
	'ワークデータをマスタに挿入
	'SQL文作成
	xSql = ""
	xSql = xSql & "INSERT INTO"
	xSql = xSql & "       M_店舗別食材終了日設定"
	xSql = xSql & "     ( 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 企業食材CD"
	xSql = xSql & "     , 取扱終了日_発注仕入"
	xSql = xSql & "     , 取扱終了日_在庫"
	xSql = xSql & "     , ﾕｰｻﾞID"
	xSql = xSql & "     , 更新日付 ) "
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 企業食材CD"
	xSql = xSql & "     , CASE WHEN 取扱終了日_発注仕入 Is Not Null AND 取扱終了日_発注仕入 <> ''"
	xSql = xSql & "		       THEN 取扱終了日_発注仕入"
	xSql = xSql & "		       ELSE '9999/99/99' END"
	xSql = xSql & "     , CASE WHEN 取扱終了日_在庫 Is Not Null AND 取扱終了日_在庫 <> ''"
	xSql = xSql & "		       THEN 取扱終了日_在庫"
	xSql = xSql & "		       ELSE '9999/99/99' END"
	xSql = xSql & "     , '" & Session("LogonID") & "'"
	xSql = xSql & "     , '" & Format(Now(),"yyyy/mm/dd") & " " & Format(Now(),"hh:nn:ss") & "'"
	xSql = xSql & "  FROM WM_店舗別食材終了日設定"
	xSql = xSql & " WHERE WM_店舗別食材終了日設定.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND WM_店舗別食材終了日設定.作成日時  = '" & apstrSakuseiDate & "'"
	'SQL実行
	objConn.execute xSql,xlngRecCnt
	If Err.number = 0 Then
		'実行成功 → L_ﾛｸﾞ登録
		Call csInsLog(0, xSql, xlngRecCnt, Err.number, Err.description, False)
	Else
		'エラー
		objConn.RollbackTrans	'ロールバック
		Call asMsgHTML("")
		Call csOutputLogTxt(err.number, "afInsertMasterData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfg40")
		Exit Function
	End If
	
	'コミット
	objConn.CommitTrans
	
	afInsertMasterData = True

End Function
%>


<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/05/20 Ver 9.5.20 新規作成 by 鈴木
'************************************************************************
	Dim xIdx	
	Dim xMailSend
	Dim xStrBtn
	'明細件数から総ページ数を求める
	Dim xPageNum
	xPageNum = Fix((apintMeisaiCnt-1) / apintNumPerPage) + 1
%>
<BODY onload="parent.fraCommand.asSetBtnEnabled(true);">

<FORM action="meisai.asp" method="post" name="frmMeisai" target="_self">
	<%'******* 『更新』ボタン *******%>
	<BR>
	<TABLE width="900px" align="center" border="0" cellspacing="0" cellpadding="0">
		<TR>
			<TD width="100%" align="right"><INPUT type="button" style="width:95px;" value="更新" onclick="frmMeisai.hidPhase.value=9;frmMeisai.submit();"></TD>
		</TR>
	</TABLE>
	<BR>
	<TABLE width="900px" align="center" border="0" cellspacing="0" cellpadding="0">
		<TR>
			<%'******* 『前のデータ』ボタン *******%>
			<TD width="8%" align="right">
			<%If apintPage <> 1 Then%>
				<%'現在ページが最初のページ以外の場合、『前へ』ボタンを表示%>
				<INPUT style="width:65px;" type="button" name="btnMeisaiPrev" value="前の<%=apintNumPerPage%>件" onclick="frmMeisai.hidPage.value=(<%=apintPage-1%>);frmMeisai.submit();">
			<%End If%>
			</TD>
			<%'******* ページ選択 *******%>
			<TD width="30%">
				<TABLE width="100%" border="1" cellspacing="1" cellpadding="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align="center">
					<TR class="tdHead" align="center">
						<TD nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
							<FONT color="white">
								件数：<%=apintMeisaiCnt%>件（
								<SELECT name="selMeisaiPage" onchange="frmMeisai.hidPage.value=this.value;frmMeisai.submit();">
								<%For xIdx = 1 To xPageNum%>
									<OPTION value="<%=xIdx%>"<%If xIdx = apintPage Then Response.Write(" selected")%>><%=xIdx%></OPTION>
								<%Next%>
								</SELECT>
								/ <%=xPageNum%>ページ）
							</FONT>
						</TD>
					</TR>
				</TABLE>
			</TD>
			<%'******* 『次のデータ』ボタン *******%>
			<TD width="8%" align="left">
			<%If apintPage <> xPageNum Then%>
				<%'現在ページが最後のページ以外の場合、『次へ』ボタンを表示%>
				<%If apintPage = (xPageNum - 1) Then%>
				<INPUT style="width:65px;" type="button" name="btnMeisaiNext" value="次の<%=apintMeisaiCnt Mod apintNumPerPage%>件" onclick="frmMeisai.hidPage.value=(<%=apintPage+1%>);frmMeisai.submit();">
				<%Else%>
				<INPUT style="width:65px;" type="button" name="btnMeisaiNext" value="次の<%=apintNumPerPage%>件" onclick="frmMeisai.hidPage.value=(<%=apintPage+1%>);frmMeisai.submit();">
				<%End If%>
			<%End If%>
			</TD>
			<%'******* 年月日セレクト *******%>
			<TD width="54%" align="right">
				<SELECT name="selSetYear">
				<%For xIdx = CInt(Year(Now()))-2 To CInt(Year(Now()))+2%>
					<OPTION value="<%=xIdx%>"<%If xIdx = apintYear Then Response.Write(" selected")%>><%=xIdx%></OPTION>
				<%Next%>
				</SELECT>年
				<SELECT name="selSetMonth">
				<%For xIdx = 1 To 12%>
					<OPTION value="<%=Right("00" & xIdx, 2)%>"<%If xIdx = apintMonth Then Response.Write(" selected")%>><%=xIdx%></OPTION>
				<%Next%>
				</SELECT>月
				<SELECT name="selSetDay">
				<%For xIdx = 1 To 31%>
					<OPTION value="<%=Right("00" & xIdx, 2)%>"<%If xIdx = apintDay Then Response.Write(" selected")%>><%=xIdx%></OPTION>
				<%Next%>
				</SELECT>日
			</TD>
		</TR>
	</TABLE>
	<TABLE width="900px" border="1" cellspacing="1" cellpadding="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align="center">
		<%'******* 項目タイトル *******%>
		<TR class="tdHead" align="center">
			<TD nowrap width="8%"  bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">コード</FONT></TD>
			<%If CON_ZAIKO_USE_FLG = 1 Then%>
			<TD nowrap width="20%" bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">店舗名称</FONT></TD>
			<%Else%>
			<TD nowrap width="38%" bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">店舗名称</FONT></TD>
			<%End If%>
			<TD nowrap width="18%" bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">取扱終了日(食材ﾏｽﾀ)</FONT></TD>
			<TD nowrap width="18%" bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">取扱終了日(店舗仕入先ﾏｽﾀ)</FONT></TD>
			<TD nowrap width="18%" bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">取扱終了日(発注・仕入)</FONT></TD>
			<%If CON_ZAIKO_USE_FLG = 1 Then  '在庫使用ﾌﾗｸﾞが立っている場合のみ表示%>
			<TD nowrap width="18%" bgcolor="<% = MASTER_TABLE_TITLE %>"><FONT color="white">取扱終了日(在庫)</FONT></TD>
			<%End If%>
		</TR>
		<%'******* 明細一覧 *******%>
		<%For xIdx = (apintNumPerPage * (apintPage - 1)) To ((apintNumPerPage * apintPage) - 1)%>
			<%If xIdx >= apintMeisaiCnt Then Exit For  '明細の最後まで達したらループを抜ける%>
		<TR>
			<TD nowrap align="right"  bgcolor="<% = MASTER_TABLE_FIELD %>"><%=apstrMeisaiTbl(0,xIdx)%></TD>
			<TD nowrap align="left"   bgcolor="<% = MASTER_TABLE_FIELD %>"><%=apstrMeisaiTbl(1,xIdx)%>&nbsp;</TD>
			<TD nowrap align="center" bgcolor="<% = MASTER_TABLE_FIELD %>"><%=apstrMeisaiTbl(2,xIdx)%>&nbsp;</TD>
			<TD nowrap align="center" bgcolor="<% = MASTER_TABLE_FIELD %>"><%=apstrMeisaiTbl(3,xIdx)%>&nbsp;</TD>
			<%'取扱終了日(発注・仕入)%>
			<TD nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<%
				If Trim(apstrMeisaiTbl(4,xIdx)) <> "" Then
					xStrBtn = "クリア"
				Else
					xStrBtn = "設定"
				End If
				%>
				<%If CON_ZAIKO_USE_FLG = 1 Then%>
				<INPUT style="width:50px;" type="button" name="btnSetH_<%=xIdx%>" value="<%=xStrBtn%>" onclick="afChangeEndDate(true, this, btnSetZ_<%=xIdx%>, divEndDayH_<%=xIdx%>, divEndDayZ_<%=xIdx%>, hidEndDay_<%=xIdx Mod apintNumPerPage%>, '<%=apstrMeisaiTbl(2,xIdx)%>', '<%=apstrMeisaiTbl(3,xIdx)%>');">
				<%Else%>
				<INPUT style="width:50px;" type="button" name="btnSetH_<%=xIdx%>" value="<%=xStrBtn%>" onclick="afChangeEndDate(true, this, null, divEndDayH_<%=xIdx%>, null, hidEndDay_<%=xIdx Mod apintNumPerPage%>, '<%=apstrMeisaiTbl(2,xIdx)%>', '<%=apstrMeisaiTbl(3,xIdx)%>');">
				<%End If%>
				<SPAN style="margin-left:16px" id="divEndDayH_<%=xIdx%>" align="center"><%=apstrMeisaiTbl(4,xIdx)%></SPAN>
			</TD>
			<%'取扱終了日(在庫)%>
			<%If CON_ZAIKO_USE_FLG = 1 Then%>
			<TD nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<%
				If Trim(apstrMeisaiTbl(5,xIdx)) <> "" Then
					xStrBtn = "クリア"
				Else
					xStrBtn = "設定"
				End If
				%>
				<INPUT style="width:50px;" type="button" name="btnSetZ_<%=xIdx%>" value="<%=xStrBtn%>" onclick="afChangeEndDate(false, btnSetH_<%=xIdx%>, this, divEndDayH_<%=xIdx%>, divEndDayZ_<%=xIdx%>, hidEndDay_<%=xIdx Mod apintNumPerPage%>, '<%=apstrMeisaiTbl(2,xIdx)%>', '<%=apstrMeisaiTbl(3,xIdx)%>');">
				<SPAN style="margin-left:16px" id="divEndDayZ_<%=xIdx%>" align="center"><%=apstrMeisaiTbl(5,xIdx)%></SPAN>
			</TD>
			<%End If%>
		</TR>
		<%'ワーク更新用データ%>
		<INPUT type="hidden" name="hidEndDay_<%=xIdx Mod apintNumPerPage%>" value="<%=apstrMeisaiTbl(0,xIdx)%>:<%=apstrMeisaiTbl(4,xIdx)%>:<%=apstrMeisaiTbl(5,xIdx)%>">
		<%Next%>
	</TABLE>
	<%'******* hidden項目 *******%>
	<INPUT type="hidden" name="hidPhase"       value="1">
	<INPUT type="hidden" name="hidPage"        value="<%=apintPage%>">
	<INPUT type="hidden" name="hidSakuseiDate" value="<%=apstrSakuseiDate%>">
	<INPUT type="hidden" name="hidNumPerPage"  value="<%=apintNumPerPage%>">
	
</FORM>
</BODY>
<%
End Sub
%>


<% 
Sub asMsgHTML(pMsg)
'************************************************************************
'*  関数名　　: asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージ表示HTML文作成
'*  引数　　　: 表示メッセージ文字列
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/05/20 Ver 9.5.20 新規作成 by 鈴木
'************************************************************************
	If pMsg = "" Then
		pMsg = "データベースエラー(管理者に問い合わせてください)"
	End If
%>
<BODY onload="parent.fraCommand.asSetBtnEnabled(true);">

<TABLE border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<TR align="center">
	<TD nowrap align="center">
		<FONT color="red"><B><%=pMsg%></B></FONT>
		<INPUT type="hidden" name="hidErr" value="<%=err.Description%>">
	</TD>
</TR>
</TABLE>

</BODY>
</HTML>
<%	
End Sub
%>
