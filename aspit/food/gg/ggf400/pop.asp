<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名　: pop.asp
'*  版数　　　　: 001
'*  機能概要　　: ﾎﾟｯﾌﾟｱｯﾌﾟ画面を表示
'*  備考　　　　:
'*  更新履歴　　: 2011/05/27 Ver 001 版数を001とする by 神田
'*  更新履歴　　: Rev 11.11.1 帳残調整バグ修正 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>食材入出庫入力</title>
<link rel="StyleSheet" type="text/css" href="<%= P_CON_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//引当数入力ﾁｪｯｸ
function afChkHikiate(vSumCount){

var jIdx;
var jCountSum = 0;
var jDispRironChk = true;
var jNewRironChk  = true;
//新規引当内容
var jSelIdx;
var jLotNo;
var jShoumi;
//計算用変数
var jRiron;
var jCountEnd;
var jCountBegin;


	/* 引当済ﾃﾞｰﾀﾁｪｯｸ */
	if (document.frmInputPop.txtPopDispCount.length > 0){
	//複数ﾚｺｰﾄﾞの場合
		for (jIdx=0; jIdx<document.frmInputPop.hidDispRironCount.length; jIdx++){
			//全角→半角
			csFuncToHankaku(document.frmInputPop.txtPopDispCount[jIdx]);
			//数値ﾁｪｯｸ
			if (csFuncIsNumeric(document.frmInputPop.txtPopDispCount[jIdx])==false){return false};
			//桁数ﾁｪｯｸ
			if (csFuncIsNumeric2(document.frmInputPop.txtPopDispCount[jIdx],6,3)==false){return false};
			//理論残ﾁｪｯｸ
			if (document.frmInputPop.txtPopDispCount[jIdx].value == ''){
				//入力されていない場合は0を入力
				document.frmInputPop.txtPopDispCount[jIdx].value = 0
			}
			jRiron      = document.frmInputPop.hidDispRironCount[jIdx].value * 1000
			jCountBegin = document.frmInputPop.hidPopDispCountBegin[jIdx].value * 1000
			jCountEnd   = document.frmInputPop.txtPopDispCount[jIdx].value * 1000
			if ((jRiron - (jCountEnd - jCountBegin)) / 1000 < 0){
				//理論残 - (変更後 - 変更前) < 0 のとき、理論残を切ってしまう。
				jDispRironChk = false;
			}
			//数量合計値
			jCountSum = ((jCountSum * 1000) + (document.frmInputPop.txtPopDispCount[jIdx].value * 1000)) / 1000;
		}
	}else{
	//一ﾚｺｰﾄﾞの場合
		//全角→半角
		csFuncToHankaku(document.frmInputPop.txtPopDispCount);
		//数値ﾁｪｯｸ
		if (csFuncIsNumeric(document.frmInputPop.txtPopDispCount)==false){return false};
		//桁数ﾁｪｯｸ
		if (csFuncIsNumeric2(document.frmInputPop.txtPopDispCount,6,3)==false){return false};
		//理論残ﾁｪｯｸ
		if (document.frmInputPop.txtPopDispCount.value == ''){
			//入力されていない場合は0を入力
			document.frmInputPop.txtPopDispCount.value = 0
		}
		jRiron      = document.frmInputPop.hidDispRironCount.value * 1000
		jCountBegin = document.frmInputPop.hidPopDispCountBegin.value * 1000
		jCountEnd   = document.frmInputPop.txtPopDispCount.value * 1000
		if ((jRiron - (jCountEnd - jCountBegin)) / 1000 < 0){
			//理論残 - (変更後 - 変更前) < 0 のとき、理論残を切ってしまう。
			jDispRironChk = false;
		}
		//数量合計値
		jCountSum = ((jCountSum * 1000) + (document.frmInputPop.txtPopDispCount.value * 1000)) / 1000;
	}
	
	/* 新規引当ﾃﾞｰﾀﾁｪｯｸ */
	if (document.frmInputPop.txtPopNewCount){
		//全角→半角
		csFuncToHankaku(document.frmInputPop.txtPopNewCount);
		//数値ﾁｪｯｸ
		if (csFuncIsNumeric(document.frmInputPop.txtPopNewCount)==false){return false};
		//桁数ﾁｪｯｸ
		if (csFuncIsNumeric2(document.frmInputPop.txtPopNewCount,6,3)==false){return false};
		//選択されたﾛｯﾄ番号・賞味期限・理論残を取得
		if (document.frmInputPop.hidNewRironCount.length > 0){
			//selectbox option値が複数
			jSelIdx   = document.frmInputPop.selLotShoumikigen.selectedIndex;
			jLotNo    = document.frmInputPop.hidSelLot[jSelIdx].value
			jShoumi   = document.frmInputPop.hidSelShoumi[jSelIdx].value
			jRiron    = document.frmInputPop.hidNewRironCount[jSelIdx].value * 1000
			jCountEnd = document.frmInputPop.txtPopNewCount.value * 1000
		}else{
			//selectbox option値が一つ
			jLotNo    = document.frmInputPop.hidSelLot.value
			jShoumi   = document.frmInputPop.hidSelShoumi.value
			jRiron    = document.frmInputPop.hidNewRironCount.value * 1000
			jCountEnd = document.frmInputPop.txtPopNewCount.value * 1000
		}
		//理論残ﾁｪｯｸ
		if (document.frmInputPop.txtPopNewCount.value != ''){
			if ((jRiron - jCountEnd) / 1000 < 0){
				jNewRironChk = false;
			}
			//数量合計値
			jCountSum = ((jCountSum * 1000) + (document.frmInputPop.txtPopNewCount.value * 1000)) / 1000;
		}
		//登録用ﾛｯﾄ番号・賞味期限を設定
		document.frmInputPop.hidTourokuLot.value    = jLotNo;
		document.frmInputPop.hidTourokuShoumi.value = jShoumi;
	}

	//合計数ﾁｪｯｸ
	if (vSumCount * 1000 != jCountSum * 1000){
		alert('数量の合計値が引当数量と異なります。\n数量の合計値が ' + vSumCount + ' になるように入力してください');
		return false;
	}
	
	//理論残警告ﾒｯｾｰｼﾞ表示
	if (jDispRironChk==false){
		if (confirm('引当済の数量に、理論残を越える数値が入力されています。\n登録処理を続行しますか？')==false){return false;}
	}
	if (jNewRironChk==false){
		if (confirm('新規引当の数量に、理論残を越える数値が入力されています。\n登録処理を続行しますか？')==false){return false;}
	}
	
	return true;
}

<%
	Call csFuncToHankaku
	Call csFuncIsNumeric
	Call csFuncIsNumeric2
%>

//-->
</script>
</head>
<%
Dim aplngLoginCd		'ﾛｸﾞｲﾝ企業(仕入先)CD
Dim aplngBrcCd			'ﾛｸﾞｲﾝ営業所(店舗)CD
'明細部からの引継項目
Dim apstrShoumikigen	'(検索)賞味期限
Dim apstrLotNoFrom		'(検索)ﾛｯﾄ番号From
Dim apstrLotNoTo		'(検索)ﾛｯﾄ番号To
Dim apintNyuryokuKbn	'入力区分
Dim apstrSessionID		'SESSIONID
Dim apstrWkCreateDate	'ﾜｰｸ作成日時
Dim apstrWorkId			'ﾜｰｸID
'ﾜｰｸﾃﾞｰﾀ
Dim apstrWorkData()			'ﾜｰｸﾃﾞｰﾀ
Const P_CON_W_SHIIRE_CD	= 0	'仕入先CD
Const P_CON_W_KUBUN		= 1	'入力区分
Const P_CON_W_SHOUSAI	= 2	'入力詳細
Const P_CON_W_EIGYO_CD	= 3	'営業所CD
Const P_CON_W_KIGYO_CD	= 4	'企業CD
Const P_CON_W_TAISHOUBI	= 5	'対象日
Const P_CON_W_G_SHOKU_CD= 6	'業者食材CD
Const P_CON_W_DENPYOU_NO= 7	'企業伝票番号
Const P_CON_W_SUM_COUNT	= 8	'数量集計値
'ﾜｰｸﾃﾞｰﾀ(ﾍｯﾀﾞｰ項目用)
Const P_CON_W_SHOKUZAI_CD = 9	'食材CD
Const P_CON_W_SHOKUZAI_NM = 10	'食材名称
Const P_CON_W_KIKAKU      = 11	'規格
'表示ﾃﾞｰﾀ
Dim apstrDisplay()		'表示用ﾃﾞｰﾀ
Const P_CON_LOT_NO		= 0	'ﾛｯﾄ番号
Const P_CON_SHOUMIKIGEN	= 1	'賞味期限
Const P_CON_COUNT		= 2	'数量
Const P_CON_RIRON_COUNT	= 3	'理論残
Const P_CON_TENPO_CD	= 4	'店舗CD
'引当時新規登録用ﾃﾞｰﾀ
Dim apstrNewData()
Dim aplngNewCount
Const P_CON_N_LOT_NO	  = 0	'ﾛｯﾄ番号
Const P_CON_N_SHOUMIKIGEN = 1	'賞味期限
Const P_CON_N_RIRON_COUNT = 2	'理論残
'登録用の引継項目
Dim apintPhase			'ﾌｪｰｽﾞ
Dim aplngShiireCd		'仕入先CD
Dim aplngEigyoCd		'営業所CD
Dim aplngWorkEigyoCd	'営業所CD(ﾜｰｸに登録されてるもの)
Dim aplngKigyoCd		'企業CD
Dim apstrTaishoubi		'対象日
Dim apstrGShokuCd		'業者食材CD
Dim aplngDenpyoNo		'伝票番号
Dim apDispCount			'数量(引当済数量)
Dim apDispLotNo			'ﾛｯﾄ番号(引当済ﾛｯﾄ番号)
Dim apDispShoumi		'賞味期限(引当済賞味期限)
Dim apTenpoCd			'店舗CD
Dim apNewCount			'新規引当数量
Dim apNewLotNo			'新規引当ﾛｯﾄ番号
Dim apNewShoumi			'新規引当賞味期限
'登録用変数
Dim apstrTblCreateDate	'ﾃﾞｰﾀ作成日時
Dim apstrUserId			'USERID
Dim apstrLoginType		'ﾛｸﾞｲﾝﾀｲﾌﾟ(S:仕入先 , K:企業)
Dim apKanriKubun		'在庫管理区分1(0:管理対象外 1:企業単位 2:食材単位)

	'メイン
	Call asMain
	
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xIdx
Dim xFlg

	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	aplngLoginCd      = Session("wk_ComCD")	'ﾛｸﾞｲﾝ企業(仕入先)CD
	aplngBrcCd        = Session("wk_BrcCd")	'ﾛｸﾞｲﾝ営業所CD
	'明細部からの引継項目
	apstrShoumikigen  = Request("hidShoumikigen")
	apstrLotNoFrom    = Request("txtLotNoFrom")
	apstrLotNoTo      = Request("txtLotNoTo")
	apstrSessionID    = Request("hidSessionID")
	apstrWkCreateDate = Request("hidWkCreateDate")
	apstrWorkId       = Request("hidWorkId")
	apintNyuryokuKbn  = Request("hidNyuryokuKbn")
	'登録用引継項目
	apintPhase		= Request("hidPhase")
	aplngShiireCd	= Request("hidShiireCd")
	aplngEigyoCd	= Request("hidEigyoCd")
	aplngWorkEigyoCd= Request("hidWorkEigyoCd")
	aplngKigyoCd	= Request("hidKigyoCd")
	apstrTaishoubi	= Request("hidTaishoubi")
	apstrGShokuCd	= Request("hidGShokuCd")
	aplngDenpyoNo	= Request("hidDenpyoNo")
	apDispCount		= Split(Request("txtPopDispCount"),",")
	apDispLotNo		= Split(Request("hidDispLotNo"),",")
	apDispShoumi	= Split(Request("hidDispShoumi"),",")
	apTenpoCd		= Split(Request("hidTenpoCd"),",")
	apNewCount		= Request("txtPopNewCount")
	apNewLotNo		= Request("hidTourokuLot")
	apNewShoumi		= Request("hidTourokuShoumi")
	'引当済ﾃﾞｰﾀと新規引当ﾃﾞｰﾀを合算
	xFlg = 0
	If apNewCount <> "" Then
		For xIdx = 0 To Ubound(apDispCount)
		'同じﾛｯﾄ・賞味期限が無いかﾁｪｯｸ
			If Trim(apNewLotNo) = Trim(apDispLotNo(xIdx)) And Trim(apNewShoumi) = Trim(apDispShoumi(xIdx)) Then
			'一致の時は、数量合算
				apDispCount(xIdx) = CCur(Trim(apDispCount(xIdx))) + CCur(apNewCount)
				xFlg = 1
				Exit For
			End If
		Next
		If xFlg = 0 Then
		'一致ﾃﾞｰﾀ無し時は、配列に加える
			Redim Preserve apDispCount(Ubound(apDispCount)+1)
			Redim Preserve apDispLotNo(Ubound(apDispLotNo)+1)
			Redim Preserve apDispShoumi(Ubound(apDispShoumi)+1)
			Redim Preserve apTenpoCd(Ubound(apTenpoCd)+1)
			apDispCount(Ubound(apDispCount))   = apNewCount
			apDispLotNo(Ubound(apDispLotNo))   = apNewLotNo
			apDispShoumi(Ubound(apDispShoumi)) = apNewShoumi
			apTenpoCd(Ubound(apTenpoCd))       = Trim(apTenpoCd(Ubound(apTenpoCd)-1))
		End If
	End If

	'DB接続
	If Not cfConnectDatabase() Then
		Call csOutputLogTxt(err.number, "asMain(pop.asp):DB接続ｴﾗｰ:" & err.Description, "Error", Session("PROCID"))
		Call asMakeMsgHtml(99)
		Exit Sub
	End If

	If Cstr(apintPhase) = "" Then
	'初期表示
		'ﾜｰｸﾃﾞｰﾀ取得
		If Not afGetWorkData() Then
			Call cfCloseDatabase()
			Exit Sub
		End If
	
		'表示ﾃﾞｰﾀ取得
		If Not afGetDisplayData() Then
			Call cfCloseDatabase()
			Exit Sub
		End If

		'HTML作成
		Call asMakeHTML
	
	Else
	'ﾃﾞｰﾀ登録処理
		If Not afHikiateTouroku() Then
			Call cfCloseDatabase()
			Exit Sub
		End If

		'登録完了ﾒｯｾｰｼﾞ
		asMakeMsgHtml(1)
		
	End If

	'DB接続解除
	Call cfCloseDatabase()

End Sub
%>

<%
Function afGetWorkData()
'************************************************************************
'*  関数名　　: Function afGetWorkData()
'*  版数　　　: 001
'*  機能概要　: ﾜｰｸﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql
Dim xCnt

	afGetWorkData = False

	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "  仕入先CD"
	xSql = xSql & " ,入力区分"
	xSql = xSql & " ,入力詳細"
	xSql = xSql & " ,営業所CD"
	xSql = xSql & " ,企業CD"
	xSql = xSql & " ,対象日"
	xSql = xSql & " ,業者食材CD"
	xSql = xSql & " ,企業伝票番号"
	xSql = xSql & " ,数量集計値"
	If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
		'仕入先ﾛｸﾞｲﾝ時
		xSql = xSql & " ,業者食材CD"
		xSql = xSql & " ,業者食材名称"
	Else
		'企業ﾛｸﾞｲﾝ時
		xSql = xSql & " ,企業食材CD"
		xSql = xSql & " ,企業食材名称"
	End If
	xSql = xSql & " ,規格"
	xSql = xSql & "  FROM WG_食材入出庫入力"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrWkCreateDate & "'"
	xSql = xSql & "   AND ID = " & apstrWorkId
	Select Case cfMkArraySearchData(xSql,xCnt,apstrWorkData,False)
		Case SQL_NG
			Call csOutputLogTxt(Err.number, "afGetWorkData(pop.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeMsgHtml(99)
			Exit Function
		Case SQL_DATA_NONE
			Call asMakeMsgHtml(0)
			Exit Function
		Case SQL_SUCCESS
	End Select

	afGetWorkData = True

End Function
%>

<%
Function afGetDisplayData()
'************************************************************************
'*  関数名　　: Function afGetDisplayData()
'*  版数　　　: 001
'*  機能概要　: 表示ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql
Dim xCnt

	afGetDisplayData = False

	xSql = ""
	If Cstr(apstrWorkData(P_CON_W_KUBUN,0)) = "N" Then
	'入庫・入庫予定
		xSql = xSql & " SELECT "
		xSql = xSql & "  ﾛｯﾄ番号"
		xSql = xSql & " ,賞味期限"
		xSql = xSql & " ,数量"
		If Cstr(apintNyuryokuKbn) = "0" Then
		'入庫
			xSql = xSql & "   FROM G_卸在庫入出庫F"
		Else
		'入庫予定
			xSql = xSql & "   FROM G_卸在庫入庫予定F"
		End If
		xSql = xSql & "  WHERE 仕入先CD = " & apstrWorkData(P_CON_W_SHIIRE_CD,0)
		xSql = xSql & "    AND ﾃﾞｰﾀ種別 = '" & apstrWorkData(P_CON_W_KUBUN,0) & "'"
		xSql = xSql & "    AND ﾃﾞｰﾀ区分 = " & apstrWorkData(P_CON_W_SHOUSAI,0)
		xSql = xSql & "    AND 営業所CD = " & apstrWorkData(P_CON_W_EIGYO_CD,0)
		xSql = xSql & "    AND 企業CD = " & apstrWorkData(P_CON_W_KIGYO_CD,0)
		xSql = xSql & "    AND 年月日 = '" & apstrWorkData(P_CON_W_TAISHOUBI,0) & "'"
		xSql = xSql & "    AND 業者食材CD = '" & apstrWorkData(P_CON_W_G_SHOKU_CD,0) & "'"
		If Cstr(apintNyuryokuKbn) <> "0" Then
		'入庫予定
			xSql = xSql & "    AND 入庫確定ﾌﾗｸﾞ = 0"
		End If
		xSql = xSql & "  ORDER BY 賞味期限"
		xSql = xSql & "          ,ﾛｯﾄ番号"
	Else
	'引当
		xSql = xSql & " SELECT "
		xSql = xSql & "  G_卸在庫引当F.ﾛｯﾄ番号"
		xSql = xSql & " ,G_卸在庫引当F.賞味期限"
		xSql = xSql & " ,G_卸在庫引当F.引当数量"
		xSql = xSql & " ,G_卸在庫F.理論残"
		xSql = xSql & " ,G_卸在庫引当F.店舗CD"
		xSql = xSql & "   FROM G_卸在庫引当F"
		xSql = xSql & "   LEFT JOIN M_食材在庫情報_卸"
		xSql = xSql & "     ON G_卸在庫引当F.仕入先CD = M_食材在庫情報_卸.業者CD"
		xSql = xSql & "    AND G_卸在庫引当F.業者食材CD = M_食材在庫情報_卸.業者食材CD"
		xSql = xSql & "    AND G_卸在庫引当F.企業CD = M_食材在庫情報_卸.企業CD"
		xSql = xSql & "  INNER JOIN G_卸在庫F"
		xSql = xSql & "     ON G_卸在庫引当F.仕入先CD = G_卸在庫F.仕入先CD"
		xSql = xSql & "    AND G_卸在庫引当F.業者食材CD = G_卸在庫F.業者食材CD"
		xSql = xSql & "    AND G_卸在庫F.企業CD = CASE WHEN M_食材在庫情報_卸.在庫管理区分1 = 2"
		xSql = xSql & "                                THEN 0"
		xSql = xSql & "                                ELSE " & apstrWorkData(P_CON_W_KIGYO_CD,0) & " END"
		xSql = xSql & "    AND G_卸在庫引当F.賞味期限 = G_卸在庫F.賞味期限"
		xSql = xSql & "    AND G_卸在庫引当F.ﾛｯﾄ番号 = G_卸在庫F.ﾛｯﾄ番号"
		If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
			'仕入先ﾛｸﾞｲﾝ時
			xSql = xSql & "    AND G_卸在庫F.営業所CD = " & apstrWorkData(P_CON_W_EIGYO_CD,0)	'←ﾜｰｸの営業所CDで取得
		Else
			'企業ﾛｸﾞｲﾝ時
			xSql = xSql & "    AND G_卸在庫F.営業所CD = 0"										'←営業所CD=0で取得
		End If
		xSql = xSql & "  WHERE G_卸在庫引当F.仕入先CD = " & apstrWorkData(P_CON_W_SHIIRE_CD,0)
		xSql = xSql & "    AND G_卸在庫引当F.業者食材CD = '" & apstrWorkData(P_CON_W_G_SHOKU_CD,0) & "'"
		If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
			'仕入先ﾛｸﾞｲﾝ時
			xSql = xSql & "    AND G_卸在庫引当F.営業所CD = " & aplngBrcCd						'←ﾛｸﾞｲﾝ営業所CDで取得
		Else
			'企業ﾛｸﾞｲﾝ時
			xSql = xSql & "    AND G_卸在庫引当F.営業所CD = " & apstrWorkData(P_CON_W_EIGYO_CD,0)'←ﾜｰｸの営業所CDで取得
		End If
		xSql = xSql & "    AND G_卸在庫引当F.企業CD = " & apstrWorkData(P_CON_W_KIGYO_CD,0)
		xSql = xSql & "    AND G_卸在庫引当F.年月日 = '" & apstrWorkData(P_CON_W_TAISHOUBI,0) & "'"
		xSql = xSql & "    AND G_卸在庫引当F.企業伝票番号 = " & apstrWorkData(P_CON_W_DENPYOU_NO,0)
		xSql = xSql & "  ORDER BY G_卸在庫引当F.賞味期限"
		xSql = xSql & "          ,G_卸在庫引当F.ﾛｯﾄ番号"
	End If
	Select Case cfMkArraySearchData(xSql,xCnt,apstrDisplay,False)
		Case SQL_NG
			Call csOutputLogTxt(Err.number, "afGetDisplayData(pop.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeMsgHtml(99)
			Exit Function
		Case SQL_DATA_NONE
			Call asMakeMsgHtml(0)
			Exit Function
		Case SQL_SUCCESS
	End Select

	If Cstr(apstrWorkData(P_CON_W_KUBUN,0)) = "S" Then
	'引当時、新規登録用ﾃﾞｰﾀを取得
		xSql = ""
		xSql = xSql & " SELECT "
		xSql = xSql & "  G_卸在庫F.ﾛｯﾄ番号"
		xSql = xSql & " ,G_卸在庫F.賞味期限"
		xSql = xSql & " ,G_卸在庫F.理論残"
		xSql = xSql & "   FROM G_卸在庫F"
		xSql = xSql & "  INNER JOIN M_食材在庫情報_卸"
		xSql = xSql & "     ON G_卸在庫F.仕入先CD = M_食材在庫情報_卸.業者CD"
		xSql = xSql & "    AND G_卸在庫F.業者食材CD = M_食材在庫情報_卸.業者食材CD"
		xSql = xSql & "    AND M_食材在庫情報_卸.企業CD = " & apstrWorkData(P_CON_W_KIGYO_CD,0)
		xSql = xSql & "  WHERE G_卸在庫F.仕入先CD = " & apstrWorkData(P_CON_W_SHIIRE_CD,0)
		xSql = xSql & "    AND G_卸在庫F.業者食材CD = '" & apstrWorkData(P_CON_W_G_SHOKU_CD,0) & "'"
		If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
			'仕入先ﾛｸﾞｲﾝ時
			xSql = xSql & "    AND G_卸在庫F.営業所CD = " & apstrWorkData(P_CON_W_EIGYO_CD,0)	'←ﾜｰｸの営業所CDで取得
		Else
			'企業ﾛｸﾞｲﾝ時
			xSql = xSql & "    AND G_卸在庫F.営業所CD = 0"										'←営業所CD=0で取得
		End If
		xSql = xSql & "    AND G_卸在庫F.企業CD = CASE WHEN M_食材在庫情報_卸.在庫管理区分1 = 2"
		xSql = xSql & "                                THEN 0"
		xSql = xSql & "                                ELSE M_食材在庫情報_卸.企業CD END"
		xSql = xSql & "    AND G_卸在庫F.理論残 > 0"
'※賞味期限は見ないように修正 2011/6/30 ※
'		xSql = xSql & "    AND CASE WHEN G_卸在庫F.賞味期限 <> '9999/99/99'"
'		xSql = xSql & "        THEN CONVERT(varchar,DATEADD(day,(-1)*M_食材在庫情報_卸.出荷可能期限,G_卸在庫F.賞味期限),111)"
'		xSql = xSql & "        ELSE G_卸在庫F.賞味期限 END >= '" & apstrWorkData(P_CON_W_TAISHOUBI,0) & "'"

		Select Case cfMkArraySearchData(xSql,aplngNewCount,apstrNewData,False)
			Case SQL_NG
				Call csOutputLogTxt(Err.number, "afGetDisplayData(pop.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Call asMakeMsgHtml(99)
				Exit Function
			Case SQL_DATA_NONE
			Case SQL_SUCCESS
		End Select
	End If

	afGetDisplayData = True

End Function
%>

<%
Function afHikiateTouroku()
'************************************************************************
'*  関数名　　: Function afHikiateTouroku()
'*  版数　　　: 001
'*  機能概要　: 引当登録処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xIdx
Dim xKigyoCd
Dim xNyuryokuKubun
Dim xNyuryokuShousai
Dim xInputCount
Dim xOldCount
Dim xOldShukkoCount
Dim xChouzanDate

	afHikiateTouroku = False

	'各種の設定
	apstrTblCreateDate = cfSetDatetime()	'ﾃﾞｰﾀ作成日時
	apstrUserId = Session("LogonID")		'USERID
	If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
		'仕入先ﾛｸﾞｲﾝ時
		apstrLoginType = "S"	'ﾛｸﾞｲﾝﾀｲﾌﾟ
	Else
		'企業ﾛｸﾞｲﾝ時
		apstrLoginType = "K"	'ﾛｸﾞｲﾝﾀｲﾌﾟ
	End If
	
	'該当食材の食材単位 or 企業単位を取得
	If Not afGetZaikoKanri(apKanriKubun) Then
		Exit Function
	End If

	'!!!ﾄﾗﾝｻﾞｸｼｮﾝ開始!!!
	objConn.BeginTrans

	'1ﾃﾞｰﾀずつﾙｰﾌﾟ処理
	For xIdx = 0 To Ubound(apDispCount)
		'① G_卸在庫引当Fの存在ﾁｪｯｸ & 更新前数量を取得
		Select Case afChkHikiateExist(xIdx,xOldCount)
			Case SQL_NG
			'ｴﾗｰ
				objConn.RollbackTrans
				Exit Function

			Case SQL_DATA_NONE
			'ﾃﾞｰﾀ無し→登録処理
				If Not afInsertHikiate(xIdx) Then
					objConn.RollbackTrans
					Exit Function
				End If

			Case SQL_SUCCESS
			'ﾃﾞｰﾀ有り→更新処理
				If Not afUpdateHikiate(xIdx) Then
					objConn.RollbackTrans
					Exit Function
				End If
		End Select

		'② 数量に変化があった場合のみ登録・更新処理
		If Ccur(xOldCount) <> Ccur(apDispCount(xIdx)) Then
			'G_卸在庫入出庫Fに登録する入力区分・入力詳細・数量を設定
			If Ccur(xOldCount) > Ccur(apDispCount(xIdx)) Then
				'入庫の引当変更
				xNyuryokuKubun   = "N"
				xNyuryokuShousai = 1
				xInputCount      = Abs(Ccur(xOldCount)-Ccur(Trim(apDispCount(xIdx))))
			Else
				'出庫の引当変更
				xNyuryokuKubun   = "S"
				xNyuryokuShousai = 1
				xInputCount      = Abs(Ccur(xOldCount)-Ccur(Trim(apDispCount(xIdx))))*(-1)
			End If

			'G_卸在庫入出庫Fの存在ﾁｪｯｸ
			Select Case afChkZaikoExist(xIdx ,xNyuryokuKubun ,xNyuryokuShousai , apstrTaishoubi, xOldShukkoCount)
				Case SQL_NG
				'ｴﾗｰ
					objConn.RollbackTrans
					Exit Function

				Case SQL_DATA_NONE
				'ﾃﾞｰﾀ無し→登録処理
					If Not afInsertZaiko(xIdx ,xNyuryokuKubun ,xNyuryokuShousai ,apstrTaishoubi ,xInputCount) Then
						objConn.RollbackTrans
						Exit Function
					End If

				Case SQL_SUCCESS
				'ﾃﾞｰﾀ有り→更新処理
					xInputCount = Ccur(Trim(xOldShukkoCount)) + Ccur(xInputCount)
					If Not afUpdateZaiko(xIdx ,xNyuryokuKubun ,xNyuryokuShousai ,apstrTaishoubi ,xInputCount) Then
						objConn.RollbackTrans
						Exit Function
					End If
			End Select
			
			'企業CDの設定
			If Cstr(apKanriKubun) = "2" Then
				'食材単位
				xKigyoCd = 0
			Else
				'企業単位
				xKigyoCd = aplngKigyoCd
			End If
			
			'③ 未来分の帳残調整数量を取得
			If afSetMiraiChouzan(aplngShiireCd , apstrGShokuCd , _
			                     Trim(apDispShoumi(xIdx)) , Trim(apDispLotNo(xIdx)) , _
			                     aplngWorkEigyoCd , xKigyoCd , _
			                     apstrTaishoubi , _
			                     xInputCount , xChouzanDate , 0 , 0) = False Then
				Call asMakeMsgHtml(99)
				objConn.RollbackTrans
				Exit Function
			End If

			If Cstr(xInputCount) <> "" And Cstr(xChouzanDate) <> "" Then
				'G_卸在庫入出庫Fの存在ﾁｪｯｸ
				Select Case afChkZaikoExist(xIdx ,"C" ,4 ,xChouzanDate , xOldShukkoCount)
					Case SQL_NG
					'ｴﾗｰ
						objConn.RollbackTrans
						Exit Function

					Case SQL_DATA_NONE
					'ﾃﾞｰﾀ無し→登録処理
						If Not afInsertZaiko(xIdx ,"C" ,4 ,xChouzanDate , xInputCount) Then
							objConn.RollbackTrans
							Exit Function
						End If

					Case SQL_SUCCESS
					'ﾃﾞｰﾀ有り→更新処理
						If Not afUpdateZaiko(xIdx ,"C" ,4 ,xChouzanDate ,xInputCount) Then
							objConn.RollbackTrans
							Exit Function
						End If
				End Select
			End If
			
		End If
	Next

	'!!!ﾄﾗﾝｻﾞｸｼｮﾝ終了!!!
	objConn.CommitTrans

	afHikiateTouroku = True

End Function
%>

<%
Function afGetZaikoKanri(ByRef rKanriKubun)
'************************************************************************
'*  関数名　　: Function afGetZaikoKanri()
'*  版数　　　: 001
'*  機能概要　: 在庫管理区分1を取得(M_食材在庫情報_卸)
'*  引数　　　: rKanriKubun : 取得した在庫管理区分1(0:管理対象外 1:企業単位 2:食材単位)
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql

	afGetZaikoKanri = False

	xSql = ""
	xSql = xSql & " SELECT 在庫管理区分1"
	xSql = xSql & "   FROM M_食材在庫情報_卸"
	xSql = xSql & "  WHERE 業者CD = " & aplngShiireCd
	xSql = xSql & "    AND 業者食材CD = '" & apstrGShokuCd & "'"
	xSql = xSql & "    AND 企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND 在庫管理区分1 <> 0"
	Select Case cfGetSearchData(xSql,rKanriKubun,False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.number, "afGetZaikoKanri(pop.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeMsgHtml(99)
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			Exit Function
		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り
	End Select

	afGetZaikoKanri = True

End Function
%>

<%
Function afChkHikiateExist(ByVal vIdx ,ByRef rCount)
'************************************************************************
'*  関数名　　: Function afChkHikiateExist()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ存在ﾁｪｯｸ(G_卸在庫引当F)
'*  引数　　　: vIdx   : (ByVal)ｲﾝﾃﾞｯｸｽ
'*  　　　　　: rCount : (ByRef)更新前引当数量
'*  戻り値　　: SQL_SUCCESS:ﾃﾞｰﾀ有り / SQL_DATA_NONE:ﾃﾞｰﾀ無し / SQL_NG:ｴﾗｰ
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql
Dim xResult

	xSql = ""
	xSql = xSql & " SELECT TOP(1)引当数量 "
	xSql = xSql & "   FROM G_卸在庫引当F"
	xSql = xSql & "  WHERE 仕入先CD = " & aplngShiireCd
	xSql = xSql & "    AND 業者食材CD = '" & apstrGShokuCd & "'"
	xSql = xSql & "    AND 賞味期限 = '" & Trim(apDispShoumi(vIdx)) & "'"
	xSql = xSql & "    AND ﾛｯﾄ番号 = '" & Trim(apDispLotNo(vIdx)) & "'"
	xSql = xSql & "    AND 営業所CD = " & aplngEigyoCd
	xSql = xSql & "    AND 企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND 企業伝票番号 = " & aplngDenpyoNo
	xSql = xSql & "    AND 年月日 = '" & apstrTaishoubi & "'"
	'ﾃﾞｰﾀ検索処理
	xResult = cfGetSearchData(xSql,rCount,False)
	Select Case xResult
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.number, "afChkHikiateExist(pop.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeMsgHtml(99)
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			rCount = 0
		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り
	End Select

	'戻り値ｾｯﾄ
	afChkHikiateExist = xResult

End Function
%>

<%
Function afInsertHikiate(vIdx)
'************************************************************************
'*  関数名　　: Function afInsertTable()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ登録処理(G_卸在庫引当F)
'*  引数　　　: vIdx : ｲﾝﾃﾞｯｸｽ
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql

On Error Resume Next

	afInsertHikiate = False

	xSql = ""
	xSql = xSql & " INSERT INTO G_卸在庫引当F"
	xSql = xSql & " ("
	xSql = xSql & " 仕入先CD"
	xSql = xSql & ",業者食材CD"
	xSql = xSql & ",賞味期限"
	xSql = xSql & ",ﾛｯﾄ番号"
	xSql = xSql & ",営業所CD"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",企業伝票番号"
	xSql = xSql & ",年月日"
	xSql = xSql & ",引当数量"
	xSql = xSql & ",ﾕｰｻﾞID"
	xSql = xSql & ",更新日付"
	xSql = xSql & ")VALUES("
	xSql = xSql & " "  & aplngShiireCd					'仕入先CD
	xSql = xSql & ",'" & apstrGShokuCd & "'"			'業者食材CD
	xSql = xSql & ",'" & Trim(apDispShoumi(vIdx)) & "'"	'賞味期限
	xSql = xSql & ",'" & Trim(apDispLotNo(vIdx)) & "'"	'ﾛｯﾄ番号
	xSql = xSql & ","  & aplngEigyoCd					'営業所CD
	xSql = xSql & ","  & aplngKigyoCd					'企業CD
	xSql = xSql & ","  & Trim(apTenpoCd(vIdx))			'店舗CD
	xSql = xSql & ","  & aplngDenpyoNo					'企業伝票番号
	xSql = xSql & ",'" & apstrTaishoubi & "'"			'年月日
	xSql = xSql & ","  & Trim(apDispCount(vIdx))		'引当数量
	xSql = xSql & ",'" & apstrUserId & "'"				'ﾕｰｻﾞID
	xSql = xSql & ",'" & apstrTblCreateDate & "'"		'更新日付
	xSql = xSql & ")"
	objConn.execute xSql
	If err<>0 Then
	'ｴﾗｰ時
		Call csOutputLogTxt(Err.number, "afInsertHikiate(pop.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asMakeMsgHtml(99)
		Exit Function
	Else
	'ActionLogの出力
		Call csPutActionLog("action_asp","登録",xSql,Session("PROCID"),apstrLoginType,aplngLoginCd)
	End If

	afInsertHikiate = True

End Function
%>

<%
Function afUpdateHikiate(vIdx)
'************************************************************************
'*  関数名　　: Function afInsertTable()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ更新処理(G_卸在庫引当F)
'*  引数　　　: vIdx : ｲﾝﾃﾞｯｸｽ
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql

On Error Resume Next

	afUpdateHikiate = False

	xSql = ""
	xSql = xSql & " UPDATE G_卸在庫引当F"
	xSql = xSql & " SET 引当数量 = " & Trim(apDispCount(vIdx))
	xSql = xSql & "    ,ﾕｰｻﾞID = '" & apstrUserId & "'"
	xSql = xSql & "    ,更新日付 = '" & apstrTblCreateDate & "'"
	xSql = xSql & "  WHERE 仕入先CD = " & aplngShiireCd
	xSql = xSql & "    AND 業者食材CD = '" & apstrGShokuCd & "'"
	xSql = xSql & "    AND 賞味期限 = '" & Trim(apDispShoumi(vIdx)) & "'"
	xSql = xSql & "    AND ﾛｯﾄ番号 = '" & Trim(apDispLotNo(vIdx)) & "'"
	xSql = xSql & "    AND 営業所CD = " & aplngEigyoCd
	xSql = xSql & "    AND 企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND 企業伝票番号 = " & aplngDenpyoNo
	xSql = xSql & "    AND 年月日 = '" & apstrTaishoubi & "'"
	objConn.execute xSql
	If err<>0 Then
	'ｴﾗｰ時
		Call csOutputLogTxt(Err.number, "afUpdateHikiate(pop.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asMakeMsgHtml(99)
		Exit Function
	Else
	'ActionLogの出力
		Call csPutActionLog("action_asp","更新",xSql,Session("PROCID"),apstrLoginType,aplngLoginCd)
	End If

	afUpdateHikiate = True

End Function
%>

<%
Function afChkZaikoExist(ByVal vIdx ,ByVal vKubun ,ByVal vShousai ,ByVal vTaishoubi ,ByRef rShukkoCount)
'************************************************************************
'*  関数名　　: Function afChkZaikoExist()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ存在ﾁｪｯｸ(G_卸在庫入出庫F)
'*  引数　　　: vIdx         : ｲﾝﾃﾞｯｸｽ
'*  　　　　　: vKubun       : 入力区分(G_卸在庫入出庫F.ﾃﾞｰﾀ種別)
'*  　　　　　: vShousai     : 入力詳細(G_卸在庫入出庫F.ﾃﾞｰﾀ区分)
'*  　　　　　: vTaishoubi   : 対象日(G_卸在庫入出庫F.年月日)
'*  　　　　　: rShukkoCount : 数量(G_卸在庫入出庫F.数量)
'*  戻り値　　: SQL_SUCCESS:ﾃﾞｰﾀ有り / SQL_DATA_NONE:ﾃﾞｰﾀ無し / SQL_NG:ｴﾗｰ
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql
Dim xResult

	xSql = ""
	xSql = xSql & " SELECT TOP(1)数量 "
	xSql = xSql & "   FROM G_卸在庫入出庫F"
	xSql = xSql & "  WHERE 仕入先CD = " & aplngShiireCd
	xSql = xSql & "    AND 業者食材CD = '" & apstrGShokuCd & "'"
	xSql = xSql & "    AND 賞味期限 = '" & Trim(apDispShoumi(vIdx)) & "'"
	xSql = xSql & "    AND ﾛｯﾄ番号 = '" & Trim(apDispLotNo(vIdx)) & "'"
	xSql = xSql & "    AND ﾃﾞｰﾀ種別 = '" & vKubun & "'"
	xSql = xSql & "    AND ﾃﾞｰﾀ区分 = " & vShousai
	If Cstr(vKubun) <> "C" Then
		'引当入庫・引当出庫の場合
		xSql = xSql & "    AND 営業所CD = " & aplngEigyoCd
	Else
		'帳残調整の場合
		xSql = xSql & "    AND 営業所CD = " & aplngWorkEigyoCd
	End If
	If Cstr(apKanriKubun) = "2" And Cstr(vKubun) = "C" Then
		'食材単位かつ帳残調整の場合
		xSql = xSql & "    AND 企業CD = 0"
	Else
		xSql = xSql & "    AND 企業CD = " & aplngKigyoCd
	End If
	xSql = xSql & "    AND 年月日 = '" & vTaishoubi & "'"
	'ﾃﾞｰﾀ検索処理
	xResult = cfGetSearchData(xSql,rShukkoCount,False)
	Select Case xResult
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.number, "afChkZaikoExist(pop.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeMsgHtml(99)
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			rShukkoCount = 0
		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り
	End Select
	
	'戻り値ｾｯﾄ
	afChkZaikoExist = xResult

End Function
%>

<%
Function afInsertZaiko(vIdx ,vKubun ,vShousai ,vTaishoubi ,vCount)
'************************************************************************
'*  関数名　　: Function afInsertTable()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ登録処理(G_卸在庫入出庫F)
'*  引数　　　: vIdx       : ｲﾝﾃﾞｯｸｽ
'*  　　　　　: vKubun     : 入力区分(G_卸在庫入出庫F.ﾃﾞｰﾀ種別)
'*  　　　　　: vShousai   : 入力詳細(G_卸在庫入出庫F.ﾃﾞｰﾀ区分)
'*  　　　　　: vTaishoubi : 対象日(G_卸在庫入出庫F.年月日)
'*  　　　　　: vCount     : 数量
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql

On Error Resume Next

	afInsertZaiko = False

	xSql = ""
	xSql = xSql & " INSERT INTO G_卸在庫入出庫F"
	xSql = xSql & " ("
	xSql = xSql & " 仕入先CD"
	xSql = xSql & ",業者食材CD"
	xSql = xSql & ",賞味期限"
	xSql = xSql & ",ﾛｯﾄ番号"
	xSql = xSql & ",ﾃﾞｰﾀ種別"
	xSql = xSql & ",ﾃﾞｰﾀ区分"
	xSql = xSql & ",営業所CD"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",年月日"
	xSql = xSql & ",数量"
	xSql = xSql & ",ﾕｰｻﾞID"
	xSql = xSql & ",更新日付"
	xSql = xSql & ")VALUES("
	xSql = xSql & " "  & aplngShiireCd					'仕入先CD
	xSql = xSql & ",'" & apstrGShokuCd & "'"			'業者食材CD
	xSql = xSql & ",'" & Trim(apDispShoumi(vIdx)) & "'"	'賞味期限
	xSql = xSql & ",'" & Trim(apDispLotNo(vIdx)) & "'"	'ﾛｯﾄ番号
	xSql = xSql & ",'" & vKubun & "'"					'ﾃﾞｰﾀ種別
	xSql = xSql & ","  & vShousai						'ﾃﾞｰﾀ区分
	If Cstr(vKubun) <> "C" Then
		'引当入庫・引当出庫
		xSql = xSql & ","  & aplngEigyoCd				'営業所CD
	Else
		'帳残調整の場合
		xSql = xSql & ","  & aplngWorkEigyoCd			'営業所CD
	End If
	If Cstr(apKanriKubun) = "2" And Cstr(vKubun) = "C" Then
		'食材単位かつ帳残調整の場合
		xSql = xSql & ",0"								'企業CD
	Else
		xSql = xSql & ","  & aplngKigyoCd				'企業CD
	End If
	xSql = xSql & ",'" & vTaishoubi & "'"				'年月日
	xSql = xSql & ","  & vCount							'数量
	xSql = xSql & ",'" & apstrUserId & "'"				'ﾕｰｻﾞID
	xSql = xSql & ",'" & apstrTblCreateDate & "'"		'更新日付
	xSql = xSql & ")"
	objConn.execute xSql
	If err<>0 Then
	'ｴﾗｰ時
		Call csOutputLogTxt(Err.number, "afInsertZaiko(pop.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asMakeMsgHtml(99)
		Exit Function
	Else
	'ActionLogの出力
		Call csPutActionLog("action_asp","登録",xSql,Session("PROCID"),apstrLoginType,aplngLoginCd)
	End If

	afInsertZaiko = True

End Function
%>

<%
Function afUpdateZaiko(vIdx ,vKubun ,vShousai ,vTaishoubi ,vCount)
'************************************************************************
'*  関数名　　: Function afUpdateZaiko()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ更新処理(G_卸在庫入出庫F)
'*  引数　　　: vIdx       : ｲﾝﾃﾞｯｸｽ
'*  　　　　　: vKubun     : 入力区分(G_卸在庫入出庫F.ﾃﾞｰﾀ種別)
'*  　　　　　: vShousai   : 入力詳細(G_卸在庫入出庫F.ﾃﾞｰﾀ区分)
'*  　　　　　: vTaishoubi : 対象日(G_卸在庫入出庫F.年月日)
'*  　　　　　: vCount     : 数量
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql

On Error Resume Next

	afUpdateZaiko = False

	xSql = ""
	xSql = xSql & " UPDATE G_卸在庫入出庫F"
	xSql = xSql & " SET 数量 = " & vCount
	xSql = xSql & "    ,ﾕｰｻﾞID = '" & apstrUserId & "'"
	xSql = xSql & "    ,更新日付 = '" & apstrTblCreateDate & "'"
	xSql = xSql & "  WHERE 仕入先CD = " & aplngShiireCd
	xSql = xSql & "    AND 業者食材CD = '" & apstrGShokuCd & "'"
	xSql = xSql & "    AND 賞味期限 = '" & Trim(apDispShoumi(vIdx)) & "'"
	xSql = xSql & "    AND ﾛｯﾄ番号 = '" & Trim(apDispLotNo(vIdx)) & "'"
	xSql = xSql & "    AND ﾃﾞｰﾀ種別 = '" & vKubun & "'"
	xSql = xSql & "    AND ﾃﾞｰﾀ区分 = " & vShousai
	If Cstr(vKubun) <> "C" Then
		'引当入庫・引当出庫の場合
		xSql = xSql & "    AND 営業所CD = " & aplngEigyoCd
	Else
		'帳残調整の場合
		xSql = xSql & "    AND 営業所CD = " & aplngWorkEigyoCd
	End If
	If Cstr(apKanriKubun) = "2" And Cstr(vKubun) = "C" Then
		'食材単位かつ帳残調整の場合
		xSql = xSql & "    AND 企業CD = 0"
	Else
		xSql = xSql & "    AND 企業CD = " & aplngKigyoCd
	End If
	xSql = xSql & "    AND 年月日 = '" & vTaishoubi & "'"
	objConn.execute xSql
	If err<>0 Then
	'ｴﾗｰ時
		Call csOutputLogTxt(Err.number, "afUpdateZaiko(pop.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asMakeMsgHtml(99)
		Exit Function
	Else
	'ActionLogの出力
		Call csPutActionLog("action_asp","更新",xSql,Session("PROCID"),apstrLoginType,aplngLoginCd)
	End If

	afUpdateZaiko = True

End Function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML()
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xIdx
Dim xTitleName
Dim xTitleFontStyle
Dim xSelLotTxt
Dim xSelShoumiTxt
Dim xSelText
Dim xLblShoumiKigen

	If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
		'仕入先ﾛｸﾞｲﾝ時
		xTitleFontStyle = "color:white;"
	Else
		'企業ﾛｸﾞｲﾝ時
		xTitleFontStyle = ""
	End If
	
	If Cstr(apstrWorkData(P_CON_W_KUBUN,0)) = "N" Then
		'入庫時
		xTitleName = "入力済"
	Else
		'引当時
		xTitleName = "引当済"
	End If
%>

<body scroll="auto">
	<form action="pop.asp" method="post" name="frmInputPop" target="_self" onsubmit="return false">
	<table width="340px">
	<tr align="right">
		<td>
		<%If Cstr(apstrWorkData(P_CON_W_KUBUN,0)) <> "N" Then%>
			<input type="button" style="width:50px; height:24px;" value="更新" name="btnKoushin"
			 onclick="if(afChkHikiate(<%= apstrWorkData(P_CON_W_SUM_COUNT,0) %>)){document.frmInputPop.submit();};">
		<%End If%>
			<input type="button" style="width:50px; height:24px;" value="閉じる" name="btnClose" onclick="window.close();">
		</td>
	</tr>
	<!-- ﾍｯﾀﾞｰ項目 -->
	<tr>
		<td>
		<table width="340px" border="1" cellspacing="1" cellpadding="2" align="center"
			bordercolor="<%= P_CON_TABLE_BORDERCOLOR %>" 
			bordercolordark="<%= P_CON_TABLE_BORDERCOLORDARK %>"
			bordercolorlight="<%= P_CON_TABLE_BORDERCOLORLIGHT %>">
		<tr height="22px" bgcolor="<%= P_CON_TABLE_TITLE %>" style="color:white;">
			<td align="center" width="150px">食材ｺｰﾄﾞ</td>
			<td align="center" colspan="2">食材名称</td>
		</tr>
		<tr height="26px" bgcolor="<%= P_CON_TABLE_FIELD %>">
			<td align="right"><%= apstrWorkData(P_CON_W_SHOKUZAI_CD,0) %></td>
			<td align="left" colspan="2"><%= apstrWorkData(P_CON_W_SHOKUZAI_NM,0) %></td>
		</tr>
<%	If Cstr(apstrWorkData(P_CON_W_KUBUN,0)) = "N" Then
	'入庫・入庫予定%>
		<tr height="22px" bgcolor="<%= P_CON_TABLE_TITLE %>" style="color:white;">
			<td align="center" colspan="3">規格</td>
		</tr>
		<tr height="26px" bgcolor="<%= P_CON_TABLE_FIELD %>">
			<td align="left" colspan="3"><%= cfSetSpace(apstrWorkData(P_CON_W_KIKAKU,0)) %></td>
		</tr>
<%	Else
	'引当%>
		<tr height="22px" bgcolor="<%= P_CON_TABLE_TITLE %>" style="color:white;">
			<td align="center" width="150px">規格</td>
			<td align="center" width="110px">企業伝票番号</td>
			<td align="center" width="80px">引当数</td>
		</tr>
		<tr height="26px" bgcolor="<%= P_CON_TABLE_FIELD %>">
			<td align="left"><%= cfSetSpace(apstrWorkData(P_CON_W_KIKAKU,0)) %></td>
			<td align="right"><%= apstrWorkData(P_CON_W_DENPYOU_NO,0) %></td>
			<td align="right"><%= apstrWorkData(P_CON_W_SUM_COUNT,0) %></td>
		</tr>
<%	End If%>
		</table>
		</td>
	</tr>
	<tr><td>&nbsp;</td></tr>
	<!-- 登録項目 -->
	<tr>
		<td>
		<table width="340px" border="1" cellspacing="1" cellpadding="2" align="center"
			bordercolor="<%= P_CON_TABLE_BORDERCOLOR %>" 
			bordercolordark="<%= P_CON_TABLE_BORDERCOLORDARK %>"
			bordercolorlight="<%= P_CON_TABLE_BORDERCOLORLIGHT %>">
		<tr height="22px" bgcolor="<%= P_CON_TABLE_SUBFIELD %>" style="<%= xTitleFontStyle %>">
			<td colspan="3"><%= xTitleName %></td>
		</tr>
		<tr height="22px" bgcolor="<%= P_CON_TABLE_TITLE %>" style="color:white;" align="center">
			<td width="170px">ﾛｯﾄ番号</td>
			<td width="100px">賞味期限</td>
			<td width="70px">数量</td>
		</tr>
<!--ループ開始-->
<%	For xIdx = 0 To Ubound(apstrDisplay,2)
		xLblShoumiKigen = apstrDisplay(P_CON_SHOUMIKIGEN,xIdx)
		If xLblShoumiKigen = "9999/99/99" Then
			xLblShoumiKigen = ""
		End If
%>
		<tr height="26px" bgcolor="<%= P_CON_TABLE_FIELD %>">
			<!-- ﾛｯﾄ番号 -->
			<td width="170px" align="left"><%= cfSetSpace(apstrDisplay(P_CON_LOT_NO,xIdx)) %></td>
			<!-- 賞味期限 -->
			<td width="100px" align="center"><%= cfSetSpace(xLblShoumiKigen) %></td>
			<!-- 数量 -->
		<%If Cstr(apstrWorkData(P_CON_W_KUBUN,0)) = "N" Then
		  '入庫時　編集不可%>
			<td width="70px"  align="right"><%= apstrDisplay(P_CON_COUNT,xIdx) %></td>
		<%Else
		  '引当時　編集可%>
			<td width="70px"  align="right">
				<input type="text" name="txtPopDispCount" maxlength="10" value="<%= apstrDisplay(P_CON_COUNT,xIdx) %>" style="width:75px; text-align:right; ime-mode:disabled;">
				<input type="hidden" name="hidDispRironCount" value="<%= apstrDisplay(P_CON_RIRON_COUNT,xIdx) %>">
				<input type="hidden" name="hidPopDispCountBegin" value="<%= apstrDisplay(P_CON_COUNT,xIdx) %>">
			</td>
		<%End If%>
			<input type="hidden" name="hidDispLotNo"	value="<%= cfSetSpace(apstrDisplay(P_CON_LOT_NO,xIdx)) %>">
			<input type="hidden" name="hidDispShoumi"	value="<%= cfSetSpace(apstrDisplay(P_CON_SHOUMIKIGEN,xIdx)) %>">
		<%If Cstr(apstrWorkData(P_CON_W_KUBUN,0)) <> "N" Then
		  '引当時%>
			<input type="hidden" name="hidTenpoCd"		value="<%= apstrDisplay(P_CON_TENPO_CD,xIdx) %>">
		<%End If%>
		</tr>
<%	Next%>
<!--ループ終了-->
<%	If Cstr(apstrWorkData(P_CON_W_KUBUN,0)) = "S" And aplngNewCount <> 0 Then
	'引当時かつ理論残のある場合のみ、新規追加%>
		<tr height="22px" bgcolor="<%= P_CON_TABLE_SUBFIELD %>" style="<%= xTitleFontStyle %>">
			<td colspan="3">新規引当</td>
		</tr>
		<tr height="26px" bgcolor="<%= P_CON_TABLE_FIELD %>">
			<!-- ﾛｯﾄ番号 & 賞味期限 -->
			<td width="270px" colspan="2">
				<select name="selLotShoumikigen" style="width:250px; font-family:monospace;">
				<%For xIdx = 0 To Ubound(apstrNewData,2)
					'表示をきれいに見せるため空白調節
					xSelLotTxt    = afSetListSpace(apstrNewData(P_CON_N_LOT_NO,xIdx) , 20)
					If apstrNewData(P_CON_N_SHOUMIKIGEN,xIdx) = "9999/99/99" Then
						xSelShoumiTxt = afSetListSpace("",10)
					Else
						xSelShoumiTxt = apstrNewData(P_CON_N_SHOUMIKIGEN,xIdx)
					End If
					xSelText = xSelLotTxt & "：" & xSelShoumiTxt%>
					<option value="<%= xIdx %>"><%= xSelText %></option>
				<%Next%>
				</select>
			</td>
			<!-- 数量 -->
			<td width="70px"  align="right">
				<input type="text" name="txtPopNewCount" maxlength="10" style="width:75px; text-align:right; ime-mode:disabled;">
			</td>
			<!-- selectbox用hidden値 -->
		<%For xIdx = 0 To Ubound(apstrNewData,2)%>
			<input type="hidden" name="hidSelLot"		value="<%= apstrNewData(P_CON_N_LOT_NO,xIdx) %>">
			<input type="hidden" name="hidSelShoumi"	value="<%= apstrNewData(P_CON_N_SHOUMIKIGEN,xIdx) %>">
			<input type="hidden" name="hidNewRironCount"value="<%= apstrNewData(P_CON_N_RIRON_COUNT,xIdx) %>">
		<%Next%>
			<!-- 登録用hidden値 (JavaScriptで値設定)-->
			<input type="hidden" name="hidTourokuLot">
			<input type="hidden" name="hidTourokuShoumi">
			<!-- 登録用hidden値 -->
			<input type="hidden" name="hidPhase"		value="1">
			<input type="hidden" name="hidShiireCd"		value="<%= apstrWorkData(P_CON_W_SHIIRE_CD,0) %>">
		<%If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
			'仕入先ﾛｸﾞｲﾝ時←ﾛｸﾞｲﾝ営業所CDをｾｯﾄ%>
			<input type="hidden" name="hidEigyoCd"		value="<%= aplngBrcCd %>">
		<%Else
			'企業ﾛｸﾞｲﾝ時←ﾜｰｸの営業所CDをｾｯﾄ%>
			<input type="hidden" name="hidEigyoCd"		value="<%= apstrWorkData(P_CON_W_EIGYO_CD,0) %>">
		<%End If%>
			<input type="hidden" name="hidWorkEigyoCd"	value="<%= apstrWorkData(P_CON_W_EIGYO_CD,0) %>">
			<input type="hidden" name="hidKigyoCd"		value="<%= apstrWorkData(P_CON_W_KIGYO_CD,0) %>">
			<input type="hidden" name="hidTaishoubi"	value="<%= apstrWorkData(P_CON_W_TAISHOUBI,0) %>">
			<input type="hidden" name="hidGShokuCd"		value="<%= apstrWorkData(P_CON_W_G_SHOKU_CD,0) %>">
			<input type="hidden" name="hidDenpyoNo"		value="<%= apstrWorkData(P_CON_W_DENPYOU_NO,0) %>">
		</tr>
<%	End If%>
		</table>
		</td>
	</tr>
	</table>
	</form>
</body>
</html>
<%
End Sub
%>

<%
Function afSetListSpace(vValue , vLen)
'************************************************************************
'*  関数名　　: Sub afSetListSpace()
'*  版数　　　: 001
'*  機能概要　: ﾘｽﾄﾎﾞｯｸｽ空白調整関数
'*  引数　　　: vValue : 対象文字列
'*  　　　　　: vLen   : ﾄｰﾀﾙ文字数
'*  戻り値　　: 調整後文字列
'*  備考　　　: 無し
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xIdx
Dim xLength
Dim xReturnTxt

	If vValue = "" Then
		vValue = "　"
		xLength    = 2
	Else
		xLength    = Len(vValue)
	End If
	xReturnTxt = vValue
	

	For xIdx = 1 To (vLen-xLength)
		xReturnTxt = xReturnTxt + "&nbsp;"
	Next
	
	afSetListSpace = xReturnTxt

End Function
%>

<%
Sub asMakeMsgHtml(vMsgCd)
'************************************************************************
'*  関数名　　: Sub asMakeMsgHtml()
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞHTML文作成
'*  引数　　　: vMsgCd : ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　: 無し
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xMessage

	Select Case Cstr(vMsgCd)
		Case "0"
			xMessage = "検索データはありませんでした"
		Case "1"
			xMessage = "登録が完了しました"
		Case "99"
			xMessage = "処理がタイムアウトになりました</br>時間をおいて再度実行してください"
	End Select
%>
<body>
<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr valign="center">
		<td nowrap align="center">
			<font color="red"><strong><%= xMessage %></strong></font>
			<br>
			<br>
			<input type="button" style="width:50px; height:24px;" value="閉じる" name="btnClose" onclick="window.close();">
		</td>
	</tr>
	</table>
</center>
</body>
</html>
<%
End Sub
%>