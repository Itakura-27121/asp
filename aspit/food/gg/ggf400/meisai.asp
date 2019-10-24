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
'*  ファイル名　: meisai.asp
'*  版数　　　　: 001
'*  機能概要　　: 明細画面を表示
'*  備考　　　　:
'*  更新履歴　　: 2011/05/27 Ver 001 版数を001とする by 神田
'*  更新履歴　　: 2011/09/20 Rev 11.9.20 賞味期限を自動セット処理追加 by 酒匂
'*  更新履歴　　: Rev 11.11.1 帳残調整バグ修正 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%= P_CON_STYLESHEET %>">
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/calender.js"></script>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//Command部ﾎﾞﾀﾝの制御(vHikiateFlg!=6 全押下可 / vHikiateFlg==6 引当時→更新押下不可)
function asSetCommandDisable(vHikiateFlg){

	parent.fraCommand.asSetKensakuDisable(false);
	parent.fraCommand.asSetMikakuteiDisable(false);

	if (vHikiateFlg=='6'){
		parent.fraCommand.asSetKoushinDisable(true);
	}else{
		parent.fraCommand.asSetKoushinDisable(false);
	}
}

//指定ページへ移動
function asSetMovePage(xNum)
{
	//if (afChkKoushin()){
		document.frmMeisai.hidPageHoukou.value=1;
		document.frmMeisai.hidPhase.value=2;
		document.frmMeisai.hidRecNum.value=<% = Request("selHyojiKensuList")%> * (xNum - 2);
		document.frmMeisai.submit();
	//}
}
//次(前)ページへ移動
function asSetNextPage(xNum)
{
	if (afChkKoushin()){
		document.frmMeisai.hidPageHoukou.value=xNum;
		document.frmMeisai.hidPhase.value=2;
		document.frmMeisai.submit();
	}
}

//入力ﾁｪｯｸ
function afChkKoushin(){

var jIdx;
var jYear;
var jMonth;
var jDate;
var jCountChk = true;

	/* 引当変更時は、ﾁｪｯｸしないで終了 */
	if (document.frmMeisai.hidNyuryokuKbn.value=='6'){return true};

	//* 入力区分によってﾁｪｯｸ処理 *//
	switch(document.frmMeisai.hidNyuryokuKbn.value){
	case '0':
	case '2':
	//入庫追加・入庫予定追加	

		/* 賞味期限 */
		if (document.frmMeisai.txtInputShoumiYear.length > 0){
		//複数存在
			for (jIdx=0; jIdx<document.frmMeisai.txtInputShoumiYear.length; jIdx++){
				//年を全角→半角
				csFuncToHankaku(document.frmMeisai.txtInputShoumiYear[jIdx]);
				//年の数値ﾁｪｯｸ
				if (csFuncIsCode(document.frmMeisai.txtInputShoumiYear[jIdx])==false){return false};
				//年の桁数ﾁｪｯｸ
				if (csFuncChkLength(document.frmMeisai.txtInputShoumiYear[jIdx],4)==false){return false};
				jYear  = document.frmMeisai.txtInputShoumiYear[jIdx].value;
				jMonth = document.frmMeisai.selInputShoumiMonth[jIdx].value;
				jDate  = document.frmMeisai.selInputShoumiDate[jIdx].value;
				if ((jYear == '' && jMonth == '99' && jDate == '99') || (jYear == '9999' && jMonth == '99' && jDate == '99')){
				}else{
					//日付妥当性
					<% csChkDate "document.frmMeisai.txtInputShoumiYear[jIdx]", _
								 "document.frmMeisai.selInputShoumiMonth[jIdx]", _
								 "document.frmMeisai.selInputShoumiDate[jIdx]" %>
				}
			}
		}else{
		//一ﾚｺｰﾄﾞのみ
			//年を全角→半角
			csFuncToHankaku(document.frmMeisai.txtInputShoumiYear);
			//年の数値ﾁｪｯｸ
			if (csFuncIsCode(document.frmMeisai.txtInputShoumiYear)==false){return false};
			//年の桁数ﾁｪｯｸ
			if (csFuncChkLength(document.frmMeisai.txtInputShoumiYear,4)==false){return false};
			jYear  = document.frmMeisai.txtInputShoumiYear.value;
			jMonth = document.frmMeisai.selInputShoumiMonth.value;
			jDate  = document.frmMeisai.selInputShoumiDate.value;
			if ((jYear == '' && jMonth == '99' && jDate == '99') || (jYear == '9999' && jMonth == '99' && jDate == '99')){
			}else{
				//日付妥当性
				<% csChkDate "document.frmMeisai.txtInputShoumiYear", _
							 "document.frmMeisai.selInputShoumiMonth", _
							 "document.frmMeisai.selInputShoumiDate" %>
			}
		}

		/* ﾛｯﾄ番号 */
		if (document.frmMeisai.txtInputLotNo.length > 0){
		//複数存在
			for (jIdx=0; jIdx<document.frmMeisai.txtInputLotNo.length; jIdx++){
				//全角→半角
				csFuncToHankaku(document.frmMeisai.txtInputLotNo[jIdx]);
				//SQL不正文字ﾁｪｯｸ
				csFuncChkSQL(document.frmMeisai.txtInputLotNo[jIdx]);
				//英数値ﾁｪｯｸ
				if (csFuncChkSyokuzaiCd(document.frmMeisai.txtInputLotNo[jIdx],'ロット番号',true)==false){return false};
				//桁数ﾁｪｯｸ
				if (csFuncChkLength(document.frmMeisai.txtInputLotNo[jIdx],20)==false){return false};
			}
		}else{
		//一ﾚｺｰﾄﾞのみ
			//全角→半角
			csFuncToHankaku(document.frmMeisai.txtInputLotNo);
			//SQL不正文字ﾁｪｯｸ
			csFuncChkSQL(document.frmMeisai.txtInputLotNo);
			//英数値ﾁｪｯｸ
			if (csFuncChkSyokuzaiCd(document.frmMeisai.txtInputLotNo,'ロット番号',true)==false){return false};
			//桁数ﾁｪｯｸ
			if (csFuncChkLength(document.frmMeisai.txtInputLotNo,20)==false){return false};
		}
		
		break;
	}


	//* 全ての入力区分に対してﾁｪｯｸ処理 *//

	/* 数量 */
	if (document.frmMeisai.txtInputCount.length > 0){
	//複数存在
		for (jIdx=0; jIdx<document.frmMeisai.txtInputCount.length; jIdx++){
			//全角→半角
			csFuncToHankaku(document.frmMeisai.txtInputCount[jIdx]);
			//数値ﾁｪｯｸ
			if (csFuncIsNumeric(document.frmMeisai.txtInputCount[jIdx])==false){return false};
			//桁数ﾁｪｯｸ
			if (csFuncIsNumeric2(document.frmMeisai.txtInputCount[jIdx],6,3)==false){return false};
			//ﾏｲﾅｽﾁｪｯｸ
			if (document.frmMeisai.txtInputCount[jIdx].value < 0){jCountChk = false;};

			//数値入力必須ﾁｪｯｸ
			switch (document.frmMeisai.hidNyuryokuKbn.value){
				case '0':
				case '2':
				//追記ﾓｰﾄﾞ
					//賞味期限・ﾛｯﾄ番号が入力されている場合、数値入力必須ﾁｪｯｸ
					//if ((document.frmMeisai.txtInputShoumiYear[jIdx].value!='' || document.frmMeisai.txtInputLotNo[jIdx].value!='') && document.frmMeisai.txtInputCount[jIdx].value==''){
					if (document.frmMeisai.txtInputLotNo[jIdx].value!='' && document.frmMeisai.txtInputCount[jIdx].value==''){		alert('数量を入力してください');
						document.frmMeisai.txtInputCount[jIdx].focus();
						return false;
					}
					break;
				default:
				//追記ﾓｰﾄﾞ以外時
					//元ﾃﾞｰﾀが入力されている場合、数値入力必須ﾁｪｯｸ
					if (document.frmMeisai.hidTourokuZumiFlg[jIdx].value == '1'){
						if (document.frmMeisai.txtInputCount[jIdx].value == ''){
							alert('数量を入力してください');
							document.frmMeisai.txtInputCount[jIdx].focus();
							return false;
						}
					}
			}
		}
	}else{
	//一ﾚｺｰﾄﾞのみ
		//全角→半角
		csFuncToHankaku(document.frmMeisai.txtInputCount);
		//数値ﾁｪｯｸ
		if (csFuncIsNumeric(document.frmMeisai.txtInputCount)==false){return false};
		//桁数ﾁｪｯｸ
		if (csFuncIsNumeric2(document.frmMeisai.txtInputCount,6,3)==false){return false};
		//ﾏｲﾅｽﾁｪｯｸ
		if (document.frmMeisai.txtInputCount.value < 0){jCountChk = false;};

		//数値入力必須ﾁｪｯｸ
		switch (document.frmMeisai.hidNyuryokuKbn.value){
			case '0':
			case '2':
			//追記ﾓｰﾄﾞ
				//賞味期限・ﾛｯﾄ番号が入力されている場合、数値入力必須ﾁｪｯｸ
				//if ((document.frmMeisai.txtInputShoumiYear.value!='' || document.frmMeisai.txtInputLotNo.value!='') && document.frmMeisai.txtInputCount.value==''){
				if (document.frmMeisai.txtInputLotNo.value!='' && document.frmMeisai.txtInputCount.value==''){
					alert('数量を入力してください');
					document.frmMeisai.txtInputCount.focus();
					return false;
				}
				break;
			default:
			//追記ﾓｰﾄﾞ以外時
				//元ﾃﾞｰﾀが入力されている場合、数値入力必須ﾁｪｯｸ
				if (document.frmMeisai.hidTourokuZumiFlg.value == '1'){
					if (document.frmMeisai.txtInputCount.value == ''){
						alert('数量を入力してください');
						document.frmMeisai.txtInputCount.focus();
						return false;
					}
				}
		}
	}

	/* ﾏｲﾅｽ数量の警告 */
	if (jCountChk == false){
		if (confirm('数量に、マイナスの数値が入力されています。\n登録処理を続行しますか？')==false){return false;}
	}

	return true;
}

var PopSubWindow
//ﾎﾟｯﾌﾟｱｯﾌﾟｳｨﾝﾄﾞｳ表示
function asOpenWindow(vWorkId){

var jOption = '';
	document.frmPop.hidWorkId.value = vWorkId;
	asCloseWindow();
	jOption = jOption + 'width=370,height=550,'
	jOption = jOption + 'toolbar=no,menubar=no,scrollbar=yes,'
	jOption = jOption + 'status=no,location=no,resizable=yes'
	PopSubWindow = window.open('','PopSubWindow',jOption)
	document.frmPop.submit();
}
//ｳｨﾝﾄﾞｳｸﾛｰｽﾞ処理
function asCloseWindow(){

	if (PopSubWindow==null){return;}
	if (PopSubWindow.closed){
		return;
	}else{
		PopSubWindow.close();
	}
}

<%
	Call csFuncToHankaku
	Call csFuncChkSyokuzaiCd
	Call csFuncChkLength
	Call csFuncIsCode
	Call csFuncIsNumeric
	Call csFuncIsNumeric2
	Call csFuncChkSQL
%>

//-->
</script>
</head>
<%
'SESSION情報
Dim aplngLoginCd		'ﾛｸﾞｲﾝ仕入先(企業)CD
Dim aplngBrcCd			'ﾛｸﾞｲﾝ営業所(店舗)CD
Dim apstrLoginType		'ﾛｸﾞｲﾝﾀｲﾌﾟ("K":企業 / "S":仕入先)

'基本情報変数
Dim apstrSessionID		'SESSIONID
Dim apstrWkCreateDate	'ﾜｰｸ作成日時
Dim apintPhase			'ﾌｪｰｽﾞ(0:通常検索 , 1:未確定検索 , 2:次のﾍﾟｰｼﾞ , 3:更新)
Dim apintMikakuteiFlg	'未確定検索ﾌﾗｸﾞ(0:通常検索 , 1:未確定検索)

'検索部引継項目
Dim apintHyoujiKensu	'表示件数
Dim apintNyuryokuKbn	'入力区分
Dim apintSelNyuryoku	'入力詳細
Dim apintHyoujiJouken	'表示条件(0:全て  1:入力済  2:未入力)
Dim apstrTaishoubi		'対象日(yyyy/mm/dd)
Dim apstrSelKigyo		'選択企業
Dim apstrSelShiire		'選択仕入先
Dim apstrShokuCdFrom	'食材ｺｰﾄﾞFrom
Dim apstrShokuCdTo		'食材ｺｰﾄﾞTo
Dim apstrShokuName		'食材名称
Dim apstrShoumiKigen	'賞味期限(yyyy/mm/dd)
Dim apstrLotNoFrom		'ﾛｯﾄ番号From
Dim apstrLotNoTo		'ﾛｯﾄ番号To
Dim aplngDenpyouNoFrom	'伝票番号From
Dim aplngDenpyouNoTo	'伝票番号To
Dim apstrRironZaikoZero	'理論在庫0ﾁｪｯｸ

'ﾜｰｸﾃﾞｰﾀ用変数/定数
Dim apstrWorkData()				'画面表示用ﾜｰｸﾃﾞｰﾀ
Dim aplngRecNum					'ﾍﾟｰｼﾞのﾚｺｰﾄﾞﾅﾝﾊﾞｰ
Dim aplngRecCnt					'検索結果数
Dim apstrWorkResult				'検索結果
Const P_CON_ID			= 0		'ID
Const P_CON_DISPLAY_CD	= 1		'企業CD/仕入先CD(画面表示用)
Const P_CON_DISPLAY_NM	= 2		'企業名/仕入先名(画面表示用)
Const P_CON_SHOKUZAI_CD	= 3		'食材CD(画面表示用)
Const P_CON_SHOKUZAI_NM	= 4		'食材名称(画面表示用)
Const P_CON_KIKAKU		= 5		'規格
Const P_CON_LOT_NO		= 6		'ﾛｯﾄ番号
Const P_CON_SHOUMIKIGEN	= 7		'賞味期限
Const P_CON_RIRON_COUNT	= 8		'理論残
Const P_CON_COUNT		= 9		'数量
Const P_CON_SUM_COUNT	= 10	'数量集計値
Const P_CON_DENPYOU_NO	= 11	'企業伝票番号
Const P_CON_TOUROKU_FLG = 12	'登録済ﾌﾗｸﾞ
Const P_CON_SHIIRE_CD	= 13	'仕入先CD(ﾃﾞｰﾀ更新用)
Const P_CON_KIGYO_CD	= 14	'企業CD(ﾃﾞｰﾀ更新用)
Const P_CON_G_SHOKU_CD	= 15	'業者食材CD(ﾃﾞｰﾀ更新用)
Const P_CON_KUBUN		= 16	'入力区分(ﾃﾞｰﾀ更新用)
Const P_CON_SHOUSAI		= 17	'入力詳細(ﾃﾞｰﾀ更新用)
Const P_CON_EIGYO_CD	= 18	'営業所CD(ﾃﾞｰﾀ更新用)
Const P_CON_TAISHOUBI	= 19	'対象日(ﾃﾞｰﾀ更新用)

'登録用変数
Dim apstrWorkId				'ﾜｰｸID
Dim apstrInputLotNo			'入力ﾛｯﾄ番号
Dim apstrInputShoumikigen	'入力賞味期限
Dim apstrInputCount			'入力数量
Dim apstrTblCreateDate		'ﾃﾞｰﾀ登録日付
Dim apstrUserId				'ﾕｰｻﾞID


	'メイン
	Call asMain


Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xIdx	'ｲﾝﾃﾞｯｸｽ
Dim xYear	'登録用賞味期限引渡し値
Dim xMonth	'登録用賞味期限引渡し値
Dim xDate	'登録用賞味期限引渡し値
Dim xMode	'検索ﾃﾞｰﾀ取得用ﾓｰﾄﾞ
Dim xAddFlg	'検索ﾃﾞｰﾀ取得用追記ﾌﾗｸﾞ


	'****** セッションチェック ******************************
	If Not cfSessionChk Then Exit Sub

	'****** 各変数を設定 ************************************
	aplngLoginCd = Session("wk_ComCD")	'ﾛｸﾞｲﾝ企業(仕入先)CD
	aplngBrcCd   = Session("wk_BrcCd")	'営業所CD
	'項目値ｾｯﾄ
	apintPhase = Request("hidPhase")
	If Request("hidSessionID") = "" Then
		apstrSessionID = Session.SessionID
	Else
		apstrSessionID = Request("hidSessionID")
	End If
	If Request("hidWkCreateDate") = "" Then
		apstrWkCreateDate = cfSetDatetime()
	Else
		apstrWkCreateDate = Request("hidWkCreateDate")
	End If
	aplngRecNum		  = Request("hidRecNum")			'ﾍﾟｰｼﾞのﾚｺｰﾄﾞﾅﾝﾊﾞｰ
	apintMikakuteiFlg = Request("hidMikakuteiFlg")		'未確定検索ﾌﾗｸﾞ

	'検索条件値ｾｯﾄ
	apintHyoujiKensu	= Request("selHyojiKensuList")			'表示件数
	apintNyuryokuKbn	= Request("hidNyuryokuKbn")				'入力区分
	apintSelNyuryoku	= Request("selNyuryoku")				'入力詳細
	apintHyoujiJouken	= Request("hidHyoujiJouken")			'表示条件
	If (Cstr(apintMikakuteiFlg) <> "1" And Cstr(apintNyuryokuKbn) = "1" Or Cstr(apintNyuryokuKbn) = "3" Or Cstr(apintNyuryokuKbn) = "6") _
	 Or (Cstr(apintMikakuteiFlg) = "1") Then
		'更新時 Or 引当変更 Or 未確定検索は、「表示条件:入力済み」をｾｯﾄ
		apintHyoujiJouken = 1
	End If
	apstrTaishoubi		= Request("selTaishouYear") & _
							"/" & Request("selTaishouMonth") & _
							"/" & Request("selTaishouDate")		'対象日(yyyy/mm/dd)
	apstrSelKigyo		= Request("selKigyo")					'選択企業
	apstrSelShiire		= Request("selShiire")					'選択仕入先
	apstrShokuCdFrom	= Request("txtShokuCdFrom")				'食材ｺｰﾄﾞFrom
	apstrShokuCdTo		= Request("txtShokuCdTo")				'食材ｺｰﾄﾞTo
	apstrShokuName		= Request("txtShokuName")				'食材名称
	If Request("txtShoumiYear") <> "" Then
		apstrShoumiKigen	= Request("txtShoumiYear") & _
								"/" & Request("selShoumiMonth") & _
								"/" & Request("selShoumiDate")		'賞味期限(yyyy/mm/dd)
	End If
	apstrLotNoFrom		= Request("txtLotNoFrom")				'ﾛｯﾄ番号From
	apstrLotNoTo		= Request("txtLotNoTo")					'ﾛｯﾄ番号To
	aplngDenpyouNoFrom	= Request("txtDenpyouNoFrom")			'伝票番号From
	aplngDenpyouNoTo	= Request("txtDenpyouNoTo")				'伝票番号To
	apstrRironZaikoZero = Request("chkRironZaikoZero")			'理論在庫数0ﾁｪｯｸ

	'入力用変数の設定
	apstrWorkId      = Split(Request("hidWorkID"),",")
	If Request("txtInputLotNo") <> "" Then
		apstrInputLotNo = Split(Request("txtInputLotNo"),",")
	Else
		ReDim apstrInputLotNo(0)
	End If
	If Request("txtInputCount") <> "" Then
		apstrInputCount = Split(Request("txtInputCount"),",")
	Else
		ReDim apstrInputCount(0)
		apstrInputCount(0) = ""
	End If
	If Request("txtInputShoumiYear") <> "" Then
		xYear  = Split(Request("txtInputShoumiYear"),",")
		xMonth = Split(Request("selInputShoumiMonth"),",")
		xDate  = Split(Request("selInputShoumiDate"),",")
	Else
		ReDim xYear(0)
		ReDim xMonth(0)
		ReDim xDate(0)
		xYear(0)  = "9999"
		xMonth(0) = "99"
		xDate(0)  = "99"
	End If
	'　賞味期限の設定
	ReDim apstrInputShoumikigen(Ubound(xYear))
	For xIdx = 0 To Ubound(xYear)
		If (Trim(xYear(xIdx)) = "9999" And Trim(xMonth(xIdx)) = "99" And Trim(xDate(xIdx)) = "99") _
			Or (Trim(xYear(xIdx)) = "" And Trim(xMonth(xIdx)) = "99" And Trim(xDate(xIdx)) = "99") Then
			apstrInputShoumikigen(xIdx) = "9999/99/99"
		Else
			apstrInputShoumikigen(xIdx) = Trim(xYear(xIdx)) & "/" & Trim(xMonth(xIdx)) & "/" & Trim(xDate(xIdx))
		End If
	Next

	'ﾜｰｸﾃﾞｰﾀ取得用変数の設定
	If Cstr(apintMikakuteiFlg) = "1" Then
		'未確定検索時
		xMode   = "3"
		xAddFlg = "0"
	Else
		'通常検索時
		xMode   = apintNyuryokuKbn
		Select Case Cstr(apintNyuryokuKbn)
			Case "0","2","6"
			'入庫追加・入庫予定追加・引当変更
				xAddFlg = "1"
			Case Else
			'入庫更新・入庫予定更新・出庫・棚卸(帳残)
				xAddFlg = "0"
		End Select
	End If

	'****** DB接続 ******************************************
	If Not cfConnectDatabase() Then
		Call csOutputLogTxt(err.number, "asMain(meisai.asp):DB接続ｴﾗｰ:" & err.Description, "Error", Session("PROCID"))
		Call asMakeMsgHtml(99)
		Exit Sub
	End If

	'****** 各処理を実行 ************************************
	Select Case Cstr(apintPhase)
		Case "0","1"
		'初期表示
			'ﾜｰｸﾃﾞｰﾀ登録処理
			If Not afInsertWorkTable(xMode ,xAddFlg) Then
				Call cfCloseDatabase()
				Exit Sub
			End If

			'ﾜｰｸﾃﾞｰﾀ取得処理
			If Not afGetWorkTable(0) Then
				Call cfCloseDatabase()
				Exit Sub
			End If

			'HTML作成
			Call asMakeHtml()

		Case "2"
		'次のﾍﾟｰｼﾞ
			'ﾜｰｸﾃﾞｰﾀ更新処理
			If Not afUpdateWorkTable() Then
				Call cfCloseDatabase()
				Exit Sub
			End If
			
			'ﾜｰｸﾃﾞｰﾀ取得処理
			If Not afGetWorkTable(0) Then
				Call cfCloseDatabase()
				Exit Sub
			End If

			'HTML作成
			Call asMakeHtml()

		Case "3"
		'登録処理
			'ﾜｰｸﾃﾞｰﾀ更新処理
			If Not afUpdateWorkTable() Then
				Call cfCloseDatabase()
				Exit Sub
			End If

			'ﾜｰｸﾃﾞｰﾀ取得処理
			If Not afGetWorkTable(1) Then
				Call cfCloseDatabase()
				Exit Sub
			End If

			'ﾃｰﾌﾞﾙ登録処理
			If Not afKoushin() Then
				Call cfCloseDatabase()
				Exit Sub
			End If

			'ﾒｯｾｰｼﾞ表示
			Call asMakeMsgHtml(1)

	End Select

	'****** DB接続解除 **************************************
	Call cfCloseDatabase()

End Sub
%>

<%
Function afInsertWorkTable(vMode ,vAddFlg)
'************************************************************************
'*  関数名　　: Function afInsertWorkTable()
'*  版数　　　: 001
'*  機能概要　: 在庫ﾃﾞｰﾀ取得→ﾜｰｸ登録処理
'*  引数　　　: vMode   : ﾃﾞｰﾀ取得ﾓｰﾄﾞ(0,1:入庫F / 2,3:入庫予定F / 4:出庫F / 5:棚卸F / 6:引当F)
'*  　　　　　: vAddFlg : 追記ﾓｰﾄﾞﾌﾗｸﾞ(0:更新 / 1:追記)【集計値を必要とするかどうか】
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'*  更新履歴　: 2011/09/20 Rev 11.9.20 賞味期限を自動セット処理追加 by 酒匂
'************************************************************************

'***** 入力区分と引数の設定表 *****
'================================
'   入力区分   | vMode | vAddFlg 
'================================
'   入庫追加   |   0   |    1
'--------------------------------
'   入庫更新   |   1   |    0
'--------------------------------
' 入庫予定追加 |   2   |    1
'--------------------------------
' 入庫予定更新 |   3   |    0
'--------------------------------
'     出庫     |   4   |    0
'--------------------------------
'     棚卸     |   5   |    0
'--------------------------------
'   引当変更   |   6   |    1
'================================
'  未確定入庫  |   3   |    0
'================================

Dim xSql
Dim xRecCount
Dim xNyuryokuKbn
Dim xNyuryokuShousai

On Error Resume Next

	afInsertWorkTable = False

	'****** 入力区分と入力詳細の設定 ******
	Select Case Cstr(vMode)
		Case "0","1","2","3"
		'入庫・入庫予定
			xNyuryokuKbn = "N"
			xNyuryokuShousai = apintSelNyuryoku
		Case "4"
		'出庫
			xNyuryokuKbn = "S"
			xNyuryokuShousai = apintSelNyuryoku
		Case "5"
		'棚卸(帳残)
			xNyuryokuKbn = "C"
			xNyuryokuShousai = 4
		Case "6"
		'引当変更
			xNyuryokuKbn = "S"
			xNyuryokuShousai = 1
	End Select


	'****** ﾜｰｸの削除 ******
	xSql = ""
	xSql = xSql & " DELETE FROM WG_食材入出庫入力"
	xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrWkCreateDate & "'"
	objConn.execute xSql
	If err<>0 Then
		Call csOutputLogTxt(Err.number, "afInsertWorkTable(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asMakeMsgHtml(99)
		Exit Function
	End If

	'****** ﾜｰｸの登録 ******
	xSql = ""
	xSql = xSql & " INSERT INTO WG_食材入出庫入力("
	xSql = xSql & "  SESSIONID"
	xSql = xSql & " ,作成日時"
	xSql = xSql & " ,仕入先CD"
	xSql = xSql & " ,仕入先名"
	xSql = xSql & " ,営業所CD"
	xSql = xSql & " ,企業CD"
	xSql = xSql & " ,企業名"
	xSql = xSql & " ,入力区分"
	xSql = xSql & " ,入力詳細"
	xSql = xSql & " ,対象日"
	xSql = xSql & " ,業者食材CD"
	xSql = xSql & " ,業者食材名称"
	xSql = xSql & " ,企業食材CD"
	xSql = xSql & " ,企業食材名称"
	xSql = xSql & " ,規格"
	xSql = xSql & " ,ﾛｯﾄ番号"
	xSql = xSql & " ,賞味期限"
	xSql = xSql & " ,理論数"
	xSql = xSql & " ,数量"
	xSql = xSql & " ,数量集計値"
	xSql = xSql & " ,企業伝票番号"
	xSql = xSql & " ,登録済ﾌﾗｸﾞ)"
	'**SELECT(共通)**
	xSql = xSql & " SELECT "
	xSql = xSql & " '" & apstrSessionID	& "'"		'SESSIONID
	xSql = xSql & ",'" & apstrWkCreateDate & "'"	'作成日時
	If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
		'仕入先ﾛｸﾞｲﾝ時
		xSql = xSql & "," & aplngLoginCd			'仕入先CD
		xSql = xSql & ",M_企業仕入先.仕入先略称"	'仕入先略称
		'調整した営業所CDを取得
		'(※引当時の場合もまずは在庫管理区分2で営業所CD取得→引当F取得時にﾛｸﾞｲﾝ営業所CDで見る)
		xSql = xSql & ",CASE WHEN M_食材在庫情報_卸.在庫管理区分2 = 0"
		xSql = xSql & "      THEN " & aplngBrcCd
		xSql = xSql & "      ELSE 0 END AS 営業所CD"'営業所CD
		If Cstr(vMode) <> "6" Then
		'引当以外時、企業CDは在庫管理区分1を見る
			xSql = xSql & ",CASE WHEN M_食材在庫情報_卸.在庫管理区分1 = 2"
			xSql = xSql & "      THEN 0"
			xSql = xSql & "      ELSE M_企業.企業CD END AS 企業CD"		'企業CD
			xSql = xSql & ",CASE WHEN M_食材在庫情報_卸.在庫管理区分1 = 2"
			xSql = xSql & "      THEN '（食材単位で管理）'"
			xSql = xSql & "      ELSE M_企業.企業略称 END AS 企業名称"	'企業名
		Else
		'引当時、紐づいている企業CD/企業名称
			xSql = xSql & ",M_企業.企業CD"			'企業CD
			xSql = xSql & ",M_企業.企業略称"		'企業名
		End If
	Else
		'企業ﾛｸﾞｲﾝ時
		If Cstr(apstrSelShiire) <> "NOSELECT" Then
			xSql = xSql & "," & apstrSelShiire		'仕入先CD
		Else
			xSql = xSql & ",M_企業仕入先.仕入先CD"	'仕入先CD
		End If
		xSql = xSql & ",M_企業仕入先.仕入先略称"	'仕入先略称
		If Cstr(vMode) = "6" Then
			'引当時は紐づいている営業所CD
			xSql = xSql & ",ISNULL(M_仕入先営業所設定.営業所CD,0)"	'営業所CD
		Else
			'それ以外は営業所CD=0(仕入先単位の食材のみ取得するため)
			xSql = xSql & ",0"						'営業所CD
		End If
		xSql = xSql & "," & aplngLoginCd			'企業CD
		xSql = xSql & ",''"							'企業名(空白で登録)
	End If
	xSql = xSql & ",'" & xNyuryokuKbn & "'"			'入力区分
	xSql = xSql & "," & Cint(xNyuryokuShousai)		'入力詳細
	xSql = xSql & ",'" & apstrTaishoubi & "'"		'対象日
	xSql = xSql & ",M_業者企業食材.業者食材CD"		'業者食材CD
	xSql = xSql & ",M_業者企業食材.業者食材名称"	'業者食材名称
	xSql = xSql & ",M_業者企業食材.企業食材CD"		'企業食材CD
	xSql = xSql & ",M_業者企業食材.企業食材名称"	'企業食材名称
	xSql = xSql & ",M_業者企業食材.規格"			'規格
	'**SELECT(個別)**
	Select Case Cstr(vMode)
		Case "0","1","2","3"
		'入庫・入庫予定
			If Cstr(vAddFlg) = "1" Then
			'追加
				xSql = xSql & ",''"										'ﾛｯﾄ番号
'Rev 11.9.20 edit-str				
				''xSql = xSql & ",'9999/99/99'"							'賞味期限
				'xSql = xSql & ",case when ISNULL(M_食材在庫情報_卸.賞味期限ｾｯﾄﾌﾗｸﾞ,0)=0 then '9999/99/99' "
				'xSql = xSql & " else CONVERT(VARCHAR,DATEADD(DAY,M_食材在庫情報_卸.賞味期間,'" & apstrTaishoubi & "'),111) end "
				xSql = xSql & ",case when (ISNULL(M_食材在庫情報_卸.賞味期限ｾｯﾄﾌﾗｸﾞ,0)=0 or ISNULL(M_食材在庫情報_卸.賞味期間,0)=0) then '9999/99/99' "
				xSql = xSql & " else CONVERT(VARCHAR,DATEADD(DAY,(M_食材在庫情報_卸.賞味期間-1),'" & apstrTaishoubi & "'),111) end "
'Rev 11.9.20 edit-end					
				xSql = xSql & ",0"										'理論残
				xSql = xSql & ",NULL"									'数量
				xSql = xSql & ",SUM(ISNULL(TBL_在庫.数量,0))"			'数量集計値
				xSql = xSql & ",0"										'企業伝票番号
				xSql = xSql & ",0"										'登録済ﾌﾗｸﾞ(追加時は全て新規なので0)
			Else
			'更新
				xSql = xSql & ",ISNULL(TBL_在庫.ﾛｯﾄ番号,'')"			'ﾛｯﾄ番号
				xSql = xSql & ",ISNULL(TBL_在庫.賞味期限,'9999/99/99')"	'賞味期限
				xSql = xSql & ",0"										'理論残
				xSql = xSql & ",TBL_在庫.数量"							'数量
				xSql = xSql & ",0"										'数量集計値
				xSql = xSql & ",0"										'企業伝票番号
				If Cstr(apintMikakuteiFlg) = "1" Then
					xSql = xSql & ",0"									'登録済ﾌﾗｸﾞ(未確定時は追記ﾓｰﾄﾞとみなすので0)
				Else
					xSql = xSql & ",1"									'登録済ﾌﾗｸﾞ(更新時は全てﾃﾞｰﾀ有りなので1)
				End If
			End If
		Case "4"
		'出庫
			xSql = xSql & ",ISNULL(G_卸在庫F.ﾛｯﾄ番号,'')"				'ﾛｯﾄ番号
			xSql = xSql & ",ISNULL(G_卸在庫F.賞味期限,'9999/99/99')"	'賞味期限
			xSql = xSql & ",ISNULL(G_卸在庫F.理論残,0)"
			xSql = xSql & " - (  ISNULL(SUM(TBL_理論残.数量),0)"
			xSql = xSql & "    + ISNULL(TBL_帳残調整.数量,0)"
			xSql = xSql & "    + ISNULL(TBL_在庫.数量,0)  ) AS 理論数"	'理論残
			xSql = xSql & ",CASE WHEN TBL_在庫.数量 IS NOT NULL"
			xSql = xSql & "      THEN TBL_在庫.数量*(-1)"
			xSql = xSql & "      ELSE NULL END AS 数量"					'数量(※元ﾃﾞｰﾀに-1をかける)
			xSql = xSql & ",0"											'数量集計値
			xSql = xSql & ",0"											'企業伝票番号
			xSql = xSql & ",CASE WHEN TBL_在庫.数量 IS NOT NULL"
			xSql = xSql & "      THEN 1"
			xSql = xSql & "      ELSE 0 END AS 登録済みﾌﾗｸﾞ"			'登録済ﾌﾗｸﾞ
		Case "5"
		'棚卸(帳残)
			xSql = xSql & ",ISNULL(G_卸在庫F.ﾛｯﾄ番号,'')"				'ﾛｯﾄ番号
			xSql = xSql & ",ISNULL(G_卸在庫F.賞味期限,'9999/99/99')"	'賞味期限
			xSql = xSql & ",ISNULL(G_卸在庫F.理論残,0)"
			xSql = xSql & " - (  ISNULL(SUM(TBL_理論残.数量),0)"
			xSql = xSql & "    + ISNULL(TBL_帳残調整.数量,0)  ) AS 理論数"	'理論残
			xSql = xSql & ",TBL_在庫.理論残"							'数量
			xSql = xSql & ",0"											'数量集計値
			xSql = xSql & ",0"											'企業伝票番号
			xSql = xSql & ",CASE WHEN TBL_在庫.理論残 IS NOT NULL"
			xSql = xSql & "      THEN 1"
			xSql = xSql & "      ELSE 0 END AS 登録済みﾌﾗｸﾞ"			'登録済ﾌﾗｸﾞ
		Case "6"
		'引当変更
			xSql = xSql & ",''"											'ﾛｯﾄ番号
			xSql = xSql & ",'9999/99/99'"								'賞味期限
			xSql = xSql & ",0"											'理論残
			xSql = xSql & ",NULL"										'数量
			xSql = xSql & ",SUM(ISNULL(TBL_在庫.引当数量,0))"			'数量集計値
			xSql = xSql & ",ISNULL(TBL_在庫.企業伝票番号,0)"			'企業伝票番号
			xSql = xSql & ",0"											'登録済ﾌﾗｸﾞ(使用しないため0)
	End Select
	'**FROM**
	If Cstr(SESSION("wk_ComType")) = CON_SIIRE And Cstr(vMode) <> "6" Then
	'仕入先ﾛｸﾞｲﾝ時 かつ 引当以外
	'企業単位の食材はそのまま、食材単位の食材は1ﾚｺｰﾄﾞにまとめて用いる
		xSql = xSql & "   FROM ("
		xSql = xSql & "         SELECT 業者CD,業者食材CD,企業CD,在庫管理区分1,在庫管理区分2,在庫管理期間開始日,在庫管理期間終了日"
'Rev 11.9.20 add-str	
		xSql = xSql & "                ,賞味期間,賞味期限ｾｯﾄﾌﾗｸﾞ"
'Rev 11.9.20 add-end 
		xSql = xSql & "           FROM M_食材在庫情報_卸"
		xSql = xSql & "          WHERE 業者CD = " & aplngLoginCd
		If Cstr(apstrSelKigyo) <> "NOSELECT" Then
			xSql = xSql & "            AND 企業CD = " & apstrSelKigyo
		End If
		xSql = xSql & "            AND 在庫管理区分1 = 1"
		xSql = xSql & "          UNION ALL"
		xSql = xSql & "         SELECT 業者CD,業者食材CD,MAX(企業CD),在庫管理区分1,在庫管理区分2,MAX(在庫管理期間開始日),MAX(在庫管理期間終了日)"
'Rev 11.9.20 add-str	
		xSql = xSql & "                ,賞味期間,賞味期限ｾｯﾄﾌﾗｸﾞ"
'Rev 11.9.20 add-end 		
		xSql = xSql & "           FROM M_食材在庫情報_卸"
		xSql = xSql & "          WHERE 業者CD = " & aplngLoginCd
		If Cstr(apstrSelKigyo) <> "NOSELECT" Then
			xSql = xSql & "            AND 企業CD = " & apstrSelKigyo
		End If
		xSql = xSql & "            AND 在庫管理区分1 = 2"
		xSql = xSql & "          GROUP BY 業者CD,業者食材CD,在庫管理区分1,在庫管理区分2"
'Rev 11.9.20 add-str	
		xSql = xSql & "                   ,賞味期間,賞味期限ｾｯﾄﾌﾗｸﾞ"
'Rev 11.9.20 add-end 
		xSql = xSql & "        ) M_食材在庫情報_卸"
	Else
	'企業ﾛｸﾞｲﾝ時 Or 仕入先ﾛｸﾞｲﾝで引当
	'企業単位のみなので、ﾏｽﾀをそのまま用いる
		xSql = xSql & "   FROM M_食材在庫情報_卸"
	End If
	'**JOIN(共通)**
	xSql = xSql & "  INNER JOIN M_業者企業食材"
	xSql = xSql & "     ON M_食材在庫情報_卸.業者CD = M_業者企業食材.業者CD"
	xSql = xSql & "    AND M_食材在庫情報_卸.企業CD = M_業者企業食材.企業CD"
	xSql = xSql & "    AND M_食材在庫情報_卸.業者食材CD = M_業者企業食材.業者食材CD"
	'**JOIN(共通)**
	xSql = xSql & "  INNER JOIN M_企業仕入先"
	xSql = xSql & "     ON M_食材在庫情報_卸.業者CD = M_企業仕入先.仕入先CD"
	xSql = xSql & "    AND M_食材在庫情報_卸.企業CD = M_企業仕入先.企業CD"
	If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
		'仕入先ﾛｸﾞｲﾝ時
		xSql = xSql & "  INNER JOIN M_企業"
		xSql = xSql & "     ON M_食材在庫情報_卸.企業CD = M_企業.企業CD"
	End If
	'**JOIN(個別)**
	Select Case Cstr(vMode)
		Case "0","1"
		'入庫
			xSql = xSql & "   LEFT JOIN G_卸在庫入出庫F TBL_在庫"
			xSql = xSql & "     ON M_食材在庫情報_卸.業者CD = TBL_在庫.仕入先CD"
			xSql = xSql & "    AND CASE WHEN M_食材在庫情報_卸.在庫管理区分1 = 2"
			xSql = xSql & "             THEN 0"
			xSql = xSql & "             ELSE M_食材在庫情報_卸.企業CD END = TBL_在庫.企業CD"
			xSql = xSql & "    AND M_食材在庫情報_卸.業者食材CD = TBL_在庫.業者食材CD"
			xSql = xSql & "    AND TBL_在庫.ﾃﾞｰﾀ種別 = '" & xNyuryokuKbn & "'"
			xSql = xSql & "    AND TBL_在庫.ﾃﾞｰﾀ区分 = " & xNyuryokuShousai
			xSql = xSql & "    AND TBL_在庫.年月日 = '" & apstrTaishoubi & "'"
			If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
				'仕入先ﾛｸﾞｲﾝ時
				xSql = xSql & "    AND TBL_在庫.営業所CD = CASE WHEN M_食材在庫情報_卸.在庫管理区分2 = 0"
				xSql = xSql & "                            THEN " & aplngBrcCd
				xSql = xSql & "                            ELSE 0 END"
			Else
				'企業ﾛｸﾞｲﾝ時
				xSql = xSql & "    AND TBL_在庫.営業所CD = 0"
			End If
			'検索用JOINﾃｰﾌﾞﾙ
			'賞味期限・ﾛｯﾄが入力 かつ 追記ﾓｰﾄﾞ時
			If (apstrShoumiKigen <> "" Or apstrLotNoFrom <> "" Or apstrLotNoTo <> "") And Cstr(vAddFlg) = "1" Then
				xSql = xSql & "   LEFT JOIN G_卸在庫入出庫F TBL_検索"
				xSql = xSql & "     ON M_食材在庫情報_卸.業者CD = TBL_検索.仕入先CD"
				xSql = xSql & "    AND CASE WHEN M_食材在庫情報_卸.在庫管理区分1 = 2"
				xSql = xSql & "             THEN 0"
				xSql = xSql & "             ELSE M_食材在庫情報_卸.企業CD END = TBL_検索.企業CD"
				xSql = xSql & "    AND M_食材在庫情報_卸.業者食材CD = TBL_検索.業者食材CD"
				xSql = xSql & "    AND TBL_在庫.ﾃﾞｰﾀ種別 = TBL_検索.ﾃﾞｰﾀ種別"
				xSql = xSql & "    AND TBL_在庫.ﾃﾞｰﾀ区分 = TBL_検索.ﾃﾞｰﾀ区分"
				xSql = xSql & "    AND TBL_在庫.年月日 = TBL_検索.年月日"
				xSql = xSql & "    AND TBL_在庫.営業所CD = TBL_検索.営業所CD"
			End If

		Case "2","3"
		'入庫予定
			xSql = xSql & "   LEFT JOIN G_卸在庫入庫予定F TBL_在庫"
			xSql = xSql & "     ON M_食材在庫情報_卸.業者CD = TBL_在庫.仕入先CD"
			xSql = xSql & "    AND CASE WHEN M_食材在庫情報_卸.在庫管理区分1 = 2"
			xSql = xSql & "             THEN 0"
			xSql = xSql & "             ELSE M_食材在庫情報_卸.企業CD END = TBL_在庫.企業CD"
			xSql = xSql & "    AND M_食材在庫情報_卸.業者食材CD = TBL_在庫.業者食材CD"
			xSql = xSql & "    AND TBL_在庫.ﾃﾞｰﾀ種別 = '" & xNyuryokuKbn & "'"
			xSql = xSql & "    AND TBL_在庫.ﾃﾞｰﾀ区分 = " & xNyuryokuShousai
			xSql = xSql & "    AND TBL_在庫.入庫確定ﾌﾗｸﾞ = 0"
			xSql = xSql & "    AND TBL_在庫.年月日 = '" & apstrTaishoubi & "'"
			If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
				'仕入先ﾛｸﾞｲﾝ時
				xSql = xSql & "    AND TBL_在庫.営業所CD = CASE WHEN M_食材在庫情報_卸.在庫管理区分2 = 0"
				xSql = xSql & "                            THEN " & aplngBrcCd
				xSql = xSql & "                            ELSE 0 END"
			Else
				'企業ﾛｸﾞｲﾝ時
				xSql = xSql & "    AND TBL_在庫.営業所CD = 0"
			End If
			'検索用JOINﾃｰﾌﾞﾙ
			'賞味期限・ﾛｯﾄが入力 かつ 追記ﾓｰﾄﾞ時
			If (apstrShoumiKigen <> "" Or apstrLotNoFrom <> "" Or apstrLotNoTo <> "") And Cstr(vAddFlg) = "1" Then
				xSql = xSql & "   LEFT JOIN G_卸在庫入庫予定F TBL_検索"
				xSql = xSql & "     ON M_食材在庫情報_卸.業者CD = TBL_検索.仕入先CD"
				xSql = xSql & "    AND CASE WHEN M_食材在庫情報_卸.在庫管理区分1 = 2"
				xSql = xSql & "             THEN 0"
				xSql = xSql & "             ELSE M_食材在庫情報_卸.企業CD END = TBL_検索.企業CD"
				xSql = xSql & "    AND M_食材在庫情報_卸.業者食材CD = TBL_検索.業者食材CD"
				xSql = xSql & "    AND TBL_在庫.ﾃﾞｰﾀ種別 = TBL_検索.ﾃﾞｰﾀ種別"
				xSql = xSql & "    AND TBL_在庫.ﾃﾞｰﾀ区分 = TBL_検索.ﾃﾞｰﾀ区分"
				xSql = xSql & "    AND TBL_在庫.入庫確定ﾌﾗｸﾞ = TBL_検索.入庫確定ﾌﾗｸﾞ"
				xSql = xSql & "    AND TBL_在庫.年月日 = TBL_検索.年月日"
				xSql = xSql & "    AND TBL_在庫.営業所CD = TBL_検索.営業所CD"
			End If

		Case "4","5"
		'出庫
			xSql = xSql & "  INNER JOIN G_卸在庫F"
			xSql = xSql & "     ON M_食材在庫情報_卸.業者CD = G_卸在庫F.仕入先CD"
			xSql = xSql & "    AND CASE WHEN M_食材在庫情報_卸.在庫管理区分1 = 2"
			xSql = xSql & "             THEN 0"
			xSql = xSql & "             ELSE M_食材在庫情報_卸.企業CD END = G_卸在庫F.企業CD"
			xSql = xSql & "    AND M_食材在庫情報_卸.業者食材CD = G_卸在庫F.業者食材CD"
			If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
				'仕入先ﾛｸﾞｲﾝ時
				xSql = xSql & "    AND G_卸在庫F.営業所CD = CASE WHEN M_食材在庫情報_卸.在庫管理区分2 = 0"
				xSql = xSql & "                             THEN " & aplngBrcCd
				xSql = xSql & "                             ELSE 0 END"
			Else
				'企業ﾛｸﾞｲﾝ時
				xSql = xSql & "    AND G_卸在庫F.営業所CD = 0"
			End If
			If Cstr(vMode) = "4" Then
				'出庫
				xSql = xSql & "   LEFT JOIN G_卸在庫入出庫F TBL_在庫"
				xSql = xSql & "     ON M_食材在庫情報_卸.業者CD = TBL_在庫.仕入先CD"
				xSql = xSql & "    AND CASE WHEN M_食材在庫情報_卸.在庫管理区分1 = 2"
				xSql = xSql & "             THEN 0"
				xSql = xSql & "             ELSE M_食材在庫情報_卸.企業CD END = TBL_在庫.企業CD"
				xSql = xSql & "    AND M_食材在庫情報_卸.業者食材CD = TBL_在庫.業者食材CD"
				xSql = xSql & "    AND G_卸在庫F.ﾛｯﾄ番号 = TBL_在庫.ﾛｯﾄ番号"
				xSql = xSql & "    AND G_卸在庫F.賞味期限 = TBL_在庫.賞味期限"
				xSql = xSql & "    AND G_卸在庫F.営業所CD = TBL_在庫.営業所CD"
				xSql = xSql & "    AND G_卸在庫F.企業CD = TBL_在庫.企業CD"
				xSql = xSql & "    AND TBL_在庫.ﾃﾞｰﾀ種別 = '" & xNyuryokuKbn & "'"
				xSql = xSql & "    AND TBL_在庫.ﾃﾞｰﾀ区分 = " & xNyuryokuShousai
				xSql = xSql & "    AND TBL_在庫.年月日 = '" & apstrTaishoubi & "'"
			Else
				'棚卸(帳残)
				xSql = xSql & "   LEFT JOIN G_卸在庫帳残F TBL_在庫"
				xSql = xSql & "     ON G_卸在庫F.仕入先CD = TBL_在庫.仕入先CD"
				xSql = xSql & "    AND G_卸在庫F.業者食材CD = TBL_在庫.業者食材CD"
				xSql = xSql & "    AND G_卸在庫F.賞味期限 = TBL_在庫.賞味期限"
				xSql = xSql & "    AND G_卸在庫F.ﾛｯﾄ番号 = TBL_在庫.ﾛｯﾄ番号"
				xSql = xSql & "    AND G_卸在庫F.営業所CD = TBL_在庫.営業所CD"
				xSql = xSql & "    AND G_卸在庫F.企業CD = TBL_在庫.企業CD"
				xSql = xSql & "    AND TBL_在庫.年月日 = '" & apstrTaishoubi & "'"
			End If
			'*対象日より未来の入出庫ﾃﾞｰﾀ*
			xSql = xSql & "   LEFT JOIN G_卸在庫入出庫F TBL_理論残"
			xSql = xSql & "     ON G_卸在庫F.仕入先CD = TBL_理論残.仕入先CD"
			xSql = xSql & "    AND G_卸在庫F.業者食材CD = TBL_理論残.業者食材CD"
			xSql = xSql & "    AND G_卸在庫F.賞味期限 = TBL_理論残.賞味期限"
			xSql = xSql & "    AND G_卸在庫F.ﾛｯﾄ番号 = TBL_理論残.ﾛｯﾄ番号"
			xSql = xSql & "    AND CASE WHEN M_食材在庫情報_卸.在庫管理区分2 = 0 THEN G_卸在庫F.営業所CD ELSE 0 END"
			xSql = xSql & "        = "
			xSql = xSql & "        CASE WHEN M_食材在庫情報_卸.在庫管理区分2 = 0 THEN TBL_理論残.営業所CD ELSE 0 END"
			xSql = xSql & "    AND CASE WHEN M_食材在庫情報_卸.在庫管理区分1 = 1 THEN G_卸在庫F.企業CD ELSE 0 END"
			xSql = xSql & "        = "
			xSql = xSql & "        CASE WHEN M_食材在庫情報_卸.在庫管理区分1 = 1 THEN TBL_理論残.企業CD ELSE 0 END"
			xSql = xSql & "    AND TBL_理論残.年月日 > '" & apstrTaishoubi & "'"
			'*対象日の帳残調整ﾃﾞｰﾀ*
			xSql = xSql & "   LEFT JOIN G_卸在庫入出庫F TBL_帳残調整"
			xSql = xSql & "     ON G_卸在庫F.仕入先CD = TBL_帳残調整.仕入先CD"
			xSql = xSql & "    AND G_卸在庫F.業者食材CD = TBL_帳残調整.業者食材CD"
			xSql = xSql & "    AND G_卸在庫F.賞味期限 = TBL_帳残調整.賞味期限"
			xSql = xSql & "    AND G_卸在庫F.ﾛｯﾄ番号 = TBL_帳残調整.ﾛｯﾄ番号"
			xSql = xSql & "    AND CASE WHEN M_食材在庫情報_卸.在庫管理区分2 = 0 THEN G_卸在庫F.営業所CD ELSE 0 END"
			xSql = xSql & "        = "
			xSql = xSql & "        CASE WHEN M_食材在庫情報_卸.在庫管理区分2 = 0 THEN TBL_帳残調整.営業所CD ELSE 0 END"
			xSql = xSql & "    AND CASE WHEN M_食材在庫情報_卸.在庫管理区分1 = 1 THEN G_卸在庫F.企業CD ELSE 0 END"
			xSql = xSql & "        = "
			xSql = xSql & "        CASE WHEN M_食材在庫情報_卸.在庫管理区分1 = 1 THEN TBL_帳残調整.企業CD ELSE 0 END"
			xSql = xSql & "    AND TBL_帳残調整.年月日 = '" & apstrTaishoubi & "'"
			xSql = xSql & "    AND TBL_帳残調整.ﾃﾞｰﾀ種別 = 'C'"
			xSql = xSql & "    AND TBL_帳残調整.ﾃﾞｰﾀ区分 = 4"
		Case "6"
		'引当変更
			xSql = xSql & "  INNER JOIN G_卸在庫引当F TBL_在庫"
			xSql = xSql & "     ON M_企業仕入先.仕入先CD = TBL_在庫.仕入先CD"
			xSql = xSql & "    AND M_企業仕入先.企業CD = TBL_在庫.企業CD"
			xSql = xSql & "    AND M_食材在庫情報_卸.業者食材CD = TBL_在庫.業者食材CD"
			xSql = xSql & "    AND TBL_在庫.年月日 = '" & apstrTaishoubi & "'"
			If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
				'仕入先ﾛｸﾞｲﾝ時
				xSql = xSql & "    AND TBL_在庫.営業所CD = " & aplngBrcCd
			End If
			xSql = xSql & "  INNER JOIN M_店舗仕入先選択"
			xSql = xSql & "     ON M_食材在庫情報_卸.企業CD = M_店舗仕入先選択.企業CD"
			xSql = xSql & "    AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
			xSql = xSql & "    AND TBL_在庫.店舗CD = M_店舗仕入先選択.店舗CD"
			xSql = xSql & "   LEFT JOIN M_仕入先営業所設定"
			xSql = xSql & "     ON M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD"
			xSql = xSql & "    AND M_店舗仕入先選択.企業CD = M_仕入先営業所設定.企業CD"
			xSql = xSql & "    AND M_店舗仕入先選択.店舗CD = M_仕入先営業所設定.店舗CD"
			'検索用JOINﾃｰﾌﾞﾙ
			If apstrShoumiKigen <> "" Or apstrLotNoFrom <> "" Or apstrLotNoTo <> "" Then
				xSql = xSql & "   LEFT JOIN G_卸在庫引当F TBL_検索"
				xSql = xSql & "     ON M_企業仕入先.仕入先CD = TBL_検索.仕入先CD"
				xSql = xSql & "    AND M_企業仕入先.企業CD = TBL_検索.企業CD"
				xSql = xSql & "    AND M_食材在庫情報_卸.業者食材CD = TBL_検索.業者食材CD"
				xSql = xSql & "    AND TBL_在庫.年月日 = TBL_検索.年月日"
				xSql = xSql & "    AND TBL_在庫.営業所CD = TBL_検索.営業所CD"
				xSql = xSql & "    AND TBL_在庫.企業伝票番号 = TBL_検索.企業伝票番号"
			End If

	End Select
	'**WHERE(共通)**
	xSql = xSql & "  WHERE M_食材在庫情報_卸.在庫管理区分1 <> 0"
	xSql = xSql & "    AND ISNULL(M_食材在庫情報_卸.在庫管理期間開始日,'0000/00/00') <= '" & apstrTaishoubi & "'"
	xSql = xSql & "    AND ISNULL(M_食材在庫情報_卸.在庫管理期間終了日,'9999/99/99') >= '" & apstrTaishoubi & "'"
	Select Case Cstr(apintHyoujiJouken)
		Case "0"
		'表示条件:全て
		Case "1"
		'表示条件:入力済み
			xSql = xSql & "    AND TBL_在庫.営業所CD IS NOT NULL"
		Case "2"
		'表示条件:未入力
			xSql = xSql & "    AND TBL_在庫.営業所CD IS NULL"
	End Select
	If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
		'仕入先ﾛｸﾞｲﾝ時
		If Cstr(vMode) = "6" Then
			'引当時
			xSql = xSql & "    AND M_食材在庫情報_卸.業者CD = " & aplngLoginCd
			If Cstr(apstrSelKigyo) <> "NOSELECT" Then
				xSql = xSql & "    AND M_食材在庫情報_卸.企業CD = " & apstrSelKigyo
			End If
		End If
		If Cstr(apstrShokuCdFrom) <> "" Then
			xSql = xSql & "    AND M_業者企業食材.業者食材CD >= '" & apstrShokuCdFrom & "'"
		End If
		If Cstr(apstrShokuCdTo) <> "" Then
			xSql = xSql & "    AND M_業者企業食材.業者食材CD <= '" & apstrShokuCdTo & "'"
		End If
		If Cstr(apstrShokuName) <> "" Then
			xSql = xSql & "    AND M_業者企業食材.業者食材名称 LIKE '%" & apstrShokuName & "%'"
		End If
	Else
		'企業ﾛｸﾞｲﾝ時
		xSql = xSql & "    AND M_食材在庫情報_卸.在庫管理区分1 = 1"
		xSql = xSql & "    AND M_食材在庫情報_卸.在庫管理区分2 = 1"
		xSql = xSql & "    AND M_食材在庫情報_卸.企業CD = " & aplngLoginCd
		If Cstr(apstrSelShiire) <> "NOSELECT" Then
			xSql = xSql & "    AND M_食材在庫情報_卸.業者CD = " & apstrSelShiire
		End If
		If Cstr(apstrShokuCdFrom) <> "" Then
			xSql = xSql & "    AND M_業者企業食材.企業食材CD >= '" & apstrShokuCdFrom & "'"
		End If
		If Cstr(apstrShokuCdTo) <> "" Then
			xSql = xSql & "    AND M_業者企業食材.企業食材CD <= '" & apstrShokuCdTo & "'"
		End If
		If Cstr(apstrShokuName) <> "" Then
			xSql = xSql & "    AND M_業者企業食材.企業食材名称 LIKE '%" & apstrShokuName & "%'"
		End If
	End If
	'**WHERE(個別)**
	Select Case Cstr(vMode)
		Case "0","1","2","3"
		'入庫追加・入庫更新・入庫予定追加・入庫予定更新
			If Cstr(vAddFlg) = "0" Then
			'更新ﾓｰﾄﾞ時は、TBL_在庫の賞味期限・ﾛｯﾄを絞る
				If apstrShoumiKigen <> "" Then
					xSql = xSql & "    AND TBL_在庫.賞味期限 = '" & apstrShoumiKigen & "'"
				End If
				If apstrLotNoFrom <> "" Then
					xSql = xSql & "    AND TBL_在庫.ﾛｯﾄ番号 >= '" & apstrLotNoFrom & "'"
				End If
				If apstrLotNoTo <> "" Then
					xSql = xSql & "    AND TBL_在庫.ﾛｯﾄ番号 <= '" & apstrLotNoTo & "'"
				End If
			Else
			'追記ﾓｰﾄﾞ時は、TBL_検索の賞味期限・ﾛｯﾄを絞る
				If apstrShoumiKigen <> "" Then
					xSql = xSql & "    AND TBL_検索.賞味期限 = '" & apstrShoumiKigen & "'"
				End If
				If apstrLotNoFrom <> "" Then
					xSql = xSql & "    AND TBL_検索.ﾛｯﾄ番号 >= '" & apstrLotNoFrom & "'"
				End If
				If apstrLotNoTo <> "" Then
					xSql = xSql & "    AND TBL_検索.ﾛｯﾄ番号 <= '" & apstrLotNoTo & "'"
				End If
			End If
		Case "4","5"
		'出庫・棚卸(帳残)
			If apstrShoumiKigen <> "" Then
				xSql = xSql & "    AND G_卸在庫F.賞味期限 = '" & apstrShoumiKigen & "'"
			End If
			If apstrLotNoFrom <> "" Then
				xSql = xSql & "    AND G_卸在庫F.ﾛｯﾄ番号 >= '" & apstrLotNoFrom & "'"
			End If
			If apstrLotNoTo <> "" Then
				xSql = xSql & "    AND G_卸在庫F.ﾛｯﾄ番号 <= '" & apstrLotNoTo & "'"
			End If
		Case "6"
		'引当変更
			If apstrShoumiKigen <> "" Then
				xSql = xSql & "    AND TBL_検索.賞味期限 = '" & apstrShoumiKigen & "'"
			End If
			If apstrLotNoFrom <> "" Then
				xSql = xSql & "    AND TBL_検索.ﾛｯﾄ番号 >= '" & apstrLotNoFrom & "'"
			End If
			If apstrLotNoTo <> "" Then
				xSql = xSql & "    AND TBL_検索.ﾛｯﾄ番号 <= '" & apstrLotNoTo & "'"
			End If

			If Cstr(aplngDenpyouNoFrom) <> "" Then
				xSql = xSql & "    AND TBL_在庫.企業伝票番号 >= " & aplngDenpyouNoFrom
			End If
			If Cstr(aplngDenpyouNoTo) <> "" Then
				xSql = xSql & "    AND TBL_在庫.企業伝票番号 <= " & aplngDenpyouNoTo
			End If
			If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
				'仕入先ﾛｸﾞｲﾝ時
				If Cstr(aplngBrcCd) = "0" Then
					xSql = xSql & "    AND M_仕入先営業所設定.営業所CD IS NULL"
				Else
					xSql = xSql & "    AND M_仕入先営業所設定.営業所CD = " & aplngBrcCd
				End If
			End If
	End Select
	'**GROUP(個別)**
	If Cstr(vAddFlg)="1" Or Cstr(vMode) = "4" Or Cstr(vMode) = "5" Then
	'追加時
		xSql = xSql & "  GROUP BY M_企業仕入先.仕入先略称"
		If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
			'仕入先ﾛｸﾞｲﾝ時
			xSql = xSql & "          ,M_企業.企業CD"
			xSql = xSql & "          ,M_企業.企業略称"
			xSql = xSql & "          ,M_食材在庫情報_卸.在庫管理区分1"
			xSql = xSql & "          ,M_食材在庫情報_卸.在庫管理区分2"
		Else
			'企業ﾛｸﾞｲﾝ時
			xSql = xSql & "          ,M_企業仕入先.仕入先CD"
		End If
		xSql = xSql & "          ,M_業者企業食材.業者食材CD"
		xSql = xSql & "          ,M_業者企業食材.業者食材名称"
		xSql = xSql & "          ,M_業者企業食材.企業食材CD"
		xSql = xSql & "          ,M_業者企業食材.企業食材名称"
		xSql = xSql & "          ,M_業者企業食材.規格"	
		Select Case Cstr(vMode)
		Case "4"
		'出庫
			xSql = xSql & "          ,ISNULL(G_卸在庫F.ﾛｯﾄ番号,'')"
			xSql = xSql & "          ,ISNULL(G_卸在庫F.賞味期限,'9999/99/99')"
			xSql = xSql & "          ,ISNULL(G_卸在庫F.理論残,0)"
			xSql = xSql & "          ,TBL_在庫.数量"
			xSql = xSql & "          ,TBL_帳残調整.数量"
		Case "5"
		'棚卸
			xSql = xSql & "          ,ISNULL(G_卸在庫F.ﾛｯﾄ番号,'')"
			xSql = xSql & "          ,ISNULL(G_卸在庫F.賞味期限,'9999/99/99')"
			xSql = xSql & "          ,ISNULL(G_卸在庫F.理論残,0)"
			xSql = xSql & "          ,TBL_在庫.理論残"
			xSql = xSql & "          ,TBL_帳残調整.数量"
		Case "6"
		'引当変更
			xSql = xSql & "          ,TBL_在庫.企業伝票番号"
			xSql = xSql & "          ,M_仕入先営業所設定.営業所CD"
		End Select
	End If
'Rev 11.9.20 add-str	
	Select Case Cstr(vMode)
		Case "0","1","2","3"
		'入庫・入庫予定
			If Cstr(vAddFlg) = "1" Then
				xSql = xSql & "      ,賞味期間,賞味期限ｾｯﾄﾌﾗｸﾞ"
			End If
	End Select
'Rev 11.9.20 add-end 		
	'**HAVING(個別)**
	If Cstr(vMode) = "4" Or Cstr(vMode) = "5" Then
		'理論在庫数0ﾁｪｯｸ
		If Cstr(apstrRironZaikoZero) <> "1" Then
			xSql = xSql & " HAVING ISNULL(G_卸在庫F.理論残,0)"
			xSql = xSql & "        - (  ISNULL(SUM(TBL_理論残.数量),0)"
			xSql = xSql & "           + ISNULL(TBL_帳残調整.数量,0)"
			If Cstr(vMode) = "4" Then
				'出庫
				xSql = xSql & "           + ISNULL(TBL_在庫.数量,0)"
			End If
			xSql = xSql & "          ) <> 0"
		End If
	End If

	objConn.execute xSql,xRecCount
	If err<>0 Then
		Call csOutputLogTxt(Err.number, "afInsertWorkTable(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asMakeMsgHtml(99)
		Exit Function
	End If
	If xRecCount = 0 Then
		Call asMakeMsgHtml(0)
		Exit Function
	End If

	afInsertWorkTable = True

End Function
%>

<%
Function afGetWorkTable(vFlg)
'************************************************************************
'*  関数名　　: Function afGetWorkTable()
'*  版数　　　: 001
'*  機能概要　: ﾜｰｸ情報取得処理
'*  引数　　　: vFlg:取得ﾌﾗｸﾞ(0:画面表示用 / 1:ﾃﾞｰﾀ更新用)
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql

	afGetWorkTable = False

	xSql = ""
	If Cstr(apintMikakuteiFlg) = "1" And vFlg = 1 Then
	'未確定時でﾃﾞｰﾀ更新用ﾜｰｸを取得時は、ｷｰ項目でｸﾞﾙｰﾋﾟﾝﾝｸﾞして数量を合算
		xSql = xSql & " SELECT"
		xSql = xSql & "  ''"	'ID
		xSql = xSql & " ,''"	'表示用CD
		xSql = xSql & " ,''"	'表示用名
		xSql = xSql & " ,''"	'表示用食材CD
		xSql = xSql & " ,''"	'表示用食材名
		xSql = xSql & " ,''"	'規格
		xSql = xSql & " ,ﾛｯﾄ番号"
		xSql = xSql & " ,賞味期限"
		xSql = xSql & " ,''"	'理論数
		xSql = xSql & " ,SUM(ISNULL(数量,0))"
		xSql = xSql & " ,''"	'数量集計値
		xSql = xSql & " ,''"	'企業伝票番号
		xSql = xSql & " ,登録済ﾌﾗｸﾞ"
		xSql = xSql & " ,仕入先CD"
		xSql = xSql & " ,企業CD"
		xSql = xSql & " ,業者食材CD"
		xSql = xSql & " ,入力区分"
		xSql = xSql & " ,入力詳細"
		xSql = xSql & " ,営業所CD"
		xSql = xSql & " ,対象日"
		xSql = xSql & "   FROM WG_食材入出庫入力"
		xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "    AND 作成日時 = '" & apstrWkCreateDate & "'"
		xSql = xSql & "  GROUP BY ﾛｯﾄ番号"
		xSql = xSql & "          ,賞味期限"
		xSql = xSql & "          ,登録済ﾌﾗｸﾞ"
		xSql = xSql & "          ,仕入先CD"
		xSql = xSql & "          ,企業CD"
		xSql = xSql & "          ,業者食材CD"
		xSql = xSql & "          ,入力区分"
		xSql = xSql & "          ,入力詳細"
		xSql = xSql & "          ,営業所CD"
		xSql = xSql & "          ,対象日"
	Else
	'通常取得
		xSql = xSql & " SELECT"
		xSql = xSql & "  ID"
		If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
			'仕入先ﾛｸﾞｲﾝ時
			xSql = xSql & " ,企業CD AS 表示用CD"
			xSql = xSql & " ,企業名 AS 表示用名"
			xSql = xSql & " ,業者食材CD AS 表示用食材CD"
			xSql = xSql & " ,業者食材名称 AS 表示用食材名"
		Else
			'企業ﾛｸﾞｲﾝ時
			xSql = xSql & " ,仕入先CD AS 表示用CD"
			xSql = xSql & " ,仕入先名 AS 表示用名"
			xSql = xSql & " ,企業食材CD AS 表示用食材CD"
			xSql = xSql & " ,企業食材名称 AS 表示用食材名"
		End If
		xSql = xSql & " ,規格"
		xSql = xSql & " ,ﾛｯﾄ番号"
		xSql = xSql & " ,賞味期限"
		xSql = xSql & " ,理論数"
		xSql = xSql & " ,数量"
		xSql = xSql & " ,数量集計値"
		xSql = xSql & " ,企業伝票番号"
		xSql = xSql & " ,登録済ﾌﾗｸﾞ"
		xSql = xSql & " ,仕入先CD"
		xSql = xSql & " ,企業CD"
		xSql = xSql & " ,業者食材CD"
		xSql = xSql & " ,入力区分"
		xSql = xSql & " ,入力詳細"
		xSql = xSql & " ,営業所CD"
		xSql = xSql & " ,対象日"
		xSql = xSql & "   FROM WG_食材入出庫入力"
		xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "    AND 作成日時 = '" & apstrWkCreateDate & "'"
		xSql = xSql & "  ORDER BY 表示用CD"
		xSql = xSql & "          ,表示用食材CD"
		xSql = xSql & "          ,賞味期限"
		xSql = xSql & "          ,ﾛｯﾄ番号"
	End If

	If vFlg = 0 Then
		apstrWorkResult = cfMkSearchTbl(xSql,Request("hidPageHoukou"),apintHyoujiKensu,aplngRecNum,aplngRecCnt,apstrWorkData,False)
	Else
		apstrWorkResult = cfMkArraySearchData(xSql,aplngRecCnt,apstrWorkData,False)
	End If
	Select Case apstrWorkResult
		Case SQL_NG
			Call csOutputLogTxt(Err.number, "afGetWorkTable(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeMsgHtml(99)
			Exit Function
		Case SQL_DATA_NONE
			Call asMakeMsgHtml(0)
			Exit Function
		Case SQL_SUCCESS
	End Select

	afGetWorkTable = True

End Function
%>

<%
Function afUpdateWorkTable()
'************************************************************************
'*  関数名　　: Function afUpdateWorkTable()
'*  版数　　　: 001
'*  機能概要　: ﾜｰｸ情報更新処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql
Dim xIdx
Dim xKoumokuFlg	'ﾛｯﾄ番号・賞味期限の更新ﾌﾗｸﾞ

On Error Resume Next

	afUpdateWorkTable = False

	'**** 入力区分により処理設定 ****
	Select Case Cstr(apintNyuryokuKbn)
		Case "0","2"
		'入庫追加・入庫予定追加
			xKoumokuFlg = True
			
		Case "1","3","4","5"
		'入庫更新・入庫予定更新・出庫・棚卸(帳残)
			xKoumokuFlg = False
			
		Case "6"
		'引当変更
			'更新無し
			afUpdateWorkTable = True
			Exit Function
	End Select

	'**** 更新処理 ****
	For xIdx = 0 To Ubound(apstrWorkId)
		xSql = ""
		xSql = xSql & " UPDATE WG_食材入出庫入力"
		xSql = xSql & " SET 数量 = " & asSetNullExchange(Trim(apstrInputCount(xIdx)) ,1)
		If xKoumokuFlg = True Then
			xSql = xSql & "    ,ﾛｯﾄ番号 = '" & Trim(apstrInputLotNo(xIdx)) & "'"
			xSql = xSql & "    ,賞味期限 = '" & Trim(apstrInputShoumikigen(xIdx)) & "'"
		End If
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時 = '" & apstrWkCreateDate & "'"
		xSql = xSql & "   AND ID = " & Trim(apstrWorkId(xIdx))
		objConn.execute xSql
		If err<>0 Then
			Call csOutputLogTxt(Err.number, "afUpdateWorkTable(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeMsgHtml(99)
			Exit Function
		End If
	Next

	afUpdateWorkTable = True

End Function
%>

<%
Function afKoushin()
'************************************************************************
'*  関数名　　: Function afKoushin()
'*  版数　　　: 001
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: ※引当変更の更新処理はpop.aspにて行なう
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql
Dim xIdx
Dim xMode
Dim xTourokuFlg		'1:数量ｾﾞﾛの場合登録ｽﾙｰするﾌﾗｸﾞ (入庫追加/入庫予定追加/出庫の時)
Dim xBeforeCount
Dim xTourokuCount

	afKoushin = False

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

	Select Case Cstr(apintNyuryokuKbn)
		Case "0","1","4"
		'入庫追加・入庫更新・出庫
			'G_卸在庫入出庫F ﾓｰﾄﾞ
			xMode = "0"
			If Cstr(apintNyuryokuKbn) <> "1" Then
				xTourokuFlg = 1
			End If
			
		Case "2","3"
		'入庫予定追加・入庫予定更新
			'G_卸在庫入庫予定F ﾓｰﾄﾞ
			xMode = "1"
			If Cstr(apintNyuryokuKbn) = "2" Then
				xTourokuFlg = 1
			End If

		Case "5"
		'棚卸(帳残)
			'G_卸在庫帳残F ﾓｰﾄﾞ
			xMode = "2"

		Case "6"
		'引当変更
	End Select
	
	If Cstr(apintMikakuteiFlg) = "1" Then
	'未確定検索時
		'G_卸在庫入出庫F ﾓｰﾄﾞ
		xMode = "0"
	End If

	'!!!ﾄﾗﾝｻﾞｸｼｮﾝ開始!!!
	objConn.BeginTrans

	'ﾙｰﾌﾟ開始
	For xIdx = 0 To Ubound(apstrWorkData,2)

		If ( asSetNullExchange(apstrWorkData(P_CON_COUNT,xIdx) ,0) = "" ) Or _
		   ( xTourokuFlg = 1 And Cstr(apstrWorkData(P_CON_TOUROKU_FLG,xIdx)) = "0" And apstrWorkData(P_CON_COUNT,xIdx) = "0" ) Then
		'「数量=""の時」 または
		'「入庫追加/入庫予定追加/出庫 かつ 登録済ﾌﾗｸﾞ=0 かつ 数量=0」は登録処理しない
		Else
		'登録処理を行なう
			xBeforeCount = 0
			'ﾃﾞｰﾀ存在ﾁｪｯｸ
			Select Case afChkDataExist(xIdx ,xMode ,apstrWorkData(P_CON_TAISHOUBI,xIdx) ,0 ,xBeforeCount)
				Case SQL_NG
				'ｴﾗｰ
					objConn.RollbackTrans
					Exit Function

				Case SQL_DATA_NONE
				'ﾃﾞｰﾀ無し→登録処理
					If Not afInsertTable(xIdx ,xMode ,apstrWorkData(P_CON_COUNT,xIdx) ,apstrWorkData(P_CON_TAISHOUBI,xIdx) ,0) Then
						objConn.RollbackTrans
						Exit Function
					End If

				Case SQL_SUCCESS
				'ﾃﾞｰﾀ有り→更新処理
					xTourokuCount = apstrWorkData(P_CON_COUNT,xIdx)
					If Cstr(apintNyuryokuKbn) = "0" Or Cstr(apintNyuryokuKbn) = "2" Then
						'追記ﾓｰﾄﾞ時、以前の数量と入力した数量の合算値を登録する
						xTourokuCount = Ccur(xTourokuCount) + Ccur(xBeforeCount)
					End If
					If Not afUpdateTable(xIdx ,xMode ,xTourokuCount ,apstrWorkData(P_CON_TAISHOUBI,xIdx) ,0) Then
						objConn.RollbackTrans
						Exit Function
					End If
			End Select
		
			'帳残Fの調整処理
			If xMode <> "1" Then
			'G_卸在庫入庫予定F ﾓｰﾄﾞ以外
				If Not afChouzan(xIdx) Then
					objConn.RollbackTrans
					Exit Function
				End If
			End If
		End If
	Next

	If Cstr(apintMikakuteiFlg) = "1" Then
	'未確定検索時
		'卸在庫入庫予定Fの更新ﾌﾗｸﾞを一括更新処理
		If Not afUpdateYotei() Then
			objConn.RollbackTrans
			Exit Function
		End If
	End If

	'!!!ﾄﾗﾝｻﾞｸｼｮﾝ終了!!!
	objConn.CommitTrans

	afKoushin = True

End Function
%>

<%
Function afChkDataExist(vIdx ,vMode ,vDate ,vChouzanFlg ,ByRef rCount)
'************************************************************************
'*  関数名　　: Function afChkDataExist()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ存在ﾁｪｯｸ
'*  引数　　　: vIdx        : ｲﾝﾃﾞｯｸｽ
'*  　　　　　: vMode       : 調査するﾓｰﾄﾞ(0:G_卸在庫入出庫F / 1:G_卸在庫入庫予定F / 2:G_卸在庫帳残F)
'*  　　　　　: vDate       : 調査する年月日
'*  　　　　　: vChouzanFlg : 帳残ﾌﾗｸﾞ(0:通常登録 / 1:帳残調整ﾃﾞｰﾀ登録)
'*  　　　　　: rCount      : 登録前の数量(戻り値)
'*  戻り値　　: SQL_SUCCESS:ﾃﾞｰﾀ有り / SQL_DATA_NONE:ﾃﾞｰﾀ無し / SQL_NG:ｴﾗｰ
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql
Dim xResult

	xSql = ""
	'* FROM(個別) *
	Select Case Cstr(vMode)
		Case "0"
			xSql = xSql & " SELECT TOP(1)数量 "
			xSql = xSql & "   FROM G_卸在庫入出庫F"
		Case "1"
			xSql = xSql & " SELECT TOP(1) CASE WHEN 入庫確定ﾌﾗｸﾞ = 0 THEN 数量 ELSE 0 END AS 数量"
			xSql = xSql & "   FROM G_卸在庫入庫予定F"
		Case "2"
			xSql = xSql & " SELECT TOP(1)理論残 "
			xSql = xSql & "   FROM G_卸在庫帳残F"
	End Select
	'* WHERE(共通) *
	xSql = xSql & "  WHERE 仕入先CD = " & apstrWorkData(P_CON_SHIIRE_CD,vIdx)
	xSql = xSql & "    AND 業者食材CD = '" & apstrWorkData(P_CON_G_SHOKU_CD,vIdx) & "'"
	xSql = xSql & "    AND 賞味期限 = '" & apstrWorkData(P_CON_SHOUMIKIGEN,vIdx) & "'"
	xSql = xSql & "    AND ﾛｯﾄ番号 = '" & apstrWorkData(P_CON_LOT_NO,vIdx) & "'"
	xSql = xSql & "    AND 営業所CD = " & apstrWorkData(P_CON_EIGYO_CD,vIdx)
	xSql = xSql & "    AND 企業CD = " & apstrWorkData(P_CON_KIGYO_CD,vIdx)
	xSql = xSql & "    AND 年月日 = '" & vDate & "'"
	'* WHERE(個別) *
	Select Case Cstr(vMode)
		Case "0","1"
		'G_卸在庫入出庫F・G_卸在庫入庫予定F
			If Cstr(vChouzanFlg) <> "1" Then
			'通常検索
				xSql = xSql & "    AND ﾃﾞｰﾀ種別 = '" & apstrWorkData(P_CON_KUBUN,vIdx) & "'"
				xSql = xSql & "    AND ﾃﾞｰﾀ区分 = " & apstrWorkData(P_CON_SHOUSAI,vIdx)
			Else
			'帳残ﾃﾞｰﾀ検索
				xSql = xSql & "    AND ﾃﾞｰﾀ種別 = 'C'"
				xSql = xSql & "    AND ﾃﾞｰﾀ区分 = 4"
			End If
	End Select

	'ﾃﾞｰﾀ検索処理
	xResult = cfGetSearchData(xSql,rCount,False)
	Select Case xResult
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.number, "afChkDataExist(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asMakeMsgHtml(99)
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り
	End Select
	
	'戻り値ｾｯﾄ
	afChkDataExist = xResult

End Function
%>

<%
Function afInsertTable(vIdx ,vMode ,vCount ,vDate ,vChouzanFlg)
'************************************************************************
'*  関数名　　: Function afInsertTable()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ登録処理
'*  引数　　　: vIdx        : ｲﾝﾃﾞｯｸｽ
'*  　　　　　: vMode       : 登録するﾓｰﾄﾞ(0:G_卸在庫入出庫F / 1:G_卸在庫入庫予定F / 2:G_卸在庫帳残F)
'*  　　　　　: vCount      : 登録する数量
'*  　　　　　: vDate       : 登録する年月日
'*  　　　　　: vChouzanFlg : 帳残ﾌﾗｸﾞ(0:通常登録 / 1:帳残調整ﾃﾞｰﾀ登録)
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql
Dim xTable

On Error Resume Next

	afInsertTable = False

	'登録するﾃｰﾌﾞﾙ設定
	Select Case Cstr(vMode)
		Case "0"
			xTable = "G_卸在庫入出庫F"
		Case "1"
			xTable = "G_卸在庫入庫予定F"
		Case "2"
			xTable = "G_卸在庫帳残F"
	End Select

	'* SQL文 *
	xSql = ""
	xSql = xSql & " INSERT INTO " & xTable
	xSql = xSql & " ("
	'* 項目(個別) *
	Select Case Cstr(vMode)
		Case "0","1"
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
			If Cstr(vMode) = "1" Then
				xSql = xSql & ",入庫確定ﾌﾗｸﾞ"
				xSql = xSql & ",入庫確定日時"
			End If
		Case "2"
			xSql = xSql & " 仕入先CD"
			xSql = xSql & ",業者食材CD"
			xSql = xSql & ",賞味期限"
			xSql = xSql & ",ﾛｯﾄ番号"
			xSql = xSql & ",営業所CD"
			xSql = xSql & ",企業CD"
			xSql = xSql & ",年月日"
			xSql = xSql & ",理論残"
			xSql = xSql & ",ﾕｰｻﾞID"
			xSql = xSql & ",更新日付"
	End Select
	xSql = xSql & ")VALUES("
	'* VALUES(個別) *
	Select Case Cstr(vMode)
		Case "0","1"
			xSql = xSql & " "  & apstrWorkData(P_CON_SHIIRE_CD,vIdx)		'仕入先CD
			xSql = xSql & ",'" & apstrWorkData(P_CON_G_SHOKU_CD,vIdx) & "'"	'業者食材CD
			xSql = xSql & ",'" & apstrWorkData(P_CON_SHOUMIKIGEN,vIdx) & "'"'賞味期限
			xSql = xSql & ",'" & apstrWorkData(P_CON_LOT_NO,vIdx) & "'"		'ﾛｯﾄ番号
			If Cstr(vChouzanFlg) <> "1" Then
			'通常登録
				xSql = xSql & ",'" & apstrWorkData(P_CON_KUBUN,vIdx) & "'"	'ﾃﾞｰﾀ種別
				xSql = xSql & ","  & apstrWorkData(P_CON_SHOUSAI,vIdx)		'ﾃﾞｰﾀ区分
			Else
			'帳残ﾃﾞｰﾀ登録
				xSql = xSql & ",'C'"										'ﾃﾞｰﾀ種別
				xSql = xSql & ",4"											'ﾃﾞｰﾀ区分
			End If
			xSql = xSql & ","  & apstrWorkData(P_CON_EIGYO_CD,vIdx)			'営業所CD
			xSql = xSql & ","  & apstrWorkData(P_CON_KIGYO_CD,vIdx)			'企業CD
			xSql = xSql & ",'" & vDate & "'"								'年月日
			If Cstr(apstrWorkData(P_CON_KUBUN,vIdx)) = "S" And Cstr(vChouzanFlg) <> "1" Then
				xSql = xSql & ","  & vCount & "*(-1)"						'数量
			Else
				xSql = xSql & ","  & vCount									'数量
			End If
			xSql = xSql & ",'" & apstrUserId & "'"							'ﾕｰｻﾞID
			xSql = xSql & ",'" & apstrTblCreateDate & "'"					'更新日付
			If Cstr(vMode) = "1" Then
				xSql = xSql & ",0"											'入庫確定ﾌﾗｸﾞ
				xSql = xSql & ",''"											'入庫確定日時
			End If
		Case "2"
			xSql = xSql & " "  & apstrWorkData(P_CON_SHIIRE_CD,vIdx)		'仕入先CD
			xSql = xSql & ",'" & apstrWorkData(P_CON_G_SHOKU_CD,vIdx) & "'"	'業者食材CD
			xSql = xSql & ",'" & apstrWorkData(P_CON_SHOUMIKIGEN,vIdx) & "'"'賞味期限
			xSql = xSql & ",'" & apstrWorkData(P_CON_LOT_NO,vIdx) & "'"		'ﾛｯﾄ番号
			xSql = xSql & ","  & apstrWorkData(P_CON_EIGYO_CD,vIdx)			'営業所CD
			xSql = xSql & ","  & apstrWorkData(P_CON_KIGYO_CD,vIdx)			'企業CD
			xSql = xSql & ",'" & vDate & "'"								'年月日
			xSql = xSql & ","  & vCount										'理論残
			xSql = xSql & ",'" & apstrUserId & "'"							'ﾕｰｻﾞID
			xSql = xSql & ",'" & apstrTblCreateDate & "'"					'更新日付
	End Select
	xSql = xSql & ")"

	objConn.execute xSql
	If err<>0 Then
	'ｴﾗｰ時
		Call csOutputLogTxt(Err.number, "afInsertTable(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asMakeMsgHtml(99)
		Exit Function
	Else
	'ActionLogの出力
		Call csPutActionLog("action_asp","登録",xSql,Session("PROCID"),apstrLoginType,aplngLoginCd)
	End If

	afInsertTable = True

End Function
%>

<%
Function afUpdateTable(vIdx ,vMode ,vCount ,vDate ,vChouzanFlg)
'************************************************************************
'*  関数名　　: Function afUpdateTable()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ更新処理
'*  引数　　　: vIdx        : ｲﾝﾃﾞｯｸｽ
'*  　　　　　: vMode       : 登録するﾓｰﾄﾞ(0:G_卸在庫入出庫F / 1:G_卸在庫入庫予定F / 2:G_卸在庫帳残F)
'*  　　　　　: vCount      : 登録する数量
'*  　　　　　: vDate       : 登録する年月日
'*  　　　　　: vChouzanFlg : 帳残ﾌﾗｸﾞ(0:通常登録 / 1:帳残調整ﾃﾞｰﾀ登録)
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql
Dim xTable
Dim xKoumoku

On Error Resume Next

	afUpdateTable = False

	'登録するﾃｰﾌﾞﾙ設定
	Select Case Cstr(vMode)
		Case "0"
			xTable = "G_卸在庫入出庫F"
			xKoumoku = "数量"
		Case "1"
			xTable = "G_卸在庫入庫予定F"
			xKoumoku = "数量"
		Case "2"
			xTable = "G_卸在庫帳残F"
			xKoumoku = "理論残"
	End Select

	xSql = ""
	xSql = xSql & " UPDATE " & xTable
	If Cstr(apstrWorkData(P_CON_KUBUN,vIdx)) = "S" And Cstr(vChouzanFlg) <> "1" Then
		xSql = xSql & " SET " & xKoumoku & " = " & vCount & "*(-1)"
	Else
		xSql = xSql & " SET " & xKoumoku & " = " & vCount
	End If
	xSql = xSql & "    ,ﾕｰｻﾞID = '" & apstrUserId & "'"
	xSql = xSql & "    ,更新日付 = '" & apstrTblCreateDate & "'"
	If Cstr(vMode) = "1" Then
		'入庫予定F
		xSql = xSql & "    ,入庫確定ﾌﾗｸﾞ = 0"
	End If
	'* WHERE(共通) *
	xSql = xSql & "  WHERE 仕入先CD = " & apstrWorkData(P_CON_SHIIRE_CD,vIdx)
	xSql = xSql & "    AND 業者食材CD = '" & apstrWorkData(P_CON_G_SHOKU_CD,vIdx) & "'"
	xSql = xSql & "    AND 賞味期限 = '" & apstrWorkData(P_CON_SHOUMIKIGEN,vIdx) & "'"
	xSql = xSql & "    AND ﾛｯﾄ番号 = '" & apstrWorkData(P_CON_LOT_NO,vIdx) & "'"
	xSql = xSql & "    AND 営業所CD = " & apstrWorkData(P_CON_EIGYO_CD,vIdx)
	xSql = xSql & "    AND 企業CD = " & apstrWorkData(P_CON_KIGYO_CD,vIdx)
	xSql = xSql & "    AND 年月日 = '" & vDate & "'"
	'* WHERE(個別) *
	Select Case Cstr(vMode)
		Case "0","1"
			If Cstr(vChouzanFlg) <> "1" Then
			'通常登録
				xSql = xSql & "    AND ﾃﾞｰﾀ種別 = '" & apstrWorkData(P_CON_KUBUN,vIdx) & "'"
				xSql = xSql & "    AND ﾃﾞｰﾀ区分 = " & apstrWorkData(P_CON_SHOUSAI,vIdx)
			Else
			'帳残ﾃﾞｰﾀ登録
				xSql = xSql & "    AND ﾃﾞｰﾀ種別 = 'C'"
				xSql = xSql & "    AND ﾃﾞｰﾀ区分 = 4"
			End If
	End Select

	objConn.execute xSql
	If err<>0 Then
	'ｴﾗｰ時
		Call csOutputLogTxt(Err.number, "afUpdateTable(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asMakeMsgHtml(99)
		Exit Function
	Else
	'ActionLogの出力
		Call csPutActionLog("action_asp","更新",xSql,Session("PROCID"),apstrLoginType,aplngLoginCd)
	End If

	afUpdateTable = True

End Function
%>

<%
Function afChouzan(vIdx)
'************************************************************************
'*  関数名　　: Function afChouzan()
'*  版数　　　: 001
'*  機能概要　: 帳残調整処理
'*  引数　　　: vIdx:ｲﾝﾃﾞｯｸｽ
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xDummyCount
Dim xEigyoCd
Dim xOldDate		'前回の棚卸年月
Dim xOldTanaoroshi	'前回の棚卸数
Dim xOldSum			'前回の合計数量
Dim xTourokuCount	'登録する数量
Dim xChouzanFlg		'帳残ﾌﾗｸﾞ(棚卸による帳残調整ﾌﾗｸﾞ 0:入庫・出庫など 1:棚卸)
Dim xChouzanDate	'未来の調整した年月


	'初期設定
	afChouzan = False
	xChouzanFlg = 0

	If Cstr(apintNyuryokuKbn) = "5" Then
	'Ⅰ棚卸時は過去分の帳残調整を行う

		'帳残ﾌﾗｸﾞを立てる
		xChouzanFlg = 1

		'ﾛｸﾞｲﾝ営業所の設定
		If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
			'仕入先ﾛｸﾞｲﾝ時,ﾛｸﾞｲﾝ営業所CDをｾｯﾄ
			xEigyoCd = aplngBrcCd
		Else
			'企業ﾛｸﾞｲﾝ時,ﾜｰｸの値を営業所CDにｾｯﾄ
			xEigyoCd = apstrWorkData(P_CON_EIGYO_CD,vIdx)
		End If

		'Ⅰ過去分の調整
		'**Ⅰ-① G_卸在庫帳残Fから、前回棚卸の年月日を取得 ************
		xSql = ""
		xSql = xSql & " SELECT TOP(1) 年月日,理論残"
		xSql = xSql & "   FROM G_卸在庫帳残F"
		xSql = xSql & "  WHERE 仕入先CD = " & apstrWorkData(P_CON_SHIIRE_CD,vIdx)
		xSql = xSql & "    AND 業者食材CD = '" & apstrWorkData(P_CON_G_SHOKU_CD,vIdx) & "'"
		xSql = xSql & "    AND 賞味期限 = '" & apstrWorkData(P_CON_SHOUMIKIGEN,vIdx) & "'"
		xSql = xSql & "    AND ﾛｯﾄ番号 = '" & apstrWorkData(P_CON_LOT_NO,vIdx) & "'"
		xSql = xSql & "    AND 営業所CD = " & apstrWorkData(P_CON_EIGYO_CD,vIdx)
		xSql = xSql & "    AND 企業CD = " & apstrWorkData(P_CON_KIGYO_CD,vIdx)
		xSql = xSql & "    AND 年月日 < '" & apstrWorkData(P_CON_TAISHOUBI,vIdx) & "'"
		xSql = xSql & "  ORDER BY 年月日 DESC"
		Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
			Case SQL_NG
			'ｴﾗｰ
				Call csOutputLogTxt(Err.number, "afChouzan(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Call asMakeMsgHtml(99)
				Exit Function
			Case SQL_DATA_NONE
			'ﾃﾞｰﾀ無し
				'ﾃﾞｰﾀ無し時は最小値をｾｯﾄ
				xOldDate       = "0000/00/00"
				xOldTanaoroshi = 0
				
			Case SQL_SUCCESS
			'ﾃﾞｰﾀ有り
				xOldDate       = xData(0,0)
				xOldTanaoroshi = xData(1,0)

		End Select
	
		'**Ⅰ-② G_卸在庫入出庫Fから、該当範囲の合計数量を取得 ************
		xSql = ""
		xSql = xSql & " SELECT SUM(ISNULL(G_卸在庫入出庫F.数量,0))"
		xSql = xSql & "   FROM G_卸在庫入出庫F"
		'M_食材在庫情報_卸をJOIN(在庫管理区分2を見るため)
		xSql = xSql & "   LEFT JOIN (SELECT M_食材在庫情報_卸.業者CD"
		xSql = xSql & "                    ,M_食材在庫情報_卸.業者食材CD"
		If Cstr(Trim(apstrWorkData(P_CON_KIGYO_CD,vIdx))) <> "0" Then
			xSql = xSql & "                    ,M_食材在庫情報_卸.企業CD"
		End If
		xSql = xSql & "                    ,M_食材在庫情報_卸.在庫管理区分2"
		xSql = xSql & "                FROM M_食材在庫情報_卸"
		xSql = xSql & "               GROUP BY M_食材在庫情報_卸.業者CD"
		xSql = xSql & "                       ,M_食材在庫情報_卸.業者食材CD"
		If Cstr(Trim(apstrWorkData(P_CON_KIGYO_CD,vIdx))) <> "0" Then
			xSql = xSql & "                       ,M_食材在庫情報_卸.企業CD"
		End If
		xSql = xSql & "                       ,M_食材在庫情報_卸.在庫管理区分2"
		xSql = xSql & "             ) M_食材在庫情報_卸"
		xSql = xSql & "     ON M_食材在庫情報_卸.業者CD = G_卸在庫入出庫F.仕入先CD"
		xSql = xSql & "    AND M_食材在庫情報_卸.業者食材CD = G_卸在庫入出庫F.業者食材CD"
		If Cstr(Trim(apstrWorkData(P_CON_KIGYO_CD,vIdx))) <> "0" Then
			xSql = xSql & "    AND M_食材在庫情報_卸.企業CD = G_卸在庫入出庫F.企業CD"
		End If
		xSql = xSql & "  WHERE G_卸在庫入出庫F.仕入先CD = " & apstrWorkData(P_CON_SHIIRE_CD,vIdx)
		xSql = xSql & "    AND G_卸在庫入出庫F.業者食材CD = '" & apstrWorkData(P_CON_G_SHOKU_CD,vIdx) & "'"
		xSql = xSql & "    AND G_卸在庫入出庫F.賞味期限 = '" & apstrWorkData(P_CON_SHOUMIKIGEN,vIdx) & "'"
		xSql = xSql & "    AND G_卸在庫入出庫F.ﾛｯﾄ番号 = '" & apstrWorkData(P_CON_LOT_NO,vIdx) & "'"
		xSql = xSql & "    AND CASE WHEN M_食材在庫情報_卸.在庫管理区分2 = 0 THEN G_卸在庫入出庫F.営業所CD ELSE 0 END"
		xSql = xSql & "        = "
		xSql = xSql & "        CASE WHEN M_食材在庫情報_卸.在庫管理区分2 = 0 THEN " & xEigyoCd & " ELSE 0 END"
		If Cstr(Trim(apstrWorkData(P_CON_KIGYO_CD,vIdx))) <> "0" Then
		'企業単位の場合のみ、企業CDを条件に
			xSql = xSql & "    AND G_卸在庫入出庫F.企業CD = " & apstrWorkData(P_CON_KIGYO_CD,vIdx)
		End If
		xSql = xSql & "    AND G_卸在庫入出庫F.年月日 > '" & xOldDate & "'"
		xSql = xSql & "    AND G_卸在庫入出庫F.年月日 <= '" & apstrWorkData(P_CON_TAISHOUBI,vIdx) & "'"
		xSql = xSql & "    AND G_卸在庫入出庫F.ﾃﾞｰﾀ種別 <> 'C'"
		xSql = xSql & "  GROUP BY G_卸在庫入出庫F.仕入先CD"
		xSql = xSql & "          ,G_卸在庫入出庫F.業者食材CD"
		xSql = xSql & "          ,G_卸在庫入出庫F.賞味期限"
		xSql = xSql & "          ,G_卸在庫入出庫F.ﾛｯﾄ番号"
		xSql = xSql & "          ,CASE WHEN M_食材在庫情報_卸.在庫管理区分2 = 0 THEN G_卸在庫入出庫F.営業所CD ELSE 0 END"
		If Cstr(Trim(apstrWorkData(P_CON_KIGYO_CD,vIdx))) <> "0" Then
			xSql = xSql & "          ,G_卸在庫入出庫F.企業CD"
		End If
		Select Case cfGetSearchData(xSql,xOldSum,False)
			Case SQL_NG
			'ｴﾗｰ
				Call csOutputLogTxt(Err.number, "afChouzan(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Call asMakeMsgHtml(99)
				Exit Function
			Case SQL_DATA_NONE
			'ﾃﾞｰﾀ無し
				xOldSum = 0
			Case SQL_SUCCESS
			'ﾃﾞｰﾀ有り
		End Select
	

		'登録する数量ｾｯﾄ
		xTourokuCount = Ccur(apstrWorkData(P_CON_COUNT,vIdx)) - ( Ccur(xOldSum) + Ccur(xOldTanaoroshi) )

		'**Ⅰ-③ G_卸在庫入出庫Fに、帳残ﾃﾞｰﾀとして登録 ************
		'ﾃﾞｰﾀ存在ﾁｪｯｸ
		Select Case afChkDataExist(vIdx ,0 ,apstrWorkData(P_CON_TAISHOUBI,vIdx) ,1 ,xDummyCount)
			Case SQL_NG
			'ｴﾗｰ
				Exit Function

			Case SQL_DATA_NONE
			'ﾃﾞｰﾀ無し→登録処理
				If Not afInsertTable(vIdx ,0 ,xTourokuCount ,apstrWorkData(P_CON_TAISHOUBI,vIdx) ,1) Then
					Exit Function
				End If

			Case SQL_SUCCESS
			'ﾃﾞｰﾀ有り→更新処理
				If Not afUpdateTable(vIdx ,0 ,xTourokuCount ,apstrWorkData(P_CON_TAISHOUBI,vIdx) ,1) Then
					Exit Function
				End If
		End Select
	End If

	'Ⅱ未来分の調整
	'**Ⅱ-① 未来分の帳残調整数量を取得 ************
	If afSetMiraiChouzan(apstrWorkData(P_CON_SHIIRE_CD,vIdx) , apstrWorkData(P_CON_G_SHOKU_CD,vIdx) , _
	                     apstrWorkData(P_CON_SHOUMIKIGEN,vIdx) , apstrWorkData(P_CON_LOT_NO,vIdx) , _
	                     apstrWorkData(P_CON_EIGYO_CD,vIdx) , apstrWorkData(P_CON_KIGYO_CD,vIdx) , _
	                     apstrWorkData(P_CON_TAISHOUBI,vIdx) , _
	                     xTourokuCount , xChouzanDate , xChouzanFlg , apstrWorkData(P_CON_COUNT,vIdx) ) = False Then
		Call asMakeMsgHtml(99)
		Exit Function
	End If
	
	'**Ⅱ-② 未来分の帳残調整が必要の場合、G_卸在庫入出庫Fに帳残ﾃﾞｰﾀとして更新 ************
	If Cstr(xTourokuCount) <> "" And Cstr(xChouzanDate) <> "" Then
		'ﾃﾞｰﾀ存在ﾁｪｯｸ
		Select Case afChkDataExist(vIdx ,0 ,xChouzanDate ,1 ,xDummyCount)
			Case SQL_NG
			'ｴﾗｰ
				Exit Function

			Case SQL_DATA_NONE
			'ﾃﾞｰﾀ無し→登録処理
				If Not afInsertTable(vIdx ,0 ,xTourokuCount ,xChouzanDate ,1) Then
					Exit Function
				End If

			Case SQL_SUCCESS
			'ﾃﾞｰﾀ有り→更新処理
				If Not afUpdateTable(vIdx ,0 ,xTourokuCount ,xChouzanDate ,1) Then
					Exit Function
				End If
		End Select
	End If

	afChouzan = True

End Function
%>

<%
Function afUpdateYotei()
'************************************************************************
'*  関数名　　: Function afUpdateYotei()
'*  版数　　　: 001
'*  機能概要　: G_卸在庫入庫予定F 確定ﾌﾗｸﾞ処理(検索条件を用いて一括確定処理)
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql

On Error Resume Next

	afUpdateYotei = False

	xSql = ""
	'**UPDATE**
	xSql = xSql & " UPDATE G_卸在庫入庫予定F"
	xSql = xSql & "    SET 入庫確定ﾌﾗｸﾞ = 1"
	xSql = xSql & "       ,入庫確定日時 = '" & apstrTblCreateDate & "'"
	xSql = xSql & "       ,ﾕｰｻﾞID = '" & apstrUserId & "'"
	xSql = xSql & "       ,更新日付 = '" & apstrTblCreateDate & "'"
	xSql = xSql & "   FROM G_卸在庫入庫予定F"
	'**JOIN**
	xSql = xSql & "  INNER JOIN "
	If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
	'仕入先ﾛｸﾞｲﾝ時
	'企業単位の食材はそのまま、食材単位の食材は1ﾚｺｰﾄﾞにまとめて用いる
		xSql = xSql & "        ("
		xSql = xSql & "         SELECT 業者CD,業者食材CD,企業CD,在庫管理区分1,在庫管理区分2,在庫管理期間開始日,在庫管理期間終了日"
		xSql = xSql & "           FROM M_食材在庫情報_卸"
		xSql = xSql & "          WHERE 業者CD = " & aplngLoginCd
		If Cstr(apstrSelKigyo) <> "NOSELECT" Then
			xSql = xSql & "            AND 企業CD = " & apstrSelKigyo
		End If
		xSql = xSql & "            AND 在庫管理区分1 = 1"
		xSql = xSql & "          UNION ALL"
		xSql = xSql & "         SELECT 業者CD,業者食材CD,MAX(企業CD),在庫管理区分1,在庫管理区分2,MAX(在庫管理期間開始日),MAX(在庫管理期間終了日)"
		xSql = xSql & "           FROM M_食材在庫情報_卸"
		xSql = xSql & "          WHERE 業者CD = " & aplngLoginCd
		If Cstr(apstrSelKigyo) <> "NOSELECT" Then
			xSql = xSql & "            AND 企業CD = " & apstrSelKigyo
		End If
		xSql = xSql & "            AND 在庫管理区分1 = 2"
		xSql = xSql & "          GROUP BY 業者CD,業者食材CD,在庫管理区分1,在庫管理区分2"
		xSql = xSql & "        ) M_食材在庫情報_卸"
	Else
	'企業ﾛｸﾞｲﾝ時
	'企業単位のみなので、ﾏｽﾀをそのまま用いる
		xSql = xSql & "        M_食材在庫情報_卸"
	End If
	xSql = xSql & "     ON G_卸在庫入庫予定F.仕入先CD = M_食材在庫情報_卸.業者CD"
	xSql = xSql & "    AND G_卸在庫入庫予定F.企業CD = CASE WHEN M_食材在庫情報_卸.在庫管理区分1 = 2"
	xSql = xSql & "                                        THEN 0"
	xSql = xSql & "                                        ELSE M_食材在庫情報_卸.企業CD END"
	xSql = xSql & "    AND G_卸在庫入庫予定F.業者食材CD = M_食材在庫情報_卸.業者食材CD"
	'**JOIN**
	xSql = xSql & "  INNER JOIN M_業者企業食材"
	xSql = xSql & "     ON M_食材在庫情報_卸.業者CD = M_業者企業食材.業者CD"
	xSql = xSql & "    AND M_食材在庫情報_卸.企業CD = M_業者企業食材.企業CD"
	xSql = xSql & "    AND M_食材在庫情報_卸.業者食材CD = M_業者企業食材.業者食材CD"
	'**WHERE**
	xSql = xSql & "  WHERE M_食材在庫情報_卸.在庫管理区分1 <> 0"
	xSql = xSql & "    AND ISNULL(M_食材在庫情報_卸.在庫管理期間開始日,'0000/00/00') <= '" & apstrTaishoubi & "'"
	xSql = xSql & "    AND ISNULL(M_食材在庫情報_卸.在庫管理期間終了日,'9999/99/99') >= '" & apstrTaishoubi & "'"
	xSql = xSql & "    AND G_卸在庫入庫予定F.ﾃﾞｰﾀ種別 = 'N'"
	xSql = xSql & "    AND G_卸在庫入庫予定F.ﾃﾞｰﾀ区分 = " & apintSelNyuryoku
	xSql = xSql & "    AND G_卸在庫入庫予定F.入庫確定ﾌﾗｸﾞ = 0"
	xSql = xSql & "    AND G_卸在庫入庫予定F.年月日 = '" & apstrTaishoubi & "'"
	If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
		'仕入先ﾛｸﾞｲﾝ時
		xSql = xSql & "    AND M_食材在庫情報_卸.業者CD = " & aplngLoginCd
		xSql = xSql & "    AND G_卸在庫入庫予定F.営業所CD = CASE WHEN M_食材在庫情報_卸.在庫管理区分2 = 0"
		xSql = xSql & "                                          THEN " & aplngBrcCd
		xSql = xSql & "                                          ELSE 0 END"
		If Cstr(apstrShokuCdFrom) <> "" Then
			xSql = xSql & "    AND M_業者企業食材.業者食材CD >= '" & apstrShokuCdFrom & "'"
		End If
		If Cstr(apstrShokuCdTo) <> "" Then
			xSql = xSql & "    AND M_業者企業食材.業者食材CD <= '" & apstrShokuCdTo & "'"
		End If
		If Cstr(apstrShokuName) <> "" Then
			xSql = xSql & "    AND M_業者企業食材.業者食材名称 LIKE '%" & apstrShokuName & "%'"
		End If
	Else
		'企業ﾛｸﾞｲﾝ時
		xSql = xSql & "    AND M_食材在庫情報_卸.在庫管理区分1 = 1"
		xSql = xSql & "    AND M_食材在庫情報_卸.在庫管理区分2 = 1"
		xSql = xSql & "    AND M_食材在庫情報_卸.企業CD = " & aplngLoginCd
		If Cstr(apstrSelShiire) <> "NOSELECT" Then
			xSql = xSql & "    AND M_食材在庫情報_卸.業者CD = " & apstrSelShiire
		End If
		xSql = xSql & "    AND G_卸在庫入庫予定F.営業所CD = 0"
		If Cstr(apstrShokuCdFrom) <> "" Then
			xSql = xSql & "    AND M_業者企業食材.企業食材CD >= '" & apstrShokuCdFrom & "'"
		End If
		If Cstr(apstrShokuCdTo) <> "" Then
			xSql = xSql & "    AND M_業者企業食材.企業食材CD <= '" & apstrShokuCdTo & "'"
		End If
		If Cstr(apstrShokuName) <> "" Then
			xSql = xSql & "    AND M_業者企業食材.企業食材名称 LIKE '%" & apstrShokuName & "%'"
		End If
	End If
	If apstrShoumiKigen <> "" Then
		xSql = xSql & "    AND G_卸在庫入庫予定F.賞味期限 = '" & apstrShoumiKigen & "'"
	End If
	If apstrLotNoFrom <> "" Then
		xSql = xSql & "    AND G_卸在庫入庫予定F.ﾛｯﾄ番号 >= '" & apstrLotNoFrom & "'"
	End If
	If apstrLotNoTo <> "" Then
		xSql = xSql & "    AND G_卸在庫入庫予定F.ﾛｯﾄ番号 <= '" & apstrLotNoTo & "'"
	End If

	objConn.execute xSql
	If err<>0 Then
	'ｴﾗｰ時
		Call csOutputLogTxt(Err.number, "afUpdateYotei(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asMakeMsgHtml(99)
		Exit Function
	Else
	'ActionLogの出力
		Call csPutActionLog("action_asp","更新",xSql,Session("PROCID"),apstrLoginType,aplngLoginCd)
	End If

	afUpdateYotei = True

End Function
%>

<%
Sub asMakeHtml()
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
Dim xButtonBack
Dim xButtonNext
Dim xModeMessage
Dim xCountTitle
Dim xKigyoShiireTitle
Dim xInputIdx
Dim xBackKigyoCd
Dim xTitleFontStyle
Dim xTitleText
Dim xEditFlg
Dim xShoumiKigen
'ﾃｰﾌﾞﾙ項目WIDTH
Dim xShokuWidth
Dim xLotWidth
Dim xDateWidth
Dim xDenpyoWidth
Dim xRironWidth
Dim xCountWidth
Dim xSumiCountWidth


	'*** 各種設定 ***
	'// 次へ前へボタン //
	Select Case apstrWorkResult
		Case BUTTON_NEXT
		'次へボタン
			xButtonBack="&nbsp;"
			xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='height: 23px; width: 80px' onclick='asSetNextPage(1);'>"
		Case BUTTON_BACK
		'前へボタン
			xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='height: 23px; width: 80px' onclick='asSetNextPage(2);'>"
			xButtonNext="&nbsp;"
		Case BUTTON_BOTH
		'両ボタン
			xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='height: 23px; width: 80px' onclick='asSetNextPage(2);'>"
			xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='height: 23px; width: 80px' onclick='asSetNextPage(1);'>"
		Case Else
		'ボタン無し
			xButtonBack="&nbsp;"
			xButtonNext="&nbsp;"
	End Select

	'// 入力ﾓｰﾄﾞﾀｲﾄﾙ //
	Select Case Cstr(apintNyuryokuKbn)
		Case "0","2"
		'入庫追加・入庫予定追加
			If Cstr(apintNyuryokuKbn) = "0" Then
				xModeMessage	= "入庫(追加モード)"
			Else
				xModeMessage	= "入庫予定(追加モード)"
			End If
			xCountTitle     = "入力済数量"
			xShokuWidth		= "200px"
			xLotWidth		= "150px"
			xDateWidth		= "200px"
			xDenpyoWidth	= "0"
			xRironWidth		= "0"
			xCountWidth		= "80px"
			xSumiCountWidth	= "75px"
			If Cstr(apintMikakuteiFlg) = "1" Then
			'未確定入力時
				xSumiCountWidth = "0"
				xModeMessage    = "入庫未確定分"
			End If

		Case "1","3"
		'入庫更新・入庫予定更新
			If Cstr(apintNyuryokuKbn) = "1" Then
				xModeMessage	= "入庫(更新モード)"
			Else
				xModeMessage	= "入庫予定(更新モード)"
			End If
			xCountTitle     = "入力済数量"
			xShokuWidth		= "300px"
			xLotWidth		= "150px"
			xDateWidth		= "100px"
			xDenpyoWidth	= "0"
			xRironWidth		= "0"
			xCountWidth		= "80px"
			xSumiCountWidth	= "0"

		Case "4"
		'出庫
			xModeMessage	= "出庫"
			xCountTitle     = "入力済数量"
			xShokuWidth		= "300px"
			xLotWidth		= "150px"
			xDateWidth		= "100px"
			xDenpyoWidth	= "0"
			xRironWidth		= "75px"
			xCountWidth		= "80px"
			xSumiCountWidth	= "0"

		Case "5"
		'棚卸(帳残)
			xModeMessage	= "棚卸"
			xCountTitle     = "入力済数量"
			xShokuWidth		= "300px"
			xLotWidth		= "150px"
			xDateWidth		= "100px"
			xDenpyoWidth	= "0"
			xRironWidth		= "75px"
			xCountWidth		= "80px"
			xSumiCountWidth	= "0"

		Case "6"
		'引当変更
			xModeMessage    = "引当変更"
			xCountTitle     = "引当数"
			xShokuWidth		= "*"
			xLotWidth		= "0"
			xDateWidth		= "0"
			xDenpyoWidth	= "80px"
			xRironWidth		= "0"
			xCountWidth		= "0"
			xSumiCountWidth	= "75px"

	End Select


	'// ｻﾌﾞﾀｲﾄﾙ文字色 //
	If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
		'仕入先ﾛｸﾞｲﾝ時
		xTitleFontStyle = "color:white;"
		xTitleText = "企業"
	Else
		'企業ﾛｸﾞｲﾝ時
		xTitleFontStyle = ""
		xTitleText = "仕入先"
	End If
%>
<body onload="asSetCommandDisable('<%= apintNyuryokuKbn %>');" onunload="asCloseWindow();parent.fraKensaku.asCloseSubWindow();">

<%'*****カレンダーページ*******************************************%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px; background-color:white;">
</div>

<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">

<table width="100%" border="0" cellspacing="1" cellpadding="0">
<tr><td>
	<table width="100%" align="left" border="0" cellspacing="1" cellpadding="0">
	<tr height="100%" valign="bottom">
		<td align="left" width="150px"><font color="red"><strong><%= xModeMessage %></strong></font></td>
		<td nowrap align="center" width="*">
			<table align="center" border="0" cellpadding="0" cellspacing="0">
			<tr>
				<td align="right" width="80px"><%= xButtonBack %></td>
				<td align="center">
					<table align="center" border="1" cellpadding="0" cellspacing="0" width="300px">
					<tr>
						<td nowrap bgcolor="<% = P_CON_TABLE_TITLE %>" height="21px" align="center">
							<font color="white">件数：</font>
							<font color="white"><strong><% = aplngRecCnt %></strong></font>
							<font color="white">件（</font>
							<select name="selPage" style="width: 45px" onchange="if(afChkKoushin()){asSetMovePage(this.value);}else{this.value=<%=Clng(aplngRecNum)/Clng(apintHyoujiKensu)+1%>;}">
							<%For xIdx=1 To (Clng(aplngRecCnt)+Clng(apintHyoujiKensu)-1)\Clng(apintHyoujiKensu)
								If xIdx = Clng(aplngRecNum)/Clng(apintHyoujiKensu)+1 Then%>
									<option value="<%= xIdx %>" selected><%= xIdx %></option>
							<%	Else%>
									<option value="<%= xIdx %>"><%= xIdx %></option>
							<%	End If
							Next%>
							</select>
							<font color="white"> / <% = (Clng(aplngRecCnt)+Clng(apintHyoujiKensu)-1)\Clng(apintHyoujiKensu) %>ページ）</font>
						</td>
					</tr>
					</table>
				</td>
				<td align="left" width="80px"><%= xButtonNext %></td>
			</tr>
			</table>
		</td>
		<td align="right" width="150px"><input type="button" value="入力リセット" onclick="reset();asCloseWindow();"></td>
	</tr>
	</table>
</td></tr>
<tr><td>
	<table border="1" cellspacing="1" cellpadding="2" align="center" width="100%"
		bordercolor="<%= P_CON_TABLE_BORDERCOLOR %>" 
		bordercolordark="<%= P_CON_TABLE_BORDERCOLORDARK %>"
		bordercolorlight="<%= P_CON_TABLE_BORDERCOLORLIGHT %>">
		<tr height="22px" bgcolor="<%= P_CON_TABLE_TITLE %>" style="color:white;" align="center">
			<td width="90px">食材ｺｰﾄﾞ</td>
			<td width="<%= xShokuWidth %>">食材名称</td>
			<td width="*">規格</td>
		<%If xLotWidth <> "0" Then%>
			<td width="<%= xLotWidth %>">ﾛｯﾄ番号</td>
			<td width="<%= xDateWidth %>">賞味期限</td>
		<%End If%>
		<%If xDenpyoWidth <> "0" Then%>
			<td width="<%= xDenpyoWidth %>">企業伝票番号</td>
		<%End If%>
		<%If xRironWidth <> "0" Then%>
			<td width="<%= xRironWidth %>">理論数</td>
		<%End If%>
		<%If xCountWidth <> "0" Then%>
			<td width="<%= xCountWidth %>">数量</td>
		<%End If%>
		<%If xSumiCountWidth <> "0" Then%>
			<td width="<%= xSumiCountWidth %>"><%= xCountTitle %></td>
		<%End If%>
		</tr>
<!--ループ開始！！-->
<%
xInputIdx = 0
For xIdx = 0 To Ubound(apstrWorkData,2)

	'賞味期限/ﾛｯﾄ番号が編集可能か
	xEditFlg = False
	If (Cstr(apintMikakuteiFlg) = "0" And (Cstr(apintNyuryokuKbn) = "0" Or Cstr(apintNyuryokuKbn) = "2")) _
	   Or (Cstr(apintMikakuteiFlg) = "1" And apstrWorkData(P_CON_LOT_NO,xIdx) = "" And apstrWorkData(P_CON_SHOUMIKIGEN,xIdx) = "9999/99/99") Then
		'入庫追加 Or 入庫予定追加 Or 未確定検索かつﾛｯﾄ番号・賞味期限が空白 の場合、編集可能
		xEditFlg = True
	End If
	'賞味期限表示ﾃｷｽﾄの設定
	xShoumiKigen = apstrWorkData(P_CON_SHOUMIKIGEN,xIdx)
	If xShoumiKigen = "9999/99/99" Then
		xShoumiKigen = ""
	End If

	If Cstr(apstrWorkData(P_CON_DISPLAY_CD,xIdx)) <> Cstr(xBackKigyoCd) Then
	'企業(仕入先)ｺｰﾄﾞでﾌﾞﾚｲｸ
		If Cstr(Trim(apstrWorkData(P_CON_DISPLAY_CD,xIdx))) = "0" Then
		'食材単位(企業CD = 0)
			xKigyoShiireTitle = apstrWorkData(P_CON_DISPLAY_NM,xIdx)
		Else
		'通常
			xKigyoShiireTitle = xTitleText & ":(" & apstrWorkData(P_CON_DISPLAY_CD,xIdx) & ")" & apstrWorkData(P_CON_DISPLAY_NM,xIdx)
		End If%>
		<tr height="22px" bgcolor="<%= P_CON_TABLE_SUBFIELD %>" style="<%= xTitleFontStyle %>">
			<td colspan="9"><%= xKigyoShiireTitle %></td>
		</tr>
<%	End If%>
		<tr height="26px" bgcolor="<%= P_CON_TABLE_FIELD %>">
			<!--食材ｺｰﾄﾞ-->
			<td width="90px" align="right"><%= apstrWorkData(P_CON_SHOKUZAI_CD,xIdx) %></td>
			<!--食材名称-->
			<td width="<%= xShokuWidth %>"><%= apstrWorkData(P_CON_SHOKUZAI_NM,xIdx) %></td>
			<!--規格-->
			<td width="*"><%= cfSetSpace(apstrWorkData(P_CON_KIKAKU,xIdx)) %></td>			
	<%If xLotWidth <> "0" Then%>
			<!--ﾛｯﾄ番号-->
		<%If xEditFlg = True Then%>
			<td width="<%= xLotWidth %>"><input type="text" name="txtInputLotNo" style="width:150px; ime-mode:disabled;" maxlength="20" value="<%= apstrWorkData(P_CON_LOT_NO,xIdx) %>"></td>
		<%Else%>
			<td width="<%= xLotWidth %>"><%= cfSetSpace(apstrWorkData(P_CON_LOT_NO,xIdx)) %></td>
			<input type="hidden" name="txtInputLotNo" value="<%= apstrWorkData(P_CON_LOT_NO,xIdx) %>">
		<%End If%>
	<%End If%>

	<%If xDateWidth <> "0" Then%>
			<!--賞味期限-->
		<%If xEditFlg = True Then%>
			<td width="<%= xDateWidth %>"><%Call asMakeShoumiSelect(xInputIdx ,apstrWorkData(P_CON_SHOUMIKIGEN,xIdx))%></td>
			<%xInputIdx = xInputIdx + 1%>
		<%Else%>
			<td width="<%= xDateWidth %>" align="center"><%= cfSetSpace(xShoumiKigen) %></td>
			<input type="hidden" name="txtInputShoumiYear"  value="<%= Left(apstrWorkData(P_CON_SHOUMIKIGEN,xIdx),4) %>">
			<input type="hidden" name="selInputShoumiMonth" value="<%= Mid(apstrWorkData(P_CON_SHOUMIKIGEN,xIdx),6,2) %>">
			<input type="hidden" name="selInputShoumiDate"  value="<%= Right(apstrWorkData(P_CON_SHOUMIKIGEN,xIdx),2) %>">
		<%End If%>
	<%End If%>
	
	<%If xDenpyoWidth <> "0" Then%>
			<!--伝票番号-->
			<td width="<%= xDenpyoWidth %>" align="right"><%= apstrWorkData(P_CON_DENPYOU_NO,xIdx) %></td>
	<%End If%>
	<%If xRironWidth <> "0" Then%>
			<!--理論数-->
			<td width="<%= xRironWidth %>" align="right"><%= apstrWorkData(P_CON_RIRON_COUNT,xIdx) %></td>
	<%End If%>
	<%If xCountWidth <> "0" Then%>
			<!--数量-->
			<td width="<%= xCountWidth %>"><input type="text" name="txtInputCount" value="<%= asSetNullExchange(apstrWorkData(P_CON_COUNT,xIdx) ,0) %>" maxlength="11" style="width:80px; text-align:right; ime-mode:disabled;"></td>
			<input type="hidden" name="hidWorkID" value="<%= apstrWorkData(P_CON_ID,xIdx) %>">
			<input type="hidden" name="hidTourokuZumiFlg" value="<%= apstrWorkData(P_CON_TOUROKU_FLG,xIdx) %>">
	<%End If%>
	<%If xSumiCountWidth <> "0" Then%>
			<!--入力済数量-->
		<%If Trim(asSetZeroToSpace(apstrWorkData(P_CON_SUM_COUNT,xIdx))) <> "&nbsp;" Then%>
			<td width="<%= xSumiCountWidth %>" align="right">
				<a href="JavaScript:void(0);" onclick="asOpenWindow('<%= apstrWorkData(P_CON_ID,xIdx) %>')"><%= apstrWorkData(P_CON_SUM_COUNT,xIdx) %></a></td>
		<%Else%>
			<%If Cstr(apintNyuryokuKbn) = "6" Then
			  '引当時は0で表示させる%>
			<td width="<%= xSumiCountWidth %>" align="right"><%= apstrWorkData(P_CON_SUM_COUNT,xIdx) %></td>
			<%Else%>
			<td width="<%= xSumiCountWidth %>" align="right"><%= asSetZeroToSpace(apstrWorkData(P_CON_SUM_COUNT,xIdx)) %></td>
			<%End If%>
		<%End If%>
	<%End If%>
		</tr>
<%	xBackKigyoCd = apstrWorkData(P_CON_DISPLAY_CD,xIdx)
Next%>
<!--ループ終了！！-->
	</table>
	<!-- ﾍﾟｰｼﾞ遷移用項目 -->
	<input type="hidden" name="hidPhase"		value="1">
	<input type="hidden" name="hidPageHoukou"	value="0">
	<input type="hidden" name="hidRecNum"		value="<%= aplngRecNum %>">
	<input type="hidden" name="hidMikakuteiFlg" value="<%= apintMikakuteiFlg %>">
	<!-- 検索条件引継項目 -->
	<input type="hidden" name="selHyojiKensuList"value="<%= apintHyoujiKensu %>">			<%'表示件数%>
	<input type="hidden" name="hidNyuryokuKbn"	value="<%= apintNyuryokuKbn %>">			<%'入力区分%>
	<input type="hidden" name="selNyuryoku"		value="<%= apintSelNyuryoku %>">			<%'入力詳細%>
	<input type="hidden" name="hidHyoujiJouken"	value="<%= apintHyoujiJouken %>">			<%'表示条件%>
	<input type="hidden" name="selTaishouYear"	value="<%= Request("selTaishouYear") %>">	<%'対象日(年)%>
	<input type="hidden" name="selTaishouMonth"	value="<%= Request("selTaishouMonth") %>">	<%'対象日(月)%>
	<input type="hidden" name="selTaishouDate"	value="<%= Request("selTaishouDate") %>">	<%'対象日(日)%>
	<input type="hidden" name="selKigyo"		value="<%= apstrSelKigyo %>">				<%'選択企業%>
	<input type="hidden" name="selShiire"		value="<%= apstrSelShiire %>">				<%'選択仕入先%>
	<input type="hidden" name="txtShokuCdFrom"	value="<%= apstrShokuCdFrom %>">			<%'食材ｺｰﾄﾞFrom%>
	<input type="hidden" name="txtShokuCdTo"	value="<%= apstrShokuCdTo %>">				<%'食材ｺｰﾄﾞTo%>
	<input type="hidden" name="txtShokuName"	value="<%= apstrShokuName %>">				<%'食材名称%>
	<input type="hidden" name="txtShoumiYear"	value="<%= Request("txtShoumiYear") %>">	<%'賞味期限(年)%>
	<input type="hidden" name="selShoumiMonth"	value="<%= Request("selShoumiMonth") %>">	<%'賞味期限(月)%>
	<input type="hidden" name="selShoumiDate"	value="<%= Request("selShoumiDate") %>">	<%'賞味期限(日)%>
	<input type="hidden" name="txtLotNoFrom"	value="<%= apstrLotNoFrom %>">				<%'ﾛｯﾄ番号From%>
	<input type="hidden" name="txtLotNoTo"		value="<%= apstrLotNoTo %>">				<%'ﾛｯﾄ番号To%>
	<input type="hidden" name="txtDenpyouNoFrom"value="<%= aplngDenpyouNoFrom %>">			<%'伝票番号From%>
	<input type="hidden" name="txtDenpyouNoTo"	value="<%= aplngDenpyouNoTo %>">			<%'伝票番号To%>
	<!-- ﾜｰｸ情報項目 -->
	<input type="hidden" name="hidSessionID"	value="<%= apstrSessionID %>">				<%'SESSIONID%>
	<input type="hidden" name="hidWkCreateDate"	value="<%= apstrWkCreateDate %>">			<%'作成日時%>
</td></tr>
</table>
</form>

<!-- popへの引渡し -->
<form action="pop.asp" method="post" name="frmPop" target="PopSubWindow" onsubmit="return false">
	<!-- 検索条件項目 -->
	<input type="hidden" name="hidShoumikigen"	value="<%= apstrShoumiKigen %>">	<%'賞味期限(yyyy/mm/dd)%>
	<input type="hidden" name="txtLotNoFrom"	value="<%= apstrLotNoFrom %>">		<%'ﾛｯﾄ番号From%>
	<input type="hidden" name="txtLotNoTo"		value="<%= apstrLotNoTo %>">		<%'ﾛｯﾄ番号To%>
	<!-- ﾜｰｸ情報項目 -->
	<input type="hidden" name="hidNyuryokuKbn"	value="<%= apintNyuryokuKbn %>">	<%'入力区分%>
	<input type="hidden" name="hidSessionID"	value="<%= apstrSessionID %>">		<%'SESSIONID%>
	<input type="hidden" name="hidWkCreateDate"	value="<%= apstrWkCreateDate %>">	<%'作成日時%>
	<input type="hidden" name="hidWorkId">											<%'ID%>
</form>

</body>
</html>
<%
End Sub
%>

<%
Sub asMakeShoumiSelect(vIndex ,vWorkDate)
'************************************************************************
'*  関数名　　: Sub asMakeHTML()
'*  版数　　　: 001
'*  機能概要　: 賞味期限入力HTML作成
'*  引数　　　: vIndex    : ｲﾝﾃﾞｯｸｽ
'*  　　　　　: vWorkDate : 入力日付
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xIdx
Dim xYear
Dim xMonth
Dim xDate

	If vWorkDate <> "" Then
		xYear  = Left(vWorkDate,4)
		xMonth = Mid(vWorkDate,6,2)
		xDate  = Right(vWorkDate,2)
	End If
	If xYear = "9999" Then
		xYear = ""
	End If
%>
	<input type="text" style="height:20px; width:40px; ime-mode:disabled;" maxlength="4"
	 name="txtInputShoumiYear" id="idShoumiYear_<%= vIndex %>" value="<%= xYear %>">年
	<select size="1" name="selInputShoumiMonth" id="idShoumiMonth_<%= vIndex %>" style="height:20px; width:40px;">
		<option value="99"></option>
<%	For xIdx = 1 To 12
		If Cint(xIdx) = Cint(xMonth) Then%>
		<option value="<%= Right("0" & xIdx,2)%>" selected><%= xIdx%></option>
<%		Else%>
		<option value="<%= Right("0" & xIdx,2)%>"><%= xIdx%></option>
<%		End If
	Next%>
	</select>月
	<select size="1" name="selInputShoumiDate" id="idShoumiDate_<%= vIndex %>" style="height:20px; width:40px;">
		<option value="99"></option>
<%	For xIdx = 1 To 31
		If Cint(xIdx) = Cint(xDate) Then%>
		<option value="<%= Right("0" & xIdx,2)%>" selected><%= xIdx%></option>
<%		Else%>
		<option value="<%= Right("0" & xIdx,2)%>"><%= xIdx%></option>
<%		End If
	Next%>
	</select>日&nbsp;
	<img src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します" width="15" height="14"
	 onclick="csSetCalender('idShoumiYear_<%= vIndex %>','idShoumiMonth_<%= vIndex %>','idShoumiDate_<%= vIndex %>','賞味期限',null,null,null,null,0,300);">
<%
End Sub
%>

<%
Function asSetZeroToSpace(vValue)
'************************************************************************
'*  関数名　　: Function asSetZeroToSpace()
'*  版数　　　: 001
'*  機能概要　: 0の場合、ｽﾍﾟｰｽに変換
'*  引数　　　: vValue:変換する値
'*  戻り値　　: 変換後の値
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xReturn

	xReturn = vValue
	If IsNumeric(vValue) = True Then
		If Ccur(vValue) = Ccur(0) Then
			xReturn = "&nbsp;"
		End If
	End If
	asSetZeroToSpace = xReturn

End Function
%>

<%
Function asSetNullExchange(vValue ,vFlg)
'************************************************************************
'*  関数名　　: Function asSetNullExchange()
'*  版数　　　: 001
'*  機能概要　: Nullの場合空文字に、空文字の場合"Null"文字列に、変換
'*  引数　　　: vValue : 変換する値
'*  　　　　　: vFlg   : 変換ﾌﾗｸﾞ(0:Null→""  1:""→Null)
'*  戻り値　　: 変換後の値
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xReturn

	xReturn = vValue
	If IsNull(vValue) = True And Cstr(vFlg) = "0" Then
		xReturn = ""
	End If
	If vValue = "" And Cstr(vFlg) = "1" Then
		xReturn = "Null"
	End If
	asSetNullExchange = xReturn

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
'*  備考　　　: 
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
<body onload="asSetCommandDisable(6);">
<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr valign="center">
		<td nowrap align="center">
			<font color="red"><strong><%= xMessage %></strong></font>
		</td>
	</tr>
	</table>
</center>
</body>
</html>
<%
End Sub
%>